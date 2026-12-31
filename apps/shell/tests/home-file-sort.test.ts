// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { defaultAiSettings } from '@genoffice/ai-provider'
import { Home } from '../src/renderer/src/Home'
import { LocaleProvider } from '../src/renderer/src/locale'
import { sortByModified } from '../src/renderer/src/file-sort'
import type { SubscriptionConnection } from '../src/renderer/src/subscription-client'
import type { FolderListing, FolderRoot, RecentEntry } from '../src/shared/home-api'

const JUNE = Date.UTC(2026, 5, 18, 10, 0)
const DEC = Date.UTC(2026, 11, 2, 10, 0)
const YESTERDAY = Date.UTC(2026, 11, 30, 1, 0)
const TODAY = Date.UTC(2026, 11, 31, 3, 14)

function entry(name: string, mtimeMs: number, extra: Partial<RecentEntry> = {}): RecentEntry {
  const ext = name.slice(name.lastIndexOf('.') + 1)
  return {
    path: `/fixtures/${name}`,
    name,
    ext,
    mtimeMs,
    sizeBytes: 1024,
    starred: false,
    ...extra,
  }
}

const ROOT: FolderRoot = {
  path: '/root',
  name: 'root',
  usable: true,
  readable: true,
  removable: false,
}

let root: Root
let container: HTMLDivElement
let connection: SubscriptionConnection
let recentEntries: RecentEntry[]
let listing: FolderListing

beforeEach(async () => {
  recentEntries = []
  listing = { dir: ROOT.path, folders: [], files: [] }
  HTMLElement.prototype.scrollTo = vi.fn()
  class NoopIntersectionObserver {
    root = null
    rootMargin = ''
    thresholds = []
    observe() {}
    unobserve() {}
    disconnect() {}
    takeRecords() {
      return []
    }
  }
  vi.stubGlobal('IntersectionObserver', NoopIntersectionObserver)
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  vi.stubGlobal(
    'fetch',
    vi.fn(() => {
      throw new Error('No network in file sort tests')
    }),
  )
  const known: Record<string, unknown> = {
    folderRoots: async () => [ROOT],
    onFolderChanged: () => () => {},
    listFolder: vi.fn(async (dir: string) =>
      dir === ROOT.path ? listing : { dir, folders: [], files: [] },
    ),
    recents: vi.fn(async (query: { offset?: number; limit?: number } = {}) => {
      const offset = query.offset ?? 0
      const limit = query.limit ?? 50
      return {
        entries: limit === 0 ? [] : recentEntries.slice(offset, offset + limit),
        total: recentEntries.length,
        totalAll: recentEntries.length,
      }
    }),
    recentFileSettings: async () => ({ showOnHome: true, record: true }),
    onRecentFilesChanged: () => () => {},
    starred: vi.fn(async () => ({ entries: [], total: 0, totalAll: 0 })),
    starredGroups: async () => [],
    accountStatus: async () => ({ loggedIn: false }),
    onOpenSettings: () => () => {},
    onAccountLogin: () => () => {},
    kbList: async () => [],
    aiGetSettings: async () => defaultAiSettings(),
    onAiSettingsChanged: () => () => {},
  }
  window.aiOffice = new Proxy(known, {
    get: (target, name: string) =>
      target[name] ?? (name.startsWith('on') ? () => () => undefined : async () => null),
  }) as unknown as Window['aiOffice']
  connection = {
    statuses: {
      'claude-code': { provider: 'claude-code', state: 'not-installed', meteredAccepted: false },
      codex: { provider: 'codex', state: 'not-installed', meteredAccepted: false },
    },
    busy: false,
    failed: {},
    codexImageAvailable: false,
    install: vi.fn(),
    update: vi.fn(),
    cancelLogin: vi.fn(),
    login: vi.fn(),
    switchAccount: vi.fn(),
    logout: vi.fn(),
    recheck: vi.fn(),
    refresh: vi.fn(),
    acceptMetered: vi.fn(async () => undefined),
    openInstallHelp: vi.fn(),
  } as unknown as SubscriptionConnection
  container = document.createElement('div')
  document.body.append(container)
  root = createRoot(container)
})

async function mountHome(): Promise<void> {
  await act(async () =>
    root.render(
      createElement(LocaleProvider, {
        initial: 'en',
        children: createElement(Home, {
          connection,
          aiSettings: defaultAiSettings(),
          noticeDue: false,
          onNoticeAcknowledge: vi.fn(),
        }),
      }),
    ),
  )
}

afterEach(async () => {
  await act(async () => root.unmount())
  container.remove()
  vi.unstubAllGlobals()
  vi.restoreAllMocks()
})

async function waitFor<T>(read: () => T | null | undefined, timeoutMs = 4000): Promise<T> {
  const deadline = Date.now() + timeoutMs
  while (Date.now() < deadline) {
    const found = read()
    if (found) return found
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 10))
    })
  }
  throw new Error('Timed out waiting for the home list')
}

function rowNames(): string[] {
  return [...container.querySelectorAll('.recent-list .recent-row .recent-name')].map(
    (row) => row.textContent ?? '',
  )
}

async function chooseSort(label: 'Recent' | 'Oldest'): Promise<void> {
  const header = container.querySelector<HTMLButtonElement>('.cloud-col-sort-btn')
  expect(header).toBeTruthy()
  await act(async () => header!.click())
  const option = [...container.querySelectorAll<HTMLButtonElement>('.cloud-sort-menu button')].find(
    (button) => button.textContent?.includes(label),
  )
  expect(option).toBeTruthy()
  await act(async () => option!.click())
}

describe('sortByModified', () => {
  it('sorts newest first for recent and oldest first for oldest, keeping missing entries last', () => {
    const rows = [
      entry('june.docx', JUNE),
      entry('gone.docx', 0, { missing: true }),
      entry('today.docx', TODAY),
      entry('dec.docx', DEC),
    ]
    expect(sortByModified(rows, 'recent').map((r) => r.name)).toEqual([
      'today.docx',
      'dec.docx',
      'june.docx',
      'gone.docx',
    ])
    expect(sortByModified(rows, 'oldest').map((r) => r.name)).toEqual([
      'june.docx',
      'dec.docx',
      'today.docx',
      'gone.docx',
    ])
  })
})

describe('home modified-date sort', () => {
  it('orders the Recents list by modified time, not by the order files were last opened', async () => {
    // recents arrive in last-opened order, which need not follow the modified dates
    recentEntries = [
      entry('june.docx', JUNE),
      entry('dec.docx', DEC),
      entry('today.docx', TODAY),
      entry('yesterday.docx', YESTERDAY),
    ]
    await mountHome()
    await waitFor(() => (rowNames().length === 4 ? true : null))
    expect(rowNames()).toEqual(['today.docx', 'yesterday.docx', 'dec.docx', 'june.docx'])

    await chooseSort('Oldest')
    expect(rowNames()).toEqual(['june.docx', 'dec.docx', 'yesterday.docx', 'today.docx'])

    await chooseSort('Recent')
    expect(rowNames()).toEqual(['today.docx', 'yesterday.docx', 'dec.docx', 'june.docx'])
  })

  it('loads every page before ordering the modified dates', async () => {
    const older = Array.from({ length: 50 }, (_, i) =>
      entry(`old-${String(i).padStart(2, '0')}.docx`, JUNE + i * 1000),
    )
    // the newest file sits on the second page of the last-opened order
    recentEntries = [...older, entry('newest.docx', TODAY)]
    await mountHome()
    await waitFor(() => (rowNames().length === 51 ? true : null), 1500)
    expect(rowNames()[0]).toBe('newest.docx')
    expect(rowNames()[1]).toBe('old-49.docx')
    expect(rowNames()[50]).toBe('old-00.docx')
  })

  it('orders sub-folders and files in the folder view, each group by modified time', async () => {
    listing = {
      dir: ROOT.path,
      folders: [
        { path: '/root/alpha', name: 'alpha', mtimeMs: JUNE, hasSubfolders: false },
        { path: '/root/zeta', name: 'zeta', mtimeMs: TODAY, hasSubfolders: false },
      ],
      files: [entry('new.docx', TODAY - 1000), entry('old.xlsx', JUNE + 1000)],
    }
    await mountHome()
    const treeRow = await waitFor(() => container.querySelector<HTMLElement>('.tree-row'))
    await act(async () => treeRow.click())
    await waitFor(() => (container.querySelector('.folder-item') ? true : null))
    expect(rowNames()).toEqual(['zeta', 'alpha', 'new.docx', 'old.xlsx'])

    await chooseSort('Oldest')
    expect(rowNames()).toEqual(['alpha', 'zeta', 'old.xlsx', 'new.docx'])
  })
})
