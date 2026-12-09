import type { HostApp, WorkspaceState } from '../types/ide'

export interface RecentProjectEntry {
  rootDir: string
  name: string
  host: HostApp
  lastOpenedAt: number
}

const STORAGE_KEY = 'shiba_recent_projects_v1'
const MAX_RECENT = 12

export function normalizeProjectPathKey(dir: string): string {
  const cleaned = dir.trim().replace(/[\\/]+$/, '').replace(/\\/g, '/')
  // Case-insensitive match on Windows drive paths (e.g. D:/Code/Foo vs d:/code/foo)
  return /^[a-z]:\//i.test(cleaned) ? cleaned.toLowerCase() : cleaned
}

export function isPersistableWorkspacePath(dir?: string | null): boolean {
  if (!dir) return false
  const trimmed = dir.trim()
  return trimmed.length > 0 && !trimmed.startsWith('Demo://')
}

export function loadRecentProjects(): RecentProjectEntry[] {
  try {
    const raw = localStorage.getItem(STORAGE_KEY)
    if (!raw) return []
    const parsed = JSON.parse(raw)
    if (!Array.isArray(parsed)) return []
    return parsed
      .filter(
        (item): item is RecentProjectEntry =>
          item &&
          typeof item.rootDir === 'string' &&
          isPersistableWorkspacePath(item.rootDir) &&
          typeof item.name === 'string'
      )
      .sort((a, b) => (b.lastOpenedAt || 0) - (a.lastOpenedAt || 0))
      .slice(0, MAX_RECENT)
  } catch {
    return []
  }
}

export function saveRecentProjects(list: RecentProjectEntry[]): RecentProjectEntry[] {
  const trimmed = list.slice(0, MAX_RECENT)
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(trimmed))
  } catch {
    // ignore storage quota errors
  }
  return trimmed
}

export function recordRecentProject(ws: WorkspaceState): RecentProjectEntry[] {
  if (!isPersistableWorkspacePath(ws.rootDir)) {
    return loadRecentProjects()
  }
  const key = normalizeProjectPathKey(ws.rootDir)
  const existing = loadRecentProjects().filter(
    (item) => normalizeProjectPathKey(item.rootDir) !== key
  )
  const entry: RecentProjectEntry = {
    rootDir: ws.rootDir,
    name: ws.manifest?.name || ws.rootDir.split(/[\\/]/).pop() || 'Project',
    host: ws.manifest?.host || 'powerpoint',
    lastOpenedAt: Date.now(),
  }
  return saveRecentProjects([entry, ...existing])
}

export function removeRecentProject(rootDir: string): RecentProjectEntry[] {
  const key = normalizeProjectPathKey(rootDir)
  const next = loadRecentProjects().filter(
    (item) => normalizeProjectPathKey(item.rootDir) !== key
  )
  return saveRecentProjects(next)
}

export function clearRecentProjects(): RecentProjectEntry[] {
  return saveRecentProjects([])
}

export function formatShortProjectPath(dir: string): string {
  const norm = dir.replace(/\\/g, '/')
  const parts = norm.split('/').filter(Boolean)
  if (parts.length <= 3) return dir
  return `${parts[0]}/…/${parts.slice(-2).join('/')}`
}
