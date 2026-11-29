import type { AppKind } from '@office-zero/engine-client';
import type { Storage } from '@office-zero/platform';
import { fileName, folderLabel, folderOf, samePath } from './paths';

export interface RecentFile {
  path: string;
  name: string;
  kind: AppKind;
  /** When the file was last opened or saved here, in milliseconds since the Unix epoch. */
  openedAt: number;
  pinned: boolean;
}

export interface RecentLocation {
  folder: string;
  label: string;
}

const KEY = 'recent';
/** Unpinned entries beyond this many are dropped, oldest first. Pinned ones always stay. */
export const MAX_RECENT = 50;

function isRecentFile(value: unknown): value is RecentFile {
  if (typeof value !== 'object' || value === null) return false;
  const item = value as Record<string, unknown>;
  return (
    typeof item.path === 'string' &&
    item.path.length > 0 &&
    typeof item.name === 'string' &&
    (item.kind === 'writer' || item.kind === 'sheets' || item.kind === 'slides') &&
    typeof item.openedAt === 'number' &&
    typeof item.pinned === 'boolean'
  );
}

function trim(files: RecentFile[]): RecentFile[] {
  const sorted = [...files].sort((a, b) => b.openedAt - a.openedAt);
  let unpinned = 0;
  return sorted.filter((file) => file.pinned || (unpinned += 1) <= MAX_RECENT);
}

/** Records that a file was opened or saved, moving it to the top. */
export function touchRecent(
  files: readonly RecentFile[],
  entry: { path: string; kind: AppKind },
  now: number,
): RecentFile[] {
  const existing = files.find((file) => samePath(file.path, entry.path));
  const others = files.filter((file) => !samePath(file.path, entry.path));
  return trim([
    {
      path: entry.path,
      name: fileName(entry.path),
      kind: entry.kind,
      openedAt: now,
      pinned: existing?.pinned ?? false,
    },
    ...others,
  ]);
}

export function togglePinned(files: readonly RecentFile[], path: string): RecentFile[] {
  return files.map((file) =>
    samePath(file.path, path) ? { ...file, pinned: !file.pinned } : file,
  );
}

export function removeRecent(files: readonly RecentFile[], path: string): RecentFile[] {
  return files.filter((file) => !samePath(file.path, path));
}

/** The folders recent files live in, most recently used first, without repeats. */
export function recentLocations(files: readonly RecentFile[], limit = 5): RecentLocation[] {
  const seen = new Set<string>();
  const locations: RecentLocation[] = [];
  for (const file of [...files].sort((a, b) => b.openedAt - a.openedAt)) {
    const folder = folderOf(file.path);
    const key = folder.replace(/\\/g, '/').toLowerCase();
    if (!folder || seen.has(key)) continue;
    seen.add(key);
    locations.push({ folder, label: folderLabel(folder) });
    if (locations.length === limit) break;
  }
  return locations;
}

/** Files whose name contains every word of the query, ignoring case. */
export function searchRecent(files: readonly RecentFile[], query: string): RecentFile[] {
  const words = query.toLowerCase().split(/\s+/).filter(Boolean);
  if (words.length === 0) return [...files];
  return files.filter((file) => {
    const name = file.name.toLowerCase();
    return words.every((word) => name.includes(word));
  });
}

export async function loadRecent(storage: Storage): Promise<RecentFile[]> {
  try {
    const stored = await storage.read(KEY);
    const parsed: unknown = stored ? JSON.parse(stored) : [];
    return Array.isArray(parsed) ? trim(parsed.filter(isRecentFile)) : [];
  } catch {
    return [];
  }
}

export async function saveRecent(storage: Storage, files: readonly RecentFile[]): Promise<void> {
  await storage.write(KEY, JSON.stringify(files));
}
