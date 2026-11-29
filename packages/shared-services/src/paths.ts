/** Path helpers that work for both Windows (`C:\a\b`) and POSIX (`/a/b`) paths. */

function lastSeparator(path: string): number {
  return Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'));
}

/** The file name at the end of a path. */
export function fileName(path: string): string {
  return path.slice(lastSeparator(path) + 1);
}

/** The folder a path is in, or `''` if it has none. */
export function folderOf(path: string): string {
  const index = lastSeparator(path);
  if (index < 0) return '';
  // Keep the separator for roots: `C:\` and `/`.
  if (index === 0 || (index === 2 && path[1] === ':')) return path.slice(0, index + 1);
  return path.slice(0, index);
}

/** A short name for a folder: its last segment, or the drive or root itself. */
export function folderLabel(folder: string): string {
  const trimmed = folder.replace(/[\\/]+$/, '');
  return fileName(trimmed) || folder;
}

/** A file name without its extension. */
export function stem(name: string): string {
  const base = fileName(name);
  const dot = base.lastIndexOf('.');
  return dot > 0 ? base.slice(0, dot) : base;
}

/** Whether two paths name the same file, ignoring case and separator style as Windows does. */
export function samePath(a: string, b: string): boolean {
  const normalise = (path: string) => path.replace(/\\/g, '/').toLowerCase();
  return normalise(a) === normalise(b);
}
