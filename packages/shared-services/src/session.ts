import type { AppKind } from '@office-zero/engine-client';
import type { Storage } from '@office-zero/platform';

/** One open document, as remembered for crash recovery. */
export interface SessionDocument {
  kind: AppKind;
  title: string;
  /** The file on disk, or `null` for a document that has never been saved. */
  path: string | null;
}

/**
 * What a window had open, saved regularly so it can be restored after a crash.
 *
 * `cleanExit` is false while the window is running and set to true when it
 * closes normally. A stored session that still says false on the next start
 * means the app did not shut down properly.
 */
export interface SessionState {
  cleanExit: boolean;
  savedAt: number;
  documents: SessionDocument[];
}

const PREFIX = 'session.';

function keyFor(windowLabel: string): string {
  return PREFIX + windowLabel.toLowerCase().replace(/[^a-z0-9-]/g, '-');
}

function isSessionDocument(value: unknown): value is SessionDocument {
  if (typeof value !== 'object' || value === null) return false;
  const item = value as Record<string, unknown>;
  return (
    (item.kind === 'writer' || item.kind === 'sheets' || item.kind === 'slides') &&
    typeof item.title === 'string' &&
    (item.path === null || typeof item.path === 'string')
  );
}

function parseSession(text: string | null): SessionState | null {
  if (!text) return null;
  try {
    const parsed = JSON.parse(text) as Record<string, unknown>;
    if (typeof parsed !== 'object' || parsed === null || !Array.isArray(parsed.documents)) {
      return null;
    }
    return {
      cleanExit: parsed.cleanExit === true,
      savedAt: typeof parsed.savedAt === 'number' ? parsed.savedAt : 0,
      documents: parsed.documents.filter(isSessionDocument),
    };
  } catch {
    return null;
  }
}

/** Saves what this window has open. Call on every change and on the autosave timer. */
export async function saveSession(
  storage: Storage,
  windowLabel: string,
  documents: readonly SessionDocument[],
  now: number,
): Promise<void> {
  const state: SessionState = { cleanExit: false, savedAt: now, documents: [...documents] };
  await storage.write(keyFor(windowLabel), JSON.stringify(state));
}

/** Marks this window as closed normally, so nothing is offered for recovery. */
export async function endSession(storage: Storage, windowLabel: string): Promise<void> {
  await storage.remove(keyFor(windowLabel));
}

/**
 * Collects the documents left behind by windows that did not close properly,
 * and clears their stored sessions so the offer is made only once.
 *
 * Only the main window should call this, at start-up, before saving its own session.
 */
export async function takeCrashedSessions(storage: Storage): Promise<SessionDocument[]> {
  const recovered: SessionDocument[] = [];
  const seenPaths = new Set<string>();
  for (const key of await storage.list(PREFIX)) {
    const session = parseSession(await storage.read(key));
    await storage.remove(key);
    if (!session || session.cleanExit) continue;
    for (const document of session.documents) {
      if (document.path !== null) {
        const pathKey = document.path.replace(/\\/g, '/').toLowerCase();
        if (seenPaths.has(pathKey)) continue;
        seenPaths.add(pathKey);
      }
      recovered.push(document);
    }
  }
  return recovered;
}
