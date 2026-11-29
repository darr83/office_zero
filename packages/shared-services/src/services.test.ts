import { createMemoryStorage } from '@office-zero/platform';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  DEFAULT_PREFERENCES,
  MAX_RECENT,
  endSession,
  fileName,
  folderLabel,
  folderOf,
  formatBytes,
  formatWhen,
  loadPreferences,
  loadRecent,
  recentLocations,
  removeRecent,
  resolveTheme,
  samePath,
  sanitisePreferences,
  savePreferences,
  saveRecent,
  saveSession,
  searchRecent,
  startAutosave,
  stem,
  takeCrashedSessions,
  togglePinned,
  touchRecent,
  type RecentFile,
} from './index';

describe('paths', () => {
  it('split Windows and POSIX paths', () => {
    expect(fileName('C:\\Users\\Sam\\Budget.xlsx')).toBe('Budget.xlsx');
    expect(folderOf('C:\\Users\\Sam\\Budget.xlsx')).toBe('C:\\Users\\Sam');
    expect(folderOf('C:\\Budget.xlsx')).toBe('C:\\');
    expect(folderOf('/Budget.xlsx')).toBe('/');
    expect(folderOf('/home/sam/a.docx')).toBe('/home/sam');
    expect(folderOf('a.docx')).toBe('');
    expect(folderLabel('C:\\Users\\Sam\\Garden project')).toBe('Garden project');
    expect(folderLabel('C:\\')).toBe('C:');
    expect(stem('Minutes.October.docx')).toBe('Minutes.October');
  });

  it('compare paths the way Windows does', () => {
    expect(samePath('C:\\Docs\\A.docx', 'c:/docs/a.DOCX')).toBe(true);
    expect(samePath('/a/b.docx', '/a/c.docx')).toBe(false);
  });
});

describe('preferences', () => {
  it('fall back to defaults for anything invalid', () => {
    expect(sanitisePreferences({ theme: 'neon', autosaveSeconds: 7, crashReports: 'yes' })).toEqual(
      DEFAULT_PREFERENCES,
    );
    expect(sanitisePreferences(null)).toEqual(DEFAULT_PREFERENCES);
    expect(sanitisePreferences({ theme: 'dark', autosaveSeconds: 300 })).toEqual({
      theme: 'dark',
      autosaveSeconds: 300,
      crashReports: false,
    });
  });

  it('keep crash reports off by default', () => {
    expect(DEFAULT_PREFERENCES.crashReports).toBe(false);
  });

  it('survive a round trip and a corrupt store', async () => {
    const storage = createMemoryStorage();
    await savePreferences(storage, { theme: 'dark', autosaveSeconds: 120, crashReports: false });
    expect((await loadPreferences(storage)).theme).toBe('dark');
    await storage.write('preferences', '{not json');
    expect(await loadPreferences(storage)).toEqual(DEFAULT_PREFERENCES);
  });

  it('resolve the system theme', () => {
    expect(resolveTheme('system', true)).toBe('dark');
    expect(resolveTheme('system', false)).toBe('light');
    expect(resolveTheme('light', true)).toBe('light');
  });
});

describe('recent files', () => {
  const file = (path: string, openedAt: number, pinned = false): RecentFile => ({
    path,
    name: fileName(path),
    kind: 'writer',
    openedAt,
    pinned,
  });

  it('move a reopened file to the top and keep its pin', () => {
    const list = [file('/a/one.docx', 1, true), file('/a/two.docx', 2)];
    const next = touchRecent(list, { path: '/A/ONE.docx', kind: 'writer' }, 10);
    expect(next.map((item) => item.path)).toEqual(['/A/ONE.docx', '/a/two.docx']);
    expect(next[0]?.pinned).toBe(true);
  });

  it('drop the oldest unpinned entries but never pinned ones', () => {
    let list: RecentFile[] = [file('/pinned.docx', 0, true)];
    for (let index = 1; index <= MAX_RECENT + 5; index += 1) {
      list = touchRecent(list, { path: `/f${index}.docx`, kind: 'writer' }, index);
    }
    expect(list).toHaveLength(MAX_RECENT + 1);
    expect(list.some((item) => item.path === '/pinned.docx')).toBe(true);
    expect(list.some((item) => item.path === '/f1.docx')).toBe(false);
  });

  it('pin, unpin and remove', () => {
    const list = [file('/a.docx', 1)];
    expect(togglePinned(list, '/a.docx')[0]?.pinned).toBe(true);
    expect(removeRecent(list, '/A.DOCX')).toEqual([]);
  });

  it('list each folder once, newest first', () => {
    const list = [
      file('C:\\Docs\\Garden\\a.docx', 3),
      file('C:\\docs\\garden\\b.docx', 2),
      file('C:\\Desktop\\c.docx', 5),
    ];
    expect(recentLocations(list)).toEqual([
      { folder: 'C:\\Desktop', label: 'Desktop' },
      { folder: 'C:\\Docs\\Garden', label: 'Garden' },
    ]);
  });

  it('search by every word in the name', () => {
    const list = [file('/x/Garden proposal.docx', 1), file('/x/Garden deck.pptx', 2)];
    expect(searchRecent(list, 'garden PROP').map((item) => item.name)).toEqual([
      'Garden proposal.docx',
    ]);
    expect(searchRecent(list, '   ')).toHaveLength(2);
  });

  it('ignore damaged entries when loading', async () => {
    const storage = createMemoryStorage();
    await storage.write('recent', JSON.stringify([file('/a.docx', 1), { path: 5 }, 'nope']));
    expect(await loadRecent(storage)).toHaveLength(1);
    await storage.write('recent', 'garbage');
    expect(await loadRecent(storage)).toEqual([]);
    await saveRecent(storage, [file('/b.docx', 2)]);
    expect((await loadRecent(storage))[0]?.path).toBe('/b.docx');
  });
});

describe('session recovery', () => {
  it('offers nothing after a clean exit', async () => {
    const storage = createMemoryStorage();
    await saveSession(storage, 'main', [{ kind: 'writer', title: 'Document 1', path: null }], 1);
    await endSession(storage, 'main');
    expect(await takeCrashedSessions(storage)).toEqual([]);
  });

  it('recovers every window after a crash, once, without duplicate files', async () => {
    const storage = createMemoryStorage();
    await saveSession(
      storage,
      'main',
      [
        { kind: 'writer', title: 'Document 1', path: null },
        { kind: 'sheets', title: 'Budget.xlsx', path: 'C:\\Budget.xlsx' },
      ],
      1,
    );
    await saveSession(
      storage,
      'doc-2',
      [{ kind: 'sheets', title: 'Budget.xlsx', path: 'c:/budget.xlsx' }],
      2,
    );
    const recovered = await takeCrashedSessions(storage);
    expect(recovered.map((document) => document.title).sort()).toEqual([
      'Budget.xlsx',
      'Document 1',
    ]);
    expect(await takeCrashedSessions(storage)).toEqual([]);
  });

  it('discards a damaged session instead of failing', async () => {
    const storage = createMemoryStorage();
    await storage.write('session.main', '{"documents": "oops"');
    expect(await takeCrashedSessions(storage)).toEqual([]);
    expect(await storage.list('session.')).toEqual([]);
  });
});

describe('autosave', () => {
  afterEach(() => vi.useRealTimers());

  it('saves on the interval and stops when asked', async () => {
    vi.useFakeTimers();
    const save = vi.fn(async () => {});
    const autosave = startAutosave(60, save);
    await vi.advanceTimersByTimeAsync(59_000);
    expect(save).not.toHaveBeenCalled();
    await vi.advanceTimersByTimeAsync(1_000);
    expect(save).toHaveBeenCalledTimes(1);
    autosave.setInterval(30);
    await vi.advanceTimersByTimeAsync(30_000);
    expect(save).toHaveBeenCalledTimes(2);
    autosave.stop();
    await vi.advanceTimersByTimeAsync(120_000);
    expect(save).toHaveBeenCalledTimes(2);
  });

  it('keeps going after a failed save and reports it', async () => {
    vi.useFakeTimers();
    const errors: unknown[] = [];
    const save = vi.fn(async () => {
      throw new Error('disk full');
    });
    const autosave = startAutosave(1, save, (error) => errors.push(error));
    await vi.advanceTimersByTimeAsync(2_000);
    expect(save).toHaveBeenCalledTimes(2);
    expect(errors).toHaveLength(2);
    autosave.stop();
  });

  it('does not start a second save while one is running', async () => {
    let finish: () => void = () => {};
    const save = vi.fn(() => new Promise<void>((resolve) => (finish = resolve)));
    const autosave = startAutosave(60, save);
    const first = autosave.flush();
    const second = autosave.flush();
    expect(save).toHaveBeenCalledTimes(1);
    finish();
    await Promise.all([first, second]);
    autosave.stop();
  });
});

describe('formatting', () => {
  it('describes sizes', () => {
    expect(formatBytes(1)).toBe('1 byte');
    expect(formatBytes(512)).toBe('512 bytes');
    expect(formatBytes(1536)).toBe('1.5 KB');
    expect(formatBytes(23 * 1024 * 1024)).toBe('23 MB');
  });

  it('describes when a file was used', () => {
    const now = new Date(2026, 10, 29, 20, 0).getTime();
    expect(formatWhen(new Date(2026, 10, 29, 18, 52).getTime(), now, 'en-GB')).toBe('Today, 18:52');
    expect(formatWhen(new Date(2026, 10, 28, 21, 30).getTime(), now, 'en-GB')).toBe(
      'Yesterday, 21:30',
    );
    expect(formatWhen(new Date(2026, 10, 24, 9, 0).getTime(), now, 'en-GB')).toBe('24 November');
    expect(formatWhen(new Date(2025, 2, 3, 9, 0).getTime(), now, 'en-GB')).toBe('3 March 2025');
  });
});
