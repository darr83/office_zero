import { describe, expect, it } from 'vitest';
import {
  createMemoryPlatform,
  createMemoryStorage,
  decodeLaunchRequests,
  encodeLaunchRequest,
} from './index';

describe('launch requests', () => {
  it('round-trip through a query string, awkward paths included', () => {
    const path = 'C:\\Users\\Sam\\Q&A notes #2 (final).docx';
    expect(decodeLaunchRequests(encodeLaunchRequest({ type: 'open', path }))).toEqual([
      { type: 'open', path },
    ]);
    expect(decodeLaunchRequests(encodeLaunchRequest({ type: 'new', kind: 'sheets' }))).toEqual([
      { type: 'new', kind: 'sheets' },
    ]);
  });

  it('ignore anything they do not understand', () => {
    expect(decodeLaunchRequests('?new=paint&open=&x=1')).toEqual([]);
  });
});

describe('memory storage', () => {
  it('reads, writes, lists and removes', async () => {
    const storage = createMemoryStorage();
    expect(await storage.read('a')).toBeNull();
    await storage.write('session.main', '1');
    await storage.write('session.doc-1', '2');
    await storage.write('recent', '3');
    expect(await storage.list('session.')).toEqual(['session.doc-1', 'session.main']);
    await storage.remove('session.main');
    expect(await storage.read('session.main')).toBeNull();
  });

  it('keeps to its own prefix in a shared backing store', async () => {
    window.localStorage.setItem('someone-else', 'x');
    const storage = createMemoryStorage(window.localStorage);
    await storage.write('recent', '[]');
    expect(await storage.list('')).toEqual(['recent']);
    expect(window.localStorage.getItem('office-zero:recent')).toBe('[]');
    await storage.remove('recent');
    expect(await storage.read('recent')).toBeNull();
  });
});

describe('memory platform', () => {
  it('reports which files exist and suggests a save path', async () => {
    const platform = createMemoryPlatform();
    platform.memoryFiles.set('/a.docx', { kind: 'writer', size: 1, modifiedMs: 0 });
    expect(await platform.files.exists(['/a.docx', '/b.docx'])).toEqual([true, false]);
    expect(
      await platform.dialogs.saveFile({ kind: 'writer', defaultName: 'Document 1.docx' }),
    ).toBe('/Documents/Document 1.docx');
    expect(platform.sync.available).toBe(false);
  });

  it('delivers simulated system events until unsubscribed', async () => {
    const platform = createMemoryPlatform();
    const seen: string[][] = [];
    const stop = platform.launch.onOpenPaths((paths) => seen.push(paths));
    platform.simulate.openPaths(['/a.docx']);
    stop();
    platform.simulate.openPaths(['/b.docx']);
    expect(seen).toEqual([['/a.docx']]);
  });
});
