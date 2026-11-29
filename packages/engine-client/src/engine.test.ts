import { describe, expect, it } from 'vitest';
import {
  EngineError,
  MemoryFiles,
  createMemoryEngine,
  createTauriEngine,
  extensionOf,
  supportFor,
} from './index';

describe('format support', () => {
  it('reads the extension whatever the path style or case', () => {
    expect(extensionOf('C:\\Users\\Sam\\Budget 2026.XLSX')).toBe('xlsx');
    expect(extensionOf('/home/sam/notes.v2.docx')).toBe('docx');
    expect(extensionOf('/home/sam.d/README')).toBe('');
    expect(extensionOf('.hidden')).toBe('');
  });

  it('sorts files into native, converter, planned and unknown', () => {
    expect(supportFor('a.docx')).toEqual({ support: 'native', kind: 'writer' });
    expect(supportFor('a.xlsm')).toEqual({ support: 'native', kind: 'sheets' });
    expect(supportFor('a.ppsx')).toEqual({ support: 'native', kind: 'slides' });
    expect(supportFor('a.doc')).toEqual({ support: 'converter' });
    expect(supportFor('a.odt')).toEqual({ support: 'planned' });
    expect(supportFor('a.exe')).toEqual({ support: 'unknown' });
  });
});

describe('memory engine', () => {
  const setup = () => {
    const files = new MemoryFiles();
    files.set('/docs/plan.docx', { kind: 'writer', size: 100, modifiedMs: 1 });
    return { files, engine: createMemoryEngine(files, () => 42) };
  };

  it('inspects a known file', async () => {
    const { engine } = setup();
    const info = await engine.inspect('/docs/plan.docx');
    expect(info.name).toBe('plan.docx');
    expect(info.info.kind).toBe('writer');
  });

  it('explains why a file cannot be opened', async () => {
    const { engine } = setup();
    await expect(engine.inspect('/docs/missing.docx')).rejects.toMatchObject({ code: 'not-found' });
    await expect(engine.inspect('/docs/old.doc')).rejects.toMatchObject({
      code: 'needs-converter',
    });
    await expect(engine.inspect('/docs/a.odt')).rejects.toMatchObject({
      code: 'unsupported-format',
    });
  });

  it('creates blank files and saves copies', async () => {
    const { engine, files } = setup();
    const blank = await engine.createBlank('sheets', '/docs/new.xlsx');
    expect(blank.info.kind).toBe('sheets');
    const copy = await engine.saveCopy('/docs/plan.docx', '/docs/plan copy.docx');
    expect(copy.path).toBe('/docs/plan copy.docx');
    expect(files.get('/docs/plan copy.docx')?.modifiedMs).toBe(42);
    expect(files.get('/docs/plan.docx')?.modifiedMs).toBe(1);
  });
});

describe('tauri engine', () => {
  it('passes arguments through and wraps rejections', async () => {
    const calls: unknown[] = [];
    const engine = createTauriEngine((async (command: string, args?: Record<string, unknown>) => {
      calls.push([command, args]);
      if (command === 'inspect_file') throw { code: 'too-large', message: 'Too big.' };
      return { path: 'x' };
    }) as never);
    await engine.createBlank('slides', 'C:\\deck.pptx');
    expect(calls[0]).toEqual(['create_blank', { kind: 'slides', path: 'C:\\deck.pptx' }]);
    const error = await engine.inspect('x').catch((caught: unknown) => caught);
    expect(error).toBeInstanceOf(EngineError);
    expect(error).toMatchObject({ code: 'too-large', message: 'Too big.' });
  });

  it('falls back to a generic error for unknown shapes', () => {
    expect(EngineError.from('boom')).toMatchObject({ code: 'io', message: 'boom' });
    expect(EngineError.from({ code: 'weird', message: 'm' })).toMatchObject({ code: 'io' });
    expect(EngineError.from(null).message).toBe('Something went wrong.');
  });
});
