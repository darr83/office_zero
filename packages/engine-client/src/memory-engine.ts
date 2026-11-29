import { APP_FORMATS, extensionOf, supportFor } from './formats';
import { BLANK_WORD_DOCUMENT } from './blank-document';
import { EngineError, type AppKind, type DocumentEngine, type FileInfo } from './types';
import type { Block, WordDocument, WriterEngine } from './word';

export interface MemoryFile {
  kind: AppKind;
  size: number;
  modifiedMs: number;
  hasMacros?: boolean;
  /** For a Writer file, what it holds. The preview cannot open a Writer file without one. */
  document?: WordDocument;
  /** Pictures in the file, by part name. */
  media?: Map<string, Uint8Array>;
}

/** An in-memory stand-in for the file system, for tests and the browser preview. */
export class MemoryFiles {
  private readonly files = new Map<string, MemoryFile>();

  set(path: string, file: MemoryFile): void {
    this.files.set(path, file);
  }

  get(path: string): MemoryFile | undefined {
    return this.files.get(path);
  }

  has(path: string): boolean {
    return this.files.has(path);
  }

  delete(path: string): void {
    this.files.delete(path);
  }

  paths(): string[] {
    return [...this.files.keys()];
  }
}

function nameOf(path: string): string {
  return path.slice(Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\')) + 1);
}

function describe(path: string, file: MemoryFile): FileInfo {
  const format = APP_FORMATS[file.kind];
  return {
    path,
    name: nameOf(path),
    size: file.size,
    modifiedMs: file.modifiedMs,
    info: {
      kind: file.kind,
      mainPart: {
        writer: 'word/document.xml',
        sheets: 'xl/workbook.xml',
        slides: 'ppt/presentation.xml',
      }[file.kind],
      mainContentType: `memory/${format.extension}`,
      partCount: 5,
      totalSize: file.size,
      hasMacros: file.hasMacros ?? false,
      isTemplate: false,
      externalLinks: 0,
      hyperlinks: 0,
      hasSignatures: false,
    },
  };
}

/**
 * A document engine with no Rust core behind it.
 *
 * It follows the same rules as the real engine for which formats open, but it
 * judges files by extension only and stores nothing but their size. It exists
 * so the interface can be tested and previewed in a browser.
 */
export function createMemoryEngine(
  files: MemoryFiles,
  now: () => number = Date.now,
): DocumentEngine {
  const inspect = async (path: string): Promise<FileInfo> => {
    const support = supportFor(path);
    const extension = extensionOf(path);
    if (support.support === 'converter') {
      throw new EngineError(
        'needs-converter',
        `Older .${extension} files need the optional converter, which is not available yet.`,
      );
    }
    if (support.support === 'planned') {
      throw new EngineError(
        'unsupported-format',
        `Office Zero cannot open .${extension} files yet.`,
      );
    }
    const file = files.get(path);
    if (!file) throw new EngineError('not-found', `${nameOf(path)} could not be found.`);
    if (support.support === 'unknown') {
      throw new EngineError(
        'unsupported-format',
        `${nameOf(path)} is not a document Office Zero can open.`,
      );
    }
    return describe(path, file);
  };

  return {
    inspect,
    writer: createMemoryWriter(files, inspect, now),
    async createBlank(kind, path) {
      const file: MemoryFile = {
        kind,
        size: 2048,
        modifiedMs: now(),
        ...(kind === 'writer' ? { document: clone(BLANK_WORD_DOCUMENT) } : {}),
      };
      files.set(path, file);
      return describe(path, file);
    },
    async saveCopy(source, destination) {
      const original = await inspect(source);
      if (source !== destination) {
        const stored = files.get(source);
        files.set(destination, {
          ...stored,
          kind: original.info.kind,
          size: original.size,
          modifiedMs: now(),
          hasMacros: original.info.hasMacros,
        });
      }
      return inspect(destination);
    },
  };
}

const clone = <T>(value: T): T => structuredClone(value);

/** Picture type and size in pixels from the first bytes, for PNG, GIF and JPEG. */
function pictureInfo(bytes: Uint8Array): { contentType: string; width: number; height: number } {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (bytes.length >= 24 && bytes[0] === 0x89 && bytes[1] === 0x50) {
    return { contentType: 'image/png', width: view.getUint32(16), height: view.getUint32(20) };
  }
  if (bytes.length >= 10 && bytes[0] === 0x47 && bytes[1] === 0x49) {
    return {
      contentType: 'image/gif',
      width: view.getUint16(6, true),
      height: view.getUint16(8, true),
    };
  }
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let at = 2;
    while (at + 9 < bytes.length && bytes[at] === 0xff) {
      const marker = bytes[at + 1]!;
      if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
        return {
          contentType: 'image/jpeg',
          width: view.getUint16(at + 7),
          height: view.getUint16(at + 5),
        };
      }
      at += 2 + view.getUint16(at + 2);
    }
  }
  throw new EngineError(
    'unsupported-format',
    'This is not a picture Office Zero can add. Use a PNG, JPEG, GIF or BMP file.',
  );
}

interface MemorySession {
  /** The document as opened. Like the real engine, block numbers always refer to it. */
  original: WordDocument;
  media: Map<string, Uint8Array>;
  next: number;
}

function original(target: MemorySession, src: number): Block {
  const found = target.original.body.find((block) => block.src === src);
  if (!found) throw new EngineError('io', `Block ${src} is not in the opened document.`);
  return found;
}

function createMemoryWriter(
  files: MemoryFiles,
  inspect: (path: string) => Promise<FileInfo>,
  now: () => number,
): WriterEngine {
  const sessions = new Map<number, MemorySession>();
  let nextHandle = 0;
  const session = (handle: number): MemorySession => {
    const found = sessions.get(handle);
    if (!found) throw new EngineError('io', 'This document is no longer open.');
    return found;
  };
  const start = (document: WordDocument, media: Map<string, Uint8Array>) => {
    nextHandle += 1;
    sessions.set(nextHandle, { original: clone(document), media: new Map(media), next: 1 });
    return nextHandle;
  };
  const added = (target: MemorySession, bytes: Uint8Array) => {
    const info = pictureInfo(bytes);
    const key = `new-media-${target.next}`;
    target.next += 1;
    target.media.set(key, bytes);
    return { key, ...info };
  };
  return {
    async open(path) {
      const file = await inspect(path);
      if (file.info.kind !== 'writer') {
        throw new EngineError('unsupported-format', `${file.name} is not a Word document.`);
      }
      const stored = files.get(path)!;
      const document = stored.document;
      if (!document) {
        throw new EngineError(
          'unsupported-format',
          `The browser preview cannot read what is in ${file.name}. Open it in the Office Zero desktop app.`,
        );
      }
      return {
        handle: start(document, stored.media ?? new Map()),
        file,
        document: clone(document),
      };
    },
    async create() {
      return {
        handle: start(BLANK_WORD_DOCUMENT, new Map()),
        file: null,
        document: clone(BLANK_WORD_DOCUMENT),
      };
    },
    async close(handle) {
      sessions.delete(handle);
    },
    async media(handle, name) {
      const bytes = session(handle).media.get(name);
      if (!bytes) throw new EngineError('io', 'A picture in this document could not be found.');
      return bytes;
    },
    async addImageFile(handle, path) {
      const stored = files.get(path);
      const bytes = stored?.media?.get('data');
      if (!bytes) throw new EngineError('not-found', `${nameOf(path)} could not be found.`);
      return added(session(handle), bytes);
    },
    async addImageData(handle, bytes) {
      return added(session(handle), bytes);
    },
    async save(handle, request, path) {
      const target = session(handle);
      const body: Block[] = request.body.map((block) =>
        block.t === 'verbatim' ? clone(original(target, block.src)) : clone(block),
      );
      const document: WordDocument = {
        ...clone(target.original),
        body,
        section: clone(request.section),
      };
      const size = 2048 + JSON.stringify(body).length;
      files.set(path, {
        kind: 'writer',
        size,
        modifiedMs: now(),
        document,
        media: new Map(target.media),
      });
      return inspect(path);
    },
  };
}
