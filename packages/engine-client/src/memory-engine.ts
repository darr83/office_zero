import { APP_FORMATS, extensionOf, supportFor } from './formats';
import { EngineError, type AppKind, type DocumentEngine, type FileInfo } from './types';

export interface MemoryFile {
  kind: AppKind;
  size: number;
  modifiedMs: number;
  hasMacros?: boolean;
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
    async createBlank(kind, path) {
      const file: MemoryFile = { kind, size: 2048, modifiedMs: now() };
      files.set(path, file);
      return describe(path, file);
    },
    async saveCopy(source, destination) {
      const original = await inspect(source);
      if (source !== destination) {
        files.set(destination, {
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
