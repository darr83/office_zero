import type { WriterEngine } from './word';

/** The three Office Zero applications. */
export type AppKind = 'writer' | 'sheets' | 'slides';

export const APP_KINDS: readonly AppKind[] = ['writer', 'sheets', 'slides'];

/** What the Rust core found in a package, without interpreting its content. */
export interface PackageInfo {
  kind: AppKind;
  mainPart: string;
  mainContentType: string;
  partCount: number;
  /** Uncompressed size of all parts, in bytes. */
  totalSize: number;
  hasMacros: boolean;
  isTemplate: boolean;
  /** Links to outside content other than plain hyperlinks. Never followed automatically. */
  externalLinks: number;
  hyperlinks: number;
  hasSignatures: boolean;
}

/** A document file on disk and what it contains. */
export interface FileInfo {
  path: string;
  name: string;
  /** Size on disk, in bytes. */
  size: number;
  /** Last modified time in milliseconds since the Unix epoch, when known. */
  modifiedMs: number | null;
  info: PackageInfo;
}

export type EngineErrorCode =
  /** The file does not exist or cannot be reached. */
  | 'not-found'
  /** A format Office Zero does not open yet. */
  | 'unsupported-format'
  /** A legacy .doc, .xls or .ppt file, which needs the optional converter. */
  | 'needs-converter'
  /** The file is damaged or is not what its extension says. */
  | 'invalid-file'
  /** The file is larger than the safety limits allow. */
  | 'too-large'
  /** The file could not be read or written. */
  | 'io';

const ERROR_CODES: readonly EngineErrorCode[] = [
  'not-found',
  'unsupported-format',
  'needs-converter',
  'invalid-file',
  'too-large',
  'io',
];

/** An error from the document engine, with a message that is safe to show. */
export class EngineError extends Error {
  readonly code: EngineErrorCode;

  constructor(code: EngineErrorCode, message: string) {
    super(message);
    this.name = 'EngineError';
    this.code = code;
  }

  /** Turns whatever a bridge call rejected with into an EngineError. */
  static from(error: unknown): EngineError {
    if (error instanceof EngineError) return error;
    if (typeof error === 'object' && error !== null) {
      const { code, message } = error as { code?: unknown; message?: unknown };
      if (typeof message === 'string') {
        const known = ERROR_CODES.find((candidate) => candidate === code);
        return new EngineError(known ?? 'io', message);
      }
    }
    return new EngineError('io', typeof error === 'string' ? error : 'Something went wrong.');
  }
}

/**
 * The typed bridge to the document core.
 *
 * On desktop this calls the Rust core through Tauri. It identifies files,
 * creates blank documents, saves unchanged copies, and opens Word documents
 * for editing. Sheets and Slides content arrives with their editors.
 */
export interface DocumentEngine {
  /** Reading and editing Word documents. */
  readonly writer: WriterEngine;
  /** Opens a file far enough to say what it is and what it contains. */
  inspect(path: string): Promise<FileInfo>;
  /** Writes a new blank document of the given kind to `path`. */
  createBlank(kind: AppKind, path: string): Promise<FileInfo>;
  /** Writes an unchanged copy of `source` to `destination`. */
  saveCopy(source: string, destination: string): Promise<FileInfo>;
}
