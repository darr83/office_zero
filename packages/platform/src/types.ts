import type { AppKind, DocumentEngine } from '@office-zero/engine-client';

/** Something the app was asked to do when it started or while it was running. */
export type LaunchRequest = { type: 'open'; path: string } | { type: 'new'; kind: AppKind };

export interface OpenDialogOptions {
  /** Folder the dialog starts in. */
  defaultFolder?: string;
}

export interface SaveDialogOptions {
  kind: AppKind;
  /** Suggested file name, with its extension. */
  defaultName: string;
  defaultFolder?: string;
}

export interface ExportDialogOptions {
  /** Suggested file name, with its extension. */
  defaultName: string;
  defaultFolder?: string;
}

/** Native file pickers. */
export interface Dialogs {
  /** Asks for documents to open. Resolves to an empty list if cancelled. */
  openFiles(options?: OpenDialogOptions): Promise<string[]>;
  /** Asks where to save. Resolves to `null` if cancelled. */
  saveFile(options: SaveDialogOptions): Promise<string | null>;
  /** Asks for a picture to insert. Resolves to `null` if cancelled. */
  openPicture(options?: OpenDialogOptions): Promise<string | null>;
  /** Asks where to save a PDF. Resolves to `null` if cancelled. */
  savePdf(options: ExportDialogOptions): Promise<string | null>;
}

/**
 * Small durable values: preferences, the recent-files list, recovery state.
 * Keys use lower-case letters, digits, `-` and `.` only.
 */
export interface Storage {
  read(key: string): Promise<string | null>;
  write(key: string, value: string): Promise<void>;
  remove(key: string): Promise<void>;
  /** Keys starting with `prefix`, sorted. */
  list(prefix: string): Promise<string[]>;
}

export interface FileSystem {
  /** Whether each path still exists, in the same order. */
  exists(paths: string[]): Promise<boolean[]>;
}

export type FileDragEvent =
  { type: 'enter' } | { type: 'leave' } | { type: 'drop'; paths: string[] };

export type Unsubscribe = () => void;

/** The window this interface is running in. */
export interface AppWindow {
  /** Stable name of this window: `main`, or `doc-…` for a document window. */
  readonly label: string;
  /** True when the interface draws its own minimise, maximise and close buttons. */
  readonly hasControls: boolean;
  /** True when a document can be opened in a window of its own. */
  readonly canOpenWindows: boolean;
  minimize(): Promise<void>;
  toggleMaximize(): Promise<void>;
  close(): Promise<void>;
  setTitle(title: string): Promise<void>;
  /** Opens another window that starts with `request`. */
  openWindow(request: LaunchRequest): Promise<void>;
  /** Runs `handler` just before this window closes. */
  onBeforeClose(handler: () => Promise<void> | void): Unsubscribe;
  /**
   * Asks `guard` before the window closes; it resolves to false to keep the
   * window open, for example while the user decides about unsaved changes.
   */
  onCloseRequest(guard: () => Promise<boolean> | boolean): Unsubscribe;
  /** Closes the window without asking the guards again. */
  forceClose(): Promise<void>;
}

/** How files reach the app from outside it. */
export interface Launch {
  /** Requests this window was started with: files from Explorer, or a new document. */
  initialRequests(): Promise<LaunchRequest[]>;
  /** Files handed over later, when the app is asked to open them while running. */
  onOpenPaths(handler: (paths: string[]) => void): Unsubscribe;
  /** Files dragged over or dropped on the window. */
  onFileDrag(handler: (event: FileDragEvent) => void): Unsubscribe;
}

/**
 * Where documents can be kept in step with other devices.
 *
 * Phase 1 ships the local-only provider. The interface exists now so a sync
 * service can be added later without changing the applications.
 */
export interface SyncProvider {
  readonly id: string;
  /** False for the local-only provider: nothing ever leaves this computer. */
  readonly available: boolean;
}

/**
 * Everything the interface needs from the operating system.
 *
 * The applications never touch files or the OS directly; they ask a Platform.
 */
export interface Platform {
  readonly kind: 'desktop' | 'browser';
  readonly dialogs: Dialogs;
  readonly storage: Storage;
  readonly files: FileSystem;
  readonly window: AppWindow;
  readonly launch: Launch;
  readonly sync: SyncProvider;
  readonly engine: DocumentEngine;
}

export const LOCAL_ONLY_SYNC: SyncProvider = { id: 'local', available: false };

/** Encodes a launch request as a URL query string, and back. */
export function encodeLaunchRequest(request: LaunchRequest): string {
  const params = new URLSearchParams();
  if (request.type === 'open') params.set('open', request.path);
  else params.set('new', request.kind);
  return params.toString();
}

export function decodeLaunchRequests(query: string): LaunchRequest[] {
  const params = new URLSearchParams(query);
  const requests: LaunchRequest[] = [];
  for (const path of params.getAll('open')) {
    if (path) requests.push({ type: 'open', path });
  }
  const kind = params.get('new');
  if (kind === 'writer' || kind === 'sheets' || kind === 'slides') {
    requests.push({ type: 'new', kind });
  }
  return requests;
}
