import {
  APP_FORMATS,
  MemoryFiles,
  OPEN_EXTENSIONS,
  createMemoryEngine,
  supportFor,
} from '@office-zero/engine-client';
import {
  LOCAL_ONLY_SYNC,
  decodeLaunchRequests,
  encodeLaunchRequest,
  type FileDragEvent,
  type LaunchRequest,
  type Platform,
  type Storage,
} from './types';

/** A Storage kept in a Map, or in the browser's localStorage when given one. */
export function createMemoryStorage(
  backing?: globalThis.Storage,
  prefix = 'office-zero:',
): Storage {
  const map = new Map<string, string>();
  return {
    async read(key) {
      return backing ? backing.getItem(prefix + key) : (map.get(key) ?? null);
    },
    async write(key, value) {
      if (backing) backing.setItem(prefix + key, value);
      else map.set(key, value);
    },
    async remove(key) {
      if (backing) backing.removeItem(prefix + key);
      else map.delete(key);
    },
    async list(keyPrefix) {
      const keys: string[] = [];
      if (backing) {
        for (let index = 0; index < backing.length; index += 1) {
          const key = backing.key(index);
          if (key?.startsWith(prefix + keyPrefix)) keys.push(key.slice(prefix.length));
        }
      } else {
        for (const key of map.keys()) if (key.startsWith(keyPrefix)) keys.push(key);
      }
      return keys.sort();
    },
  };
}

export interface MemoryPlatformOptions {
  files?: MemoryFiles;
  storage?: Storage;
  /** Requests the window starts with. */
  initialRequests?: LaunchRequest[];
  /** What the open dialog returns. Defaults to cancelling. */
  pickFiles?: () => Promise<string[]>;
  /** What the save dialog returns. Defaults to `/Documents/<name>`. */
  pickSavePath?: (defaultName: string) => Promise<string | null>;
  label?: string;
}

export interface MemoryPlatform extends Platform {
  readonly memoryFiles: MemoryFiles;
  /** Test hooks that play the part of the operating system. */
  readonly simulate: {
    openPaths(paths: string[]): void;
    fileDrag(event: FileDragEvent): void;
    beforeClose(): Promise<void>;
  };
  readonly openedWindows: LaunchRequest[];
  readonly titles: string[];
}

/** A Platform with nothing native behind it, for tests. */
export function createMemoryPlatform(options: MemoryPlatformOptions = {}): MemoryPlatform {
  const files = options.files ?? new MemoryFiles();
  const openPathHandlers = new Set<(paths: string[]) => void>();
  const dragHandlers = new Set<(event: FileDragEvent) => void>();
  const closeHandlers = new Set<() => Promise<void> | void>();
  const openedWindows: LaunchRequest[] = [];
  const titles: string[] = [];

  return {
    kind: 'browser',
    memoryFiles: files,
    openedWindows,
    titles,
    engine: createMemoryEngine(files),
    storage: options.storage ?? createMemoryStorage(),
    sync: LOCAL_ONLY_SYNC,
    files: {
      async exists(paths) {
        return paths.map((path) => files.has(path));
      },
    },
    dialogs: {
      openFiles: () => (options.pickFiles ? options.pickFiles() : Promise.resolve([])),
      saveFile: ({ defaultName, defaultFolder }) =>
        options.pickSavePath
          ? options.pickSavePath(defaultName)
          : Promise.resolve(`${defaultFolder ?? '/Documents'}/${defaultName}`),
    },
    window: {
      label: options.label ?? 'main',
      hasControls: false,
      canOpenWindows: true,
      async minimize() {},
      async toggleMaximize() {},
      async close() {},
      async setTitle(title) {
        titles.push(title);
      },
      async openWindow(request) {
        openedWindows.push(request);
      },
      onBeforeClose(handler) {
        closeHandlers.add(handler);
        return () => closeHandlers.delete(handler);
      },
    },
    launch: {
      async initialRequests() {
        return options.initialRequests ?? [];
      },
      onOpenPaths(handler) {
        openPathHandlers.add(handler);
        return () => openPathHandlers.delete(handler);
      },
      onFileDrag(handler) {
        dragHandlers.add(handler);
        return () => dragHandlers.delete(handler);
      },
    },
    simulate: {
      openPaths(paths) {
        for (const handler of openPathHandlers) handler(paths);
      },
      fileDrag(event) {
        for (const handler of dragHandlers) handler(event);
      },
      async beforeClose() {
        for (const handler of closeHandlers) await handler();
      },
    },
  };
}

/**
 * The Platform used when the interface runs in an ordinary browser tab.
 *
 * This is a preview for development and automated tests, not a product: there
 * is no Rust core in the browser until the WebAssembly build (Phase 7), so
 * files are judged by their extension and nothing is written to disk.
 */
export function createBrowserPlatform(target: Window = window): Platform {
  const files = new MemoryFiles();
  const base = createMemoryPlatform({
    files,
    storage: createMemoryStorage(target.localStorage),
    initialRequests: decodeLaunchRequests(target.location.search),
  });

  const register = (picked: Iterable<File>): string[] => {
    const paths: string[] = [];
    for (const file of picked) {
      const support = supportFor(file.name);
      const path = `/Picked/${file.name}`;
      if (support.support === 'native') {
        files.set(path, { kind: support.kind, size: file.size, modifiedMs: file.lastModified });
      }
      paths.push(path);
    }
    return paths;
  };

  const pickFiles = (): Promise<string[]> =>
    new Promise((resolve) => {
      const input = target.document.createElement('input');
      input.type = 'file';
      input.multiple = true;
      input.accept = OPEN_EXTENSIONS.map((extension) => `.${extension}`).join(',');
      input.addEventListener('change', () => resolve(register(input.files ?? [])));
      input.addEventListener('cancel', () => resolve([]));
      input.click();
    });

  return {
    ...base,
    dialogs: {
      openFiles: pickFiles,
      async saveFile({ defaultName, kind }) {
        const extension = APP_FORMATS[kind].extension;
        const name = defaultName.endsWith(`.${extension}`)
          ? defaultName
          : `${defaultName}.${extension}`;
        return `/Documents/${name}`;
      },
    },
    window: {
      ...base.window,
      async setTitle(title) {
        target.document.title = title;
      },
      async openWindow(request) {
        target.open(`${target.location.pathname}?${encodeLaunchRequest(request)}`, '_blank');
      },
      onBeforeClose(handler) {
        const listener = () => void handler();
        target.addEventListener('pagehide', listener);
        return () => target.removeEventListener('pagehide', listener);
      },
    },
    launch: {
      ...base.launch,
      onFileDrag(handler) {
        let depth = 0;
        const hasFiles = (event: DragEvent) => event.dataTransfer?.types.includes('Files') ?? false;
        const onEnter = (event: DragEvent) => {
          if (!hasFiles(event)) return;
          depth += 1;
          if (depth === 1) handler({ type: 'enter' });
        };
        const onOver = (event: DragEvent) => {
          if (hasFiles(event)) event.preventDefault();
        };
        const onLeave = (event: DragEvent) => {
          if (!hasFiles(event)) return;
          depth = Math.max(0, depth - 1);
          if (depth === 0) handler({ type: 'leave' });
        };
        const onDrop = (event: DragEvent) => {
          if (!hasFiles(event)) return;
          event.preventDefault();
          depth = 0;
          handler({ type: 'drop', paths: register(event.dataTransfer?.files ?? []) });
        };
        target.addEventListener('dragenter', onEnter);
        target.addEventListener('dragover', onOver);
        target.addEventListener('dragleave', onLeave);
        target.addEventListener('drop', onDrop);
        return () => {
          target.removeEventListener('dragenter', onEnter);
          target.removeEventListener('dragover', onOver);
          target.removeEventListener('dragleave', onLeave);
          target.removeEventListener('drop', onDrop);
        };
      },
    },
  };
}
