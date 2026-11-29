import { invoke } from '@tauri-apps/api/core';
import { getCurrentWebview } from '@tauri-apps/api/webview';
import { getCurrentWindow } from '@tauri-apps/api/window';
import { open, save } from '@tauri-apps/plugin-dialog';
import {
  APP_FORMATS,
  OPEN_EXTENSIONS,
  createTauriEngine,
  extensionOf,
  type Invoke,
} from '@office-zero/engine-client';
import {
  LOCAL_ONLY_SYNC,
  decodeLaunchRequests,
  encodeLaunchRequest,
  type Platform,
  type Unsubscribe,
} from './types';

/** Event the Rust side emits when a second launch hands its files to this window. */
const OPEN_PATHS_EVENT = 'office-zero://open-paths';

/** Turns a promise of an unlisten function into one that can be called at once. */
function unsubscribeWhenReady(pending: Promise<Unsubscribe>): Unsubscribe {
  let cancelled = false;
  let unlisten: Unsubscribe | undefined;
  void pending.then((ready) => {
    if (cancelled) ready();
    else unlisten = ready;
  });
  return () => {
    cancelled = true;
    unlisten?.();
  };
}

/** The Platform for the Windows desktop app: Tauri commands backed by the Rust core. */
export function createTauriPlatform(): Platform {
  const appWindow = getCurrentWindow();
  const openFilters = [
    { name: 'Office documents', extensions: [...OPEN_EXTENSIONS] },
    ...Object.values(APP_FORMATS).map((format) => ({
      name: `${format.fileTypeName}s`,
      extensions: [...format.openExtensions],
    })),
  ];

  // One close listener for the window: Tauri closes the window as soon as any
  // listener returns without preventing it, so guards and handlers run here in turn.
  const guards = new Set<() => Promise<boolean> | boolean>();
  const handlers = new Set<() => Promise<void> | void>();
  let listening: Promise<Unsubscribe> | null = null;
  let forced = false;
  const runHandlers = async () => {
    for (const handler of handlers) {
      try {
        await handler();
      } catch {
        // Closing goes ahead even if tidying up fails.
      }
    }
  };
  const listen = () => {
    listening ??= appWindow.onCloseRequested(async (event) => {
      if (!forced) {
        for (const guard of guards) {
          if (!(await guard())) {
            event.preventDefault();
            return;
          }
        }
      }
      await runHandlers();
    });
  };

  return {
    kind: 'desktop',
    engine: createTauriEngine(invoke as Invoke),
    sync: LOCAL_ONLY_SYNC,
    dialogs: {
      async openFiles(options) {
        const picked = await open({
          multiple: true,
          directory: false,
          defaultPath: options?.defaultFolder,
          filters: openFilters,
        });
        if (picked === null) return [];
        return Array.isArray(picked) ? picked : [picked];
      },
      async saveFile({ kind, defaultName, defaultFolder }) {
        const format = APP_FORMATS[kind];
        // Keep the file's own extension (.docm, .xltx and so on): a copy is byte for byte.
        const named = extensionOf(defaultName);
        const extension = format.openExtensions.includes(named) ? named : format.extension;
        const separator = defaultFolder?.includes('\\') ? '\\' : '/';
        return save({
          defaultPath: defaultFolder ? `${defaultFolder}${separator}${defaultName}` : defaultName,
          filters: [{ name: format.fileTypeName, extensions: [extension] }],
        });
      },
      async openPicture(options) {
        const picked = await open({
          multiple: false,
          directory: false,
          defaultPath: options?.defaultFolder,
          filters: [{ name: 'Pictures', extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp'] }],
        });
        return typeof picked === 'string' ? picked : null;
      },
      async savePdf({ defaultName, defaultFolder }) {
        const separator = defaultFolder?.includes('\\') ? '\\' : '/';
        return save({
          defaultPath: defaultFolder ? `${defaultFolder}${separator}${defaultName}` : defaultName,
          filters: [{ name: 'PDF', extensions: ['pdf'] }],
        });
      },
    },
    storage: {
      read: (key) => invoke<string | null>('kv_read', { key }),
      write: (key, value) => invoke<void>('kv_write', { key, value }),
      remove: (key) => invoke<void>('kv_remove', { key }),
      list: (prefix) => invoke<string[]>('kv_list', { prefix }),
    },
    files: {
      exists: (paths) => invoke<boolean[]>('paths_exist', { paths }),
    },
    window: {
      label: appWindow.label,
      hasControls: true,
      canOpenWindows: true,
      minimize: () => appWindow.minimize(),
      toggleMaximize: () => appWindow.toggleMaximize(),
      close: () => appWindow.close(),
      setTitle: (title) => appWindow.setTitle(title),
      openWindow: (request) => invoke<void>('open_window', { query: encodeLaunchRequest(request) }),
      onBeforeClose(handler) {
        handlers.add(handler);
        listen();
        return () => handlers.delete(handler);
      },
      onCloseRequest(guard) {
        guards.add(guard);
        listen();
        return () => guards.delete(guard);
      },
      async forceClose() {
        forced = true;
        await appWindow.close();
      },
    },
    launch: {
      async initialRequests() {
        const fromUrl = decodeLaunchRequests(window.location.search);
        const fromCommandLine = await invoke<string[]>('take_launch_paths');
        return [...fromUrl, ...fromCommandLine.map((path) => ({ type: 'open' as const, path }))];
      },
      onOpenPaths(handler) {
        return unsubscribeWhenReady(
          // Listen on this window only: a global listener would also hear files meant for others.
          appWindow.listen<string[]>(OPEN_PATHS_EVENT, (event) => handler(event.payload)),
        );
      },
      onFileDrag(handler) {
        return unsubscribeWhenReady(
          getCurrentWebview().onDragDropEvent((event) => {
            const payload = event.payload;
            if (payload.type === 'enter') handler({ type: 'enter' });
            else if (payload.type === 'leave') handler({ type: 'leave' });
            else if (payload.type === 'drop') handler({ type: 'drop', paths: payload.paths });
          }),
        );
      },
    },
  };
}
