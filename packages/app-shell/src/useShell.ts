import { systemPrefersDark, watchSystemTheme } from '@office-zero/design-system';
import { EngineError, type AppKind } from '@office-zero/engine-client';
import type { Platform } from '@office-zero/platform';
import {
  endSession,
  folderOf,
  loadRecent,
  removeRecent,
  resolveTheme,
  savePreferences,
  saveRecent,
  saveSession,
  startAutosave,
  takeCrashedSessions,
  togglePinned,
  touchRecent,
  type Preferences,
  type RecentFile,
  type SessionDocument,
} from '@office-zero/shared-services';
import { useCallback, useEffect, useMemo, useReducer, useRef, useState } from 'react';
import { INITIAL_STATE, shellReducer, suggestedFileName, type OpenDocument } from './state';

function toSessionDocuments(documents: readonly OpenDocument[]): SessionDocument[] {
  return documents.map((document) => ({
    kind: document.kind,
    title: document.title,
    path: document.file?.path ?? null,
  }));
}

/**
 * Everything the shell does, behind one hook: which documents are open, the
 * commands that act on them, preferences, recent files and crash recovery.
 *
 * All contact with the outside world goes through the Platform it is given.
 */
export function useShell(platform: Platform, initialPreferences: Preferences) {
  const { storage, engine, dialogs } = platform;
  const windowLabel = platform.window.label;

  const [state, dispatch] = useReducer(shellReducer, INITIAL_STATE);
  const [preferences, setPreferences] = useState(initialPreferences);
  const [recent, setRecent] = useState<RecentFile[]>([]);
  const [missing, setMissing] = useState<ReadonlySet<string>>(() => new Set());
  const [recovery, setRecovery] = useState<SessionDocument[] | null>(null);
  const [ready, setReady] = useState(false);
  const [systemDark, setSystemDark] = useState(() => systemPrefersDark());
  const [dragging, setDragging] = useState(false);

  // The latest documents, for callbacks that outlive the render that made them.
  const documentsRef = useRef(state.documents);
  useEffect(() => {
    documentsRef.current = state.documents;
  }, [state.documents]);

  const theme = resolveTheme(preferences.theme, systemDark);
  useEffect(() => watchSystemTheme(setSystemDark), []);

  const reportError = useCallback((error: unknown) => {
    dispatch({ type: 'notify', tone: 'danger', text: EngineError.from(error).message });
  }, []);

  /**
   * Changes the recent-files list. The stored list is read first because
   * another window may have added to it since this one last looked.
   */
  const updateRecent = useCallback(
    async (change: (files: RecentFile[]) => RecentFile[]) => {
      try {
        const next = change(await loadRecent(storage));
        await saveRecent(storage, next);
        setRecent(next);
      } catch {
        dispatch({
          type: 'notify',
          tone: 'warning',
          text: 'The recent files list could not be saved.',
        });
      }
    },
    [storage],
  );

  const openPaths = useCallback(
    async (paths: readonly string[]) => {
      for (const path of paths) {
        try {
          const file = await engine.inspect(path);
          dispatch({ type: 'opened', file });
          await updateRecent((files) =>
            touchRecent(files, { path: file.path, kind: file.info.kind }, Date.now()),
          );
        } catch (error) {
          const problem = EngineError.from(error);
          if (problem.code === 'not-found') setMissing((known) => new Set(known).add(path));
          reportError(problem);
        }
      }
    },
    [engine, reportError, updateRecent],
  );

  const openWithDialog = useCallback(
    async (folder?: string) => {
      try {
        await openPaths(await dialogs.openFiles({ defaultFolder: folder }));
      } catch (error) {
        reportError(error);
      }
    },
    [dialogs, openPaths, reportError],
  );

  const newDocument = useCallback((kind: AppKind, title?: string) => {
    dispatch({ type: 'new', kind, title });
  }, []);

  /** Saves a blank document for the first time, or saves a copy of an opened file. */
  const save = useCallback(
    async (id: string) => {
      const document = documentsRef.current.find((candidate) => candidate.id === id);
      if (!document) return;
      try {
        const lastUsed = recent[0] ? folderOf(recent[0].path) : undefined;
        const path = await dialogs.saveFile({
          kind: document.kind,
          defaultName: suggestedFileName(document),
          defaultFolder: document.file ? folderOf(document.file.path) : lastUsed,
        });
        if (!path) return;
        const file = document.file
          ? await engine.saveCopy(document.file.path, path)
          : await engine.createBlank(document.kind, path);
        dispatch({ type: 'saved', id, file });
        setMissing((known) => {
          if (!known.has(file.path)) return known;
          const next = new Set(known);
          next.delete(file.path);
          return next;
        });
        await updateRecent((files) =>
          touchRecent(files, { path: file.path, kind: file.info.kind }, Date.now()),
        );
      } catch (error) {
        reportError(error);
      }
    },
    [dialogs, engine, recent, reportError, updateRecent],
  );

  const closeDocument = useCallback((id: string) => dispatch({ type: 'close', id }), []);
  const activate = useCallback((id: string | null) => dispatch({ type: 'activate', id }), []);
  const setZoom = useCallback(
    (id: string, zoom: number) => dispatch({ type: 'zoom', id, zoom }),
    [],
  );
  const dismissNotice = useCallback((id: string) => dispatch({ type: 'dismiss', id }), []);

  /** Opens a saved file in a window of its own and closes it in this one. */
  const moveToNewWindow = useCallback(
    async (id: string) => {
      const document = documentsRef.current.find((candidate) => candidate.id === id);
      if (!document?.file) return;
      try {
        await platform.window.openWindow({ type: 'open', path: document.file.path });
        dispatch({ type: 'close', id });
      } catch (error) {
        reportError(error);
      }
    },
    [platform.window, reportError],
  );

  const togglePin = useCallback(
    (path: string) => void updateRecent((files) => togglePinned(files, path)),
    [updateRecent],
  );

  const forgetRecent = useCallback(
    (path: string) => void updateRecent((files) => removeRecent(files, path)),
    [updateRecent],
  );

  const changePreferences = useCallback(
    (change: Partial<Preferences>) => {
      setPreferences((current) => {
        const next = { ...current, ...change };
        void savePreferences(storage, next).catch(() => {
          dispatch({ type: 'notify', tone: 'warning', text: 'Your settings could not be saved.' });
        });
        return next;
      });
    },
    [storage],
  );

  const restoreRecovered = useCallback(async () => {
    const documents = recovery ?? [];
    setRecovery(null);
    for (const document of documents) {
      if (document.path === null) newDocument(document.kind, document.title);
      else await openPaths([document.path]);
    }
  }, [newDocument, openPaths, recovery]);

  const discardRecovered = useCallback(() => setRecovery(null), []);

  // Start-up, exactly once: stored state, anything left by a crash, then what
  // this window was launched to do.
  const started = useRef(false);
  useEffect(() => {
    if (started.current) return;
    started.current = true;
    void (async () => {
      try {
        setRecent(await loadRecent(storage));
        if (windowLabel === 'main') {
          const crashed = await takeCrashedSessions(storage);
          if (crashed.length > 0) setRecovery(crashed);
        }
      } catch (error) {
        reportError(error);
      }
      setReady(true);
      try {
        for (const request of await platform.launch.initialRequests()) {
          if (request.type === 'open') await openPaths([request.path]);
          else newDocument(request.kind);
        }
      } catch (error) {
        reportError(error);
      }
    })();
  }, [newDocument, openPaths, platform.launch, reportError, storage, windowLabel]);

  // Recovery state: saved on every change and on the autosave timer, and
  // cleared when the window closes normally.
  useEffect(() => {
    if (!ready) return;
    void saveSession(storage, windowLabel, toSessionDocuments(state.documents), Date.now()).catch(
      () => {},
    );
  }, [ready, state.documents, storage, windowLabel]);

  useEffect(() => {
    if (!ready) return;
    const autosave = startAutosave(preferences.autosaveSeconds, () =>
      saveSession(storage, windowLabel, toSessionDocuments(documentsRef.current), Date.now()),
    );
    return () => autosave.stop();
  }, [preferences.autosaveSeconds, ready, storage, windowLabel]);

  useEffect(
    () => platform.window.onBeforeClose(() => endSession(storage, windowLabel)),
    [platform.window, storage, windowLabel],
  );

  // Files handed over by the system while running, and files dropped on the window.
  useEffect(
    () => platform.launch.onOpenPaths((paths) => void openPaths(paths)),
    [openPaths, platform.launch],
  );

  useEffect(
    () =>
      platform.launch.onFileDrag((event) => {
        setDragging(event.type === 'enter');
        if (event.type === 'drop') void openPaths(event.paths);
      }),
    [openPaths, platform.launch],
  );

  // Find out which recent files have gone missing.
  useEffect(() => {
    let cancelled = false;
    const paths = recent.map((file) => file.path);
    if (paths.length === 0) return;
    void platform.files
      .exists(paths)
      .then((found) => {
        if (cancelled) return;
        setMissing(new Set(paths.filter((_, index) => found[index] === false)));
      })
      .catch(() => {});
    return () => {
      cancelled = true;
    };
  }, [platform.files, recent]);

  const active = useMemo(
    () => state.documents.find((document) => document.id === state.activeId),
    [state.activeId, state.documents],
  );

  return {
    state,
    active,
    preferences,
    theme,
    recent,
    missing,
    recovery,
    dragging,
    commands: {
      newDocument,
      openPaths,
      openWithDialog,
      save,
      closeDocument,
      activate,
      setZoom,
      moveToNewWindow,
      togglePin,
      forgetRecent,
      changePreferences,
      restoreRecovered,
      discardRecovered,
      dismissNotice,
    },
  };
}

export type Shell = ReturnType<typeof useShell>;
