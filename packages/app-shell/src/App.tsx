import { applyTheme } from '@office-zero/design-system';
import { APP_FORMATS } from '@office-zero/engine-client';
import type { Platform } from '@office-zero/platform';
import { folderOf, formatBytes, type Preferences } from '@office-zero/shared-services';
import { HomeScreen } from '@office-zero/home';
import { SheetsWorkspace } from '@office-zero/sheets';
import { SlidesWorkspace } from '@office-zero/slides';
import {
  Backstage,
  Notice,
  Ribbon,
  StatusBar,
  TitleBar,
  ZOOM_STEP,
  clampZoom,
  type BackstageAction,
  type RibbonTab,
  type WindowActions,
} from '@office-zero/ui';
import { WriterEditor, useWriter, type WriterUi } from '@office-zero/writer';
import {
  AppWindow,
  FolderOpen,
  Monitor,
  Moon,
  RotateCcw,
  Save,
  SaveAll,
  Sun,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { useEffect, useMemo, useState } from 'react';
import { AboutDialog, SettingsDialog, UnsavedDialog } from './dialogs';
import { windowTitle, type OpenDocument } from './state';
import { useShell, type Shell } from './useShell';

export interface AppProps {
  platform: Platform;
  /** Preferences loaded before the first render, so the right theme shows at once. */
  initialPreferences: Preferences;
  version: string;
}

/** The whole interface for one window: the home screen or one open document. */
export function App({ platform, initialPreferences, version }: AppProps) {
  const shell = useShell(platform, initialPreferences);
  const { state, active, theme, commands } = shell;
  const [dialog, setDialog] = useState<'settings' | 'about' | null>(null);

  useEffect(() => applyTheme(theme), [theme]);

  useEffect(() => {
    void platform.window.setTitle(windowTitle(active)).catch(() => {});
  }, [active, platform.window]);

  const windowActions = useMemo<WindowActions | undefined>(() => {
    if (!platform.window.hasControls) return undefined;
    return {
      minimize: () => void platform.window.minimize(),
      toggleMaximize: () => void platform.window.toggleMaximize(),
      close: () => void platform.window.close(),
    };
  }, [platform.window]);

  // Keyboard shortcuts, and on desktop the browser habits that make no sense in an app.
  useEffect(() => {
    const desktop = platform.kind === 'desktop';
    const onKeyDown = (event: KeyboardEvent) => {
      const key = event.key.toLowerCase();
      if (desktop && (key === 'f5' || (event.ctrlKey && key === 'r'))) {
        event.preventDefault();
        return;
      }
      if (!event.ctrlKey || event.altKey) return;
      if (key === 'o') {
        event.preventDefault();
        void commands.openWithDialog();
      } else if (key === 'n') {
        event.preventDefault();
        commands.newDocument(active?.kind ?? 'writer');
      } else if (key === 's' && active) {
        event.preventDefault();
        if (active.writer) {
          if (event.shiftKey) void commands.save(active.id);
          else void commands.saveInPlace(active.id);
        } else if (event.shiftKey || !active.file) {
          void commands.save(active.id);
        }
      } else if (key === 'w' && active) {
        event.preventDefault();
        commands.closeDocument(active.id);
      }
    };
    const onContextMenu = (event: MouseEvent) => {
      const target = event.target;
      if (desktop && !(target instanceof HTMLInputElement)) event.preventDefault();
    };
    window.addEventListener('keydown', onKeyDown);
    window.addEventListener('contextmenu', onContextMenu);
    return () => {
      window.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('contextmenu', onContextMenu);
    };
  }, [active, commands, platform.kind]);

  const notices = state.notices.map((notice) => (
    <Notice key={notice.id} tone={notice.tone} onDismiss={() => commands.dismissNotice(notice.id)}>
      {notice.text}
    </Notice>
  ));

  return (
    <>
      {active?.writer ? (
        <WriterDocumentView
          key={active.id}
          document={active}
          shell={shell}
          platform={platform}
          canOpenWindows={platform.window.canOpenWindows}
          windowActions={windowActions}
          notices={notices}
        />
      ) : active ? (
        <DocumentView
          key={active.id}
          document={active}
          shell={shell}
          canOpenWindows={platform.window.canOpenWindows}
          windowActions={windowActions}
          notices={notices}
        />
      ) : (
        <div className="oz-shell-home">
          <HomeScreen
            recent={shell.recent}
            missing={shell.missing}
            openDocuments={state.documents}
            recovery={shell.recovery}
            theme={theme}
            now={Date.now()}
            onNew={(kind) => commands.newDocument(kind)}
            onOpen={(folder) => void commands.openWithDialog(folder)}
            onOpenRecent={(path) => void commands.openPaths([path])}
            onTogglePin={commands.togglePin}
            onRemoveRecent={commands.forgetRecent}
            onActivate={commands.activate}
            onToggleTheme={() =>
              commands.changePreferences({ theme: theme === 'dark' ? 'light' : 'dark' })
            }
            onSettings={() => setDialog('settings')}
            onAbout={() => setDialog('about')}
            onRestore={() => void commands.restoreRecovered()}
            onDiscardRecovery={commands.discardRecovered}
            windowActions={windowActions}
          />
          {notices.length > 0 ? <div className="oz-shell-home-notices">{notices}</div> : null}
        </div>
      )}
      {shell.dragging ? (
        <div className="oz-shell-drop" aria-hidden="true">
          <div>Drop files to open them</div>
        </div>
      ) : null}
      {dialog === 'settings' ? (
        <SettingsDialog
          preferences={shell.preferences}
          onChange={commands.changePreferences}
          onClose={() => setDialog(null)}
        />
      ) : null}
      {dialog === 'about' ? (
        <AboutDialog version={version} onClose={() => setDialog(null)} />
      ) : null}
      {shell.unsaved ? (
        <UnsavedDialog
          title={state.documents.find((d) => d.id === shell.unsaved?.id)?.title ?? 'this document'}
          onChoose={(choice) => void commands.resolveUnsaved(choice)}
        />
      ) : null}
    </>
  );
}

interface DocumentViewProps {
  document: OpenDocument;
  shell: Shell;
  canOpenWindows: boolean;
  windowActions?: WindowActions;
  notices: React.ReactNode;
  /** For a Writer document: its editor's ribbon, panels and status. */
  writer?: WriterUi;
}

/** A Writer document: the editor and its commands inside the usual frame. */
function WriterDocumentView(props: Omit<DocumentViewProps, 'writer'> & { platform: Platform }) {
  const { document, shell, platform } = props;
  const controller = document.writer!;
  const writer = useWriter(controller, {
    dialogs: platform.dialogs,
    onError: shell.commands.reportError,
    onNotice: (text) => shell.commands.notify('info', text),
    title: document.title,
    folder: document.file ? folderOf(document.file.path) : undefined,
  });

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (!event.ctrlKey || event.altKey || event.shiftKey) return;
      if (writer.onShortcut(event.key.toLowerCase())) event.preventDefault();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [writer]);

  const rest: Omit<typeof props, 'platform'> & { platform?: unknown } = { ...props };
  delete rest.platform;
  return <DocumentView {...rest} writer={writer} />;
}

/** One document in its application: title bar, ribbon, workspace and status bar. */
function DocumentView({
  document,
  shell,
  canOpenWindows,
  windowActions,
  notices,
  writer,
}: DocumentViewProps) {
  const { commands, preferences } = shell;
  const { id, kind, file, zoom } = document;
  // What the workspace shows: a blank document's own page, or a summary of an opened file.
  const shownFile = document.blank ? null : file;
  const format = APP_FORMATS[kind];
  const [tab, setTab] = useState('home');
  const [fileMenu, setFileMenu] = useState(false);
  const [cell, setCell] = useState('A1');

  // Only commands that work are listed. Anything not built yet is absent,
  // and the ribbon hides any group or tab that ends up empty.
  const tabs: RibbonTab[] = [
    {
      id: 'home',
      label: 'Home',
      groups: [
        {
          id: 'file',
          label: 'File',
          commands: [
            ...(writer
              ? [
                  {
                    id: 'save',
                    label: 'Save',
                    icon: Save,
                    size: 'large' as const,
                    run: () => void commands.saveInPlace(id),
                  },
                  ...(file
                    ? [
                        {
                          id: 'save-as',
                          label: 'Save as',
                          icon: SaveAll,
                          size: 'large' as const,
                          run: () => void commands.save(id),
                        },
                      ]
                    : []),
                ]
              : [
                  file
                    ? {
                        id: 'save-as',
                        label: 'Save as',
                        icon: SaveAll,
                        size: 'large' as const,
                        run: () => void commands.save(id),
                      }
                    : {
                        id: 'save',
                        label: 'Save',
                        icon: Save,
                        size: 'large' as const,
                        run: () => void commands.save(id),
                      },
                ]),
            {
              id: 'open',
              label: 'Open',
              icon: FolderOpen,
              size: 'large',
              run: () => void commands.openWithDialog(),
            },
            // Writer's ribbon is full; it keeps this in the File menu only.
            ...(file && canOpenWindows && !writer
              ? [
                  {
                    id: 'new-window',
                    label: 'Move to new window',
                    icon: AppWindow,
                    size: 'large' as const,
                    run: () => void commands.moveToNewWindow(id),
                  },
                ]
              : []),
          ],
        },
        ...(writer?.homeGroups ?? []),
      ],
    },
    ...(writer?.tabs ?? []),
    {
      id: 'view',
      label: 'View',
      groups: [
        {
          id: 'zoom',
          label: 'Zoom',
          commands: [
            {
              id: 'zoom-out',
              label: 'Zoom out',
              icon: ZoomOut,
              size: 'large',
              run: () => commands.setZoom(id, clampZoom(zoom - ZOOM_STEP)),
            },
            {
              id: 'zoom-in',
              label: 'Zoom in',
              icon: ZoomIn,
              size: 'large',
              run: () => commands.setZoom(id, clampZoom(zoom + ZOOM_STEP)),
            },
            {
              id: 'zoom-reset',
              label: '100%',
              icon: RotateCcw,
              size: 'large',
              run: () => commands.setZoom(id, 100),
            },
          ],
        },
        {
          id: 'theme',
          label: 'Theme',
          commands: [
            {
              id: 'theme-light',
              label: 'Light',
              icon: Sun,
              size: 'large',
              pressed: preferences.theme === 'light',
              run: () => commands.changePreferences({ theme: 'light' }),
            },
            {
              id: 'theme-dark',
              label: 'Dark',
              icon: Moon,
              size: 'large',
              pressed: preferences.theme === 'dark',
              run: () => commands.changePreferences({ theme: 'dark' }),
            },
            {
              id: 'theme-system',
              label: 'Match Windows',
              icon: Monitor,
              size: 'large',
              pressed: preferences.theme === 'system',
              run: () => commands.changePreferences({ theme: 'system' }),
            },
          ],
        },
      ],
    },
  ];

  const writerFileActions: BackstageAction[] = writer
    ? [
        {
          id: 'save',
          label: 'Save',
          detail: file
            ? `Save your changes to ${file.name}.`
            : `Save this ${format.noun} as a .${format.extension} file.`,
          icon: Save,
          run: () => void commands.saveInPlace(id),
        },
        ...(file
          ? [
              {
                id: 'save-as',
                label: 'Save as',
                detail: 'Save under a new name or in another folder, and carry on in that copy.',
                icon: SaveAll,
                run: () => void commands.save(id),
              },
            ]
          : []),
        ...writer.fileActions,
      ]
    : [];

  const fileActions: BackstageAction[] = [
    ...(writer ? writerFileActions : []),
    ...(writer
      ? []
      : [
          file
            ? {
                id: 'save-as',
                label: 'Save as',
                detail:
                  'Save an identical copy under a new name or in another folder, and carry on in that copy.',
                icon: SaveAll,
                run: () => void commands.save(id),
              }
            : {
                id: 'save',
                label: 'Save',
                detail: `Save this ${format.noun} as a .${format.extension} file.`,
                icon: Save,
                run: () => void commands.save(id),
              },
        ]),
    {
      id: 'open',
      label: 'Open',
      detail: 'Open a Word, Excel or PowerPoint file.',
      icon: FolderOpen,
      run: () => void commands.openWithDialog(),
    },
    ...(file && canOpenWindows
      ? [
          {
            id: 'new-window',
            label: 'Move to new window',
            detail: `Show this ${format.noun} in a window of its own.`,
            icon: AppWindow,
            run: () => void commands.moveToNewWindow(id),
          },
        ]
      : []),
    {
      id: 'close',
      label: 'Close',
      detail: `Close this ${format.noun} and go back to the home screen.`,
      icon: X,
      run: () => commands.closeDocument(id),
    },
  ];

  const summaryActions = (
    <>
      <button
        type="button"
        className="oz-button oz-button-primary"
        onClick={() => void commands.save(id)}
      >
        Save as
      </button>
      <button type="button" className="oz-button" onClick={() => commands.closeDocument(id)}>
        Close
      </button>
    </>
  );

  let statusItems: string[];
  if (writer) statusItems = writer.status;
  else if (shownFile) statusItems = [format.fileTypeName, formatBytes(shownFile.size)];
  else if (kind === 'writer') statusItems = ['Page 1 of 1', 'A4'];
  else if (kind === 'sheets') statusItems = ['Sheet1', `Cell ${cell}`];
  else statusItems = ['Slide 1 of 1', 'Widescreen'];

  return (
    <div className="oz-shell-app" data-app={kind}>
      <TitleBar
        kind={kind}
        appName={format.appName}
        title={document.title}
        status={
          writer && document.writer?.dirty ? 'Unsaved changes' : file ? 'Saved' : 'Not saved yet'
        }
        quickActions={
          writer
            ? [{ id: 'save', label: 'Save', icon: Save, run: () => void commands.saveInPlace(id) }]
            : file
              ? []
              : [{ id: 'save', label: 'Save', icon: Save, run: () => void commands.save(id) }]
        }
        onHome={() => commands.activate(null)}
        windowActions={windowActions}
      />
      <Ribbon
        tabs={tabs}
        activeTabId={tab}
        onSelectTab={setTab}
        onOpenFile={() => setFileMenu(true)}
      />
      {notices}
      <div className="oz-shell-workspace">
        {writer && document.writer ? (
          <>
            {writer.panels}
            <WriterEditor controller={document.writer} zoom={zoom} />
          </>
        ) : kind === 'sheets' ? (
          <SheetsWorkspace
            file={shownFile}
            zoom={zoom}
            fileActions={summaryActions}
            onSelectionChange={setCell}
          />
        ) : (
          <SlidesWorkspace file={shownFile} zoom={zoom} fileActions={summaryActions} />
        )}
      </div>
      <StatusBar zoom={zoom} onZoom={(value) => commands.setZoom(id, value)}>
        {statusItems.map((item) => (
          <span key={item}>{item}</span>
        ))}
      </StatusBar>
      {fileMenu ? (
        <Backstage
          actions={fileActions}
          onNew={(newKind) => commands.newDocument(newKind)}
          onClose={() => setFileMenu(false)}
        />
      ) : null}
    </div>
  );
}
