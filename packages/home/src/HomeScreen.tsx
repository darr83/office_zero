import { AppTile, Logo } from '@office-zero/design-system';
import { APP_FORMATS, APP_KINDS, type AppKind } from '@office-zero/engine-client';
import {
  folderLabel,
  folderOf,
  formatWhen,
  recentLocations,
  searchRecent,
  type RecentFile,
  type SessionDocument,
} from '@office-zero/shared-services';
import { Notice, WindowControls, type WindowActions } from '@office-zero/ui';
import {
  CircleHelp,
  Folder,
  FolderOpen,
  House,
  Moon,
  Pin,
  Search,
  Settings,
  Sun,
  X,
} from 'lucide-react';
import { useState } from 'react';

export interface OpenDocumentSummary {
  id: string;
  title: string;
  kind: AppKind;
}

export interface HomeScreenProps {
  recent: readonly RecentFile[];
  /** Paths of recent files that can no longer be found. */
  missing: ReadonlySet<string>;
  /** Documents already open in this window. */
  openDocuments: readonly OpenDocumentSummary[];
  /** Documents left over from a session that did not close properly, if any. */
  recovery: readonly SessionDocument[] | null;
  theme: 'light' | 'dark';
  /** The current time, for "Today" and "Yesterday". */
  now: number;
  onNew: (kind: AppKind) => void;
  /** Shows the open dialog, starting in `folder` when given. */
  onOpen: (folder?: string) => void;
  onOpenRecent: (path: string) => void;
  onTogglePin: (path: string) => void;
  onRemoveRecent: (path: string) => void;
  onActivate: (id: string) => void;
  onToggleTheme: () => void;
  onSettings: () => void;
  onAbout: () => void;
  onRestore: () => void;
  onDiscardRecovery: () => void;
  windowActions?: WindowActions;
}

const TYPE_NAMES: Record<AppKind, string> = {
  writer: 'Writer document',
  sheets: 'Sheets spreadsheet',
  slides: 'Slides presentation',
};

/** The start screen: new documents, recent and pinned files, and the way into settings. */
export function HomeScreen(props: HomeScreenProps) {
  const { recent, missing, openDocuments, recovery, theme, now } = props;
  const [query, setQuery] = useState('');
  const [filter, setFilter] = useState<'recent' | 'pinned'>('recent');

  const locations = recentLocations(recent);
  const matching = searchRecent(recent, query);
  const shown = (filter === 'pinned' ? matching.filter((file) => file.pinned) : matching)
    .slice()
    .sort((a, b) => b.openedAt - a.openedAt);

  let emptyMessage = 'Files you open or save will appear here.';
  if (query.trim()) emptyMessage = `No files match "${query.trim()}".`;
  else if (filter === 'pinned') emptyMessage = 'Pin a file to keep it here.';

  return (
    <div className="oz-home">
      <aside className="oz-home-side" aria-label="Office Zero">
        <div className="oz-home-brand" data-tauri-drag-region>
          <Logo size={34} />
          <span>
            Office <strong>Zero</strong>
          </span>
        </div>
        <nav aria-label="Main">
          <span className="oz-home-nav oz-home-nav-current" aria-current="page">
            <House size={18} strokeWidth={1.8} aria-hidden="true" />
            Home
          </span>
          <button type="button" className="oz-home-nav" onClick={() => props.onOpen()}>
            <FolderOpen size={18} strokeWidth={1.8} aria-hidden="true" />
            Open
          </button>
        </nav>

        {openDocuments.length > 0 ? (
          <nav aria-labelledby="oz-home-open-now">
            <h2 id="oz-home-open-now" className="oz-home-side-heading">
              Open now
            </h2>
            {openDocuments.map((document) => (
              <button
                key={document.id}
                type="button"
                className="oz-home-nav"
                onClick={() => props.onActivate(document.id)}
              >
                <AppTile kind={document.kind} size={18} />
                <span className="oz-home-ellipsis">{document.title}</span>
              </button>
            ))}
          </nav>
        ) : null}

        {locations.length > 0 ? (
          <nav aria-labelledby="oz-home-locations">
            <h2 id="oz-home-locations" className="oz-home-side-heading">
              Recent locations
            </h2>
            {locations.map((location) => (
              <button
                key={location.folder}
                type="button"
                className="oz-home-nav"
                title={`Open a file from ${location.folder}`}
                onClick={() => props.onOpen(location.folder)}
              >
                <Folder size={18} strokeWidth={1.8} aria-hidden="true" />
                <span className="oz-home-ellipsis">{location.label}</span>
              </button>
            ))}
          </nav>
        ) : null}

        <div className="oz-home-side-spacer" />
        <button type="button" className="oz-home-nav" onClick={props.onSettings}>
          <Settings size={18} strokeWidth={1.8} aria-hidden="true" />
          Settings
        </button>
        <button type="button" className="oz-home-nav" onClick={props.onAbout}>
          <CircleHelp size={18} strokeWidth={1.8} aria-hidden="true" />
          About
        </button>
      </aside>

      <div className="oz-home-column">
        {props.windowActions ? (
          <div className="oz-home-chrome" data-tauri-drag-region>
            <WindowControls actions={props.windowActions} />
          </div>
        ) : null}
        {recovery && recovery.length > 0 ? (
          <Notice
            tone="warning"
            actions={
              <>
                <button type="button" className="oz-button" onClick={props.onRestore}>
                  Reopen
                </button>
                <button type="button" className="oz-button" onClick={props.onDiscardRecovery}>
                  Dismiss
                </button>
              </>
            }
          >
            Office Zero did not close properly last time.{' '}
            {recovery.length === 1
              ? `"${recovery[0]?.title}" was open.`
              : `${recovery.length} documents were open.`}
          </Notice>
        ) : null}
        <main className="oz-home-main">
          <div className="oz-home-toolbar">
            <label className="oz-home-search">
              <Search size={18} strokeWidth={1.8} aria-hidden="true" />
              <input
                type="search"
                placeholder="Search recent files"
                aria-label="Search recent files"
                value={query}
                onChange={(event) => setQuery(event.target.value)}
              />
            </label>
            <div className="oz-home-toolbar-gap" />
            <button
              type="button"
              className="oz-button oz-home-toolbar-button"
              onClick={() => props.onOpen()}
            >
              <FolderOpen size={18} strokeWidth={1.8} aria-hidden="true" />
              Open file
            </button>
            <button
              type="button"
              className="oz-icon-button oz-home-theme"
              aria-label={theme === 'dark' ? 'Switch to light theme' : 'Switch to dark theme'}
              title={theme === 'dark' ? 'Switch to light theme' : 'Switch to dark theme'}
              onClick={props.onToggleTheme}
            >
              {theme === 'dark' ? (
                <Sun size={20} strokeWidth={1.8} aria-hidden="true" />
              ) : (
                <Moon size={20} strokeWidth={1.8} aria-hidden="true" />
              )}
            </button>
          </div>

          <section aria-labelledby="oz-home-new">
            <h1 id="oz-home-new">Start something new</h1>
            <div className="oz-home-tiles">
              {APP_KINDS.map((kind) => (
                <button
                  key={kind}
                  type="button"
                  className="oz-home-tile"
                  style={{ borderBottomColor: `var(--oz-${kind})` }}
                  onClick={() => props.onNew(kind)}
                >
                  <AppTile kind={kind} size={52} />
                  <span>
                    <strong>Blank {APP_FORMATS[kind].noun}</strong>
                    <small>Office Zero {APP_FORMATS[kind].appName}</small>
                  </span>
                </button>
              ))}
            </div>
          </section>

          <section aria-labelledby="oz-home-recent">
            <div className="oz-home-section-head">
              <h2 id="oz-home-recent">Recent files</h2>
              <button
                type="button"
                className="oz-home-chip"
                aria-pressed={filter === 'recent'}
                onClick={() => setFilter('recent')}
              >
                Recent
              </button>
              <button
                type="button"
                className="oz-home-chip"
                aria-pressed={filter === 'pinned'}
                onClick={() => setFilter('pinned')}
              >
                Pinned
              </button>
            </div>
            {shown.length === 0 ? (
              <p className="oz-home-empty">{emptyMessage}</p>
            ) : (
              <div className="oz-home-table-wrap">
                <table className="oz-home-table">
                  <thead>
                    <tr>
                      <th scope="col">Name</th>
                      <th scope="col">Type</th>
                      <th scope="col">Location</th>
                      <th scope="col">Last opened</th>
                      <th scope="col" className="oz-home-table-actions">
                        <span className="oz-visually-hidden">Actions</span>
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {shown.map((file) => {
                      const gone = missing.has(file.path);
                      return (
                        <tr key={file.path}>
                          <td>
                            <button
                              type="button"
                              className="oz-home-file"
                              title={file.path}
                              onClick={() => props.onOpenRecent(file.path)}
                            >
                              <AppTile kind={file.kind} size={28} />
                              <span className="oz-home-ellipsis">{file.name}</span>
                            </button>
                          </td>
                          <td>{TYPE_NAMES[file.kind]}</td>
                          <td title={folderOf(file.path)}>
                            {gone ? (
                              <span className="oz-home-gone">File not found</span>
                            ) : (
                              folderLabel(folderOf(file.path))
                            )}
                          </td>
                          <td>{formatWhen(file.openedAt, now)}</td>
                          <td className="oz-home-table-actions">
                            <button
                              type="button"
                              className="oz-icon-button"
                              aria-label={`${file.pinned ? 'Unpin' : 'Pin'} ${file.name}`}
                              aria-pressed={file.pinned}
                              title={file.pinned ? 'Unpin' : 'Pin'}
                              onClick={() => props.onTogglePin(file.path)}
                            >
                              <Pin
                                size={18}
                                strokeWidth={1.8}
                                fill={file.pinned ? 'currentColor' : 'none'}
                                aria-hidden="true"
                              />
                            </button>
                            <button
                              type="button"
                              className="oz-icon-button"
                              aria-label={`Remove ${file.name} from this list`}
                              title="Remove from this list"
                              onClick={() => props.onRemoveRecent(file.path)}
                            >
                              <X size={18} strokeWidth={1.8} aria-hidden="true" />
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </section>
        </main>
      </div>
    </div>
  );
}
