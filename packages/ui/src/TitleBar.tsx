import { AppTile, Logo } from '@office-zero/design-system';
import type { AppKind } from '@office-zero/engine-client';
import { Minus, Square, X, type LucideIcon } from 'lucide-react';

export interface WindowActions {
  minimize: () => void;
  toggleMaximize: () => void;
  close: () => void;
}

export interface QuickAction {
  id: string;
  label: string;
  icon: LucideIcon;
  run: () => void;
}

export interface TitleBarProps {
  /** The application this window is showing, or none for the home screen. */
  kind?: AppKind;
  appName: string;
  /** The document's name. */
  title?: string;
  /** For example "Saved" or "Not saved yet". */
  status?: string;
  quickActions?: readonly QuickAction[];
  /** Goes back to the home screen. Left out on the home screen itself. */
  onHome?: () => void;
  /** Present when the interface draws the window's own buttons. */
  windowActions?: WindowActions;
}

/** Minimise, maximise and close, for windows without a native title bar. */
export function WindowControls({ actions }: { actions: WindowActions }) {
  return (
    <div className="oz-window-controls">
      <button type="button" aria-label="Minimise" onClick={actions.minimize}>
        <Minus size={16} strokeWidth={1.8} aria-hidden="true" />
      </button>
      <button type="button" aria-label="Maximise" onClick={actions.toggleMaximize}>
        <Square size={13} strokeWidth={1.8} aria-hidden="true" />
      </button>
      <button type="button" aria-label="Close" className="oz-window-close" onClick={actions.close}>
        <X size={16} strokeWidth={1.8} aria-hidden="true" />
      </button>
    </div>
  );
}

/** The top strip of every window: identity, quick actions, document name, window buttons. */
export function TitleBar({
  kind,
  appName,
  title,
  status,
  quickActions = [],
  onHome,
  windowActions,
}: TitleBarProps) {
  return (
    <header className="oz-titlebar" data-tauri-drag-region>
      {onHome ? (
        <button
          type="button"
          className="oz-titlebar-home"
          aria-label="Go to home screen"
          onClick={onHome}
        >
          {kind ? <AppTile kind={kind} size={24} /> : <Logo size={24} />}
        </button>
      ) : (
        <span className="oz-titlebar-mark">
          <Logo size={22} />
        </span>
      )}
      <span className="oz-titlebar-app" data-tauri-drag-region>
        {appName}
      </span>
      {quickActions.length > 0 ? (
        <>
          <span className="oz-titlebar-divider" aria-hidden="true" />
          {quickActions.map((action) => {
            const Icon = action.icon;
            return (
              <button
                key={action.id}
                type="button"
                className="oz-titlebar-quick"
                aria-label={action.label}
                title={action.label}
                onClick={action.run}
              >
                <Icon size={17} strokeWidth={1.8} aria-hidden="true" />
              </button>
            );
          })}
        </>
      ) : null}
      <div className="oz-titlebar-title" data-tauri-drag-region>
        {title ? <span className="oz-titlebar-name">{title}</span> : null}
        {status ? <span className="oz-titlebar-status"> · {status}</span> : null}
      </div>
      {windowActions ? <WindowControls actions={windowActions} /> : null}
    </header>
  );
}
