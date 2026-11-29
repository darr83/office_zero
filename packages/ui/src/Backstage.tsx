import { AppTile } from '@office-zero/design-system';
import { APP_FORMATS, APP_KINDS, type AppKind } from '@office-zero/engine-client';
import { ArrowLeft, type LucideIcon } from 'lucide-react';
import { useEffect, useRef } from 'react';

export interface BackstageAction {
  id: string;
  label: string;
  /** One line on what the action does. */
  detail: string;
  icon: LucideIcon;
  run: () => void;
}

export interface BackstageProps {
  /** Actions on the current document. Only ones that work are passed in. */
  actions: readonly BackstageAction[];
  onNew: (kind: AppKind) => void;
  onClose: () => void;
}

/** The File menu: a full-height panel over the document, closed with Back or Escape. */
export function Backstage({ actions, onNew, onClose }: BackstageProps) {
  const back = useRef<HTMLButtonElement>(null);

  useEffect(() => {
    back.current?.focus();
  }, []);

  const runAndClose = (run: () => void) => () => {
    onClose();
    run();
  };

  return (
    <div
      className="oz-backstage"
      role="dialog"
      aria-modal="true"
      aria-label="File"
      onKeyDown={(event) => {
        if (event.key === 'Escape') {
          event.stopPropagation();
          onClose();
        }
      }}
    >
      <div className="oz-backstage-side">
        <button ref={back} type="button" className="oz-backstage-back" onClick={onClose}>
          <ArrowLeft size={18} strokeWidth={1.8} aria-hidden="true" />
          Back
        </button>
      </div>
      <div className="oz-backstage-main">
        <section aria-labelledby="oz-backstage-new">
          <h2 id="oz-backstage-new">New</h2>
          <div className="oz-backstage-new">
            {APP_KINDS.map((kind) => (
              <button
                key={kind}
                type="button"
                className="oz-backstage-tile"
                onClick={runAndClose(() => onNew(kind))}
              >
                <AppTile kind={kind} size={36} />
                <span>
                  <strong>Blank {APP_FORMATS[kind].noun}</strong>
                  <small>{APP_FORMATS[kind].appName}</small>
                </span>
              </button>
            ))}
          </div>
        </section>
        <section aria-labelledby="oz-backstage-file">
          <h2 id="oz-backstage-file">This file</h2>
          <ul className="oz-backstage-actions">
            {actions.map((action) => {
              const Icon = action.icon;
              return (
                <li key={action.id}>
                  <button type="button" onClick={runAndClose(action.run)}>
                    <Icon size={20} strokeWidth={1.8} aria-hidden="true" />
                    <span>
                      <strong>{action.label}</strong>
                      <small>{action.detail}</small>
                    </span>
                  </button>
                </li>
              );
            })}
          </ul>
        </section>
      </div>
    </div>
  );
}
