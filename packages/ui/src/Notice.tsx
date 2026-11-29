import { Info, TriangleAlert, X } from 'lucide-react';
import type { ReactNode } from 'react';

export interface NoticeProps {
  tone?: 'info' | 'warning' | 'danger';
  children: ReactNode;
  /** Buttons shown at the end of the notice. */
  actions?: ReactNode;
  onDismiss?: () => void;
}

/** A quiet banner that says something the user should know, without blocking them. */
export function Notice({ tone = 'info', children, actions, onDismiss }: NoticeProps) {
  const Icon = tone === 'info' ? Info : TriangleAlert;
  return (
    <div className={`oz-notice oz-notice-${tone}`} role={tone === 'danger' ? 'alert' : 'status'}>
      <Icon size={17} strokeWidth={1.8} aria-hidden="true" />
      <div className="oz-notice-text" data-selectable>
        {children}
      </div>
      {actions ? <div className="oz-notice-actions">{actions}</div> : null}
      {onDismiss ? (
        <button type="button" className="oz-icon-button" aria-label="Dismiss" onClick={onDismiss}>
          <X size={16} strokeWidth={1.8} aria-hidden="true" />
        </button>
      ) : null}
    </div>
  );
}
