import { AppTile } from '@office-zero/design-system';
import { APP_FORMATS, type FileInfo } from '@office-zero/engine-client';
import { formatBytes } from '@office-zero/shared-services';
import type { ReactNode } from 'react';

export interface FileSummaryProps {
  file: FileInfo;
  /** Buttons for what can be done with the file. */
  actions?: ReactNode;
}

/**
 * What an opened file is and what it contains.
 *
 * Until an application's editor exists, this is shown in place of the content,
 * so it says plainly that the content cannot be displayed yet and that the
 * file has not been changed.
 */
export function FileSummary({ file, actions }: FileSummaryProps) {
  const { info } = file;
  const format = APP_FORMATS[info.kind];
  const notes: string[] = [];
  if (info.hasMacros) notes.push('Contains macros. Office Zero never runs macros.');
  if (info.externalLinks > 0) {
    notes.push(
      `Links to ${info.externalLinks} outside ${info.externalLinks === 1 ? 'source' : 'sources'}. Office Zero does not follow them.`,
    );
  }
  if (info.hasSignatures) notes.push('Digitally signed.');
  if (info.isTemplate) notes.push('This file is a template.');

  return (
    <section className="oz-file-summary" aria-labelledby="oz-file-summary-name">
      <div className="oz-file-summary-head">
        <AppTile kind={info.kind} size={44} />
        <div>
          <h2 id="oz-file-summary-name" data-selectable>
            {file.name}
          </h2>
          <p className="oz-file-summary-path" data-selectable>
            {file.path}
          </p>
        </div>
      </div>
      <p>
        This {format.noun} is open, but {format.appName} cannot show or edit its content yet. The
        file has not been changed.
      </p>
      <dl className="oz-file-summary-facts">
        <div>
          <dt>Type</dt>
          <dd>{format.fileTypeName}</dd>
        </div>
        <div>
          <dt>Size</dt>
          <dd>{formatBytes(file.size)}</dd>
        </div>
        <div>
          <dt>Parts inside</dt>
          <dd>{info.partCount}</dd>
        </div>
      </dl>
      {notes.length > 0 ? (
        <ul className="oz-file-summary-notes">
          {notes.map((note) => (
            <li key={note}>{note}</li>
          ))}
        </ul>
      ) : null}
      {actions ? <div className="oz-file-summary-actions">{actions}</div> : null}
    </section>
  );
}
