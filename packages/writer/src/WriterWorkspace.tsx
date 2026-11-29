import type { FileInfo } from '@office-zero/engine-client';
import { FileSummary, Notice } from '@office-zero/ui';
import type { ReactNode } from 'react';
import { PAGE_SIZES, pagePixels } from './page';

export interface WriterWorkspaceProps {
  /** The opened file, or `null` for a new blank document. */
  file: FileInfo | null;
  zoom: number;
  /** Buttons offered for an opened file. */
  fileActions?: ReactNode;
}

/**
 * The Writer workspace.
 *
 * Phase 1 shows the page a new document will be written on, at true size, or
 * a summary of an opened file. The editor itself arrives in Phase 2.
 */
export function WriterWorkspace({ file, zoom, fileActions }: WriterWorkspaceProps) {
  if (file) {
    return (
      <div className="oz-writer-canvas">
        <FileSummary file={file} actions={fileActions} />
      </div>
    );
  }
  const page = pagePixels(PAGE_SIZES.a4, zoom);
  return (
    <>
      <Notice>
        This is a blank A4 page. Typing and formatting arrive with the Writer editor, the next phase
        of development. You can save this document now as a .docx file.
      </Notice>
      <div className="oz-writer-canvas">
        <div
          className="oz-writer-page"
          role="img"
          aria-label="Blank page 1"
          style={{ width: page.width, height: page.height }}
        />
      </div>
    </>
  );
}
