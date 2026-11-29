import type { FileInfo } from '@office-zero/engine-client';
import { FileSummary, Notice } from '@office-zero/ui';
import type { ReactNode } from 'react';
import { SLIDE_SIZES, slidePixels } from './slide';

export interface SlidesWorkspaceProps {
  /** The opened file, or `null` for a new blank presentation. */
  file: FileInfo | null;
  zoom: number;
  /** Buttons offered for an opened file. */
  fileActions?: ReactNode;
}

/**
 * The Slides workspace.
 *
 * Phase 1 shows the slide list and the stage for a new one-slide presentation,
 * or a summary of an opened file. Editing arrives in Phase 4.
 */
export function SlidesWorkspace({ file, zoom, fileActions }: SlidesWorkspaceProps) {
  if (file) {
    return (
      <div className="oz-slides-stage">
        <FileSummary file={file} actions={fileActions} />
      </div>
    );
  }
  // 100% zoom fits a widescreen slide comfortably in a 1440px-wide window.
  const slide = slidePixels(SLIDE_SIZES.widescreen, zoom * 0.7);
  return (
    <>
      <Notice>
        This is a blank widescreen slide. Adding text, pictures and more slides arrives with the
        Slides editor in a later phase. You can save this presentation now as a .pptx file.
      </Notice>
      <div className="oz-slides-body">
        <aside className="oz-slides-rail" aria-label="Slides">
          <ol>
            <li aria-current="true">
              <span className="oz-slides-number">1</span>
              <span className="oz-slides-thumb" role="img" aria-label="Slide 1, blank" />
            </li>
          </ol>
        </aside>
        <div className="oz-slides-stage">
          <div
            className="oz-slides-slide"
            role="img"
            aria-label="Blank slide 1"
            style={{ width: slide.width, height: slide.height }}
          />
        </div>
      </div>
    </>
  );
}
