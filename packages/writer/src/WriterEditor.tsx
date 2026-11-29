import { useEffect, useLayoutEffect, useRef, useSyncExternalStore } from 'react';
import type { WriterController } from './controller';
import { findPart, pageParts, renderPart } from './editor/headers';
import { PAGE_GAP, requestLayout, type Layout, type PageBox } from './editor/layout';

export interface WriterEditorProps {
  controller: WriterController;
  /** Zoom as a percentage. */
  zoom: number;
}

/** Re-renders when the document, selection or layout changes. */
export function useController(controller: WriterController): number {
  return useSyncExternalStore(
    (listener) => controller.subscribe(listener),
    () => controller.version,
  );
}

function PagePart({
  controller,
  rid,
  which,
  page,
  total,
}: {
  controller: WriterController;
  rid: string | null;
  which: 'headers' | 'footers';
  page: PageBox;
  total: number;
}) {
  const target = useRef<HTMLDivElement>(null);
  const part = findPart(controller.document, which, rid);
  useLayoutEffect(() => {
    if (!target.current) return;
    if (part) {
      renderPart(target.current, part, { number: page.number, total }, (name) =>
        controller.mediaUrl(name),
      );
    } else {
      target.current.replaceChildren();
    }
  }, [controller, part, page.number, total]);
  const section = controller.layout.sections[page.section]!;
  const style: React.CSSProperties = {
    left: section.left,
    width: page.width - section.left - section.right,
    ...(which === 'headers' ? { top: section.header } : { bottom: section.footer }),
  };
  return (
    <div
      ref={target}
      className={`oz-doc oz-page-${which === 'headers' ? 'header' : 'footer'}`}
      data-oz-doc={controller.scope}
      style={style}
      aria-hidden="true"
    />
  );
}

function Pages({ controller, layout }: { controller: WriterController; layout: Layout }) {
  const even = controller.document.evenAndOddHeaders;
  const headers = pageParts(layout, 'headers', even);
  const footers = pageParts(layout, 'footers', even);
  const total = layout.pages.length;
  return (
    <div className="oz-writer-pages" aria-hidden="true">
      {layout.pages.map((page, index) => (
        <div
          key={page.index}
          className="oz-writer-sheet"
          style={{ top: page.top, left: page.left, width: page.width, height: page.height }}
        >
          <PagePart
            controller={controller}
            rid={headers[index] ?? null}
            which="headers"
            page={page}
            total={total}
          />
          <PagePart
            controller={controller}
            rid={footers[index] ?? null}
            which="footers"
            page={page}
            total={total}
          />
        </div>
      ))}
    </div>
  );
}

function Gaps({ layout }: { layout: Layout }) {
  return (
    <div className="oz-writer-gaps" aria-hidden="true">
      {layout.pages.slice(1).map((page) => (
        <div
          key={page.index}
          className="oz-writer-gap"
          style={{ top: page.top - PAGE_GAP, height: PAGE_GAP, width: layout.width }}
        />
      ))}
    </div>
  );
}

/**
 * The Writer editor: the pages of the document at their real size, scaled
 * by the zoom, with the text flowing from page to page.
 */
export function WriterEditor({ controller, zoom }: WriterEditorProps) {
  useController(controller);
  const mount = useRef<HTMLDivElement>(null);
  const scale = zoom / 100;
  const layout = controller.layout;

  useLayoutEffect(() => {
    if (!mount.current) return;
    const view = controller.attach(mount.current);
    view.focus();
    return () => controller.detach();
  }, [controller]);

  useEffect(() => {
    controller.setZoom(scale);
    const view = controller.editorView;
    if (view) requestLayout(view);
  }, [controller, scale]);

  // The text column follows the first section's margins.
  useLayoutEffect(() => {
    const dom = controller.editorView?.dom as HTMLElement | undefined;
    if (!dom) return;
    dom.style.paddingTop = `${layout.padding.top}px`;
    dom.style.paddingLeft = `${layout.padding.left}px`;
    dom.style.paddingRight = `${layout.padding.right}px`;
    dom.style.minHeight = `${layout.height}px`;
    dom.style.width = `${layout.width}px`;
    dom.style.setProperty('tab-size', `${controller.context.defaultTab}px`);
  }, [controller, layout]);

  return (
    <div className="oz-writer-scroller">
      <div
        className="oz-writer-stage"
        style={{ width: layout.width * scale, height: layout.height * scale }}
      >
        <div
          className="oz-writer-zoom"
          data-oz-stage=""
          style={{ width: layout.width, height: layout.height, transform: `scale(${scale})` }}
        >
          <Pages controller={controller} layout={layout} />
          <div className="oz-writer-mount" ref={mount} />
          <Gaps layout={layout} />
        </div>
      </div>
    </div>
  );
}
