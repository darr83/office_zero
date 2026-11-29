import { readToken } from '@office-zero/design-system';
import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  type KeyboardEvent,
  type MouseEvent,
} from 'react';
import { drawGrid } from './draw';
import {
  MAX_COLS,
  MAX_ROWS,
  formatCellRef,
  indexAt,
  metricsFor,
  moveSelection,
  scrollSize,
  scrollToReveal,
  visibleRange,
  type Axis,
  type CellRef,
} from './geometry';

export interface GridProps {
  zoom: number;
  selection: CellRef;
  onSelect: (cell: CellRef) => void;
}

/**
 * The spreadsheet grid, drawn on a canvas.
 *
 * React owns only the elements; painting happens outside React, once per
 * animation frame at most, and covers just the cells in view. A transparent
 * scrolling layer over the canvas provides native scrollbars and takes
 * pointer and keyboard input.
 */
export function Grid({ zoom, selection, onSelect }: GridProps) {
  const container = useRef<HTMLDivElement>(null);
  const canvas = useRef<HTMLCanvasElement>(null);
  const scroller = useRef<HTMLDivElement>(null);
  const frame = useRef<number | null>(null);
  const metrics = useMemo(() => metricsFor(zoom), [zoom]);
  // The latest values, for the paint and input code that runs outside React's render.
  const latest = useRef({ metrics, selection });
  useLayoutEffect(() => {
    latest.current = { metrics, selection };
  });

  const axes = useCallback((): { rows: Axis; cols: Axis } | null => {
    const element = scroller.current;
    if (!element) return null;
    const current = latest.current.metrics;
    return {
      rows: {
        count: MAX_ROWS,
        size: current.rowHeight,
        header: current.headerHeight,
        viewport: element.clientHeight,
        scroll: element.scrollTop,
      },
      cols: {
        count: MAX_COLS,
        size: current.colWidth,
        header: current.headerWidth,
        viewport: element.clientWidth,
        scroll: element.scrollLeft,
      },
    };
  }, []);

  const paint = useCallback(() => {
    frame.current = null;
    const element = canvas.current;
    const host = container.current;
    const current = axes();
    const context = element?.getContext('2d');
    if (!element || !host || !current || !context) return;

    const width = current.cols.viewport;
    const height = current.rows.viewport;
    const ratio = window.devicePixelRatio || 1;
    if (
      element.width !== Math.round(width * ratio) ||
      element.height !== Math.round(height * ratio)
    ) {
      element.width = Math.round(width * ratio);
      element.height = Math.round(height * ratio);
      element.style.width = `${width}px`;
      element.style.height = `${height}px`;
    }
    context.setTransform(ratio, 0, 0, ratio, 0, 0);
    drawGrid(context, {
      width,
      height,
      metrics: latest.current.metrics,
      rows: visibleRange(current.rows),
      cols: visibleRange(current.cols),
      selection: latest.current.selection,
      font: `${latest.current.metrics.fontSize}px ${readToken('--oz-font-ui', host)}`,
      colours: {
        sheet: readToken('--oz-page', host),
        grid: readToken('--oz-grid', host),
        head: readToken('--oz-grid-head', host),
        headText: readToken('--oz-muted', host),
        border: readToken('--oz-border', host),
        accent: readToken('--oz-accent', host),
        accentSoft: readToken('--oz-accent-soft', host),
        accentText: readToken('--oz-accent-text', host),
      },
    });
  }, [axes]);

  const requestPaint = useCallback(() => {
    if (frame.current === null) frame.current = requestAnimationFrame(paint);
  }, [paint]);

  // Repaint when the window resizes or the theme changes.
  useEffect(() => {
    const element = scroller.current;
    if (!element) return;
    const resize = new ResizeObserver(requestPaint);
    resize.observe(element);
    const theme = new MutationObserver(requestPaint);
    theme.observe(document.documentElement, { attributes: true, attributeFilter: ['data-theme'] });
    return () => {
      resize.disconnect();
      theme.disconnect();
      if (frame.current !== null) cancelAnimationFrame(frame.current);
      frame.current = null;
    };
  }, [requestPaint]);

  // Keep the selected cell in view, then repaint.
  useLayoutEffect(() => {
    const element = scroller.current;
    const current = axes();
    if (element && current) {
      const top = scrollToReveal(current.rows, selection.row);
      const left = scrollToReveal(current.cols, selection.col);
      if (top !== null) element.scrollTop = top;
      if (left !== null) element.scrollLeft = left;
    }
    requestPaint();
  }, [axes, requestPaint, selection, metrics]);

  const onMouseDown = (event: MouseEvent<HTMLDivElement>) => {
    const element = scroller.current;
    const current = axes();
    if (!element || !current || event.button !== 0) return;
    const bounds = element.getBoundingClientRect();
    const x = event.clientX - bounds.left;
    const y = event.clientY - bounds.top;
    // Leave clicks on the scrollbars to the browser.
    if (x >= element.clientWidth || y >= element.clientHeight) return;
    const row = indexAt(current.rows, y);
    const col = indexAt(current.cols, x);
    if (row !== null && col !== null) onSelect({ row, col });
  };

  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (event.altKey || event.metaKey) return;
    const current = axes();
    const pageRows = current
      ? Math.floor((current.rows.viewport - current.rows.header) / current.rows.size) - 1
      : 1;
    const next = moveSelection(
      selection,
      event.key,
      { ctrl: event.ctrlKey, shift: event.shiftKey },
      pageRows,
    );
    if (!next) return;
    // Let Tab leave the grid at the sheet's edges instead of trapping focus.
    if (event.key === 'Tab' && next.col === selection.col) return;
    event.preventDefault();
    onSelect(next);
  };

  return (
    <div ref={container} className="oz-grid">
      <canvas ref={canvas} aria-hidden="true" />
      <div
        ref={scroller}
        className="oz-grid-scroller"
        role="application"
        aria-roledescription="spreadsheet grid"
        aria-label={`Sheet1, cell ${formatCellRef(selection)} selected. Use the arrow keys to move.`}
        tabIndex={0}
        onScroll={requestPaint}
        onMouseDown={onMouseDown}
        onKeyDown={onKeyDown}
      >
        <div
          style={{
            width: scrollSize({
              count: MAX_COLS,
              size: metrics.colWidth,
              header: metrics.headerWidth,
            }),
            height: scrollSize({
              count: MAX_ROWS,
              size: metrics.rowHeight,
              header: metrics.headerHeight,
            }),
          }}
        />
      </div>
    </div>
  );
}
