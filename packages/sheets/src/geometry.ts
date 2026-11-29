/**
 * Pure geometry for the spreadsheet grid: cell references, which rows and
 * columns are on screen, and where the selection moves. Nothing here touches
 * the DOM, so the drawing code stays small and this can be tested directly.
 */

/** Excel's sheet limits, which .xlsx files assume. */
export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

/**
 * Browsers cannot lay out an element much taller than about 33 million pixels,
 * and a full sheet at high zoom is taller than that. Beyond this size the
 * scrollbar is scaled, so it still reaches the last row.
 */
export const MAX_SCROLL_PIXELS = 30_000_000;

/** A cell position, counted from zero. */
export interface CellRef {
  row: number;
  col: number;
}

/** Column letters for a zero-based index: 0 → A, 25 → Z, 26 → AA. */
export function columnLabel(col: number): string {
  let label = '';
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    label = String.fromCharCode(65 + ((n - 1) % 26)) + label;
  }
  return label;
}

/** A cell reference as text: `{ row: 12, col: 2 }` → `C13`. */
export function formatCellRef(ref: CellRef): string {
  return `${columnLabel(ref.col)}${ref.row + 1}`;
}

/** Reads a reference such as `c13` or `$C$13`. Returns `null` if it is not a cell on the sheet. */
export function parseCellRef(text: string): CellRef | null {
  const match = /^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$/.exec(text.trim());
  if (!match) return null;
  const letters = (match[1] as string).toUpperCase();
  let col = 0;
  for (const letter of letters) col = col * 26 + (letter.charCodeAt(0) - 64);
  const row = Number(match[2]);
  if (col < 1 || col > MAX_COLS || row < 1 || row > MAX_ROWS) return null;
  return { row: row - 1, col: col - 1 };
}

export interface GridMetrics {
  rowHeight: number;
  colWidth: number;
  /** Width of the row-number strip down the left. */
  headerWidth: number;
  /** Height of the column-letter strip along the top. */
  headerHeight: number;
  fontSize: number;
}

/** Cell and header sizes at a zoom percentage, in CSS pixels. */
export function metricsFor(zoomPercent: number): GridMetrics {
  const scale = zoomPercent / 100;
  return {
    rowHeight: Math.round(22 * scale),
    colWidth: Math.round(96 * scale),
    headerWidth: Math.round(52 * scale),
    headerHeight: Math.round(24 * scale),
    fontSize: Math.round(12 * scale),
  };
}

/** One direction of the grid: rows down the page, or columns across it. */
export interface Axis {
  /** How many rows or columns there are. */
  count: number;
  /** Height of a row or width of a column. */
  size: number;
  /** Size of the frozen header strip before the first cell. */
  header: number;
  /** Size of the visible area, header included. */
  viewport: number;
  /** The scrollbar's position. */
  scroll: number;
}

/** Full size of the content along an axis, header included. */
export function contentSize(axis: Pick<Axis, 'count' | 'size' | 'header'>): number {
  return axis.header + axis.count * axis.size;
}

/** Size to give the scrollable element, capped at what browsers can lay out. */
export function scrollSize(axis: Pick<Axis, 'count' | 'size' | 'header'>): number {
  return Math.min(contentSize(axis), MAX_SCROLL_PIXELS);
}

/** How many content pixels one scrollbar pixel stands for. 1 unless the sheet is capped. */
function scrollRatio(axis: Axis): number {
  const maxScroll = scrollSize(axis) - axis.viewport;
  const maxContent = contentSize(axis) - axis.viewport;
  return maxScroll > 0 && maxContent > 0 ? maxContent / maxScroll : 1;
}

/** How far the cells are scrolled, in content pixels. */
export function contentOffset(axis: Axis): number {
  const maxContent = Math.max(0, contentSize(axis) - axis.viewport);
  return Math.min(maxContent, Math.max(0, Math.round(axis.scroll * scrollRatio(axis))));
}

export interface VisibleRange {
  /** Index of the first row or column that is at least partly visible. */
  first: number;
  /** Index of the last one. */
  last: number;
  /** Where `first` starts on screen, measured from the viewport edge. */
  start: number;
}

/** Which rows or columns need drawing. Only these are ever painted. */
export function visibleRange(axis: Axis): VisibleRange {
  const offset = contentOffset(axis);
  const first = Math.min(axis.count - 1, Math.floor(offset / axis.size));
  const cellArea = Math.max(0, axis.viewport - axis.header);
  const last = Math.min(axis.count - 1, Math.floor((offset + cellArea) / axis.size));
  return { first, last, start: axis.header + first * axis.size - offset };
}

/** The row or column under a point in the viewport, or `null` over the header. */
export function indexAt(axis: Axis, position: number): number | null {
  if (position < axis.header) return null;
  const index = Math.floor((contentOffset(axis) + position - axis.header) / axis.size);
  return index >= 0 && index < axis.count ? index : null;
}

/**
 * The scrollbar position that brings a row or column fully into view, or
 * `null` if it already is.
 */
export function scrollToReveal(axis: Axis, index: number): number | null {
  const offset = contentOffset(axis);
  const cellArea = Math.max(axis.size, axis.viewport - axis.header);
  const start = index * axis.size;
  const end = start + axis.size;
  let wanted: number;
  if (start < offset) wanted = start;
  else if (end > offset + cellArea) wanted = end - cellArea;
  else return null;
  return Math.max(0, Math.round(wanted / scrollRatio(axis)));
}

export interface MoveModifiers {
  ctrl?: boolean;
  shift?: boolean;
}

/**
 * Where the selection goes for a key press, or `null` if the key does not move it.
 *
 * `pageRows` is how many whole rows fit on screen, for Page Up and Page Down.
 * With no cell contents yet, Ctrl with an arrow goes to the edge of the sheet.
 */
export function moveSelection(
  from: CellRef,
  key: string,
  modifiers: MoveModifiers,
  pageRows: number,
): CellRef | null {
  const clamp = (ref: CellRef): CellRef => ({
    row: Math.min(MAX_ROWS - 1, Math.max(0, ref.row)),
    col: Math.min(MAX_COLS - 1, Math.max(0, ref.col)),
  });
  const { ctrl = false, shift = false } = modifiers;
  switch (key) {
    case 'ArrowUp':
      return clamp({ ...from, row: ctrl ? 0 : from.row - 1 });
    case 'ArrowDown':
      return clamp({ ...from, row: ctrl ? MAX_ROWS - 1 : from.row + 1 });
    case 'ArrowLeft':
      return clamp({ ...from, col: ctrl ? 0 : from.col - 1 });
    case 'ArrowRight':
      return clamp({ ...from, col: ctrl ? MAX_COLS - 1 : from.col + 1 });
    case 'Enter':
      return clamp({ ...from, row: from.row + (shift ? -1 : 1) });
    case 'Tab':
      return clamp({ ...from, col: from.col + (shift ? -1 : 1) });
    case 'PageUp':
      return clamp({ ...from, row: from.row - Math.max(1, pageRows) });
    case 'PageDown':
      return clamp({ ...from, row: from.row + Math.max(1, pageRows) });
    case 'Home':
      return ctrl ? { row: 0, col: 0 } : { ...from, col: 0 };
    default:
      return null;
  }
}
