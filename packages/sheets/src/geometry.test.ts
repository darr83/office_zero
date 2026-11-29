import { describe, expect, it } from 'vitest';
import {
  MAX_COLS,
  MAX_ROWS,
  MAX_SCROLL_PIXELS,
  columnLabel,
  contentOffset,
  formatCellRef,
  indexAt,
  metricsFor,
  moveSelection,
  parseCellRef,
  scrollSize,
  scrollToReveal,
  visibleRange,
  type Axis,
} from './geometry';

describe('cell references', () => {
  it('label columns the way Excel does', () => {
    expect([0, 25, 26, 27, 701, 702, MAX_COLS - 1].map(columnLabel)).toEqual([
      'A',
      'Z',
      'AA',
      'AB',
      'ZZ',
      'AAA',
      'XFD',
    ]);
  });

  it('format and parse round-trip', () => {
    for (const text of ['A1', 'C13', 'XFD1048576', 'AA100']) {
      const ref = parseCellRef(text);
      expect(ref && formatCellRef(ref)).toBe(text);
    }
    expect(parseCellRef(' $c$13 ')).toEqual({ row: 12, col: 2 });
  });

  it('reject anything that is not a cell on the sheet', () => {
    for (const text of ['', 'A0', 'XFE1', 'A1048577', '13C', 'A1:B2', 'hello', 'A-1']) {
      expect(parseCellRef(text), text).toBeNull();
    }
  });
});

describe('visible range', () => {
  const rows = (scroll: number, viewport = 244): Axis => ({
    count: 1000,
    size: 22,
    header: 24,
    viewport,
    scroll,
  });

  it('starts at the first row, just under the header', () => {
    expect(visibleRange(rows(0))).toEqual({ first: 0, last: 10, start: 24 });
  });

  it('follows the scroll position, including part-rows', () => {
    expect(visibleRange(rows(33))).toEqual({ first: 1, last: 11, start: 13 });
  });

  it('never runs past the last row', () => {
    const end = visibleRange(rows(1_000_000));
    expect(end.last).toBe(999);
  });

  it('draws the same number of rows however large the sheet', () => {
    const small = visibleRange(rows(0));
    const huge = visibleRange({ ...rows(0), count: MAX_ROWS });
    expect(huge.last - huge.first).toBe(small.last - small.first);
  });

  it('finds the cell under a point', () => {
    expect(indexAt(rows(0), 10)).toBeNull();
    expect(indexAt(rows(0), 24)).toBe(0);
    expect(indexAt(rows(33), 24)).toBe(1);
    expect(indexAt(rows(33), 40)).toBe(2);
  });
});

describe('very large sheets', () => {
  const metrics = metricsFor(200);
  const rows = (scroll: number): Axis => ({
    count: MAX_ROWS,
    size: metrics.rowHeight,
    header: metrics.headerHeight,
    viewport: 800,
    scroll,
  });

  it('cap the scrollable size at what a browser can lay out', () => {
    expect(scrollSize(rows(0))).toBe(MAX_SCROLL_PIXELS);
    expect(scrollSize({ count: 100, size: 22, header: 24 })).toBe(2224);
  });

  it('still reach the last row at the end of the scrollbar', () => {
    const end = rows(MAX_SCROLL_PIXELS - 800);
    expect(visibleRange(end).last).toBe(MAX_ROWS - 1);
    expect(contentOffset(rows(0))).toBe(0);
  });

  it('reveal a far-away row and land on it', () => {
    const target = 900_000;
    const scroll = scrollToReveal(rows(0), target);
    expect(scroll).not.toBeNull();
    const range = visibleRange(rows(scroll as number));
    expect(range.first).toBeLessThanOrEqual(target);
    expect(range.last).toBeGreaterThanOrEqual(target);
  });
});

describe('scroll to reveal', () => {
  const rows = (scroll: number): Axis => ({
    count: 1000,
    size: 22,
    header: 24,
    viewport: 244,
    scroll,
  });

  it('does nothing when the row is already fully visible', () => {
    expect(scrollToReveal(rows(0), 5)).toBeNull();
  });

  it('scrolls down just far enough, and back up to the row', () => {
    expect(scrollToReveal(rows(0), 10)).toBe(22);
    expect(scrollToReveal(rows(440), 3)).toBe(66);
  });
});

describe('keyboard movement', () => {
  const from = { row: 5, col: 5 };

  it('moves one cell with the arrow keys, Enter and Tab', () => {
    expect(moveSelection(from, 'ArrowDown', {}, 10)).toEqual({ row: 6, col: 5 });
    expect(moveSelection(from, 'ArrowLeft', {}, 10)).toEqual({ row: 5, col: 4 });
    expect(moveSelection(from, 'Enter', { shift: true }, 10)).toEqual({ row: 4, col: 5 });
    expect(moveSelection(from, 'Tab', {}, 10)).toEqual({ row: 5, col: 6 });
  });

  it('stops at the edges of the sheet', () => {
    expect(moveSelection({ row: 0, col: 0 }, 'ArrowUp', {}, 10)).toEqual({ row: 0, col: 0 });
    expect(moveSelection(from, 'ArrowDown', { ctrl: true }, 10)).toEqual({
      row: MAX_ROWS - 1,
      col: 5,
    });
    expect(moveSelection(from, 'ArrowRight', { ctrl: true }, 10)).toEqual({
      row: 5,
      col: MAX_COLS - 1,
    });
  });

  it('pages and goes home', () => {
    expect(moveSelection(from, 'PageDown', {}, 20)).toEqual({ row: 25, col: 5 });
    expect(moveSelection(from, 'PageUp', {}, 20)).toEqual({ row: 0, col: 5 });
    expect(moveSelection(from, 'Home', {}, 20)).toEqual({ row: 5, col: 0 });
    expect(moveSelection(from, 'Home', { ctrl: true }, 20)).toEqual({ row: 0, col: 0 });
  });

  it('ignores keys that do not move the selection', () => {
    expect(moveSelection(from, 'a', {}, 10)).toBeNull();
  });
});
