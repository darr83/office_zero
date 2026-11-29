import { columnLabel, type CellRef, type GridMetrics, type VisibleRange } from './geometry';

export interface GridColours {
  sheet: string;
  grid: string;
  head: string;
  headText: string;
  border: string;
  accent: string;
  accentSoft: string;
  accentText: string;
}

export interface GridFrame {
  width: number;
  height: number;
  metrics: GridMetrics;
  rows: VisibleRange;
  cols: VisibleRange;
  selection: CellRef;
  colours: GridColours;
  font: string;
}

/**
 * Paints one frame of the grid: only the rows and columns in view, so a
 * million-row sheet costs the same to draw as a ten-row one.
 */
export function drawGrid(context: CanvasRenderingContext2D, frame: GridFrame): void {
  const { width, height, metrics, rows, cols, selection, colours } = frame;
  const { rowHeight, colWidth, headerWidth, headerHeight } = metrics;

  context.fillStyle = colours.sheet;
  context.fillRect(0, 0, width, height);

  // Cell grid lines, on half pixels so they stay one pixel wide.
  context.strokeStyle = colours.grid;
  context.lineWidth = 1;
  context.beginPath();
  for (let row = rows.first; row <= rows.last + 1; row += 1) {
    const y = Math.round(rows.start + (row - rows.first) * rowHeight) + 0.5;
    if (y >= headerHeight) {
      context.moveTo(headerWidth, y);
      context.lineTo(width, y);
    }
  }
  for (let col = cols.first; col <= cols.last + 1; col += 1) {
    const x = Math.round(cols.start + (col - cols.first) * colWidth) + 0.5;
    if (x >= headerWidth) {
      context.moveTo(x, headerHeight);
      context.lineTo(x, height);
    }
  }
  context.stroke();

  // The selected cell, clipped so it slides under the headers.
  const selectionX = cols.start + (selection.col - cols.first) * colWidth;
  const selectionY = rows.start + (selection.row - rows.first) * rowHeight;
  context.save();
  context.beginPath();
  context.rect(headerWidth, headerHeight, width - headerWidth, height - headerHeight);
  context.clip();
  context.strokeStyle = colours.accent;
  context.lineWidth = 2;
  context.strokeRect(selectionX + 1, selectionY + 1, colWidth - 1, rowHeight - 1);
  context.restore();

  // Headers, drawn last so cells never show through them.
  context.font = frame.font;
  context.textBaseline = 'middle';
  context.textAlign = 'center';
  const header = (x: number, y: number, w: number, h: number, label: string, selected: boolean) => {
    context.fillStyle = selected ? colours.accentSoft : colours.head;
    context.fillRect(x, y, w, h);
    context.strokeStyle = colours.border;
    context.lineWidth = 1;
    context.strokeRect(Math.round(x) + 0.5, Math.round(y) + 0.5, w, h);
    context.fillStyle = selected ? colours.accentText : colours.headText;
    context.fillText(label, x + w / 2, y + h / 2 + 1, w - 4);
  };

  context.save();
  context.beginPath();
  context.rect(headerWidth, 0, width - headerWidth, headerHeight + 1);
  context.clip();
  for (let col = cols.first; col <= cols.last; col += 1) {
    const x = cols.start + (col - cols.first) * colWidth;
    header(x, 0, colWidth, headerHeight, columnLabel(col), col === selection.col);
  }
  context.restore();

  context.save();
  context.beginPath();
  context.rect(0, headerHeight, headerWidth + 1, height - headerHeight);
  context.clip();
  for (let row = rows.first; row <= rows.last; row += 1) {
    const y = rows.start + (row - rows.first) * rowHeight;
    header(0, y, headerWidth, rowHeight, String(row + 1), row === selection.row);
  }
  context.restore();

  // The corner where the two header strips meet.
  context.fillStyle = colours.head;
  context.fillRect(0, 0, headerWidth, headerHeight);
  context.strokeStyle = colours.border;
  context.strokeRect(0.5, 0.5, headerWidth, headerHeight);
}
