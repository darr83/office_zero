import { ZoomIn, ZoomOut } from 'lucide-react';
import type { ReactNode } from 'react';

export const ZOOM_MIN = 50;
export const ZOOM_MAX = 200;
export const ZOOM_STEP = 10;

/** Keeps a zoom percentage within range and on a whole step. */
export function clampZoom(percent: number): number {
  const stepped = Math.round(percent / ZOOM_STEP) * ZOOM_STEP;
  return Math.min(ZOOM_MAX, Math.max(ZOOM_MIN, stepped));
}

export interface StatusBarProps {
  /** Left-hand items, for example "Page 1 of 1". */
  children?: ReactNode;
  zoom: number;
  onZoom: (percent: number) => void;
}

/** The strip along the bottom of an application: document facts on the left, zoom on the right. */
export function StatusBar({ children, zoom, onZoom }: StatusBarProps) {
  return (
    <footer className="oz-statusbar">
      <div className="oz-statusbar-items">{children}</div>
      <div className="oz-statusbar-zoom">
        <button
          type="button"
          className="oz-icon-button"
          aria-label="Zoom out"
          disabled={zoom <= ZOOM_MIN}
          onClick={() => onZoom(clampZoom(zoom - ZOOM_STEP))}
        >
          <ZoomOut size={15} strokeWidth={1.8} aria-hidden="true" />
        </button>
        <input
          type="range"
          aria-label="Zoom"
          min={ZOOM_MIN}
          max={ZOOM_MAX}
          step={ZOOM_STEP}
          value={zoom}
          onChange={(event) => onZoom(clampZoom(Number(event.target.value)))}
        />
        <button
          type="button"
          className="oz-icon-button"
          aria-label="Zoom in"
          disabled={zoom >= ZOOM_MAX}
          onClick={() => onZoom(clampZoom(zoom + ZOOM_STEP))}
        >
          <ZoomIn size={15} strokeWidth={1.8} aria-hidden="true" />
        </button>
        <output className="oz-statusbar-zoom-value" aria-label="Zoom level">
          {zoom}%
        </output>
      </div>
    </footer>
  );
}
