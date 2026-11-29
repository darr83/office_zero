/** A paper size in millimetres. */
export interface PageSize {
  name: string;
  widthMm: number;
  heightMm: number;
}

export const PAGE_SIZES = {
  a4: { name: 'A4', widthMm: 210, heightMm: 297 },
  letter: { name: 'Letter', widthMm: 215.9, heightMm: 279.4 },
} as const satisfies Record<string, PageSize>;

const CSS_PIXELS_PER_MM = 96 / 25.4;

/** The size of a page on screen at a zoom percentage, in CSS pixels. */
export function pagePixels(size: PageSize, zoomPercent: number): { width: number; height: number } {
  const scale = (zoomPercent / 100) * CSS_PIXELS_PER_MM;
  return { width: Math.round(size.widthMm * scale), height: Math.round(size.heightMm * scale) };
}
