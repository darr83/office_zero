/** A slide size in English Metric Units, the unit PowerPoint files use. */
export interface SlideSize {
  name: string;
  widthEmu: number;
  heightEmu: number;
}

export const SLIDE_SIZES = {
  widescreen: { name: 'Widescreen (16:9)', widthEmu: 12_192_000, heightEmu: 6_858_000 },
  standard: { name: 'Standard (4:3)', widthEmu: 9_144_000, heightEmu: 6_858_000 },
} as const satisfies Record<string, SlideSize>;

const EMU_PER_CSS_PIXEL = 9525;

/** The size of a slide on screen at a zoom percentage, in CSS pixels. */
export function slidePixels(
  size: SlideSize,
  zoomPercent: number,
): { width: number; height: number } {
  const scale = zoomPercent / 100 / EMU_PER_CSS_PIXEL;
  return { width: Math.round(size.widthEmu * scale), height: Math.round(size.heightEmu * scale) };
}
