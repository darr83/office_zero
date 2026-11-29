/**
 * Page setup: sections, their page size and margins, and which headers and
 * footers they use.
 */
import type { El } from '@office-zero/engine-client';
import type { Node } from 'prosemirror-model';
import { attr, child, numberAttr, onOff, val } from '../model/props';

export type SectionStart = 'nextPage' | 'continuous' | 'evenPage' | 'oddPage' | 'nextColumn';

export interface SectionGeometry {
  /** Page size and margins in CSS pixels. */
  width: number;
  height: number;
  top: number;
  bottom: number;
  left: number;
  right: number;
  /** Distance from the page edge to the header and footer. */
  header: number;
  footer: number;
  start: SectionStart;
  titlePage: boolean;
  /** Header and footer relationship ids by type: default, first and even. */
  headers: Partial<Record<'default' | 'first' | 'even', string>>;
  footers: Partial<Record<'default' | 'first' | 'even', string>>;
  /** Page number to start at, when the section restarts numbering. */
  pageStart?: number;
  columns: number;
}

const A4 = { w: 11906, h: 16838 };

export function sectionGeometry(sectPr: readonly El[]): SectionGeometry {
  const size = child(sectPr, 'w:pgSz');
  const margins = child(sectPr, 'w:pgMar');
  const twips = (el: El | undefined, name: string, fallback: number) =>
    Math.abs(numberAttr(el, name) ?? fallback) / 15;
  const references = (name: string) => {
    const out: SectionGeometry['headers'] = {};
    for (const el of sectPr.filter((candidate) => candidate.n === name)) {
      const type = attr(el, 'w:type') ?? 'default';
      const id = attr(el, 'r:id');
      if (id && (type === 'default' || type === 'first' || type === 'even')) out[type] = id;
    }
    return out;
  };
  const start = (val(sectPr, 'w:type') ?? 'nextPage') as SectionStart;
  const pageStart = numberAttr(child(sectPr, 'w:pgNumType'), 'w:start');
  const columns = numberAttr(child(sectPr, 'w:cols'), 'w:num') ?? 1;
  return {
    width: twips(size, 'w:w', A4.w),
    height: twips(size, 'w:h', A4.h),
    top: twips(margins, 'w:top', 1440),
    bottom: twips(margins, 'w:bottom', 1440),
    left: twips(margins, 'w:left', 1440),
    right: twips(margins, 'w:right', 1440),
    header: twips(margins, 'w:header', 708),
    footer: twips(margins, 'w:footer', 708),
    start,
    titlePage: onOff(sectPr, 'w:titlePg') === true,
    headers: references('w:headerReference'),
    footers: references('w:footerReference'),
    ...(pageStart !== undefined ? { pageStart } : {}),
    columns,
  };
}

/** The sections of a document, and for each top-level block the section it is in. */
export function documentSections(doc: Node): {
  sections: SectionGeometry[];
  blockSection: number[];
} {
  const sections: SectionGeometry[] = [];
  const blockSection: number[] = [];
  doc.forEach((node) => {
    blockSection.push(sections.length);
    if (node.type.name === 'paragraph') {
      const sectPr = child(node.attrs.ppr as El[], 'w:sectPr');
      if (sectPr) sections.push(sectionGeometry(sectPr.c ?? []));
    }
  });
  sections.push(sectionGeometry(doc.attrs.section as El[]));
  return { sections, blockSection };
}

/** Standard paper sizes in twentieths of a point, portrait. */
export const PAPER_SIZES = {
  a4: { label: 'A4', w: 11906, h: 16838 },
  letter: { label: 'Letter', w: 12240, h: 15840 },
  legal: { label: 'Legal', w: 12240, h: 20160 },
  a5: { label: 'A5', w: 8391, h: 11906 },
  a3: { label: 'A3', w: 16838, h: 23811 },
} as const;

export type PaperSize = keyof typeof PAPER_SIZES;

/** Margin presets, as Word offers them, in twentieths of a point. */
export const MARGIN_PRESETS = {
  normal: { label: 'Normal', top: 1440, bottom: 1440, left: 1440, right: 1440 },
  narrow: { label: 'Narrow', top: 720, bottom: 720, left: 720, right: 720 },
  moderate: { label: 'Moderate', top: 1440, bottom: 1440, left: 1080, right: 1080 },
  wide: { label: 'Wide', top: 1440, bottom: 1440, left: 2880, right: 2880 },
} as const;

export type MarginPreset = keyof typeof MARGIN_PRESETS;

/** The paper size a section uses, if it is a standard one. */
export function paperSizeOf(sectPr: readonly El[]): { size: PaperSize | null; landscape: boolean } {
  const pg = child(sectPr, 'w:pgSz');
  const w = numberAttr(pg, 'w:w') ?? A4.w;
  const h = numberAttr(pg, 'w:h') ?? A4.h;
  const landscape = w > h;
  const short = Math.min(w, h);
  const long = Math.max(w, h);
  const found = (Object.keys(PAPER_SIZES) as PaperSize[]).find(
    (key) => Math.abs(PAPER_SIZES[key].w - short) < 30 && Math.abs(PAPER_SIZES[key].h - long) < 30,
  );
  return { size: found ?? null, landscape };
}

export function marginPresetOf(sectPr: readonly El[]): MarginPreset | null {
  const pg = child(sectPr, 'w:pgMar');
  const get = (name: string) => Math.abs(numberAttr(pg, name) ?? 1440);
  return (
    (Object.keys(MARGIN_PRESETS) as MarginPreset[]).find((key) => {
      const preset = MARGIN_PRESETS[key];
      return (
        Math.abs(get('w:top') - preset.top) < 10 &&
        Math.abs(get('w:bottom') - preset.bottom) < 10 &&
        Math.abs(get('w:left') - preset.left) < 10 &&
        Math.abs(get('w:right') - preset.right) < 10
      );
    }) ?? null
  );
}
