/**
 * What is on each page, read back from the laid-out editor, for PDF export
 * and printing. Everything is placed where the editor drew it, so the PDF
 * matches the screen.
 */
import type { DisplayFont, DisplayItem, DisplayList } from '@office-zero/engine-client';
import type { Layout } from './layout';

const GENERIC = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui']);

/** `rgb(…)` from computed style as `#rrggbb`, or null when transparent. */
export function cssColor(value: string): string | null {
  const match = /rgba?\(([^)]+)\)/.exec(value);
  if (!match) return value.startsWith('#') ? value : null;
  const parts = match[1]!
    .split(/[\s,/]+/)
    .filter(Boolean)
    .map(Number);
  const [r = 0, g = 0, b = 0, a = 1] = parts;
  if (a === 0) return null;
  const hex = (n: number) =>
    Math.max(0, Math.min(255, Math.round(n)))
      .toString(16)
      .padStart(2, '0');
  return `#${hex(r)}${hex(g)}${hex(b)}`;
}

export function fontFamilies(css: string): string[] {
  return css
    .split(',')
    .map((name) => name.trim().replace(/^["']|["']$/g, ''))
    .filter((name) => name && !GENERIC.has(name.toLowerCase()));
}

const ascentCache = new Map<string, number>();

/** How far down its text box a font's baseline sits, as a fraction of the box. */
function baselineRatio(font: string): number {
  let ratio = ascentCache.get(font);
  if (ratio === undefined) {
    ratio = 0.8;
    try {
      const context = document.createElement('canvas').getContext('2d');
      if (context) {
        context.font = font;
        const metrics = context.measureText('Hxg');
        const ascent = metrics.fontBoundingBoxAscent;
        const descent = metrics.fontBoundingBoxDescent;
        if (ascent > 0 && descent >= 0) ratio = ascent / (ascent + descent);
      }
    } catch {
      // Keep the usual value.
    }
    ascentCache.set(font, ratio);
  }
  return ratio;
}

function transform(text: string, style: CSSStyleDeclaration): string {
  if (style.textTransform === 'uppercase') return text.toUpperCase();
  if (style.textTransform === 'lowercase') return text.toLowerCase();
  return text;
}

function isSkipped(element: Element | null): boolean {
  return !!element?.closest('.oz-page-spacer, .oz-measure-skip, .ProseMirror-widget.oz-skip');
}

/** Builds the display list for every page in the layout. */
export function buildDisplayList(
  stage: HTMLElement,
  layout: Layout,
  scale: number,
  title?: string,
): DisplayList {
  const origin = stage.getBoundingClientRect();
  const pages = layout.pages.map((page) => ({
    width: page.width,
    height: page.height,
    items: [] as DisplayItem[],
  }));
  const backgrounds: DisplayItem[][] = pages.map(() => []);
  const lines: DisplayItem[][] = pages.map(() => []);
  const fonts: DisplayFont[] = [];
  const fontIndex = new Map<string, number>();

  const toPage = (left: number, top: number) => {
    const x = (left - origin.left) / scale;
    const y = (top - origin.top) / scale;
    let index = 0;
    for (let i = 0; i < layout.pages.length; i += 1) {
      if (layout.pages[i]!.top <= y + 0.5) index = i;
    }
    const page = layout.pages[index]!;
    return { index, x: x - page.left, y: y - page.top };
  };

  const fontOf = (style: CSSStyleDeclaration): number => {
    const families = fontFamilies(style.fontFamily);
    const weight = Number.parseInt(style.fontWeight, 10) || 400;
    const italic = style.fontStyle === 'italic' || style.fontStyle.startsWith('oblique');
    const key = `${families.join('|')}/${weight}/${italic}`;
    let index = fontIndex.get(key);
    if (index === undefined) {
      index = fonts.length;
      fonts.push({ families, weight, italic, css: style.fontFamily });
      fontIndex.set(key, index);
    }
    return index;
  };

  // Backgrounds and borders of blocks, cells and highlighted text.
  for (const element of stage.querySelectorAll<HTMLElement>(
    '.oz-doc p, .oz-doc td, .oz-doc span',
  )) {
    if (isSkipped(element) || element.classList.contains('oz-find-match')) continue;
    const style = getComputedStyle(element);
    const fill = cssColor(style.backgroundColor);
    const rects =
      element.tagName === 'SPAN'
        ? [...element.getClientRects()]
        : [element.getBoundingClientRect()];
    if (fill) {
      for (const rect of rects) {
        if (rect.width <= 0 || rect.height <= 0) continue;
        const at = toPage(rect.left, rect.top);
        backgrounds[at.index]!.push({
          k: 'rect',
          x: at.x,
          y: at.y,
          w: rect.width / scale,
          h: rect.height / scale,
          c: fill,
        });
      }
    }
    if (element.tagName === 'SPAN') continue;
    const rect = rects[0]!;
    const sides = [
      ['Top', rect.left, rect.top, rect.right, rect.top],
      ['Bottom', rect.left, rect.bottom, rect.right, rect.bottom],
      ['Left', rect.left, rect.top, rect.left, rect.bottom],
      ['Right', rect.right, rect.top, rect.right, rect.bottom],
    ] as const;
    for (const [side, x1, y1, x2, y2] of sides) {
      const width = Number.parseFloat(style.getPropertyValue(`border-${side.toLowerCase()}-width`));
      const kind = style.getPropertyValue(`border-${side.toLowerCase()}-style`);
      if (!width || kind === 'none' || kind === 'hidden') continue;
      const color =
        cssColor(style.getPropertyValue(`border-${side.toLowerCase()}-color`)) ?? '#000000';
      const start = toPage(x1, y1);
      const end = toPage(x2, y2);
      lines[start.index]!.push({
        k: 'line',
        x1: start.x,
        y1: start.y,
        x2: end.x,
        y2: start.y + (end.y - start.y),
        w: width,
        c: color,
        ...(kind === 'dashed' || kind === 'dotted' ? { dash: true } : {}),
      });
    }
  }

  // Pictures.
  for (const img of stage.querySelectorAll<HTMLImageElement>('img[data-oz-media]')) {
    if (isSkipped(img)) continue;
    const rect = img.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) continue;
    const at = toPage(rect.left, rect.top);
    pages[at.index]!.items.push({
      k: 'image',
      x: at.x,
      y: at.y,
      w: rect.width / scale,
      h: rect.height / scale,
      src: img.dataset.ozMedia!,
    });
  }

  // Text, word by word.
  const walker = document.createTreeWalker(stage, NodeFilter.SHOW_TEXT);
  const range = document.createRange();
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    const parent = node.parentElement;
    if (!parent || isSkipped(parent) || !parent.closest('.oz-doc')) continue;
    const text = node.data;
    if (!text.trim()) continue;
    const style = getComputedStyle(parent);
    if (style.visibility === 'hidden' || style.display === 'none') continue;
    const size = Number.parseFloat(style.fontSize);
    const color = cssColor(style.color) ?? '#000000';
    const font = fontOf(style);
    const ratio = baselineRatio(
      `${style.fontStyle} ${style.fontWeight} ${style.fontSize} ${style.fontFamily}`,
    );
    let decoration = '';
    for (
      let el: HTMLElement | null = parent;
      el && !/^(P|TD|DIV)$/.test(el.tagName);
      el = el.parentElement
    ) {
      decoration += ` ${getComputedStyle(el).textDecorationLine}`;
    }
    const underline = decoration.includes('underline');
    const strike = decoration.includes('line-through');
    for (const token of text.matchAll(/\S+/g)) {
      range.setStart(node, token.index);
      range.setEnd(node, token.index + token[0].length);
      const rects = [...range.getClientRects()].filter((r) => r.width > 0);
      const pieces: [string, DOMRect][] =
        rects.length === 1
          ? [[token[0], rects[0]!]]
          : [...token[0]].flatMap((ch, i): [string, DOMRect][] => {
              range.setStart(node, token.index + i);
              range.setEnd(node, token.index + i + ch.length);
              const r = range.getBoundingClientRect();
              return r.width > 0 ? [[ch, r]] : [];
            });
      for (const [piece, rect] of pieces) {
        const at = toPage(rect.left, rect.top);
        const height = rect.height / scale;
        const baseline = at.y + height * ratio;
        pages[at.index]!.items.push({
          k: 'text',
          x: at.x,
          y: baseline,
          s: size,
          f: font,
          c: color,
          t: transform(piece, style),
          top: at.y,
        });
        const width = rect.width / scale;
        if (underline) {
          lines[at.index]!.push({
            k: 'line',
            x1: at.x,
            y1: baseline + size * 0.12,
            x2: at.x + width,
            y2: baseline + size * 0.12,
            w: Math.max(0.75, size / 15),
            c: color,
          });
        }
        if (strike) {
          lines[at.index]!.push({
            k: 'line',
            x1: at.x,
            y1: baseline - size * 0.28,
            x2: at.x + width,
            y2: baseline - size * 0.28,
            w: Math.max(0.75, size / 15),
            c: color,
          });
        }
      }
    }
  }

  // Links.
  for (const anchor of stage.querySelectorAll<HTMLAnchorElement>('.oz-doc a[href]')) {
    const url = anchor.getAttribute('href') ?? '';
    if (!/^(https?:|mailto:)/i.test(url)) continue;
    for (const rect of anchor.getClientRects()) {
      if (rect.width <= 0) continue;
      const at = toPage(rect.left, rect.top);
      pages[at.index]!.items.push({
        k: 'link',
        x: at.x,
        y: at.y,
        w: rect.width / scale,
        h: rect.height / scale,
        url,
      });
    }
  }

  return {
    ...(title ? { title } : {}),
    fonts,
    pages: pages.map((page, index) => ({
      ...page,
      items: [...backgrounds[index]!, ...lines[index]!, ...page.items],
    })),
  };
}
