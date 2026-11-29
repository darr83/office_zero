/**
 * How Word properties look on screen, as CSS.
 *
 * Direct formatting becomes inline styles on each element. Styles become a
 * stylesheet made per document (`documentStyleSheet`), so the cascade does
 * the rest: document defaults, then table style, paragraph style, character
 * style and finally direct formatting.
 *
 * Spacing before and after a paragraph is padding, never margin, so that
 * nothing collapses and the page layout can add heights up exactly.
 */
import type { El, Style, WordDocument } from '@office-zero/engine-client';
import { attr, child, numberAttr, onOff, val } from '../model/props';

/** Fonts Word documents use most, and the metric-compatible fonts bundled with Office Zero. */
const FONT_SUBSTITUTES: Record<string, string> = {
  calibri: 'Carlito',
  'calibri light': 'Carlito',
  cambria: 'Caladea',
  arial: 'Liberation Sans',
  helvetica: 'Liberation Sans',
  'times new roman': 'Liberation Serif',
  times: 'Liberation Serif',
  'courier new': 'Liberation Mono',
  courier: 'Liberation Mono',
};

/**
 * Single line spacing as a multiple of the font size, from each font's own
 * metrics (ascent, descent and line gap). Word's "single" follows these.
 */
const LINE_RATIOS: Record<string, number> = {
  calibri: 1.2207,
  'calibri light': 1.2207,
  carlito: 1.2207,
  cambria: 1.1721,
  caladea: 1.1721,
  arial: 1.149,
  helvetica: 1.149,
  'liberation sans': 1.149,
  'times new roman': 1.149,
  'liberation serif': 1.149,
  'courier new': 1.1328,
  'liberation mono': 1.1328,
};

const DEFAULT_LINE_RATIO = 1.17;

const quote = (name: string) => `"${name.replace(/["\\]/g, '')}"`;

/** A CSS font-family list for a Word font name, with its bundled stand-in. */
export function fontStack(name: string): string {
  const substitute = FONT_SUBSTITUTES[name.toLowerCase()];
  const generic = /mono|courier|consol/i.test(name)
    ? 'monospace'
    : /times|serif|cambria|georgia|garamond|caladea/i.test(name) && !/sans/i.test(name)
      ? 'serif'
      : 'sans-serif';
  return [quote(name), substitute ? quote(substitute) : null, generic].filter(Boolean).join(', ');
}

export function lineRatio(name: string | undefined): number {
  return (name && LINE_RATIOS[name.toLowerCase()]) || DEFAULT_LINE_RATIO;
}

const HIGHLIGHTS: Record<string, string> = {
  yellow: '#ffff00',
  green: '#00ff00',
  cyan: '#00ffff',
  magenta: '#ff00ff',
  blue: '#0000ff',
  red: '#ff0000',
  darkBlue: '#000080',
  darkCyan: '#008080',
  darkGreen: '#008000',
  darkMagenta: '#800080',
  darkRed: '#800000',
  darkYellow: '#808000',
  darkGray: '#808080',
  lightGray: '#c0c0c0',
  black: '#000000',
  white: '#ffffff',
};

export function highlightColor(name: string | undefined): string | undefined {
  return name ? HIGHLIGHTS[name] : undefined;
}

export const HIGHLIGHT_NAMES = Object.keys(HIGHLIGHTS);

function hex(value: string | undefined): string | undefined {
  if (!value || value === 'auto' || !/^[0-9A-Fa-f]{6}$/.test(value)) return undefined;
  return `#${value.toLowerCase()}`;
}

const px = (twips: number) => `${Math.round((twips / 15) * 100) / 100}px`;

/** A Word border (`w:top`, `w:insideH`, ...) as a CSS border value. */
export function borderCss(border: El | undefined): string | undefined {
  if (!border) return undefined;
  const style = attr(border, 'w:val') ?? 'single';
  if (style === 'nil' || style === 'none') return 'none';
  // Eighths of a point.
  const eighths = numberAttr(border, 'w:sz') ?? 4;
  const width = Math.max(1, Math.round(((eighths / 8) * 4) / 3));
  const color = hex(attr(border, 'w:color')) ?? 'currentColor';
  const line =
    style === 'double'
      ? 'double'
      : style.includes('dash')
        ? 'dashed'
        : style === 'dotted'
          ? 'dotted'
          : 'solid';
  return `${style === 'double' ? Math.max(3, width) : width}px ${line} ${color}`;
}

/** The font family a `w:rFonts` names for Latin text, as CSS. */
export function fontFamilyCss(rfonts: El | undefined): { css: string; ratio: string } | undefined {
  if (!rfonts) return undefined;
  const themed = attr(rfonts, 'w:asciiTheme') ?? attr(rfonts, 'w:hAnsiTheme');
  if (themed) {
    const major = themed.startsWith('major');
    return {
      css: major ? 'var(--oz-font-major)' : 'var(--oz-font-minor)',
      ratio: major ? 'var(--oz-ratio-major)' : 'var(--oz-ratio-minor)',
    };
  }
  const name = attr(rfonts, 'w:ascii') ?? attr(rfonts, 'w:hAnsi');
  if (!name) return undefined;
  return { css: fontStack(name), ratio: String(lineRatio(name)) };
}

/** Run properties as CSS declarations. */
export function runDeclarations(rpr: readonly El[]): string[] {
  const out: string[] = [];
  const font = fontFamilyCss(child(rpr, 'w:rFonts'));
  if (font) {
    out.push(`font-family:${font.css}`);
    out.push(`--oz-font-ratio:${font.ratio}`);
  }
  const size = Number(val(rpr, 'w:sz'));
  if (size > 0) out.push(`font-size:${size / 2}pt`);
  const bold = onOff(rpr, 'w:b');
  if (bold !== undefined) out.push(`font-weight:${bold ? 700 : 400}`);
  const italic = onOff(rpr, 'w:i');
  if (italic !== undefined) out.push(`font-style:${italic ? 'italic' : 'normal'}`);
  const color = val(rpr, 'w:color');
  if (color === 'auto') out.push('color:var(--oz-auto-color, #000)');
  else if (hex(color)) out.push(`color:${hex(color)}`);
  const lines: string[] = [];
  const underline = val(rpr, 'w:u') ?? (child(rpr, 'w:u') ? 'single' : undefined);
  if (underline && underline !== 'none') lines.push('underline');
  if (onOff(rpr, 'w:strike') || onOff(rpr, 'w:dstrike')) lines.push('line-through');
  if (lines.length) {
    out.push(`text-decoration-line:${lines.join(' ')}`);
    if (underline === 'double') out.push('text-decoration-style:double');
    else if (underline?.startsWith('dot')) out.push('text-decoration-style:dotted');
    else if (underline?.startsWith('dash')) out.push('text-decoration-style:dashed');
    else if (underline?.startsWith('wave')) out.push('text-decoration-style:wavy');
    const underlineColor = hex(attr(child(rpr, 'w:u'), 'w:color'));
    if (underlineColor) out.push(`text-decoration-color:${underlineColor}`);
  } else if (underline === 'none' || onOff(rpr, 'w:strike') === false) {
    out.push('text-decoration-line:none');
  }
  const highlight = highlightColor(val(rpr, 'w:highlight'));
  const shading = hex(attr(child(rpr, 'w:shd'), 'w:fill'));
  if (highlight) out.push(`background-color:${highlight}`);
  else if (shading) out.push(`background-color:${shading}`);
  const vert = val(rpr, 'w:vertAlign');
  if (vert === 'superscript') out.push('vertical-align:super', 'font-size:65%');
  else if (vert === 'subscript') out.push('vertical-align:sub', 'font-size:65%');
  if (onOff(rpr, 'w:caps')) out.push('text-transform:uppercase');
  else if (onOff(rpr, 'w:caps') === false) out.push('text-transform:none');
  if (onOff(rpr, 'w:smallCaps')) out.push('font-variant-caps:small-caps');
  if (onOff(rpr, 'w:vanish')) out.push('display:none');
  const spacing = Number(val(rpr, 'w:spacing'));
  if (spacing) out.push(`letter-spacing:${px(spacing)}`);
  return out;
}

/** Paragraph properties as CSS declarations (not including list numbering). */
export function paragraphDeclarations(ppr: readonly El[]): string[] {
  const out: string[] = [];
  const jc = val(ppr, 'w:jc');
  if (jc) {
    const align =
      jc === 'center'
        ? 'center'
        : jc === 'right' || jc === 'end'
          ? 'right'
          : jc === 'both' || jc === 'distribute' || jc.startsWith('thai') || jc.endsWith('Kashida')
            ? 'justify'
            : 'left';
    out.push(`text-align:${align}`);
  }
  const ind = child(ppr, 'w:ind');
  if (ind) {
    const left = numberAttr(ind, 'w:left') ?? numberAttr(ind, 'w:start');
    const right = numberAttr(ind, 'w:right') ?? numberAttr(ind, 'w:end');
    const hanging = numberAttr(ind, 'w:hanging');
    const first = numberAttr(ind, 'w:firstLine');
    if (left !== undefined) out.push(`padding-left:${px(left)}`);
    if (right !== undefined) out.push(`padding-right:${px(right)}`);
    if (hanging !== undefined) out.push(`text-indent:${px(-hanging)}`);
    else if (first !== undefined) out.push(`text-indent:${px(first)}`);
  }
  const spacing = child(ppr, 'w:spacing');
  if (spacing) {
    const auto = (name: string) => {
      const value = attr(spacing, name);
      return value !== undefined && !['0', 'false', 'off'].includes(value);
    };
    const before = numberAttr(spacing, 'w:before');
    const after = numberAttr(spacing, 'w:after');
    if (auto('w:beforeAutospacing')) out.push('padding-top:18.67px');
    else if (before !== undefined) out.push(`padding-top:${px(before)}`);
    if (auto('w:afterAutospacing')) out.push('padding-bottom:18.67px');
    else if (after !== undefined) out.push(`padding-bottom:${px(after)}`);
    const line = numberAttr(spacing, 'w:line');
    if (line !== undefined && line > 0) {
      const rule = attr(spacing, 'w:lineRule') ?? 'auto';
      if (rule === 'exact') {
        out.push(`--oz-lh-exact:${px(line)}`, '--oz-lh-min:0px', '--oz-lh:1');
      } else if (rule === 'atLeast') {
        out.push('--oz-lh-exact:initial', `--oz-lh-min:${px(line)}`, '--oz-lh:1');
      } else {
        out.push('--oz-lh-exact:initial', '--oz-lh-min:0px', `--oz-lh:${line / 240}`);
      }
    }
  }
  const fill = hex(attr(child(ppr, 'w:shd'), 'w:fill'));
  if (fill) out.push(`background-color:${fill}`);
  const borders = child(ppr, 'w:pBdr');
  if (borders) {
    for (const side of ['top', 'bottom', 'left', 'right'] as const) {
      const css = borderCss(child(borders.c, `w:${side}`));
      if (css) out.push(`border-${side}:${css}`);
    }
  }
  return out;
}

const join = (declarations: string[]) => (declarations.length ? declarations.join(';') : null);

export function paragraphClass(ppr: readonly El[]): string {
  const style = val(ppr, 'w:pStyle');
  return style ? `oz-p ${paragraphStyleClass(style)}` : 'oz-p oz-ps-default';
}

/** Direct paragraph formatting. Where the paragraph is empty, its mark's run properties too. */
export function paragraphCss(ppr: readonly El[], empty = false): string | null {
  const declarations = paragraphDeclarations(ppr);
  if (empty) {
    const mark = child(ppr, 'w:rPr');
    if (mark?.c)
      declarations.push(...runDeclarations(mark.c).filter((d) => !d.startsWith('display')));
  }
  return join(declarations);
}

export function runClass(rpr: readonly El[]): string | null {
  const style = val(rpr, 'w:rStyle');
  return style ? characterStyleClass(style) : null;
}

export function runCss(rpr: readonly El[]): string | null {
  return join(runDeclarations(rpr));
}

const SIDES = ['top', 'left', 'bottom', 'right'] as const;

/** Border and cell-margin variables a table's properties set. */
function tableVariables(tblpr: readonly El[]): string[] {
  const out: string[] = [];
  const borders = child(tblpr, 'w:tblBorders');
  if (borders) {
    const names: Record<string, string> = {
      top: '--oz-bt',
      left: '--oz-bl',
      start: '--oz-bl',
      bottom: '--oz-bb',
      right: '--oz-br',
      end: '--oz-br',
      insideH: '--oz-bh',
      insideV: '--oz-bv',
    };
    for (const el of borders.c ?? []) {
      const name = names[el.n.replace('w:', '')];
      const css = borderCss(el);
      if (name && css) out.push(`${name}:${css}`);
    }
  }
  const margins = child(tblpr, 'w:tblCellMar');
  for (const el of margins?.c ?? []) {
    const side = el.n.replace('w:', '');
    const short = { top: 't', bottom: 'b', left: 'l', start: 'l', right: 'r', end: 'r' }[side];
    const width = numberAttr(el, 'w:w');
    if (short && width !== undefined && (attr(el, 'w:type') ?? 'dxa') === 'dxa')
      out.push(`--oz-cp${short}:${px(width)}`);
  }
  return out;
}

export function tableCss(tblpr: readonly El[]): string | null {
  const out = tableVariables(tblpr);
  const jc = val(tblpr, 'w:jc');
  if (jc === 'center') out.push('margin-left:auto', 'margin-right:auto');
  else if (jc === 'right' || jc === 'end') out.push('margin-left:auto');
  const indent = numberAttr(child(tblpr, 'w:tblInd'), 'w:w');
  if (indent && jc !== 'center') out.push(`margin-left:${px(indent)}`);
  return join(out);
}

export function cellCss(tcpr: readonly El[]): string | null {
  const out: string[] = [];
  const borders = child(tcpr, 'w:tcBorders');
  for (const side of SIDES) {
    const el =
      child(borders?.c, `w:${side}`) ??
      (side === 'left'
        ? child(borders?.c, 'w:start')
        : side === 'right'
          ? child(borders?.c, 'w:end')
          : undefined);
    const css = borderCss(el);
    if (css) out.push(`border-${side}:${css}`);
  }
  const fill = hex(attr(child(tcpr, 'w:shd'), 'w:fill'));
  if (fill) out.push(`background-color:${fill}`);
  const align = val(tcpr, 'w:vAlign');
  if (align === 'center') out.push('vertical-align:middle');
  else if (align === 'bottom') out.push('vertical-align:bottom');
  const margins = child(tcpr, 'w:tcMar');
  for (const el of margins?.c ?? []) {
    const side = el.n.replace('w:', '');
    const css = {
      top: 'top',
      bottom: 'bottom',
      left: 'left',
      start: 'left',
      right: 'right',
      end: 'right',
    }[side];
    const width = numberAttr(el, 'w:w');
    if (css && width !== undefined) out.push(`padding-${css}:${px(width)}`);
  }
  return join(out);
}

export function paragraphStyleClass(id: string): string {
  return `oz-ps-${safe(id)}`;
}

export function characterStyleClass(id: string): string {
  return `oz-cs-${safe(id)}`;
}

function safe(id: string): string {
  return id.replace(/[^A-Za-z0-9_-]/g, (ch) => `_${ch.charCodeAt(0).toString(16)}`);
}

/** Merges property lists: later lists win, attribute by attribute for the same element. */
export function mergeProps(...lists: (readonly El[] | undefined)[]): El[] {
  const out: El[] = [];
  for (const list of lists) {
    for (const el of list ?? []) {
      const index = out.findIndex((candidate) => candidate.n === el.n);
      if (index < 0) {
        out.push(el);
        continue;
      }
      const existing = out[index]!;
      if (
        el.n === 'w:rPr' ||
        el.n === 'w:tblBorders' ||
        el.n === 'w:pBdr' ||
        el.n === 'w:tblCellMar' ||
        el.n === 'w:tcBorders'
      ) {
        out[index] = { ...el, c: mergeProps(existing.c, el.c) };
      } else if (
        el.n === 'w:ind' ||
        el.n === 'w:spacing' ||
        el.n === 'w:rFonts' ||
        el.n === 'w:numPr'
      ) {
        const attrs = [...(existing.a ?? [])];
        for (const [key, value] of el.a ?? []) {
          const at = attrs.findIndex(([name]) => name === key);
          if (at < 0) attrs.push([key, value]);
          else attrs[at] = [key, value];
        }
        // A left indent with a first-line indent replaces a hanging one, and the other way round.
        const filtered =
          el.n === 'w:ind'
            ? attrs.filter(([key]) =>
                key === 'w:hanging'
                  ? !el.a?.some(([k]) => k === 'w:firstLine') ||
                    el.a.some(([k]) => k === 'w:hanging')
                  : key === 'w:firstLine'
                    ? !el.a?.some(([k]) => k === 'w:hanging') ||
                      el.a.some(([k]) => k === 'w:firstLine')
                    : true,
              )
            : attrs;
        const children = el.n === 'w:numPr' ? mergeProps(existing.c, el.c) : el.c;
        out[index] = { n: el.n, a: filtered, ...(children ? { c: children } : {}) };
      } else {
        out[index] = el;
      }
    }
  }
  return out;
}

/** Looks styles up by id and resolves `basedOn` chains. */
export class StyleTable {
  readonly byId = new Map<string, Style>();
  private readonly resolved = new Map<string, { ppr: El[]; rpr: El[]; tblpr: El[]; tcpr: El[] }>();
  readonly defaultParagraph: string | undefined;
  readonly defaultTable: string | undefined;

  constructor(readonly document: Pick<WordDocument, 'styles'>) {
    for (const style of document.styles.styles) this.byId.set(style.id, style);
    this.defaultParagraph = document.styles.styles.find(
      (s) => s.kind === 'paragraph' && s.isDefault,
    )?.id;
    this.defaultTable = document.styles.styles.find((s) => s.kind === 'table' && s.isDefault)?.id;
  }

  /** A style's properties merged with those of the styles it is based on. */
  resolve(id: string | undefined): { ppr: El[]; rpr: El[]; tblpr: El[]; tcpr: El[] } {
    const empty = { ppr: [], rpr: [], tblpr: [], tcpr: [] };
    if (!id) return empty;
    const cached = this.resolved.get(id);
    if (cached) return cached;
    const chain: Style[] = [];
    let current = this.byId.get(id);
    while (current && !chain.includes(current) && chain.length < 20) {
      chain.unshift(current);
      current = current.basedOn ? this.byId.get(current.basedOn) : undefined;
    }
    const result = {
      ppr: mergeProps(...chain.map((s) => s.ppr)),
      rpr: mergeProps(...chain.map((s) => s.rpr)),
      tblpr: mergeProps(...chain.map((s) => s.tblpr)),
      tcpr: mergeProps(...chain.map((s) => s.tcpr)),
    };
    this.resolved.set(id, result);
    return result;
  }

  /** The paragraph properties that apply to a paragraph: defaults, style, then direct. */
  paragraph(ppr: readonly El[]): El[] {
    const style = val(ppr, 'w:pStyle') ?? this.defaultParagraph;
    return mergeProps(this.document.styles.defaultPpr, this.resolve(style).ppr, ppr);
  }

  /** The font of a paragraph's text, ignoring direct run formatting. */
  paragraphFont(ppr: readonly El[]): El[] {
    const style = val(ppr, 'w:pStyle') ?? this.defaultParagraph;
    return mergeProps(this.document.styles.defaultRpr, this.resolve(style).rpr);
  }

  /** The style id of a run, when it has a character style. */
  runStyle(rpr: readonly El[]): string | undefined {
    return val(rpr, 'w:rStyle');
  }
}

function block(selector: string, declarations: string[]): string {
  return declarations.length ? `${selector}{${declarations.join(';')}}\n` : '';
}

/**
 * The stylesheet for one document's styles, scoped to `.oz-doc[data-oz-doc=id]`.
 * Headers, footers and the document body all use it.
 */
export function documentStyleSheet(document: WordDocument, scopeId: string): string {
  const scope = `.oz-doc[data-oz-doc="${scopeId}"]`;
  const table = new StyleTable(document);
  const major = document.majorFont ?? 'Calibri Light';
  const minor = document.minorFont ?? 'Calibri';
  let css = block(scope, [
    `--oz-font-major:${fontStack(major)}`,
    `--oz-font-minor:${fontStack(minor)}`,
    `--oz-ratio-major:${lineRatio(major)}`,
    `--oz-ratio-minor:${lineRatio(minor)}`,
    `--oz-font-ratio:var(--oz-ratio-minor)`,
    'font-family:var(--oz-font-minor)',
    'font-size:10pt',
    ...runDeclarations(document.styles.defaultRpr),
  ]);
  css += block(`:where(${scope}) p`, paragraphDeclarations(document.styles.defaultPpr));
  const defaultTable = table.defaultTable;
  for (const style of document.styles.styles) {
    const resolved = table.resolve(style.id);
    if (style.kind === 'paragraph') {
      const selectors = [`${scope} .${paragraphStyleClass(style.id)}`];
      if (style.id === table.defaultParagraph) selectors.push(`${scope} .oz-ps-default`);
      const declarations = [
        ...paragraphDeclarations(resolved.ppr),
        ...runDeclarations(resolved.rpr),
      ];
      css += block(selectors.join(','), declarations);
    } else if (style.kind === 'character') {
      css += block(`${scope} .${characterStyleClass(style.id)}`, runDeclarations(resolved.rpr));
    } else if (style.kind === 'table') {
      const selectors = [`${scope} .oz-ts-${safe(style.id)}`];
      if (style.id === defaultTable) selectors.push(`${scope} .oz-table:not([class*="oz-ts-"])`);
      css += block(selectors.join(','), [
        ...tableVariables(resolved.tblpr),
        ...runDeclarations(resolved.rpr),
      ]);
      const tableSelectors = selectors.map((s) => `:where(${s.replace(scope, '').trim()}) p`);
      css += block(
        tableSelectors.map((s) => `:where(${scope}) ${s}`).join(','),
        paragraphDeclarations(resolved.ppr),
      );
    }
  }
  return css;
}
