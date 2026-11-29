/**
 * The editor's document schema.
 *
 * Each node keeps the Word properties it came with (`ppr`, `rpr`, `tcpr`, and
 * so on) as plain data, so whatever the editor does not understand is saved
 * back exactly as it was read. How the properties look on screen is worked
 * out in `css.ts`; this file only says how they travel in and out of the DOM.
 */
import type { Attrs, El } from '@office-zero/engine-client';
import { Schema, type DOMOutputSpec, type Mark, type Node } from 'prosemirror-model';
import { cellCss, paragraphCss, paragraphClass, runCss, runClass, tableCss } from './css';
import { attr, child, emuToPx, val } from '../model/props';

function json(element: HTMLElement, name: string): unknown {
  const raw = element.getAttribute(name);
  if (!raw) return undefined;
  try {
    return JSON.parse(raw) as unknown;
  } catch {
    return undefined;
  }
}

const list = (value: unknown): El[] => (Array.isArray(value) ? (value as El[]) : []);
const pairs = (value: unknown): Attrs => (Array.isArray(value) ? (value as Attrs) : []);

/** Run properties for HTML pasted from elsewhere: only the basics carry over. */
function pastedRun(element: HTMLElement): El[] {
  const rpr: El[] = [];
  const tag = element.tagName.toLowerCase();
  const style = element.style;
  if (
    tag === 'b' ||
    tag === 'strong' ||
    Number(style.fontWeight) >= 600 ||
    style.fontWeight === 'bold'
  )
    rpr.push({ n: 'w:b' });
  if (tag === 'i' || tag === 'em' || style.fontStyle === 'italic') rpr.push({ n: 'w:i' });
  if (tag === 'u' || style.textDecoration.includes('underline'))
    rpr.push({ n: 'w:u', a: [['w:val', 'single']] });
  if (tag === 's' || tag === 'strike' || style.textDecoration.includes('line-through'))
    rpr.push({ n: 'w:strike' });
  return rpr;
}

const HEADINGS: Record<string, string> = { h1: 'Heading1', h2: 'Heading2', h3: 'Heading3' };

export const schema = new Schema({
  nodes: {
    doc: {
      content: 'block+',
      attrs: { section: { default: [] } },
    },
    paragraph: {
      group: 'block',
      content: 'inline*',
      attrs: { src: { default: null }, attrs: { default: [] }, ppr: { default: [] } },
      parseDOM: [
        {
          tag: 'p[data-oz-ppr]',
          getAttrs: (dom) => ({ ppr: list(json(dom, 'data-oz-ppr')) }),
        },
        ...Object.entries(HEADINGS).map(([tag, style]) => ({
          tag,
          getAttrs: () => ({ ppr: [{ n: 'w:pStyle', a: [['w:val', style]] as Attrs }] }),
        })),
        { tag: 'p' },
        { tag: 'li' },
        { tag: 'h4' },
        { tag: 'h5' },
        { tag: 'h6' },
        { tag: 'pre', preserveWhitespace: 'full' as const },
      ],
      toDOM(node): DOMOutputSpec {
        const ppr = node.attrs.ppr as El[];
        return [
          'p',
          {
            class: paragraphClass(ppr),
            style: paragraphCss(ppr, node.content.size === 0),
            'data-oz-ppr': ppr.length ? JSON.stringify(ppr) : null,
          },
          0,
        ];
      },
    },
    text: { group: 'inline' },
    hard_break: {
      group: 'inline',
      inline: true,
      selectable: false,
      marks: 'link',
      attrs: { br: { default: [] }, rpr: { default: [] }, ra: { default: [] } },
      parseDOM: [
        {
          tag: 'br',
          getAttrs: (dom) => ({ br: pairs(json(dom, 'data-oz-br')) }),
        },
      ],
      toDOM(node): DOMOutputSpec {
        const br = node.attrs.br as Attrs;
        const type = br.find(([key]) => key === 'w:type')?.[1];
        const attrs = { 'data-oz-br': br.length ? JSON.stringify(br) : null };
        if (type === 'page' || type === 'column') {
          return ['span', { ...attrs, class: 'oz-page-break', 'data-type': type }, ['br']];
        }
        return ['br', attrs];
      },
    },
    image: {
      group: 'inline',
      inline: true,
      atom: true,
      draggable: true,
      marks: 'link',
      attrs: {
        rid: { default: null },
        media: { default: null },
        part: { default: null },
        cx: { default: 952500 },
        cy: { default: 952500 },
        xml: { default: null },
        descr: { default: '' },
        anchor: { default: false },
        rpr: { default: [] },
        ra: { default: [] },
      },
      toDOM(node): DOMOutputSpec {
        // The editor shows pictures through a node view; this is for copying.
        return [
          'img',
          {
            alt: node.attrs.descr as string,
            'data-oz-media':
              (node.attrs.media as string | null) ?? (node.attrs.part as string | null),
            width: Math.round(emuToPx(node.attrs.cx as number)),
            height: Math.round(emuToPx(node.attrs.cy as number)),
          },
        ];
      },
    },
    opaque_inline: {
      group: 'inline',
      inline: true,
      atom: true,
      marks: 'link',
      attrs: {
        xml: { default: '' },
        text: { default: null },
        kind: { default: 'other' },
        instr: { default: null },
        cx: { default: null },
        cy: { default: null },
      },
      toDOM(node): DOMOutputSpec {
        const field = fieldName(node.attrs.instr as string | null);
        return [
          'span',
          {
            class: `oz-opaque oz-opaque-${node.attrs.kind as string}`,
            contenteditable: 'false',
            'data-field': field,
            title: kindLabel(node.attrs.kind as string),
          },
          (node.attrs.text as string | null) || placeholder(node.attrs.kind as string),
        ];
      },
    },
    table: {
      group: 'block',
      content: 'table_row+',
      tableRole: 'table',
      isolating: true,
      attrs: {
        src: { default: null },
        attrs: { default: [] },
        tblpr: { default: [] },
        grid: { default: [] },
      },
      toDOM(node): DOMOutputSpec {
        const tblpr = node.attrs.tblpr as El[];
        const styleId = val(tblpr, 'w:tblStyle');
        return [
          'table',
          {
            class: styleId ? `oz-table ${tableStyleClass(styleId)}` : 'oz-table',
            style: tableCss(tblpr),
          },
          ['tbody', 0],
        ];
      },
      parseDOM: [{ tag: 'table' }],
    },
    table_row: {
      content: '(table_cell | table_header)*',
      tableRole: 'row',
      attrs: { attrs: { default: [] }, trpr: { default: [] }, tblprEx: { default: [] } },
      toDOM(node): DOMOutputSpec {
        const height = child(node.attrs.trpr as El[], 'w:trHeight');
        const twips = Number(attr(height, 'w:val') ?? 0);
        return ['tr', twips > 0 ? { style: `height:${twips / 15}px` } : {}, 0];
      },
      parseDOM: [{ tag: 'tr' }],
    },
    table_cell: {
      content: 'block+',
      tableRole: 'cell',
      isolating: true,
      attrs: {
        colspan: { default: 1 },
        rowspan: { default: 1 },
        colwidth: { default: null },
        attrs: { default: [] },
        tcpr: { default: [] },
      },
      toDOM(node): DOMOutputSpec {
        const attrs: Record<string, string> = {};
        if ((node.attrs.colspan as number) !== 1) attrs.colspan = String(node.attrs.colspan);
        if ((node.attrs.rowspan as number) !== 1) attrs.rowspan = String(node.attrs.rowspan);
        const css = cellCss(node.attrs.tcpr as El[]);
        if (css) attrs.style = css;
        return ['td', attrs, 0];
      },
      parseDOM: [
        {
          tag: 'td',
          getAttrs: (dom) => ({
            colspan: Number(dom.getAttribute('colspan') ?? 1) || 1,
            rowspan: Number(dom.getAttribute('rowspan') ?? 1) || 1,
          }),
        },
        {
          tag: 'th',
          getAttrs: (dom) => ({
            colspan: Number(dom.getAttribute('colspan') ?? 1) || 1,
            rowspan: Number(dom.getAttribute('rowspan') ?? 1) || 1,
          }),
        },
      ],
    },
    // Required by the table commands; Word has no header cells, so it is never made.
    table_header: {
      content: 'block+',
      tableRole: 'header_cell',
      isolating: true,
      attrs: {
        colspan: { default: 1 },
        rowspan: { default: 1 },
        colwidth: { default: null },
        attrs: { default: [] },
        tcpr: { default: [] },
      },
      toDOM: () => ['td', 0],
    },
    sdt_block: {
      group: 'block',
      content: 'block+',
      attrs: { src: { default: null }, head: { default: '' }, tail: { default: '' } },
      toDOM: () => ['div', { class: 'oz-sdt' }, 0],
    },
    opaque_block: {
      group: 'block',
      atom: true,
      selectable: true,
      attrs: {
        src: { default: null },
        xml: { default: '' },
        text: { default: null },
        kind: { default: 'other' },
      },
      toDOM(node): DOMOutputSpec {
        const text = node.attrs.text as string | null;
        return [
          'div',
          {
            class: `oz-opaque-block oz-opaque-${node.attrs.kind as string}`,
            contenteditable: 'false',
          },
          ['span', { class: 'oz-opaque-label' }, kindLabel(node.attrs.kind as string)],
          text ? ['span', { class: 'oz-opaque-text' }, text] : '',
        ];
      },
    },
  },
  marks: {
    run: {
      attrs: { rpr: { default: [] }, ra: { default: [] } },
      parseDOM: [
        {
          tag: 'span[data-oz-rpr]',
          getAttrs: (dom) => ({
            rpr: list(json(dom, 'data-oz-rpr')),
            ra: pairs(json(dom, 'data-oz-ra')),
          }),
        },
        ...['b', 'strong', 'i', 'em', 'u', 's', 'strike'].map((tag) => ({
          tag,
          getAttrs: (dom: HTMLElement) => ({ rpr: pastedRun(dom) }),
        })),
      ],
      toDOM(mark: Mark): DOMOutputSpec {
        const rpr = mark.attrs.rpr as El[];
        const ra = mark.attrs.ra as Attrs;
        return [
          'span',
          {
            class: runClass(rpr),
            style: runCss(rpr),
            'data-oz-rpr': JSON.stringify(rpr),
            'data-oz-ra': ra.length ? JSON.stringify(ra) : null,
          },
          0,
        ];
      },
    },
    link: {
      inclusive: false,
      attrs: { attrs: { default: [] }, url: { default: null } },
      parseDOM: [
        {
          tag: 'a[href]',
          getAttrs: (dom) => ({
            url: dom.getAttribute('href'),
            attrs: pairs(json(dom, 'data-oz-attrs')),
          }),
        },
      ],
      toDOM(mark: Mark): DOMOutputSpec {
        const attrs = mark.attrs.attrs as Attrs;
        const url = mark.attrs.url as string | null;
        const anchor = attrs.find(([key]) => key === 'w:anchor')?.[1];
        return [
          'a',
          {
            href: url ?? (anchor ? `#${anchor}` : null),
            class: 'oz-link',
            title: url ?? undefined,
            'data-oz-attrs': attrs.length ? JSON.stringify(attrs) : null,
          },
          0,
        ];
      },
    },
  },
});

/** The CSS class for a table style id. Ids can hold any character. */
export function tableStyleClass(id: string): string {
  return `oz-ts-${cssSafe(id)}`;
}

export function cssSafe(id: string): string {
  return id.replace(/[^A-Za-z0-9_-]/g, (ch) => `_${ch.charCodeAt(0).toString(16)}`);
}

/** The field a field instruction starts with, such as `PAGE`. */
export function fieldName(instr: string | null): string | null {
  const name = instr?.trim().split(/\s+/)[0]?.toUpperCase();
  return name || null;
}

const KIND_LABELS: Record<string, string> = {
  field: 'Field',
  equation: 'Equation',
  chart: 'Chart',
  shape: 'Shape',
  'text-box': 'Text box',
  'embedded-object': 'Embedded object',
  footnote: 'Footnote',
  endnote: 'Endnote',
  comment: 'Comment',
  'tracked-change': 'Tracked change',
  'content-control': 'Content control',
  picture: 'Picture',
  table: 'Table',
};

export function kindLabel(kind: string): string {
  return `${KIND_LABELS[kind] ?? 'Item'} kept from the original file`;
}

function placeholder(kind: string): string {
  if (kind === 'footnote' || kind === 'endnote') return '*';
  if (kind === 'equation') return '[equation]';
  if (kind === 'chart') return '[chart]';
  if (kind === 'shape' || kind === 'text-box') return '';
  return '';
}

export type PmNode = Node;
