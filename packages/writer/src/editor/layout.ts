/**
 * Page layout.
 *
 * The document is one continuous column of text. After each change the
 * column is measured as it falls naturally, and wherever a page ends a
 * spacer is inserted (as a widget decoration) that pushes what follows to
 * the top of the next page. The pages themselves are drawn behind the text,
 * and the gaps between them over it.
 *
 * Spacers are hidden while measuring, so each layout starts from the same
 * natural positions and never depends on the one before.
 */
import type { Node } from 'prosemirror-model';
import { Plugin, PluginKey, type EditorState, type Transaction } from 'prosemirror-state';
import { Decoration, DecorationSet, type EditorView } from 'prosemirror-view';
import type { El } from '@office-zero/engine-client';
import { onOff } from '../model/props';
import { documentSections, type SectionGeometry } from './sections';
import type { DocumentContext } from './paragraphs';

/** Space between pages on screen, in CSS pixels at 100%. */
export const PAGE_GAP = 24;

export interface PageBox {
  /** 1-based position among all pages. */
  index: number;
  /** The page number printed on it, which a section can restart. */
  number: number;
  section: number;
  /** Position of the page's top edge in the stage, and its left edge. */
  top: number;
  left: number;
  width: number;
  height: number;
  /** True for the first page of its section, for "different first page" headers. */
  firstOfSection: boolean;
}

export interface Layout {
  pages: PageBox[];
  sections: SectionGeometry[];
  /** The widest page, which sets the width of the stage. */
  width: number;
  /** Total height of the stage. */
  height: number;
  /** Left offset of the text column for the first section, for the editor's padding. */
  padding: { top: number; left: number; right: number };
}

interface Spacer {
  pos: number;
  height: number;
  kind: 'block' | 'inline' | 'cell';
}

interface LayoutState {
  layout: Layout;
  spacers: Spacer[];
  decorations: DecorationSet;
}

export const layoutKey = new PluginKey<LayoutState>('oz-layout');

function spacerElement(spacer: Spacer): HTMLElement {
  const element = document.createElement(spacer.kind === 'inline' ? 'span' : 'div');
  element.className = `oz-page-spacer oz-page-spacer-${spacer.kind}`;
  element.style.height = `${spacer.height}px`;
  element.contentEditable = 'false';
  element.setAttribute('aria-hidden', 'true');
  return element;
}

function decorationsFor(doc: Node, spacers: Spacer[]): DecorationSet {
  return DecorationSet.create(
    doc,
    spacers
      .filter((spacer) => spacer.pos >= 0 && spacer.pos <= doc.content.size)
      .map((spacer) =>
        Decoration.widget(spacer.pos, () => spacerElement(spacer), {
          side: -1,
          key: `${spacer.kind}:${spacer.height.toFixed(2)}`,
          ignoreSelection: true,
          marks: [],
        }),
      ),
  );
}

/** A layout before anything is measured: one page per section. */
export function initialLayout(doc: Node): Layout {
  const { sections } = documentSections(doc);
  const width = Math.max(...sections.map((s) => s.width));
  const first = sections[0]!;
  let top = 0;
  const pages: PageBox[] = [];
  const page = (section: number) => {
    const geometry = sections[section]!;
    pages.push({
      index: pages.length + 1,
      number: pages.length + 1,
      section,
      top,
      left: (width - geometry.width) / 2,
      width: geometry.width,
      height: geometry.height,
      firstOfSection: true,
    });
    top += geometry.height + PAGE_GAP;
  };
  page(0);
  return {
    pages,
    sections,
    width,
    height: top - PAGE_GAP,
    padding: {
      top: first.top,
      left: (width - first.width) / 2 + first.left,
      right: (width - first.width) / 2 + first.right,
    },
  };
}

interface FlowItem {
  node: Node;
  pos: number;
  dom: HTMLElement;
  section: number;
  /** Natural positions relative to the editor, unscaled. */
  top: number;
  bottom: number;
  /** Bottom without the space after a paragraph, which may run past the page end. */
  contentBottom: number;
}

interface Line {
  top: number;
  bottom: number;
  pos: number;
}

/** The lines of a paragraph as laid out, with the position each starts at. */
function paragraphLines(view: EditorView, item: FlowItem, origin: DOMRect, scale: number): Line[] {
  const range = document.createRange();
  range.selectNodeContents(item.dom);
  const rects = [...range.getClientRects()]
    .filter((rect) => rect.height > 0)
    .sort((a, b) => a.top - b.top || a.left - b.left);
  const groups: { top: number; bottom: number; left: number; mid: number }[] = [];
  for (const rect of rects) {
    const last = groups[groups.length - 1];
    if (last && rect.top < last.bottom - 1) {
      last.top = Math.min(last.top, rect.top);
      last.bottom = Math.max(last.bottom, rect.bottom);
      if (rect.left < last.left) {
        last.left = rect.left;
        last.mid = (rect.top + rect.bottom) / 2;
      }
    } else {
      groups.push({
        top: rect.top,
        bottom: rect.bottom,
        left: rect.left,
        mid: (rect.top + rect.bottom) / 2,
      });
    }
  }
  if (groups.length === 0) return [];
  const style = getComputedStyle(item.dom);
  const contentTop =
    item.top +
    (Number.parseFloat(style.paddingTop) || 0) +
    (Number.parseFloat(style.borderTopWidth) || 0);
  const firstTop = (groups[0]!.top - origin.top) / scale;
  const lead = Math.max(0, firstTop - contentTop);
  const lines: Line[] = groups.map((group, index) => {
    const at = view.posAtCoords({ left: group.left + 1, top: group.mid });
    const start = item.pos + 1;
    const end = item.pos + item.node.nodeSize - 1;
    const pos = index === 0 ? start : Math.max(start, Math.min(end, at?.pos ?? start));
    return { top: (group.top - origin.top) / scale - lead, bottom: 0, pos };
  });
  lines.forEach((line, index) => {
    line.bottom = index + 1 < lines.length ? lines[index + 1]!.top : item.contentBottom;
  });
  return lines;
}

function flowItems(
  view: EditorView,
  blockSection: number[],
  origin: DOMRect,
  scale: number,
): FlowItem[] {
  const items: FlowItem[] = [];
  const add = (node: Node, pos: number, section: number) => {
    const dom = view.nodeDOM(pos);
    if (!(dom instanceof HTMLElement)) return;
    if (node.type.name === 'sdt_block') {
      node.forEach((inner, offset) => add(inner, pos + 1 + offset, section));
      return;
    }
    const rect = dom.getBoundingClientRect();
    const top = (rect.top - origin.top) / scale;
    const bottom = (rect.bottom - origin.top) / scale;
    let contentBottom = bottom;
    if (node.type.name === 'paragraph') {
      const style = getComputedStyle(dom);
      contentBottom = bottom - (Number.parseFloat(style.paddingBottom) || 0);
    }
    items.push({ node, pos, dom, section, top, bottom, contentBottom });
  };
  view.state.doc.forEach((node, offset, index) => add(node, offset, blockSection[index] ?? 0));
  return items;
}

/** Positions just after each page break inside a paragraph. */
function pageBreaks(node: Node, pos: number): number[] {
  const out: number[] = [];
  node.forEach((inline, offset) => {
    if (inline.type.name !== 'hard_break') return;
    const type = (inline.attrs.br as [string, string][]).find(([key]) => key === 'w:type')?.[1];
    if (type === 'page') out.push(pos + 1 + offset + inline.nodeSize);
  });
  return out;
}

/** Measures the document and works out where pages end. */
export function computeLayout(
  view: EditorView,
  context: DocumentContext,
): { layout: Layout; spacers: Spacer[] } {
  const doc = view.state.doc;
  const { sections, blockSection } = documentSections(doc);
  const width = Math.max(...sections.map((s) => s.width));
  const dom = view.dom;
  dom.classList.add('oz-measuring');
  try {
    const origin = dom.getBoundingClientRect();
    const scale = dom.offsetWidth > 0 ? origin.width / dom.offsetWidth : 1;
    const items = flowItems(view, blockSection, origin, scale);
    const spacers: Spacer[] = [];
    const pages: PageBox[] = [];
    let shift = 0;
    let pageTop = 0;
    let geometry = sections[blockSection[0] ?? 0] ?? sections[0]!;
    let section = 0;
    let firstOnPage = 0;
    let number = 0;

    const openPage = (index: number, sectionIndex: number, firstOfSection: boolean) => {
      geometry = sections[sectionIndex]!;
      const restart = firstOfSection ? geometry.pageStart : undefined;
      number = restart ?? number + 1;
      pages.push({
        index: pages.length + 1,
        number,
        section: sectionIndex,
        top: pageTop,
        left: (width - geometry.width) / 2,
        width: geometry.width,
        height: geometry.height,
        firstOfSection,
      });
      firstOnPage = index;
    };
    const contentBottom = () => pageTop + geometry.height - geometry.bottom;

    /** Ends the page and moves what starts at natural `y` (at `pos`) to the next one. */
    const newPage = (
      pos: number,
      y: number,
      kind: Spacer['kind'],
      index: number,
      sectionIndex: number,
      firstOfSection: boolean,
      cells?: number[],
    ) => {
      pageTop += geometry.height + PAGE_GAP;
      const next = sections[sectionIndex]!;
      const height = pageTop + next.top - (y + shift);
      if (cells) {
        for (const cell of cells) spacers.push({ pos: cell, height, kind: 'cell' });
      } else {
        spacers.push({ pos, height, kind });
      }
      shift += height;
      openPage(index, sectionIndex, firstOfSection);
    };

    /** Moves item `index` to a new page, taking any "keep with next" paragraphs before it along. */
    const breakBefore = (index: number, sectionIndex: number, firstOfSection: boolean) => {
      let start = index;
      while (start - 1 > firstOnPage) {
        const previous = items[start - 1]!;
        if (previous.node.type.name !== 'paragraph') break;
        const ppr = context.styles.paragraph(previous.node.attrs.ppr as El[]);
        if (onOff(ppr, 'w:keepNext') !== true) break;
        start -= 1;
      }
      const target = items[start]!;
      newPage(target.pos, target.top, 'block', start, sectionIndex, firstOfSection);
    };

    openPage(0, blockSection[0] ?? 0, true);
    section = pages[0]!.section;

    items.forEach((item, index) => {
      if (item.section !== section) {
        const next = sections[item.section]!;
        section = item.section;
        if (next.start !== 'continuous') {
          const wantOdd = next.start === 'oddPage';
          const wantEven = next.start === 'evenPage';
          // A blank page when the section has to start on an odd or even page.
          if ((wantOdd && (number + 1) % 2 === 0) || (wantEven && (number + 1) % 2 === 1)) {
            pageTop += geometry.height + PAGE_GAP;
            shift += geometry.height + PAGE_GAP;
            openPage(index, item.section, false);
          }
          newPage(item.pos, item.top, 'block', index, item.section, true);
        }
      } else if (index > firstOnPage && item.node.type.name === 'paragraph') {
        const ppr = context.styles.paragraph(item.node.attrs.ppr as El[]);
        if (onOff(ppr, 'w:pageBreakBefore')) breakBefore(index, section, false);
      }

      const forced = item.node.type.name === 'paragraph' ? pageBreaks(item.node, item.pos) : [];
      if (item.contentBottom + shift <= contentBottom() + 0.5 && forced.length === 0) return;

      if (item.node.type.name === 'paragraph') {
        const ppr = context.styles.paragraph(item.node.attrs.ppr as El[]);
        const keepLines = onOff(ppr, 'w:keepLines') === true;
        const widows = onOff(ppr, 'w:widowControl') !== false;
        const lines = paragraphLines(view, item, origin, scale);
        let at = 0;
        let moved = false;
        while (at < lines.length) {
          const line = lines[at]!;
          const forcedHere =
            at > 0 && forced.some((pos) => pos <= line.pos && pos > lines[at - 1]!.pos);
          if (forcedHere) {
            newPage(line.pos, line.top, 'inline', index, section, false);
            at += 1;
            continue;
          }
          if (line.bottom + shift <= contentBottom() + 0.5) {
            at += 1;
            continue;
          }
          // This line does not fit.
          const linesOnPage = lines.filter(
            (candidate, i) => i < at && candidate.top + shift >= pageTop,
          ).length;
          const wholeParagraph = at === 0 || keepLines || (widows && at === 1 && !moved);
          if (wholeParagraph && index > firstOnPage && !moved) {
            breakBefore(index, section, false);
            moved = true;
            at = 0;
            continue;
          }
          if (at === 0 || linesOnPage === 0) {
            // The first line on a page is taller than the page: let it run over.
            at += 1;
            continue;
          }
          let split = at;
          if (widows && lines.length - at === 1 && at >= 2 && linesOnPage >= 2) split = at - 1;
          const target = lines[split]!;
          newPage(target.pos, target.top, 'inline', index, section, false);
          moved = true;
          at = split + 1;
        }
        // A page break at the very end moves what follows.
        const last = lines[lines.length - 1];
        if (forced.some((pos) => !last || pos > last.pos) && items[index + 1]) {
          const next = items[index + 1]!;
          newPage(next.pos, next.top, 'block', index + 1, section, false);
        }
        return;
      }

      if (item.node.type.name === 'table') {
        const table =
          item.dom.tagName === 'TABLE' ? item.dom : item.dom.querySelector(':scope > table');
        const rows = table
          ? ([...table.querySelectorAll(':scope > tbody > tr')] as HTMLElement[])
          : [];
        const positions: number[] = [];
        item.node.forEach((_row, offset) => positions.push(item.pos + 1 + offset));
        let moved = false;
        for (let r = 0; r < rows.length; r += 1) {
          const rect = rows[r]!.getBoundingClientRect();
          const top = (rect.top - origin.top) / scale;
          const bottom = (rect.bottom - origin.top) / scale;
          if (bottom + shift <= contentBottom() + 0.5) continue;
          if (r === 0 && index > firstOnPage && !moved) {
            breakBefore(index, section, false);
            moved = true;
            r -= 1;
            continue;
          }
          if (top + shift <= pageTop + geometry.top + 0.5) continue; // a row taller than a page
          const rowNode = item.node.child(r);
          const cells: number[] = [];
          rowNode.forEach((_cell, offset) => cells.push(positions[r]! + 1 + offset + 1));
          newPage(positions[r]!, top, 'cell', index, section, false, cells);
          moved = true;
        }
        return;
      }

      if (index > firstOnPage) breakBefore(index, section, false);
    });

    const last = pages[pages.length - 1]!;
    const first = sections[pages[0]!.section]!;
    return {
      spacers,
      layout: {
        pages,
        sections,
        width,
        height: last.top + last.height,
        padding: {
          top: first.top,
          left: (width - first.width) / 2 + first.left,
          right: (width - first.width) / 2 + first.right,
        },
      },
    };
  } finally {
    dom.classList.remove('oz-measuring');
  }
}

function sameSpacers(a: Spacer[], b: Spacer[]): boolean {
  return (
    a.length === b.length &&
    a.every(
      (s, i) =>
        s.pos === b[i]!.pos && s.kind === b[i]!.kind && Math.abs(s.height - b[i]!.height) < 0.25,
    )
  );
}

function sameLayout(a: Layout, b: Layout): boolean {
  return (
    a.pages.length === b.pages.length &&
    Math.abs(a.height - b.height) < 0.25 &&
    a.width === b.width &&
    a.pages.every(
      (p, i) =>
        p.top === b.pages[i]!.top &&
        p.number === b.pages[i]!.number &&
        p.section === b.pages[i]!.section,
    ) &&
    a.sections.every((s, i) => JSON.stringify(s) === JSON.stringify(b.sections[i]))
  );
}

export interface LayoutOptions {
  context: () => DocumentContext;
  /** Told about every new layout, for drawing the pages. */
  onLayout: (layout: Layout) => void;
}

/** The plugin that keeps page breaks up to date. */
export function layoutPlugin(options: LayoutOptions): Plugin<LayoutState> {
  return new Plugin<LayoutState>({
    key: layoutKey,
    state: {
      init(_, state: EditorState) {
        return { layout: initialLayout(state.doc), spacers: [], decorations: DecorationSet.empty };
      },
      apply(tr: Transaction, current: LayoutState) {
        const next = tr.getMeta(layoutKey) as { layout: Layout; spacers: Spacer[] } | undefined;
        if (next) return { ...next, decorations: decorationsFor(tr.doc, next.spacers) };
        if (!tr.docChanged) return current;
        const spacers = current.spacers
          .map((spacer) => ({ ...spacer, pos: tr.mapping.map(spacer.pos, -1) }))
          .filter((spacer) => spacer.pos > 0);
        return { ...current, spacers, decorations: current.decorations.map(tr.mapping, tr.doc) };
      },
    },
    props: {
      decorations(state) {
        return layoutKey.getState(state)?.decorations;
      },
    },
    view(view) {
      let frame = 0;
      let disposed = false;
      const run = () => {
        frame = 0;
        if (disposed || !view.dom.isConnected) return;
        const current = layoutKey.getState(view.state)!;
        const next = computeLayout(view, options.context());
        if (sameSpacers(current.spacers, next.spacers) && sameLayout(current.layout, next.layout))
          return;
        const tr = view.state.tr.setMeta(layoutKey, next).setMeta('addToHistory', false);
        view.dispatch(tr);
        options.onLayout(next.layout);
      };
      const schedule = () => {
        if (!frame) frame = requestAnimationFrame(run);
      };
      const observer = new ResizeObserver(schedule);
      observer.observe(view.dom);
      const fonts = document.fonts as FontFaceSet | undefined;
      fonts?.addEventListener?.('loadingdone', schedule);
      void fonts?.ready.then(schedule);
      const onLoad = (event: Event) => {
        if (event.target instanceof HTMLImageElement) schedule();
      };
      view.dom.addEventListener('load', onLoad, true);
      options.onLayout(layoutKey.getState(view.state)!.layout);
      schedulers.set(view, schedule);
      schedule();
      return {
        update(_view, previous) {
          if (previous.doc !== view.state.doc || previous.plugins !== view.state.plugins)
            schedule();
        },
        destroy() {
          disposed = true;
          schedulers.delete(view);
          if (frame) cancelAnimationFrame(frame);
          observer.disconnect();
          fonts?.removeEventListener?.('loadingdone', schedule);
          view.dom.removeEventListener('load', onLoad, true);
        },
      };
    },
  });
}

const schedulers = new WeakMap<EditorView, () => void>();

/** Asks for a new layout, for example after the styles change. */
export function requestLayout(view: EditorView): void {
  schedulers.get(view)?.();
}

/** The page a position in the document is on, from the current layout. */
export function pageAt(view: EditorView, pos: number): number {
  const state = layoutKey.getState(view.state);
  if (!state) return 1;
  try {
    const coords = view.coordsAtPos(pos);
    const origin = view.dom.getBoundingClientRect();
    const scale = view.dom.offsetWidth > 0 ? origin.width / view.dom.offsetWidth : 1;
    const y = (coords.top - origin.top) / scale;
    let found = state.layout.pages[0]!;
    for (const page of state.layout.pages) if (page.top <= y + 1) found = page;
    return found.index;
  } catch {
    return 1;
  }
}

export function currentLayout(state: EditorState): Layout | undefined {
  return layoutKey.getState(state)?.layout;
}
