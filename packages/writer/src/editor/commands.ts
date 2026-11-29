/**
 * Editing commands for the ribbon and the keyboard.
 *
 * Formatting is changed in the Word properties each node carries, so what is
 * saved is exactly what the user picked and nothing else is touched.
 */
import type { Attrs, El } from '@office-zero/engine-client';
import { Fragment, type Mark, type Node, type ResolvedPos } from 'prosemirror-model';
import {
  NodeSelection,
  TextSelection,
  type Command,
  type EditorState,
  type Transaction,
} from 'prosemirror-state';
import { CellSelection } from 'prosemirror-tables';
import { child, el, numberAttr, onOff, setChild, setChildAttr, val } from '../model/props';
import type { ListKind } from '../model/numbering';
import { mergeProps } from './css';
import type { DocumentContext } from './paragraphs';
import { schema } from './schema';
import { MARGIN_PRESETS, PAPER_SIZES, type MarginPreset, type PaperSize } from './sections';

const RUN = schema.marks.run;
const LINK = schema.marks.link;

function runMark(marks: readonly Mark[]): Mark | undefined {
  return marks.find((mark) => mark.type === RUN);
}

/** The run properties at the cursor, or at the start of the selection. */
export function selectionRpr(state: EditorState): El[] {
  const { $from, empty } = state.selection;
  const marks = empty
    ? (state.storedMarks ?? $from.marks())
    : ($from.nodeAfter?.marks ?? $from.marks());
  return (runMark(marks)?.attrs.rpr as El[] | undefined) ?? [];
}

/** The paragraph the selection starts in, and its position. */
export function selectionParagraph(state: EditorState): { node: Node; pos: number } | null {
  const { $from } = state.selection;
  for (let depth = $from.depth; depth >= 0; depth -= 1) {
    const node = $from.node(depth);
    if (node.type === schema.nodes.paragraph)
      return { node, pos: depth > 0 ? $from.before(depth) : 0 };
  }
  if (
    state.selection instanceof NodeSelection &&
    state.selection.node.type === schema.nodes.paragraph
  ) {
    return { node: state.selection.node, pos: state.selection.from };
  }
  return null;
}

/** The run properties that apply at the cursor: paragraph style, character style and direct. */
export function effectiveRpr(state: EditorState, context: DocumentContext): El[] {
  const paragraph = selectionParagraph(state);
  const ppr = (paragraph?.node.attrs.ppr as El[] | undefined) ?? [];
  const direct = selectionRpr(state);
  const charStyle = val(direct, 'w:rStyle');
  return mergeProps(
    context.styles.paragraphFont(ppr),
    context.styles.resolve(charStyle).rpr,
    direct,
  );
}

export function effectivePpr(state: EditorState, context: DocumentContext): El[] {
  const paragraph = selectionParagraph(state);
  return context.styles.paragraph((paragraph?.node.attrs.ppr as El[] | undefined) ?? []);
}

/** Changes the run properties of the selected text, or of what is typed next. */
export function updateRuns(change: (rpr: El[]) => El[]): Command {
  return (state, dispatch) => {
    const { selection } = state;
    const tr = state.tr;
    if (selection.empty) {
      const marks = state.storedMarks ?? selection.$from.marks();
      const run = runMark(marks);
      const rpr = change((run?.attrs.rpr as El[] | undefined) ?? []);
      const ra = (run?.attrs.ra as Attrs | undefined) ?? [];
      const others = marks.filter((mark) => mark.type !== RUN);
      tr.setStoredMarks([...others, RUN.create({ rpr, ra })]);
    } else {
      for (const range of selection.ranges) {
        const from = range.$from.pos;
        const to = range.$to.pos;
        state.doc.nodesBetween(from, to, (node, pos) => {
          if (!node.isText) return;
          const start = Math.max(pos, from);
          const end = Math.min(pos + node.nodeSize, to);
          const run = runMark(node.marks);
          const rpr = change((run?.attrs.rpr as El[] | undefined) ?? []);
          const ra = (run?.attrs.ra as Attrs | undefined) ?? [];
          if (rpr.length === 0 && ra.length === 0) tr.removeMark(start, end, RUN);
          else tr.addMark(start, end, RUN.create({ rpr, ra }));
        });
      }
    }
    if (dispatch) dispatch(tr.scrollIntoView());
    return true;
  };
}

/** Toggles an on/off property such as bold, including its complex-script twin. */
export function toggleRunProp(name: 'w:b' | 'w:i' | 'w:strike', context: DocumentContext): Command {
  return (state, dispatch) => {
    const on = onOff(effectiveRpr(state, context), name) === true;
    const twin = name === 'w:b' ? 'w:bCs' : name === 'w:i' ? 'w:iCs' : null;
    return updateRuns((rpr) => {
      let next = setChild(rpr, name, on ? null : el(name));
      if (twin) next = setChild(next, twin, on ? null : el(twin));
      // If the style turns it on, switching it off needs an explicit "off".
      if (on && onOff(mergeProps(context.styles.paragraphFont([]), next), name) === true) {
        next = setChild(next, name, el(name, { 'w:val': '0' }));
      }
      return next;
    })(state, dispatch);
  };
}

export function toggleUnderline(context: DocumentContext): Command {
  return (state, dispatch) => {
    const current = val(effectiveRpr(state, context), 'w:u');
    const on = current !== undefined && current !== 'none';
    return updateRuns((rpr) => setChild(rpr, 'w:u', on ? null : el('w:u', { 'w:val': 'single' })))(
      state,
      dispatch,
    );
  };
}

export function setVerticalAlign(
  value: 'superscript' | 'subscript',
  context: DocumentContext,
): Command {
  return (state, dispatch) => {
    const on = val(effectiveRpr(state, context), 'w:vertAlign') === value;
    return updateRuns((rpr) =>
      setChild(rpr, 'w:vertAlign', on ? null : el('w:vertAlign', { 'w:val': value })),
    )(state, dispatch);
  };
}

export function setFont(name: string): Command {
  return updateRuns((rpr) =>
    setChild(
      rpr,
      'w:rFonts',
      el('w:rFonts', { 'w:ascii': name, 'w:hAnsi': name, 'w:eastAsia': name, 'w:cs': name }),
    ),
  );
}

/** Font size in points. */
export function setFontSize(points: number): Command {
  const half = String(Math.round(Math.max(1, Math.min(1638, points)) * 2));
  return updateRuns((rpr) =>
    setChild(
      setChild(rpr, 'w:sz', el('w:sz', { 'w:val': half })),
      'w:szCs',
      el('w:szCs', { 'w:val': half }),
    ),
  );
}

/** Font colour as six hex digits, or `null` for automatic. */
export function setColor(hex: string | null): Command {
  return updateRuns((rpr) =>
    setChild(
      rpr,
      'w:color',
      hex ? el('w:color', { 'w:val': hex.replace('#', '').toUpperCase() }) : null,
    ),
  );
}

/** Highlight colour by Word's name for it, or `null` for none. */
export function setHighlight(name: string | null): Command {
  return updateRuns((rpr) =>
    setChild(rpr, 'w:highlight', name ? el('w:highlight', { 'w:val': name }) : null),
  );
}

const DIRECT_PARAGRAPH = new Set(['w:jc', 'w:ind', 'w:spacing', 'w:shd', 'w:pBdr', 'w:pStyle']);

/** Removes direct formatting from the selection, as Word's "Clear formatting" does. */
export function clearFormatting(): Command {
  return (state, dispatch) => {
    if (!dispatch) return true;
    const tr = state.tr;
    for (const range of state.selection.ranges) tr.removeMark(range.$from.pos, range.$to.pos, RUN);
    if (state.selection.empty) tr.setStoredMarks([]);
    for (const { node, pos } of selectedParagraphs(state)) {
      const ppr = (node.attrs.ppr as El[]).filter((item) => !DIRECT_PARAGRAPH.has(item.n));
      tr.setNodeMarkup(pos, undefined, { ...node.attrs, ppr });
    }
    dispatch(tr);
    return true;
  };
}

/** Every paragraph the selection touches, with its position. */
export function selectedParagraphs(state: EditorState): { node: Node; pos: number }[] {
  const out: { node: Node; pos: number }[] = [];
  const { selection } = state;
  for (const range of selection.ranges) {
    state.doc.nodesBetween(range.$from.pos, range.$to.pos, (node, pos) => {
      if (node.type === schema.nodes.paragraph) {
        out.push({ node, pos });
        return false;
      }
      return true;
    });
  }
  if (out.length === 0) {
    const paragraph = selectionParagraph(state);
    if (paragraph) out.push(paragraph);
  }
  return out;
}

export function updateParagraphs(change: (ppr: El[], node: Node) => El[]): Command {
  return (state, dispatch) => {
    const paragraphs = selectedParagraphs(state);
    if (paragraphs.length === 0) return false;
    if (dispatch) {
      const tr = state.tr;
      for (const { node, pos } of paragraphs) {
        const ppr = change(node.attrs.ppr as El[], node);
        tr.setNodeMarkup(pos, undefined, { ...node.attrs, ppr });
      }
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

export type Alignment = 'left' | 'center' | 'right' | 'both';

export function alignmentOf(ppr: readonly El[]): Alignment {
  const jc = val(ppr, 'w:jc');
  if (jc === 'center') return 'center';
  if (jc === 'right' || jc === 'end') return 'right';
  if (jc === 'both' || jc === 'distribute') return 'both';
  return 'left';
}

export function setAlignment(alignment: Alignment): Command {
  return updateParagraphs((ppr) => setChild(ppr, 'w:jc', el('w:jc', { 'w:val': alignment })));
}

/** Line spacing as a multiple of single spacing. */
export function setLineSpacing(multiple: number): Command {
  return updateParagraphs((ppr) => {
    let next = setChildAttr(ppr, 'w:spacing', 'w:line', String(Math.round(multiple * 240)));
    next = setChildAttr(next, 'w:spacing', 'w:lineRule', 'auto');
    return next;
  });
}

/** Space before or after paragraphs in points; `null` to use the style's. */
export function setParagraphSpace(side: 'before' | 'after', points: number | null): Command {
  return updateParagraphs((ppr) =>
    setChildAttr(
      ppr,
      'w:spacing',
      `w:${side}`,
      points === null ? null : String(Math.round(points * 20)),
    ),
  );
}

function listOf(ppr: readonly El[]): { numId: number; ilvl: number } | null {
  const numPr = child(ppr, 'w:numPr');
  const numId = numberAttr(child(numPr?.c, 'w:numId'), 'w:val');
  if (numId === undefined || numId === 0) return null;
  return { numId, ilvl: numberAttr(child(numPr?.c, 'w:ilvl'), 'w:val') ?? 0 };
}

function withList(ppr: El[], numId: number, ilvl: number): El[] {
  return setChild(
    ppr,
    'w:numPr',
    el('w:numPr', undefined, [el('w:ilvl', { 'w:val': ilvl }), el('w:numId', { 'w:val': numId })]),
  );
}

/** Moves the selected paragraphs in or out: list items by a level, others by half an inch. */
export function indent(direction: 1 | -1): Command {
  return updateParagraphs((ppr) => {
    const list = listOf(ppr);
    if (list) return withList(ppr, list.numId, Math.max(0, Math.min(8, list.ilvl + direction)));
    const ind = child(ppr, 'w:ind');
    const left = numberAttr(ind, 'w:left') ?? numberAttr(ind, 'w:start') ?? 0;
    const next = Math.max(0, Math.round((left + direction * 720) / 720) * 720);
    return setChildAttr(
      setChildAttr(ppr, 'w:ind', 'w:start', null),
      'w:ind',
      'w:left',
      next ? String(next) : null,
    );
  });
}

export interface ListOptions {
  context: DocumentContext;
  /** Makes a new list and returns its placeholder number. */
  newList: (kind: ListKind) => number;
}

export function listKindAt(state: EditorState, context: DocumentContext): ListKind | null {
  const paragraph = selectionParagraph(state);
  const list = paragraph ? listOf(paragraph.node.attrs.ppr as El[]) : null;
  return list ? (context.numbering.kindOf(list.numId) ?? null) : null;
}

/** Turns bullets or numbering on for the selected paragraphs, or off if they already have it. */
export function toggleList(kind: ListKind, options: ListOptions): Command {
  return (state, dispatch) => {
    const paragraphs = selectedParagraphs(state);
    if (paragraphs.length === 0) return false;
    const { context } = options;
    const all = paragraphs.every(({ node }) => {
      const list = listOf(node.attrs.ppr as El[]);
      return list && context.numbering.kindOf(list.numId) === kind;
    });
    if (!dispatch) return true;
    if (all) {
      return updateParagraphs((ppr) => {
        let next = setChild(ppr, 'w:numPr', null);
        if (val(next, 'w:pStyle') === 'ListParagraph') next = setChild(next, 'w:pStyle', null);
        return next;
      })(state, dispatch);
    }
    // Continue the list just before, if it is the same kind; otherwise start a new one.
    let numId: number | null = null;
    const first = paragraphs[0]!;
    const $first = state.doc.resolve(first.pos);
    const index = $first.index();
    const before = index > 0 ? $first.parent.child(index - 1) : null;
    if (before?.type === schema.nodes.paragraph) {
      const list = listOf(before.attrs.ppr as El[]);
      if (list && context.numbering.kindOf(list.numId) === kind) numId = list.numId;
    }
    numId ??= options.newList(kind);
    const id = numId;
    return updateParagraphs((ppr) => {
      const current = listOf(ppr);
      let next = withList(ppr, id, current?.ilvl ?? 0);
      const style = val(next, 'w:pStyle');
      if (!style || style === context.styles.defaultParagraph) {
        next = setChild(next, 'w:pStyle', el('w:pStyle', { 'w:val': 'ListParagraph' }));
      }
      return next;
    })(state, dispatch);
  };
}

/** Enter or Backspace in an empty list item ends the list there, as in Word. */
export function endEmptyListItem(): Command {
  return (state, dispatch) => {
    const { $from, empty } = state.selection;
    if (!empty) return false;
    const paragraph = selectionParagraph(state);
    if (!paragraph || paragraph.node.content.size > 0) return false;
    if (!listOf(paragraph.node.attrs.ppr as El[])) return false;
    if ($from.parentOffset !== 0) return false;
    return updateParagraphs((ppr) => {
      let next = setChild(ppr, 'w:numPr', null);
      if (val(next, 'w:pStyle') === 'ListParagraph') next = setChild(next, 'w:pStyle', null);
      return next;
    })(state, dispatch);
  };
}

/** Backspace at the start of a list item removes its marker first. */
export function removeListAtStart(): Command {
  return (state, dispatch) => {
    const { $from, empty } = state.selection;
    if (!empty || $from.parentOffset !== 0) return false;
    const paragraph = selectionParagraph(state);
    if (!paragraph || !listOf(paragraph.node.attrs.ppr as El[])) return false;
    return updateParagraphs((ppr) => setChild(ppr, 'w:numPr', null))(state, dispatch);
  };
}

/** Tab and Shift+Tab in a list item change its level. */
export function listLevel(direction: 1 | -1): Command {
  return (state, dispatch) => {
    const paragraph = selectionParagraph(state);
    if (!paragraph || !listOf(paragraph.node.attrs.ppr as El[])) return false;
    if (state.selection.empty && state.selection.$from.parentOffset !== 0 && direction === 1)
      return false;
    return indent(direction)(state, dispatch);
  };
}

export function insertTab(): Command {
  return (state, dispatch) => {
    if (dispatch) dispatch(state.tr.insertText('\t').scrollIntoView());
    return true;
  };
}

/** Applies a paragraph style; character styles go on the selected text instead. */
export function setStyle(id: string, context: DocumentContext): Command {
  const style = context.styles.byId.get(id);
  if (style?.kind === 'character') {
    return updateRuns((rpr) => setChild(rpr, 'w:rStyle', el('w:rStyle', { 'w:val': id })));
  }
  return updateParagraphs((ppr) =>
    setChild(
      ppr,
      'w:pStyle',
      id === context.styles.defaultParagraph ? null : el('w:pStyle', { 'w:val': id }),
    ),
  );
}

export function styleAt(state: EditorState, context: DocumentContext): string | undefined {
  const paragraph = selectionParagraph(state);
  return (
    val((paragraph?.node.attrs.ppr as El[] | undefined) ?? [], 'w:pStyle') ??
    context.styles.defaultParagraph
  );
}

/** Ends the page here: a page break, then the rest of the paragraph on the next page. */
export function insertPageBreak(): Command {
  return (state, dispatch) => {
    const { $from } = state.selection;
    if ($from.parent.type !== schema.nodes.paragraph) return false;
    if (dispatch) {
      const tr = state.tr.deleteSelection();
      const br = schema.nodes.hard_break.create({ br: [['w:type', 'page']] });
      tr.replaceSelectionWith(br, false);
      tr.split(tr.selection.from);
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

export function insertLineBreak(): Command {
  return (state, dispatch) => {
    if (dispatch)
      dispatch(
        state.tr.replaceSelectionWith(schema.nodes.hard_break.create(), true).scrollIntoView(),
      );
    return true;
  };
}

/** Inserts an empty table that fills the text column. */
export function insertTable(rows: number, columns: number, columnWidthTwips: number): Command {
  return (state, dispatch) => {
    const width = Math.max(300, Math.floor(columnWidthTwips / columns));
    const grid = Array.from({ length: columns }, () => width);
    const tableRows = Array.from({ length: rows }, () =>
      schema.nodes.table_row.create(
        {},
        Array.from({ length: columns }, () =>
          schema.nodes.table_cell.create(
            { colwidth: [width / 15], tcpr: [el('w:tcW', { 'w:w': width, 'w:type': 'dxa' })] },
            schema.nodes.paragraph.create(),
          ),
        ),
      ),
    );
    const table = schema.nodes.table.create(
      {
        tblpr: [
          el('w:tblStyle', { 'w:val': 'TableGrid' }),
          el('w:tblW', { 'w:w': 0, 'w:type': 'auto' }),
          el('w:tblLook', {
            'w:val': '04A0',
            'w:firstRow': 1,
            'w:lastRow': 0,
            'w:firstColumn': 1,
            'w:lastColumn': 0,
            'w:noHBand': 0,
            'w:noVBand': 1,
          }),
        ],
        grid,
      },
      tableRows,
    );
    if (!dispatch) return true;
    const tr = state.tr;
    const { $from } = state.selection;
    // Tables go between paragraphs; a paragraph always follows so the cursor has somewhere to go.
    const insertAt = blockInsertPosition($from);
    const after = schema.nodes.paragraph.create();
    tr.insert(insertAt, Fragment.from([table, after]));
    tr.setSelection(TextSelection.near(tr.doc.resolve(insertAt + 3)));
    dispatch(tr.scrollIntoView());
    return true;
  };
}

function blockInsertPosition($from: ResolvedPos): number {
  for (let depth = $from.depth; depth > 0; depth -= 1) {
    if ($from.node(depth).type === schema.nodes.paragraph) {
      return $from.parent.content.size === 0 ? $from.before(depth) : $from.after(depth);
    }
  }
  return $from.pos;
}

export interface ImageToInsert {
  key: string;
  /** Size in pixels at 96 per inch. */
  width: number;
  height: number;
  descr: string;
}

/** Inserts a picture at the cursor, scaled down to fit the text column. */
export function insertImage(image: ImageToInsert, maxWidth: number): Command {
  return (state, dispatch) => {
    const scale = Math.min(1, maxWidth / Math.max(1, image.width));
    const node = schema.nodes.image.create({
      media: image.key,
      cx: Math.round(image.width * scale * 9525),
      cy: Math.round(image.height * scale * 9525),
      descr: image.descr,
    });
    if (dispatch) dispatch(state.tr.replaceSelectionWith(node, false).scrollIntoView());
    return true;
  };
}

/** Links the selected text to a web address, or inserts the address as linked text. */
export function setLink(url: string): Command {
  return (state, dispatch) => {
    const { from, to, empty } = state.selection;
    if (!dispatch) return true;
    const link = LINK.create({ attrs: [], url });
    const tr = state.tr;
    if (empty) {
      const existing = linkRange(state);
      if (existing) {
        tr.removeMark(existing.from, existing.to, LINK).addMark(existing.from, existing.to, link);
      } else {
        const marks = [
          ...(state.storedMarks ?? state.selection.$from.marks()).filter((m) => m.type !== LINK),
          link,
        ];
        tr.insert(from, schema.text(url, marks));
      }
    } else {
      tr.removeMark(from, to, LINK).addMark(from, to, link);
    }
    dispatch(tr.scrollIntoView());
    return true;
  };
}

/** The extent of the link around the cursor, if any. */
export function linkRange(
  state: EditorState,
): { from: number; to: number; url: string | null } | null {
  const { $from } = state.selection;
  const mark =
    $from.marks().find((m) => m.type === LINK) ??
    $from.nodeAfter?.marks.find((m) => m.type === LINK);
  if (!mark) return null;
  const parent = $from.parent;
  const start = $from.start();
  let from = -1;
  let to = -1;
  parent.forEach((node, offset) => {
    const pos = start + offset;
    const has = mark.isInSet(node.marks);
    if (has && from < 0 && pos <= $from.pos) from = pos;
    if (has && from >= 0) to = pos + node.nodeSize;
    if (!has && pos < $from.pos) from = -1;
  });
  if (from < 0 || to < $from.pos) return null;
  return { from, to, url: mark.attrs.url as string | null };
}

export function removeLink(): Command {
  return (state, dispatch) => {
    const range = state.selection.empty
      ? linkRange(state)
      : { from: state.selection.from, to: state.selection.to };
    if (!range) return false;
    if (dispatch) dispatch(state.tr.removeMark(range.from, range.to, LINK));
    return true;
  };
}

/** Every section's page setup changes together. */
function updateSections(state: EditorState, change: (sectPr: El[]) => El[]): Transaction {
  const tr = state.tr;
  state.doc.forEach((node, pos) => {
    if (node.type !== schema.nodes.paragraph) return;
    const ppr = node.attrs.ppr as El[];
    const sectPr = child(ppr, 'w:sectPr');
    if (!sectPr) return;
    tr.setNodeMarkup(pos, undefined, {
      ...node.attrs,
      ppr: setChild(ppr, 'w:sectPr', { ...sectPr, c: change(sectPr.c ?? []) }),
    });
  });
  tr.setDocAttribute('section', change(state.doc.attrs.section as El[]));
  return tr;
}

function setPageSize(sectPr: El[], w: number, h: number, landscape: boolean): El[] {
  const current = child(sectPr, 'w:pgSz');
  const attrs: Attrs = (current?.a ?? []).filter(
    ([key]) => !['w:w', 'w:h', 'w:orient'].includes(key),
  );
  attrs.unshift(['w:w', String(w)], ['w:h', String(h)]);
  if (landscape) attrs.push(['w:orient', 'landscape']);
  return setChild(sectPr, 'w:pgSz', { n: 'w:pgSz', a: attrs });
}

export function setOrientation(landscape: boolean): Command {
  return (state, dispatch) => {
    if (dispatch) {
      dispatch(
        updateSections(state, (sectPr) => {
          const pg = child(sectPr, 'w:pgSz');
          const w = numberAttr(pg, 'w:w') ?? 11906;
          const h = numberAttr(pg, 'w:h') ?? 16838;
          const short = Math.min(w, h);
          const long = Math.max(w, h);
          return setPageSize(sectPr, landscape ? long : short, landscape ? short : long, landscape);
        }),
      );
    }
    return true;
  };
}

export function setPaperSize(size: PaperSize): Command {
  return (state, dispatch) => {
    if (dispatch) {
      const paper = PAPER_SIZES[size];
      dispatch(
        updateSections(state, (sectPr) => {
          const pg = child(sectPr, 'w:pgSz');
          const landscape = (numberAttr(pg, 'w:w') ?? 0) > (numberAttr(pg, 'w:h') ?? 1);
          return setPageSize(
            sectPr,
            landscape ? paper.h : paper.w,
            landscape ? paper.w : paper.h,
            landscape,
          );
        }),
      );
    }
    return true;
  };
}

export function setMargins(preset: MarginPreset): Command {
  return (state, dispatch) => {
    if (dispatch) {
      const margins = MARGIN_PRESETS[preset];
      dispatch(
        updateSections(state, (sectPr) => {
          let next = setChildAttr(sectPr, 'w:pgMar', 'w:top', String(margins.top));
          next = setChildAttr(next, 'w:pgMar', 'w:bottom', String(margins.bottom));
          next = setChildAttr(next, 'w:pgMar', 'w:left', String(margins.left));
          next = setChildAttr(next, 'w:pgMar', 'w:right', String(margins.right));
          for (const [name, value] of [
            ['w:header', '708'],
            ['w:footer', '708'],
            ['w:gutter', '0'],
          ] as const) {
            if (!child(next, 'w:pgMar')?.a?.some(([key]) => key === name)) {
              next = setChildAttr(next, 'w:pgMar', name, value);
            }
          }
          return next;
        }),
      );
    }
    return true;
  };
}

/** Whether a command can run now, for showing ribbon state. */
export function can(state: EditorState, command: Command): boolean {
  return command(state);
}

export function isCellSelection(state: EditorState): boolean {
  return state.selection instanceof CellSelection;
}

export function inTable(state: EditorState): boolean {
  const { $from } = state.selection;
  for (let depth = $from.depth; depth > 0; depth -= 1) {
    if ($from.node(depth).type === schema.nodes.table) return true;
  }
  return false;
}

/** Counts words the way Word does: runs of characters between spaces. */
export function countWords(doc: Node): number {
  let count = 0;
  doc.descendants((node) => {
    if (node.isTextblock) {
      const text = node.textBetween(0, node.content.size, ' ', ' ');
      count += text.split(/\s+/).filter((word) => /[\p{L}\p{N}]/u.test(word)).length;
      return false;
    }
    return true;
  });
  return count;
}
