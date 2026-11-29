/**
 * Between the core's document model and the editor's ProseMirror document.
 *
 * Going in, every top-level node is remembered with the number of the block
 * it came from. ProseMirror keeps a node object as long as nothing inside it
 * changes, so going out, any node still in that list is sent back as
 * "verbatim" and the core copies the original XML byte for byte.
 */
import type {
  Attrs,
  Block,
  Cell,
  El,
  Inline,
  Paragraph,
  Row,
  Table,
  WordDocument,
} from '@office-zero/engine-client';
import type { Mark, Node } from 'prosemirror-model';
import { schema } from '../editor/schema';
import { pxToTwips, same, twipsToPx } from './props';

/** Top-level nodes as they were opened, with the block number each came from. */
export type Originals = WeakMap<Node, number>;

const nonEmpty = <T>(list: T[] | undefined): T[] => list ?? [];

function inlinesToNodes(inlines: readonly Inline[], marks: readonly Mark[] = []): Node[] {
  const out: Node[] = [];
  for (const inline of inlines) {
    switch (inline.t) {
      case 'text': {
        if (!inline.text) break;
        const rpr = nonEmpty(inline.rpr);
        const ra = nonEmpty(inline.ra);
        const run = rpr.length || ra.length ? [schema.marks.run.create({ rpr, ra })] : [];
        out.push(schema.text(inline.text, [...run, ...marks]));
        break;
      }
      case 'break':
        out.push(
          schema.nodes.hard_break.create(
            { br: nonEmpty(inline.br), rpr: nonEmpty(inline.rpr), ra: nonEmpty(inline.ra) },
            null,
            marks,
          ),
        );
        break;
      case 'image':
        out.push(
          schema.nodes.image.create(
            {
              rid: inline.rid ?? null,
              media: inline.media ?? null,
              part: inline.part ?? null,
              cx: inline.cx,
              cy: inline.cy,
              xml: inline.xml ?? null,
              descr: inline.descr ?? '',
              anchor: inline.anchor ?? false,
              rpr: nonEmpty(inline.rpr),
              ra: nonEmpty(inline.ra),
            },
            null,
            marks,
          ),
        );
        break;
      case 'link': {
        const link = schema.marks.link.create({
          attrs: nonEmpty(inline.attrs),
          url: inline.url ?? null,
        });
        const inner = inlinesToNodes(inline.content, [...marks, link]);
        if (inner.length === 0) {
          // An empty link still has to survive: keep it as XML-less opaque content is not
          // possible, so it is dropped. Word drops empty links too.
          break;
        }
        out.push(...inner);
        break;
      }
      case 'opaque':
        out.push(
          schema.nodes.opaque_inline.create(
            {
              xml: inline.xml,
              text: inline.text ?? null,
              kind: inline.kind,
              instr: inline.instr ?? null,
              cx: inline.cx ?? null,
              cy: inline.cy ?? null,
            },
            null,
            marks,
          ),
        );
        break;
    }
  }
  return out;
}

function paragraphNode(paragraph: Paragraph): Node {
  return schema.nodes.paragraph.create(
    { src: paragraph.src ?? null, attrs: nonEmpty(paragraph.attrs), ppr: nonEmpty(paragraph.ppr) },
    inlinesToNodes(nonEmpty(paragraph.content)),
  );
}

function blocksToNodes(blocks: readonly Block[]): Node[] {
  const out: Node[] = [];
  for (const block of blocks) {
    const node = blockNode(block);
    if (node) out.push(node);
  }
  return out;
}

/** Block content for a container that must hold at least one block. */
function filled(blocks: readonly Block[]): Node[] {
  const nodes = blocksToNodes(blocks);
  return nodes.length ? nodes : [schema.nodes.paragraph.create()];
}

/** Column widths in pixels for each cell, from the table grid. */
function cellWidths(table: Table): (number[] | null)[][] {
  const taken: number[] = [];
  return table.rows.map((row, rowIndex) => {
    let column = 0;
    return row.cells.map((cell) => {
      while ((taken[column] ?? -1) >= rowIndex) column += 1;
      const span = Math.max(1, cell.colspan);
      const widths = table.grid.slice(column, column + span);
      for (let at = column; at < column + span; at += 1) {
        taken[at] = rowIndex + Math.max(1, cell.rowspan) - 1;
      }
      column += span;
      return widths.length === span && widths.every((w) => w > 0) ? widths.map(twipsToPx) : null;
    });
  });
}

function tableNode(table: Table): Node {
  const widths = cellWidths(table);
  const rows = table.rows.map((row, rowIndex) =>
    schema.nodes.table_row.create(
      { attrs: nonEmpty(row.attrs), trpr: nonEmpty(row.trpr), tblprEx: nonEmpty(row.tblprEx) },
      row.cells.map((cell, cellIndex) =>
        schema.nodes.table_cell.create(
          {
            colspan: Math.max(1, cell.colspan),
            rowspan: Math.max(1, cell.rowspan),
            colwidth: widths[rowIndex]?.[cellIndex] ?? null,
            attrs: nonEmpty(cell.attrs),
            tcpr: nonEmpty(cell.tcpr),
          },
          filled(cell.blocks),
        ),
      ),
    ),
  );
  return schema.nodes.table.create(
    {
      src: table.src ?? null,
      attrs: nonEmpty(table.attrs),
      tblpr: nonEmpty(table.tblpr),
      grid: table.grid,
    },
    rows,
  );
}

function blockNode(block: Block): Node | null {
  switch (block.t) {
    case 'p':
      return paragraphNode(block);
    case 'table':
      return block.rows.length ? tableNode(block) : null;
    case 'sdt':
      return schema.nodes.sdt_block.create(
        { src: block.src ?? null, head: block.head, tail: block.tail },
        filled(block.blocks),
      );
    case 'opaque':
      return schema.nodes.opaque_block.create({
        src: block.src ?? null,
        xml: block.xml,
        text: block.text ?? null,
        kind: block.kind,
      });
    case 'verbatim':
      return null;
  }
}

/** The editor document for a Word document, and its original top-level nodes. */
export function toEditor(document: Pick<WordDocument, 'body' | 'section'>): {
  doc: Node;
  originals: Originals;
} {
  const originals: Originals = new WeakMap();
  const nodes: Node[] = [];
  for (const block of document.body) {
    const node = blockNode(block);
    if (!node) continue;
    if (block.t !== 'verbatim' && block.src !== undefined) originals.set(node, block.src);
    nodes.push(node);
  }
  if (nodes.length === 0) nodes.push(schema.nodes.paragraph.create());
  return { doc: schema.nodes.doc.create({ section: document.section }, nodes), originals };
}

/** Blocks for headers and footers, which are shown but not edited. */
export function blocksToEditorNodes(blocks: readonly Block[]): Node[] {
  return filled(blocks);
}

// ---- Back to the model -----------------------------------------------------

function textInline(node: Node): Inline {
  const run = node.marks.find((mark) => mark.type === schema.marks.run);
  const rpr = (run?.attrs.rpr as El[] | undefined) ?? [];
  const ra = (run?.attrs.ra as Attrs | undefined) ?? [];
  return {
    t: 'text',
    text: node.text ?? '',
    ...(rpr.length ? { rpr } : {}),
    ...(ra.length ? { ra } : {}),
  };
}

function leafInline(node: Node): Inline | null {
  const a = node.attrs;
  switch (node.type.name) {
    case 'text':
      return textInline(node);
    case 'hard_break':
      return {
        t: 'break',
        ...((a.br as Attrs).length ? { br: a.br as Attrs } : {}),
        ...((a.rpr as El[]).length ? { rpr: a.rpr as El[] } : {}),
        ...((a.ra as Attrs).length ? { ra: a.ra as Attrs } : {}),
      };
    case 'image':
      return {
        t: 'image',
        ...(a.rid ? { rid: a.rid as string } : {}),
        ...(a.media ? { media: a.media as string } : {}),
        ...(a.part ? { part: a.part as string } : {}),
        cx: Math.max(1, Math.round(a.cx as number)),
        cy: Math.max(1, Math.round(a.cy as number)),
        ...(a.xml ? { xml: a.xml as string } : {}),
        ...(a.descr ? { descr: a.descr as string } : {}),
        anchor: a.anchor as boolean,
        ...((a.rpr as El[]).length ? { rpr: a.rpr as El[] } : {}),
        ...((a.ra as Attrs).length ? { ra: a.ra as Attrs } : {}),
      };
    case 'opaque_inline':
      return {
        t: 'opaque',
        xml: a.xml as string,
        ...(a.text ? { text: a.text as string } : {}),
        kind: a.kind as string,
        ...(a.instr ? { instr: a.instr as string } : {}),
        ...(a.cx !== null ? { cx: a.cx as number } : {}),
        ...(a.cy !== null ? { cy: a.cy as number } : {}),
      };
    default:
      return null;
  }
}

/** A paragraph's inline content, with consecutive linked nodes gathered into links. */
function paragraphInlines(paragraph: Node): Inline[] {
  const out: Inline[] = [];
  let link: { mark: Mark; content: Inline[] } | null = null;
  paragraph.forEach((node) => {
    const inline = leafInline(node);
    if (!inline) return;
    const mark = node.marks.find((candidate) => candidate.type === schema.marks.link) ?? null;
    if (link && (!mark || !mark.eq(link.mark))) {
      out.push(linkInline(link.mark, link.content));
      link = null;
    }
    if (mark) {
      link ??= { mark, content: [] };
      link.content.push(inline);
    } else {
      out.push(inline);
    }
  });
  if (link) {
    const open = link as { mark: Mark; content: Inline[] };
    out.push(linkInline(open.mark, open.content));
  }
  return out;
}

function linkInline(mark: Mark, content: Inline[]): Inline {
  const attrs = mark.attrs.attrs as Attrs;
  const url = mark.attrs.url as string | null;
  return { t: 'link', ...(attrs.length ? { attrs } : {}), ...(url ? { url } : {}), content };
}

function paragraphBlock(node: Node, top: boolean): Paragraph {
  const content = paragraphInlines(node);
  const attrs = node.attrs.attrs as Attrs;
  const ppr = node.attrs.ppr as El[];
  return {
    t: 'p',
    ...(top && node.attrs.src !== null ? { src: node.attrs.src as number } : {}),
    ...(attrs.length ? { attrs } : {}),
    ...(ppr.length ? { ppr } : {}),
    ...(content.length ? { content } : {}),
  };
}

/** The table grid, in twentieths of a point, from the widths of the cells. */
function tableGrid(node: Node): number[] {
  const columns: (number | null)[] = [];
  const taken: number[] = [];
  node.forEach((row, _offset, rowIndex) => {
    let column = 0;
    row.forEach((cell) => {
      while ((taken[column] ?? -1) >= rowIndex) column += 1;
      const span = cell.attrs.colspan as number;
      const widths = cell.attrs.colwidth as number[] | null;
      for (let i = 0; i < span; i += 1) {
        const width = widths?.[i];
        if (width && columns[column + i] == null) columns[column + i] = width;
        taken[column + i] = rowIndex + (cell.attrs.rowspan as number) - 1;
      }
      column += span;
    });
  });
  const original = node.attrs.grid as number[];
  const count = Math.max(columns.length, taken.length);
  const out: number[] = [];
  for (let i = 0; i < count; i += 1) {
    const width = columns[i];
    out.push(width ? pxToTwips(width) : (original[i] ?? 1440));
  }
  return out;
}

function withCellWidth(tcpr: El[], twips: number): El[] {
  const width: El = {
    n: 'w:tcW',
    a: [
      ['w:w', String(twips)],
      ['w:type', 'dxa'],
    ],
  };
  const index = tcpr.findIndex((el) => el.n === 'w:tcW');
  if (index < 0) return [width, ...tcpr];
  const next = [...tcpr];
  next[index] = width;
  return next;
}

function tableBlock(node: Node, top: boolean): Table {
  const grid = tableGrid(node);
  const original = node.attrs.grid as number[];
  // Close enough means unchanged: pixel widths lose a little in the round trip.
  const resized =
    grid.length !== original.length ||
    grid.some((width, i) => Math.abs(width - (original[i] ?? 0)) > 15);
  const rows: Row[] = [];
  node.forEach((row) => {
    const cells: Cell[] = [];
    row.forEach((cell) => {
      const widths = cell.attrs.colwidth as number[] | null;
      let tcpr = cell.attrs.tcpr as El[];
      if (resized && widths)
        tcpr = withCellWidth(tcpr, pxToTwips(widths.reduce((a, b) => a + b, 0)));
      const attrs = cell.attrs.attrs as Attrs;
      cells.push({
        ...(attrs.length ? { attrs } : {}),
        ...(tcpr.length ? { tcpr } : {}),
        colspan: cell.attrs.colspan as number,
        rowspan: cell.attrs.rowspan as number,
        blocks: containerBlocks(cell),
      });
    });
    const attrs = row.attrs.attrs as Attrs;
    const trpr = row.attrs.trpr as El[];
    const tblprEx = row.attrs.tblprEx as El[];
    rows.push({
      ...(attrs.length ? { attrs } : {}),
      ...(trpr.length ? { trpr } : {}),
      ...(tblprEx.length ? { tblprEx } : {}),
      cells,
    });
  });
  const attrs = node.attrs.attrs as Attrs;
  const tblpr = node.attrs.tblpr as El[];
  return {
    t: 'table',
    ...(top && node.attrs.src !== null ? { src: node.attrs.src as number } : {}),
    ...(attrs.length ? { attrs } : {}),
    ...(tblpr.length ? { tblpr } : {}),
    grid: resized ? grid : original,
    rows,
  };
}

function containerBlocks(node: Node): Block[] {
  const out: Block[] = [];
  node.forEach((child) => {
    const block = toBlock(child, false);
    if (block) out.push(block);
  });
  return out;
}

function toBlock(node: Node, top: boolean): Block | null {
  switch (node.type.name) {
    case 'paragraph':
      return paragraphBlock(node, top);
    case 'table':
      return tableBlock(node, top);
    case 'sdt_block':
      return {
        t: 'sdt',
        ...(top && node.attrs.src !== null ? { src: node.attrs.src as number } : {}),
        head: node.attrs.head as string,
        tail: node.attrs.tail as string,
        blocks: containerBlocks(node),
      };
    case 'opaque_block':
      return {
        t: 'opaque',
        ...(top && node.attrs.src !== null ? { src: node.attrs.src as number } : {}),
        xml: node.attrs.xml as string,
        ...(node.attrs.text ? { text: node.attrs.text as string } : {}),
        kind: node.attrs.kind as string,
      };
    default:
      return null;
  }
}

/** The body to send for saving: untouched blocks as references to the original. */
export function fromEditor(doc: Node, originals: Originals): Block[] {
  const out: Block[] = [];
  doc.forEach((node) => {
    const src = originals.get(node);
    if (src !== undefined) {
      out.push({ t: 'verbatim', src });
      return;
    }
    const block = toBlock(node, true);
    if (block) out.push(block);
  });
  return out;
}

/** The body as full blocks, never verbatim. For tests and the browser preview. */
export function editorBlocks(doc: Node): Block[] {
  const out: Block[] = [];
  doc.forEach((node) => {
    const block = toBlock(node, true);
    if (block) out.push(block);
  });
  return out;
}

export { same };
