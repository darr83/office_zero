/**
 * Headers and footers, drawn on each page. They are shown as in the file but
 * are not editable in this version.
 */
import type { SubDocument, WordDocument } from '@office-zero/engine-client';
import { DOMSerializer, type Node } from 'prosemirror-model';
import { blocksToEditorNodes } from '../model/convert';
import type { Layout, PageBox } from './layout';
import { schema } from './schema';
import type { SectionGeometry } from './sections';

type Kind = 'default' | 'first' | 'even';

/** Which header (or footer) each page shows, following Word's inheritance between sections. */
export function pageParts(
  layout: Layout,
  which: 'headers' | 'footers',
  evenAndOdd: boolean,
): (string | null)[] {
  const inherited: Partial<Record<Kind, string>>[] = [];
  layout.sections.forEach((section: SectionGeometry, index) => {
    const previous = inherited[index - 1] ?? {};
    inherited.push({ ...previous, ...section[which] });
  });
  return layout.pages.map((page: PageBox) => {
    const section = layout.sections[page.section];
    const refs = inherited[page.section] ?? {};
    if (section?.titlePage && page.firstOfSection) return refs.first ?? null;
    if (evenAndOdd && page.number % 2 === 0) return refs.even ?? null;
    return refs.default ?? null;
  });
}

const cache = new WeakMap<SubDocument, Node[]>();

function nodesOf(part: SubDocument): Node[] {
  let nodes = cache.get(part);
  if (!nodes) {
    nodes = blocksToEditorNodes(part.blocks);
    cache.set(part, nodes);
  }
  return nodes;
}

/**
 * Draws a header or footer into `target`, with page fields filled in.
 * Pictures are filled in by `media` as they load.
 */
export function renderPart(
  target: HTMLElement,
  part: SubDocument,
  page: { number: number; total: number },
  media: (name: string) => Promise<string | null>,
): void {
  const serializer = DOMSerializer.fromSchema(schema);
  const fragment = serializer.serializeFragment(
    schema.nodes.doc.create(null, nodesOf(part)).content,
  );
  target.replaceChildren(fragment);
  for (const field of target.querySelectorAll<HTMLElement>('[data-field]')) {
    const name = field.dataset.field;
    if (name === 'PAGE') field.textContent = String(page.number);
    else if (name === 'NUMPAGES' || name === 'SECTIONPAGES') field.textContent = String(page.total);
  }
  for (const img of target.querySelectorAll<HTMLImageElement>('img[data-oz-media]')) {
    const name = img.dataset.ozMedia!;
    void media(name).then((url) => {
      if (url) img.src = url;
    });
  }
}

export function findPart(document: WordDocument, which: 'headers' | 'footers', rid: string | null) {
  if (!rid) return null;
  return document[which].find((part) => part.rid === rid) ?? null;
}
