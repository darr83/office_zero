/**
 * What a paragraph shows beyond its own properties: list markers, the indent
 * its list level gives it, and Word's "contextual spacing", which drops the
 * space between paragraphs of the same style.
 */
import type { El } from '@office-zero/engine-client';
import type { Node } from 'prosemirror-model';
import { Plugin, PluginKey } from 'prosemirror-state';
import { Decoration, DecorationSet } from 'prosemirror-view';
import { ListCounter, numberingOf, type NumberingTable } from '../model/numbering';
import { child, onOff, val } from '../model/props';
import { mergeProps, paragraphDeclarations, runDeclarations, type StyleTable } from './css';

export interface DocumentContext {
  styles: StyleTable;
  numbering: NumberingTable;
  /** Default tab interval in pixels. */
  defaultTab: number;
}

export const paragraphsKey = new PluginKey<DecorationSet>('oz-paragraphs');

const SYMBOL_FONTS = /symbol|wingdings|webdings/i;

function markerElement(text: string, rpr: El[], width: number, suffix: string): HTMLElement {
  const span = document.createElement('span');
  span.className = 'oz-list-marker';
  span.contentEditable = 'false';
  span.setAttribute('aria-hidden', 'true');
  const declarations = runDeclarations(rpr).filter(
    (declaration) =>
      !(declaration.startsWith('font-family') && SYMBOL_FONTS.test(declaration)) &&
      !declaration.startsWith('--oz-font-ratio') &&
      !declaration.startsWith('text-decoration') &&
      !declaration.startsWith('background'),
  );
  span.style.cssText = declarations.join(';');
  if (suffix === 'tab') span.style.minWidth = `${width}px`;
  span.textContent = suffix === 'space' ? `${text}\u00a0` : text;
  return span;
}

function build(doc: Node, context: DocumentContext): DecorationSet {
  const decorations: Decoration[] = [];
  const counter = new ListCounter(context.numbering);
  let previous: {
    styleId: string | undefined;
    contextual: boolean;
    pos: number;
    size: number;
  } | null = null;

  const visit = (node: Node, pos: number) => {
    if (node.type.name !== 'paragraph') {
      previous = null;
      return;
    }
    const ppr = node.attrs.ppr as El[];
    const styleId = val(ppr, 'w:pStyle') ?? context.styles.defaultParagraph;
    const effective = context.styles.paragraph(ppr);
    const contextual = onOff(effective, 'w:contextualSpacing') === true;
    const classes: string[] = [];
    if (previous && previous.styleId === styleId) {
      if (contextual) classes.push('oz-no-space-before');
      if (previous.contextual) {
        decorations.push(
          Decoration.node(previous.pos, previous.pos + previous.size, {
            class: 'oz-no-space-after',
          }),
        );
      }
    }
    previous = { styleId, contextual, pos, size: node.nodeSize };
    const list = numberingOf(
      ppr,
      mergeProps(context.styles.document.styles.defaultPpr, context.styles.resolve(styleId).ppr),
    );
    const style: string[] = [];
    if (list) {
      const marker = counter.next(list.numId, list.ilvl);
      if (marker) {
        // The level's indent ranks above the style's and below direct formatting.
        const ind = mergeProps(
          marker.ppr,
          ppr.filter((el) => el.n === 'w:ind'),
        );
        const indent = child(ind, 'w:ind');
        if (indent) style.push(...paragraphDeclarations([indent]));
        const hanging = Number(indent?.a?.find(([key]) => key === 'w:hanging')?.[1] ?? 0) / 15;
        const markRpr = child(ppr, 'w:rPr')?.c ?? [];
        const width = hanging > 0 ? hanging : context.defaultTab;
        const element = markerElement(
          marker.text,
          mergeProps(markRpr, marker.rpr),
          width,
          marker.suffix,
        );
        decorations.push(
          Decoration.widget(pos + 1, () => element.cloneNode(true), {
            side: -1,
            key: `m${list.numId}.${list.ilvl}.${marker.text}.${width}`,
            ignoreSelection: true,
            marks: [],
          }),
        );
        classes.push('oz-list-item');
      }
    }
    if (classes.length || style.length) {
      decorations.push(
        Decoration.node(pos, pos + node.nodeSize, {
          ...(classes.length ? { class: classes.join(' ') } : {}),
          ...(style.length ? { style: style.join(';') } : {}),
        }),
      );
    }
  };

  const walk = (parent: Node, offset: number) => {
    previous = null;
    parent.forEach((node, at) => {
      const pos = offset + at;
      visit(node, pos);
      if (node.type.name !== 'paragraph' && !node.isAtom && node.childCount) {
        walk(node, pos + 1);
        previous = null;
      }
    });
  };
  walk(doc, 0);
  return DecorationSet.create(doc, decorations);
}

/** Recomputes on every change to the document, or when asked with `refreshParagraphs`. */
export function paragraphsPlugin(context: () => DocumentContext): Plugin<DecorationSet> {
  return new Plugin<DecorationSet>({
    key: paragraphsKey,
    state: {
      init: (_, state) => build(state.doc, context()),
      apply(tr, current, _old, state) {
        if (tr.docChanged || tr.getMeta(paragraphsKey)) return build(state.doc, context());
        return current;
      },
    },
    props: {
      decorations(state) {
        return paragraphsKey.getState(state);
      },
    },
  });
}
