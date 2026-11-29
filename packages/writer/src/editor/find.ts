/** Find and replace. */
import type { Node } from 'prosemirror-model';
import {
  Plugin,
  PluginKey,
  TextSelection,
  type EditorState,
  type Transaction,
} from 'prosemirror-state';
import { Decoration, DecorationSet } from 'prosemirror-view';

export interface FindQuery {
  text: string;
  matchCase: boolean;
  wholeWord: boolean;
}

interface Match {
  from: number;
  to: number;
}

interface FindState {
  query: FindQuery;
  matches: Match[];
  decorations: DecorationSet;
}

export const findKey = new PluginKey<FindState>('oz-find');

const EMPTY: FindQuery = { text: '', matchCase: false, wholeWord: false };

function escape(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** Every match of the query, in document order. Matches never cross paragraphs. */
export function findMatches(doc: Node, query: FindQuery): Match[] {
  if (!query.text) return [];
  const pattern = new RegExp(
    query.wholeWord
      ? `(?<![\\p{L}\\p{N}_])${escape(query.text)}(?![\\p{L}\\p{N}_])`
      : escape(query.text),
    query.matchCase ? 'gu' : 'giu',
  );
  const out: Match[] = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    let text = '';
    node.forEach((inline) => {
      text += inline.isText ? (inline.text ?? '') : '￼'.repeat(inline.nodeSize);
    });
    for (const found of text.matchAll(pattern)) {
      if (found[0].length === 0) continue;
      out.push({ from: pos + 1 + found.index, to: pos + 1 + found.index + found[0].length });
    }
    return false;
  });
  return out;
}

function build(doc: Node, query: FindQuery, selection: { from: number; to: number }): FindState {
  const matches = findMatches(doc, query);
  const decorations = DecorationSet.create(
    doc,
    matches.map((match) =>
      Decoration.inline(match.from, match.to, {
        class:
          match.from === selection.from && match.to === selection.to
            ? 'oz-find-match oz-find-current'
            : 'oz-find-match',
      }),
    ),
  );
  return { query, matches, decorations };
}

export function findPlugin(): Plugin<FindState> {
  return new Plugin<FindState>({
    key: findKey,
    state: {
      init: () => ({ query: EMPTY, matches: [], decorations: DecorationSet.empty }),
      apply(tr, current, _old, state) {
        const query = tr.getMeta(findKey) as FindQuery | undefined;
        if (query) return build(state.doc, query, state.selection);
        if (!current.query.text) return current;
        if (tr.docChanged || tr.selectionSet)
          return build(state.doc, current.query, state.selection);
        return current;
      },
    },
    props: {
      decorations: (state) => findKey.getState(state)?.decorations,
    },
  });
}

export function setFindQuery(state: EditorState, query: FindQuery): Transaction {
  return state.tr.setMeta(findKey, query).setMeta('addToHistory', false);
}

export function findState(state: EditorState): FindState | undefined {
  return findKey.getState(state);
}

/** Selects the next (or previous) match after the selection. Wraps round. */
export function findNext(state: EditorState, backwards = false): Transaction | null {
  const matches = findKey.getState(state)?.matches ?? [];
  if (matches.length === 0) return null;
  const { from, to } = state.selection;
  const match = backwards
    ? ([...matches].reverse().find((m) => m.to <= from && !(m.from === from && m.to === to)) ??
      matches[matches.length - 1]!)
    : (matches.find((m) => m.from >= to && !(m.from === from && m.to === to)) ??
      matches.find((m) => m.from > from) ??
      matches[0]!);
  return state.tr
    .setSelection(TextSelection.create(state.doc, match.from, match.to))
    .scrollIntoView();
}

/** Replaces the selected match and moves to the next one. */
export function replaceCurrent(state: EditorState, replacement: string): Transaction | null {
  const matches = findKey.getState(state)?.matches ?? [];
  const { from, to } = state.selection;
  const selected = matches.find((m) => m.from === from && m.to === to);
  if (!selected) return findNext(state);
  const marks = state.doc.resolve(from).marksAcross(state.doc.resolve(to)) ?? [];
  const tr = state.tr;
  if (replacement) tr.replaceWith(from, to, state.schema.text(replacement, marks));
  else tr.delete(from, to);
  return tr;
}

/** Replaces every match. Returns how many were replaced. */
export function replaceAll(
  state: EditorState,
  replacement: string,
): { tr: Transaction; count: number } {
  const matches = findKey.getState(state)?.matches ?? [];
  const tr = state.tr;
  for (const match of [...matches].reverse()) {
    const marks = state.doc.resolve(match.from).marksAcross(state.doc.resolve(match.to)) ?? [];
    if (replacement) tr.replaceWith(match.from, match.to, state.schema.text(replacement, marks));
    else tr.delete(match.from, match.to);
  }
  return { tr, count: matches.length };
}
