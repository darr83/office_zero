import type { Block, Inline, WordDocument } from '@office-zero/engine-client';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { EditorState, TextSelection } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import { editorBlocks, fromEditor, toEditor } from './convert';
import { formatNumber, ListCounter, NumberingTable } from './numbering';
import { mergeProps } from '../editor/css';
import { schema } from '../editor/schema';

function fixture(name: string): WordDocument {
  // Tests run from the repository root. The fixtures are the core's reading of corpus files.
  const path = join(process.cwd(), 'apps/desktop/e2e/fixtures', `${name}.json`);
  return (JSON.parse(readFileSync(path, 'utf8')) as { document: WordDocument }).document;
}

/** Joins neighbouring text with the same formatting, as the editor does. */
function normalise(blocks: Block[]): Block[] {
  const inlines = (list: Inline[]): Inline[] => {
    const out: Inline[] = [];
    for (const inline of list) {
      const last = out[out.length - 1];
      if (
        last?.t === 'text' &&
        inline.t === 'text' &&
        JSON.stringify([last.rpr ?? [], last.ra ?? []]) ===
          JSON.stringify([inline.rpr ?? [], inline.ra ?? []])
      ) {
        out[out.length - 1] = { ...last, text: last.text + inline.text };
        continue;
      }
      if (inline.t === 'text' && !inline.text) continue;
      out.push(inline.t === 'link' ? { ...inline, content: inlines(inline.content) } : inline);
    }
    return out;
  };
  return JSON.parse(
    JSON.stringify(blocks, (key, value: unknown) => {
      if (key === 'content' && Array.isArray(value)) return inlines(value as Inline[]);
      return value;
    }),
  ) as Block[];
}

describe('model and editor', () => {
  for (const name of ['features', 'proposal']) {
    it(`brings the ${name} sample into the editor and back without changes`, () => {
      const document = fixture(name);
      const { doc } = toEditor(document);
      expect(normalise(editorBlocks(doc))).toEqual(normalise(document.body));
    });

    it(`sends untouched blocks of the ${name} sample back by reference`, () => {
      const document = fixture(name);
      const { doc, originals } = toEditor(document);
      const body = fromEditor(doc, originals);
      expect(body.every((block) => block.t === 'verbatim')).toBe(true);
      expect(body).toHaveLength(document.body.length);
    });
  }

  it('sends only the edited paragraph in full', () => {
    const document = fixture('features');
    const { doc, originals } = toEditor(document);
    const state = EditorState.create({ doc });
    const tr = state.tr.setSelection(TextSelection.create(state.doc, 3));
    tr.insertText('Edited: ');
    const body = fromEditor(tr.doc, originals);
    const changed = body.filter((block) => block.t !== 'verbatim');
    expect(changed).toHaveLength(1);
    expect(JSON.stringify(changed[0])).toContain('Edited: ');
    expect(body).toHaveLength(document.body.length);
  });

  it('keeps an empty document valid', () => {
    const { doc } = toEditor({ body: [], section: [] });
    expect(doc.childCount).toBe(1);
    expect(doc.firstChild?.type).toBe(schema.nodes.paragraph);
  });
});

describe('list numbering', () => {
  it('formats numbers the way Word does', () => {
    expect(formatNumber(4, 'decimal')).toBe('4');
    expect(formatNumber(28, 'lowerLetter')).toBe('bb');
    expect(formatNumber(14, 'upperRoman')).toBe('XIV');
    expect(formatNumber(3, 'decimalZero')).toBe('03');
    expect(formatNumber(12, 'ordinal')).toBe('12th');
  });

  it('counts levels and restarts deeper ones', () => {
    const table = new NumberingTable({ abstracts: [], nums: [] });
    table.addNewList(-1, 'decimal');
    const counter = new ListCounter(table);
    expect(counter.next(-1, 0)?.text).toBe('1.');
    expect(counter.next(-1, 1)?.text).toBe('a.');
    expect(counter.next(-1, 1)?.text).toBe('b.');
    expect(counter.next(-1, 0)?.text).toBe('2.');
    expect(counter.next(-1, 1)?.text).toBe('a.');
  });

  it('shows Symbol font bullets as ordinary characters', () => {
    const table = new NumberingTable({
      abstracts: [{ id: 0, levels: [{ ilvl: 0, start: 1, fmt: 'bullet', text: '' }] }],
      nums: [{ id: 3, abstractId: 0 }],
    });
    expect(new ListCounter(table).next(3, 0)?.text).toBe('•');
  });
});

describe('style properties', () => {
  it('merges spacing attribute by attribute, later winning', () => {
    const merged = mergeProps(
      [
        {
          n: 'w:spacing',
          a: [
            ['w:after', '160'],
            ['w:line', '259'],
          ],
        },
      ],
      [{ n: 'w:spacing', a: [['w:after', '0']] }],
    );
    expect(merged).toEqual([
      {
        n: 'w:spacing',
        a: [
          ['w:after', '0'],
          ['w:line', '259'],
        ],
      },
    ]);
  });

  it('lets a first-line indent replace a hanging one', () => {
    const merged = mergeProps(
      [
        {
          n: 'w:ind',
          a: [
            ['w:left', '720'],
            ['w:hanging', '360'],
          ],
        },
      ],
      [{ n: 'w:ind', a: [['w:firstLine', '200']] }],
    );
    expect(merged[0]?.a).toEqual([
      ['w:left', '720'],
      ['w:firstLine', '200'],
    ]);
  });
});
