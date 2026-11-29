import { BLANK_WORD_DOCUMENT, type El } from '@office-zero/engine-client';
import { EditorState, TextSelection, type Command } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import { editorBlocks, toEditor } from '../model/convert';
import { NumberingTable } from '../model/numbering';
import { child, val } from '../model/props';
import {
  countWords,
  indent,
  insertPageBreak,
  insertTable,
  setAlignment,
  setFontSize,
  setLink,
  setMargins,
  setOrientation,
  setStyle,
  toggleList,
  toggleRunProp,
} from './commands';
import { StyleTable } from './css';
import { findMatches } from './find';
import type { DocumentContext } from './paragraphs';
import { schema } from './schema';
import { normaliseUrl } from '../panels';

function setup(text = 'Hello world') {
  const document = structuredClone(BLANK_WORD_DOCUMENT);
  document.body = [{ t: 'p', content: [{ t: 'text', text }] }];
  const context: DocumentContext = {
    styles: new StyleTable(document),
    numbering: new NumberingTable(document.numbering),
    defaultTab: 48,
  };
  let state = EditorState.create({ doc: toEditor(document).doc });
  const run = (command: Command) => {
    command(state, (tr) => {
      state = state.apply(tr);
    });
  };
  const select = (from: number, to = from) => {
    state = state.apply(state.tr.setSelection(TextSelection.create(state.doc, from, to)));
  };
  return {
    context,
    run,
    select,
    get state() {
      return state;
    },
  };
}

const firstPpr = (state: EditorState) => state.doc.firstChild!.attrs.ppr as El[];

describe('formatting commands', () => {
  it('makes selected text bold, and then not bold', () => {
    const editor = setup();
    editor.select(1, 6);
    editor.run(toggleRunProp('w:b', editor.context));
    const blocks = editorBlocks(editor.state.doc);
    expect(blocks[0]).toEqual({
      t: 'p',
      content: [
        { t: 'text', text: 'Hello', rpr: [{ n: 'w:b' }, { n: 'w:bCs' }] },
        { t: 'text', text: ' world' },
      ],
    });
    editor.run(toggleRunProp('w:b', editor.context));
    expect(editorBlocks(editor.state.doc)[0]).toEqual({
      t: 'p',
      content: [{ t: 'text', text: 'Hello world' }],
    });
  });

  it('sets the font size in half points', () => {
    const editor = setup();
    editor.select(1, 12);
    editor.run(setFontSize(14));
    const block = editorBlocks(editor.state.doc)[0];
    expect(JSON.stringify(block)).toContain('["w:val","28"]');
  });

  it('aligns paragraphs and applies styles', () => {
    const editor = setup();
    editor.run(setAlignment('center'));
    expect(val(firstPpr(editor.state), 'w:jc')).toBe('center');
    editor.run(setStyle('Heading1', editor.context));
    expect(val(firstPpr(editor.state), 'w:pStyle')).toBe('Heading1');
    editor.run(setStyle('Normal', editor.context));
    expect(val(firstPpr(editor.state), 'w:pStyle')).toBeUndefined();
  });

  it('starts a bulleted list with a new list number, and ends it again', () => {
    const editor = setup();
    const made: number[] = [];
    const options = {
      context: editor.context,
      newList: (kind: 'bullet' | 'decimal') => {
        made.push(-1);
        editor.context.numbering.addNewList(-1, kind);
        return -1;
      },
    };
    editor.run(toggleList('bullet', options));
    const numPr = child(firstPpr(editor.state), 'w:numPr');
    expect(val(numPr?.c, 'w:numId')).toBe('-1');
    expect(val(firstPpr(editor.state), 'w:pStyle')).toBe('ListParagraph');
    editor.run(indent(1));
    expect(val(child(firstPpr(editor.state), 'w:numPr')?.c, 'w:ilvl')).toBe('1');
    editor.run(toggleList('bullet', options));
    expect(child(firstPpr(editor.state), 'w:numPr')).toBeUndefined();
    expect(made).toHaveLength(1);
  });

  it('inserts a table with a paragraph after it', () => {
    const editor = setup();
    editor.select(12);
    editor.run(insertTable(2, 3, 9000));
    const blocks = editorBlocks(editor.state.doc);
    expect(blocks.map((b) => b.t)).toEqual(['p', 'table', 'p']);
    const table = blocks[1]!;
    if (table.t !== 'table') throw new Error('not a table');
    expect(table.grid).toEqual([3000, 3000, 3000]);
    expect(table.rows).toHaveLength(2);
    expect(table.rows[0]!.cells).toHaveLength(3);
  });

  it('breaks the page at the cursor', () => {
    const editor = setup();
    editor.select(6);
    editor.run(insertPageBreak());
    const blocks = editorBlocks(editor.state.doc);
    expect(blocks).toHaveLength(2);
    expect(JSON.stringify(blocks[0])).toContain('"w:type","page"');
  });

  it('links text to a web address', () => {
    const editor = setup();
    editor.select(7, 12);
    editor.run(setLink('https://example.com'));
    const block = editorBlocks(editor.state.doc)[0]!;
    if (block.t !== 'p') throw new Error('not a paragraph');
    expect(block.content?.[1]).toEqual({
      t: 'link',
      url: 'https://example.com',
      content: [{ t: 'text', text: 'world' }],
    });
  });

  it('changes page orientation and margins for every section', () => {
    const editor = setup();
    editor.run(setOrientation(true));
    const pgSz = child(editor.state.doc.attrs.section as El[], 'w:pgSz');
    expect(pgSz?.a).toEqual([
      ['w:w', '16838'],
      ['w:h', '11906'],
      ['w:orient', 'landscape'],
    ]);
    editor.run(setMargins('narrow'));
    const pgMar = child(editor.state.doc.attrs.section as El[], 'w:pgMar');
    expect(pgMar?.a?.find(([key]) => key === 'w:left')?.[1]).toBe('720');
    expect(pgMar?.a?.find(([key]) => key === 'w:header')?.[1]).toBe('708');
  });
});

describe('finding and counting', () => {
  it('finds whole words, ignoring case unless asked', () => {
    const { state } = setup('Cat catalogue cat');
    expect(
      findMatches(state.doc, { text: 'cat', matchCase: false, wholeWord: false }),
    ).toHaveLength(3);
    expect(findMatches(state.doc, { text: 'cat', matchCase: false, wholeWord: true })).toHaveLength(
      2,
    );
    expect(findMatches(state.doc, { text: 'cat', matchCase: true, wholeWord: true })).toEqual([
      { from: 15, to: 18 },
    ]);
  });

  it('counts words', () => {
    const doc = schema.nodes.doc.create(null, [
      schema.nodes.paragraph.create(null, schema.text('One two  three')),
      schema.nodes.paragraph.create(null, schema.text('– four.')),
    ]);
    expect(countWords(doc)).toBe(4);
  });

  it('accepts web and email addresses for links, and nothing else', () => {
    expect(normaliseUrl('example.com')).toBe('https://example.com');
    expect(normaliseUrl('someone@example.com')).toBe('mailto:someone@example.com');
    expect(normaliseUrl('http://example.com/a')).toBe('http://example.com/a');
    expect(normaliseUrl('javascript:alert(1)')).toBeNull();
    expect(normaliseUrl('two words')).toBeNull();
  });
});
