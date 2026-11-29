import type { FileInfo } from '@office-zero/engine-client';
import { describe, expect, it } from 'vitest';
import {
  INITIAL_STATE,
  shellReducer,
  suggestedFileName,
  windowTitle,
  type ShellAction,
  type ShellState,
} from './state';

const file = (path: string, kind: FileInfo['info']['kind'] = 'writer'): FileInfo => ({
  path,
  name: path.slice(path.lastIndexOf('/') + 1),
  size: 10,
  modifiedMs: 0,
  info: {
    kind,
    mainPart: '',
    mainContentType: '',
    partCount: 1,
    totalSize: 10,
    hasMacros: false,
    isTemplate: false,
    externalLinks: 0,
    hyperlinks: 0,
    hasSignatures: false,
  },
});

const run = (actions: ShellAction[], from: ShellState = INITIAL_STATE): ShellState =>
  actions.reduce(shellReducer, from);

describe('shell state', () => {
  it('numbers new documents per application', () => {
    const state = run([
      { type: 'new', kind: 'writer' },
      { type: 'new', kind: 'sheets' },
      { type: 'new', kind: 'writer' },
    ]);
    expect(state.documents.map((document) => document.title)).toEqual([
      'Document 1',
      'Spreadsheet 1',
      'Document 2',
    ]);
    expect(state.activeId).toBe(state.documents[2]?.id);
  });

  it('switches to a file that is already open instead of opening it twice', () => {
    const state = run([
      { type: 'opened', file: file('/docs/Plan.docx') },
      { type: 'new', kind: 'slides' },
      { type: 'opened', file: file('/DOCS/plan.docx') },
    ]);
    expect(state.documents).toHaveLength(2);
    expect(state.activeId).toBe(state.documents[0]?.id);
  });

  it('turns a blank document into a saved file', () => {
    const before = run([{ type: 'new', kind: 'sheets' }]);
    const id = before.documents[0]?.id as string;
    const after = shellReducer(before, {
      type: 'saved',
      id,
      file: file('/docs/Budget.xlsx', 'sheets'),
    });
    expect(after.documents[0]).toMatchObject({
      title: 'Budget.xlsx',
      file: { path: '/docs/Budget.xlsx' },
    });
  });

  it('goes home when the document on screen is closed, and stays put otherwise', () => {
    const state = run([
      { type: 'new', kind: 'writer' },
      { type: 'new', kind: 'sheets' },
    ]);
    const [first, second] = state.documents.map((document) => document.id) as [string, string];
    expect(shellReducer(state, { type: 'close', id: second }).activeId).toBeNull();
    expect(shellReducer(state, { type: 'close', id: first }).activeId).toBe(second);
  });

  it('ignores a request to show a document that is not open', () => {
    const state = run([{ type: 'new', kind: 'writer' }]);
    expect(shellReducer(state, { type: 'activate', id: 'nope' })).toBe(state);
  });

  it('keeps only the latest few notices', () => {
    const state = run(
      Array.from({ length: 6 }, (_, index) => ({
        type: 'notify' as const,
        tone: 'danger' as const,
        text: `problem ${index}`,
      })),
    );
    expect(state.notices.map((notice) => notice.text)).toEqual([
      'problem 2',
      'problem 3',
      'problem 4',
      'problem 5',
    ]);
    const first = state.notices[0]?.id as string;
    expect(shellReducer(state, { type: 'dismiss', id: first }).notices).toHaveLength(3);
  });

  it('suggests file names and window titles', () => {
    const state = run([
      { type: 'new', kind: 'slides' },
      { type: 'opened', file: file('/docs/Report.docm') },
    ]);
    expect(suggestedFileName(state.documents[0]!)).toBe('Presentation 1.pptx');
    expect(suggestedFileName(state.documents[1]!)).toBe('Report.docm');
    expect(windowTitle(state.documents[0])).toBe('Presentation 1 - Office Zero Slides');
    expect(windowTitle(undefined)).toBe('Office Zero');
  });
});
