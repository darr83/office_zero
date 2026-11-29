import { Dialog } from '@office-zero/ui';
import { ChevronDown, ChevronUp, X } from 'lucide-react';
import { useEffect, useId, useRef, useState } from 'react';
import type { WriterController } from './controller';
import { findNext, findState, replaceAll, replaceCurrent, setFindQuery } from './editor/find';
import { useController } from './WriterEditor';

export function FindBar({
  controller,
  replace,
  onClose,
}: {
  controller: WriterController;
  replace: boolean;
  onClose: () => void;
}) {
  useController(controller);
  const [text, setText] = useState(() => {
    const { from, to, empty } = controller.editorState.selection;
    return empty ? '' : controller.editorState.doc.textBetween(from, to, ' ').slice(0, 200);
  });
  const [replacement, setReplacement] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [wholeWord, setWholeWord] = useState(false);
  const [message, setMessage] = useState('');
  const input = useRef<HTMLInputElement>(null);
  const caseId = useId();
  const wordId = useId();

  useEffect(() => {
    input.current?.focus();
    input.current?.select();
  }, [replace]);

  useEffect(() => {
    const view = controller.editorView;
    if (!view) return;
    view.dispatch(setFindQuery(view.state, { text, matchCase, wholeWord }));
  }, [controller, text, matchCase, wholeWord]);

  // Clear the highlights when the bar closes.
  useEffect(
    () => () => {
      const view = controller.editorView;
      if (view)
        view.dispatch(setFindQuery(view.state, { text: '', matchCase: false, wholeWord: false }));
    },
    [controller],
  );

  const matches = findState(controller.editorState)?.matches ?? [];
  const { from, to } = controller.editorState.selection;
  const current = matches.findIndex((m) => m.from === from && m.to === to);

  const go = (backwards: boolean) => {
    const view = controller.editorView;
    if (!view) return;
    const tr = findNext(view.state, backwards);
    if (tr) view.dispatch(tr);
  };

  const onReplace = () => {
    const view = controller.editorView;
    if (!view) return;
    const tr = replaceCurrent(view.state, replacement);
    if (tr) view.dispatch(tr);
    go(false);
  };

  const onReplaceAll = () => {
    const view = controller.editorView;
    if (!view) return;
    const { tr, count } = replaceAll(view.state, replacement);
    if (count > 0) view.dispatch(tr);
    setMessage(count === 1 ? 'Replaced 1 match.' : `Replaced ${count} matches.`);
  };

  const summary = !text
    ? ''
    : matches.length === 0
      ? 'No matches'
      : current >= 0
        ? `${current + 1} of ${matches.length}`
        : `${matches.length} ${matches.length === 1 ? 'match' : 'matches'}`;

  return (
    <div
      className="oz-find-bar"
      role="search"
      onKeyDown={(event) => {
        if (event.key === 'Escape') {
          event.preventDefault();
          onClose();
        }
      }}
    >
      <div className="oz-find-row">
        <input
          ref={input}
          className="oz-find-input"
          aria-label="Find"
          placeholder="Find"
          value={text}
          onChange={(event) => {
            setText(event.target.value);
            setMessage('');
          }}
          onKeyDown={(event) => {
            if (event.key === 'Enter') {
              event.preventDefault();
              go(event.shiftKey);
            }
          }}
        />
        <span className="oz-find-count" aria-live="polite">
          {message || summary}
        </span>
        <button
          type="button"
          className="oz-icon-button"
          aria-label="Previous match"
          onClick={() => go(true)}
        >
          <ChevronUp size={16} aria-hidden="true" />
        </button>
        <button
          type="button"
          className="oz-icon-button"
          aria-label="Next match"
          onClick={() => go(false)}
        >
          <ChevronDown size={16} aria-hidden="true" />
        </button>
        <label className="oz-find-option" htmlFor={caseId}>
          <input
            id={caseId}
            type="checkbox"
            checked={matchCase}
            onChange={(e) => setMatchCase(e.target.checked)}
          />
          Match case
        </label>
        <label className="oz-find-option" htmlFor={wordId}>
          <input
            id={wordId}
            type="checkbox"
            checked={wholeWord}
            onChange={(e) => setWholeWord(e.target.checked)}
          />
          Whole words
        </label>
        <button type="button" className="oz-icon-button" aria-label="Close find" onClick={onClose}>
          <X size={16} aria-hidden="true" />
        </button>
      </div>
      {replace ? (
        <div className="oz-find-row">
          <input
            className="oz-find-input"
            aria-label="Replace with"
            placeholder="Replace with"
            value={replacement}
            onChange={(event) => setReplacement(event.target.value)}
            onKeyDown={(event) => {
              if (event.key === 'Enter') {
                event.preventDefault();
                onReplace();
              }
            }}
          />
          <button
            type="button"
            className="oz-button"
            disabled={matches.length === 0}
            onClick={onReplace}
          >
            Replace
          </button>
          <button
            type="button"
            className="oz-button"
            disabled={matches.length === 0}
            onClick={onReplaceAll}
          >
            Replace all
          </button>
        </div>
      ) : null}
    </div>
  );
}

export function TableDialog({
  onClose,
  onInsert,
}: {
  onClose: () => void;
  onInsert: (rows: number, columns: number) => void;
}) {
  const [rows, setRows] = useState(3);
  const [columns, setColumns] = useState(3);
  const rowsId = useId();
  const columnsId = useId();
  const valid = rows >= 1 && rows <= 500 && columns >= 1 && columns <= 63;
  return (
    <Dialog
      title="Insert table"
      onClose={onClose}
      footer={
        <>
          <button type="button" className="oz-button" onClick={onClose}>
            Cancel
          </button>
          <button
            type="button"
            className="oz-button oz-button-primary"
            disabled={!valid}
            onClick={() => onInsert(rows, columns)}
          >
            Insert
          </button>
        </>
      }
    >
      <div className="oz-form-grid">
        <label htmlFor={columnsId}>Columns</label>
        <input
          id={columnsId}
          type="number"
          min={1}
          max={63}
          value={columns}
          onChange={(event) => setColumns(Number(event.target.value))}
        />
        <label htmlFor={rowsId}>Rows</label>
        <input
          id={rowsId}
          type="number"
          min={1}
          max={500}
          value={rows}
          onChange={(event) => setRows(Number(event.target.value))}
        />
      </div>
    </Dialog>
  );
}

/** Adds a scheme to an address typed without one. */
export function normaliseUrl(text: string): string | null {
  const trimmed = text.trim();
  if (!trimmed || /\s/.test(trimmed)) return null;
  if (/^(https?:\/\/|mailto:)/i.test(trimmed)) return trimmed;
  if (/^[^@/]+@[^@/]+\.[^@/]+$/.test(trimmed)) return `mailto:${trimmed}`;
  if (/^[a-z][a-z0-9+.-]*:/i.test(trimmed)) return null;
  return `https://${trimmed}`;
}

export function LinkDialog({
  initial,
  onClose,
  onApply,
}: {
  initial: string;
  onClose: () => void;
  onApply: (url: string) => void;
}) {
  const [text, setText] = useState(initial);
  const id = useId();
  const url = normaliseUrl(text);
  return (
    <Dialog
      title={initial ? 'Edit link' : 'Insert link'}
      onClose={onClose}
      footer={
        <>
          <button type="button" className="oz-button" onClick={onClose}>
            Cancel
          </button>
          <button
            type="button"
            className="oz-button oz-button-primary"
            disabled={!url}
            onClick={() => url && onApply(url)}
          >
            {initial ? 'Update' : 'Insert'}
          </button>
        </>
      }
    >
      <div className="oz-form-grid">
        <label htmlFor={id}>Address</label>
        <input
          id={id}
          type="url"
          placeholder="https://example.com"
          value={text}
          autoFocus
          onChange={(event) => setText(event.target.value)}
          onKeyDown={(event) => {
            if (event.key === 'Enter' && url) {
              event.preventDefault();
              onApply(url);
            }
          }}
        />
      </div>
      <p className="oz-dialog-note">Web addresses and email addresses are supported.</p>
    </Dialog>
  );
}
