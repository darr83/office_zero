import type { FileInfo } from '@office-zero/engine-client';
import { FileSummary, Notice } from '@office-zero/ui';
import { useState, type ReactNode } from 'react';
import { Grid } from './Grid';
import { formatCellRef, parseCellRef, type CellRef } from './geometry';

export interface SheetsWorkspaceProps {
  /** The opened file, or `null` for a new blank spreadsheet. */
  file: FileInfo | null;
  zoom: number;
  /** Buttons offered for an opened file. */
  fileActions?: ReactNode;
  /** Told which cell is selected, for the status bar. */
  onSelectionChange?: (reference: string) => void;
}

/** The box that shows the selected cell and jumps to a typed reference. */
function NameBox({ selection, onGoTo }: { selection: CellRef; onGoTo: (cell: CellRef) => void }) {
  const current = formatCellRef(selection);
  const [draft, setDraft] = useState<string | null>(null);
  const invalid = draft !== null && draft.trim() !== '' && parseCellRef(draft) === null;
  return (
    <form
      className="oz-sheets-namebox"
      onSubmit={(event) => {
        event.preventDefault();
        const target = draft === null ? null : parseCellRef(draft);
        if (target) {
          onGoTo(target);
          setDraft(null);
        }
      }}
    >
      <label htmlFor="oz-sheets-namebox">Go to cell</label>
      <input
        id="oz-sheets-namebox"
        type="text"
        value={draft ?? current}
        aria-invalid={invalid}
        aria-describedby={invalid ? 'oz-sheets-namebox-error' : undefined}
        spellCheck={false}
        autoComplete="off"
        onFocus={(event) => event.target.select()}
        onChange={(event) => setDraft(event.target.value)}
        onBlur={() => setDraft(null)}
        onKeyDown={(event) => {
          if (event.key === 'Escape') setDraft(null);
        }}
      />
      {invalid ? (
        <span id="oz-sheets-namebox-error" role="alert" className="oz-sheets-namebox-error">
          Type a cell such as C13
        </span>
      ) : null}
    </form>
  );
}

/**
 * The Sheets workspace.
 *
 * Phase 1 shows the full-size grid of a new spreadsheet, with a selection that
 * moves by mouse, keyboard and typed reference, or a summary of an opened
 * file. Cell contents and formulas arrive in Phase 3.
 */
export function SheetsWorkspace({
  file,
  zoom,
  fileActions,
  onSelectionChange,
}: SheetsWorkspaceProps) {
  const [selection, setSelection] = useState<CellRef>({ row: 0, col: 0 });

  if (file) {
    return (
      <div className="oz-sheets-summary">
        <FileSummary file={file} actions={fileActions} />
      </div>
    );
  }

  const select = (cell: CellRef) => {
    setSelection(cell);
    onSelectionChange?.(formatCellRef(cell));
  };

  return (
    <>
      <Notice>
        This is a blank sheet. Typing values and formulas arrives with the Sheets editor in a later
        phase. You can save this spreadsheet now as an .xlsx file.
      </Notice>
      <div className="oz-sheets-bar">
        <NameBox selection={selection} onGoTo={select} />
      </div>
      <Grid zoom={zoom} selection={selection} onSelect={select} />
      <div className="oz-sheets-tabs" aria-label="Sheets in this file">
        <span className="oz-sheets-tab" aria-current="true">
          Sheet1
        </span>
      </div>
    </>
  );
}
