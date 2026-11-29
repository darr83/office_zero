import { APP_FORMATS, type AppKind, type FileInfo } from '@office-zero/engine-client';
import { samePath } from '@office-zero/shared-services';
import type { WriterController } from '@office-zero/writer';

/** A document open in this window. */
export interface OpenDocument {
  id: string;
  kind: AppKind;
  /** The file name, or a working title such as "Document 1" until it is saved. */
  title: string;
  /** The file on disk, or `null` for a document that has never been saved. */
  file: FileInfo | null;
  /**
   * True for a document created blank in this window. Its content is known to
   * be empty, so it keeps showing as a blank page, sheet or slide after saving.
   */
  blank: boolean;
  zoom: number;
  /** The editor behind a Writer document. */
  writer: WriterController | null;
}

export interface NoticeItem {
  id: string;
  tone: 'info' | 'warning' | 'danger';
  text: string;
}

export interface ShellState {
  documents: OpenDocument[];
  /** The document on screen, or `null` for the home screen. */
  activeId: string | null;
  notices: NoticeItem[];
  /** How many blank documents of each kind have been created, for their titles. */
  created: Record<AppKind, number>;
  nextId: number;
}

export const INITIAL_STATE: ShellState = {
  documents: [],
  activeId: null,
  notices: [],
  created: { writer: 0, sheets: 0, slides: 0 },
  nextId: 1,
};

export type ShellAction =
  | { type: 'new'; kind: AppKind; title?: string; writer?: WriterController }
  | { type: 'opened'; file: FileInfo; writer?: WriterController }
  | { type: 'saved'; id: string; file: FileInfo }
  | { type: 'close'; id: string }
  | { type: 'activate'; id: string | null }
  | { type: 'zoom'; id: string; zoom: number }
  | { type: 'notify'; tone: NoticeItem['tone']; text: string }
  | { type: 'dismiss'; id: string };

const NOUN_TITLES: Record<AppKind, string> = {
  writer: 'Document',
  sheets: 'Spreadsheet',
  slides: 'Presentation',
};

/** At most this many notices are kept; older ones drop off. */
const MAX_NOTICES = 4;

export function shellReducer(state: ShellState, action: ShellAction): ShellState {
  switch (action.type) {
    case 'new': {
      const count = state.created[action.kind] + 1;
      const id = `doc-${state.nextId}`;
      const document: OpenDocument = {
        id,
        kind: action.kind,
        title: action.title ?? `${NOUN_TITLES[action.kind]} ${count}`,
        file: null,
        blank: true,
        zoom: 100,
        writer: action.writer ?? null,
      };
      return {
        ...state,
        documents: [...state.documents, document],
        activeId: id,
        created: { ...state.created, [action.kind]: count },
        nextId: state.nextId + 1,
      };
    }
    case 'opened': {
      const existing = state.documents.find(
        (document) => document.file && samePath(document.file.path, action.file.path),
      );
      if (existing) return { ...state, activeId: existing.id };
      const id = `doc-${state.nextId}`;
      const document: OpenDocument = {
        id,
        kind: action.file.info.kind,
        title: action.file.name,
        file: action.file,
        blank: false,
        zoom: 100,
        writer: action.writer ?? null,
      };
      return {
        ...state,
        documents: [...state.documents, document],
        activeId: id,
        nextId: state.nextId + 1,
      };
    }
    case 'saved':
      return {
        ...state,
        documents: state.documents.map((document) =>
          document.id === action.id
            ? {
                ...document,
                file: action.file,
                title: action.file.name,
                kind: action.file.info.kind,
              }
            : document,
        ),
      };
    case 'close':
      return {
        ...state,
        documents: state.documents.filter((document) => document.id !== action.id),
        activeId: state.activeId === action.id ? null : state.activeId,
      };
    case 'activate':
      if (action.id !== null && !state.documents.some((document) => document.id === action.id)) {
        return state;
      }
      return { ...state, activeId: action.id };
    case 'zoom':
      return {
        ...state,
        documents: state.documents.map((document) =>
          document.id === action.id ? { ...document, zoom: action.zoom } : document,
        ),
      };
    case 'notify': {
      const notice: NoticeItem = {
        id: `notice-${state.nextId}`,
        tone: action.tone,
        text: action.text,
      };
      return {
        ...state,
        notices: [...state.notices, notice].slice(-MAX_NOTICES),
        nextId: state.nextId + 1,
      };
    }
    case 'dismiss':
      return { ...state, notices: state.notices.filter((notice) => notice.id !== action.id) };
  }
}

/** The file name to suggest when a document is saved. */
export function suggestedFileName(document: OpenDocument): string {
  if (document.file) return document.file.name;
  return `${document.title}.${APP_FORMATS[document.kind].extension}`;
}

/** The window title for the document on screen. */
export function windowTitle(document: OpenDocument | undefined): string {
  if (!document) return 'Office Zero';
  return `${document.title} - Office Zero ${APP_FORMATS[document.kind].appName}`;
}
