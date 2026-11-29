/**
 * The Writer document model, as the Rust core sends and receives it.
 *
 * It mirrors `crates/ooxml/src/word/model.rs`. Properties live in generic
 * element trees (`El`) so anything the editor does not understand travels
 * through an edit untouched.
 */

import type { FileInfo } from './types';

export type Attrs = [string, string][];

/** An element made only of attributes and child elements, such as `w:jc`. */
export interface El {
  n: string;
  a?: Attrs;
  c?: El[];
}

export interface Paragraph {
  t: 'p';
  src?: number;
  attrs?: Attrs;
  ppr?: El[];
  content?: Inline[];
}

export interface Cell {
  attrs?: Attrs;
  tcpr?: El[];
  colspan: number;
  rowspan: number;
  blocks: Block[];
}

export interface Row {
  attrs?: Attrs;
  trpr?: El[];
  tblprEx?: El[];
  cells: Cell[];
}

export interface Table {
  t: 'table';
  src?: number;
  attrs?: Attrs;
  tblpr?: El[];
  /** Column widths in twentieths of a point. */
  grid: number[];
  rows: Row[];
}

export interface SdtBlock {
  t: 'sdt';
  src?: number;
  head: string;
  tail: string;
  blocks: Block[];
}

export interface OpaqueBlock {
  t: 'opaque';
  src?: number;
  xml: string;
  text?: string;
  kind: string;
}

export interface VerbatimBlock {
  t: 'verbatim';
  src: number;
}

export type Block = Paragraph | Table | SdtBlock | OpaqueBlock | VerbatimBlock;

export interface TextInline {
  t: 'text';
  text: string;
  rpr?: El[];
  ra?: Attrs;
}

export interface BreakInline {
  t: 'break';
  br?: Attrs;
  rpr?: El[];
  ra?: Attrs;
}

export interface ImageInline {
  t: 'image';
  rid?: string;
  media?: string;
  part?: string;
  /** Size in EMU (914,400 per inch). */
  cx: number;
  cy: number;
  xml?: string;
  descr?: string;
  anchor?: boolean;
  rpr?: El[];
  ra?: Attrs;
}

export interface LinkInline {
  t: 'link';
  attrs?: Attrs;
  url?: string;
  content: Inline[];
}

export interface OpaqueInline {
  t: 'opaque';
  xml: string;
  text?: string;
  kind: string;
  instr?: string;
  cx?: number;
  cy?: number;
}

export type Inline = TextInline | BreakInline | ImageInline | LinkInline | OpaqueInline;

export interface Style {
  id: string;
  name: string;
  kind: 'paragraph' | 'character' | 'table' | 'numbering' | string;
  basedOn?: string;
  next?: string;
  isDefault?: boolean;
  quick?: boolean;
  hidden?: boolean;
  priority?: number;
  ppr?: El[];
  rpr?: El[];
  tblpr?: El[];
  tcpr?: El[];
  /** False for a built-in style that is added to the file when first used. */
  inFile?: boolean;
}

export interface Styles {
  defaultPpr: El[];
  defaultRpr: El[];
  styles: Style[];
}

export interface Level {
  ilvl: number;
  start: number;
  fmt: string;
  text: string;
  jc?: string;
  ppr?: El[];
  rpr?: El[];
}

export interface Numbering {
  abstracts: { id: number; levels: Level[] }[];
  nums: {
    id: number;
    abstractId: number;
    overrides?: { ilvl: number; start?: number; level?: Level }[];
  }[];
}

export interface SubDocument {
  rid: string;
  part: string;
  blocks: Block[];
}

/** Things in a file that are kept but not shown, or not editable. */
export type WordFeature =
  | 'tracked-changes'
  | 'comments'
  | 'footnotes'
  | 'content-controls'
  | 'equations'
  | 'shapes'
  | 'charts'
  | 'floating-pictures'
  | 'columns'
  | 'macros'
  | 'text-boxes'
  | 'embedded-objects';

export interface WordDocument {
  body: Block[];
  /** Children of the final `w:sectPr`: the last section's page setup. */
  section: El[];
  styles: Styles;
  numbering: Numbering;
  headers: SubDocument[];
  footers: SubDocument[];
  majorFont: string | null;
  minorFont: string | null;
  /** Default tab interval in twentieths of a point. */
  defaultTab: number;
  evenAndOddHeaders: boolean;
  features: WordFeature[];
}

export interface NewList {
  /** The negative `w:numId` used in the editor. */
  placeholder: number;
  kind: 'bullet' | 'decimal';
}

export interface SaveRequest {
  body: Block[];
  section: El[];
  newLists: NewList[];
}

/** A picture added to a document but not yet saved into it. */
export interface AddedImage {
  key: string;
  contentType: string;
  width: number;
  height: number;
}

/** What the editor draws for PDF export: positioned items in CSS pixels. */
export type DisplayItem =
  | { k: 'text'; x: number; y: number; s: number; f: number; c: string; t: string; top?: number }
  | { k: 'rect'; x: number; y: number; w: number; h: number; c: string }
  | {
      k: 'line';
      x1: number;
      y1: number;
      x2: number;
      y2: number;
      w: number;
      c: string;
      dash?: boolean;
    }
  | { k: 'image'; x: number; y: number; w: number; h: number; src: string }
  | { k: 'link'; x: number; y: number; w: number; h: number; url: string };

export interface DisplayFont {
  families: string[];
  weight: number;
  italic: boolean;
  /** The CSS font-family value, for printing. */
  css?: string;
}

export interface DisplayList {
  title?: string;
  fonts: DisplayFont[];
  pages: { width: number; height: number; items: DisplayItem[] }[];
}

export interface OpenedWriter {
  handle: number;
  /** The file, or null for a new document that was never saved. */
  file: FileInfo | null;
  document: WordDocument;
}

/** Editing Word documents. */
export interface WriterEngine {
  open(path: string): Promise<OpenedWriter>;
  create(): Promise<OpenedWriter>;
  close(handle: number): Promise<void>;
  /** The bytes of a picture: a part such as `word/media/image1.png`, or an added picture's key. */
  media(handle: number, name: string): Promise<Uint8Array>;
  addImageFile(handle: number, path: string): Promise<AddedImage>;
  addImageData(handle: number, bytes: Uint8Array): Promise<AddedImage>;
  save(handle: number, request: SaveRequest, path: string): Promise<FileInfo>;
  /** Present only where PDF export is available. */
  exportPdf?: (handle: number, list: DisplayList, path: string) => Promise<void>;
}
