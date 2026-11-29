/**
 * One Writer document while it is open: the core's handle, the editor state,
 * and everything needed to save it again.
 *
 * The controller outlives the editor view, so a document keeps its text,
 * undo history and selection while the home screen is showing.
 */
import type {
  FileInfo,
  NewList,
  SaveRequest,
  WordDocument,
  WriterEngine,
  El,
} from '@office-zero/engine-client';
import { baseKeymap, chainCommands, splitBlockKeepMarks } from 'prosemirror-commands';
import { dropCursor } from 'prosemirror-dropcursor';
import { gapCursor } from 'prosemirror-gapcursor';
import { history, redo, undo } from 'prosemirror-history';
import { keymap } from 'prosemirror-keymap';
import type { Node } from 'prosemirror-model';
import { EditorState, type Command, type Transaction } from 'prosemirror-state';
import { columnResizing, goToNextCell, tableEditing } from 'prosemirror-tables';
import { EditorView } from 'prosemirror-view';
import { fromEditor, toEditor, type Originals } from './model/convert';
import { NumberingTable, type ListKind } from './model/numbering';
import { child, setChild, val } from './model/props';
import {
  endEmptyListItem,
  insertLineBreak,
  insertPageBreak,
  insertTab,
  listLevel,
  removeListAtStart,
  setAlignment,
  toggleRunProp,
  toggleUnderline,
} from './editor/commands';
import { documentStyleSheet, StyleTable } from './editor/css';
import { findPlugin } from './editor/find';
import { ImageView } from './editor/image-view';
import { WordTableView } from './editor/table-view';
import { initialLayout, layoutPlugin, type Layout } from './editor/layout';
import { paragraphsKey, paragraphsPlugin, type DocumentContext } from './editor/paragraphs';
import { schema } from './editor/schema';

let nextScope = 1;

const MEDIA_TYPES: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
};

/** Enter as Word does it: the new paragraph keeps the formatting, or takes the style's "next" style. */
function splitParagraph(context: () => DocumentContext): Command {
  return (state, dispatch) => {
    const { $from, $to } = state.selection;
    const paragraph = $from.parent;
    if (paragraph.type !== schema.nodes.paragraph || !$from.sameParent($to)) {
      return splitBlockKeepMarks(state, dispatch);
    }
    if (!dispatch) return true;
    const atEnd = $to.parentOffset === paragraph.content.size;
    const ppr = paragraph.attrs.ppr as El[];
    let nextPpr = setChild(ppr, 'w:sectPr', null);
    if (atEnd) {
      const styleId = val(ppr, 'w:pStyle') ?? context().styles.defaultParagraph;
      const next = styleId ? context().styles.byId.get(styleId)?.next : undefined;
      if (next && next !== styleId) {
        nextPpr = setChild(
          nextPpr,
          'w:pStyle',
          next === context().styles.defaultParagraph
            ? null
            : { n: 'w:pStyle', a: [['w:val', next]] },
        );
      }
    }
    // The section break, if any, stays at the end: with the second half.
    const firstPpr = setChild(ppr, 'w:sectPr', null);
    const sectPr = child(ppr, 'w:sectPr');
    const secondPpr = sectPr ? setChild(nextPpr, 'w:sectPr', sectPr) : nextPpr;
    const marks = state.storedMarks ?? ($to.parentOffset ? $from.marks() : null);
    const tr = state.tr.deleteSelection();
    const pos = tr.selection.from;
    tr.split(pos, 1, [
      { type: schema.nodes.paragraph, attrs: { src: null, attrs: [], ppr: secondPpr } },
    ]);
    tr.setNodeMarkup(tr.mapping.map($from.before(), -1), undefined, {
      ...paragraph.attrs,
      ppr: firstPpr,
    });
    if (marks) tr.ensureMarks(marks);
    dispatch(tr.scrollIntoView());
    return true;
  };
}

export type ControllerListener = () => void;

export class WriterController {
  readonly scope = `d${nextScope++}`;
  readonly context: DocumentContext;
  private readonly originals: Originals;
  private state: EditorState;
  private savedDoc: Node;
  private view: EditorView | null = null;
  private readonly listeners = new Set<ControllerListener>();
  private readonly mediaUrls = new Map<string, Promise<string | null>>();
  private readonly newLists: NewList[] = [];
  private nextPlaceholder = -1;
  private styleElement: HTMLStyleElement | null = null;
  private zoomScale = 1;
  layout: Layout;
  version = 0;

  private constructor(
    private readonly engine: WriterEngine,
    readonly handle: number,
    public file: FileInfo | null,
    readonly document: WordDocument,
  ) {
    const { doc, originals } = toEditor(document);
    this.originals = originals;
    this.context = {
      styles: new StyleTable(document),
      numbering: new NumberingTable(document.numbering),
      defaultTab: (document.defaultTab || 720) / 15,
    };
    this.layout = initialLayout(doc);
    this.state = EditorState.create({ doc, plugins: this.plugins() });
    this.savedDoc = doc;
  }

  static async open(engine: WriterEngine, path: string): Promise<WriterController> {
    const opened = await engine.open(path);
    return new WriterController(engine, opened.handle, opened.file, opened.document);
  }

  static async create(engine: WriterEngine): Promise<WriterController> {
    const opened = await engine.create();
    return new WriterController(engine, opened.handle, null, opened.document);
  }

  private plugins() {
    const context = () => this.context;
    const run =
      (command: (c: DocumentContext) => Command): Command =>
      (state, dispatch, view) =>
        command(this.context)(state, dispatch, view);
    return [
      paragraphsPlugin(context),
      layoutPlugin({
        context,
        onLayout: (layout) => {
          this.layout = layout;
          this.notify();
        },
      }),
      findPlugin(),
      columnResizing({ cellMinWidth: 24, View: WordTableView }),
      tableEditing(),
      history(),
      keymap({
        'Mod-z': undo,
        'Mod-y': redo,
        'Shift-Mod-z': redo,
        'Mod-b': run((c) => toggleRunProp('w:b', c)),
        'Mod-i': run((c) => toggleRunProp('w:i', c)),
        'Mod-u': run((c) => toggleUnderline(c)),
        'Mod-e': setAlignment('center'),
        'Mod-l': setAlignment('left'),
        'Mod-r': setAlignment('right'),
        'Mod-j': setAlignment('both'),
        Enter: chainCommands(endEmptyListItem(), splitParagraph(context)),
        'Shift-Enter': insertLineBreak(),
        'Mod-Enter': insertPageBreak(),
        Backspace: removeListAtStart(),
        Tab: chainCommands(goToNextCell(1), listLevel(1), insertTab()),
        'Shift-Tab': chainCommands(goToNextCell(-1), listLevel(-1)),
      }),
      keymap({ ...baseKeymap, 'Mod-[': () => false }),
      dropCursor({ color: '#2563eb' }),
      gapCursor(),
    ];
  }

  /** The editor state, current even while no view is showing. */
  get editorState(): EditorState {
    return this.view?.state ?? this.state;
  }

  get editorView(): EditorView | null {
    return this.view;
  }

  /** True when the document has changes that are not saved. */
  get dirty(): boolean {
    return !this.editorState.doc.eq(this.savedDoc);
  }

  subscribe(listener: ControllerListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private notify() {
    this.version += 1;
    for (const listener of this.listeners) listener();
  }

  /** Shows the document in `mount`. */
  attach(mount: HTMLElement): EditorView {
    this.detach();
    this.installStyles();
    const view = new EditorView(mount, {
      state: this.state,
      attributes: {
        class: 'oz-doc oz-writer-text',
        'data-oz-doc': this.scope,
        spellcheck: 'true',
        'aria-label': 'Document text',
        role: 'textbox',
        'aria-multiline': 'true',
      },
      nodeViews: {
        image: (node, nodeView, getPos) =>
          new ImageView(
            node,
            nodeView,
            getPos,
            (name) => this.mediaUrl(name),
            () => this.zoomScale,
          ),
      },
      dispatchTransaction: (tr: Transaction) => {
        const next = view.state.apply(tr);
        view.updateState(next);
        this.state = next;
        if (tr.docChanged || tr.selectionSet || tr.storedMarksSet) this.notify();
      },
      handlePaste: (_view, event) => this.pastePicture(event),
      handleDrop: (_view, event) => this.dropPicture(event as DragEvent),
    });
    this.view = view;
    this.notify();
    return view;
  }

  detach(): void {
    if (!this.view) return;
    this.state = this.view.state;
    this.view.destroy();
    this.view = null;
  }

  setZoom(scale: number): void {
    this.zoomScale = scale;
  }

  focus(): void {
    this.view?.focus();
  }

  /** Runs a command on the document and puts the focus back in it. */
  run(command: Command): boolean {
    const view = this.view;
    if (!view) return false;
    const done = command(view.state, view.dispatch, view);
    view.focus();
    return done;
  }

  dispatch(tr: Transaction): void {
    this.view?.dispatch(tr);
  }

  /** A new list's placeholder number; the core gives it a real one on save. */
  newList(kind: ListKind): number {
    const placeholder = this.nextPlaceholder;
    this.nextPlaceholder -= 1;
    this.newLists.push({ placeholder, kind });
    this.context.numbering.addNewList(placeholder, kind);
    return placeholder;
  }

  /** Re-applies list markers, for example after a new list was made. */
  refreshParagraphs(): void {
    this.view?.dispatch(
      this.view.state.tr.setMeta(paragraphsKey, true).setMeta('addToHistory', false),
    );
  }

  private installStyles() {
    if (this.styleElement?.isConnected) return;
    const element = document.createElement('style');
    element.dataset.ozDoc = this.scope;
    element.textContent = documentStyleSheet(this.document, this.scope);
    document.head.append(element);
    this.styleElement = element;
  }

  /** A URL for a picture in the document, made once and reused. */
  mediaUrl(name: string): Promise<string | null> {
    let url = this.mediaUrls.get(name);
    if (!url) {
      const extension = name.split('.').pop()?.toLowerCase() ?? '';
      url = this.engine
        .media(this.handle, name)
        .then((bytes) => {
          const type = MEDIA_TYPES[extension];
          const copy = new Uint8Array(bytes);
          return URL.createObjectURL(new Blob([copy], type ? { type } : {}));
        })
        .catch(() => null);
      this.mediaUrls.set(name, url);
    }
    return url;
  }

  async addImageFile(path: string) {
    return this.engine.addImageFile(this.handle, path);
  }

  async addImageData(bytes: Uint8Array) {
    return this.engine.addImageData(this.handle, bytes);
  }

  /** What to hand the core to save the document as it is now. */
  saveRequest(): SaveRequest {
    const doc = this.editorState.doc;
    return {
      body: fromEditor(doc, this.originals),
      section: doc.attrs.section as El[],
      newLists: [...this.newLists],
    };
  }

  async save(path: string): Promise<FileInfo> {
    const doc = this.editorState.doc;
    const file = await this.engine.save(this.handle, this.saveRequest(), path);
    this.savedDoc = doc;
    this.file = file;
    this.notify();
    return file;
  }

  async exportPdf(
    list: Parameters<NonNullable<WriterEngine['exportPdf']>>[1],
    path: string,
  ): Promise<void> {
    if (!this.engine.exportPdf) throw new Error('PDF export is not available here.');
    await this.engine.exportPdf(this.handle, list, path);
  }

  get canExportPdf(): boolean {
    return typeof this.engine.exportPdf === 'function';
  }

  /** Pictures pasted from another program are added to the document. */
  private pastePicture(event: ClipboardEvent): boolean {
    const files = [...(event.clipboardData?.files ?? [])].filter((file) =>
      file.type.startsWith('image/'),
    );
    if (files.length === 0) return false;
    event.preventDefault();
    void this.insertPictureFiles(files);
    return true;
  }

  private dropPicture(event: DragEvent): boolean {
    const files = [...(event.dataTransfer?.files ?? [])].filter((file) =>
      file.type.startsWith('image/'),
    );
    if (files.length === 0) return false;
    event.preventDefault();
    void this.insertPictureFiles(files);
    return true;
  }

  /** Called with errors from pasted or dropped pictures, to show the user. */
  onError: (error: unknown) => void = () => {};

  /** Called to insert an added picture; set by the editor component, which knows the column width. */
  onPictureAdded: (image: { key: string; width: number; height: number }, descr: string) => void =
    () => {};

  private async insertPictureFiles(files: File[]) {
    for (const file of files) {
      try {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const added = await this.addImageData(bytes);
        this.onPictureAdded(added, file.name.replace(/\.[^.]+$/, ''));
      } catch (error) {
        this.onError(error);
      }
    }
  }

  async close(): Promise<void> {
    this.detach();
    this.styleElement?.remove();
    for (const url of this.mediaUrls.values()) {
      void url.then((value) => value && URL.revokeObjectURL(value));
    }
    this.listeners.clear();
    await this.engine.close(this.handle).catch(() => {});
  }
}
