/** How pictures show in the editor, with a handle to resize them. */
import type { Node } from 'prosemirror-model';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView, NodeView } from 'prosemirror-view';
import { emuToPx, pxToEmu } from '../model/props';

/** Turns a picture's part name or added-picture key into a URL the page can show. */
export type MediaSource = (name: string) => Promise<string | null>;

export function mediaName(node: Node): string | null {
  return (node.attrs.media as string | null) ?? (node.attrs.part as string | null);
}

export class ImageView implements NodeView {
  dom: HTMLElement;
  private readonly img: HTMLImageElement;
  private readonly handle: HTMLElement;
  private node: Node;

  constructor(
    node: Node,
    private readonly view: EditorView,
    private readonly getPos: () => number | undefined,
    private readonly source: MediaSource,
    private readonly scale: () => number,
  ) {
    this.node = node;
    this.dom = document.createElement('span');
    this.dom.className = 'oz-image';
    this.img = document.createElement('img');
    this.img.draggable = false;
    this.handle = document.createElement('span');
    this.handle.className = 'oz-image-handle';
    this.handle.setAttribute('aria-hidden', 'true');
    this.dom.append(this.img, this.handle);
    this.handle.addEventListener('pointerdown', (event) => this.startResize(event));
    this.render(node);
  }

  private render(node: Node) {
    const width = emuToPx(node.attrs.cx as number);
    const height = emuToPx(node.attrs.cy as number);
    this.img.style.width = `${width}px`;
    this.img.style.height = `${height}px`;
    this.img.alt = (node.attrs.descr as string) || 'Picture';
    this.dom.title = node.attrs.anchor ? 'A floating picture, shown in line with the text' : '';
    const name = mediaName(node);
    if (name) this.img.dataset.ozMedia = name;
    this.img.onerror = () => this.dom.classList.add('oz-image-missing');
    if (name) {
      const wanted = name;
      void this.source(name).then((url) => {
        if (mediaName(this.node) !== wanted) return;
        if (url) this.img.src = url;
        else this.dom.classList.add('oz-image-missing');
      });
    } else {
      this.dom.classList.add('oz-image-missing');
    }
  }

  update(node: Node): boolean {
    if (node.type !== this.node.type) return false;
    const changedSource = mediaName(node) !== mediaName(this.node);
    this.node = node;
    if (changedSource) this.render(node);
    else {
      this.img.style.width = `${emuToPx(node.attrs.cx as number)}px`;
      this.img.style.height = `${emuToPx(node.attrs.cy as number)}px`;
    }
    return true;
  }

  selectNode() {
    this.dom.classList.add('oz-image-selected');
  }

  deselectNode() {
    this.dom.classList.remove('oz-image-selected');
  }

  stopEvent(event: Event): boolean {
    return event.target === this.handle;
  }

  ignoreMutation(): boolean {
    return true;
  }

  private startResize(event: PointerEvent) {
    event.preventDefault();
    event.stopPropagation();
    const startX = event.clientX;
    const startWidth = emuToPx(this.node.attrs.cx as number);
    const ratio = (this.node.attrs.cy as number) / Math.max(1, this.node.attrs.cx as number);
    this.handle.setPointerCapture(event.pointerId);
    let width = startWidth;
    const move = (moveEvent: PointerEvent) => {
      width = Math.max(16, startWidth + (moveEvent.clientX - startX) / this.scale());
      this.img.style.width = `${width}px`;
      this.img.style.height = `${width * ratio}px`;
    };
    const up = () => {
      this.handle.removeEventListener('pointermove', move);
      this.handle.removeEventListener('pointerup', up);
      const pos = this.getPos();
      if (pos === undefined) return;
      const cx = pxToEmu(width);
      const tr = this.view.state.tr.setNodeMarkup(pos, undefined, {
        ...this.node.attrs,
        cx,
        cy: Math.round(cx * ratio),
      });
      tr.setSelection(NodeSelection.create(tr.doc, pos));
      this.view.dispatch(tr);
    };
    this.handle.addEventListener('pointermove', move);
    this.handle.addEventListener('pointerup', up);
  }
}
