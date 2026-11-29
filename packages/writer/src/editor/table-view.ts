/** Tables on screen: prosemirror-tables' view, with the table's Word style and properties applied. */
import type { El } from '@office-zero/engine-client';
import type { Node } from 'prosemirror-model';
import { TableView } from 'prosemirror-tables';
import { val } from '../model/props';
import { tableCss } from './css';
import { tableStyleClass } from './schema';

export class WordTableView extends TableView {
  private applied: string[] = [];

  constructor(node: Node, cellMinWidth: number) {
    super(node, cellMinWidth);
    this.apply(node);
  }

  override update(node: Node): boolean {
    if (!super.update(node)) return false;
    this.apply(node);
    return true;
  }

  private apply(node: Node) {
    const tblpr = node.attrs.tblpr as El[];
    const styleId = val(tblpr, 'w:tblStyle');
    this.table.className = styleId ? `oz-table ${tableStyleClass(styleId)}` : 'oz-table';
    for (const name of this.applied) this.table.style.removeProperty(name);
    this.applied = [];
    for (const declaration of (tableCss(tblpr) ?? '').split(';')) {
      const at = declaration.indexOf(':');
      if (at < 0) continue;
      const name = declaration.slice(0, at).trim();
      this.table.style.setProperty(name, declaration.slice(at + 1).trim());
      this.applied.push(name);
    }
  }
}
