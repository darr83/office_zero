import type { LucideIcon } from 'lucide-react';

/** One thing the user can do, shown as a ribbon button. */
export interface RibbonCommand {
  kind?: 'button';
  id: string;
  label: string;
  icon: LucideIcon;
  run: () => void;
  /** For toggles: whether the command is currently on. */
  pressed?: boolean;
  /** Large buttons show their label underneath; small ones show it as a tooltip. */
  size?: 'large' | 'small';
  /** Shows the label beside a small button's icon. */
  showLabel?: boolean;
}

export interface RibbonOption {
  value: string;
  label: string;
}

/** A drop-down list, such as the font or font size. */
export interface RibbonSelect {
  kind: 'select';
  id: string;
  label: string;
  value: string;
  options: RibbonOption[];
  onChange: (value: string) => void;
  /** Width in pixels. */
  width?: number;
  /** Lets the user type a value that is not in the list, such as a font size of 13. */
  editable?: boolean;
}

export interface RibbonSwatch {
  /** A CSS colour, or `null` for "none" or "automatic". */
  value: string | null;
  label: string;
}

/** A button that applies the last colour picked, with a palette beside it. */
export interface RibbonColor {
  kind: 'color';
  id: string;
  label: string;
  icon: LucideIcon;
  /** The colour the button applies, shown as a bar under the icon. */
  current: string | null;
  swatches: RibbonSwatch[];
  onPick: (value: string | null) => void;
}

export interface RibbonMenuItem {
  id: string;
  label: string;
  run: () => void;
  checked?: boolean;
}

/** A button that opens a short list of choices. */
export interface RibbonMenu {
  kind: 'menu';
  id: string;
  label: string;
  icon: LucideIcon;
  size?: 'large' | 'small';
  items: RibbonMenuItem[];
}

export interface RibbonGalleryItem {
  id: string;
  label: string;
  /** Inline CSS for the preview of the label, such as a heading's font and colour. */
  preview?: React.CSSProperties;
}

/** A row of choices shown as previews, such as the paragraph styles. */
export interface RibbonGallery {
  kind: 'gallery';
  id: string;
  label: string;
  items: RibbonGalleryItem[];
  current: string | null;
  onPick: (id: string) => void;
}

/** Starts a new row inside a group. */
export interface RibbonBreak {
  kind: 'break';
  id: string;
}

export type RibbonItem =
  RibbonCommand | RibbonSelect | RibbonColor | RibbonMenu | RibbonGallery | RibbonBreak;

export interface RibbonGroup {
  id: string;
  label: string;
  commands: RibbonItem[];
}

export interface RibbonTab {
  id: string;
  label: string;
  groups: RibbonGroup[];
  /** Tabs that only apply sometimes, such as Table, are marked for styling. */
  contextual?: boolean;
}

/**
 * Drops groups with no commands and tabs with no groups.
 *
 * A command that is not built yet is simply left out of its group, so this is
 * what keeps the rule that nothing on screen does nothing: an unfinished tab
 * never appears, rather than appearing empty or greyed out.
 */
export function visibleTabs(tabs: readonly RibbonTab[]): RibbonTab[] {
  return tabs
    .map((tab) => ({
      ...tab,
      groups: tab.groups.filter((group) => group.commands.some((item) => item.kind !== 'break')),
    }))
    .filter((tab) => tab.groups.length > 0);
}

/** A group's items split into rows at each break. */
export function groupRows(group: RibbonGroup): RibbonItem[][] {
  const rows: RibbonItem[][] = [[]];
  for (const item of group.commands) {
    if (item.kind === 'break') rows.push([]);
    else rows[rows.length - 1]!.push(item);
  }
  return rows.filter((row) => row.length > 0);
}
