import type { LucideIcon } from 'lucide-react';

/** One thing the user can do, shown as a ribbon button. */
export interface RibbonCommand {
  id: string;
  label: string;
  icon: LucideIcon;
  run: () => void;
  /** For toggles: whether the command is currently on. */
  pressed?: boolean;
  /** Large buttons show their label underneath; small ones show it as a tooltip. */
  size?: 'large' | 'small';
}

export interface RibbonGroup {
  id: string;
  label: string;
  commands: RibbonCommand[];
}

export interface RibbonTab {
  id: string;
  label: string;
  groups: RibbonGroup[];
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
    .map((tab) => ({ ...tab, groups: tab.groups.filter((group) => group.commands.length > 0) }))
    .filter((tab) => tab.groups.length > 0);
}
