import { useId, type KeyboardEvent } from 'react';
import { visibleTabs, type RibbonCommand, type RibbonTab } from './ribbon-model';

export interface RibbonProps {
  tabs: readonly RibbonTab[];
  activeTabId: string;
  onSelectTab: (id: string) => void;
  /** Opens the File menu. */
  onOpenFile: () => void;
}

function CommandButton({ command }: { command: RibbonCommand }) {
  const Icon = command.icon;
  const large = command.size === 'large';
  return (
    <button
      type="button"
      className={large ? 'oz-ribbon-button oz-ribbon-button-large' : 'oz-ribbon-button'}
      aria-pressed={command.pressed}
      aria-label={large ? undefined : command.label}
      title={large ? undefined : command.label}
      onClick={command.run}
    >
      <Icon size={large ? 22 : 17} strokeWidth={1.8} aria-hidden="true" />
      {large ? <span>{command.label}</span> : null}
    </button>
  );
}

/** The tab row and the toolbar under it. Shows only tabs that have working commands. */
export function Ribbon({ tabs, activeTabId, onSelectTab, onOpenFile }: RibbonProps) {
  const shown = visibleTabs(tabs);
  const active = shown.find((tab) => tab.id === activeTabId) ?? shown[0];
  const baseId = useId();

  const onTabKeyDown = (event: KeyboardEvent<HTMLButtonElement>, index: number) => {
    const step = event.key === 'ArrowRight' ? 1 : event.key === 'ArrowLeft' ? -1 : 0;
    if (step === 0) return;
    event.preventDefault();
    const next = shown[(index + step + shown.length) % shown.length];
    if (!next) return;
    onSelectTab(next.id);
    document.getElementById(`${baseId}-tab-${next.id}`)?.focus();
  };

  return (
    <div className="oz-ribbon">
      <div className="oz-ribbon-tabs">
        <button type="button" className="oz-ribbon-file" onClick={onOpenFile}>
          File
        </button>
        <div role="tablist" aria-label="Ribbon tabs" className="oz-ribbon-tablist">
          {shown.map((tab, index) => (
            <button
              key={tab.id}
              id={`${baseId}-tab-${tab.id}`}
              type="button"
              role="tab"
              aria-selected={tab.id === active?.id}
              aria-controls={`${baseId}-panel`}
              tabIndex={tab.id === active?.id ? 0 : -1}
              className="oz-ribbon-tab"
              onClick={() => onSelectTab(tab.id)}
              onKeyDown={(event) => onTabKeyDown(event, index)}
            >
              {tab.label}
            </button>
          ))}
        </div>
      </div>
      {active ? (
        <div
          id={`${baseId}-panel`}
          role="tabpanel"
          aria-labelledby={`${baseId}-tab-${active.id}`}
          className="oz-ribbon-panel"
        >
          {active.groups.map((group) => (
            <div key={group.id} role="group" aria-label={group.label} className="oz-ribbon-group">
              <div className="oz-ribbon-group-commands">
                {group.commands.map((command) => (
                  <CommandButton key={command.id} command={command} />
                ))}
              </div>
              <div className="oz-ribbon-group-label" aria-hidden="true">
                {group.label}
              </div>
            </div>
          ))}
        </div>
      ) : null}
    </div>
  );
}
