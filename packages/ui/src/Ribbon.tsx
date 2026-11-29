import { ChevronDown } from 'lucide-react';
import { useEffect, useId, useRef, useState, type KeyboardEvent, type ReactNode } from 'react';
import {
  groupRows,
  visibleTabs,
  type RibbonColor,
  type RibbonCommand,
  type RibbonGallery,
  type RibbonItem,
  type RibbonMenu,
  type RibbonSelect,
  type RibbonTab,
} from './ribbon-model';

export interface RibbonProps {
  tabs: readonly RibbonTab[];
  activeTabId: string;
  onSelectTab: (id: string) => void;
  /** Opens the File menu. */
  onOpenFile: () => void;
}

/** Keeps the focus (and the text selection) in the document when a button is clicked. */
const keepFocus = (event: React.MouseEvent) => event.preventDefault();

function CommandButton({ command }: { command: RibbonCommand }) {
  const Icon = command.icon;
  const large = command.size === 'large';
  const labelled = large || command.showLabel;
  return (
    <button
      type="button"
      className={
        large
          ? 'oz-ribbon-button oz-ribbon-button-large'
          : command.showLabel
            ? 'oz-ribbon-button oz-ribbon-button-labelled'
            : 'oz-ribbon-button'
      }
      aria-pressed={command.pressed}
      aria-label={labelled ? undefined : command.label}
      title={large ? undefined : command.label}
      onMouseDown={keepFocus}
      onClick={command.run}
    >
      <Icon size={large ? 22 : 17} strokeWidth={1.8} aria-hidden="true" />
      {labelled ? <span>{command.label}</span> : null}
    </button>
  );
}

function SelectControl({ item }: { item: RibbonSelect }) {
  const listId = useId();
  const [draft, setDraft] = useState(item.value);
  useEffect(() => setDraft(item.value), [item.value]);
  if (item.editable) {
    const commit = () => {
      if (draft.trim() && draft !== item.value) item.onChange(draft.trim());
      else setDraft(item.value);
    };
    return (
      <>
        <input
          className="oz-ribbon-select"
          aria-label={item.label}
          title={item.label}
          list={listId}
          value={draft}
          style={{ width: item.width ?? 56 }}
          onChange={(event) => {
            setDraft(event.target.value);
            // Picking from the list applies at once.
            if (item.options.some((option) => option.value === event.target.value)) {
              item.onChange(event.target.value);
            }
          }}
          onBlur={commit}
          onKeyDown={(event) => {
            if (event.key === 'Enter') {
              event.preventDefault();
              commit();
            } else if (event.key === 'Escape') {
              setDraft(item.value);
            }
          }}
        />
        <datalist id={listId}>
          {item.options.map((option) => (
            <option key={option.value} value={option.value}>
              {option.label}
            </option>
          ))}
        </datalist>
      </>
    );
  }
  const known = item.options.some((option) => option.value === item.value);
  return (
    <select
      className="oz-ribbon-select"
      aria-label={item.label}
      title={item.label}
      value={item.value}
      style={{ width: item.width ?? 140 }}
      onChange={(event) => item.onChange(event.target.value)}
    >
      {known ? null : <option value={item.value}>{item.value}</option>}
      {item.options.map((option) => (
        <option key={option.value} value={option.value}>
          {option.label}
        </option>
      ))}
    </select>
  );
}

/** A small pop-up panel under a button that closes on Escape or a click elsewhere. */
function Popover({
  button,
  children,
  label,
}: {
  button: (props: { open: boolean; toggle: () => void }) => ReactNode;
  children: (close: () => void) => ReactNode;
  label: string;
}) {
  const [open, setOpen] = useState(false);
  const root = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!open) return;
    const onDown = (event: PointerEvent) => {
      if (!root.current?.contains(event.target as globalThis.Node)) setOpen(false);
    };
    const onKey = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') setOpen(false);
    };
    window.addEventListener('pointerdown', onDown, true);
    window.addEventListener('keydown', onKey, true);
    return () => {
      window.removeEventListener('pointerdown', onDown, true);
      window.removeEventListener('keydown', onKey, true);
    };
  }, [open]);
  return (
    <div className="oz-ribbon-popover-anchor" ref={root}>
      {button({ open, toggle: () => setOpen((value) => !value) })}
      {open ? (
        <div className="oz-ribbon-popover" role="menu" aria-label={label}>
          {children(() => setOpen(false))}
        </div>
      ) : null}
    </div>
  );
}

function ColorControl({ item }: { item: RibbonColor }) {
  const Icon = item.icon;
  return (
    <div className="oz-ribbon-split">
      <button
        type="button"
        className="oz-ribbon-button"
        aria-label={item.label}
        title={item.label}
        onMouseDown={keepFocus}
        onClick={() => item.onPick(item.current)}
      >
        <span className="oz-ribbon-color-icon">
          <Icon size={16} strokeWidth={1.8} aria-hidden="true" />
          <span
            className="oz-ribbon-color-bar"
            style={{ background: item.current ?? 'transparent' }}
          />
        </span>
      </button>
      <Popover
        label={item.label}
        button={({ open, toggle }) => (
          <button
            type="button"
            className="oz-ribbon-button oz-ribbon-arrow"
            aria-label={`${item.label} options`}
            aria-expanded={open}
            title={`${item.label} options`}
            onMouseDown={keepFocus}
            onClick={toggle}
          >
            <ChevronDown size={12} aria-hidden="true" />
          </button>
        )}
      >
        {(close) => (
          <div className="oz-ribbon-swatches">
            {item.swatches.map((swatch) => (
              <button
                key={swatch.label}
                type="button"
                role="menuitem"
                className={
                  swatch.value ? 'oz-ribbon-swatch' : 'oz-ribbon-swatch oz-ribbon-swatch-none'
                }
                style={swatch.value ? { background: swatch.value } : undefined}
                aria-label={swatch.label}
                title={swatch.label}
                onMouseDown={keepFocus}
                onClick={() => {
                  item.onPick(swatch.value);
                  close();
                }}
              >
                {swatch.value ? null : swatch.label}
              </button>
            ))}
          </div>
        )}
      </Popover>
    </div>
  );
}

function MenuControl({ item }: { item: RibbonMenu }) {
  const Icon = item.icon;
  const large = item.size === 'large';
  return (
    <Popover
      label={item.label}
      button={({ open, toggle }) => (
        <button
          type="button"
          className={
            large
              ? 'oz-ribbon-button oz-ribbon-button-large'
              : 'oz-ribbon-button oz-ribbon-button-menu'
          }
          aria-haspopup="menu"
          aria-expanded={open}
          aria-label={large ? undefined : item.label}
          title={large ? undefined : item.label}
          onMouseDown={keepFocus}
          onClick={toggle}
        >
          <Icon size={large ? 22 : 17} strokeWidth={1.8} aria-hidden="true" />
          {large ? (
            <span>
              {item.label} <ChevronDown size={11} aria-hidden="true" />
            </span>
          ) : (
            <ChevronDown size={11} aria-hidden="true" />
          )}
        </button>
      )}
    >
      {(close) => (
        <div className="oz-ribbon-menu">
          {item.items.map((entry) => (
            <button
              key={entry.id}
              type="button"
              role={entry.checked === undefined ? 'menuitem' : 'menuitemradio'}
              aria-checked={entry.checked}
              className="oz-ribbon-menu-item"
              onMouseDown={keepFocus}
              onClick={() => {
                close();
                entry.run();
              }}
            >
              {entry.label}
            </button>
          ))}
        </div>
      )}
    </Popover>
  );
}

function GalleryControl({ item }: { item: RibbonGallery }) {
  return (
    <div className="oz-ribbon-gallery" role="listbox" aria-label={item.label}>
      {item.items.map((entry) => (
        <button
          key={entry.id}
          type="button"
          role="option"
          aria-selected={entry.id === item.current}
          className="oz-ribbon-gallery-item"
          title={entry.label}
          onMouseDown={keepFocus}
          onClick={() => item.onPick(entry.id)}
        >
          <span style={entry.preview}>{entry.label}</span>
        </button>
      ))}
    </div>
  );
}

function Item({ item }: { item: RibbonItem }) {
  switch (item.kind) {
    case 'select':
      return <SelectControl item={item} />;
    case 'color':
      return <ColorControl item={item} />;
    case 'menu':
      return <MenuControl item={item} />;
    case 'gallery':
      return <GalleryControl item={item} />;
    case 'break':
      return null;
    default:
      return <CommandButton command={item} />;
  }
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
              className={
                tab.contextual ? 'oz-ribbon-tab oz-ribbon-tab-contextual' : 'oz-ribbon-tab'
              }
              onMouseDown={keepFocus}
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
          {active.groups.map((group) => {
            const rows = groupRows(group);
            return (
              <div key={group.id} role="group" aria-label={group.label} className="oz-ribbon-group">
                <div
                  className={
                    rows.length > 1
                      ? 'oz-ribbon-group-commands oz-ribbon-group-rows'
                      : 'oz-ribbon-group-commands'
                  }
                >
                  {rows.length > 1
                    ? rows.map((row, index) => (
                        <div key={index} className="oz-ribbon-row">
                          {row.map((item) => (
                            <Item key={item.id} item={item} />
                          ))}
                        </div>
                      ))
                    : rows[0]?.map((item) => <Item key={item.id} item={item} />)}
                </div>
                <div className="oz-ribbon-group-label" aria-hidden="true">
                  {group.label}
                </div>
              </div>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}
