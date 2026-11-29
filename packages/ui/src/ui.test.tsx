import { fireEvent, render, screen } from '@testing-library/react';
import { Save } from 'lucide-react';
import { describe, expect, it, vi } from 'vitest';
import { Dialog, Ribbon, clampZoom, visibleTabs, type RibbonTab } from './index';

const command = (id: string, run = () => {}) => ({ id, label: id, icon: Save, run });

describe('ribbon', () => {
  const tabs: RibbonTab[] = [
    {
      id: 'home',
      label: 'Home',
      groups: [{ id: 'file', label: 'File', commands: [command('Save')] }],
    },
    { id: 'insert', label: 'Insert', groups: [{ id: 'tables', label: 'Tables', commands: [] }] },
    {
      id: 'view',
      label: 'View',
      groups: [
        { id: 'zoom', label: 'Zoom', commands: [command('Zoom in')] },
        { id: 'show', label: 'Show', commands: [] },
      ],
    },
  ];

  it('hides tabs and groups that have no working commands', () => {
    const shown = visibleTabs(tabs);
    expect(shown.map((tab) => tab.id)).toEqual(['home', 'view']);
    expect(shown[1]?.groups.map((group) => group.id)).toEqual(['zoom']);
  });

  it('renders no disabled buttons, and runs a command when clicked', () => {
    const run = vi.fn();
    const withRun: RibbonTab[] = [
      {
        id: 'home',
        label: 'Home',
        groups: [{ id: 'file', label: 'File', commands: [command('Save', run)] }],
      },
    ];
    render(
      <Ribbon tabs={withRun} activeTabId="home" onSelectTab={() => {}} onOpenFile={() => {}} />,
    );
    for (const button of screen.getAllByRole('button')) {
      expect((button as HTMLButtonElement).disabled).toBe(false);
    }
    fireEvent.click(screen.getByRole('button', { name: 'Save' }));
    expect(run).toHaveBeenCalledOnce();
  });

  it('moves between tabs with the arrow keys', () => {
    const onSelectTab = vi.fn();
    render(
      <Ribbon tabs={tabs} activeTabId="home" onSelectTab={onSelectTab} onOpenFile={() => {}} />,
    );
    expect(screen.queryByRole('tab', { name: 'Insert' })).toBeNull();
    fireEvent.keyDown(screen.getByRole('tab', { name: 'Home' }), { key: 'ArrowRight' });
    expect(onSelectTab).toHaveBeenCalledWith('view');
  });
});

describe('dialog', () => {
  it('takes focus, closes on Escape and gives focus back', () => {
    const onClose = vi.fn();
    render(<button type="button">Opener</button>);
    const opener = screen.getByRole('button', { name: 'Opener' });
    opener.focus();
    const view = render(
      <Dialog title="Settings" onClose={onClose}>
        <button type="button">Inside</button>
      </Dialog>,
    );
    const dialog = screen.getByRole('dialog', { name: 'Settings' });
    expect(document.activeElement).toBe(dialog);
    fireEvent.keyDown(dialog, { key: 'Escape' });
    expect(onClose).toHaveBeenCalledOnce();
    view.unmount();
    expect(document.activeElement).toBe(opener);
  });
});

describe('zoom', () => {
  it('stays within range and on whole steps', () => {
    expect(clampZoom(104)).toBe(100);
    expect(clampZoom(10)).toBe(50);
    expect(clampZoom(999)).toBe(200);
  });
});
