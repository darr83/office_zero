import { createMemoryPlatform, type MemoryPlatformOptions } from '@office-zero/platform';
import {
  DEFAULT_PREFERENCES,
  loadPreferences,
  loadRecent,
  saveSession,
} from '@office-zero/shared-services';
import { BLANK_WORD_DOCUMENT } from '@office-zero/engine-client';
import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import { App } from './App';

function start(options: MemoryPlatformOptions = {}) {
  const platform = createMemoryPlatform(options);
  render(<App platform={platform} initialPreferences={DEFAULT_PREFERENCES} version="0.1.0" />);
  return platform;
}

const click = (name: string | RegExp) => fireEvent.click(screen.getByRole('button', { name }));

/** A Word file the in-memory engine can open: one paragraph of text. */
function wordFile(text: string) {
  const document = structuredClone(BLANK_WORD_DOCUMENT);
  document.body = [{ t: 'p', src: 0, content: [{ t: 'text', text }] }];
  return { kind: 'writer' as const, size: 1, modifiedMs: 0, document };
}

describe('Office Zero shell', () => {
  it('starts on the home screen with nothing that needs explaining away', async () => {
    start();
    expect(await screen.findByRole('heading', { name: 'Start something new' })).toBeTruthy();
    expect(screen.getByText('Files you open or save will appear here.')).toBeTruthy();
  });

  it('creates a blank document, saves it, and lists it as recent', async () => {
    const platform = start();
    click(/Blank document/);
    expect(await screen.findByText('Document 1')).toBeTruthy();
    expect(screen.getByText('· Not saved yet')).toBeTruthy();

    fireEvent.click(screen.getAllByRole('button', { name: 'Save' })[0] as HTMLElement);
    expect(await screen.findByText('Document 1.docx')).toBeTruthy();
    expect(screen.getByText('· Saved')).toBeTruthy();
    expect(platform.memoryFiles.has('/Documents/Document 1.docx')).toBe(true);
    await waitFor(async () => expect(await loadRecent(platform.storage)).toHaveLength(1));

    click('Go to home screen');
    const table = await screen.findByRole('table');
    expect(within(table).getByText('Document 1.docx')).toBeTruthy();
  });

  it('opens each kind of file in its own application', async () => {
    const platform = start({ pickFiles: async () => ['/docs/Budget.xlsx'] });
    platform.memoryFiles.set('/docs/Budget.xlsx', { kind: 'sheets', size: 4096, modifiedMs: 0 });
    click('Open file');
    expect(await screen.findByRole('heading', { name: 'Budget.xlsx' })).toBeTruthy();
    expect(screen.getByText('Sheets')).toBeTruthy();
    expect(screen.getByText(/has not been changed/)).toBeTruthy();
    expect(platform.titles.at(-1)).toBe('Budget.xlsx - Office Zero Sheets');
  });

  it('says plainly why a file cannot be opened', async () => {
    const platform = start();
    await screen.findByRole('heading', { name: 'Start something new' });
    act(() => platform.simulate.openPaths(['/docs/old.doc']));
    expect((await screen.findByRole('alert')).textContent).toMatch(/optional converter/);
    click('Dismiss');
    expect(screen.queryByRole('alert')).toBeNull();
  });

  it('opens files passed at launch and files dropped on the window', async () => {
    const platform = createMemoryPlatform({
      initialRequests: [{ type: 'open', path: '/docs/Deck.pptx' }],
    });
    platform.memoryFiles.set('/docs/Deck.pptx', { kind: 'slides', size: 1, modifiedMs: 0 });
    platform.memoryFiles.set('/docs/Plan.docx', wordFile('The plan'));
    render(<App platform={platform} initialPreferences={DEFAULT_PREFERENCES} version="0.1.0" />);
    expect(await screen.findByRole('heading', { name: 'Deck.pptx' })).toBeTruthy();

    act(() => platform.simulate.fileDrag({ type: 'enter' }));
    expect(screen.getByText('Drop files to open them')).toBeTruthy();
    act(() => platform.simulate.fileDrag({ type: 'drop', paths: ['/docs/Plan.docx'] }));
    expect(await screen.findByText('The plan')).toBeTruthy();
    expect(screen.getByText('Plan.docx')).toBeTruthy();
    expect(screen.queryByText('Drop files to open them')).toBeNull();
  });

  it('offers to reopen documents after a crash, and only then', async () => {
    const platform = createMemoryPlatform();
    platform.memoryFiles.set('/docs/Plan.docx', wordFile('The plan'));
    await saveSession(
      platform.storage,
      'main',
      [
        { kind: 'writer', title: 'Plan.docx', path: '/docs/Plan.docx' },
        { kind: 'sheets', title: 'Spreadsheet 1', path: null },
      ],
      1,
    );
    render(<App platform={platform} initialPreferences={DEFAULT_PREFERENCES} version="0.1.0" />);
    expect(await screen.findByText(/did not close properly/)).toBeTruthy();
    click('Reopen');
    await waitFor(() => expect(screen.queryByText(/did not close properly/)).toBeNull());
    click('Go to home screen');
    const openNow = await screen.findByRole('navigation', { name: 'Open now' });
    expect(within(openNow).getByText('Plan.docx')).toBeTruthy();
    expect(within(openNow).getByText('Spreadsheet 1')).toBeTruthy();
  });

  it('leaves nothing to recover after closing normally', async () => {
    const platform = start();
    click(/Blank presentation/);
    await screen.findByText('Presentation 1');
    await waitFor(async () => expect(await platform.storage.list('session.')).toHaveLength(1));
    await act(() => platform.simulate.beforeClose());
    expect(await platform.storage.list('session.')).toEqual([]);
  });

  it('switches theme and remembers it', async () => {
    const platform = start();
    await screen.findByRole('heading', { name: 'Start something new' });
    click('Switch to dark theme');
    expect(document.documentElement.dataset.theme).toBe('dark');
    await waitFor(async () => expect((await loadPreferences(platform.storage)).theme).toBe('dark'));
    click('Switch to light theme');
    expect(document.documentElement.dataset.theme).toBe('light');
  });

  it('shows only ribbon tabs and commands that work', async () => {
    start();
    click(/Blank spreadsheet/);
    await screen.findByText('Spreadsheet 1');
    expect(screen.getAllByRole('tab').map((tab) => tab.textContent)).toEqual(['Home', 'View']);
    expect(screen.queryByRole('button', { name: 'Move to new window' })).toBeNull();

    fireEvent.click(screen.getByRole('tab', { name: 'View' }));
    fireEvent.click(within(screen.getByRole('tabpanel')).getByRole('button', { name: 'Zoom in' }));
    expect(screen.getByLabelText('Zoom level').textContent).toBe('110%');
    click('100%');
    expect(screen.getByLabelText('Zoom level').textContent).toBe('100%');
  });

  it('moves a saved file to its own window', async () => {
    const platform = start({ pickFiles: async () => ['/docs/Plan.docx'] });
    platform.memoryFiles.set('/docs/Plan.docx', wordFile('The plan'));
    click('Open file');
    await screen.findByText('The plan');
    click('File');
    fireEvent.click(
      within(screen.getByRole('dialog', { name: 'File' })).getByRole('button', {
        name: /Move to new window/,
      }),
    );
    await screen.findByRole('heading', { name: 'Start something new' });
    expect(platform.openedWindows).toEqual([{ type: 'open', path: '/docs/Plan.docx' }]);
  });

  it('opens the File menu and closes the document from it', async () => {
    start();
    click(/Blank document/);
    await screen.findByText('Document 1');
    click('File');
    const menu = screen.getByRole('dialog', { name: 'File' });
    fireEvent.click(within(menu).getByRole('button', { name: /^Close/ }));
    expect(await screen.findByRole('heading', { name: 'Start something new' })).toBeTruthy();
  });

  it('edits a Word file, saves it in place and asks before losing changes', async () => {
    const platform = start({ pickFiles: async () => ['/docs/Plan.docx'] });
    platform.memoryFiles.set('/docs/Plan.docx', wordFile('The plan'));
    click('Open file');
    await screen.findByText('The plan');
    expect(screen.getByText('· Saved')).toBeTruthy();
    expect(screen.getByText('Page 1 of 1')).toBeTruthy();
    expect(screen.getByText('2 words')).toBeTruthy();

    // Bold applies to what is typed next.
    click('Bold (Ctrl+B)');
    expect(screen.getByRole('button', { name: 'Bold (Ctrl+B)' }).getAttribute('aria-pressed')).toBe(
      'true',
    );
    click('Align right (Ctrl+R)');
    expect(await screen.findByText('· Unsaved changes')).toBeTruthy();

    // Closing asks first, and Cancel keeps the document open.
    click('File');
    fireEvent.click(
      within(screen.getByRole('dialog', { name: 'File' })).getByRole('button', { name: /^Close/ }),
    );
    expect(await screen.findByRole('dialog', { name: 'Save your changes?' })).toBeTruthy();
    click('Cancel');
    expect(screen.queryByRole('dialog', { name: 'Save your changes?' })).toBeNull();

    // Saving writes the change over the same file.
    fireEvent.click(screen.getAllByRole('button', { name: 'Save' })[0] as HTMLElement);
    expect(await screen.findByText('· Saved')).toBeTruthy();
    const saved = platform.memoryFiles.get('/docs/Plan.docx')?.document?.body[0];
    expect(saved).toMatchObject({ t: 'p', ppr: [{ n: 'w:jc', a: [['w:val', 'right']] }] });
  });

  it('asks about unsaved changes before the window closes', async () => {
    const platform = start();
    click(/Blank document/);
    await screen.findByText('Document 1');
    click('Align right (Ctrl+R)');
    await screen.findByText('· Unsaved changes');
    let closed: boolean | undefined;
    await act(async () => {
      closed = await platform.simulate.requestClose();
    });
    expect(closed).toBe(false);
    expect(platform.closed).toBe(false);
  });

  it('opens settings with crash reports stated as off', async () => {
    start();
    await screen.findByRole('heading', { name: 'Start something new' });
    click('Settings');
    const dialog = screen.getByRole('dialog', { name: 'Settings' });
    expect(within(dialog).getByText(/Crash reports are off/)).toBeTruthy();
    fireEvent.keyDown(dialog, { key: 'Escape' });
    expect(screen.queryByRole('dialog')).toBeNull();
  });
});
