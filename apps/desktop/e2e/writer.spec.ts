import { expect, test, type Page } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

/**
 * Writer in the browser preview. The fixtures are the Rust core's reading of
 * corpus files (`cargo run -p ooxml --example dump_word`), seeded into the
 * preview because the browser has no core to read real files with.
 */
function fixture(name: string): unknown {
  return JSON.parse(readFileSync(join(import.meta.dirname, 'fixtures', `${name}.json`), 'utf8'));
}

async function openFixture(page: Page, name: string): Promise<string[]> {
  const errors: string[] = [];
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(message.text());
  });
  page.on('pageerror', (error) => errors.push(error.message));
  const path = `/Corpus/${name}.docx`;
  await page.addInitScript(
    ([key, file]) => {
      (
        window as unknown as { __OZ_PREVIEW_FILES__: Record<string, unknown> }
      ).__OZ_PREVIEW_FILES__ = {
        [key as string]: file,
      };
    },
    [path, fixture(name)],
  );
  await page.goto(`/?open=${encodeURIComponent(path)}`);
  await expect(page.getByRole('textbox', { name: 'Document text' })).toBeVisible();
  return errors;
}

test.describe('Writer', () => {
  test('lays the features sample out on pages with headers, footers and page numbers', async ({
    page,
  }) => {
    const errors = await openFixture(page, 'features');
    const editor = page.getByRole('textbox', { name: 'Document text' });
    await expect(editor.locator('table')).toHaveCount(1);
    await expect(editor.locator('img[data-oz-media]')).toHaveCount(1);
    await expect(editor.getByRole('link')).not.toHaveCount(0);
    await expect(page.getByText(/^Page 1 of \d+$/).first()).toBeVisible();
    const status = page.locator('.oz-statusbar');
    await expect(status).toContainText(/Page 1 of [3-9]/);
    await expect(status).toContainText(/\d+ words/);
    expect(errors).toEqual([]);
  });

  test('types text, makes it bold, and marks the document as changed', async ({ page }) => {
    const errors = watch(page);
    await page.goto('/');
    await page.getByRole('button', { name: /Blank document/ }).click();
    const editor = page.getByRole('textbox', { name: 'Document text' });
    await editor.click();
    await page.keyboard.type('Hello world');
    await page.keyboard.press('Shift+Home');
    await page.keyboard.press('Control+b');
    await expect(editor.locator('strong, [style*="font-weight"]').first()).toHaveText(
      'Hello world',
    );
    await expect(page.getByText('Unsaved changes')).toBeVisible();
    await expect(page.locator('.oz-statusbar')).toContainText('2 words');
    expect(errors).toEqual([]);
  });

  test('inserts a table from the Insert tab', async ({ page }) => {
    await page.goto('/');
    await page.getByRole('button', { name: /Blank document/ }).click();
    await page.getByRole('textbox', { name: 'Document text' }).click();
    await page.getByRole('tab', { name: 'Insert' }).click();
    await page.getByRole('tabpanel').getByRole('button', { name: 'Table' }).click();
    await page.getByRole('menuitem', { name: /3 columns × 3 rows/ }).click();
    const table = page.getByRole('textbox', { name: 'Document text' }).locator('table');
    await expect(table).toHaveCount(1);
    await expect(table.locator('tr')).toHaveCount(3);
    await expect(page.getByRole('tab', { name: 'Table' })).toBeVisible();
  });

  test('moves onto a second page when the first one fills up', async ({ page }) => {
    await page.goto('/');
    await page.getByRole('button', { name: /Blank document/ }).click();
    await page.getByRole('textbox', { name: 'Document text' }).click();
    for (let line = 0; line < 60; line += 1) await page.keyboard.press('Enter');
    await expect(page.locator('.oz-statusbar')).toContainText(/of 2/);
  });

  test('finds and replaces text', async ({ page }) => {
    await openFixture(page, 'proposal');
    await page.getByRole('textbox', { name: 'Document text' }).click();
    await page.keyboard.press('Control+h');
    const editor = page.getByRole('textbox', { name: 'Document text' });
    const word = (await editor.innerText()).match(/[A-Za-z]{5,}/)![0];
    await page.getByLabel('Find', { exact: true }).fill(word);
    await page.getByLabel('Replace with').fill('ZZQX');
    await page.getByRole('button', { name: 'Replace all' }).click();
    await expect(editor).toContainText('ZZQX');
    await expect(editor).not.toContainText(word);
  });
});

function watch(page: Page): string[] {
  const errors: string[] = [];
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(message.text());
  });
  page.on('pageerror', (error) => errors.push(error.message));
  return errors;
}
