import { expect, test, type Page } from '@playwright/test';

/** Fails the test if the page logs an error or throws. */
function watchForErrors(page: Page): string[] {
  const errors: string[] = [];
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(message.text());
  });
  page.on('pageerror', (error) => errors.push(error.message));
  return errors;
}

test.describe('home screen', () => {
  test('offers a blank document, spreadsheet and presentation', async ({ page }) => {
    const errors = watchForErrors(page);
    await page.goto('/');
    await expect(page.getByRole('heading', { name: 'Start something new' })).toBeVisible();
    await expect(page.getByRole('button', { name: /Blank document/ })).toBeVisible();
    await expect(page.getByRole('button', { name: /Blank spreadsheet/ })).toBeVisible();
    await expect(page.getByRole('button', { name: /Blank presentation/ })).toBeVisible();
    expect(errors).toEqual([]);
  });

  test('switches between light and dark themes and remembers the choice', async ({ page }) => {
    await page.goto('/');
    const root = page.locator('html');
    await page.emulateMedia({ colorScheme: 'light' });
    await page.getByRole('button', { name: 'Switch to dark theme' }).click();
    await expect(root).toHaveAttribute('data-theme', 'dark');
    await page.reload();
    await expect(root).toHaveAttribute('data-theme', 'dark');
    await page.getByRole('button', { name: 'Switch to light theme' }).click();
    await expect(root).toHaveAttribute('data-theme', 'light');
  });
});

test.describe('app shells', () => {
  test('Writer opens a blank page with a ribbon and status bar', async ({ page }) => {
    const errors = watchForErrors(page);
    await page.goto('/');
    await page.getByRole('button', { name: /Blank document/ }).click();
    await expect(page.getByRole('textbox', { name: 'Document text' })).toBeVisible();
    await expect(page.getByRole('tablist', { name: 'Ribbon tabs' })).toBeVisible();
    await expect(page.getByLabel('Zoom level')).toHaveText('100%');
    expect(errors).toEqual([]);
  });

  test('Sheets opens a grid that the arrow keys move around', async ({ page }) => {
    const errors = watchForErrors(page);
    await page.goto('/');
    await page.getByRole('button', { name: /Blank spreadsheet/ }).click();
    const grid = page.getByRole('application');
    await expect(grid).toHaveAttribute('aria-label', /cell A1 selected/);
    await grid.focus();
    await page.keyboard.press('ArrowRight');
    await page.keyboard.press('ArrowDown');
    await expect(grid).toHaveAttribute('aria-label', /cell B2 selected/);
    expect(errors).toEqual([]);
  });

  test('Slides opens a blank slide with a slide list', async ({ page }) => {
    const errors = watchForErrors(page);
    await page.goto('/');
    await page.getByRole('button', { name: /Blank presentation/ }).click();
    await expect(page.getByRole('img', { name: 'Blank slide 1' })).toBeVisible();
    await expect(page.getByRole('complementary', { name: 'Slides' })).toBeVisible();
    expect(errors).toEqual([]);
  });

  test('zoom buttons change the zoom level', async ({ page }) => {
    await page.goto('/');
    await page.getByRole('button', { name: /Blank document/ }).click();
    const level = page.getByLabel('Zoom level');
    await page.locator('.oz-statusbar').getByRole('button', { name: 'Zoom in' }).click();
    await expect(level).toHaveText('110%');
    await page.locator('.oz-statusbar').getByRole('button', { name: 'Zoom out' }).click();
    await expect(level).toHaveText('100%');
  });

  test('every button in the ribbon is enabled, nothing is greyed out', async ({ page }) => {
    await page.goto('/');
    await page.getByRole('button', { name: /Blank document/ }).click();
    const tabs = page.getByRole('tablist', { name: 'Ribbon tabs' }).getByRole('tab');
    const count = await tabs.count();
    expect(count).toBeGreaterThan(0);
    for (let index = 0; index < count; index += 1) {
      await tabs.nth(index).click();
      const buttons = page.getByRole('tabpanel').getByRole('button');
      expect(await buttons.count()).toBeGreaterThan(0);
      for (const button of await buttons.all()) await expect(button).toBeEnabled();
    }
  });

  test('saving a new document adds it to the recent files on the home screen', async ({ page }) => {
    await page.goto('/');
    await page.getByRole('button', { name: /Blank spreadsheet/ }).click();
    await expect(page.getByRole('application')).toBeVisible();
    await page.keyboard.press('Control+s');
    await page.goto('/');
    await expect(
      page
        .getByRole('table')
        .getByText(/\.xlsx/)
        .first(),
    ).toBeVisible();
  });
});
