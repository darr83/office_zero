import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { applyTheme } from './theme';

const css = readFileSync(join(import.meta.dirname, 'tokens.css'), 'utf8');

function block(selector: string): string {
  const start = css.indexOf(`${selector} {`);
  expect(start, `${selector} block exists`).toBeGreaterThanOrEqual(0);
  return css.slice(start, css.indexOf('\n}', start));
}

function tokens(text: string): Map<string, string> {
  const found = new Map<string, string>();
  for (const match of text.matchAll(/(--oz-[\w-]+):\s*([^;]+);/g)) {
    found.set(match[1] as string, (match[2] as string).trim());
  }
  return found;
}

function luminance(hex: string): number {
  const channels = [1, 3, 5].map((index) => parseInt(hex.slice(index, index + 2), 16) / 255);
  const [r, g, b] = channels.map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  return 0.2126 * (r as number) + 0.7152 * (g as number) + 0.0722 * (b as number);
}

function contrast(a: string, b: string): number {
  const [light, dark] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return ((light as number) + 0.05) / ((dark as number) + 0.05);
}

describe('design tokens', () => {
  const light = tokens(block(':root'));
  const dark = new Map([...light, ...tokens(block(":root[data-theme='dark']"))]);

  it('gives the dark theme its own value for every surface and text colour', () => {
    const darkOnly = tokens(block(":root[data-theme='dark']"));
    for (const name of [
      '--oz-bg',
      '--oz-bar',
      '--oz-surface',
      '--oz-border',
      '--oz-text',
      '--oz-muted',
    ]) {
      expect(darkOnly.has(name), name).toBe(true);
    }
  });

  it.each([
    ['--oz-text', '--oz-bg'],
    ['--oz-text', '--oz-surface'],
    ['--oz-muted', '--oz-bg'],
    ['--oz-muted', '--oz-surface'],
    ['--oz-muted', '--oz-surface-2'],
    ['--oz-link', '--oz-surface'],
    ['--oz-writer-text', '--oz-writer-soft'],
    ['--oz-sheets-text', '--oz-sheets-soft'],
    ['--oz-slides-text', '--oz-slides-soft'],
    ['--oz-danger', '--oz-danger-soft'],
    ['--oz-warning', '--oz-warning-soft'],
  ])('keeps %s readable on %s in both themes', (text, background) => {
    for (const [name, theme] of [
      ['light', light],
      ['dark', dark],
    ] as const) {
      const ratio = contrast(theme.get(text) as string, theme.get(background) as string);
      expect(ratio, `${name}: ${text} on ${background}`).toBeGreaterThanOrEqual(4.5);
    }
  });

  it('keeps white text readable on each application colour', () => {
    for (const app of ['--oz-writer', '--oz-sheets', '--oz-slides']) {
      expect(contrast('#ffffff', light.get(app) as string), app).toBeGreaterThanOrEqual(4.5);
    }
  });
});

describe('applyTheme', () => {
  it('sets the theme on the root element', () => {
    applyTheme('dark');
    expect(document.documentElement.dataset.theme).toBe('dark');
    applyTheme('light');
    expect(document.documentElement.dataset.theme).toBe('light');
  });
});
