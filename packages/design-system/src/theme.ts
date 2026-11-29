export type Theme = 'light' | 'dark';

/** Switches the whole interface to a theme by setting `data-theme` on the root element. */
export function applyTheme(theme: Theme, root: HTMLElement = document.documentElement): void {
  root.dataset.theme = theme;
}

/** Whether the operating system is asking for a dark interface. */
export function systemPrefersDark(target: Window = window): boolean {
  return target.matchMedia?.('(prefers-color-scheme: dark)').matches ?? false;
}

/** Calls `handler` whenever the operating system's light or dark setting changes. */
export function watchSystemTheme(
  handler: (dark: boolean) => void,
  target: Window = window,
): () => void {
  const query = target.matchMedia?.('(prefers-color-scheme: dark)');
  if (!query) return () => {};
  const listener = (event: MediaQueryListEvent) => handler(event.matches);
  query.addEventListener('change', listener);
  return () => query.removeEventListener('change', listener);
}

/** Reads a design token's current value, for code that draws on a canvas. */
export function readToken(name: string, element: Element = document.documentElement): string {
  return getComputedStyle(element).getPropertyValue(name).trim();
}
