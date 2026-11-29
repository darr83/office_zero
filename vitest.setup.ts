import { cleanup } from '@testing-library/react';
import { afterEach } from 'vitest';

afterEach(() => {
  cleanup();
  window.localStorage.clear();
});

// jsdom has no canvas and no ResizeObserver. The grid's painting is covered by
// the browser tests; here it only needs to mount without drawing.
HTMLCanvasElement.prototype.getContext = (() => null) as never;
globalThis.ResizeObserver ??= class {
  observe() {}
  unobserve() {}
  disconnect() {}
};

// jsdom does no layout. The editor measures text for pagination, so give it
// empty boxes; the real measuring is covered by the browser tests.
const emptyRects = () => Object.assign([], { item: () => null }) as unknown as DOMRectList;
const emptyRect = () => new DOMRect(0, 0, 0, 0);
Range.prototype.getClientRects ??= emptyRects;
Range.prototype.getBoundingClientRect ??= emptyRect;
Element.prototype.getClientRects ??= emptyRects;
document.elementFromPoint ??= () => null;
