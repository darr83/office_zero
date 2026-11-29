/**
 * Printing: the pages are drawn from the same display list as the PDF, each
 * as an SVG the size of the paper, and handed to the system print dialog.
 */
import type { DisplayList } from '@office-zero/engine-client';

const SVG = 'http://www.w3.org/2000/svg';

function svgElement<K extends keyof SVGElementTagNameMap>(
  name: K,
  attrs: Record<string, string | number>,
) {
  const element = document.createElementNS(SVG, name);
  for (const [key, value] of Object.entries(attrs)) element.setAttribute(key, String(value));
  return element;
}

/** Builds the printable pages. Pictures are looked up with `media`. */
export async function buildPrintPages(
  list: DisplayList,
  media: (name: string) => Promise<string | null>,
): Promise<HTMLElement> {
  const root = document.createElement('div');
  root.className = 'oz-print-root';
  const sizes = new Set<string>();
  for (const page of list.pages) {
    const name = `oz-page-${Math.round(page.width)}x${Math.round(page.height)}`;
    sizes.add(`@page ${name} { size: ${page.width}px ${page.height}px; margin: 0; }`);
    const sheet = document.createElement('div');
    sheet.className = 'oz-print-page';
    sheet.style.width = `${page.width}px`;
    sheet.style.height = `${page.height}px`;
    sheet.style.setProperty('page', name);
    const svg = svgElement('svg', {
      width: page.width,
      height: page.height,
      viewBox: `0 0 ${page.width} ${page.height}`,
    });
    for (const item of page.items) {
      switch (item.k) {
        case 'rect':
          svg.append(
            svgElement('rect', {
              x: item.x,
              y: item.y,
              width: item.w,
              height: item.h,
              fill: item.c,
            }),
          );
          break;
        case 'line':
          svg.append(
            svgElement('line', {
              x1: item.x1,
              y1: item.y1,
              x2: item.x2,
              y2: item.y2,
              stroke: item.c,
              'stroke-width': item.w,
              ...(item.dash ? { 'stroke-dasharray': `${item.w * 3} ${item.w * 2}` } : {}),
            }),
          );
          break;
        case 'image': {
          const url = await media(item.src);
          if (url) {
            svg.append(
              svgElement('image', {
                x: item.x,
                y: item.y,
                width: item.w,
                height: item.h,
                href: url,
                preserveAspectRatio: 'none',
              }),
            );
          }
          break;
        }
        case 'text': {
          const font = list.fonts[item.f];
          const text = svgElement('text', {
            x: item.x,
            y: item.y,
            fill: item.c,
            'font-size': item.s,
            'font-weight': font?.weight ?? 400,
            'font-style': font?.italic ? 'italic' : 'normal',
          });
          text.style.fontFamily =
            font?.css ?? font?.families.map((f) => `"${f}"`).join(', ') ?? 'sans-serif';
          text.style.whiteSpace = 'pre';
          text.textContent = item.t;
          svg.append(text);
          break;
        }
        case 'link':
          break;
      }
    }
    sheet.append(svg);
    root.append(sheet);
  }
  const style = document.createElement('style');
  style.textContent = [...sizes].join('\n');
  root.prepend(style);
  return root;
}

/** Shows the system print dialog for the pages, then tidies up. */
export async function printPages(root: HTMLElement): Promise<void> {
  document.body.append(root);
  document.body.classList.add('oz-printing');
  const images = [...root.querySelectorAll('image')];
  await Promise.all(
    images.map(
      (image) =>
        new Promise<void>((resolve) => {
          const img = new Image();
          img.onload = img.onerror = () => resolve();
          img.src = image.getAttribute('href') ?? '';
        }),
    ),
  );
  await document.fonts?.ready;
  const done = new Promise<void>((resolve) => {
    const finish = () => {
      window.removeEventListener('afterprint', finish);
      resolve();
    };
    window.addEventListener('afterprint', finish);
    // Some webviews never send afterprint.
    setTimeout(finish, 60_000);
  });
  window.print();
  await Promise.race([done, new Promise((resolve) => setTimeout(resolve, 1000))]);
  root.remove();
  document.body.classList.remove('oz-printing');
}
