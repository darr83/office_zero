import { describe, expect, it } from 'vitest';
import { PAGE_SIZES, pagePixels } from './page';

describe('page size on screen', () => {
  it('shows A4 at true size at 100%', () => {
    expect(pagePixels(PAGE_SIZES.a4, 100)).toEqual({ width: 794, height: 1123 });
  });

  it('scales with zoom', () => {
    expect(pagePixels(PAGE_SIZES.a4, 50)).toEqual({ width: 397, height: 561 });
    expect(pagePixels(PAGE_SIZES.letter, 200)).toEqual({ width: 1632, height: 2112 });
  });
});
