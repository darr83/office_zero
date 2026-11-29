import { describe, expect, it } from 'vitest';
import { SLIDE_SIZES, slidePixels } from './slide';

describe('slide size on screen', () => {
  it('is 1280 by 720 for widescreen at 100%', () => {
    expect(slidePixels(SLIDE_SIZES.widescreen, 100)).toEqual({ width: 1280, height: 720 });
  });

  it('keeps the aspect ratio as it scales', () => {
    const half = slidePixels(SLIDE_SIZES.standard, 50);
    expect(half).toEqual({ width: 480, height: 360 });
  });
});
