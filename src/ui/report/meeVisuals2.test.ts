import { describe, it, expect } from 'vitest';
import { streamLayout, swarmLayout } from './MeeVisuals2';
import { MEE_VISUALS } from './meeVisualInfo';
import { VISUAL_LABEL, wellsFor } from './visualData';

describe('streamgraph layout', () => {
  it('stacks the layers around a centre line', () => {
    const bands = streamLayout([[1, 4], [3, 0], [2, 2]]);
    expect(bands[0].lo[0]).toBe(-3);
    expect(bands[2].hi[0]).toBe(3);
    expect(bands[0].lo[1]).toBe(-3);
    expect(bands[2].hi[1]).toBe(3);
    // each layer sits directly on the one before it
    for (let i = 0; i < 2; i++) for (let s = 1; s < 3; s++) expect(bands[s].lo[i]).toBe(bands[s - 1].hi[i]);
    // a layer with nothing in a period has no thickness there
    expect(bands[1].hi[1] - bands[1].lo[1]).toBe(0);
  });
  it('treats negative and missing numbers as nothing', () => {
    const bands = streamLayout([[-5, NaN], [2, 2]]);
    expect(bands[0].hi[0] - bands[0].lo[0]).toBe(0);
    expect(bands[1].lo[1]).toBe(-1);
  });
  it('copes with no data', () => { expect(streamLayout([])).toEqual([]); });
});

describe('beeswarm layout', () => {
  it('keeps every pair of dots from overlapping', () => {
    const xs = Array.from({ length: 120 }, (_, i) => (i * 37) % 60);
    const r = 3, ys = swarmLayout(xs, r);
    for (let a = 0; a < xs.length; a++) for (let b = a + 1; b < xs.length; b++) {
      expect(Math.hypot(xs[a] - xs[b], ys[a] - ys[b])).toBeGreaterThanOrEqual(r * 2);
    }
  });
  it('leaves dots that are far apart on the centre line', () => {
    expect(swarmLayout([0, 100, 200], 4)).toEqual([0, 0, 0]);
  });
});

describe('the new visuals are registered everywhere', () => {
  const types = ['stream', 'rose', 'icicle', 'parallel', 'quadrant', 'beeswarm'] as const;
  it.each(types)('%s has a gallery entry, a label and wells', t => {
    expect(MEE_VISUALS.some(v => v.type === t)).toBe(true);
    expect(VISUAL_LABEL[t]).toBeTruthy();
    expect(Object.keys(wellsFor(t)).length).toBeGreaterThan(0);
  });
});
