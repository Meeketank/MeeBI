import { describe, it, expect } from 'vitest';
import { makeRowLayout, bigRowSizes, rowsInView, dropSheetRows, hasRowFormats, specialGrid, combine, pageBreakPositions, pageNumberAt, scrollToY } from '../bigRows';
import { createSheet } from '../workbook';

describe('makeRowLayout', () => {
  it('is plain arithmetic when no row differs', () => {
    const l = makeRowLayout(1000, 24, {});
    expect(l.total).toBe(24000);
    expect(l.offset(10)).toBe(240);
    expect(l.at(239)).toBe(9);
    expect(l.at(240)).toBe(10);
    expect(l.at(1e9)).toBe(999);
  });
  it('places rows after taller and hidden ones', () => {
    const l = makeRowLayout(10, 20, { 2: 60, 4: 0 });
    expect(l.offset(2)).toBe(40);
    expect(l.offset(3)).toBe(100);
    expect(l.offset(5)).toBe(100 + 20 + 0);
    expect(l.total).toBe(20 * 8 + 60);
    expect(l.at(45)).toBe(2);
    expect(l.at(99)).toBe(2);
    expect(l.at(100)).toBe(3);
    expect(l.hidden(4)).toBe(true);
    expect(l.at(120)).toBe(5);
    expect(l.size(2)).toBe(60);
  });
  it('finds the closest shown row either way', () => {
    const l = makeRowLayout(6, 10, { 1: 0, 2: 0 });
    expect(l.shown(1, 1)).toBe(3);
    expect(l.shown(2, -1)).toBe(0);
    expect(makeRowLayout(2, 10, { 0: 0, 1: 0 }).shown(0, 1)).toBe(-1);
  });
  it('at() and offset() agree on every row', () => {
    const l = makeRowLayout(200, 24, { 3: 80, 50: 0, 51: 48, 199: 100 });
    for (let p = 0; p < 200; p++) if (!l.hidden(p)) expect(l.at(l.offset(p))).toBe(p);
  });
});

describe('bigRowSizes', () => {
  it('maps sheet rows to record positions, scaled by zoom', () => {
    const sh = createSheet('T');
    sh.rowHeights = { 0: 50, 3: 48, 4: 24 };
    sh.hiddenRows = { 5: true };
    const m = bigRowSizes(sh, 1, 100, 24, 1);
    expect(m).toEqual({ 2: 48, 4: 0 });
    expect(bigRowSizes(sh, 1, 100, 48, 2)).toEqual({ 2: 96, 4: 0 });
  });
});

describe('rowsInView', () => {
  it('skips hidden rows and includes the cut-off one', () => {
    const l = makeRowLayout(100, 20, { 1: 0 });
    expect(rowsInView(l, 0, 50)).toEqual([0, 2, 3]);
  });
});

describe('dropSheetRows', () => {
  it('shifts what is kept under rows below the deleted ones', () => {
    const sh = createSheet('T');
    sh.rowHeights = { 1: 40, 5: 60, 9: 80 };
    sh.hiddenRows = { 6: true };
    sh.notes = { '5:0': 'a', '9:1': 'b' };
    const out = dropSheetRows(sh, 4, 6);
    expect(out.rowHeights).toEqual({ 1: 40, 6: 80 });
    expect(out.hiddenRows).toEqual({});
    expect(out.notes).toEqual({ '6:1': 'b' });
  });
  it('knows whether anything is kept under the data rows', () => {
    const sh = createSheet('T');
    expect(hasRowFormats(sh, 1)).toBe(false);
    sh.rowHeights = { 3: 40 };
    expect(hasRowFormats(sh, 1)).toBe(true);
    expect(hasRowFormats(sh, 5)).toBe(false);
  });
});

describe('paste special helpers', () => {
  it('transposes the pasted grid', () => {
    expect(specialGrid([['a', 'b', 'c'], ['d', 'e']], { transpose: true })).toEqual([['a', 'd'], ['b', 'e'], ['c', '']]);
    const g = [['x']];
    expect(specialGrid(g, { transpose: false })).toBe(g);
  });
  it('combines numbers by operation', () => {
    expect(combine(10, 4, 'add')).toBe(14);
    expect(combine(10, 4, 'subtract')).toBe(6);
    expect(combine(10, 4, 'multiply')).toBe(40);
    expect(combine(10, 4, 'divide')).toBe(2.5);
    expect(combine(10, 0, 'divide')).toBeNull();
    expect(combine(10, 4, 'none')).toBe(4);
  });
});

describe('page breaks', () => {
  const l = makeRowLayout(100, 20, {});
  it('breaks wherever the next row would not fit', () => {
    // 200px pages, 40px heading on the first: 8 rows on page 1, then 10 per page
    const b = pageBreakPositions(l, 1, 200, 40, [], 0, 99);
    expect(b.map(x => x.pos).slice(0, 3)).toEqual([8, 18, 28]);
    expect(b.every(x => !x.manual)).toBe(true);
  });
  it('honours manual breaks and restarts the count', () => {
    const b = pageBreakPositions(l, 1, 200, 40, [1 + 5], 0, 30);
    expect(b[0]).toEqual({ pos: 5, manual: true });
    expect(b[1].pos).toBe(15);
  });
  it('only works out the breaks asked for', () => {
    const b = pageBreakPositions(l, 1, 200, 40, [], 50, 70);
    expect(b.every(x => x.pos >= 50 && x.pos <= 70)).toBe(true);
    expect(b.length).toBeGreaterThan(0);
  });
  it('numbers pages', () => {
    expect(pageNumberAt(l, 1, 200, 40, [], 0)).toBe(1);
    expect(pageNumberAt(l, 1, 200, 40, [], 7)).toBe(1);
    expect(pageNumberAt(l, 1, 200, 40, [], 8)).toBe(2);
    expect(pageNumberAt(l, 1, 200, 40, [1 + 5], 5)).toBe(2);
  });
});

describe('scrollToY', () => {
  it('covers total minus the view', () => {
    expect(scrollToY(0.5, 1000, 200)).toBe(400);
    expect(scrollToY(2, 100, 200)).toBe(0);
  });
});
