import { describe, it, expect } from 'vitest';
import { createSheet, DEFAULT_ROW_HEIGHT } from '../workbook';
import { fitColumnWidths, fitRowHeights, fitTargets, withRowHeights } from '../../ui/grid/autofit';
import { objectPanes, panesFor, toolbarTop, placeInView, gridViewport } from '../../ui/grid/objectPanes';
import type { Value } from '../types';

describe('autofit', () => {
  const sheet = createSheet('S', [['Name', 'Notes'], ['A much longer name than the heading', 'x'], ['Bo', 'line one\nline two\nline three']]);
  const value = (r: number, c: number) => (sheet.rows[r]?.[c] ?? null) as Value | null;

  it('fits every selected column to its own text, not one width for all', () => {
    const w = fitColumnWidths(sheet, fitTargets(0, 0, 1), value);
    expect(Object.keys(w)).toEqual(['0', '1']);
    expect(w[0]).toBeGreaterThan(w[1]);
  });

  it('fits only the double-clicked column when it is outside the selection', () => {
    expect(fitTargets(4, 0, 2)).toEqual([4]);
    expect(fitTargets(1, 0, 2)).toEqual([0, 1, 2]);
    expect(fitTargets(1, 1, 1)).toEqual([1]);
  });

  it('keeps default width for empty columns and provides clean minimum width for short content', () => {
    const s = createSheet('Test', [['ID', 'Notes'], [1, 'Short']]);
    const val = (r: number, c: number) => (s.rows[r]?.[c] ?? null) as Value | null;
    const w = fitColumnWidths(s, [0, 1, 2], val);
    // Column 0 has "ID" / 1: must be at least 64px, never collapsed to 30px
    expect(w[0]).toBeGreaterThanOrEqual(64);
    // Column 2 is empty: must retain default width (100px), never collapsed to 30px
    expect(w[2]).toBe(100);
  });

  it('grows rows for line breaks and puts plain rows back to the default height', () => {
    const h = fitRowHeights(sheet, [0, 1, 2], value);
    expect(h[0]).toBeUndefined();
    expect(h[2]).toBeGreaterThan(DEFAULT_ROW_HEIGHT * 2);
    const tall = withRowHeights({ ...sheet, rowHeights: { 0: 80 } }, h);
    expect(tall.rowHeights[0]).toBeUndefined();
    expect(tall.rowHeights[2]).toBe(h[2]);
  });
});

describe('objects and frozen panes', () => {
  const panes = objectPanes({ hw: 40, hh: 22, vw: 1000, vh: 600, fw: 0, fh: 30, scroll: { x: 0, y: 200 } });

  it('clips the scrolling pane below the frozen rows', () => {
    const main = panes.find(p => p.key === 'main')!;
    expect(main.top).toBe(22 + 30);
    expect(main.dy).toBe(200 + 30);
    expect(panes.map(p => p.key)).toEqual(['main', 'top']);
  });

  it('shows a scrolled chart only in the scrolling pane, not over the frozen heading', () => {
    // a chart that started at row 2 and has scrolled up past the frozen row
    const shown = panesFor(panes, { x: 10, y: 60, w: 400, h: 300 });
    expect(shown.map(p => p.key)).toEqual(['main']);
  });

  it('shows a chart sitting in the frozen rows in the frozen pane too', () => {
    const top = objectPanes({ hw: 40, hh: 22, vw: 1000, vh: 600, fw: 0, fh: 30, scroll: { x: 0, y: 0 } });
    expect(panesFor(top, { x: 10, y: 0, w: 400, h: 300 }).map(p => p.key)).toEqual(['main', 'top']);
  });

  it('keeps the toolbar in view when the chart is near the top', () => {
    const main = panes[0];
    expect(toolbarTop(main, 200, 300)).toBe(-36);
    expect(toolbarTop(main, 0, 300)).toBe(4);
    expect(toolbarTop(main, -50, 300)).toBe(54);
  });

  it('places new charts below the frozen rows with room for the toolbar', () => {
    Object.assign(gridViewport, { x: 0, y: 0, w: 1200, h: 700, fw: 0, fh: 24 });
    const at = placeInView(300, 8, 520, 290);
    expect(at.y).toBeGreaterThanOrEqual(24 + 36);
    expect(at.x).toBe(300);
  });
});
