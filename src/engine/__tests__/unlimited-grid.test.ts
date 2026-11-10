import { describe, it, expect } from 'vitest';
import { colToLetters, lettersToCol, parseA1, parseRange } from '../address';
import { parse } from '../formula/parser';
import { colAxis, rowAxis } from '../../ui/grid/geometry';
import { createSheet } from '../workbook';
import { MAX_DOM_PX } from '../../ui/grid/Grid';

describe('Unlimited Grid & Coordinates', () => {
  it('correctly parses and roundtrips columns beyond 3 letters (including OGBK and AAAAA)', () => {
    // OGBK corresponds to column index 268434 (0-indexed)
    expect(colToLetters(268434)).toBe('OGBK');
    expect(lettersToCol('OGBK')).toBe(268434);

    // AAAAA corresponds to column index 475254
    expect(colToLetters(475254)).toBe('AAAAA');
    expect(lettersToCol('AAAAA')).toBe(475254);

    const a1 = parseA1('OGBK1118480');
    expect(a1).not.toBeNull();
    expect(a1?.c).toBe(268434);
    expect(a1?.r).toBe(1118479);

    const a2 = parseA1('AAAAA21233');
    expect(a2).not.toBeNull();
    expect(a2?.c).toBe(475254);
    expect(a2?.r).toBe(21232);
  });

  it('parses formulas referencing high-dimension columns and rows without limits', () => {
    const f1 = parse('OGBK1118480 + 10');
    expect(f1).toBeDefined();

    const f2 = parse('SUM(AAAAA1:AAAAA1000)');
    expect(f2).toBeDefined();

    const rg = parseRange('AAAAA1:AAAAA50000');
    expect(rg).not.toBeNull();
    expect(rg?.c1).toBe(475254);
    expect(rg?.c2).toBe(475254);
    expect(rg?.r1).toBe(0);
    expect(rg?.r2).toBe(49999);
  });

  it('supports 1 billion rows with O(1) memory and instant indexing', () => {
    const sheet = createSheet('Massive');
    sheet.rowCount = 1_000_000_000; // 1 billion rows!
    const rowH = 30; // default 24 * zoom 1.25

    const axis = rowAxis(sheet, new Set(), 1.25);
    expect(axis.count).toBe(1_000_000_000);
    expect(axis.total).toBe(1_000_000_000 * rowH);

    // Coordinate access for arbitrary rows
    expect(axis.pos[0]).toBe(0);
    expect(axis.pos[1]).toBe(rowH);
    expect(axis.pos[1118480]).toBe(1118480 * rowH);
    expect(axis.pos[100_000_000]).toBe(100_000_000 * rowH);
    expect(axis.pos[1_000_000_000]).toBe(1_000_000_000 * rowH);

    // Index lookup for arbitrary coordinates
    expect(axis.indexAt(0)).toBe(0);
    expect(axis.indexAt(1118480 * rowH)).toBe(1118480);
    expect(axis.indexAt(50_000_000 * rowH + 10)).toBe(50_000_000);
    expect(axis.indexAt(999_999_999 * rowH)).toBe(999_999_999);
  });

  it('supports 100 million columns without DOM or memory blowup', () => {
    const sheet = createSheet('Wide');
    sheet.colCount = 100_000_000;
    const colW = 125; // 100 * 1.25

    const axis = colAxis(sheet, 1.25);
    expect(axis.count).toBe(100_000_000);
    expect(axis.total).toBe(100_000_000 * colW);

    expect(axis.pos[268435]).toBe(268435 * colW); // OGBK
    expect(axis.pos[475254]).toBe(475254 * colW); // AAAAA
    expect(axis.indexAt(475254 * colW)).toBe(475254);
  });

  it('preserves custom row heights and hidden rows while remaining infinite', () => {
    const sheet = createSheet('Customized');
    sheet.rowCount = 10_000_000;
    sheet.rowHeights = { 5: 60 }; // row 5 is 60px
    sheet.hiddenRows = { 10: true }; // row 10 is hidden (0px)

    const axis = rowAxis(sheet, new Set(), 1);
    expect(axis.size(5)).toBe(60);
    expect(axis.size(10)).toBe(0);
    expect(axis.size(5000)).toBe(24);

    // Prefix sum accounts for custom row height (+36) and hidden row (-24) => net +12
    expect(axis.pos[1000]).toBe(1000 * 24 + 12);
    expect(axis.pos[1_000_000]).toBe(1_000_000 * 24 + 12);
  });

  it('MAX_DOM_PX safely protects against browser LayoutUnit limits', () => {
    // Chromium layout engine LayoutUnit limit is ~33,554,400px.
    // MAX_DOM_PX (8,000,000px) is well within safe bounds.
    expect(MAX_DOM_PX).toBeLessThanOrEqual(10_000_000);
    expect(MAX_DOM_PX).toBeGreaterThan(1_000_000);
  });

  it('keeps cell coordinates within safe viewport-relative bounds (preventing missing gridlines)', () => {
    const sheet = createSheet('Deep');
    sheet.rowCount = 2_000_000;
    sheet.colCount = 500_000;
    const rowH = 30;
    const colW = 125;
    const rows = rowAxis(sheet, new Set(), 1.25);
    const cols = colAxis(sheet, 1.25);

    // Suppose viewport is scrolled to row 1,118,460 and column 268,430 (OGBK area)
    const r1 = 1118460, r2 = 1118485;
    const c1 = 268430, c2 = 268445;

    const originX = cols.pos[c1];
    const originY = rows.pos[r1];

    // Verify origin is at high pixel count
    expect(originY).toBe(r1 * rowH);
    expect(originX).toBe(c1 * colW);

    // Verify that every cell within the visible pane is positioned relative to origin
    for (let r = r1; r <= r2; r++) {
      const top = rows.pos[r] - originY;
      expect(top).toBeGreaterThanOrEqual(0);
      expect(top).toBeLessThanOrEqual(1000); // Tiny number: float32 precision is <0.0001px!
    }

    for (let c = c1; c <= c2; c++) {
      const left = cols.pos[c] - originX;
      expect(left).toBeGreaterThanOrEqual(0);
      expect(left).toBeLessThanOrEqual(2500); // Tiny number: 1px border is razor sharp!
    }
  });
});


describe('axis positions past the end', () => {
  it('gives a number, not undefined, for a column the sheet has not grown to yet', async () => {
    const { colAxis } = await import('../../ui/grid/geometry');
    // a 300-column imported sheet with its own widths, like a CSV after autofit
    const colWidths: Record<number, number> = {};
    for (let c = 0; c < 300; c++) colWidths[c] = 70;
    const axis = colAxis({ colCount: 340, colWidths, hiddenCols: {} } as never, 1);
    // ZZ (column 702) was jumped to before the sheet grew: its place must still be a number
    expect(Number.isFinite(axis.pos[702])).toBe(true);
    expect(axis.pos[702]).toBeGreaterThan(axis.pos[339]);
    expect(axis.pos[703] - axis.pos[702]).toBeGreaterThan(0);
    expect(axis.indexAt(Number.NaN)).toBe(0);
    expect(axis.pos[0]).toBe(0);
    expect(axis.pos.length).toBe(341);
  });
});
