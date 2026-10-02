import { describe, it, expect } from 'vitest';
import { shapePath, SHAPES, sparkGeometry, planSparklines, slicerValues, timelinePeriods, headerFooterText, headerFooterCss, objectSvg } from '../objects';
import { dateToSerial } from '../values';

describe('sheet objects', () => {
  it('draws every shape inside its box', () => {
    for (const s of SHAPES) {
      const d = shapePath(s.kind, 100, 60);
      expect(d.startsWith('M'), s.kind).toBe(true);
      const nums = (d.match(/-?\d+(\.\d+)?/g) ?? []).map(Number);
      expect(Math.min(...nums), s.kind).toBeGreaterThanOrEqual(0);
      expect(Math.max(...nums), s.kind).toBeLessThanOrEqual(100);
    }
  });

  it('lays out sparklines: line path, columns from zero, win/loss halves', () => {
    const line = sparkGeometry('line', [1, 3, null, 2], 100, 20, 0);
    expect(line.path).toMatch(/^M0.0,20.0 L33.3,0.0 M100.0,10.0$/);
    expect(line.marks.find(m => m.kind === 'high')?.v).toBe(3);
    const col = sparkGeometry('column', [2, -2], 40, 20, 0);
    expect(col.marks[0].y + col.marks[0].h).toBeCloseTo(10);
    expect(col.marks[1].y).toBeCloseTo(10);
    const wl = sparkGeometry('winloss', [5, 0, -1], 30, 20, 0);
    expect(wl.marks).toHaveLength(2);
    expect(wl.marks[1].kind).toBe('negative');
    expect(sparkGeometry('line', [null], 10, 10).marks).toEqual([]);
  });

  it('plans one sparkline per data row, and explains a size mismatch', () => {
    let n = 0;
    const id = () => `s${++n}`;
    const plan = planSparklines({ r1: 1, c1: 1, r2: 3, c2: 12 }, { r1: 1, c1: 13, r2: 3, c2: 13 }, 'line', '#000', id);
    expect(Array.isArray(plan) && plan.map(p => [p.at.r, p.data.r1, p.data.c2])).toEqual([[1, 1, 12], [2, 2, 12], [3, 3, 12]]);
    expect(typeof planSparklines({ r1: 1, c1: 1, r2: 3, c2: 12 }, { r1: 1, c1: 13, r2: 2, c2: 13 }, 'line', '#000', id)).toBe('string');
    const across = planSparklines({ r1: 1, c1: 1, r2: 10, c2: 3 }, { r1: 11, c1: 1, r2: 11, c2: 3 }, 'column', '#000', id);
    expect(Array.isArray(across) && across.map(p => p.data.c1)).toEqual([1, 2, 3]);
  });

  it('lists slicer values and timeline periods for the filter', () => {
    const grid: (string | number)[][] = [['Region', 'Date'], ['North', dateToSerial(2026, 1, 5)], ['South', dateToSerial(2026, 1, 20)], ['North', dateToSerial(2026, 4, 2)], ['', dateToSerial(2025, 12, 31)]];
    const value = (r: number, c: number) => grid[r]?.[c] ?? null;
    const text = (r: number, c: number) => { const v = grid[r]?.[c]; return typeof v === 'number' ? `serial${v}` : String(v ?? ''); };
    const rg = { r1: 0, c1: 0, r2: 4, c2: 1 };
    expect(slicerValues(rg, 0, text)).toEqual(['North', 'South', '']);
    const months = timelinePeriods(rg, 1, value, text, 'months');
    expect(months.map(p => `${p.year}-${p.label}`)).toEqual(['2025-Dec', '2026-Jan', '2026-Apr']);
    expect(months[1].texts).toHaveLength(2);
    expect(timelinePeriods(rg, 1, value, text, 'quarters').map(p => p.key)).toEqual(['2025-Q4', '2026-Q1', '2026-Q2']);
    expect(timelinePeriods(rg, 1, value, text, 'years').map(p => p.label)).toEqual(['2025', '2026']);
  });

  it('fills header and footer codes with two-digit dates and live page counters', () => {
    const now = new Date(2026, 2, 7, 9, 5);
    expect(headerFooterText('Page &[Page] of &[Pages] · &[Date] &[Time] · &[Sheet]', { sheet: 'Sales', file: 'Book', page: 2, pages: 5, now })).toBe('Page 2 of 5 · 07-03-2026 09:05 · Sales');
    expect(headerFooterCss('Page &[Page] of &[Pages]', { sheet: 'S', file: 'F' })).toBe('"Page " counter(page) " of " counter(pages)');
  });
});

describe('sheet objects in .xlsx export', () => {
  // a 1x1 red PNG
  const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==';

  it('draws shapes, text boxes, WordArt and slicers as SVG with their text', () => {
    const shape = objectSvg({ id: 'a', kind: 'shape', shape: 'star', x: 0, y: 0, w: 120, h: 80, fill: '#ff0000', text: 'Hello & bye' });
    expect(shape).toMatch(/^<svg [^>]*width="120" height="80"/);
    expect(shape).toContain('Hello &amp; bye');
    expect(objectSvg({ id: 'b', kind: 'slicer', x: 0, y: 0, w: 190, h: 250, title: 'Region' }, ['North', 'South'])).toMatch(/Region.*North.*South/);
    expect(objectSvg({ id: 'c', kind: 'wordart', x: 0, y: 0, w: 360, h: 90, text: 'Big' })).toContain('Georgia');
  });

  it('writes pictures, shapes and live Excel sparklines into the file', async () => {
    const { exportXlsx } = await import('../../io/exporter');
    const { CalcEngine } = await import('../calc');
    const { createWorkbook } = await import('../workbook');
    const JSZip = (await import('jszip')).default;
    const wb = createWorkbook('t');
    wb.sheets[0] = {
      ...wb.sheets[0], name: 'My Data', rows: [['Q1', 'Q2', 'Q3', 'Trend'], [1, -2, 3, null]],
      objects: [
        { id: 'p', kind: 'picture', x: 10, y: 10, w: 40, h: 40, src: PNG },
        { id: 's', kind: 'shape', shape: 'rect', x: 100, y: 10, w: 80, h: 40, fill: '#00ff00' },
      ],
      sparklines: [{ id: 'k', type: 'column', data: { r1: 1, c1: 0, r2: 1, c2: 2 }, at: { r: 1, c: 3 }, high: true }],
    };
    const blob = await exportXlsx(wb, new CalcEngine(wb), { objectImage: () => PNG });
    const zip = await JSZip.loadAsync(await blob.arrayBuffer());
    expect(Object.values(zip.files).filter(f => !f.dir && f.name.startsWith('xl/media/')).length).toBe(2);
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toMatch(/<extLst>.*x14:sparklineGroup type="column".*<xm:f>'My Data'!\$A\$2:\$C\$2<\/xm:f><xm:sqref>D2<\/xm:sqref>.*<\/extLst><\/worksheet>$/s);
    // still opens as a normal workbook
    const { importSpreadsheet } = await import('../../io/importer');
    const back = importSpreadsheet(new Uint8Array(await blob.arrayBuffer()));
    expect(back.sheets[0].rows[1][2]).toBe(3);
  });
});
