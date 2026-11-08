import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { setCells, usedExtent, eachIndex, copyRows, createWorkbook } from '../workbook';
import { SHEET_ROWS, SHEET_COLS, pastSheetEnd, parseA1 } from '../address';
import { rowHeaderWidth, HEADER_W } from '../../ui/grid/geometry';
import { feedbackMailto } from '../../ui/shell/Feedback';

const st = () => useStore.getState();

describe('typing in a far-away cell', () => {
  it('is quick and does not fill the gap before it (that froze the app with "Invalid array length")', () => {
    st().newWorkbook();
    const sid = st().activeSheetId;
    const t = Date.now();
    expect(st().setCellInput(sid, 9_999_999, 5, 'far down')).toBeNull();
    expect(st().setCellInput(sid, 12, 16_383, 'far right')).toBeNull();
    expect(Date.now() - t).toBeLessThan(5000);
    const sh = st().wb.sheets.find(s => s.id === sid)!;
    expect(sh.rows[9_999_999][5]).toBe('far down');
    expect(sh.rows[12][16_383]).toBe('far right');
    expect(usedExtent(sh)).toEqual({ rows: 10_000_000, cols: 16_384 });
    st().setCellInput(sid, 0, 0, '=F10000000&"!"');
    expect(st().engine.getValue(sid, 0, 0)).toBe('far down!');
  });
  it('stops at the end of the grid with a clear message instead of crashing', () => {
    st().newWorkbook();
    const sid = st().activeSheetId;
    const a = parseA1('DADQDBK12212')!;
    expect(pastSheetEnd(a.r, a.c)).toBe(true);
    expect(st().setCellInput(sid, a.r, a.c, 'sjdanjd12312')).toMatch(/goes up to row 10,000,000 and column XFD/);
    expect(st().setCellInput(sid, SHEET_ROWS, 0, 'x')).toMatch(/goes up to/);
    expect(pastSheetEnd(SHEET_ROWS - 1, SHEET_COLS - 1)).toBe(false);
    st().growSheet(sid, 5e9, 5e9);
    const sh = st().wb.sheets.find(s => s.id === sid)!;
    expect(sh.rowCount).toBeLessThanOrEqual(SHEET_ROWS);
    expect(sh.colCount).toBeLessThanOrEqual(SHEET_COLS);
  });
  it('walks sparse rows by their cells', () => {
    const sparse: number[] = []; sparse[3] = 1; sparse[8_000_000] = 2;
    const seen: number[] = [];
    eachIndex(sparse, (_v, i) => { seen.push(i); });
    expect(seen).toEqual([3, 8_000_000]);
    const copy = copyRows(sparse);
    expect(copy.length).toBe(sparse.length);
    expect(copy[8_000_000]).toBe(2);
    const sh = setCells(createWorkbook('x').sheets[0], [{ r: 2, c: 5_000_000, v: 'x' }]);
    expect(sh.rows[2]?.[5_000_000]).toBeUndefined();
  });
});

describe('row numbers and the name box', () => {
  it('widens the row-number column for long row numbers', () => {
    expect(rowHeaderWidth(1000, 1)).toBe(HEADER_W);
    expect(rowHeaderWidth(10_000_000, 1)).toBeGreaterThan(HEADER_W);
    expect(rowHeaderWidth(10_000_000, 0.7)).toBeGreaterThanOrEqual(8 * 7.4 * 0.7);
  });
});

describe('references to other sheets', () => {
  it('reads SheetName!A1, quoted names, ranges and 3-D ranges, and follows renames', () => {
    st().newWorkbook();
    const s1 = st().activeSheetId;
    st().addSheet(); st().addSheet();
    const [a, b, c] = st().wb.sheets;
    st().setCellInput(b.id, 0, 0, '5'); st().setCellInput(b.id, 1, 0, '7'); st().setCellInput(c.id, 0, 0, '4');
    const v = (f: string) => { st().setCellInput(s1, 9, 9, f); return st().engine.getValue(s1, 9, 9); };
    expect(v(`=${b.name}!A1`)).toBe(5);
    expect(v(`=SUM(${b.name}!A1:A2)`)).toBe(12);
    expect(v(`=SUM(${b.name}!A:A)`)).toBe(12);
    expect(v(`=SUM(${a.name}:${c.name}!A1)`)).toBe(9);
    st().renameSheet(b.id, 'My Data');
    expect(v(`='My Data'!A2*2`)).toBe(14);
    st().setCellInput(s1, 3, 3, `=SUM(${a.name}:${c.name}!A1)`);
    st().renameSheet(c.id, 'Last One');
    expect(st().wb.sheets[0].rows[3][3]).toBe(`=SUM('${a.name}:Last One'!A1)`);
    expect(st().engine.getValue(s1, 3, 3)).toBe(9);
    expect(v('=Nope!A1')).toMatchObject({ code: '#REF!' });
  });
});

describe('Give feedback', () => {
  it('opens a clean mail draft with only what was typed', () => {
    const q = new URLSearchParams(feedbackMailto('Hi', 'Line one\nLine two').split('?')[1]);
    expect(q.get('body')).toBe('Line one\r\nLine two');
  });
});

describe('cross-sheet and 3-D references survive export', () => {
  it('keeps them in .xlsx, writes OpenDocument\'s own 3-D form, and opens them again', async () => {
    const { CalcEngine } = await import('../calc');
    const { createSheet } = await import('../workbook');
    const { exportXlsx } = await import('../../io/exporter');
    const { importSpreadsheet, mergeImport } = await import('../../io/importer');
    const { toOpenFormula } = await import('../../io/ods');
    const base = createWorkbook('3D');
    const wb = { ...base, sheets: [createSheet('Jan', [[1], ['=SUM(Jan:Mar!A1)', "='Feb'!A1*2"]]), createSheet('Feb', [[2]]), createSheet('Mar', [[4]])] };
    const res = importSpreadsheet(new Uint8Array(await (await exportXlsx(wb, new CalcEngine(wb))).arrayBuffer()));
    const back = mergeImport(createWorkbook(), res, true);
    const eng = new CalcEngine(back);
    const jan = back.sheets.find(s => s.name === 'Jan')!;
    expect(eng.getValue(jan.id, 1, 0)).toBe(7);
    expect(eng.getValue(jan.id, 1, 1)).toBe(4);
    expect(toOpenFormula("=SUM('Jan:Mar'!A1)")).toBe("of:=SUM([$'Jan'.A1:$'Mar'.A1])");
    expect(toOpenFormula('=Feb!A1*2')).toBe("of:=[$'Feb'.A1]*2");
  });
});
