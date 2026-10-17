import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook, createSheet, insertOrDelete, getStyle } from '../workbook';
import { scalar } from '../formula/evaluator';
import { buildCondFormats, cfFormulaAt, cfTruthy } from '../../ui/grid/condFormat';
import { bigFormulaText, bigFormulaSupported } from '../../ui/data/bigCondFormat';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet } from '../../io/importer';
import { useStore } from '../../store/store';
import { textNumber, cellIssue, formulaShape } from '../errorCheck';
import type { CondFormat, Sheet, Table, Workbook } from '../types';

const RED = { bg: '#ffc7ce', fc: '#9c0006' };

function salesBook(cfs: CondFormat[]): { wb: Workbook; sheet: Sheet; engine: CalcEngine } {
  const wb = createWorkbook('cf');
  const sheet = createSheet('Sales', [
    ['Region', 'Item', 'Units', 'Profit'],
    ['East', 'Pen', 150, -5],
    ['West', 'Pad', 80, 12],
    ['East', 'Ink', 40, 3],
    ['North', 'Pen', 220, -1],
  ]);
  sheet.condFormats = cfs;
  const book = { ...wb, sheets: [sheet] };
  return { wb: book, sheet, engine: new CalcEngine(book) };
}

/** Which data rows (1-based sheet rows) a rule colours in column `c`. */
function hits(cfs: CondFormat[], c = 0): number[] {
  const { sheet, engine } = salesBook(cfs);
  const get = (r: number, cc: number) => engine.getValue(sheet.id, r, cc);
  const f = buildCondFormats(sheet, get, (formula, r, cc) => scalar(engine.evaluateFormula(formula, sheet.id, r, cc)));
  const out: number[] = [];
  for (let r = 1; r <= 4; r++) if (f(r, c, get(r, c))?.style?.bg) out.push(r + 1);
  return out;
}

describe('Conditional formatting: use a formula', () => {
  const range = { r1: 1, c1: 0, r2: 4, c2: 3 };

  it('shifts the formula from the top-left cell like a copy', () => {
    expect(cfFormulaAt('=$C2>100', range, 1, 0)).toBe('=$C2>100');
    expect(cfFormulaAt('=$C2>100', range, 4, 3)).toBe('=$C5>100');
    expect(cfFormulaAt('=C2>A$1', range, 3, 2)).toBe('=E4>C$1');
    expect(cfFormulaAt('$C2>100', range, 2, 0)).toBe('=$C3>100');
    expect(cfFormulaAt('=MOD(ROW(),2)=0', range, 3, 1)).toBe('=MOD(ROW(),2)=0');
  });

  it('treats TRUE and non-zero numbers as a match', () => {
    expect([cfTruthy(true), cfTruthy(2), cfTruthy(0), cfTruthy(false), cfTruthy('x'), cfTruthy(null)]).toEqual([true, true, false, false, false, false]);
  });

  it('formats whole rows by a column with a mixed reference', () => {
    expect(hits([{ id: 'f', kind: 'formula', range, formula: '=$C2>100', style: RED }], 0)).toEqual([2, 5]);
    // every column of the row follows the same column C
    expect(hits([{ id: 'f', kind: 'formula', range, formula: '=$C2>100', style: RED }], 3)).toEqual([2, 5]);
  });

  it('works out ROW(), AND and text tests for each cell', () => {
    expect(hits([{ id: 'f', kind: 'formula', range, formula: '=MOD(ROW(),2)=0', style: RED }], 1)).toEqual([2, 4]);
    expect(hits([{ id: 'f', kind: 'formula', range, formula: '=AND($A2="East",$D2<0)', style: RED }], 2)).toEqual([2]);
    // a relative column moves too: B-column cells test column D, so nothing in column A's test
    expect(hits([{ id: 'f', kind: 'formula', range, formula: '=C2>100', style: RED }], 0)).toEqual([2, 5]);
    expect(hits([{ id: 'f', kind: 'formula', range, formula: '=C2>100', style: RED }], 1)).toEqual([]);
  });

  it('ignores formulas that fail or give text', () => {
    expect(hits([{ id: 'f', kind: 'formula', range, formula: '=1/0', style: RED }])).toEqual([]);
    expect(hits([{ id: 'f', kind: 'formula', range, formula: '=$B2', style: RED }])).toEqual([]);
    expect(hits([{ id: 'f', kind: 'formula', range, formula: '=SUM(', style: RED }])).toEqual([]);
  });

  it('follows inserted rows like a cell formula', () => {
    const { wb, sheet } = salesBook([{ id: 'f', kind: 'formula', range, formula: '=$C2>100', style: RED }]);
    const next = insertOrDelete(wb, sheet.id, 'row', 0, 1);
    expect(next.sheets[0].condFormats[0]).toMatchObject({ range: { r1: 2, r2: 5 }, formula: '=$C3>100' });
  });

  it('goes to Excel as an expression rule and comes back', async () => {
    const { wb, engine } = salesBook([
      { id: 'f', kind: 'formula', range, formula: '=AND($A2="East",$D2<0)', style: RED },
      { id: 'b', kind: 'rule', range: { r1: 1, c1: 3, r2: 4, c2: 3 }, op: 'blank', value: '', style: { bg: '#ffeb9c' } },
    ]);
    const blob = await exportXlsx(wb, engine);
    const res = importSpreadsheet(new Uint8Array(await blob.arrayBuffer()));
    const cfs = res.sheets[0].condFormats.map(({ id: _id, ...rest }) => rest);
    expect(cfs).toEqual(expect.arrayContaining([
      { kind: 'formula', range, formula: '=AND($A2="East",$D2<0)', style: RED },
      { kind: 'rule', range: { r1: 1, c1: 3, r2: 4, c2: 3 }, op: 'blank', value: '', style: { bg: '#ffeb9c' } },
    ]));
  });

  it('reads expression rules written by Excel, shifted for each range of the rule', async () => {
    const { parseCondFormats } = await import('../../io/xlsxExtras');
    const xml = '<worksheet><conditionalFormatting sqref="A2:D5 F2:F5"><cfRule type="expression" dxfId="0" priority="1"><formula>AND(MOD(ROW(),2)=0,$C2&gt;100)</formula></cfRule></conditionalFormatting></worksheet>';
    const cfs = parseCondFormats(xml, [RED]);
    expect(cfs.map(c => c.kind === 'formula' && c.formula)).toEqual(['=AND(MOD(ROW(),2)=0,$C2>100)', '=AND(MOD(ROW(),2)=0,$C2>100)']);
    const one = parseCondFormats('<worksheet><conditionalFormatting sqref="B2:B5 D7:D9"><cfRule type="expression" dxfId="0" priority="1"><formula>B2&gt;A2</formula></cfRule></conditionalFormatting></worksheet>', [RED]);
    expect(one.map(c => c.kind === 'formula' && c.formula)).toEqual(['=B2>A2', '=D7>C7']);
  });

  it('applies to big tables when the formula reads only its own row', () => {
    const table: Table = {
      id: 't', name: 'Big', sheetId: 's', headerRow: 0, c1: 0, c2: 3, endRow: 4,
      big: { view: 'v', fileName: 'f.csv', kind: 'csv', rows: 1000, columns: [{ name: 'Region', type: 'VARCHAR' }, { name: 'Item', type: 'VARCHAR' }, { name: 'Units', type: 'BIGINT' }, { name: 'Profit', type: 'DOUBLE' }] },
    };
    const range4 = { r1: 1, c1: 0, r2: 1_000_000, c2: 3 };
    const row = ['East', 'Pen', 150, -5];
    expect(bigFormulaText(table, { formula: '=$C2>100', range: range4 }, 500, 1, row)).toBe('=(150)>100');
    expect(bigFormulaText(table, { formula: '=AND($A2="East",$D2<0)', range: range4 }, 7, 0, row)).toBe('=AND("East"="East",(-5)<0)');
    expect(bigFormulaText(table, { formula: '=MOD(ROW(),2)=0', range: range4 }, 7, 0, row)).toBe('=MOD(ROW(),2)=0');
    // cells outside the table are read from the sheet as they are
    expect(bigFormulaText(table, { formula: '=$C2>$G$1', range: range4 }, 3, 0, row)).toBe('=(150)>$G$1');
    // other rows of the table, or a range over it, only DuckDB has
    expect(bigFormulaText(table, { formula: '=$C2>$C1', range: range4 }, 3, 0, row)).toBeNull();
    expect(bigFormulaText(table, { formula: '=$C2>AVERAGE($C:$C)', range: range4 }, 3, 0, row)).toBeNull();
    expect(bigFormulaSupported(table, { formula: '=$C2>100', range: range4 })).toBe(true);
    expect(bigFormulaSupported(table, { formula: '=$C2>$C1', range: range4 })).toBe(false);
  });
});

describe('Checkbox cells', () => {
  const setup = () => {
    const wb = createWorkbook('cb');
    const sh = createSheet('Tasks', [['Done', 'Task'], [null, 'Write'], [true, 'Test'], [null, 'Ship'], [null, null, '=COUNTIF(A2:A4,TRUE)']]);
    useStore.getState().openWorkbook({ ...wb, sheets: [sh] });
    const s = useStore.getState();
    const sid = s.wb.sheets[0].id;
    s.select(sid, { r: 1, c: 0 }, { r: 3, c: 0 });
    return sid;
  };
  const st = () => useStore.getState();
  const sheet = () => st().wb.sheets[0];
  const col = () => [1, 2, 3].map(r => sheet().rows[r]?.[0] ?? null);
  const count = (sid: string) => st().engine.getValue(sid, 4, 2);

  it('Insert → Checkbox formats the selection and fills empty cells with FALSE', () => {
    const sid = setup();
    st().insertCheckboxes();
    expect(col()).toEqual([false, true, false]);
    expect([1, 2, 3].every(r => getStyle(sheet(), r, 0)?.cb)).toBe(true);
    expect(getStyle(sheet(), 0, 0)?.cb).toBeUndefined();
    expect(count(sid)).toBe(1);
  });

  it('a click or Space ticks and unticks, and formulas see TRUE / FALSE', () => {
    const sid = setup();
    st().insertCheckboxes();
    expect(st().toggleCheckboxes(sid, [{ r: 1, c: 0 }])).toBe(true);
    expect(col()).toEqual([true, true, false]);
    expect(count(sid)).toBe(2);
    // several at once: not all ticked → all ticked; all ticked → all unticked
    st().toggleCheckboxes(sid, [{ r: 1, c: 0 }, { r: 2, c: 0 }, { r: 3, c: 0 }]);
    expect(col()).toEqual([true, true, true]);
    expect(count(sid)).toBe(3);
    st().toggleCheckboxes(sid, [{ r: 1, c: 0 }, { r: 2, c: 0 }, { r: 3, c: 0 }]);
    expect(col()).toEqual([false, false, false]);
    st().undo();
    expect(col()).toEqual([true, true, true]);
    // cells that aren't checkboxes are left alone
    expect(st().toggleCheckboxes(sid, [{ r: 1, c: 1 }])).toBe(false);
    expect(sheet().rows[1][1]).toBe('Write');
  });

  it('Delete unticks first, then removes the checkboxes', () => {
    const sid = setup();
    st().insertCheckboxes();
    const rg = [{ r1: 1, c1: 0, r2: 3, c2: 0 }];
    expect(st().deleteCheckboxes(sid, rg)).toBe(true);
    expect(col()).toEqual([false, false, false]);
    expect(getStyle(sheet(), 2, 0)?.cb).toBe(true);
    expect(st().deleteCheckboxes(sid, rg)).toBe(true);
    expect(col()).toEqual([null, null, null]);
    expect(getStyle(sheet(), 2, 0)?.cb).toBeFalsy();
    expect(st().deleteCheckboxes(sid, rg)).toBe(false);
  });

  it('keeps the values as booleans in an Excel file', async () => {
    const sid = setup();
    st().insertCheckboxes();
    st().toggleCheckboxes(sid, [{ r: 3, c: 0 }]);
    const blob = await exportXlsx(st().wb, st().engine);
    const back = importSpreadsheet(new Uint8Array(await blob.arrayBuffer())).sheets[0];
    expect([1, 2, 3].map(r => back.rows[r][0])).toEqual([false, true, true]);
  });
});

describe('Error checking', () => {
  it('finds numbers stored as text', () => {
    expect(textNumber('123')).toBe(123);
    expect(textNumber(' 4.5 ')).toBe(4.5);
    expect(textNumber('-0.25')).toBe(-0.25);
    expect(textNumber('1,250.5')).toBe(1250.5);
    expect(textNumber('1e3')).toBe(1000);
    for (const t of ['abc', '12a', '', ' ', '=1+1', '1,2', '12-03-2024', '$5']) expect(textNumber(t)).toBeNull();
    expect(textNumber(12)).toBeNull();
  });

  it('gives every cell of a filled column the same formula shape', () => {
    expect(formulaShape('=A2*B2', 1, 2)).toBe(formulaShape('=A3*B3', 2, 2));
    expect(formulaShape('=$A$1*B2', 1, 2)).toBe(formulaShape('=$A$1*B9', 8, 2));
    expect(formulaShape('=A2*B2', 1, 2)).not.toBe(formulaShape('=A3+B3', 2, 2));
    expect(formulaShape('=sum(A2:A4)', 4, 0)).toBe(formulaShape('=SUM(A3:A5)', 5, 0));
  });

  it('flags a formula unlike the ones above and below, and offers the pattern', () => {
    const sh = createSheet('S', [
      ['Qty', 'Price', 'Total', 'Note'],
      [2, 5, '=A2*B2', '7'],
      [3, 4, '=A3*B3', 'x'],
      [1, 9, '=A4+B4', ''],
      [4, 2, '=A5*B5'],
      [null, null, '=SUM(C2:C5)'],
    ]);
    expect(cellIssue(sh, 3, 2)).toEqual({ kind: 'inconsistent', from: 'above', formula: '=A4*B4' });
    // the first and last of the column and the total below aren't sandwiched
    expect(cellIssue(sh, 1, 2)).toBeNull();
    expect(cellIssue(sh, 2, 2)).toBeNull();
    expect(cellIssue(sh, 5, 2)).toBeNull();
    expect(cellIssue(sh, 1, 3)).toEqual({ kind: 'numberAsText', value: 7 });
    expect(cellIssue(sh, 2, 3)).toBeNull();
    expect(cellIssue(sh, 1, 0)).toBeNull();
    // Ignore error keeps the cell quiet
    sh.ignoredErrors = { '1:3': true, '3:2': true };
    expect(cellIssue(sh, 1, 3)).toBeNull();
    expect(cellIssue(sh, 3, 2)).toBeNull();
  });

  it('flags a formula unlike the ones on its left and right', () => {
    const sh = createSheet('S', [
      [1, 2, 3, 4],
      ['=A1*2', '=B1*2', '=C1+2', '=D1*2'],
    ]);
    expect(cellIssue(sh, 1, 2)).toEqual({ kind: 'inconsistent', from: 'left', formula: '=C1*2' });
    expect(cellIssue(sh, 1, 1)).toBeNull();
  });

  it('only reads the cells around the one asked about (fine on a 100k-row sheet)', () => {
    const rows: (number | string)[][] = [];
    for (let r = 0; r < 100_000; r++) rows.push([r, `=A${r + 1}*2`]);
    rows[50_000][1] = '=A50001*3';
    const sh = createSheet('Big', rows);
    const t = performance.now();
    let n = 0;
    for (let r = 49_980; r < 50_020; r++) for (let c = 0; c < 2; c++) if (cellIssue(sh, r, c)) n++;
    expect(n).toBe(1);
    expect(performance.now() - t).toBeLessThan(200);
  });
});
