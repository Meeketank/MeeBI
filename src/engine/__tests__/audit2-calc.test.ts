// Second audit, part A: wrong answers from calculations and analysis (items 1–13).
import { describe, it, expect } from 'vitest';
import { createWorkbook, createSheet, createTable, addSheet } from '../workbook';
import { mergeImport, fillMergedLabels, type ImportResult } from '../../io/importer';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';
import { recalcSql, crossRowFormulaCells, ridClash, RID } from '../bigEdits';
import { anova } from '../analyst/stats';
import { reconcileLists, lcsPairs } from '../tools/reconcile';
import { Model, SERIES_LIMIT } from '../model';
import { CalcEngine } from '../calc';
import { runQuery } from '../query';
import { previewFallback } from '../../io/bigTables';
import { suggestRelationships, repeatsAfter, SAMPLE_ROWS } from '../autoRelate';
import { isError, type BigEdit, type Workbook, type Raw } from '../types';

const imported = (sheets: ReturnType<typeof createSheet>[]): ImportResult => ({ sheets, tables: [], warnings: [] });

describe('A1/A2: importing sheets whose names are already taken', () => {
  it('a formula in an imported sheet follows its renamed sheet (A1)', () => {
    let wb = createWorkbook();
    wb = { ...wb, sheets: [createSheet('Sales', [['own']])] };
    const incoming = imported([createSheet('Sales', [['theirs']]), createSheet('Summary', [['=Sales!A1', "='Sales'!A1&\"x\""]])]);
    const out = mergeImport(wb, incoming, false);
    const names = out.sheets.map(s => s.name);
    expect(names).toEqual(['Sales', 'Sales2', 'Summary']);
    const summary = out.sheets.find(s => s.name === 'Summary')!;
    expect(String(summary.rows[0][0])).toMatch(/^=Sales2!A1$/);
    expect(String(summary.rows[0][1])).toMatch(/Sales2!A1/);
    expect(new CalcEngine(out).getValue(summary.id, 0, 0)).toBe('theirs');
  });
  it('never makes two sheets with the same name (A2)', () => {
    let wb = createWorkbook();
    wb = { ...wb, sheets: [createSheet('Sales'), createSheet('Sales2')] };
    const out = mergeImport(wb, imported([createSheet('Sales'), createSheet('Sales3')]), false);
    const names = out.sheets.map(s => s.name.toLowerCase());
    expect(new Set(names).size).toBe(names.length);
    expect(out.sheets.map(s => s.name)).toContain('Sales3');
  });
  it('renames chain in one pass: incoming Sales→Sales3 while incoming Sales3 keeps its name', () => {
    let wb = createWorkbook();
    wb = { ...wb, sheets: [createSheet('Sales'), createSheet('Sales2')] };
    const a = createSheet('Sales', [[1]]), b = createSheet('Sales3', [[2]]), c = createSheet('Use', [['=Sales!A1+Sales3!A1']]);
    const out = mergeImport(wb, imported([a, b, c]), false);
    const use = out.sheets.find(s => s.name === 'Use')!;
    expect(new CalcEngine(out).getValue(use.id, 0, 0)).toBe(3);
  });
});

describe('A3: an amount merged over several rows is not copied into each', () => {
  it('fills labels but leaves a merged number in its first row only', () => {
    const sh = createSheet('Data', [['Region', 'Amount'], ['North', 100], [null, null], [null, null]]);
    sh.merges = [{ r1: 1, c1: 0, r2: 3, c2: 0 }, { r1: 1, c1: 1, r2: 3, c2: 1 }];
    const n = fillMergedLabels([sh], [{ sheetName: 'Data', range: { r1: 0, c1: 0, r2: 3, c2: 1 } }]);
    expect(n).toBe(2);
    expect(sh.rows.map(r => r[0])).toEqual(['Region', 'North', 'North', 'North']);
    const amounts = sh.rows.slice(1).map(r => r[1]).filter(v => typeof v === 'number') as number[];
    expect(amounts.reduce((a, b) => a + b, 0)).toBe(100);
  });
  it('a date merged down rows is a label and is filled', () => {
    const sh = createSheet('Data', [['Month', 'Units'], [45000, 1], [null, 2]]);
    sh.styles['1:0'] = { nf: 'dd-mm-yyyy' };
    sh.merges = [{ r1: 1, c1: 0, r2: 2, c2: 0 }];
    fillMergedLabels([sh], [{ sheetName: 'Data', range: { r1: 0, c1: 0, r2: 2, c2: 1 } }]);
    expect(sh.rows[2][0]).toBe(45000);
  });
});

describe('A4: big whole numbers keep every digit', () => {
  const table = (vals: bigint[]): ArrowTable => ({
    numRows: vals.length,
    schema: { fields: [{ name: 'ID', type: { typeId: 2, toString: () => 'Int64' } }] },
    getChildAt: () => ({ get: (i: number) => vals[i] }),
  });
  it('9007199254740992 and 9007199254740993 stay different', () => {
    const f = arrowToFrame(table([9007199254740992n, 9007199254740993n, 42n]));
    expect(f.rows[0][0]).not.toEqual(f.rows[1][0]);
    expect(f.rows[1][0]).toBe('9007199254740993');
    expect(f.rows[2][0]).toBe(42);
  });
  it('a big decimal keeps its digits and scale', () => {
    const t: ArrowTable = { numRows: 1, schema: { fields: [{ name: 'D', type: { typeId: 7, scale: 2, toString: () => 'Decimal' } }] }, getChildAt: () => ({ get: () => 123456789012345678901n }) };
    expect(arrowToFrame(t).rows[0][0]).toBe('1234567890123456789.01');
  });
});

describe('A5: a big-table visual that SQL cannot run does not show preview totals', () => {
  function bigModel(rows: number) {
    let wb: Workbook = createWorkbook();
    wb.sheets[0] = { ...wb.sheets[0], name: 'Big', rows: [['Region', 'Amount'], ['N', 1], ['S', 2]] };
    wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 2, c2: 1 }, 'Big').wb;
    wb = { ...wb, tables: wb.tables.map(t => ({ ...t, big: { view: 'big', fileName: 'big.csv', kind: 'csv' as const, rows, columns: [{ name: 'Region', type: 'VARCHAR' }, { name: 'Amount', type: 'DOUBLE' }] } })) };
    return { m: new Model(wb, new CalcEngine(wb)), t: wb.tables[0] };
  }
  it('says the visual cannot be worked out when the preview is only part of the rows', () => {
    const { m, t } = bigModel(5_000_000);
    const q = { category: [{ table: t.id, column: 'Region' }], values: [{ table: t.id, column: 'Amount', agg: 'sum' as const }], filters: [] };
    const res = previewFallback(m, q, () => runQuery(m, q));
    expect(res.error).toMatch(/5,000,000 rows/);
    expect(res.rows).toHaveLength(0);
  });
  it('uses the in-memory answer when the preview holds every row', () => {
    const { m, t } = bigModel(2);
    const q = { category: [{ table: t.id, column: 'Region' }], values: [{ table: t.id, column: 'Amount', agg: 'sum' as const }], filters: [] };
    const res = previewFallback(m, q, () => runQuery(m, q));
    expect(res.error).toBeUndefined();
    expect(res.rows.length).toBe(2);
  });
});

describe('A6/A7: big-table formulas that read other formulas', () => {
  const base = ['A'];
  const edits: BigEdit[] = [
    { id: '1', op: 'addColumn', name: 'B', type: 'DOUBLE', formula: '=[A]*2' },
    { id: '2', op: 'addColumn', name: 'C', type: 'DOUBLE', formula: '=[B]+1' },
    { id: '3', op: 'addColumn', name: 'D', type: 'DOUBLE', formula: '=[C]*[A]' },
    { id: '4', op: 'set', rid: 7, col: 'A', type: 'DOUBLE', value: 5, old: 1 },
  ];
  it('a change to A updates B, then C, then D (A6)', () => {
    const sql = recalcSql('t', edits, base, 7, 'A');
    const at = (c: string) => sql.findIndex(s => s.includes(`SET "${c}"`));
    expect(at('B')).toBeGreaterThanOrEqual(0);
    expect(at('C')).toBeGreaterThan(at('B'));
    expect(at('D')).toBeGreaterThan(at('C'));
    expect(sql.every(s => s.includes('WHERE __rid = 7'))).toBe(true);
  });
  it('formulas made in another order still run after what they read', () => {
    // C is made first reading a plain column, then filled with a formula reading B, which is made after
    const e2: BigEdit[] = [
      { id: '1', op: 'addColumn', name: 'C', type: 'DOUBLE' },
      { id: '2', op: 'addColumn', name: 'B', type: 'DOUBLE', formula: '=[A]*2' },
      { id: '3', op: 'fillColumn', col: 'C', type: 'DOUBLE', value: null, formula: '=[B]+1' } as BigEdit,
    ];
    const sql = recalcSql('t', e2, base, null, 'A');
    expect(sql.findIndex(s => s.includes('SET "B"'))).toBeLessThan(sql.findIndex(s => s.includes('SET "C"')));
  });
  it('an unrelated change runs nothing', () => {
    expect(recalcSql('t', edits, ['A', 'Z'], 7, 'Z')).toEqual([]);
  });
  it('cell formulas that read other rows are listed as out of date (A7)', () => {
    const e: BigEdit[] = [{ id: '1', op: 'set', rid: 3, col: 'A', type: 'DOUBLE', value: 1, old: 0, formula: '=A3-A2' }];
    expect(crossRowFormulaCells(e, ['A']).map(f => f.formula)).toEqual(['=A3-A2']);
    const own: BigEdit[] = [{ id: '1', op: 'set', rid: 3, col: 'B', type: 'DOUBLE', value: 1, old: 0, formula: '=[@A]*2' }];
    expect(crossRowFormulaCells(own, ['A', 'B'])).toEqual([]);
  });
});

describe('A8: a file column called __rid', () => {
  it('is moved to a free name so it is never taken for the row id', () => {
    expect(ridClash(['ID', '__rid'])).toEqual({ from: '__rid', to: '__rid (file)' });
    expect(ridClash(['__RID', '__RID (file)'])).toEqual({ from: '__RID', to: '__RID (file 2)' });
    expect(ridClash(['ID', 'Amount'])).toBeNull();
    expect(RID).toBe('__rid');
  });
});

describe('A9: lookups with repeated keys', () => {
  function build(customers: Raw[][]) {
    let wb: Workbook = createWorkbook();
    wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows: [['Customer ID', 'Amount'], [101, 10], [102, 20], [101, 5]] };
    wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 3, c2: 1 }, 'Sales').wb;
    const r = addSheet(wb, 'Customers', customers);
    wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: customers.length - 1, c2: 1 }, 'Customers').wb;
    const [S, C] = wb.tables;
    wb = { ...wb, relationships: [{ id: 'r0', fromTable: S.id, fromColumn: 'Customer ID', toTable: C.id, toColumn: 'Customer ID', active: true }] };
    const m = new Model(wb, new CalcEngine(wb));
    return runQuery(m, { category: [{ table: C.id, column: 'Region' }], values: [{ table: S.id, column: 'Amount', agg: 'sum' }], filters: [] });
  }
  it('says how many rows took the first entry when repeats differ', () => {
    const q = build([['Customer ID', 'Region'], [101, 'North'], [102, 'South'], [101, 'East']]);
    expect(q.notes?.join(' ')).toMatch(/with different details \(like 101\), so 2 rows of Sales take the first entry's details and the other 1 entry is not used/);
  });
  it('an exact repeat changes nothing and is not reported', () => {
    const q = build([['Customer ID', 'Region'], [101, 'North'], [102, 'South'], [101, 'North']]);
    expect(q.notes ?? []).toEqual([]);
  });
});

describe('A10: ANOVA on groups with no difference', () => {
  it('identical constant groups are not "different"', () => {
    const r = anova([[5, 5, 5], [5, 5, 5]])!;
    expect(r.F).toBe(0);
    expect(r.p).toBe(1);
    expect(r.eta2).toBe(0);
  });
  it('constant groups that differ are still a clear difference', () => {
    const r = anova([[5, 5, 5], [7, 7, 7]])!;
    expect(r.p).toBe(0);
  });
  it('ordinary data is unchanged', () => {
    const r = anova([[1, 2, 3], [4, 5, 6]])!;
    expect(r.F).toBeCloseTo(13.5, 6);
  });
});

describe('A11: order is checked on long lists', () => {
  it('reversing 5,001 items finds them out of order', () => {
    const a = Array.from({ length: 5001 }, (_, i) => ({ value: 'ID' + i, pos: i + 1 }));
    const b = a.slice().reverse().map((x, i) => ({ ...x, pos: i + 1 }));
    const r = reconcileLists(a, b, { sequence: true });
    expect(r.matched).toBe(1);
    expect(r.outOfOrder.length).toBe(5000);
    expect(r.orderNotChecked).toBeUndefined();
  });
  it('the fast match agrees with a plain longest-common-subsequence', () => {
    const plain = (x: string[], y: string[]) => {
      const dp = Array.from({ length: x.length + 1 }, () => new Array(y.length + 1).fill(0));
      for (let i = x.length - 1; i >= 0; i--) for (let j = y.length - 1; j >= 0; j--) dp[i][j] = x[i] === y[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
      return dp[0][0];
    };
    let seed = 7;
    const rnd = () => (seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648;
    for (let k = 0; k < 40; k++) {
      const x = Array.from({ length: 30 }, () => String(Math.floor(rnd() * 8)));
      const y = Array.from({ length: 25 }, () => String(Math.floor(rnd() * 8)));
      const p = lcsPairs(x, y)!;
      expect(p.length).toBe(plain(x, y));
      for (let i = 1; i < p.length; i++) { expect(p[i][0]).toBeGreaterThan(p[i - 1][0]); expect(p[i][1]).toBeGreaterThan(p[i - 1][1]); }
      for (const [i, j] of p) expect(x[i]).toBe(y[j]);
    }
  });
  it('when the order truly cannot be checked, the result says so', () => {
    const a = Array.from({ length: 6000 }, (_, i) => ({ value: 'same', pos: i + 1 }));
    const r = reconcileLists(a, a, { sequence: true });
    expect(r.orderNotChecked).toMatch(/too often to check their order/);
  });
});

describe('A12: GENERATESERIES past its cap is an error, not a shorter series', () => {
  let wb: Workbook = createWorkbook();
  wb.sheets[0] = { ...wb.sheets[0], name: 'T', rows: [['X'], [1]] };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 1, c2: 0 }, 'T').wb;
  const m = new Model(wb, new CalcEngine(wb));
  it('200,000 rows are made in full', () => {
    expect(m.evalMeasure('COUNTROWS(GENERATESERIES(1, 200000))', [])).toBe(200000);
  });
  it('past the cap it is an error naming the cap', () => {
    const v = m.evalMeasure(`COUNTROWS(GENERATESERIES(1, ${SERIES_LIMIT + 1}))`, []);
    expect(isError(v)).toBe(true);
  });
});

describe('A13: inferred one side checks every row, not the first 200,000', () => {
  it('a repeat after the sample is found', () => {
    const col = Array.from({ length: SAMPLE_ROWS + 10 }, (_, i) => 'K' + i);
    col.push('K5');
    const seen = new Set(col.slice(0, SAMPLE_ROWS).map(v => v.toLowerCase()));
    expect(repeatsAfter(col, SAMPLE_ROWS, seen)).toBe(true);
    expect(repeatsAfter(col.slice(0, -1), SAMPLE_ROWS, seen)).toBe(false);
  });
  it('a lookup with a late repeat is not suggested as the one side', () => {
    let wb: Workbook = createWorkbook();
    const n = SAMPLE_ROWS + 5;
    const ids: Raw[][] = [['Customer ID', 'Name'], ...Array.from({ length: n }, (_, i) => ['C' + i, 'N' + i] as Raw[]), ['C1', 'Dup']];
    wb.sheets[0] = { ...wb.sheets[0], name: 'Customers', rows: ids };
    wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: ids.length - 1, c2: 1 }, 'Customers').wb;
    const r = addSheet(wb, 'Orders', [['Customer ID', 'Amount'], ['C1', 1], ['C2', 2], ['C3', 3], ['C4', 4]]);
    wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: 4, c2: 1 }, 'Orders').wb;
    const s = suggestRelationships(new Model(wb, new CalcEngine(wb)), []);
    expect(s.some(x => x.toColumn === 'Customer ID' && wb.tables.find(t => t.id === x.toTable)?.name === 'Customers')).toBe(false);
  }, 60000);
});
