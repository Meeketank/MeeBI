import { describe, it, expect } from 'vitest';
import { runSteps, describeQueryStep, foldSteps, type Frame, type QueryStep, type DatePart } from '../pipeline';
import { profileFrame, detectTypes, stepImpact, describeImpact, blankedWarning } from '../prepProfile';
import { queryToM, mStep } from '../powerQueryM';
import { mToQuery } from '../mSteps';
import { runMToFrame } from '../mEval';
import { incrementalBlocker } from '../incremental';
import { dateToSerial } from '../values';
import type { SavedQuery } from '../queries';

const messy: Frame = {
  headers: ['Name', 'Amount', 'Joined', 'Zip', 'Tags', 'Empty'],
  rows: [
    ['  Asha  Rao ', '1,200', '05-01-2024', '01234', 'a;b', null],
    ['Ben Lee', '35.5', '17-02-2024', '02345', 'c', ''],
    ['Cara', '#N/A', '01-03-2024', '03456', 'a;d;e', null],
    ['Dev', 'n/a', '', '04567', '', null],
  ],
};

const run = (f: Frame, ...steps: QueryStep[]) => { const r = runSteps(f, steps); if (r.error) throw new Error(r.error.message); return r.frame; };
const col = (f: Frame, h: string) => f.rows.map(r => r[f.headers.indexOf(h)]);

describe('cleaning steps', () => {
  it('trims and cleans text, turning blank text into null', () => {
    const f = run(messy, { kind: 'cleanText', columns: ['Name', 'Tags'] });
    expect(col(f, 'Name')).toEqual(['Asha Rao', 'Ben Lee', 'Cara', 'Dev']);
    expect(col(f, 'Tags')[3]).toBeNull();
  });

  it('sets several types at once and blanks what cannot be read', () => {
    const f = run(messy, { kind: 'changeTypes', columns: [{ column: 'Amount', to: 'number' }, { column: 'Joined', to: 'date' }] });
    expect(col(f, 'Amount')).toEqual([1200, 35.5, null, null]);
    expect(col(f, 'Joined')[0]).toBe(dateToSerial(2024, 1, 5));
    expect(f.formats?.[2]).toBe('dd-mm-yyyy');
  });

  it('removes rows with errors, empty columns and fills blanks', () => {
    const f = run(messy, { kind: 'removeErrors' }, { kind: 'removeEmptyColumns' }, { kind: 'replaceBlanks', columns: ['Joined'], value: 'unknown' });
    expect(f.headers).toEqual(['Name', 'Amount', 'Joined', 'Zip', 'Tags']);
    expect(f.rows).toHaveLength(3);
    expect(col(f, 'Joined')[2]).toBe('unknown');
  });

  it('splits a column into rows', () => {
    const f = run(messy, { kind: 'keepColumns', columns: ['Name', 'Tags'] }, { kind: 'splitColumn', column: 'Tags', by: 'delimiter', delimiter: ';', at: 'each', into: 'rows' });
    expect(f.rows.length).toBe(7);
    expect(col(f, 'Tags')).toEqual(['a', 'b', 'c', 'a', 'd', 'e', null]);
  });

  it('extracts text in place or into a new column', () => {
    const codes: Frame = { headers: ['Code'], rows: [['INV-2024-001'], ['INV-2023-417'], ['tel: +91 98-765']] };
    expect(col(run(codes, { kind: 'extractText', column: 'Code', mode: 'after', delimiter: '-', name: 'Rest' }), 'Rest')).toEqual(['2024-001', '2023-417', '765']);
    expect(col(run(codes, { kind: 'extractText', column: 'Code', mode: 'between', delimiter: '-', end: '-' }), 'Code')).toEqual(['2024', '2023', null]);
    expect(col(run(codes, { kind: 'extractText', column: 'Code', mode: 'first', n: 3 }), 'Code')).toEqual(['INV', 'INV', 'tel']);
    expect(col(run(codes, { kind: 'extractText', column: 'Code', mode: 'last', n: 3 }), 'Code')).toEqual(['001', '417', '765']);
    expect(col(run(codes, { kind: 'extractText', column: 'Code', mode: 'range', start: 5, n: 4 }), 'Code')).toEqual(['2024', '2023', ' +91']);
    expect(col(run(codes, { kind: 'extractText', column: 'Code', mode: 'digits' }), 'Code')).toEqual(['2024001', '2023417', '9198765']);
    expect(col(run(codes, { kind: 'extractText', column: 'Code', mode: 'length', name: 'Len' }), 'Len')).toEqual([12, 12, 15]);
  });

  it('rounds and does arithmetic on numbers, leaving text alone', () => {
    const f: Frame = { headers: ['x'], rows: [[2.345], [-2.5], ['7'], ['n/a'], [null]] };
    expect(col(run(f, { kind: 'numberOp', column: 'x', op: 'round', value: 2 }), 'x')).toEqual([2.35, -2.5, 7, 'n/a', null]);
    expect(col(run(f, { kind: 'numberOp', column: 'x', op: 'round', value: 0 }), 'x')).toEqual([2, -3, 7, 'n/a', null]);
    expect(col(run(f, { kind: 'numberOp', column: 'x', op: 'roundDown', value: 0 }), 'x')).toEqual([2, -3, 7, 'n/a', null]);
    expect(col(run(f, { kind: 'numberOp', column: 'x', op: 'multiply', value: 10 }), 'x')).toEqual([23.45, -25, 70, 'n/a', null]);
    expect(col(run(f, { kind: 'numberOp', column: 'x', op: 'abs' }), 'x')).toEqual([2.345, 2.5, 7, 'n/a', null]);
    expect(runSteps(f, [{ kind: 'numberOp', column: 'x', op: 'divide', value: 0 }]).error?.message).toMatch(/zero/);
  });

  it('adds date parts', () => {
    const d = dateToSerial(2024, 2, 17);   // a Saturday
    const f: Frame = { headers: ['Date'], rows: [[d], ['01-01-2024'], [null]] };
    const parts = (part: DatePart) => { const g = run(f, { kind: 'datePart', column: 'Date', part }); return col(g, g.headers[1]); };
    expect(parts('year')).toEqual([2024, 2024, null]);
    expect(parts('quarter')).toEqual([1, 1, null]);
    expect(parts('monthName')).toEqual(['February', 'January', null]);
    expect(parts('dayName')).toEqual(['Saturday', 'Monday', null]);
    expect(parts('dayOfWeek')).toEqual([6, 1, null]);
    expect(parts('endOfMonth')[0]).toBe(dateToSerial(2024, 2, 29));
    expect(parts('weekOfYear')).toEqual([7, 1, null]);
    expect(run(f, { kind: 'datePart', column: 'Date', part: 'startOfMonth' }).formats?.[1]).toBe('dd-mm-yyyy');
  });

  it('reorders, duplicates, keeps ranges, reverses and transposes', () => {
    const f: Frame = { headers: ['a', 'b', 'c'], rows: [[1, 2, 3], [4, 5, 6], [7, 8, 9]] };
    expect(run(f, { kind: 'reorderColumns', columns: ['c', 'a'] }).headers).toEqual(['c', 'a', 'b']);
    expect(run(f, { kind: 'duplicateColumn', column: 'b' }).headers).toEqual(['a', 'b', 'c', 'b - Copy']);
    expect(run(f, { kind: 'keepBottom', n: 2 }).rows).toEqual([[4, 5, 6], [7, 8, 9]]);
    expect(run(f, { kind: 'removeBottom', n: 2 }).rows).toEqual([[1, 2, 3]]);
    expect(run(f, { kind: 'keepRange', start: 2, n: 1 }).rows).toEqual([[4, 5, 6]]);
    expect(run(f, { kind: 'reverseRows' }).rows[0]).toEqual([7, 8, 9]);
    const t = run(f, { kind: 'transpose' }, { kind: 'promoteHeaders' });
    expect(t.headers).toEqual(['a', '1', '4', '7']);
    expect(t.rows).toEqual([['b', 2, 5, 8], ['c', 3, 6, 9]]);
  });

  it('keeps only duplicates', () => {
    const f: Frame = { headers: ['k', 'v'], rows: [['A', 1], ['b', 2], ['a ', 3], ['c', 4]] };
    expect(run(f, { kind: 'keepDuplicates', columns: ['k'] }).rows).toEqual([['A', 1], ['a ', 3]]);
  });

  it('skips a switched-off step everywhere', () => {
    const steps: QueryStep[] = [{ kind: 'keepTop', n: 1, off: true }, { kind: 'removeColumns', columns: ['Empty'] }];
    expect(run(messy, ...steps).rows).toHaveLength(4);
    expect(incrementalBlocker(steps)).toBeNull();
    const fold = foldSteps('SELECT * FROM t', messy.headers, steps, 'duckdb');
    expect(fold.folded).toBe(2);
    expect(fold.sql).not.toMatch(/LIMIT/);
    const q: SavedQuery = { id: 'q', name: 'Q', source: { kind: 'table', table: 'Raw' }, steps };
    expect(queryToM(q, { tableRef: () => null }).expression).not.toMatch(/FirstN/);
  });
});

describe('column quality and step impact', () => {
  it('profiles valid, empty, error, distinct and untidy values', () => {
    const p = profileFrame(messy);
    const amount = p.find(c => c.name === 'Amount')!;
    expect(amount).toMatchObject({ valid: 3, errors: 1, empty: 0, numericText: 2, kind: 'text' });
    expect(p.find(c => c.name === 'Name')!.untidyText).toBe(2);
    expect(p.find(c => c.name === 'Empty')!.kind).toBe('empty');
    expect(p.find(c => c.name === 'Zip')!.unique).toBe(4);
  });

  it('suggests types but keeps codes with leading zeros as text', () => {
    const s = detectTypes(messy);
    expect(s.find(x => x.column === 'Joined')?.to).toBe('date');
    expect(s.find(x => x.column === 'Zip')).toBeUndefined();
    // "n/a" is one of three, so Amount is not 95% numbers
    expect(s.find(x => x.column === 'Amount')).toBeUndefined();
    const clean: Frame = { headers: ['n', 'ok'], rows: [['1'], ['2.5'], ['3']].map((r, i) => [...r, i % 2 ? 'yes' : 'no']) };
    expect(detectTypes(clean).map(x => x.to)).toEqual(['number', 'boolean']);
  });

  it('reports rows removed and values a type change blanked', () => {
    const step: QueryStep = { kind: 'changeType', column: 'Amount', to: 'number' };
    const after = run(messy, step);
    const i = stepImpact(messy, after, step);
    expect(i.blanked).toEqual([{ column: 'Amount', count: 2, examples: ['#N/A', 'n/a'] }]);
    expect(blankedWarning(i)).toMatch(/2 values in Amount became blank/);
    const f = { kind: 'filterRows', column: 'Name', op: 'contains', value: 'a' } as const;
    expect(describeImpact(stepImpact(messy, run(messy, f), f))).toMatch(/4 → 2 rows \(2 removed\)/);
  });
});

describe('cleaning steps as Power Query M', () => {
  const steps: QueryStep[] = [
    { kind: 'cleanText', columns: ['Name'] },
    { kind: 'changeTypes', columns: [{ column: 'Amount', to: 'number' }] },
    { kind: 'replaceBlanks', columns: ['Tags'], value: 'none' },
    { kind: 'extractText', column: 'Name', mode: 'first', n: 2, name: 'Initials' },
    { kind: 'numberOp', column: 'Amount', op: 'round', value: 0 },
    { kind: 'duplicateColumn', column: 'Zip' },
    { kind: 'reorderColumns', columns: ['Zip'] },
    { kind: 'keepBottom', n: 3 },
    { kind: 'reverseRows' },
    { kind: 'removeErrors' },
    { kind: 'removeEmptyColumns' },
    { kind: 'splitColumn', column: 'Tags', by: 'delimiter', delimiter: ';', at: 'each', into: 'rows' },
  ];

  it('maps back to the same steps from the M it writes', () => {
    const q: SavedQuery = { id: 'q', name: 'Q', source: { kind: 'table', table: 'Raw' }, steps };
    const m = queryToM(q, { tableRef: n => `#"${n}"` });
    const back = mToQuery(m.expression, { tables: ['Raw'] });
    // a one-column type change comes back as the single-column step, which does the same
    expect(back.steps.map(s => s.kind)).toEqual(steps.map(s => (s.kind === 'changeTypes' ? 'changeType' : s.kind)));
    expect(back.steps[3]).toEqual(steps[3]);
  });

  it('runs in the M engine with the same result', async () => {
    const tbl: Frame = { headers: ['Name', 'Amount', 'Zip', 'Tags'], rows: [[' Asha ', '12.6', '01234', 'a;b'], ['Ben', '3', '02345', null], ['Cara', '7.4', '03456', 'c']] };
    const ss: QueryStep[] = [steps[0], steps[1], steps[2], steps[4], steps[5], steps[6], steps[11]];
    const q: SavedQuery = { id: 'q', name: 'Q', source: { kind: 'table', table: 'Raw' }, steps: ss };
    const m = queryToM(q, { tableRef: n => `Excel.CurrentWorkbook(){[Name = "${n}"]}[Content]` });
    const fromM = await runMToFrame(m.expression, { dateOrder: 'dmy', table: n => (n === 'Raw' ? tbl : null), tableNames: () => ['Raw'] }, async () => '');
    const here = run(tbl, ...ss);
    expect(fromM.headers).toEqual(here.headers);
    expect(fromM.rows.map(r => r.map(v => (v === null ? null : String(v))))).toEqual(here.rows.map(r => r.map(v => (v === null ? null : String(v)))));
  });

  it('writes Power Query M for every new step', () => {
    for (const s of steps) expect(mStep(s, 'Prev', { tableRef: () => null })).toMatch(/^(Table\.|let )/);
    expect(mStep({ kind: 'datePart', column: 'D', part: 'year' }, 'P', { tableRef: () => null })).toBe('Table.AddColumn(P, "Year", each Date.Year([D]), Int64.Type)');
    expect(mStep({ kind: 'keepDuplicates', columns: ['k'] }, 'P', { tableRef: () => null })).toMatch(/Table\.Join\(P, cols, dupes, cols, JoinKind\.Inner\)/);
  });

  it('describes every new step in plain English', () => {
    for (const s of steps) expect(describeQueryStep(s)).not.toMatch(/undefined/);
    expect(describeQueryStep({ kind: 'numberOp', column: 'Price', op: 'multiply', value: 1.18 })).toBe('Multiply Price by 1.18');
  });
});
