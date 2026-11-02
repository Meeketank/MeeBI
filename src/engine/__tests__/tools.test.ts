import { describe, it, expect } from 'vitest';
import { itemsFrom, reconcileLists, reconcileRecords, toItems } from '../tools/reconcile';
import { dataSetFromGrid } from '../tools/tableData';
import { DEFAULT_FIX, fixData } from '../tools/dataFixer';
import { englishToFormula } from '../tools/englishFormula';
import { parseData, writeData, sniffFormat } from '../tools/formatTranslate';

const items = (...v: string[]) => toItems(v).items;

describe('reconciling two lists', () => {
  it('without sequence finds missing and duplicate names whatever their order', () => {
    const r = reconcileLists(items('Asha Rao', 'Ravi Shah', 'Meera K', 'Ravi Shah'), items('meera k', 'Asha  Rao', 'Dev Patel'));
    expect(r.missingInB.map(x => x.value)).toEqual(['Ravi Shah', 'Ravi Shah']);
    expect(r.missingInA.map(x => x.value)).toEqual(['Dev Patel']);
    expect(r.duplicatesA).toEqual([{ value: 'Ravi Shah', count: 2, positions: [2, 4] }]);
    expect(r.matched).toBe(2);
  });

  it('with sequence reports an item in a different place as out of order, not missing', () => {
    const r = reconcileLists(items('A', 'B', 'C', 'D'), items('A', 'C', 'B', 'D', 'E'), { sequence: true });
    expect(r.matched).toBe(3);
    expect(r.outOfOrder).toHaveLength(1);
    expect(r.missingInB).toEqual([]);
    expect(r.missingInA.map(x => x.value)).toEqual(['E']);
  });

  it('with sequence one missing item does not push the rest out of step', () => {
    const r = reconcileLists(items('A', 'B', 'C', 'D'), items('A', 'C', 'D'), { sequence: true });
    expect(r.missingInB.map(x => x.value)).toEqual(['B']);
    expect(r.outOfOrder).toEqual([]);
    expect(r.matched).toBe(3);
  });

  it('compares the Names column of one sheet with the Student column of another', () => {
    const a = dataSetFromGrid('File1', [['Sr', 'Names'], [1, 'Asha'], [2, 'Ravi'], [3, 'Meera']]);
    const b = dataSetFromGrid('File2', [['Student', 'Marks'], ['Meera', 90], ['Asha', 80]]);
    const r = reconcileLists(itemsFrom(a, { kind: 'column', column: 'Names' }).items, itemsFrom(b, { kind: 'column', column: 'Student' }).items);
    expect(r.missingInB.map(x => x.value)).toEqual(['Ravi']);
    expect(r.missingInB[0].at).toBe('File1!B3');
  });

  it('matches records by key and lists the columns that differ', () => {
    const a = dataSetFromGrid('A', [['Id', 'Amount', 'City'], [1, 100, 'Pune'], [2, 200, 'Delhi'], [3, 50, 'Goa']]);
    const b = dataSetFromGrid('B', [['Ref', 'Total', 'Town'], [1, 100, 'Pune'], [2, 250, 'Delhi'], [4, 10, 'Agra']]);
    const r = reconcileRecords(a, b, 'Id', 'Ref', [{ a: 'Amount', b: 'Total' }, { a: 'City', b: 'Town' }]);
    expect(r.matched).toBe(2);
    expect(r.mismatched).toHaveLength(1);
    expect(r.mismatched[0].changes[0]).toMatchObject({ a: '100'.replace('100', '200'), b: '250' });
    expect(r.missingInB.map(x => x.key)).toEqual(['3']);
    expect(r.missingInA.map(x => x.key)).toEqual(['4']);
  });
});

describe('data fixer', () => {
  it('cleans spaces, placeholders, text numbers, dates, case, spelling and duplicates', () => {
    const ds = dataSetFromGrid('T', [
      ['NAME', 'City', 'Amount', 'Joined date', 'Email'],
      ['  asha  rao ', 'Mumbai', '1,200', '03/04/2026', 'ASHA@X.COM'],
      ['RAVI SHAH', 'Mumbai', 'N/A', '4 Mar 2026', 'ravi@x.com'],
      ['Meera Kale', 'Mumbay', '300', '2026-03-05', 'meera@x.com'],
      [null, null, null, null, null],
      ['Dev Patel', 'Mumbai', '400', '06-03-2026', 'dev@x.com'],
      ['Dev Patel', 'Mumbai', '400', '06-03-2026', 'dev@x.com'],
    ]);
    const r = fixData(ds, { ...DEFAULT_FIX, duplicates: true });
    expect(r.data.headers[0]).toBe('Name');
    expect(r.data.rows).toHaveLength(4);
    expect(r.data.rows[0]).toEqual(['Asha Rao', 'Mumbai', 1200, '2026-04-03', 'asha@x.com']);
    expect(r.data.rows[1][2]).toBeNull();
    expect(r.data.rows[2][1]).toBe('Mumbai');
    expect(r.counts.duplicates).toBe(1);
    expect(r.counts['blank rows']).toBe(1);
  });
});

describe('English to formula', () => {
  const ds = dataSetFromGrid('Sales', [['Region', 'Product', 'Units', 'Sales Amount'], ['North', 'Pen', 5, 100], ['South', 'Ink', 7, 250], ['North', 'Pen', 2, 40]]);
  it.each([
    ['total sales amount', '=SUM($D$2:$D$4)'],
    ['average units', '=AVERAGE($C$2:$C$4)'],
    ['total sales amount where region is North', '=SUMIFS($D$2:$D$4, $A$2:$A$4, "North")'],
    ['count where product is Pen', '=COUNTIFS($B$2:$B$4, "Pen")'],
    ['total sales amount where units > 3', '=SUMIFS($D$2:$D$4, $C$2:$C$4, ">3")'],
    ['running total of units', '=SUM($C$2:C2)'],
    ['rank of sales amount', '=RANK(D2, $D$2:$D$4, 0)'],
    ['highest sales amount', '=MAX($D$2:$D$4)'],
    ['units as a percentage of total', '=C2/SUM($C$2:$C$4)'],
    ['join region and product with a comma', '=TEXTJOIN(", ", TRUE, A2, B2)'],
    ['if units > 4 then "High" else "Low"', '=IF(C2>4, "High", "Low")'],
  ])('%s', (q, f) => { expect(englishToFormula(q, { data: ds })?.formula).toBe(f); });
  it('returns null for words it cannot read', () => { expect(englishToFormula('make me a sandwich', { data: ds })).toBeNull(); });
});

describe('format translator', () => {
  const ds = dataSetFromGrid('People', [['Name', 'Age', 'Note'], ['Asha', 30, 'likes "tea", coffee'], ['Ravi', 25, null]]);
  it('round-trips through every text format', () => {
    for (const f of ['csv', 'tsv', 'json', 'ndjson', 'markdown', 'sql', 'yaml', 'semicolon', 'pipe'] as const) {
      const text = writeData(ds, f);
      const back = parseData(text, f);
      expect(back.headers, f).toEqual(ds.headers);
      expect(back.rows.map(r => r.map(c => (c === '' ? null : c))), f).toEqual(ds.rows.map(r => r.map(c => (typeof c === 'number' && f === 'semicolon' ? c : c))));
    }
  });
  it('sniffs formats', () => {
    expect(sniffFormat('[{"a":1}]')).toBe('json');
    expect(sniffFormat('a\tb\n1\t2')).toBe('tsv');
    expect(sniffFormat('INSERT INTO t (a) VALUES (1);')).toBe('sql');
    expect(sniffFormat('| a | b |\n| --- | --- |\n| 1 | 2 |')).toBe('markdown');
  });
  it('writes xml and html', () => {
    expect(writeData(ds, 'xml')).toContain('<Name>Asha</Name>');
    expect(writeData(ds, 'html')).toContain('<th>Name</th>');
  });
});

import { summarize } from '../tools/summary';
describe('data analyzer', () => {
  it('summarises a table in words', () => {
    const ds = dataSetFromGrid('S', [['Date', 'Region', 'Sales'], ['2026-01-05', 'North', 100], ['2026-02-05', 'South', 300], ['2026-03-05', 'North', 200], ['2026-03-06', 'North', 200], ['2026-03-06', 'North', 200], ['2026-03-07', 'South', ''], ['2026-03-08', 'North', 150], ['2026-03-09', 'South', 120], ['2026-03-10', 'North', 90]]);
    const s = summarize(ds);
    expect(s.headline).toContain('9 rows and 3 columns');
    expect(s.points.join(' ')).toMatch(/Sales: total 1,?360/);
    expect(s.points.join(' ')).toMatch(/Region: 2 different values; most common is North/);
    expect(s.warnings.join(' ')).toMatch(/Sales/);
    expect(s.duplicateRows).toBe(1);
  });
});
