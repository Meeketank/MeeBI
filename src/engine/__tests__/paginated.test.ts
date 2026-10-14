import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { runQuery } from '../query';
import { createWorkbook, createTable } from '../workbook';
import type { Raw, Workbook, FieldRef } from '../types';
import { tableLayout, matrixLayout, paginate, linesPerPage, pageSize, defaultSpec, type ReportLine, type PaginatedSpec } from '../paginated';
import { headerFooterText } from '../objects';

function build() {
  let wb: Workbook = createWorkbook();
  const rows: Raw[][] = [
    ['Region', 'Product', 'Units', 'Revenue'],
    ['North', 'Widget', 10, 100],
    ['South', 'Gadget', 5, 250],
    ['North', 'Gadget', 2, 100],
    ['South', 'Widget', 8, 80],
    ['North', 'Widget', 1, 10],
    ['East', 'Gizmo', 4, 40],
  ];
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: rows.length - 1, c2: 3 }, 'Sales').wb;
  const S = wb.tables[0];
  wb = { ...wb, measures: [{ id: 'm1', name: 'Rev per Unit', tableId: S.id, formula: 'SUM(Sales[Revenue])/SUM(Sales[Units])', format: '0.00' }] };
  const model = new Model(wb, new CalcEngine(wb));
  const ds = model.dataset(S.id)!;
  const data = { headers: ds.headers, rows: Array.from({ length: ds.rowCount }, (_, r) => ds.cols.map(c => c[r])), types: ds.types, formats: ds.formats };
  return { wb, model, S, data };
}

const texts = (l: ReportLine) => l.cells.map(c => c.text);

describe('paginated report: table layout', () => {
  it('sorts by the group, with a heading and a subtotal for each group and a grand total', () => {
    const { data } = build();
    const lay = tableLayout(data, { groups: ['Region'], columns: ['Product', 'Units', 'Revenue'], subtotals: true, grandTotal: true });
    if (typeof lay === 'string') throw new Error(lay);
    expect(lay.head[0].map(h => h.text)).toEqual(['Product', 'Units', 'Revenue']);
    expect(lay.head[0].map(h => !!h.num)).toEqual([false, true, true]);
    const kinds = lay.lines.map(l => l.kind);
    expect(kinds).toEqual(['group', 'detail', 'subtotal', 'group', 'detail', 'detail', 'detail', 'subtotal', 'group', 'detail', 'detail', 'subtotal', 'total']);
    expect(texts(lay.lines[0])).toEqual(['Region: East']);
    expect(texts(lay.lines[7])).toEqual(['Total North (3 rows)', '13', '210']);
    expect(texts(lay.lines[12])).toEqual(['Grand total (6 rows)', '30', '580']);
  });

  it('nests groups, closing inner subtotals before outer ones, and checks the columns', () => {
    const { data } = build();
    const lay = tableLayout(data, { groups: ['Region', 'Product'], columns: ['Units'], subtotals: true, grandTotal: false });
    if (typeof lay === 'string') throw new Error(lay);
    const north = lay.lines.findIndex(l => l.cells[0].text === 'Region: North');
    expect(lay.lines.slice(north, north + 8).map(l => `${l.kind}${l.level}:${l.cells[0].text}`)).toEqual([
      'group0:Region: North', 'group1:Product: Gadget', 'detail2:2', 'subtotal1:Total Gadget (1 row)',
      'group1:Product: Widget', 'detail2:10', 'detail2:1', 'subtotal1:Total Widget (2 rows)',
    ]);
    expect(lay.lines[north + 8].cells[0].text).toBe('Total North (3 rows)');
    // percentages don't add up: their subtotal stays empty
    const pct = tableLayout({ headers: ['G', 'Rate', 'Amt'], rows: [['a', 0.1, 5], ['a', 0.2, 6]], types: ['text', 'number', 'number'], formats: [undefined, '0%', undefined] }, { groups: ['G'], columns: ['G', 'Rate', 'Amt'], subtotals: true, grandTotal: false });
    if (typeof pct === 'string') throw new Error(pct);
    expect(texts(pct.lines[pct.lines.length - 1])).toEqual(['Total a (2 rows)', '11']);
    expect(texts(pct.lines[1])).toEqual(['10%', '5']);
    expect(tableLayout(data, { groups: ['Nope'], columns: [], subtotals: true, grandTotal: true })).toMatch(/Nope/);
  });
});

describe('paginated report: matrix layout', () => {
  const runner = (model: Model, tableId: string, groups: string[], values: FieldRef[], across?: string) => (depth: number, a: boolean) =>
    runQuery(model, { category: groups.slice(0, depth).map(c => ({ table: tableId, column: c })), series: a && across ? { table: tableId, column: across } : undefined, values, filters: [] });

  it('totals by group with the model, so measures subtotal correctly', () => {
    const { model, S } = build();
    const values: FieldRef[] = [{ table: S.id, column: 'Revenue', agg: 'sum' }, { measure: 'm1' }];
    const lay = matrixLayout(runner(model, S.id, ['Region', 'Product'], values), { groups: ['Region', 'Product'], values: [{ column: 'Revenue', agg: 'sum' }, { measure: 'm1' }], subtotals: true, grandTotal: true },
      { groups: ['Region', 'Product'], values: ['Revenue', 'Rev per Unit'], formats: [undefined, '0.00'] });
    if (typeof lay === 'string') throw new Error(lay);
    expect(lay.head[0].map(h => h.text)).toEqual(['Product', 'Revenue', 'Rev per Unit']);
    const north = lay.lines.findIndex(l => l.cells[0].text === 'Region: North');
    expect(lay.lines.slice(north, north + 4).map(texts)).toEqual([
      ['Region: North'], ['Gadget', '100', '50.00'], ['Widget', '110', '10.00'], ['Total North', '210', '16.15'],
    ]);
    // the measure's grand total is the ratio of the totals, not a sum of ratios
    expect(texts(lay.lines[lay.lines.length - 1])).toEqual(['Grand total', '580', '19.33']);
  });

  it('spreads an across field into columns with a total column', () => {
    const { model, S } = build();
    const values: FieldRef[] = [{ table: S.id, column: 'Units', agg: 'sum' }];
    const lay = matrixLayout(runner(model, S.id, ['Region'], values, 'Product'), { groups: ['Region'], values: [{ column: 'Units' }], across: 'Product', subtotals: true, grandTotal: true },
      { groups: ['Region'], values: ['Units'], formats: [undefined] });
    if (typeof lay === 'string') throw new Error(lay);
    expect(lay.head[0].map(h => h.text)).toEqual(['Region', 'Gadget', 'Gizmo', 'Widget', 'Total']);
    expect(lay.width).toBe(5);
    expect(lay.lines.map(texts)).toEqual([
      ['East', '', '4', '', '4'], ['North', '2', '', '11', '13'], ['South', '5', '', '8', '13'], ['Grand total', '7', '4', '19', '30'],
    ]);
  });

  it('asks for a group and a value', () => {
    const { model, S } = build();
    const run = runner(model, S.id, [], []);
    expect(matrixLayout(run, { groups: [], values: [{ column: 'Units' }], subtotals: true, grandTotal: true }, { groups: [], values: [], formats: [] })).toMatch(/row group/);
  });
});

describe('paginated report: pages', () => {
  const g = (level: number, text: string): ReportLine => ({ kind: 'group', level, cells: [{ text }] });
  const d = (text: string, level = 1): ReportLine => ({ kind: 'detail', level, cells: [{ text }] });
  const st = (level: number, text: string): ReportLine => ({ kind: 'subtotal', level, cells: [{ text }] });

  it('repeats the group heading (continued) on a page that starts inside the group', () => {
    const lines = [g(0, 'North'), d('a'), d('b'), d('c'), d('d'), d('e'), st(0, 'Total North')];
    const pages = paginate(lines, 4);
    expect(pages.map(p => p.length)).toEqual([4, 4]);
    expect(pages[1][0]).toMatchObject({ kind: 'group', continued: true, cells: [{ text: 'North' }] });
    expect(pages[1].slice(1).map(l => l.cells[0].text)).toEqual(['d', 'e', 'Total North']);
    expect(pages.flat().filter(l => !l.continued)).toHaveLength(lines.length);
  });

  it('never leaves a group heading alone at the foot of a page', () => {
    const lines = [g(0, 'A'), d('a1'), d('a2'), g(0, 'B'), d('b1'), d('b2')];
    const pages = paginate(lines, 4);
    expect(pages[0].map(l => l.cells[0].text)).toEqual(['A', 'a1', 'a2']);
    expect(pages[1].map(l => l.cells[0].text)).toEqual(['B', 'b1', 'b2']);
  });

  it('repeats outer and inner headings for nested groups, and none before the grand total', () => {
    const lines = [g(0, 'North'), g(1, 'Gadget'), d('x', 2), d('y', 2), d('z', 2), st(1, 'Total Gadget'), st(0, 'Total North'), { kind: 'total', level: 0, cells: [{ text: 'Grand total' }] } as ReportLine];
    const pages = paginate(lines, 4);
    expect(pages[1].slice(0, 2).map(l => `${l.cells[0].text}${l.continued ? '*' : ''}`)).toEqual(['North*', 'Gadget*']);
    // a page starting with a group's subtotal repeats that group's heading over it
    expect(pages[2].map(l => `${l.cells[0].text}${l.continued ? '*' : ''}`)).toEqual(['North*', 'Total North', 'Grand total']);
    expect(paginate([d('a', 0), d('b', 0), { kind: 'total', level: 0, cells: [{ text: 'Grand total' }] }], 2)[1][0].cells[0].text).toBe('Grand total');
    expect(pages.flat().filter(l => !l.continued).map(l => l.cells[0].text)).toEqual(lines.map(l => l.cells[0].text));
  });

  it('always makes at least one page, and fits more lines on bigger paper', () => {
    expect(paginate([], 10)).toEqual([[]]);
    const a4 = linesPerPage({ paper: 'a4', orientation: 'portrait' }, 1);
    expect(linesPerPage({ paper: 'a4', orientation: 'landscape' }, 1)).toBeLessThan(a4);
    expect(linesPerPage({ paper: 'a3', orientation: 'portrait' }, 1)).toBeGreaterThan(a4);
    expect(linesPerPage({ paper: 'a4', orientation: 'portrait' }, 2, { title: true })).toBeLessThan(a4);
    expect(pageSize({ paper: 'letter', orientation: 'landscape' })).toEqual({ w: 1056, h: 816 });
  });

  it('numbers pages in the header and footer, and starts with sensible defaults', () => {
    const { S, data } = build();
    const spec: PaginatedSpec = defaultSpec('pr1', S, data);
    expect(spec).toMatchObject({ kind: 'table', groups: ['Region'], subtotals: true, grandTotal: true, paper: 'a4' });
    // an ID column (every value different) is not a group
    const ids = { headers: ['OrderID', 'Region', 'Amount'], types: ['text', 'text', 'number'] as ('text' | 'number')[], rows: [['SO-1', 'N', 1], ['SO-2', 'S', 2], ['SO-3', 'N', 3], ['SO-4', 'S', 4]] };
    expect(defaultSpec('p', S, ids)).toMatchObject({ groups: ['Region'], columns: ['OrderID', 'Amount'] });
    expect(headerFooterText(spec.footer!.c!, { sheet: '', file: 'Book', page: 2, pages: 5 })).toBe('Page 2 of 5');
  });
});
