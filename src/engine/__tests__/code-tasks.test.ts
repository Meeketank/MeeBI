// Everyday tasks asked in any words ("python code for removing duplicates", "dax running total"),
// written in DAX, Power Query (M), SQL and Python. Every task's DAX and M runs in MeeBI's engines,
// its SQL in DuckDB, and its Python compiles; free-form asks are read as the right task.

import { describe, it, expect, beforeAll } from 'vitest';
import { createRequire } from 'module';
import path from 'node:path';
import { loadPyodide, type PyodideInterface } from 'pyodide';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { Model } from '../model';
import { CalcEngine } from '../calc';
import { runDaxQuery } from '../daxQuery';
import { runMToFrame } from '../mEval';
import { frameFromDataset } from '../../io/sources';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';
import { serialToParts } from '../values';
import { generateCode } from '../code/generate';
import { RECIPES, recipeContext, recipeExample } from '../code/recipes';
import { splitSqlStatements, stripSqlComments } from '../code/common';
import type { Workbook, Raw } from '../types';
const D = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
const ROWS: Raw[][] = [
  ['Order Date', 'Customer', 'Region', 'Product', 'Units', 'Unit Price', 'Sales', 'Profit'],
  [D(2025, 1, 5), 'Mary Smith', 'East', 'Widget', 10, 10, 100, 60],
  [D(2025, 1, 20), 'john  doe', 'West', 'Gadget', 5, 50, 250, 200],
  [D(2025, 2, 3), 'Ann Lee', 'East', 'Gadget', 2, 50, 100, 80],
  [D(2025, 3, 9), null, 'North', 'Widget', 8, 10, 80, null],
  [D(2025, 3, 15), 'Bo Chan', 'West', 'Widget', 1, 10, 10, 5],
  [D(2026, 4, 2), 'Mary Smith', 'South', 'Gizmo', 4, 30, 120, 30],
  [D(2026, 4, 2), 'Mary Smith', 'South', 'Gizmo', 4, 30, 120, 30],
];
const TGT: Raw[][] = [['Region', 'Target', 'Manager'], ['East', 300, 'Ravi'], ['West', 200, 'Lin'], ['North', 100, 'Sam'], ['South', 150, 'Ola']];
let model: Model; let conn: any; let py: PyodideInterface;
const iso = (n: number) => { const p = serialToParts(n); return `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`; };
beforeAll(async () => {
  let wb: Workbook = createWorkbook();
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows: ROWS, colStyles: { 0: { nf: 'dd-mm-yyyy' } } };
  const s2 = createSheet('Targets', TGT);
  wb = { ...wb, sheets: [wb.sheets[0], s2] };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: ROWS.length - 1, c2: 7 }, 'Sales').wb;
  wb = createTable(wb, s2.id, { r1: 0, c1: 0, r2: TGT.length - 1, c2: 2 }, 'Targets').wb;
  model = new Model(wb, new CalcEngine(wb));
  const require = createRequire(import.meta.url);
  const duckdb = require('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs');
  const dir = require.resolve('@duckdb/duckdb-wasm/dist/duckdb-eh.wasm').replace(/duckdb-eh\.wasm$/, '');
  const db = await duckdb.createDuckDB({ mvp: { mainModule: dir + 'duckdb-mvp.wasm', mainWorker: dir + 'duckdb-node-mvp.worker.cjs' }, eh: { mainModule: dir + 'duckdb-eh.wasm', mainWorker: dir + 'duckdb-node-eh.worker.cjs' } }, new duckdb.VoidLogger(), duckdb.NODE_RUNTIME);
  await db.instantiate(); db.open({ query: { castBigIntToDouble: true } }); conn = db.connect();
  const q = (v: Raw) => (v === null ? '' : typeof v === 'string' ? `"${v}"` : String(v));
  db.registerFileText('s.csv', [ROWS[0].join(','), ...ROWS.slice(1).map(r => [iso(r[0] as number), ...r.slice(1)].map(q).join(','))].join('\n'));
  conn.query(`CREATE TABLE "Sales" AS SELECT * FROM read_csv('s.csv', header = true, columns = {'Order Date': 'DATE', 'Customer': 'VARCHAR', 'Region': 'VARCHAR', 'Product': 'VARCHAR', 'Units': 'DOUBLE', 'Unit Price': 'DOUBLE', 'Sales': 'DOUBLE', 'Profit': 'DOUBLE'})`);
  db.registerFileText('t.csv', TGT.map(r => r.join(',')).join('\n'));
  conn.query(`CREATE TABLE "Targets" AS SELECT * FROM read_csv('t.csv', header = true, columns = {'Region': 'VARCHAR', 'Target': 'DOUBLE', 'Manager': 'VARCHAR'})`);
  py = await loadPyodide({ indexURL: path.resolve('node_modules/pyodide') + '/' });
}, 120_000);
async function runIn(lang: string, code: string): Promise<{ rows: number; headers: string[]; data: unknown[][] }> {
  if (lang === 'dax') { const r = runDaxQuery(model.wb, model.engine, code); const e = r.find(x => x.error); if (e) throw new Error(`${e.error}\n${code}`); const last = r[0]; return { rows: last.rows.length, headers: last.headers.map(h => h.replace(/^.*\[|\]$/g, '')), data: last.rows }; }
  if (lang === 'm') { const f = await runMToFrame(code, { table: n => { const t = model.wb.tables.find(x => x.name === n); return t ? frameFromDataset(model.dataset(t.id)!) : null; }, tableNames: () => model.wb.tables.map(t => t.name) }); return { rows: f.rows.length, headers: f.headers, data: f.rows }; }
  if (lang === 'sql') {
    let last: { headers: string[]; rows: unknown[][] } | null = null;
    // CURRENT_DATE stalls the Node build of DuckDB (the browser one is fine), so a fixed day stands in
    for (const st of splitSqlStatements(code)) { const b = stripSqlComments(st).trim().replace(/\bCURRENT_DATE\b/gi, "DATE '2026-06-30'"); if (!b) continue; try { last = arrowToFrame(conn.query(b) as ArrowTable); } catch (e) { throw new Error(`${(e as Error).message}\n${b}`); } }
    return { rows: last!.rows.length, headers: last!.headers, data: last!.rows };
  }
  py.runPython(`compile(${JSON.stringify(code)}, "task", "exec")`);
  return { rows: -1, headers: [], data: [] };
}

describe('every task in every language', () => {
  for (const r of RECIPES) {
    it(`${r.name} runs in DAX, M and SQL and compiles in Python`, async () => {
      const ctx = recipeContext(model, '')!;
      const ask = recipeExample(r, ctx);
      const rows: number[] = [];
      for (const lang of ['dax', 'm', 'sql', 'python'] as const) {
        const g = generateCode(model, ask, lang);
        expect(g.task, `"${ask}" in ${lang}`).toBe(r.id);
        expect(g.sections.find(x => x.heading === 'How the code works')!.lines.length).toBeGreaterThan(0);
        if (g.runs === false) continue;
        const res = await runIn(lang, g.code);
        if (lang !== 'python') rows.push(res.rows);
      }
      // the engines agree on how many rows come back (unpivot and outliers can differ only by blanks)
      if (rows.length === 3 && !['unpivot'].includes(r.id)) expect(new Set(rows).size, `${r.id}: ${rows.join(', ')}`).toBe(1);
    });
  }
});

describe('asks in any words', () => {
  const cases: [string, string][] = [
    ['make a python code for removing duplicates', 'dedupe'],
    ['write dax to calculate running total of sales', 'running'],
    ['sql query to get top 3 products per region by sales', 'topPer'],
    ['give me power query to unpivot units and sales', 'unpivot'],
    ['python script to find missing values', 'profile'],
    ['dax measure for yoy growth of profit', 'growth'],
    ['month over month change in sales', 'growth'],
    ['sql to find customers who ordered more than once', 'findDup'],
    ['create a calendar table in dax', 'dateTable'],
    ['python code to plot sales by month', 'chart'],
    ['if sales > 100 then "Big" else "Small"', 'bands'],
    ['segment customers by total sales', 'bands'],
    ['fill missing profit with the average', 'fill'],
    ['show me all columns where profit is blank', 'blankRows'],
    ['split customer into first and last name', 'split'],
    ['sales in the last 3 months', 'lastN'],
    ['bring in target from targets table', 'join'],
    ['how is units related to sales', 'corr'],
    ['forecast sales for next month', 'trend'],
    ['cumulative profit by month per region', 'running'],
    ['create a customers table with id, name, email and joined date', 'createTable'],
    ['read data.csv with pandas', 'readFile'],
  ];
  for (const [ask, task] of cases) it(`"${ask}" is ${task}`, () => expect(generateCode(model, ask, 'sql').task).toBe(task));

  it('keeps plain questions about the data as questions', () => {
    for (const q of ['calculate profit margin by region', 'average sales per customer', 'total units', 'sales of East region in 2025']) expect(generateCode(model, q, 'dax').mode).toBe('data');
  });

  it('gets the numbers right', async () => {
    const run = await runIn('sql', generateCode(model, 'cumulative profit by month per region', 'sql').code);
    expect(run.data.filter(r => r[0] === 'East').map(r => r[3])).toEqual([60, 140]);
    const seg = await runIn('dax', generateCode(model, 'segment customers by total sales', 'dax').code);
    expect(seg.data[0].slice(0, 2)).toEqual(['Mary Smith', 340]);
    const dup = await runIn('m', generateCode(model, 'sql to find customers who ordered more than once', 'm').code);
    expect(dup.data).toEqual([['Mary Smith', 3]]);
    const join = await runIn('dax', generateCode(model, 'bring in target from targets table', 'dax').code);
    expect(join.headers).toContain('Target');
    expect(join.data[0][join.headers.indexOf('Target')]).toBe(300);
  });

  it('still writes something useful when nothing matches', () => {
    const g = generateCode(model, 'zorblat the frobnicator', 'dax');
    expect(g.task).toBe('profile');
    expect(g.sections[0].lines.length).toBeGreaterThan(10);
  });

  it('works on the table that holds the number when the ask names another table', async () => {
    let wb: Workbook = createWorkbook();
    const orders: Raw[][] = [['OrderID', 'CustomerID', 'Revenue'], ['O1', 'C1', 500], ['O2', 'C2', 50], ['O3', 'C1', 400], ['O4', 'C3', 200], ['O5', 'C4', 10]];
    const custs: Raw[][] = [['CustomerID', 'Name', 'Region'], ['C1', 'Ann', 'East'], ['C2', 'Bo', 'West'], ['C3', 'Cy', 'East'], ['C4', 'Di', 'North']];
    wb.sheets[0] = { ...wb.sheets[0], name: 'Customers', rows: custs };
    const s2 = createSheet('Sales', orders);
    wb = { ...wb, sheets: [wb.sheets[0], s2] };
    wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: custs.length - 1, c2: 2 }, 'Customers').wb;
    wb = createTable(wb, s2.id, { r1: 0, c1: 0, r2: orders.length - 1, c2: 2 }, 'Sales').wb;
    const m2 = new Model(wb, new CalcEngine(wb));
    const g = generateCode(m2, 'make a python code to segment customers by total revenue into high medium low', 'sql');
    expect(g.task).toBe('bands');
    expect(g.code).toMatch(/GROUP BY "CustomerID"/);
    expect(g.code).toMatch(/SUM\("Revenue"\)/);
    expect(g.code).toMatch(/'Medium'/);
    expect(JSON.stringify(g.sections)).not.toMatch(/not in Sales/);
  });

  it('writes for a sample table when no data is loaded', () => {
    const g = generateCode(null, 'running total of sales by month', 'python');
    expect(g.task).toBe('running');
    expect(g.runs).toBe(false);
    expect(g.code).toMatch(/cumsum/);
  });
});
