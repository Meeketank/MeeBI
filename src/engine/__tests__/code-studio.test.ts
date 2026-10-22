// The Code studio's engine: English to DAX, Power Query (M), SQL and Python, and back again,
// with improvement suggestions. Every piece of DAX and M it writes is run in MeeBI's own engines,
// SQL is run in DuckDB, and Python is compiled, so the code it hands out is code that works.

import { describe, it, expect, beforeAll } from 'vitest';
import { createRequire } from 'module';
import path from 'node:path';
import { loadPyodide, type PyodideInterface } from 'pyodide';
import { createWorkbook, createTable } from '../workbook';
import { Model } from '../model';
import { CalcEngine } from '../calc';
import { runDaxQuery } from '../daxQuery';
import { runMToFrame } from '../mEval';
import { frameFromDataset } from '../../io/sources';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';
import { serialToParts } from '../values';
import { generateCode } from '../code/generate';
import { readIntent, cleanAsk } from '../code/intent';
import { readSpec, looksLikeSpec } from '../code/spec';
import { explainCode, askFromCode } from '../code/explain';
import { improveCode } from '../code/improve';
import { readResult } from '../code/readResult';
import { langAskedFor, splitSqlStatements, stripSqlComments, type CodeLang } from '../code/common';
import type { Workbook, Raw, Value } from '../types';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { buildPowerBiProject } from '../../io/powerbi';
import { validatePbip } from '../../io/pbiValidate';
import { CODE_SHEET, daxAsQueryText, mForPowerBi } from '../../io/codeExport';

const D = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
const ROWS: Raw[][] = [
  ['Order Date', 'Region', 'Product', 'Units', 'Unit Price', 'Sales', 'Profit'],
  [D(2025, 1, 5), 'East', 'Widget', 10, 10, 100, 60],
  [D(2025, 1, 20), 'West', 'Gadget', 5, 50, 250, 200],
  [D(2025, 2, 3), 'East', 'Gadget', 2, 50, 100, 80],
  [D(2025, 3, 9), 'North', 'Widget', 8, 10, 80, 40],
  [D(2025, 3, 15), 'West', 'Widget', 1, 10, 10, 5],
  [D(2026, 4, 2), 'South', 'Gizmo', 4, 30, 120, 30],
];

function makeModel(): Model {
  let wb: Workbook = createWorkbook();
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows: ROWS, colStyles: { 0: { nf: 'dd-mm-yyyy' } } };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: ROWS.length - 1, c2: 6 }, 'Sales').wb;
  return new Model(wb, new CalcEngine(wb));
}
const model = makeModel();

const dax = (code: string) => {
  const r = runDaxQuery(model.wb, model.engine, code);
  const bad = r.find(x => x.error);
  if (bad) throw new Error(`${bad.error}\n${code}`);
  return r;
};
const m = (code: string) => runMToFrame(code, {
  table: n => { const t = model.wb.tables.find(x => x.name === n); return t ? frameFromDataset(model.dataset(t.id)!) : null; },
  tableNames: () => model.wb.tables.map(t => t.name),
});
const col = (headers: string[], rows: Value[][], name: string) => { const i = headers.findIndex(h => h.replace(/^.*\[|\]$/g, '') === name); return rows.map(r => r[i]); };

// DuckDB (the engine SQL runs in) with the Sales table loaded, dates as dates, as the app does it
// eslint-disable-next-line @typescript-eslint/no-explicit-any
let conn: any;
let py: PyodideInterface;
beforeAll(async () => {
  const require = createRequire(import.meta.url);
  const duckdb = require('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs');
  const dir = require.resolve('@duckdb/duckdb-wasm/dist/duckdb-eh.wasm').replace(/duckdb-eh\.wasm$/, '');
  const db = await duckdb.createDuckDB({
    mvp: { mainModule: dir + 'duckdb-mvp.wasm', mainWorker: dir + 'duckdb-node-mvp.worker.cjs' },
    eh: { mainModule: dir + 'duckdb-eh.wasm', mainWorker: dir + 'duckdb-node-eh.worker.cjs' },
  }, new duckdb.VoidLogger(), duckdb.NODE_RUNTIME);
  await db.instantiate();
  db.open({ query: { castBigIntToDouble: true, castDecimalToDouble: true } });
  conn = db.connect();
  const iso = (n: number) => { const p = serialToParts(n); return `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`; };
  db.registerFileText('sales.csv', [ROWS[0].join(','), ...ROWS.slice(1).map(r => [iso(r[0] as number), ...r.slice(1)].join(','))].join('\n'));
  conn.query(`CREATE TABLE "Sales" AS SELECT * FROM read_csv('sales.csv', header = true, columns = {'Order Date': 'DATE', 'Region': 'VARCHAR', 'Product': 'VARCHAR', 'Units': 'DOUBLE', 'Unit Price': 'DOUBLE', 'Sales': 'DOUBLE', 'Profit': 'DOUBLE'})`);
  py = await loadPyodide({ indexURL: path.resolve('node_modules/pyodide') + '/' });
}, 90_000);

/** Run every statement; the last one that reads rows is the answer. */
function sql(code: string): { headers: string[]; rows: Value[][] } {
  let last = { headers: [] as string[], rows: [] as Value[][] };
  for (const st of splitSqlStatements(code)) {
    // CURRENT_DATE stalls the Node build of DuckDB (it works in the browser one), so a fixed day stands in
    const body = stripSqlComments(st).trim().replace(/\bCURRENT_DATE\b/gi, "DATE '2026-06-30'");
    if (!body) continue;
    let res;
    try { res = conn.query(body) as ArrowTable; } catch (e) { throw new Error(`${(e as Error).message}\n${body}`); }
    if (/^(SELECT|WITH)\b/i.test(body)) { const f = arrowToFrame(res); last = { headers: f.headers, rows: f.rows as Value[][] }; }
  }
  return last;
}
/** Python is compiled (pandas itself is not bundled for tests). */
const compiles = (code: string) => py.runPython(`compile(${JSON.stringify(code)}, "studio", "exec") is not None`);

describe('which language a prompt asks for', () => {
  it('finds the language, preferring the one after "to" or "into"', () => {
    expect(langAskedFor('write a DAX measure for total sales')).toBe('dax');
    expect(langAskedFor('turn this SQL into Power Query')).toBe('m');
    expect(langAskedFor('give me pandas code for profit by region')).toBe('python');
    expect(langAskedFor('total sales by region')).toBeNull();
  });
  it('does not eat words when tidying a question', () => {
    expect(cleanAsk('show me the top 3 products by sales')).toMatch(/top 3 products/);
  });
});

describe('data questions in all four languages', () => {
  const questions = [
    'total sales by region',
    'top 2 products by profit',
    'sales and profit by month',
    'average unit price by product where region is not East',
    'how many orders by region in 2025',
    'profit as a % of sales by region',
  ];
  it('reads the question', () => {
    const it1 = readIntent(model, 'total sales by region')!;
    expect(it1.kind).toBe('summary');
    expect(it1.groups.map(g => g.column)).toEqual(['Region']);
    expect(it1.values[0]).toMatchObject({ fn: 'sum', column: 'Sales' });
    const it2 = readIntent(model, 'top 2 products by profit')!;
    expect(it2.limit).toBe(2);
    const it3 = readIntent(model, 'average unit price by product where region is not East')!;
    expect(it3.filters[0]).toMatchObject({ column: 'Region', values: ['East'] });
    expect(['ne', 'notIn']).toContain(it3.filters[0].op);
    expect(readIntent(model, 'average discount by region')).toBeNull();
  });

  for (const q of questions) {
    it(`"${q}" runs the same in DAX, M and SQL`, async () => {
      const d = generateCode(model, q, 'dax'), mm = generateCode(model, q, 'm'), s = generateCode(model, q, 'sql'), p = generateCode(model, q, 'python');
      for (const g of [d, mm, s, p]) {
        expect(g.mode).toBe('data');
        expect(g.sections.length).toBeGreaterThanOrEqual(3);
        expect(g.sections.flatMap(x => x.lines).join(' ').length).toBeGreaterThan(150);
      }
      const dr = dax(d.code).at(-1)!;
      const mr = await m(mm.code);
      const sr = sql(s.code);
      expect(dr.rows.length).toBeGreaterThan(0);
      expect(mr.rows.length).toBe(dr.rows.length);
      expect(sr.rows.length).toBe(dr.rows.length);
      // the first number column agrees in every engine (ignoring order)
      const firstNum = (h: string[], rows: Value[][]) => { const j = h.findIndex((_, k) => rows.every(r => typeof r[k] === 'number' || r[k] === null)); return rows.map(r => Math.round(((r[j] as number) ?? 0) * 1000) / 1000).sort((a, b) => a - b); };
      expect(firstNum(mr.headers, mr.rows as Value[][])).toEqual(firstNum(sr.headers, sr.rows));
      expect(compiles(p.code)).toBe(true);
    });
  }

  it('gets the numbers right', async () => {
    const r = dax(generateCode(model, 'total sales by region', 'dax').code).at(-1)!;
    const regions = col(r.headers, r.rows, 'Region'), totals = col(r.headers, r.rows, 'Total Sales');
    expect(Object.fromEntries(regions.map((x, i) => [x, totals[i]]))).toEqual({ East: 200, West: 260, North: 80, South: 120 });
    const s = sql(generateCode(model, 'top 2 products by profit', 'sql').code);
    expect(s.rows.map(x => x[0])).toEqual(['Gadget', 'Widget']);
    const f = await m(generateCode(model, 'how many orders by region in 2025', 'm').code);
    expect(f.rows.find(x => x[0] === 'South')).toBeUndefined();
  });

  it('answers a list of questions in one go', () => {
    const g = generateCode(model, '- total sales by region\n- top 2 products by profit\n- profit by month', 'dax');
    expect(g.code.match(/EVALUATE/g)!.length).toBe(3);
    expect(dax(g.code).length).toBe(3);
  });
});

describe('long set-up prompts, in bullet, paragraph or mixed style', () => {
  // made-up prompts in the styles people write: nothing in the engine is tied to them
  const prompts = [
    'Act as an ERP consultant. Give me a configuration guide for a new 18% GST code for Karnataka, valid from 1 April 2026. Map it to GL account 220010 (GST Collected) and make it available on sales transactions only.',
    'We need a loyalty discount set up:\n- Name: Gold members discount\n- Rate: 5%\n- Starts 2026-01-01, ends 2026-12-31\n- Post to account 410200\n- Do not apply it to clearance items',
    'Draft requirements for a temporary 2% withholding tax on contractor payments in Kenya.\n\n* effective 1 July 2026\n* account WHT01\n* deduct from the payment and report it monthly',
    'Set up a zero-rated export VAT code at 0% that still has to show on the VAT return (reverse charge) for EU B2B services. Return it as JSON.',
  ];
  it('reads the rate, dates, account and points', () => {
    const s = readSpec(prompts[0]);
    expect(s.rates[0].pct).toBe(18);
    expect(s.dates.find(d => d.role === 'start')?.iso).toBe('2026-04-01');
    expect(s.accounts[0].code).toBe('220010');
    expect(s.requirements.length).toBeGreaterThan(0);
    const b = readSpec(prompts[1]);
    expect(b.rates[0].pct).toBe(5);
    expect(b.dates.map(d => d.iso)).toEqual(['2026-01-01', '2026-12-31']);
    expect(readSpec(prompts[2]).deduct).toBe(true);
    const z = readSpec(prompts[3]);
    expect(z.reportOnly).toBe(true);
    expect(z.wantsJson).toBe(true);
    for (const p of prompts) expect(looksLikeSpec(p)).toBe(true);
    expect(looksLikeSpec('total sales by region')).toBe(false);
  });

  for (const [i, p] of prompts.entries()) {
    it(`prompt ${i + 1} gives working code in every language with an in-depth answer`, async () => {
      for (const lang of ['dax', 'm', 'sql', 'python'] as CodeLang[]) {
        const g = generateCode(model, p, lang);
        expect(g.mode).toBe('spec');
        const headings = g.sections.map(x => x.heading);
        expect(headings).toEqual(expect.arrayContaining(['What I read from the request', 'Set-up, step by step', 'How the code works', 'Worked example', 'Before it goes live']));
        expect(g.sections.flatMap(x => x.lines).length).toBeGreaterThan(12);
        if (lang === 'dax') expect(dax(g.code).length).toBeGreaterThan(0);
        if (lang === 'm') expect((await m(g.code)).rows.length).toBeGreaterThan(0);
        if (lang === 'sql') expect(sql(g.code).rows.length).toBeGreaterThan(0);
        if (lang === 'python') expect(compiles(g.code)).toBe(true);
      }
    });
  }
});

describe('code to English and back', () => {
  it('explains DAX, SQL, M and Python line by line', () => {
    for (const lang of ['dax', 'm', 'sql', 'python'] as CodeLang[]) {
      const g = generateCode(model, 'total sales by region', lang);
      const e = explainCode(lang, g.code, ['Sales']);
      expect(e.summary.length).toBeGreaterThan(10);
      expect(e.lines.length).toBeGreaterThan(0);
    }
    expect(explainCode('sql', 'SELECT region, SUM(sales) FROM t GROUP BY 1').summary.toLowerCase()).toMatch(/region/);
  });

  it('translates code between languages through English', async () => {
    const from = generateCode(model, 'sales and profit by product', 'sql').code;
    const ask = askFromCode('sql', from)!;
    expect(ask.toLowerCase()).toMatch(/product/);
    const to = generateCode(model, ask, 'dax');
    const a = sql(from), b = dax(to.code).at(-1)!;
    expect(b.rows.length).toBe(a.rows.length);
    const back = askFromCode('dax', to.code)!;
    expect((await m(generateCode(model, back, 'm').code)).rows.length).toBe(a.rows.length);
    expect(askFromCode('python', generateCode(model, 'total profit by region', 'python').code)!.toLowerCase()).toMatch(/region/);
  });
});

describe('suggestions to improve code', () => {
  it('DAX: DIVIDE for a plain division', () => {
    const code = 'Margin = SUM(Sales[Profit]) / SUM(Sales[Sales])';
    const div = improveCode('dax', code).find(x => /DIVIDE/.test(x.title))!;
    const fixed = div.fix!(code);
    expect(fixed).toMatch(/DIVIDE\(/);
    expect(dax(`DEFINE MEASURE Sales[M] = ${fixed.replace(/^Margin\s*=\s*/, '')} EVALUATE ROW("m", [M])`)[0].rows[0][0]).toBeCloseTo(415 / 660, 6);
  });
  it('SQL: names the columns instead of SELECT *, and guards a division', () => {
    const s = improveCode('sql', 'select * from Sales', { columns: () => [{ name: 'Region', type: 'text' }, { name: 'Sales', type: 'number' }] });
    const star = s.find(x => /SELECT \*/i.test(x.title))!;
    const fixed = star.fix!('select * from Sales');
    expect(fixed).toMatch(/Region/);
    expect(sql(fixed).rows.length).toBe(ROWS.length - 1);
    const div = 'SELECT SUM(Profit) / SUM(Sales) FROM Sales';
    expect(improveCode('sql', div).some(x => /NULLIF/.test(x.title + (x.fix?.(div) ?? '')))).toBe(true);
    expect(improveCode('sql', 'DELETE FROM Sales').some(x => /every row/.test(x.title) && /WHERE/.test(x.why))).toBe(true);
  });
  it('M: adds a types step that still runs', async () => {
    const code = 'let\n  Source = Excel.CurrentWorkbook(){[Name="Sales"]}[Content],\n  Kept = Table.SelectRows(Source, each [Sales] > 50)\nin\n  Kept';
    const s = improveCode('m', code, { columns: () => [{ name: 'Sales', type: 'number' }, { name: 'Region', type: 'text' }] });
    const types = s.find(x => /type/i.test(x.title) && x.fix)!;
    const fixed = types.fix!(code);
    expect(fixed).toMatch(/Table\.TransformColumnTypes/);
    expect((await m(fixed)).rows.length).toBe(5);
  });
  it('Python: vectorise a loop and copy a filtered frame', () => {
    const code = 'df = meebi.table("Sales")\nfor i, row in df.iterrows():\n    df.loc[i, "x"] = row["Sales"] * 2\nwest = df[df["Region"] == "West"]\nwest["y"] = 1';
    const s = improveCode('python', code);
    expect(s.some(x => /loop|vector/i.test(x.title))).toBe(true);
    expect(s.some(x => /copy/i.test(x.title + (x.fix?.(code) ?? '')))).toBe(true);
  });
});

describe('reading a result', () => {
  it('talks through a table like an analyst', () => {
    const lines = readResult(['Region', 'Sales'], [['East', 200], ['West', 260], ['North', 80], ['South', 120]]);
    expect(lines[0]).toBe('4 rows.');
    expect(lines.join(' ')).toMatch(/Highest Sales: West with 260/);
    const ts = readResult(['Month', 'Sales'], [['2025-01', 100], ['2025-02', 150], ['2025-03', 90]]);
    expect(ts.join(' ')).toMatch(/went from 100 \(2025-01\) to 90 \(2025-03\), down 10%/);
    expect(readResult(['a'], [])[0]).toMatch(/empty/);
  });
});

describe('saved code in exported files', () => {
  const scripts = [
    { id: 'c1', name: 'Sales by region', lang: 'dax' as const, code: generateCode(model, 'total sales by region', 'dax').code, prompt: 'total sales by region', updated: Date.UTC(2026, 9, 1) },
    { id: 'c2', name: 'Margin', lang: 'dax' as const, code: 'Margin = DIVIDE(SUM(Sales[Profit]), SUM(Sales[Sales]))', updated: Date.UTC(2026, 9, 2) },
    { id: 'c3', name: 'Running sales', lang: 'm' as const, code: generateCode(model, 'running total of sales by month', 'm').code, updated: Date.UTC(2026, 9, 3) },
    { id: 'c4', name: 'Top products', lang: 'sql' as const, code: 'SELECT "Product", SUM("Sales") AS sales\nFROM "Sales"\nGROUP BY 1\nORDER BY 2 DESC;', updated: Date.UTC(2026, 9, 4) },
    { id: 'c5', name: 'Duplicates', lang: 'python' as const, code: 'df = meebi.table("Sales")\nresult = df.drop_duplicates()\nresult', updated: Date.UTC(2026, 9, 5) },
  ];
  const wb = { ...model.wb, codeScripts: scripts };

  it('Excel: a MeeBI Code sheet that comes back as scripts when the file is opened', async () => {
    const blob = await exportXlsx(wb, new CalcEngine(wb));
    const res = importSpreadsheet(new Uint8Array(await blob.arrayBuffer()));
    expect(res.sheets.map(s => s.name)).toContain(CODE_SHEET);
    const back = mergeImport(createWorkbook('x'), res, true);
    expect(back.sheets.map(s => s.name)).not.toContain(CODE_SHEET);
    expect(back.codeScripts!.map(s => [s.name, s.lang, s.code])).toEqual(scripts.map(s => [s.name, s.lang, s.code]));
    expect(back.codeScripts![0].prompt).toBe('total sales by region');
  });

  it('Power BI: DAX queries in the DAX query view, M as queries, every script in Code', () => {
    const report = { id: 'r', name: 'Report', pages: [{ id: 'p', name: 'Page 1', visuals: [], filters: [] }] };
    const out = buildPowerBiProject(wb, model, report as never, ['#2A78D6']);
    const file = (end: string) => out.entries.find(e => e.path.endsWith(end));
    expect(String(file('DAXQueries/Sales by region.dax')!.data)).toMatch(/^EVALUATE|DEFINE/m);
    expect(String(file('DAXQueries/Margin.dax')!.data)).toMatch(/DEFINE\s+MEASURE Sales\[Margin\] =[\s\S]*EVALUATE\s+ROW\("Margin", \[Margin\]\)/);
    const expr = String(file('definition/expressions.tmdl')!.data);
    expect(expr).toMatch(/expression 'Running sales' =/);
    expect(expr).toContain('#"Sales"');
    expect(expr).not.toContain('Excel.CurrentWorkbook');
    for (const f of ['Code/Top products.sql', 'Code/Duplicates.py', 'Code/Running sales.pq', 'Code/Sales by region.dax']) expect(file(f), f).toBeTruthy();
    expect(String(file('README.txt')!.data)).toMatch(/DAX query view/);
    expect(validatePbip(out.entries).problems).toEqual([]);
  });

  it('turns a lone measure into a runnable query and M into Power BI references', () => {
    expect(daxAsQueryText('Total = SUM(Sales[Sales])', 'Sales')).toMatch(/MEASURE Sales\[Total\] =\s+SUM\(Sales\[Sales\]\)\s+EVALUATE\s+ROW\("Total", \[Total\]\)/);
    expect(mForPowerBi('Source = Excel.CurrentWorkbook(){[Name = "My Data"]}[Content]')).toBe('Source = #"My Data"');
  });
});
