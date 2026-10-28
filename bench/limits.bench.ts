// Measured limits: opens, calculates and saves workbooks of growing size and records the time each
// step takes and the memory it holds. The results go to bench/results/latest.json and a table in
// bench/results/latest.md, which docs/compatibility-and-limits.md quotes. Run with `npm run bench`
// (BENCH_MAX_ROWS=100000 for a quicker pass). These run in Node on one core; a browser tab is
// usually slower and has less memory, so the published limits leave room for that.

import { it } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { CalcEngine } from '../src/engine/calc';
import { createWorkbook, createSheet, setCells } from '../src/engine/workbook';
import { importCsv, importSpreadsheet, importBigSpreadsheet } from '../src/io/importer';
import { exportXlsx } from '../src/io/exporter';
import { initCsvKernel } from '../src/io/csvKernel';
import type { Raw, Workbook } from '../src/engine/types';

interface Row { step: string; rows: number; cells: number; ms: number; heapMB: number; note?: string }
const results: Row[] = [];
const MAX = Number(process.env.BENCH_MAX_ROWS ?? 1_000_000);
const sizes = (list: number[]) => list.filter(n => n <= MAX);

const gc = () => (globalThis as { gc?: () => void }).gc?.();
const heap = () => Math.round(process.memoryUsage().heapUsed / 1e6);
async function measure<T>(step: string, rows: number, cells: number, fn: () => T | Promise<T>, note?: (r: T) => string): Promise<T> {
  gc();
  const t = performance.now();
  const out = await fn();
  const ms = Math.round(performance.now() - t);
  gc();
  results.push({ step, rows, cells, ms, heapMB: heap(), note: note?.(out) });
  console.log(`${step.padEnd(44)} ${rows.toLocaleString().padStart(10)} rows ${ms.toLocaleString().padStart(8)} ms ${String(heap()).padStart(6)} MB`);
  return out;
}

const REGIONS = ['North', 'South', 'East', 'West'];
function dataRows(n: number): Raw[][] {
  const rows: Raw[][] = [['Order', 'Date', 'Region', 'Product', 'Qty', 'Price', 'Discount', 'Note']];
  for (let i = 0; i < n; i++) rows.push([`O-${100000 + i}`, 45000 + (i % 730), REGIONS[i % 4], `P${i % 500}`, 1 + (i % 9), 5 + (i % 200) / 4, (i % 5) / 20, i % 7 ? '' : 'priority']);
  return rows;
}
const csvOf = (rows: Raw[][]) => rows.map(r => r.map(v => (typeof v === 'string' && v.includes(',') ? `"${v}"` : String(v ?? ''))).join(',')).join('\n');

it('opening CSV files', async () => {
  await initCsvKernel(fs.readFileSync(path.join(__dirname, '../src/io/wasm/csv-kernel.wasm')));
  for (const n of sizes([10_000, 100_000, 500_000, 1_000_000])) {
    const text = csvOf(dataRows(n));
    await measure('Open CSV (8 columns)', n, n * 8, () => importCsv(text, 'data', 'dmy'), r => `${(text.length / 1e6).toFixed(0)} MB of text, ${r.sheets[0].rows.length.toLocaleString()} rows read`);
  }
});

function formulaWorkbook(n: number): Workbook {
  const rows = dataRows(n).map(r => r.slice(0, 7));
  rows[0].push('Revenue');
  for (let i = 1; i <= n; i++) rows[i].push(`=E${i + 1}*F${i + 1}*(1-G${i + 1})`);
  const sh = createSheet('Orders', rows);
  return { ...createWorkbook(), sheets: [sh] };
}

it('calculating formulas', async () => {
  for (const n of sizes([10_000, 100_000, 500_000, 1_000_000])) {
    let wb = formulaWorkbook(n);
    const eng = await measure('Calculate a formula column (first time)', n, n, () => new CalcEngine(wb));
    const sid = wb.sheets[0].id;
    wb = { ...wb, sheets: [setCells(wb.sheets[0], [{ r: 5, c: 4, v: 100 }])] };
    await measure('Recalculate after one edit', n, n, () => eng.update(wb));
    // a total over the whole column depends on every row: one edit re-runs it
    const rows = wb.sheets[0].rows.slice();
    rows[n + 2] = [null, null, null, null, null, null, null, `=SUM(H2:H${n + 1})`, `=SUMIFS(H2:H${n + 1},C2:C${n + 1},"North")`, `=COUNTIFS(C2:C${n + 1},"East",E2:E${n + 1},">5")`];
    wb = { ...wb, sheets: [{ ...wb.sheets[0], rows }] };
    await measure('Add SUM, SUMIFS and COUNTIFS over the column', n, n, () => eng.update(wb), () => `SUM = ${Math.round(eng.getValue(sid, n + 2, 7) as number).toLocaleString()}`);
    wb = { ...wb, sheets: [setCells(wb.sheets[0], [{ r: 9, c: 4, v: 3 }])] };
    await measure('Recalculate after one edit (with totals)', n, n, () => eng.update(wb));
  }
});

it('lookups between two tables', async () => {
  for (const n of sizes([10_000, 50_000, 100_000])) {
    const products: Raw[][] = [['Product', 'Cost']];
    for (let i = 0; i < 500; i++) products.push([`P${i}`, i / 3]);
    const rows = dataRows(n).map(r => r.slice(0, 7));
    rows[0].push('Cost');
    for (let i = 1; i <= n; i++) rows[i].push(`=XLOOKUP(D${i + 1},Products!$A$2:$A$501,Products!$B$2:$B$501)`);
    const wb: Workbook = { ...createWorkbook(), sheets: [createSheet('Orders', rows), createSheet('Products', products)] };
    await measure('XLOOKUP per row into a 500-row table', n, n, () => new CalcEngine(wb));
  }
});

it('saving and opening .xlsx files', async () => {
  for (const n of sizes([10_000, 100_000, 250_000])) {
    const wb = formulaWorkbook(n);
    const eng = new CalcEngine(wb);
    const blob = await measure('Save as .xlsx (with a formula column)', n, n * 8, () => exportXlsx(wb, eng), b => `${(b.size / 1e6).toFixed(1)} MB file`);
    const buf = new Uint8Array(await blob.arrayBuffer());
    await measure('Open .xlsx (full reader)', n, n * 8, () => importSpreadsheet(buf));
    await measure('Open .xlsx (big-file reader)', n, n * 8, () => importBigSpreadsheet(buf));
  }
});

it('writes the results', () => {
  const dir = path.join(__dirname, 'results');
  fs.mkdirSync(dir, { recursive: true });
  const machine = `${os.cpus()[0]?.model ?? 'unknown CPU'}, ${os.cpus().length} cores, ${Math.round(os.totalmem() / 1e9)} GB, Node ${process.version}`;
  const at = new Date().toISOString().slice(0, 10);
  fs.writeFileSync(path.join(dir, 'latest.json'), JSON.stringify({ at, machine, results }, null, 1));
  const md = [
    `Measured ${at} on ${machine}. Times are for one run in Node; memory is the JavaScript heap held after the step.`,
    '',
    '| Step | Rows | Time | Heap after | Note |',
    '| --- | ---: | ---: | ---: | --- |',
    ...results.map(r => `| ${r.step} | ${r.rows.toLocaleString('en-US')} | ${r.ms < 1000 ? `${r.ms} ms` : `${(r.ms / 1000).toFixed(1)} s`} | ${r.heapMB} MB | ${r.note ?? ''} |`),
  ].join('\n');
  fs.writeFileSync(path.join(dir, 'latest.md'), md + '\n');
});
