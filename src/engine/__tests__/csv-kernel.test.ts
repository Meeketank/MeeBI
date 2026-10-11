import { describe, it, expect, beforeAll } from 'vitest';
import * as fs from 'fs';
import * as path from 'path';
import { initCsvKernel, readCsvFast, csvKernelReady, csvKernelOptions } from '../../io/csvKernel';
import { importCsv } from '../../io/importer';

beforeAll(async () => {
  expect(await initCsvKernel(fs.readFileSync(path.join(__dirname, '../../io/wasm/csv-kernel.wasm')))).toBe(true);
});

let seed = 7;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];

/** Messy CSV: quotes, embedded commas and newlines, ragged rows, blanks, every kind of value. */
function messy(rows: number, delim = ','): string {
  const cells = ['12', '-3.50', '0.5', '00123', '1,234', '"1,234.50"', '$1,200', '₹ 5,00,000', '12%', '(45)', '2024-03-05', '05/03/2024', '13/04/2024', '3/14/2024', 'TRUE', 'false', '', ' 7 ', 'x"y', '"say ""hi"""', '"two\nlines"', 'Mumbai', 'Pune', '1e5', '-05', '1.', '.5', 'N/A', '–', 'café', '😀'];
  const lines = ['ID,Name,Value,When,Note'.replace(/,/g, delim)];
  for (let r = 0; r < rows; r++) {
    const n = rnd() < 0.05 ? 3 : rnd() < 0.05 ? 7 : 5;
    lines.push(Array.from({ length: n }, (_, c) => (c === 0 ? String(r) : c === 2 ? pick(['12', '-3.50', '7', '0.25', ...cells.slice(0, 6)]) : pick(cells))).join(delim));
    if (rnd() < 0.01) lines.push('');
  }
  return lines.join(rnd() < 0.5 ? '\n' : '\r\n') + (rnd() < 0.5 ? '\n' : '');
}

describe('Rust CSV reader', () => {
  it('is loaded', () => { expect(csvKernelReady()).toBe(true); });

  it('reads files exactly as the TypeScript reader does', () => {
    for (let k = 0; k < 6; k++) {
      const delim = [',', ';', '\t', '|', ',', ','][k];
      const text = messy(8000, delim);
      expect(text.length).toBeGreaterThan(100_000);
      const viaRust = importCsv(text, 'data', 'dmy');
      expect(readCsvFast(text, delim)).not.toBeNull();
      // the TypeScript reader: the same call on text the kernel is not used for
      csvKernelOptions.enabled = false;
      const viaTs = importCsv(text, 'data', 'dmy');
      csvKernelOptions.enabled = true;
      expect(viaRust.sheets[0].rows).toEqual(viaTs.sheets[0].rows);
      expect(viaRust.sheets[0].colStyles).toEqual(viaTs.sheets[0].colStyles);
      expect(viaRust.tables).toEqual(viaTs.tables);
      expect(viaRust.warnings).toEqual(viaTs.warnings);
    }
  });

  it('reads a typical data file faster', () => {
    const text = ['OrderID,Date,Region,Product,Units,Price', ...Array.from({ length: 200_000 }, (_, i) => `O${i},2024-${String(1 + (i % 12)).padStart(2, '0')}-${String(1 + (i % 28)).padStart(2, '0')},${pick(['North', 'South', 'East', 'West'])},${pick(['Phone', 'Laptop', 'Desk'])},${1 + (i % 20)},${pick([99, 199.5, 4999])}`)].join('\n');
    const t0 = performance.now(); importCsv(text, 'd', 'dmy'); const rust = performance.now() - t0;
    csvKernelOptions.enabled = false;
    const t1 = performance.now(); importCsv(text, 'd', 'dmy'); const ts = performance.now() - t1;
    csvKernelOptions.enabled = true;
    console.log(`Rust reader ${rust.toFixed(0)} ms, TypeScript reader ${ts.toFixed(0)} ms`);
    expect(rust).toBeLessThan(ts);
  });
});
