// The Rust CSV reader (kernels/csv, compiled to WebAssembly). It splits the file and reads plain
// numbers itself; every other cell comes back as a code into the column's distinct strings, which
// are typed here once each with the app's own rules (parseInput), not once per row. The result is
// the same rows and formats as parseCsvText + typeGrid, several times faster on big files.
//
// It is loaded once (initCsvKernel / loadCsvKernel) before a file is read; until then, or where
// WebAssembly is missing, importing stays on the TypeScript reader.

import type { Raw } from '../engine/types';
import { parseInput } from '../engine/values';
import kernelUrl from './wasm/csv-kernel.wasm?url';

interface Kernel {
  memory: WebAssembly.Memory;
  csv_alloc(len: number): number;
  csv_dealloc(ptr: number, len: number): void;
  csv_read(ptr: number, len: number, delim: number, headerRows: number): number;
  csv_out_ptr(): number;
  csv_free_out(): void;
}

let kernel: Kernel | null = null;
let loading: Promise<boolean> | null = null;

const ABSENT = 0xffffffff, NUMBER = 0xfffffffe;

/** Start the reader from the .wasm bytes (tests pass them in; the app fetches them). */
export async function initCsvKernel(bytes: BufferSource): Promise<boolean> {
  try {
    const { instance } = await WebAssembly.instantiate(bytes, {});
    kernel = instance.exports as unknown as Kernel;
    return true;
  } catch { kernel = null; return false; }
}

/** Fetch and start the reader bundled with the app; false where WebAssembly is not available. */
export function loadCsvKernel(): Promise<boolean> {
  if (kernel) return Promise.resolve(true);
  if (typeof WebAssembly === 'undefined') return Promise.resolve(false);
  loading ??= (async () => {
    try {
      return initCsvKernel(await (await fetch(kernelUrl)).arrayBuffer());
    } catch { return false; }
  })();
  return loading;
}

export const csvKernelReady = () => !!kernel;

/** The Rust reader can be turned off (tests compare both readers). */
export const csvKernelOptions = { enabled: true };

/** What the reader hands back: the first rows as text, and the rest column by column. */
export interface KernelGrid {
  rows: number;
  cols: number;
  rowLens: Uint32Array;
  /** the first 5,001 rows as text (the header and what the date-order and decimal-mark checks read) */
  head: string[][];
  columns: { nums: Float64Array; codes: Uint32Array | null; strings: string[] }[];
}

/** Read CSV text with the Rust reader; null when it is not loaded or the delimiter is not one byte. */
export function readCsvFast(text: string, delimiter: string, headerRows = 1): KernelGrid | null {
  const k = csvKernelOptions.enabled ? kernel : null;
  if (!k || delimiter.length !== 1 || delimiter.charCodeAt(0) > 127) return null;
  const cap = text.length * 3 + 1;
  const inPtr = k.csv_alloc(cap);
  let outLen: number;
  try {
    const { written } = new TextEncoder().encodeInto(text, new Uint8Array(k.memory.buffer, inPtr, cap));
    outLen = k.csv_read(inPtr, written, delimiter.charCodeAt(0), headerRows);
  } finally { k.csv_dealloc(inPtr, cap); }
  try {
    // the memory may have grown during the read: take the buffer afterwards
    const base = k.csv_out_ptr();
    const bytes = new Uint8Array(k.memory.buffer, base, outLen);
    const dv = new DataView(k.memory.buffer, base, outLen);
    const dec = new TextDecoder();
    let o = 0;
    const u32 = () => { const x = dv.getUint32(o, true); o += 4; return x; };
    const str = () => { const n = u32(); const s = dec.decode(bytes.subarray(o, o + n)); o += n; return s; };
    const rows = u32(), cols = u32(), headRows = u32();
    const rowLens = new Uint32Array(rows);
    for (let r = 0; r < rows; r++) rowLens[r] = u32();
    const head: string[][] = [];
    for (let r = 0; r < headRows; r++) { const row: string[] = new Array(rowLens[r]); for (let c = 0; c < rowLens[r]; c++) row[c] = str(); head.push(row); }
    const pad8 = () => { o = (o + 7) & ~7; };
    pad8();
    const data = Math.max(0, rows - headerRows);
    const columns: KernelGrid['columns'] = [];
    for (let c = 0; c < cols; c++) {
      const flags = u32(); u32();
      const nums = new Float64Array(bytes.slice(o, o + data * 8).buffer); o += data * 8;
      let codes: Uint32Array | null = null;
      const strings: string[] = [];
      if (flags & 2) {
        codes = new Uint32Array(bytes.slice(o, o + data * 4).buffer); o += data * 4;
        const n = u32();
        const ends = new Uint32Array(n);
        for (let i = 0; i < n; i++) ends[i] = u32();
        const len = u32();
        const blob = bytes.subarray(o, o + len);
        o += len;
        if (flags & 4) {
          // all ASCII: one decode, then cut by the byte offsets (the same as character offsets)
          const all = dec.decode(blob);
          for (let i = 0, a = 0; i < n; a = ends[i], i++) strings.push(all.slice(a, ends[i]));
        } else for (let i = 0, a = 0; i < n; a = ends[i], i++) strings.push(dec.decode(blob.subarray(a, ends[i])));
        pad8();
      }
      columns.push({ nums, codes, strings });
    }
    return { rows, cols, rowLens, head, columns };
  } finally { k.csv_free_out(); }
}

/**
 * Typed rows and a number format per column from the reader's output, exactly as typeGrid makes
 * them from the text grid: each distinct string goes through parseInput once.
 */
export function typeKernelGrid(g: KernelGrid, orders: ('dmy' | 'mdy')[], headerRows = 1): { rows: Raw[][]; colFormats: Record<number, string> } {
  const rows: Raw[][] = new Array(g.rows);
  for (let r = 0; r < Math.min(headerRows, g.rows); r++) {
    const row: Raw[] = g.head[r].map(raw => (raw.trim() === '' ? null : raw.trim()));
    let e = row.length;
    while (e > 0 && (row[e - 1] === null || row[e - 1] === '')) e--;
    row.length = e;
    rows[r] = row;
  }
  const colFormats: Record<number, string> = {};
  const typed: (Raw[] | null)[] = g.columns.map((col, c) => {
    if (!col.codes) return null;
    const counts = new Uint32Array(col.strings.length);
    for (let i = 0; i < col.codes.length; i++) { const x = col.codes[i]; if (x < NUMBER) counts[x]++; }
    const votes = new Map<string, number>();
    const out = col.strings.map((raw, i) => {
      const p = parseInput(raw, orders[c] ?? orders[0] ?? 'dmy', '', { codes: true });
      if (p.format && counts[i]) votes.set(p.format, (votes.get(p.format) ?? 0) + counts[i]);
      // keep leading-zero codes (e.g. 00123, phone numbers) as text
      if (typeof p.value === 'number' && /^0\d/.test(raw.trim()) && !/[.,/-]/.test(raw)) return raw.trim();
      return p.value as Raw;
    });
    // the format most cells have wins, the first one met on a tie (as typeGrid's sort keeps it)
    let best: string | undefined, n = 0;
    for (const [f, k] of votes) if (k > n) { best = f; n = k; }
    if (best) colFormats[c] = best;
    return out;
  });
  for (let r = headerRows; r < g.rows; r++) {
    const len = g.rowLens[r], d = r - headerRows;
    const row: Raw[] = new Array(len);
    for (let c = 0; c < len; c++) {
      const col = g.columns[c];
      const code = col.codes ? col.codes[d] : NUMBER;
      row[c] = code === NUMBER ? col.nums[d] : code === ABSENT ? null : typed[c]![code];
    }
    let e = row.length;
    while (e > 0 && (row[e - 1] === null || row[e - 1] === '')) e--;
    row.length = e;
    rows[r] = row;
  }
  return { rows, colFormats };
}

/** The text of one cell (for the rare checks that read cells again); numbers as written by String(). */
export function kernelCell(g: KernelGrid, r: number, c: number, headerRows = 1): string {
  if (r < g.head.length) return g.head[r]?.[c] ?? '';
  const col = g.columns[c];
  if (!col || c >= g.rowLens[r]) return '';
  const d = r - headerRows;
  const code = col.codes ? col.codes[d] : NUMBER;
  return code === NUMBER ? String(col.nums[d]) : code === ABSENT ? '' : col.strings[code];
}
