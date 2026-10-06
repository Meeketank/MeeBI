// CSV / TSV reading and writing.

import type { Raw } from '../engine/types';
import { parseInput } from '../engine/values';

export function detectDelimiter(text: string): string {
  const sample = text.slice(0, 20_000).split(/\r?\n/).slice(0, 20);
  const cands = [',', ';', '\t', '|'];
  let best = ',', bestScore = -1;
  for (const d of cands) {
    const counts = sample.map(l => splitLine(l, d).length).filter(n => n > 1);
    if (!counts.length) continue;
    const mode = counts.sort((a, b) => a - b)[Math.floor(counts.length / 2)];
    const consistent = counts.filter(c => c === mode).length;
    const score = consistent * mode;
    if (score > bestScore) { bestScore = score; best = d; }
  }
  return best;
}

function splitLine(line: string, d: string): string[] {
  const out: string[] = [];
  let cur = '', q = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (q) {
      if (ch === '"') { if (line[i + 1] === '"') { cur += '"'; i++; } else q = false; }
      else cur += ch;
    } else if (ch === '"') q = true;
    else if (ch === d) { out.push(cur); cur = ''; }
    else cur += ch;
  }
  out.push(cur);
  return out;
}

/** Excel's "sep=;" first line, which names the delimiter. */
export function sepHint(text: string): string | null {
  const m = /^sep=(.)\r?\n/i.exec(text);
  return m ? m[1] : null;
}

/** Parse CSV text into rows of strings (RFC 4180, handles quoted newlines). */
export function parseCsvText(text: string, delimiter?: string): string[][] {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const hint = sepHint(text);
  if (hint) text = text.slice(text.indexOf('\n') + 1);
  const d = delimiter ?? hint ?? detectDelimiter(text);
  const rows: string[][] = [];
  let row: string[] = [];
  let cur = '';
  let q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') {
        if (text[i + 1] === '"') { cur += '"'; i++; }
        else q = false;
      } else cur += ch;
      continue;
    }
    if (ch === '"' && cur === '') { q = true; continue; }
    if (ch === d) { row.push(cur); cur = ''; continue; }
    if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(cur); rows.push(row); row = []; cur = '';
      continue;
    }
    cur += ch;
  }
  if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
  return rows;
}

/** Guess whether ambiguous dates like 03/04/2025 are day-first or month-first. */
export function detectDateOrder(cells: string[], fallback: 'dmy' | 'mdy'): 'dmy' | 'mdy' {
  let dmy = 0, mdy = 0;
  for (const s of cells) {
    const m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/.exec(s.trim());
    if (!m) continue;
    if (+m[1] > 12) dmy++;
    else if (+m[2] > 12) mdy++;
  }
  if (dmy > mdy) return 'dmy';
  if (mdy > dmy) return 'mdy';
  return fallback;
}

export interface TypedGrid { rows: Raw[][]; colFormats: Record<number, string> }

type Order = 'dmy' | 'mdy';

/** Convert string cells to typed values, remembering a format per column. */
export function typeGrid(grid: string[][], order: Order | Order[], headerRows = 1, opts: { decimalComma?: boolean } = {}): TypedGrid {
  const fmtVotes: Record<number, Record<string, number>> = {};
  const rows: Raw[][] = grid.map((r, ri) => r.map((raw, ci) => {
    if (ri < headerRows) return raw.trim() === '' ? null : raw.trim();
    const cell = opts.decimalComma ? fromDecimalComma(raw) : raw;
    const p = parseInput(cell, Array.isArray(order) ? order[ci] ?? order[0] ?? 'dmy' : order);
    if (p.format) { (fmtVotes[ci] ||= {})[p.format] = ((fmtVotes[ci] ||= {})[p.format] || 0) + 1; }
    // keep leading-zero codes (e.g. 00123, phone numbers) as text
    if (typeof p.value === 'number' && /^0\d/.test(raw.trim()) && !/[.,/-]/.test(raw)) return raw.trim();
    return p.value;
  }));
  const colFormats: Record<number, string> = {};
  for (const [c, votes] of Object.entries(fmtVotes)) {
    const best = Object.entries(votes).sort((a, b) => b[1] - a[1])[0];
    if (best) colFormats[+c] = best[0];
  }
  // trim trailing empty cells
  for (const r of rows) { let e = r.length; while (e > 0 && (r[e - 1] === null || r[e - 1] === '')) e--; r.length = e; }
  return { rows, colFormats };
}

// ── Reading the bytes ─────────────────────────────────────────────────────

export type TextEncodingName = 'utf-8' | 'utf-16le' | 'utf-16be' | 'windows-1252';

/**
 * Turn file bytes into text, working out the encoding: a byte-order mark when
 * there is one, otherwise UTF-16 from its zero bytes, then UTF-8 if every byte
 * sequence is valid, and Windows-1252 (Excel's "CSV" on Windows) as the fallback.
 */
export function decodeBytes(buf: Uint8Array): { text: string; encoding: TextEncodingName } {
  const dec = (enc: TextEncodingName, bytes: Uint8Array, fatal = false) => new TextDecoder(enc, { fatal }).decode(bytes);
  if (buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) return { text: dec('utf-8', buf.subarray(3)), encoding: 'utf-8' };
  if (buf[0] === 0xff && buf[1] === 0xfe) return { text: dec('utf-16le', buf.subarray(2)), encoding: 'utf-16le' };
  if (buf[0] === 0xfe && buf[1] === 0xff) return { text: dec('utf-16be', buf.subarray(2)), encoding: 'utf-16be' };
  const n = Math.min(buf.length, 4096) & ~1;
  let evenZero = 0, oddZero = 0;
  for (let i = 0; i < n; i += 2) { if (buf[i] === 0) evenZero++; if (buf[i + 1] === 0) oddZero++; }
  const half = n / 2;
  if (half >= 4 && oddZero > half * 0.3 && evenZero < half * 0.05) return { text: dec('utf-16le', buf), encoding: 'utf-16le' };
  if (half >= 4 && evenZero > half * 0.3 && oddZero < half * 0.05) return { text: dec('utf-16be', buf), encoding: 'utf-16be' };
  try { return { text: dec('utf-8', buf, true), encoding: 'utf-8' }; } catch { /* not UTF-8 */ }
  try { return { text: dec('windows-1252', buf), encoding: 'windows-1252' }; } catch { return { text: dec('utf-8', buf), encoding: 'utf-8' }; }
}

// ── Numbers written the European way (1.234,56) ───────────────────────────

const NUM_COMMA = /^[-+(]?\s*[^\d\s,.-]{0,3}\s*(\d{1,3}(\.\d{3})+(,\d+)?|\d+,\d+)\s*[^\d\s,.]{0,3}\s*%?\)?$/;
const NUM_DOT = /^[-+(]?\s*[^\d\s,.-]{0,3}\s*(\d{1,3}(,\d{3})+(\.\d+)?|\d+\.\d+)\s*[^\d\s,.]{0,3}\s*%?\)?$/;
const DATE_LIKE = /^\d{1,4}[./-]\d{1,2}[./-]\d{1,4}/;

/** Whether the file writes decimals with a comma (1.234,56 or 12,5) rather than a point. */
export function detectDecimalComma(grid: string[][], delimiter: string, headerRows = 1): boolean {
  if (delimiter === ',') return false;
  let comma = 0, dot = 0;
  for (let r = headerRows; r < Math.min(grid.length, 2000); r++) for (const raw of grid[r]) {
    const c = raw.trim();
    if (!c || DATE_LIKE.test(c)) continue;
    // 1.234 and 1,234 alone could be either; they don't vote
    if (/^\d{1,3}[.,]\d{3}$/.test(c)) continue;
    if (NUM_COMMA.test(c)) comma++;
    else if (NUM_DOT.test(c)) dot++;
  }
  return comma > dot && comma >= 2;
}

/** "1.234,56" → "1234.56"; anything that isn't a number is left alone. */
export function fromDecimalComma(raw: string): string {
  const c = raw.trim();
  if (!c || DATE_LIKE.test(c) || !(NUM_COMMA.test(c) || /^[-+]?\d{1,3}(\.\d{3})+$/.test(c))) return raw;
  return c.replace(/\./g, '').replace(',', '.');
}

// ── Day-first or month-first, column by column ────────────────────────────

const DMY = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})(?!\d)/;

/**
 * The date order of each column. A day above 12 settles it; when every date
 * could be read either way, the reading that keeps the dates in order wins
 * (01/02, 01/03… stays ambiguous: daily or monthly, so the setting decides). Columns with no such dates get the file's order.
 */
export function detectColumnDateOrders(grid: string[][], fallback: Order, headerRows = 1): Order[] {
  const width = Math.max(0, ...grid.slice(0, 50).map(r => r.length));
  const all: string[] = [];
  const cols: string[][] = Array.from({ length: width }, () => []);
  for (let r = headerRows; r < Math.min(grid.length, 5000); r++) grid[r].forEach((v, c) => { if (c < width && DMY.test(v.trim())) { cols[c].push(v.trim()); all.push(v.trim()); } });
  const fileOrder = detectDateOrder(all, fallback);
  return cols.map(cells => {
    if (!cells.length) return fileOrder;
    let dmy = 0, mdy = 0;
    for (const s of cells) { const m = DMY.exec(s)!; if (+m[1] > 12) dmy++; else if (+m[2] > 12) mdy++; }
    if (dmy !== mdy) return dmy > mdy ? 'dmy' : 'mdy';
    if (cells.length >= 5) {
      const score = (o: Order) => {
        const xs = cells.map(s => parseInput(s, o).value).filter((v): v is number => typeof v === 'number');
        let inv = 0;
        for (let i = 1; i < xs.length; i++) if (xs[i] < xs[i - 1]) inv++;
        return inv;
      };
      const a = score('dmy'), b = score('mdy');
      if (Math.abs(a - b) >= Math.max(2, Math.min(a, b) * 0.5)) return a < b ? 'dmy' : 'mdy';
    }
    return fileOrder;
  });
}

export function toCsv(rows: string[][], delimiter = ','): string {
  const esc = (s: string) => (/["\n\r]/.test(s) || s.includes(delimiter) ? `"${s.replace(/"/g, '""')}"` : s);
  return rows.map(r => r.map(esc).join(delimiter)).join('\r\n');
}
