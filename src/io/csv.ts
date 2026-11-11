// CSV / TSV reading and writing.

import type { Raw } from '../engine/types';
import { parseInput, serialToParts, dateToSerial } from '../engine/values';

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
  return parseCsvTextReport(text, delimiter).rows;
}

/**
 * Parse CSV text, and say how many stray quotes were read as plain text. A quote that opens a
 * value and is never closed (or is closed with more text right after it) would otherwise swallow
 * every line after it into one cell; such a quote is taken as an ordinary character instead.
 */
export function parseCsvTextReport(text: string, delimiter?: string): { rows: string[][]; strayQuotes: number[] } {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const hint = sepHint(text);
  if (hint) text = text.slice(text.indexOf('\n') + 1);
  const d = delimiter ?? hint ?? detectDelimiter(text);
  const literal = new Set<number>();
  for (let attempt = 0; ; attempt++) {
    const r = splitCsv(text, d, literal);
    if (r.bad < 0 || attempt >= 200) return { rows: r.rows, strayQuotes: [...literal].map(i => lineAt(text, i)) };
    literal.add(r.bad);
  }
}

/** 1-based line number of a character. */
function lineAt(text: string, i: number): number {
  let n = 1;
  for (let k = 0; k < i; k++) if (text.charCodeAt(k) === 10) n++;
  return n;
}

/** One pass. `bad` is where a quoted value opened that turned out not to be one (-1 when all is well). */
function splitCsv(text: string, d: string, literal: Set<number>): { rows: string[][]; bad: number } {
  const rows: string[][] = [];
  let row: string[] = [];
  let cur = '';
  let q = false, opened = -1;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') {
        if (text[i + 1] === '"') { cur += '"'; i++; }
        else {
          q = false;
          // a closing quote must end the value
          const nx = text[i + 1];
          if (nx !== undefined && nx !== d && nx !== '\n' && nx !== '\r' && !/[ \t]/.test(nx)) return { rows, bad: opened };
        }
      } else cur += ch;
      continue;
    }
    if (ch === '"' && cur === '' && !literal.has(i)) { q = true; opened = i; continue; }
    if (ch === d) { row.push(cur); cur = ''; continue; }
    if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(cur); rows.push(row); row = []; cur = '';
      continue;
    }
    cur += ch;
  }
  if (q) return { rows, bad: opened };
  if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
  return { rows, bad: -1 };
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
    const p = parseInput(cell, Array.isArray(order) ? order[ci] ?? order[0] ?? 'dmy' : order, '', { codes: true });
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
  // in a comma-separated file a value holding a comma was quoted, so it still votes ("12,50")
  let comma = 0, dot = 0, ambiguousDots = 0;
  for (let r = headerRows; r < Math.min(grid.length, 2000); r++) for (const raw of grid[r]) {
    const c = raw.trim();
    if (!c || DATE_LIKE.test(c)) continue;
    // 1.234 and 1,234 alone could be either; they don't vote
    if (/^[-+]?\d{1,3}[.,]\d{3}$/.test(c)) { if (c.includes('.')) ambiguousDots++; continue; }
    if (NUM_COMMA.test(c)) comma++;
    else if (NUM_DOT.test(c)) dot++;
  }
  if (comma > dot && comma >= 2) return true;
  // a semicolon file is what spreadsheets write where the comma is the decimal mark, so 1.500, 2.300
  // with nothing else to go on are thousands
  return delimiter === ';' && comma === 0 && dot === 0 && ambiguousDots >= 2;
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

// ── Two-digit years, column by column ─────────────────────────────────────

const TWO_DIGIT_YEAR = /^\d{1,2}[-/.](?:\d{1,2}|[A-Za-z]{3,9})[-/.](\d{2})(?!\d)|^[A-Za-z]{3,9}[-\s/.]+\d{1,2}(?:st|nd|rd|th)?,?[-\s/]+(\d{2})$/;

/**
 * Two-digit years are read as 1930-2029 (as Excel does). When one column then lands on both sides
 * of that line (…28, 29 and 31, 32…), its dates are one run that crosses 2030, so they are all
 * read in the same century: the reading that keeps the column's dates closest together wins.
 * Returns how many cells moved.
 */
export function fixTwoDigitCenturies(rows: Raw[][], textAt: (r: number, c: number) => string, headerRows = 1): number {
  const width = Math.max(0, ...rows.slice(0, 50).map(r => r?.length ?? 0));
  let moved = 0;
  for (let c = 0; c < width; c++) {
    const hits: number[] = [];
    let low = 0, high = 0;
    for (let r = headerRows; r < rows.length; r++) {
      const v = rows[r]?.[c];
      if (typeof v !== 'number') continue;
      const m = TWO_DIGIT_YEAR.exec(textAt(r, c).trim());
      if (!m) continue;
      const yy = +(m[1] ?? m[2]);
      hits.push(r);
      if (yy < 30) low++; else high++;
    }
    if (!low || !high) continue;
    const ys = hits.map(r => serialToParts(rows[r][c] as number).y);
    const span = (xs: number[]) => { let lo = Infinity, hi = -Infinity; for (const x of xs) { if (x < lo) lo = x; if (x > hi) hi = x; } return hi - lo; };
    const later = ys.map(y => (y >= 1930 && y < 2000 ? y + 100 : y));
    const earlier = ys.map(y => (y >= 2000 && y < 2030 ? y - 100 : y));
    const now = span(ys), a = span(later), b = span(earlier);
    const best = Math.min(now, a, b);
    if (best === now) continue;
    const shift = best === a ? 100 : -100;
    hits.forEach((r, i) => {
      const y = ys[i];
      if (shift > 0 ? y >= 1930 && y < 2000 : y >= 2000 && y < 2030) {
        const v = rows[r][c] as number, p = serialToParts(v);
        rows[r][c] = dateToSerial(p.y + shift, p.m, p.d) + (v - Math.floor(v));
        moved++;
      }
    });
  }
  return moved;
}

/** Headings made usable: a blank one gets "Column N", a repeated one gets " (2)". Returns how many changed. */
export function tidyHeadings(row: Raw[]): number {
  const used = new Set<string>();
  let changed = 0;
  for (let c = 0; c < row.length; c++) {
    const was = row[c] === null || row[c] === undefined ? '' : String(row[c]).trim();
    let h = was || `Column ${c + 1}`;
    if (used.has(h.toLowerCase())) { let n = 2; while (used.has(`${h} (${n})`.toLowerCase())) n++; h = `${h} (${n})`; }
    used.add(h.toLowerCase());
    if (h !== was) changed++;
    if (h !== row[c]) row[c] = h;
  }
  return changed;
}
