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

/** Parse CSV text into rows of strings (RFC 4180, handles quoted newlines). */
export function parseCsvText(text: string, delimiter?: string): string[][] {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const d = delimiter ?? detectDelimiter(text);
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

/** Convert string cells to typed values, remembering a format per column. */
export function typeGrid(grid: string[][], order: 'dmy' | 'mdy', headerRows = 1): TypedGrid {
  const fmtVotes: Record<number, Record<string, number>> = {};
  const rows: Raw[][] = grid.map((r, ri) => r.map((cell, ci) => {
    if (ri < headerRows) return cell.trim() === '' ? null : cell.trim();
    const p = parseInput(cell, order);
    if (p.format) { (fmtVotes[ci] ||= {})[p.format] = ((fmtVotes[ci] ||= {})[p.format] || 0) + 1; }
    // keep leading-zero codes (e.g. 00123, phone numbers) as text
    if (typeof p.value === 'number' && /^0\d/.test(cell.trim()) && !/[.,/-]/.test(cell)) return cell.trim();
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

export function toCsv(rows: string[][], delimiter = ','): string {
  const esc = (s: string) => (/["\n\r]/.test(s) || s.includes(delimiter) ? `"${s.replace(/"/g, '""')}"` : s);
  return rows.map(r => r.map(esc).join(delimiter)).join('\r\n');
}
