// Rebuilding a table that arrived one cell per line.
//
// Copying a table out of a web page, a PDF, a phone or some mail apps often gives every cell on its own
// line: maybe a title and a date first, then the column names, then each row's cells in turn. Cells
// left empty are often dropped, and a long cell can wrap onto two lines. This file finds the layout
// that explains the lines best: how many lines sit above the table, how many columns it has, and where
// each row starts. Rows are lined up cell by cell, so a dropped or wrapped cell lands in the right column.

export type Shape = 'int' | 'num' | 'date' | 'time' | 'text';

/** The shape of one cell: a whole number, a number, a date, a time of day, or text. */
export function shapeOf(v: string): Shape {
  const s = v.trim();
  const t = s.replace(/[,\s]/g, '');
  if (/^[-+]?\d+$/.test(t)) return 'int';
  if (/^[-+]?(?:[$€£₹]|rs\.?)?\d*\.?\d+%?$/i.test(t)) return 'num';
  if (/^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}$/.test(t) || /^\d{1,2}\s+[a-z]{3,9},?\s+\d{2,4}$/i.test(s) || /^[a-z]{3,9}\s+\d{1,2},?\s+\d{2,4}$/i.test(s)) return 'date';
  if (/^\d{1,2}(?:[:.]\d{2}){1,2}\s*(?:am|pm|a\.m\.|p\.m\.|noon|hrs?)?$/i.test(s) || /^\d{1,2}\s*(?:am|pm|noon)$/i.test(s)) return 'time';
  return 'text';
}

const HEADER_WORDS = /\b(?:s\.?\s?no|sr|sl|no|nos|number|id|code|name|names|first|last|full|date|day|time|month|year|age|gender|sex|email|e-mail|phone|mobile|contact|city|state|country|address|location|region|zone|area|branch|programme|program|course|semester|sem|year|batch|class|section|division|stream|department|dept|subject|venue|room|status|type|category|group|team|role|designation|title|description|details|remarks?|comments?|notes?|total|amount|qty|quantity|price|rate|cost|value|sales|revenue|profit|units|count|students|marks|score|grade|cgpa|gpa|percentage|percent|product|item|customer|client|employee|student|candidate|company|organisation|organization|reporting|start|end|from|to|duration|hours|reference|ref|invoice|order|account|balance|debit|credit)\b|#|%|\(.*\)$/i;

/** True when `s` reads like a column name rather than a value. */
export function headerish(s: string): boolean {
  const t = s.trim();
  return t.length > 0 && t.length <= 60 && shapeOf(t) === 'text' && HEADER_WORDS.test(t);
}

/** A column name that says the column numbers the rows (Sr. No., S.No, #, Sl No). */
function serialHeader(s: string): boolean {
  return /^(?:s\.?\s?no\.?|sr\.?\s*no\.?|sl\.?\s*no\.?|serial(?:\s*no\.?)?|no\.?|#|sr\.?|sno|index|row)$/i.test(s.trim());
}

export interface StackedLayout {
  /** Lines above the column names: a title, a date. */
  preamble: string[];
  headers: string[];
  rows: string[][];
  /** How well this layout explains the lines; higher is better. */
  score: number;
  /** Rows that needed a dropped or wrapped cell put back. */
  repaired: number;
  /** True when a column numbers the rows 1, 2, 3 (what cut the rows apart). */
  anchored: boolean;
}

interface Profile { shape: Shape; share: number; avg: number }

/** The usual shape of each column, from the rows that came with exactly one line per cell. */
function profiles(rows: string[][], k: number): Profile[] {
  const out: Profile[] = [];
  for (let j = 0; j < k; j++) {
    const counts = new Map<Shape, number>();
    let n = 0;
    for (const r of rows) { if (r[j] === undefined || r[j] === '') continue; n++; const sh = shapeOf(r[j]); counts.set(sh, (counts.get(sh) ?? 0) + 1); }
    const best = [...counts].sort((a, b) => b[1] - a[1])[0];
    const avg = n ? rows.reduce((a, r) => a + (r[j]?.length ?? 0), 0) / n : 0;
    out.push(best ? { shape: best[0], share: best[1] / Math.max(1, n), avg } : { shape: 'text', share: 0, avg: 0 });
  }
  return out;
}

/** How well `text` fits a column whose cells usually have shape `p`. */
function fit(text: string, p: Profile | undefined): number {
  if (!p || p.share < 0.5) return 0.5;
  const sh = shapeOf(text);
  // a wrapped cell joins the column whose cells are about that long
  if (sh === p.shape) return p.shape === 'text' && p.avg > 0 ? 1 - Math.min(0.4, Math.abs(text.length - p.avg) / Math.max(p.avg, 12) * 0.25) : 1;
  if ((sh === 'int' && p.shape === 'num') || (sh === 'num' && p.shape === 'int')) return 0.9;
  // a number where words belong is a weaker clash than words where a number belongs
  return p.shape === 'text' ? 0.2 : 0;
}

/**
 * Lines up `cells` (one row's lines, in order) with `k` columns: a column may take no line (an empty
 * cell that was dropped) or two or three lines (a cell that wrapped). Picks the lining up that fits
 * each column's usual shape best, with as few gaps and joins as it can.
 */
export function alignRow(cells: string[], k: number, prof: Profile[]): { row: string[]; cost: number } {
  const m = cells.length;
  if (m === k) return { row: cells.slice(), cost: 0 };
  const NEG = -1e9;
  // best[i][j]: best score with the first i lines placed in the first j columns
  const best: number[][] = Array.from({ length: m + 1 }, () => new Array(k + 1).fill(NEG));
  const from: number[][] = Array.from({ length: m + 1 }, () => new Array(k + 1).fill(-1));
  best[0][0] = 0;
  for (let j = 0; j < k; j++) {
    for (let i = 0; i <= m; i++) {
      if (best[i][j] === NEG) continue;
      for (let t = 0; t <= 3 && i + t <= m; t++) {
        let s: number;
        if (t === 0) s = -0.6 - (j === 0 ? 0.6 : 0) + (j === k - 1 ? 0.15 : 0);   // a dropped cell, likelier at the end
        else {
          const part = cells.slice(i, i + t);
          // only words wrap; a number never continues onto the next line
          if (t > 1 && part.some(x => shapeOf(x) !== 'text')) continue;
          s = fit(part.join(' '), prof[j]) - (t - 1) * 0.45;
        }
        if (best[i][j] + s > best[i + t][j + 1]) { best[i + t][j + 1] = best[i][j] + s; from[i + t][j + 1] = t; }
      }
    }
  }
  if (best[m][k] === NEG) return { row: [...cells.slice(0, k - 1), cells.slice(k - 1).join(' ')], cost: 99 };
  const row: string[] = new Array(k).fill('');
  let i = m;
  for (let j = k; j > 0; j--) { const t = from[i][j]; row[j - 1] = cells.slice(i - t, i).join(' '); i -= t; }
  return { row, cost: k - best[m][k] / 1 };
}

/** Cut `body` into rows at a running 1, 2, 3 in the first column; null when the numbers don't run. */
function anchorRows(body: string[], k: number): string[][] | null {
  if (body[0]?.trim() !== '1') return null;
  const rows: string[][] = [];
  let start = 0, next = 2;
  while (start < body.length) {
    // the next row starts where `next` turns up: as near to k lines on as the cells allow
    // exactly k lines on when that line is the number; else the furthest one short of k (cells were
    // dropped); else the nearest one past k (a cell wrapped onto more lines)
    const is = (j: number) => j < body.length && body[j].trim() === String(next);
    const min = start + Math.max(2, Math.floor(k / 2)), max = start + k * 2;
    let end = -1;
    if (is(start + k)) end = start + k;
    else {
      for (let j = Math.min(start + k - 1, body.length - 1); j >= min && end < 0; j--) if (is(j)) end = j;
      for (let j = start + k + 1; j <= Math.min(max, body.length - 1) && end < 0; j++) if (is(j)) end = j;
    }
    if (end < 0) { rows.push(body.slice(start)); break; }
    rows.push(body.slice(start, end));
    start = end; next++;
  }
  if (rows.length < 2) return null;
  // the last row may run into a footer; keep it no longer than the longest row seen
  const longest = Math.max(...rows.slice(0, -1).map(r => r.length));
  const last = rows[rows.length - 1];
  if (last.length > Math.max(longest, k) + 1) return null;
  return rows;
}

/**
 * Every layout worth considering for `lines` (cells one per line, blank lines removed), best first.
 * Empty when the lines don't read as a table (a plain list, say).
 */
export function stackedLayouts(lines: string[]): StackedLayout[] {
  const n = lines.length;
  const out: StackedLayout[] = [];
  if (n < 6) return out;
  for (let p = 0; p <= Math.min(5, n - 4); p++) {
    for (let k = 2; k <= Math.min(30, Math.floor((n - p) / 2)); k++) {
      const head = lines.slice(p, p + k);
      if (head.some(h => shapeOf(h) !== 'text' || h.length > 60)) continue;
      if (new Set(head.map(h => h.toLowerCase())).size < k) continue;
      const body = lines.slice(p + k);
      if (body.length < k) continue;
      let pieces = serialHeader(head[0]) || body[0].trim() === '1' ? anchorRows(body, k) : null;
      const anchored = !!pieces;
      if (!pieces) {
        if (body.length % k !== 0) continue;
        pieces = [];
        for (let i = 0; i < body.length; i += k) pieces.push(body.slice(i, i + k));
      }
      const exact = pieces.filter(r => r.length === k);
      if (!exact.length) continue;
      const prof = profiles(exact, k);
      let cost = 0, repaired = 0;
      const rows = pieces.map(r => { const a = alignRow(r, k, prof); if (r.length !== k) { repaired++; cost += a.cost; } return a.row; });
      if (cost >= 99) continue;
      // every column keeps one shape all the way down
      const prof2 = profiles(rows, k);
      const consistent = prof2.filter(c => c.share >= 0.8).length;
      if (consistent < k - Math.floor(k / 5)) continue;
      let telling = 0;
      prof2.forEach((c, j) => {
        const col = rows.map(r => r[j]);
        const running = col.every((v, i) => /^\d+$/.test(v.trim()) && +v === i + 1);
        if (running) telling += 2;
        else if (c.shape !== 'text' && c.share >= 0.8) telling += 1;
      });
      const words = head.filter(headerish).length;
      if (!telling) continue;
      // lines above the table are titles and dates, not column names
      const badPre = lines.slice(0, p).filter(x => headerish(x) && !/\d/.test(x)).length;
      const echo = body.some(v => head.includes(v)) ? 1 : 0;
      const score = consistent / k + telling / k + (words / k) * 0.6 - echo - (repaired / rows.length) * 0.5 - cost * 0.02 - p * 0.03 - badPre * 0.6
        + (anchored ? 0.2 : 0);
      out.push({ preamble: lines.slice(0, p), headers: head, rows, score, repaired, anchored });
    }
  }
  return out.sort((a, b) => b.score - a.score);
}
