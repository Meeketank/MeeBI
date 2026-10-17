// Finding tables in a PDF's text layer. A PDF has no tables, only text drawn at
// positions, so:
//   1. pieces of text on the same baseline make a line;
//   2. pieces of a line that touch, or that one text run split with a word-sized
//      gap, join into one "atom" (a word or a phrase);
//   3. a run of lines that each have two or more atoms is a candidate block;
//   4. the block's columns are split where a vertical strip of white space runs
//      down nearly every line (a "river"), however narrow;
//   5. a table that runs on to the next page with the same columns is joined up,
//      without its repeated heading row.

export interface TextPiece { str: string; x: number; y: number; w: number; size: number; page: number; run?: number }

export interface PdfTable {
  /** "Table 1", "Table 2", ... in reading order: what a saved query asks for */
  name: string;
  /** the page it starts on (1-based), and the last page when it runs on */
  page: number;
  endPage: number;
  /** text grid, heading row first */
  rows: string[][];
}

interface Atom { text: string; x0: number; x1: number; size: number }
export interface PdfLine { y: number; size: number; page: number; atoms: Atom[] }

/** Pieces of one page grouped into lines (top to bottom), each split into atoms. */
export function pageLines(items: TextPiece[]): PdfLine[] {
  const sorted = items.filter(i => i.str.trim()).sort((a, b) => b.y - a.y || a.x - b.x);
  const lines: { y: number; size: number; page: number; items: TextPiece[] }[] = [];
  for (const it of sorted) {
    const last = lines[lines.length - 1];
    if (last && Math.abs(last.y - it.y) <= Math.max(1, 0.45 * Math.min(last.size, it.size))) { last.items.push(it); last.size = Math.max(last.size, it.size); continue; }
    lines.push({ y: it.y, size: it.size, page: it.page, items: [it] });
  }
  return lines.map(l => ({ y: l.y, size: l.size, page: l.page, atoms: atoms(l.items.sort((a, b) => a.x - b.x)) }));
}

function atoms(items: TextPiece[]): Atom[] {
  const out: (Atom & { run?: number; space: boolean })[] = [];
  for (const it of items) {
    const raw = it.str.replace(/\s+/g, ' ');
    const per = it.w / Math.max(1, raw.length);
    const lead = raw.length - raw.trimStart().length, trail = raw.length - raw.trimEnd().length;
    const x0 = it.x + lead * per, x1 = Math.max(it.x + it.w - trail * per, x0 + 0.5);
    const text = raw.trim();
    const last = out[out.length - 1];
    if (last) {
      const gap = x0 - last.x1;
      const em = Math.min(last.size, it.size);
      const touching = gap <= 0.12 * em;
      const sameRun = last.run !== undefined && last.run === it.run && gap <= em;
      const spaced = (last.space || lead > 0) && gap <= 0.65 * em;
      if (touching || sameRun || spaced) {
        last.text += gap > 0.12 * em ? ' ' + text : text;
        last.x1 = Math.max(last.x1, x1);
        last.run = it.run; last.space = trail > 0;
        continue;
      }
    }
    out.push({ text, x0, x1, size: it.size, run: it.run, space: trail > 0 });
  }
  return out.map(({ text, x0, x1, size }) => ({ text, x0, x1, size }));
}

/**
 * Column bands of a block: the stretches between strips of white space that run down
 * nearly every line with two or more atoms (a few lines may cross a strip, such as a
 * heading over two columns).
 */
export function columnBands(block: PdfLine[]): [number, number][] {
  const multi = block.filter(l => l.atoms.length >= 2);
  const all = multi.flatMap(l => l.atoms);
  if (!all.length) return [];
  const lo = Math.min(...all.map(a => a.x0)), hi = Math.max(...all.map(a => a.x1));
  const step = 0.5;
  const bins = Math.min(20000, Math.ceil((hi - lo) / step) + 1);
  const cover = new Int32Array(bins);
  for (const l of multi) {
    const mark = new Uint8Array(bins);
    for (const a of l.atoms) for (let b = Math.floor((a.x0 - lo) / step); b <= Math.min(bins - 1, Math.ceil((a.x1 - lo) / step) - 1); b++) mark[Math.max(0, b)] = 1;
    for (let b = 0; b < bins; b++) cover[b] += mark[b];
  }
  const tol = multi.length >= 4 ? Math.max(1, Math.floor(multi.length * 0.15)) : 0;
  const bands: [number, number][] = [];
  let start = -1;
  for (let b = 0; b <= bins; b++) {
    const ink = b < bins && cover[b] > tol;
    if (ink && start < 0) start = b;
    if (!ink && start >= 0) { bands.push([lo + start * step, lo + b * step]); start = -1; }
  }
  // a strip narrower than a sliver (rounding between neighbouring glyphs) doesn't split columns
  const merged: [number, number][] = [];
  for (const band of bands) {
    const last = merged[merged.length - 1];
    if (last && band[0] - last[1] < 1) last[1] = band[1]; else merged.push([...band]);
  }
  return merged;
}

function toRows(block: PdfLine[], bands: [number, number][]): string[][] {
  return block.map(l => {
    const row = bands.map(() => '');
    for (const s of l.atoms) {
      let best = -1, bestOverlap = 0;
      bands.forEach(([a, b], i) => { const o = Math.min(b, s.x1) - Math.max(a, s.x0); if (o > bestOverlap) { bestOverlap = o; best = i; } });
      if (best < 0) {
        const mid = (s.x0 + s.x1) / 2;
        let d = Infinity;
        bands.forEach(([a, b], i) => { const dd = Math.abs((a + b) / 2 - mid); if (dd < d) { d = dd; best = i; } });
      }
      row[best] = row[best] ? `${row[best]} ${s.text}` : s.text;
    }
    return row;
  });
}

interface Found { page: number; rows: string[][]; bands: [number, number][]; top: boolean; bottom: boolean }

function median(xs: number[]): number {
  const s = [...xs].sort((a, b) => a - b);
  return s.length ? s[Math.floor(s.length / 2)] : 0;
}

/** Tables among one page's lines. */
export function pageTables(lines: PdfLine[]): Found[] {
  const out: Found[] = [];
  let i = 0;
  while (i < lines.length) {
    if (lines[i].atoms.length < 2) { i++; continue; }
    const block: PdfLine[] = [lines[i]];
    let j = i + 1;
    while (j < lines.length) {
      const prev = block[block.length - 1], l = lines[j];
      const spacing = block.length > 1 ? median(block.slice(1).map((x, k) => block[k].y - x.y)) : prev.size * 1.6;
      const near = (a: PdfLine, b: PdfLine) => a.y - b.y <= Math.max(spacing * 2.2, a.size * 2.6);
      if (!near(prev, l)) break;
      if (l.atoms.length >= 2) { block.push(l); j++; continue; }
      // one atom on its own (a wrapped value or a group label) stays only when the table carries on after it
      const next = lines[j + 1];
      if (next && next.atoms.length >= 2 && near(l, next)) { block.push(l); j++; continue; }
      break;
    }
    const multi = block.filter(l => l.atoms.length >= 2).length;
    if (multi >= 2) {
      const bands = columnBands(block);
      if (bands.length >= 2) {
        const rows = toRows(block, bands).filter(r => r.some(c => c));
        const filled = rows.reduce((n, r) => n + r.filter(Boolean).length, 0);
        if (rows.length >= 2 && filled >= rows.length * bands.length * 0.4) {
          out.push({ page: lines[i].page, rows, bands, top: lines.slice(0, i).every(x => x.atoms.length < 2), bottom: j >= lines.length || lines.slice(j).every(x => x.atoms.length < 2) });
        }
      }
    }
    i = Math.max(j, i + 1);
  }
  return out;
}

const sameBands = (a: [number, number][], b: [number, number][]) =>
  a.length === b.length && a.every(([x0, x1], i) => Math.abs((x0 + x1) / 2 - (b[i][0] + b[i][1]) / 2) <= Math.max(24, (x1 - x0) * 0.6));

/** Every table found in the text, in reading order. */
export function findPdfTables(items: TextPiece[]): PdfTable[] {
  const byPage = new Map<number, TextPiece[]>();
  for (const it of items) { const l = byPage.get(it.page) ?? []; l.push(it); byPage.set(it.page, l); }
  const found: (Found & { endPage: number })[] = [];
  for (const page of [...byPage.keys()].sort((a, b) => a - b)) {
    for (const t of pageTables(pageLines(byPage.get(page)!))) {
      const prev = found[found.length - 1];
      // runs on from the foot of the previous page: same columns, the first table on this page
      if (prev && prev.endPage === page - 1 && prev.bottom && t.top && sameBands(prev.bands, t.bands)) {
        const repeatHead = t.rows[0].join('\u0001') === prev.rows[0].join('\u0001');
        prev.rows.push(...(repeatHead ? t.rows.slice(1) : t.rows));
        prev.endPage = page; prev.bottom = t.bottom;
        continue;
      }
      found.push({ ...t, endPage: page });
    }
  }
  return found.map((t, i) => ({ name: `Table ${i + 1}`, page: t.page, endPage: t.endPage, rows: t.rows }));
}

/** The table a query asked for by name, or the first when it names none. */
export function pickPdfTable(tables: PdfTable[], name?: string): PdfTable | null {
  if (!name) return tables[0] ?? null;
  return tables.find(t => t.name.toLowerCase() === name.toLowerCase()) ?? null;
}
