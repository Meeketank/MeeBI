// Turning recognised words (text with a box on the picture) into a table: rows, columns, merged
// headings and cells that wrap onto two or three lines. Works on a bordered table (lines found in the
// picture) and on one with no borders at all (the gaps between columns). Pure: no pictures in here.

export interface OcrWord { text: string; x0: number; y0: number; x1: number; y1: number; conf?: number }

export interface RuledLines {
  /** horizontal lines: y and the x range they cover */
  hs: { y: number; x0: number; x1: number }[];
  /** vertical lines: x and the y range they cover */
  vs: { x: number; y0: number; y1: number }[];
}

export interface OcrTable {
  /** cells as text, rows × columns; a merged cell's text sits in its top-left cell */
  cells: string[][];
  merges: { r1: number; c1: number; r2: number; c2: number }[];
  /** lines above the table that span it (a title, a date) */
  title: string[];
  /** words with a low score, as "row,col", for the review step to highlight */
  doubtful: string[];
  mode: 'ruled' | 'gaps' | 'lines';
  /** share of the words that landed inside a cell (ruled tables) */
  coverage?: number;
  /** ruled tables: where each cell sits on the picture, and how sure the reader was of it (0-100) */
  boxes?: ({ x0: number; y0: number; x1: number; y1: number; conf: number } | null)[][];
  /** the boxes hug the words (no table lines around them) */
  tight?: boolean;
}

const median = (a: number[]) => { const s = a.slice().sort((x, y) => x - y); return s.length ? s[Math.floor(s.length / 2)] : 0; };
const cx = (w: { x0: number; x1: number }) => (w.x0 + w.x1) / 2;
const cy = (w: { y0: number; y1: number }) => (w.y0 + w.y1) / 2;

/** Words on the same line of text. */
export function groupLines(words: OcrWord[]): OcrWord[][] {
  const h = median(words.map(w => w.y1 - w.y0)) || 10;
  const sorted = words.slice().sort((a, b) => cy(a) - cy(b));
  const lines: { words: OcrWord[]; y: number }[] = [];
  for (const w of sorted) {
    const line = lines.find(l => Math.abs(l.y - cy(w)) < h * 0.5);
    if (line) { line.words.push(w); line.y = line.words.reduce((a, x) => a + cy(x), 0) / line.words.length; } else lines.push({ words: [w], y: cy(w) });
  }
  return lines.sort((a, b) => a.y - b.y).map(l => l.words.sort((a, b) => a.x0 - b.x0));
}

interface Frag { text: string; x0: number; x1: number; y0: number; y1: number; conf: number }

/** Words on one line joined into phrases: a gap wider than about one letter-height starts a new cell. */
function fragments(line: OcrWord[], gap: number): Frag[] {
  const out: Frag[] = [];
  for (const w of line) {
    const last = out[out.length - 1];
    if (last && w.x0 - last.x1 <= gap) { last.text += ' ' + w.text; last.x1 = Math.max(last.x1, w.x1); last.y0 = Math.min(last.y0, w.y0); last.y1 = Math.max(last.y1, w.y1); last.conf = Math.min(last.conf, w.conf ?? 100); }
    else out.push({ text: w.text, x0: w.x0, x1: w.x1, y0: w.y0, y1: w.y1, conf: w.conf ?? 100 });
  }
  return out;
}

const clean = (t: string) => t.replace(/\s+/g, ' ').trim();

// ---------------------------------------------------------------------------
// With lines in the picture
// ---------------------------------------------------------------------------

function cluster(vals: number[], tol: number): number[] {
  const s = vals.slice().sort((a, b) => a - b);
  const out: number[][] = [];
  for (const v of s) { const g = out[out.length - 1]; if (g && v - g[g.length - 1] <= tol) g.push(v); else out.push([v]); }
  return out.map(g => g.reduce((a, b) => a + b, 0) / g.length);
}

export function ruledTable(words: OcrWord[], lines: RuledLines): OcrTable | null {
  const h = median(words.map(w => w.y1 - w.y0)) || 10;
  const ys = cluster(lines.hs.map(l => l.y), h * 0.6), xs = cluster(lines.vs.map(l => l.x), h * 0.6);
  if (ys.length < 3 || xs.length < 3) return null;
  const R = ys.length - 1, C = xs.length - 1;
  const rowOf = (y: number) => { for (let r = 0; r < R; r++) if (y >= ys[r] && y < ys[r + 1]) return r; return -1; };
  const colOf = (x: number) => { for (let c = 0; c < C; c++) if (x >= xs[c] && x < xs[c + 1]) return c; return -1; };
  // is the border between two neighbouring cells drawn?
  const vDrawn = (r: number, c: number) => {   // the line right of column c in row band r
    const x = xs[c + 1], y0 = ys[r], y1 = ys[r + 1];
    return lines.vs.some(l => Math.abs(l.x - x) <= h * 0.8 && Math.min(l.y1, y1) - Math.max(l.y0, y0) >= (y1 - y0) * 0.6);
  };
  const hDrawn = (r: number, c: number) => {   // the line under row r in column band c
    const y = ys[r + 1], x0 = xs[c], x1 = xs[c + 1];
    return lines.hs.some(l => Math.abs(l.y - y) <= h * 0.8 && Math.min(l.x1, x1) - Math.max(l.x0, x0) >= (x1 - x0) * 0.6);
  };
  // owner[r][c]: the top-left cell of the merged block this cell belongs to
  const owner: [number, number][][] = Array.from({ length: R }, (_, r) => Array.from({ length: C }, (_, c) => [r, c] as [number, number]));
  for (let r = 0; r < R; r++) for (let c = 0; c < C - 1; c++) if (!vDrawn(r, c)) owner[r][c + 1] = owner[r][c];
  for (let r = 0; r < R - 1; r++) for (let c = 0; c < C; c++) if (!hDrawn(r, c)) owner[r + 1][c] = owner[r][c];
  const text: string[][][] = Array.from({ length: R }, () => Array.from({ length: C }, () => [] as string[]));
  const buckets = new Map<string, OcrWord[]>();
  const doubtful = new Set<string>();
  let inside = 0;
  for (const w of words) {
    const r = rowOf(cy(w)), c = colOf(cx(w));
    if (r < 0 || c < 0) continue;
    inside++;
    const [orr, occ] = owner[r][c];
    const k = `${orr},${occ}`;
    (buckets.get(k) ?? buckets.set(k, []).get(k)!).push(w);
    if ((w.conf ?? 100) < 60) doubtful.add(k);
  }
  const cells: string[][] = Array.from({ length: R }, () => Array.from({ length: C }, () => ''));
  const boxes: NonNullable<OcrTable['boxes']> = Array.from({ length: R }, () => Array.from({ length: C }, () => null));
  for (const [k, ws] of buckets) {
    const [r, c] = k.split(',').map(Number);
    cells[r][c] = clean(groupLines(ws).map(l => l.map(w => w.text).join(' ')).join(' '));
    text[r][c] = [cells[r][c]];
    let r2 = r, c2 = c;
    owner.forEach((row, rr) => row.forEach(([a, b], cc) => { if (a === r && b === c) { r2 = Math.max(r2, rr); c2 = Math.max(c2, cc); } }));
    boxes[r][c] = { x0: xs[c], y0: ys[r], x1: xs[c2 + 1], y1: ys[r2 + 1], conf: ws.reduce((a, w) => a + (w.conf ?? 100), 0) / ws.length };
  }
  const merges: OcrTable['merges'] = [];
  const seen = new Set<string>();
  for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) {
    const [orr, occ] = owner[r][c];
    const k = `${orr},${occ}`;
    if (seen.has(k) || (orr === r && occ === c && !owner.some((row, rr) => row.some(([a, b], cc) => a === r && b === c && (rr !== r || cc !== c))))) continue;
    seen.add(k);
    let r2 = orr, c2 = occ;
    owner.forEach((row, rr) => row.forEach(([a, b], cc) => { if (a === orr && b === occ) { r2 = Math.max(r2, rr); c2 = Math.max(c2, cc); } }));
    if (r2 > orr || c2 > occ) merges.push({ r1: orr, c1: occ, r2, c2 });
  }
  return { cells, merges, title: [], doubtful: [...doubtful], mode: 'ruled', coverage: inside / Math.max(1, words.length), boxes };
}

// ---------------------------------------------------------------------------
// Without lines: column gutters
// ---------------------------------------------------------------------------

export function gapTable(words: OcrWord[]): OcrTable | null {
  if (words.length < 4) return null;
  const h = median(words.map(w => w.y1 - w.y0)) || 10;
  const lines = groupLines(words);
  if (lines.length < 2) return null;
  const rows = lines.map(l => fragments(l, h * 1.1));
  const left = Math.min(...words.map(w => w.x0)), right = Math.max(...words.map(w => w.x1));
  // how many lines have text at each x (single fragments that span most of the width are titles; leave them out)
  const wide = (f: Frag) => f.x1 - f.x0 > (right - left) * 0.6 && rows.length > 3;
  const body = rows.filter(r => !(r.length === 1 && wide(r[0])));
  const total = Math.max(1, body.length);
  const W = Math.ceil(right - left) + 1;
  const cover = new Int32Array(W + 1);
  for (const r of body) for (const f of r) for (let x = Math.floor(f.x0 - left); x <= Math.min(W - 1, Math.ceil(f.x1 - left)); x++) cover[x]++;
  // gutters: runs of x covered by (almost) no line, at least a letter-height wide
  const allow = Math.max(0, Math.floor(total * 0.08));
  const cuts: number[] = [];
  let run = -1;
  for (let x = 0; x <= W; x++) {
    const empty = x < W && cover[x] <= allow;
    if (empty && run < 0) run = x;
    if (!empty && run >= 0) { if (x - run >= h * 0.9 && run > 0) cuts.push(left + (run + x) / 2); run = -1; }
  }
  if (!cuts.length) return null;
  const bounds = [left - 1, ...cuts, right + 1];
  const C = bounds.length - 1;
  const colOf = (f: Frag) => { const m = (f.x0 + f.x1) / 2; for (let c = 0; c < C; c++) if (m >= bounds[c] && m < bounds[c + 1]) return c; return C - 1; };
  const span = (f: Frag): [number, number] => { let a = C, b = -1; for (let c = 0; c < C; c++) if (f.x1 > bounds[c] + h * 0.3 && f.x0 < bounds[c + 1] - h * 0.3) { a = Math.min(a, c); b = Math.max(b, c); } return a > b ? [colOf(f), colOf(f)] : [a, b]; };

  // rows: a line starts a new row when the first column has text, or when it sits well apart from the line above
  const gaps = lines.slice(1).map((l, i) => Math.min(...l.map(w => w.y0)) - Math.max(...lines[i].map(w => w.y1)));
  // line gaps fall in two groups when cells wrap (a small one inside a cell, a bigger one between rows)
  const gs = gaps.map(g => Math.max(0, g)).sort((a, b) => a - b);
  let cut = 0;
  if (gs.length >= 4) {
    let lo = gs[0], hi = gs[gs.length - 1];
    for (let it = 0; it < 12 && hi - lo > 0; it++) {
      const mid = (lo + hi) / 2;
      const a = gs.filter(g => g <= mid), b = gs.filter(g => g > mid);
      if (!a.length || !b.length) break;
      lo = a.reduce((x, y) => x + y, 0) / a.length; hi = b.reduce((x, y) => x + y, 0) / b.length;
    }
    if (hi > 0 && hi / Math.max(lo, h * 0.1) >= 1.8) cut = (lo + hi) / 2;
  }
  type Row = { frags: Frag[][]; y0: number; y1: number };
  const grid: Row[] = [];
  const titleLines: string[] = [];
  const small = (g: number) => cut > 0 && g <= cut;
  const spanY = (r: Frag[]): [number, number] => [Math.min(...r.map(f => f.y0)), Math.max(...r.map(f => f.y1))];
  let carry: Frag[] = [];
  rows.forEach((r, i) => {
    if (r.length === 1 && wide(r[0]) && (i < 3 || i === rows.length - 1) && C > 2) { titleLines.push(clean(r[0].text)); return; }
    const [y0, y1] = spanY(r);
    const gap = grid.length ? Math.max(0, y0 - grid[grid.length - 1].y1) : Infinity;
    const has0 = r.some(f => colOf(f) === 0);
    const next = rows[i + 1];
    const gapNext = next ? Math.max(0, spanY(next)[0] - y1) : Infinity;
    // a line of text that fills only some columns and hugs the line above continues that row
    if (!has0 && grid.length && small(gap)) {
      const prev = grid[grid.length - 1];
      for (const f of r) prev.frags[colOf(f)] = [...(prev.frags[colOf(f)] ?? []), f];
      prev.y1 = y1;
      return;
    }
    // the first line of a tall cell whose row's other cells are centred: it belongs to the next line's row
    if (!has0 && next && next.some(f => colOf(f) === 0) && small(gapNext)) { carry = [...carry, ...r]; return; }
    const frags: Frag[][] = Array.from({ length: C }, () => []);
    for (const f of [...carry, ...r]) frags[colOf(f)].push(f);
    carry = [];
    grid.push({ frags, y0: Math.min(y0, ...(frags.flat().map(f => f.y0))), y1 });
  });
  if (grid.length < 2) return null;
  const cells = grid.map(row => row.frags.map(fs => clean(fs.map(f => f.text).join(' '))));
  const doubtful: string[] = [];
  grid.forEach((row, r) => row.frags.forEach((fs, c) => { if (fs.some(f => f.conf < 60)) doubtful.push(`${r},${c}`); }));
  // merged headings: one phrase that crosses a gutter, in a row where the other columns are not just empty
  const merges: OcrTable['merges'] = [];
  rows.forEach((r) => {
    if (r.length < 2 && !(r.length === 1 && !wide(r[0]) && span(r[0])[1] > span(r[0])[0])) return;
    for (const f of r) {
      const [a, b] = span(f);
      if (b > a) {
        const ri = cells.findIndex((row, i) => row[a] === clean(f.text) && !merges.some(m => m.r1 === i && m.c1 === a));
        if (ri >= 0) { merges.push({ r1: ri, c1: a, r2: ri, c2: b }); for (let c = a + 1; c <= b; c++) cells[ri][c] = ''; }
      }
    }
  });
  // drop columns with nothing in them
  const boxes = grid.map(row => row.frags.map(fs => (fs.length ? { x0: Math.min(...fs.map(f => f.x0)), y0: Math.min(...fs.map(f => f.y0)), x1: Math.max(...fs.map(f => f.x1)), y1: Math.max(...fs.map(f => f.y1)), conf: fs.reduce((a, f) => a + f.conf, 0) / fs.length } : null)));
  return { cells, merges, title: titleLines, doubtful, mode: 'gaps', boxes, tight: true };
}

/** One line of text per row, cells split where a gap is wider than a few letters ("name   amount"). */
export function lineTable(words: OcrWord[]): OcrTable {
  const h = median(words.map(w => w.y1 - w.y0)) || 10;
  const lines = groupLines(words).map(l => fragments(l, h * 1.6));
  const C = Math.max(1, ...lines.map(l => l.length));
  return { cells: lines.map(l => Array.from({ length: C }, (_, i) => clean(l[i]?.text ?? ''))), merges: [], title: [], doubtful: [], mode: 'lines' };
}

/** The best table for these words: with the lines of the picture when it has them, else by column gaps. */
export function wordsToTable(words: OcrWord[], lines?: RuledLines): OcrTable {
  const ws = words.filter(w => w.text.trim() && w.x1 > w.x0);
  if (!ws.length) return { cells: [[]], merges: [], title: [], doubtful: [], mode: 'lines' };
  if (lines) { const t = ruledTable(ws, lines); if (t && (t.coverage ?? 0) >= 0.7) return t; }
  return gapTable(ws) ?? lineTable(ws);
}

/** Cells as plain rows for a sheet: empty columns and rows removed. */
export function trimTable(t: OcrTable): OcrTable {
  const R = t.cells.length, C = Math.max(0, ...t.cells.map(r => r.length));
  const keepC = Array.from({ length: C }, (_, c) => t.cells.some(r => (r[c] ?? '') !== '') || t.merges.some(m => c >= m.c1 && c <= m.c2));
  const keepR = t.cells.map(r => r.some(c => c !== ''));
  const mapC = keepC.map((k, i) => (k ? keepC.slice(0, i).filter(Boolean).length : -1));
  const mapR = keepR.map((k, i) => (k ? keepR.slice(0, i).filter(Boolean).length : -1));
  const cells = t.cells.filter((_, r) => keepR[r]).map(r => Array.from({ length: C }, (_, c) => r[c] ?? '').filter((_, c) => keepC[c]));
  const merges = t.merges.map(m => {
    const c1 = mapC.slice(m.c1, m.c2 + 1).find(x => x >= 0), c2 = [...mapC.slice(m.c1, m.c2 + 1)].reverse().find(x => x >= 0);
    const r1 = mapR.slice(m.r1, m.r2 + 1).find(x => x >= 0), r2 = [...mapR.slice(m.r1, m.r2 + 1)].reverse().find(x => x >= 0);
    return c1 === undefined || c2 === undefined || r1 === undefined || r2 === undefined ? null : { r1, c1, r2, c2 };
  }).filter((m): m is { r1: number; c1: number; r2: number; c2: number } => !!m && (m.r2 > m.r1 || m.c2 > m.c1));
  void R;
  const boxes = t.boxes ? t.boxes.filter((_, r) => keepR[r]).map(row => Array.from({ length: C }, (_, c) => row[c] ?? null).filter((_, c) => keepC[c])) : undefined;
  return { ...t, cells, merges, boxes, doubtful: t.doubtful.map(k => { const [r, c] = k.split(',').map(Number); return mapR[r] >= 0 && mapC[c] >= 0 ? `${mapR[r]},${mapC[c]}` : ''; }).filter(Boolean) };
}
