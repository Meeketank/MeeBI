// Reading a table copied from a web page, an email or Word (the clipboard's HTML), cell for cell:
// a cell that spans columns or rows fills every place it covers, line breaks inside a cell become
// spaces, and a title row across the top is told apart from the column names.

const ENTITIES: Record<string, string> = { nbsp: ' ', amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", '#39': "'", ndash: '\u2013', mdash: '\u2014', rsquo: '’', lsquo: '‘', rdquo: '”', ldquo: '“', hellip: '…', bull: '•', middot: '·', copy: '©', reg: '®', trade: '™', euro: '€', pound: '£', rupee: '₹' };

function decode(s: string): string {
  return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+\d*);/gi, (m, e: string) => {
    if (e[0] === '#') { const n = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10); return Number.isFinite(n) ? String.fromCodePoint(n) : m; }
    return ENTITIES[e.toLowerCase()] ?? m;
  });
}

function cellText(inner: string): string {
  return decode(inner
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<(style|script)\b[\s\S]*?<\/\1>/gi, '')
    .replace(/<br\s*\/?>/gi, ' ')
    .replace(/<\/(p|div|li)>/gi, ' ')
    .replace(/<[^>]+>/g, ''))
    .replace(/[\s ]+/g, ' ')
    .trim();
}

function attr(tag: string, name: string): number {
  const m = new RegExp(`\\b${name}\\s*=\\s*["']?(\\d+)`, 'i').exec(tag);
  return m ? Math.max(1, Math.min(1000, +m[1])) : 1;
}

export interface HtmlGrid {
  cells: string[][];
  /** Rows made of header cells (<th>, or inside <thead>). */
  headRows: number[];
  /** Per row, the columns where a cell spread over more than one column starts, with how many it covers. */
  spans: Map<number, number>[];
}

/** The first (largest) table in `html` as a grid; null when there is none. */
export function htmlTableGrid(html: string): HtmlGrid | null {
  const tables = html.match(/<table\b[\s\S]*?<\/table>/gi);
  if (!tables) return null;
  // nested tables: take the one with the most rows
  const pick = tables.map(t => ({ t, n: (t.match(/<tr\b/gi) || []).length })).sort((a, b) => b.n - a.n)[0].t;
  const theadEnd = (() => { const i = pick.search(/<\/thead>/i); return i < 0 ? -1 : i; })();
  const cells: string[][] = [];
  const headRows: number[] = [];
  const spans: Map<number, number>[] = [];
  const pending: (null | { text: string; left: number })[] = [];   // a row span still covering this column
  const trRe = /<tr\b[^>]*>([\s\S]*?)(?=<tr\b|<\/table>|<\/tbody>|<\/thead>|<\/tfoot>)/gi;
  let tr: RegExpExecArray | null;
  while ((tr = trRe.exec(pick))) {
    const row: string[] = [];
    const rowSpans = new Map<number, number>();
    let allTh = true, any = false;
    const cellRe = /<(td|th)\b([^>]*)>([\s\S]*?)(?=<td\b|<th\b|<\/tr>|$)/gi;
    let m: RegExpExecArray | null;
    let col = 0;
    const fillPending = () => { while (pending[col]) { row[col] = pending[col]!.text; if (--pending[col]!.left <= 0) pending[col] = null; col++; } };
    while ((m = cellRe.exec(tr[1]))) {
      any = true;
      if (m[1].toLowerCase() !== 'th') allTh = false;
      fillPending();
      const text = cellText(m[3].replace(/<\/t[dh]>[\s\S]*$/i, ''));
      const cs = attr(m[2], 'colspan'), rs = attr(m[2], 'rowspan');
      if (cs > 1) rowSpans.set(col, cs);
      for (let c = 0; c < cs; c++) {
        row[col + c] = c === 0 ? text : '';
        if (rs > 1) pending[col + c] = { text: c === 0 ? text : '', left: rs - 1 };
      }
      col += cs;
    }
    fillPending();
    // spans from above past the last cell of this row
    for (let c = col; c < pending.length; c++) if (pending[c]) { row[c] = pending[c]!.text; if (--pending[c]!.left <= 0) pending[c] = null; }
    if (!any && !row.length) continue;
    for (let c = 0; c < row.length; c++) if (row[c] === undefined) row[c] = '';
    if (allTh || (theadEnd >= 0 && tr.index < theadEnd)) headRows.push(cells.length);
    cells.push(row);
    spans.push(rowSpans);
  }
  if (!cells.length) return null;
  const width = Math.max(...cells.map(r => r.length));
  for (const r of cells) while (r.length < width) r.push('');
  // drop columns that are empty all the way down
  const keep = Array.from({ length: width }, (_, c) => cells.some(r => r[c] !== ''));
  if (keep.some(k => !k)) {
    const map = keep.map((k, c) => (k ? c : -1)).filter(c => c >= 0);
    return { cells: cells.map(r => map.map(c => r[c])), headRows, spans: spans.map(s => { const o = new Map<number, number>(); s.forEach((v, c) => { const i = map.indexOf(c); if (i >= 0) o.set(i, v); }); return o; }) };
  }
  return { cells, headRows, spans };
}
