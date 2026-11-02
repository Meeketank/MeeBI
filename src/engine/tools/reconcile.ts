// Reconciliation: find what is missing, duplicated or different between two lists, two columns, two
// rows or two whole sheets. Two modes: "without sequence" (is each item there at all? order ignored)
// and "with sequence" (the same items in the same order; an item out of place is reported).

import { cellText, columnIndex, type Cell, type DataSet } from './tableData';
import { parseInput } from '../values';

export interface MatchOptions {
  caseSensitive?: boolean;
  /** ignore spaces at the ends and runs of spaces inside */
  trim?: boolean;
  /** ignore punctuation (dots, commas, hyphens): "S. Shah" = "S Shah" */
  ignorePunctuation?: boolean;
  /** numbers match when equal ("1" = "1.0" = "1,000" = "1000") */
  numeric?: boolean;
}

/** How two items are compared: the same key means the same item. */
export function keyOf(v: unknown, o: MatchOptions = {}): string {
  let t = cellText(v);
  if (o.trim !== false) t = t.replace(/\s+/g, ' ').trim();
  if (!o.caseSensitive) t = t.toLowerCase();
  if (o.ignorePunctuation) t = t.replace(/[.,;:'"`\-_/\\()]/g, '').replace(/\s+/g, ' ').trim();
  if (o.numeric !== false && isPlainNumber(t)) t = String(Number(t.replace(/,/g, '')));
  return t;
}

/**
 * Text that is safely the same as its number: "1,000" and "1000.0" are 1000, but a code with a
 * leading zero ("007"), a comma that is not a thousands mark ("1,5") or a number longer than
 * 15 digits (a card or account number, which a number cannot hold exactly) stays text.
 */
function isPlainNumber(t: string): boolean {
  const m = /^[-+]?((?:\d{1,3}(?:,\d{3})+|\d+)?)(?:\.(\d+))?$/.exec(t);
  if (!m || !/\d/.test(t)) return false;
  const whole = m[1].replace(/,/g, ''), frac = (m[2] ?? '').replace(/0+$/, '');
  if (whole.length > 1 && whole.startsWith('0')) return false;
  return (whole.replace(/^0+/, '') + frac).length <= 15;
}

/** An amount however it is written: "₹1,200", "(500)", "500-", "12%", a date as text. */
function amountOf(v: unknown): number | null {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const t = cellText(v).trim();
  if (!t || !/\d/.test(t)) return null;
  const p = parseInput(t).value;
  return typeof p === 'number' && Number.isFinite(p) ? p : null;
}

export interface Item { value: string; /** 1-based position in its list */ pos: number; /** where it came from: "Sheet1!B5" */ at?: string }

export interface ListResult {
  /** in the first list, not in the second */
  missingInB: Item[];
  /** in the second list, not in the first */
  missingInA: Item[];
  /** repeated inside the first list (every extra occurrence) */
  duplicatesA: { value: string; count: number; positions: number[] }[];
  duplicatesB: { value: string; count: number; positions: number[] }[];
  /** with sequence: items present in both but in a different place, as A position → B position */
  outOfOrder: { value: string; posA: number; posB: number }[];
  matched: number;
  totalA: number;
  totalB: number;
  /** blank cells skipped in each list */
  blanksA: number;
  blanksB: number;
}

export function toItems(values: unknown[], atOf?: (i: number) => string): { items: Item[]; blanks: number } {
  const items: Item[] = [];
  let blanks = 0;
  values.forEach((v, i) => {
    const t = cellText(v);
    if (!t) { blanks++; return; }
    items.push({ value: t, pos: items.length + 1, at: atOf?.(i) });
  });
  return { items, blanks };
}

function dupes(items: Item[], o: MatchOptions) {
  const m = new Map<string, Item[]>();
  for (const it of items) { const k = keyOf(it.value, o); (m.get(k) ?? m.set(k, []).get(k)!).push(it); }
  return [...m.values()].filter(g => g.length > 1).map(g => ({ value: g[0].value, count: g.length, positions: g.map(x => x.pos) }));
}

/**
 * Compare two lists. Without sequence, an item counts as present when the other list holds it as
 * many times as it appears here (a name listed twice but present once is reported as missing once).
 * With sequence, a longest-common-subsequence match finds the items that stay in order; the rest
 * that exist in both lists are "out of order", and the rest that do not exist are missing.
 */
export function reconcileLists(a: Item[], b: Item[], o: MatchOptions & { sequence?: boolean; countDuplicates?: boolean } = {}): ListResult {
  const ka = a.map(x => keyOf(x.value, o)), kb = b.map(x => keyOf(x.value, o));
  const res: ListResult = { missingInB: [], missingInA: [], duplicatesA: dupes(a, o), duplicatesB: dupes(b, o), outOfOrder: [], matched: 0, totalA: a.length, totalB: b.length, blanksA: 0, blanksB: 0 };
  const countB = new Map<string, number>(), countA = new Map<string, number>();
  kb.forEach(k => countB.set(k, (countB.get(k) ?? 0) + 1));
  ka.forEach(k => countA.set(k, (countA.get(k) ?? 0) + 1));
  const perItem = o.countDuplicates !== false;
  if (!o.sequence) {
    const left = new Map(countB);
    a.forEach((it, i) => {
      const have = left.get(ka[i]) ?? 0;
      if (have > 0 && (perItem || true)) { left.set(ka[i], have - 1); res.matched++; } else res.missingInB.push(it);
    });
    const left2 = new Map(countA);
    b.forEach((it, i) => {
      const have = left2.get(kb[i]) ?? 0;
      if (have > 0) left2.set(kb[i], have - 1); else res.missingInA.push(it);
    });
    return res;
  }
  // with sequence: LCS over keys
  const n = a.length, m = b.length;
  if (n * m > 25_000_000) return reconcileLists(a, b, { ...o, sequence: false });
  const dp: Uint32Array[] = Array.from({ length: n + 1 }, () => new Uint32Array(m + 1));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) dp[i][j] = ka[i] === kb[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
  const inOrderA = new Set<number>(), inOrderB = new Set<number>();
  for (let i = 0, j = 0; i < n && j < m;) {
    if (ka[i] === kb[j]) { inOrderA.add(i); inOrderB.add(j); i++; j++; }
    else if (dp[i + 1][j] >= dp[i][j + 1]) i++; else j++;
  }
  res.matched = inOrderA.size;
  // leftovers that exist on the other side are out of order; the rest are missing
  const freeB = new Map<string, number[]>();
  b.forEach((_, j) => { if (!inOrderB.has(j)) (freeB.get(kb[j]) ?? freeB.set(kb[j], []).get(kb[j])!).push(j); });
  const usedB = new Set<number>();
  a.forEach((it, i) => {
    if (inOrderA.has(i)) return;
    const slot = freeB.get(ka[i]);
    if (slot?.length) { const j = slot.shift()!; usedB.add(j); res.outOfOrder.push({ value: it.value, posA: it.pos, posB: b[j].pos }); } else res.missingInB.push(it);
  });
  b.forEach((it, j) => { if (!inOrderB.has(j) && !usedB.has(j)) res.missingInA.push(it); });
  return res;
}

// ---------------------------------------------------------------------------
// Picking what to compare: a column, a row, a whole sheet, or a range
// ---------------------------------------------------------------------------

export type Pick =
  | { kind: 'column'; column: string }
  | { kind: 'columns'; columns: string[] }       // several columns joined per row ("First" + "Last")
  | { kind: 'row'; row: number }                   // 1-based sheet row (the header row counts as row 1)
  | { kind: 'sheet' }                              // each row is one item (all its cells joined)
  | { kind: 'cells' };                             // every cell is one item

export function describePick(p: Pick): string {
  return p.kind === 'column' ? `column "${p.column}"` : p.kind === 'columns' ? `columns ${p.columns.map(c => `"${c}"`).join(' + ')}` : p.kind === 'row' ? `row ${p.row}` : p.kind === 'sheet' ? 'every row of the sheet' : 'every cell of the sheet';
}

/** The items `pick` selects from `ds`, each with where it came from (sheet row and column). */
export function itemsFrom(ds: DataSet, pick: Pick, sheetLabel = ds.name, joiner = ' | '): { items: Item[]; blanks: number } {
  const L = (c: number) => { let s = ''; for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
  const withHeader: Cell[][] = [ds.headers, ...ds.rows];
  switch (pick.kind) {
    case 'column': {
      const c = columnIndex(ds, pick.column);
      if (c < 0) return { items: [], blanks: 0 };
      return toItems(ds.rows.map(r => r[c]), i => `${sheetLabel}!${L(c)}${i + 2}`);
    }
    case 'columns': {
      const cs = pick.columns.map(x => columnIndex(ds, x)).filter(c => c >= 0);
      return toItems(ds.rows.map(r => cs.map(c => cellText(r[c])).filter(Boolean).join(' ')), i => `${sheetLabel}!${L(cs[0] ?? 0)}${i + 2}`);
    }
    case 'row': {
      const r = withHeader[pick.row - 1];
      return r ? toItems(r, i => `${sheetLabel}!${L(i)}${pick.row}`) : { items: [], blanks: 0 };
    }
    case 'sheet':
      return toItems(ds.rows.map(r => r.map(cellText).join(joiner).replace(/(?:\s\|\s)+$/g, '')), i => `${sheetLabel}!row ${i + 2}`);
    case 'cells': {
      const flat: { v: Cell; at: string }[] = [];
      withHeader.forEach((r, i) => r.forEach((v, c) => flat.push({ v, at: `${sheetLabel}!${L(c)}${i + 1}` })));
      return toItems(flat.map(f => f.v), i => flat[i].at);
    }
  }
}

// ---------------------------------------------------------------------------
// Record matching: rows found by a key, then their other columns compared
// ---------------------------------------------------------------------------

export interface RecordDiff {
  key: string;
  rowA: number; rowB: number;
  /** columns that differ: A's value, B's value */
  changes: { column: string; a: string; b: string }[];
}
export interface RecordResult {
  missingInB: { key: string; row: number }[];
  missingInA: { key: string; row: number }[];
  duplicatesA: { key: string; rows: number[] }[];
  duplicatesB: { key: string; rows: number[] }[];
  mismatched: RecordDiff[];
  matched: number;
}

/**
 * Match the rows of A and B by key column (names can differ: "Names" in A, "Student" in B) and compare
 * the column pairs given. Numbers are equal when the values are (within `tolerance`).
 */
export function reconcileRecords(a: DataSet, b: DataSet, keyA: string, keyB: string, pairs: { a: string; b: string }[], o: MatchOptions & { tolerance?: number } = {}): RecordResult {
  const ia = columnIndex(a, keyA), ib = columnIndex(b, keyB);
  const res: RecordResult = { missingInB: [], missingInA: [], duplicatesA: [], duplicatesB: [], mismatched: [], matched: 0 };
  if (ia < 0 || ib < 0) return res;
  const index = (ds: DataSet, ci: number) => {
    const m = new Map<string, number[]>();
    ds.rows.forEach((r, i) => { const k = keyOf(r[ci], o); if (k) (m.get(k) ?? m.set(k, []).get(k)!).push(i); });
    return m;
  };
  const ma = index(a, ia), mb = index(b, ib);
  for (const rows of ma.values()) if (rows.length > 1) res.duplicatesA.push({ key: cellText(a.rows[rows[0]][ia]), rows: rows.map(r => r + 2) });
  for (const rows of mb.values()) if (rows.length > 1) res.duplicatesB.push({ key: cellText(b.rows[rows[0]][ib]), rows: rows.map(r => r + 2) });
  const pa = pairs.map(p => [columnIndex(a, p.a), columnIndex(b, p.b), p] as const).filter(([x, y]) => x >= 0 && y >= 0);
  const tol = o.tolerance ?? 0;
  for (const [k, rows] of ma) {
    const other = mb.get(k) ?? [];
    if (!other.length) { for (const r of rows) res.missingInB.push({ key: cellText(a.rows[r][ia]), row: r + 2 }); continue; }
    // a key on several rows (two payments on one invoice): pair them in order and check every pair;
    // the rows left over on one side are missing on the other
    for (let i = 0; i < Math.max(rows.length, other.length); i++) {
      if (i >= other.length) { res.missingInB.push({ key: cellText(a.rows[rows[i]][ia]), row: rows[i] + 2 }); continue; }
      if (i >= rows.length) { res.missingInA.push({ key: cellText(b.rows[other[i]][ib]), row: other[i] + 2 }); continue; }
      res.matched++;
      const ra = a.rows[rows[i]], rb = b.rows[other[i]];
      const changes: RecordDiff['changes'] = [];
      for (const [x, y, p] of pa) {
        const va = cellText(ra[x]), vb = cellText(rb[y]);
        const na = amountOf(ra[x]), nb = amountOf(rb[y]);
        // numbers compare as numbers, with room for the rounding noise of sums (0.1 + 0.2)
        const same = na !== null && nb !== null ? Math.abs(na - nb) <= tol + 1e-9 * Math.max(1, Math.abs(na), Math.abs(nb)) : keyOf(va, o) === keyOf(vb, o);
        if (!same) changes.push({ column: p.a === p.b ? p.a : `${p.a} / ${p.b}`, a: va, b: vb });
      }
      if (changes.length) res.mismatched.push({ key: cellText(ra[ia]), rowA: rows[i] + 2, rowB: other[i] + 2, changes });
    }
  }
  for (const [k, rows] of mb) if (!ma.has(k)) for (const r of rows) res.missingInA.push({ key: cellText(b.rows[r][ib]), row: r + 2 });
  return res;
}
