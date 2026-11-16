// Two people editing the same Drive workbook at once: their changes are put together cell by cell,
// the way Google Sheets does, instead of one save replacing the other.
//
// `base` is the workbook as it was when this copy last matched Drive, `mine` is the open workbook
// and `theirs` is what is on Drive now. The result starts from theirs and adds every change made
// here since base: cell values, formats, column widths and row heights, new sheets, and anything
// else (reports, measures, names...) that only this copy changed. When both changed the same cell,
// this copy's value wins, because it is the newer edit on this screen and the next save shares it.

//
// Rows and columns inserted or deleted on either side are matched up first, so an edit lands on the
// same row it was made on: one person inserting a row while another changes a cell further down keeps
// both changes (Google Sheets does the same). This copy's inserts and deletes are replayed on theirs
// with the normal insert/delete (formulas, charts, tables and names follow), then cells are merged
// through the row and column matching.

import type { Raw, Sheet, Workbook } from '../../engine/types';
import { eachIndex, setCells, insertOrDelete, type CellUpdate } from '../../engine/workbook';
import { shiftFormula, isFormula } from '../../engine/formula/parser';
import { cellKey, addrToA1 } from '../../engine/address';

/**
 * A cell both copies changed to different values (or that this copy changed while the other copy
 * deleted its row or column). The merge keeps this copy's value; the other value is kept in the
 * other person's saved version, which the caller pins on Drive and offers as a copy.
 */
export interface MergeConflict { sheet: string; cell: string; mine: Raw; theirs: Raw | undefined; kind: 'both-changed' | 'deleted-there' }

const same = (a: unknown, b: unknown) => a === b || JSON.stringify(a) === JSON.stringify(b);

/** Cells whose value differs between two versions of a sheet. */
function changedCells(base: Sheet, mine: Sheet): CellUpdate[] {
  if (base.rows === mine.rows) return [];
  const out: CellUpdate[] = [];
  const rows = new Set<number>();
  eachIndex(base.rows, (_r, i) => { rows.add(i); });
  eachIndex(mine.rows, (_r, i) => { rows.add(i); });
  for (const r of rows) {
    const a = base.rows[r], b = mine.rows[r];
    if (a === b) continue;
    const cols = new Set<number>();
    eachIndex(a, (_v, c) => { cols.add(c); });
    eachIndex(b, (_v, c) => { cols.add(c); });
    for (const c of cols) {
      const va: Raw = a?.[c] ?? null, vb: Raw = b?.[c] ?? null;
      if (va !== vb) out.push({ r, c, v: vb });
    }
  }
  return out;
}

/** Keys of a record that changed between base and mine, applied onto theirs. */
function mergeRecord<T>(base: Record<string | number, T> | undefined, mine: Record<string | number, T> | undefined, theirs: Record<string | number, T> | undefined): Record<string | number, T> | undefined {
  if (base === mine) return theirs;
  const out: Record<string | number, T> = { ...(theirs ?? {}) };
  const keys = new Set([...Object.keys(base ?? {}), ...Object.keys(mine ?? {})]);
  let changed = false;
  for (const k of keys) {
    const a = base?.[k], b = mine?.[k];
    if (same(a, b)) continue;
    changed = true;
    if (b === undefined) delete out[k]; else out[k] = b;
  }
  return changed ? out : theirs;
}

/** Where each row (column) of `base` is now in `theirs`; -1 when theirs deleted it. Identity when nothing moved. */
interface Maps { rows: Int32Array | null; cols: Int32Array | null }
const mapIdx = (m: Int32Array | null, i: number) => (m ? (i < m.length ? m[i] : m.length ? i - m.length + (lastMapped(m) + 1) : i) : i);
function lastMapped(m: Int32Array): number { for (let i = m.length - 1; i >= 0; i--) if (m[i] >= 0) return m[i] + (m.length - 1 - i); return -1; }

/** A record keyed by "r:c" (styles), by row, or by column, moved through the maps. */
function remapCells<T>(rec: Record<string, T> | undefined, maps: Maps): Record<string, T> | undefined {
  if (!rec || (!maps.rows && !maps.cols)) return rec;
  const out: Record<string, T> = {};
  for (const [k, v] of Object.entries(rec)) {
    const [r, c] = k.split(':').map(Number);
    const r2 = mapIdx(maps.rows, r), c2 = mapIdx(maps.cols, c);
    if (r2 >= 0 && c2 >= 0) out[cellKey(r2, c2)] = v;
  }
  return out;
}
function remapLine<T>(rec: Record<string | number, T> | undefined, m: Int32Array | null): Record<string | number, T> | undefined {
  if (!rec || !m) return rec;
  const out: Record<string | number, T> = {};
  for (const [k, v] of Object.entries(rec)) { const i = mapIdx(m, +k); if (i >= 0) out[i] = v; }
  return out;
}

function mergeSheet(base: Sheet, mine: Sheet, theirs: Sheet, maps: Maps = { rows: null, cols: null }, conflicts?: MergeConflict[]): Sheet {
  if (base === mine) return theirs;
  let out = theirs;
  const cells = changedCells(base, mine).flatMap(u => {
    const r = mapIdx(maps.rows, u.r), c = mapIdx(maps.cols, u.c);
    if (r < 0 || c < 0) { conflicts?.push({ sheet: mine.name, cell: addrToA1(u.r, u.c), mine: u.v, theirs: undefined, kind: 'deleted-there' }); return []; }
    if (conflicts && theirs.rows !== base.rows) {
      const tv: Raw = theirs.rows[r]?.[c] ?? null, bv: Raw = base.rows[u.r]?.[u.c] ?? null;
      if (tv !== bv && tv !== u.v) conflicts.push({ sheet: mine.name, cell: addrToA1(u.r, u.c), mine: u.v, theirs: tv, kind: 'both-changed' });
    }
    return [{ ...u, r, c }];
  });
  if (cells.length) out = setCells(out, cells);
  if (maps.rows || maps.cols) {
    // records keyed by place: compare base and mine where they are, then move the changes to theirs' places
    const moved = (b: Sheet) => ({
      styles: remapCells(b.styles, maps) ?? {}, notes: remapCells(b.notes, maps), links: remapCells(b.links, maps),
      rowHeights: remapLine(b.rowHeights, maps.rows) ?? {}, hiddenRows: remapLine(b.hiddenRows, maps.rows) ?? {},
      colWidths: remapLine(b.colWidths, maps.cols) ?? {}, hiddenCols: remapLine(b.hiddenCols, maps.cols) ?? {},
    });
    base = { ...base, ...moved(base) } as Sheet;
    mine = { ...mine, ...moved(mine) } as Sheet;
  }
  const styles = mergeRecord(base.styles, mine.styles, out.styles);
  const colWidths = mergeRecord(base.colWidths, mine.colWidths, out.colWidths);
  const rowHeights = mergeRecord(base.rowHeights, mine.rowHeights, out.rowHeights);
  const hiddenRows = mergeRecord(base.hiddenRows, mine.hiddenRows, out.hiddenRows);
  const hiddenCols = mergeRecord(base.hiddenCols, mine.hiddenCols, out.hiddenCols);
  const notes = mergeRecord(base.notes, mine.notes, out.notes);
  const links = mergeRecord(base.links, mine.links, out.links);
  out = { ...out, styles: styles ?? {}, colWidths: colWidths ?? {}, rowHeights: rowHeights ?? {}, hiddenRows: hiddenRows ?? {}, hiddenCols: hiddenCols ?? {}, notes, links };
  // everything else on the sheet (name, freeze, filter, charts...): this copy's version when it changed here
  const skip = new Set(['rows', 'styles', 'colWidths', 'rowHeights', 'hiddenRows', 'hiddenCols', 'notes', 'links', 'rowCount', 'colCount']);
  const patch: Record<string, unknown> = {};
  for (const k of Object.keys({ ...base, ...mine }) as (keyof Sheet)[]) {
    if (skip.has(k)) continue;
    if (!same(base[k], mine[k])) patch[k] = mine[k];
  }
  return { ...out, ...patch, rowCount: Math.max(out.rowCount, mine.rowCount), colCount: Math.max(out.colCount, mine.colCount) } as Sheet;
}

/**
 * Put this copy's changes since `base` on top of `theirs` (see the top of this file). Cells both
 * sides changed differently are listed in `conflicts` when it is given.
 */
export function mergeWorkbooks(base: Workbook, mine: Workbook, theirs: Workbook, conflicts?: MergeConflict[]): Workbook {
  if (base === mine) return { ...theirs, id: mine.id };
  // rows and columns this copy inserted or deleted: replay them on base and theirs first
  const maps = new Map<string, Maps>();
  for (const m of mine.sheets) {
    const b0 = base.sheets.find(s => s.id === m.id), t0 = theirs.sheets.find(s => s.id === m.id);
    if (!b0 || !t0 || b0.rows === m.rows) continue;
    for (const axis of ['row', 'col'] as const) {
      const b = base.sheets.find(s => s.id === m.id)!, t = theirs.sheets.find(s => s.id === m.id)!;
      const ops = structuralOps(b, m, axis);
      if (!ops.length) continue;
      const toTheirs = align(signatures(b, axis), signatures(t, axis));
      // bottom-up, so earlier positions stay put
      for (const op of ops.slice().reverse()) {
        base = insertOrDelete(base, m.id, axis, op.at, op.n);
        if (op.n > 0) { const at = theirsPos(toTheirs, op.at, lineCount(t, axis)); theirs = insertOrDelete(theirs, m.id, axis, at, op.n); }
        else {
          // a deleted run: delete the rows theirs still has, one run at a time from the bottom
          const keep: number[] = [];
          for (let i = op.at; i < op.at - op.n; i++) if (toTheirs[i] >= 0) keep.push(toTheirs[i]);
          for (const x of keep.reverse()) theirs = insertOrDelete(theirs, m.id, axis, x, -1);
        }
      }
    }
  }
  // what is left are theirs' own inserts and deletes: match base rows and columns to theirs'
  for (const m of mine.sheets) {
    const b = base.sheets.find(s => s.id === m.id), t = theirs.sheets.find(s => s.id === m.id);
    if (!b || !t || b === m || b.rows === t.rows) continue;
    const rows = align(signatures(b, 'row'), signatures(t, 'row'));
    const cols = align(signatures(b, 'col'), signatures(t, 'col'));
    const identity = (a: Int32Array, n: number) => a.length === n && a.every((v, i) => v === i);
    maps.set(m.id, { rows: identity(rows, lineCount(t, 'row')) ? null : rows, cols: identity(cols, lineCount(t, 'col')) ? null : cols });
  }
  const baseById = new Map(base.sheets.map(s => [s.id, s]));
  const theirsById = new Map(theirs.sheets.map(s => [s.id, s]));
  const sheets: Sheet[] = [];
  for (const t of theirs.sheets) {
    const b = baseById.get(t.id), m = mine.sheets.find(s => s.id === t.id);
    if (b && !m) continue;                 // deleted here
    sheets.push(b && m ? mergeSheet(b, m, t, maps.get(t.id), conflicts) : t);
  }
  // sheets added here go in where they are in this copy
  mine.sheets.forEach((m, i) => {
    if (theirsById.has(m.id) || baseById.has(m.id)) return;
    sheets.splice(Math.min(i, sheets.length), 0, m);
  });
  const out: Record<string, unknown> = { ...theirs, sheets };
  for (const k of Object.keys({ ...base, ...mine }) as (keyof Workbook)[]) {
    if (k === 'sheets' || k === 'id') continue;
    if (!same(base[k], mine[k])) out[k] = mine[k];
  }
  out.id = mine.id;
  return out as unknown as Workbook;
}

// ── matching rows and columns between two versions ──────────────────────

const lineCount = (s: Sheet, axis: 'row' | 'col') => (axis === 'row' ? s.rows.length : Math.max(0, ...s.rows.map(r => r?.length ?? 0)));

/**
 * A text per row (column) to match versions by. Formulas are written as if they sat in one fixed row
 * (column), so =B6*2 in row 6 and the same formula moved to row 7 (=B7*2) match.
 */
function signatures(s: Sheet, axis: 'row' | 'col'): string[] {
  const n = lineCount(s, axis);
  const norm = (v: Raw | undefined, i: number) => (isFormula(v) ? shiftFormula(v as string, axis === 'row' ? 100000 - i : 0, axis === 'col' ? 20000 - i : 0) : v ?? null);
  if (axis === 'row') return Array.from({ length: n }, (_, r) => JSON.stringify((s.rows[r] ?? []).map(v => norm(v, r))).replace(/(,null)+\]$/, ']'));
  const width = n, height = s.rows.length;
  return Array.from({ length: width }, (_, c) => { const col: unknown[] = []; for (let r = 0; r < height; r++) col.push(norm(s.rows[r]?.[c], c)); while (col.length && col[col.length - 1] === null) col.pop(); return JSON.stringify(col); });
}

/** For each line of `a`, the line of `b` it matches (-1: not in b). Unchanged runs match exactly; edited lines pair up in order. */
export function align(a: string[], b: string[]): Int32Array {
  const out = new Int32Array(a.length).fill(-1);
  let p = 0;
  while (p < a.length && p < b.length && a[p] === b[p]) { out[p] = p; p++; }
  let ea = a.length - 1, eb = b.length - 1;
  while (ea >= p && eb >= p && a[ea] === b[eb]) { out[ea] = eb; ea--; eb--; }
  const na = ea - p + 1, nb = eb - p + 1;
  if (na <= 0 || nb <= 0) return out;
  // the middle: longest common run of identical lines (small middles), then pair the gaps
  const pairs: [number, number][] = [];
  if (na * nb <= 4_000_000) {
    const w = nb + 1;
    const L = new Uint16Array((na + 1) * w);
    for (let i = na - 1; i >= 0; i--) for (let j = nb - 1; j >= 0; j--) L[i * w + j] = a[p + i] === b[p + j] ? L[(i + 1) * w + j + 1] + 1 : Math.max(L[(i + 1) * w + j], L[i * w + j + 1]);
    let i = 0, j = 0;
    while (i < na && j < nb) {
      if (a[p + i] === b[p + j]) { pairs.push([p + i, p + j]); i++; j++; }
      else if (L[(i + 1) * w + j] >= L[i * w + j + 1]) i++; else j++;
    }
  }
  pairs.push([ea + 1, eb + 1]);
  let pa = p, pb = p;
  for (const [ia, ib] of pairs) {
    pairGap(a, b, pa, ia, pb, ib, out);
    if (ia <= ea) out[ia] = ib;
    pa = ia + 1; pb = ib + 1;
  }
  return out;
}

/** Lines a[a1..a2) and b[b1..b2) that differ: pair them in order, the extra ones placed where they fit best. */
function pairGap(a: string[], b: string[], a1: number, a2: number, b1: number, b2: number, out: Int32Array) {
  const na = a2 - a1, nb = b2 - b1;
  if (na <= 0 || nb <= 0) return;
  if (na === nb) { for (let i = 0; i < na; i++) out[a1 + i] = b1 + i; return; }
  const short = Math.min(na, nb), extra = Math.abs(na - nb);
  // where the extra lines go: try each place and keep the one whose paired lines share the most cells
  const cellsOf = (t: string) => { try { return JSON.parse(t) as unknown[]; } catch { return []; } };
  const score = (x: string, y: string) => { if (x === y) return 1000; const p = cellsOf(x), q = cellsOf(y); let k = 0; for (let i = 0; i < Math.min(p.length, q.length); i++) if (JSON.stringify(p[i]) === JSON.stringify(q[i])) k++; return k; };
  // with no evidence either way the extra lines count as added (or removed) at the end of the gap
  let best = short, bestScore = -1;
  if (short <= 400) for (let at = short; at >= 0; at--) {
    let sc = 0;
    for (let i = 0; i < short; i++) { const j = i < at ? i : i + extra; sc += na > nb ? score(a[a1 + j], b[b1 + i]) : score(a[a1 + i], b[b1 + j]); }
    if (sc > bestScore) { bestScore = sc; best = at; }
  }
  for (let i = 0; i < short; i++) { const j = i < best ? i : i + extra; if (na > nb) out[a1 + j] = b1 + i; else out[a1 + i] = b1 + j; }
}

/** The inserts (n > 0, before `at`) and deletes (n < 0, from `at`) that turn base's lines into mine's, top to bottom, in base positions. */
function structuralOps(base: Sheet, mine: Sheet, axis: 'row' | 'col'): { at: number; n: number }[] {
  const a = signatures(base, axis), b = signatures(mine, axis);
  if (a.length === b.length && a.every((x, i) => x === b[i])) return [];
  const m = align(a, b);
  const ops: { at: number; n: number }[] = [];
  // deletes: base lines with no match (only when mine is shorter somewhere: trailing blank lines don't count)
  let i = 0;
  while (i < a.length) {
    if (m[i] >= 0) { i++; continue; }
    let j = i; while (j < a.length && m[j] < 0) j++;
    if (j < a.length || a.slice(i, j).some(x => x !== '[]')) ops.push({ at: i, n: -(j - i) });
    i = j;
  }
  // inserts: mine lines no base line maps to, placed before the next base line that maps after them
  const used = new Uint8Array(b.length);
  for (const x of m) if (x >= 0) used[x] = 1;
  let k = 0;
  while (k < b.length) {
    if (used[k]) { k++; continue; }
    let e = k; while (e < b.length && !used[e]) e++;
    let at = a.length;
    for (let x = 0; x < a.length; x++) if (m[x] >= e) { at = x; break; }
    // lines added after the end of base are typing into new rows (columns), not an insert: their
    // cells merge one by one, so the other person's values in the same new lines stay where they are
    if (at < a.length && (e < b.length || b.slice(k, e).some(x => x !== '[]'))) ops.push({ at, n: e - k });
    k = e;
  }
  // at one place the insert comes first, so replaying bottom-up deletes the old lines before inserting the new
  return ops.sort((p, q) => p.at - q.at || q.n - p.n);
}

/** Where a base position lands in theirs (before the first matched line at or after it). */
function theirsPos(map: Int32Array, at: number, theirsLen: number): number {
  for (let x = at; x < map.length; x++) if (map[x] >= 0) return map[x];
  for (let x = Math.min(at, map.length) - 1; x >= 0; x--) if (map[x] >= 0) return map[x] + 1;
  return Math.min(at, theirsLen);
}
