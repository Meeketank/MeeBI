// Power Query style queries: a source (a table, a file, a folder, a web API, a
// database or a big file) followed by a list of applied steps. Every step is a
// plain object, so a query is saved with the workbook and replayed the same way
// each time the user clicks Refresh. Steps are pure functions over a Frame.

import type { Raw, Agg } from './types';
import { Acc } from './model';
import { parseInput, compareValues, serialToParts, dateToSerial } from './values';
import { naturalCompare } from './understand';
import { runProgram, type Piece } from './flashfill';

/** Most rows a merge step makes (a sheet holds 1,048,576; this leaves room for the steps after it). */
export const MERGE_ROW_LIMIT = 5_000_000;

export interface Frame {
  headers: string[];
  rows: Raw[][];
  /** number format per column (dates, percentages), when known */
  formats?: (string | undefined)[];
  /** set when the source gave only part of its rows (a page limit, a row cap, an API error): what is missing and why */
  partial?: string;
}

export type FilterOp = 'eq' | 'ne' | 'gt' | 'ge' | 'lt' | 'le' | 'contains' | 'notContains' | 'startsWith' | 'endsWith' | 'blank' | 'notBlank';
export type ColType = 'number' | 'text' | 'date' | 'boolean';
export type TextOp = 'trim' | 'clean' | 'upper' | 'lower' | 'proper';
export type JoinKind = 'left' | 'inner' | 'right' | 'full' | 'anti';
export type ExtractMode = 'first' | 'last' | 'range' | 'before' | 'after' | 'between' | 'length' | 'digits';
export type NumberOp = 'round' | 'roundUp' | 'roundDown' | 'abs' | 'multiply' | 'divide' | 'add' | 'subtract';
export type DatePart = 'year' | 'quarter' | 'month' | 'monthName' | 'day' | 'dayOfWeek' | 'dayName' | 'weekOfYear' | 'startOfMonth' | 'endOfMonth' | 'dateOnly';

/** Settings every step can carry: a step that is switched off stays in the list but does not run. */
export interface StepMeta { off?: boolean }

export type QueryStep = StepMeta & (
  | { kind: 'keepColumns'; columns: string[] }
  | { kind: 'removeColumns'; columns: string[] }
  | { kind: 'renameColumn'; from: string; to: string }
  | { kind: 'changeType'; column: string; to: ColType }
  | { kind: 'filterRows'; column: string; op: FilterOp; value?: string }
  | { kind: 'sort'; column: string; dir: 'asc' | 'desc' }
  | { kind: 'keepTop'; n: number }
  | { kind: 'removeTop'; n: number }
  | { kind: 'promoteHeaders' }
  | { kind: 'removeDuplicates'; columns?: string[] }
  | { kind: 'removeBlankRows' }
  | { kind: 'fillDown'; columns: string[] }
  | { kind: 'fillUp'; columns: string[] }
  | { kind: 'replaceValues'; column: string; find: string; replace: string; wholeCell?: boolean }
  | { kind: 'textOp'; column: string; op: TextOp }
  | { kind: 'splitColumn'; column: string; by: 'delimiter' | 'length'; delimiter?: string; at?: 'each' | 'first' | 'last'; length?: number; into?: 'columns' | 'rows' }
  | { kind: 'mergeColumns'; columns: string[]; separator: string; name: string }
  | { kind: 'unpivot'; columns: string[]; attribute?: string; value?: string }
  | { kind: 'unpivotOthers'; keep: string[]; attribute?: string; value?: string }
  | { kind: 'pivot'; column: string; values: string; agg: Agg }
  | { kind: 'groupBy'; keys: string[]; aggs: { column: string; agg: Agg; as?: string }[] }
  | { kind: 'merge'; table: string; leftKey: string; rightKey: string; join: JoinKind; columns: string[] }
  | { kind: 'append'; tables: string[] }
  | { kind: 'addIndex'; name: string; start: number }
  | { kind: 'addConditional'; name: string; column: string; op: FilterOp; value?: string; then: string; else: string }
  | { kind: 'addCustom'; name: string; expression: string }
  /** Power Query's Column from Examples: a text pattern learned from outputs typed for a few rows */
  | { kind: 'fromExamples'; name: string; columns: string[]; pieces: Piece[]; examples: { sources: string[]; output: string }[] }
  // data cleaning
  | { kind: 'changeTypes'; columns: { column: string; to: ColType }[] }
  | { kind: 'cleanText'; columns: string[] }
  | { kind: 'replaceBlanks'; columns: string[]; value: string }
  | { kind: 'removeEmptyColumns' }
  | { kind: 'removeErrors'; columns?: string[] }
  | { kind: 'keepDuplicates'; columns?: string[] }
  | { kind: 'extractText'; column: string; mode: ExtractMode; n?: number; start?: number; delimiter?: string; end?: string; name?: string }
  | { kind: 'numberOp'; column: string; op: NumberOp; value?: number }
  | { kind: 'datePart'; column: string; part: DatePart; name?: string }
  | { kind: 'duplicateColumn'; column: string; name?: string }
  | { kind: 'reorderColumns'; columns: string[] }
  | { kind: 'keepBottom'; n: number }
  | { kind: 'removeBottom'; n: number }
  | { kind: 'keepRange'; start: number; n: number }
  | { kind: 'reverseRows' }
  | { kind: 'transpose' });

/** Other tables a merge or append step can read, by name. */
export interface StepContext { table(name: string): Frame | null }

const lc = (s: string) => s.trim().toLowerCase();

export function colIndex(f: Frame, name: string): number {
  const n = lc(name);
  return f.headers.findIndex(h => lc(h) === n);
}

function need(f: Frame, name: string): number {
  const i = colIndex(f, name);
  if (i < 0) throw new Error(`Column "${name}" is not in the data. A step before this one may have removed or renamed it.`);
  return i;
}

/** A header that does not clash with existing ones: Name, Name.1, Name.2 … */
export function uniqueName(headers: string[], want: string): string {
  const taken = new Set(headers.map(lc));
  if (!taken.has(lc(want))) return want;
  for (let i = 1; ; i++) if (!taken.has(lc(`${want}.${i}`))) return `${want}.${i}`;
}

const isBlank = (v: Raw) => v === null || v === '' || (typeof v === 'string' && v.trim() === '');
const text = (v: Raw) => (v === null ? '' : String(v));

function coerceLike(sample: Raw, s: string): Raw {
  if (typeof sample === 'number') { const p = parseInput(s); return typeof p.value === 'number' ? p.value : s; }
  if (typeof sample === 'boolean') return /^true$/i.test(s.trim());
  return s;
}

export function matches(v: Raw, op: FilterOp, value = ''): boolean {
  switch (op) {
    case 'blank': return isBlank(v);
    case 'notBlank': return !isBlank(v);
    case 'contains': return text(v).toLowerCase().includes(value.toLowerCase());
    case 'notContains': return !text(v).toLowerCase().includes(value.toLowerCase());
    case 'startsWith': return text(v).toLowerCase().startsWith(value.toLowerCase());
    case 'endsWith': return text(v).toLowerCase().endsWith(value.toLowerCase());
  }
  const target = coerceLike(v, value);
  const c = typeof v === 'string' && typeof target === 'string' ? naturalCompare(v.toLowerCase(), target.toLowerCase()) : compareValues(v, target);
  switch (op) {
    case 'eq': return typeof v === 'string' ? v.trim().toLowerCase() === value.trim().toLowerCase() : c === 0;
    case 'ne': return typeof v === 'string' ? v.trim().toLowerCase() !== value.trim().toLowerCase() : c !== 0;
    case 'gt': return !isBlank(v) && c > 0;
    case 'ge': return !isBlank(v) && c >= 0;
    case 'lt': return !isBlank(v) && c < 0;
    case 'le': return !isBlank(v) && c <= 0;
  }
  return true;
}

function convert(v: Raw, to: ColType, order: 'dmy' | 'mdy'): Raw {
  if (v === null || v === '') return null;
  switch (to) {
    case 'text': return String(v);
    case 'boolean': return typeof v === 'boolean' ? v : typeof v === 'number' ? v !== 0 : /^(true|yes|y|1)$/i.test(String(v).trim()) ? true : /^(false|no|n|0)$/i.test(String(v).trim()) ? false : null;
    case 'number': {
      if (typeof v === 'number') return v;
      if (typeof v === 'boolean') return v ? 1 : 0;
      const p = parseInput(String(v), order);
      return typeof p.value === 'number' ? p.value : null;
    }
    case 'date': {
      if (typeof v === 'number') return v;
      const p = parseInput(String(v), order);
      return typeof p.value === 'number' ? p.value : null;
    }
  }
}

function properCase(s: string) { return s.toLowerCase().replace(/(^|[^a-zÀ-ɏ])([a-zÀ-ɏ])/g, (_m, a, b) => a + b.toUpperCase()); }

function aggLabel(agg: Agg, column: string) {
  const name = { sum: 'Sum', avg: 'Average', count: 'Count', countDistinct: 'Distinct count', min: 'Min', max: 'Max', median: 'Median', stdev: 'Standard deviation', var: 'Variance', first: 'First', last: 'Last', none: '' }[agg];
  return `${name} of ${column}`;
}

const withFormats = (f: Frame, formats: (string | undefined)[] | undefined): Frame => (formats ? { ...f, formats } : f);

/** Apply one step. Throws an Error with a plain-English message when the step can't run. */
export function applyStep(f: Frame, s: QueryStep, ctx: StepContext = { table: () => null }, order: 'dmy' | 'mdy' = 'dmy'): Frame {
  const fm = f.formats;
  switch (s.kind) {
    case 'keepColumns': case 'removeColumns': {
      const set = new Set(s.columns.map(c => need(f, c)));
      const idx = f.headers.map((_, i) => i).filter(i => (s.kind === 'keepColumns' ? set.has(i) : !set.has(i)));
      const keepOrder = s.kind === 'keepColumns' ? s.columns.map(c => colIndex(f, c)) : idx;
      return withFormats({ headers: keepOrder.map(i => f.headers[i]), rows: f.rows.map(r => keepOrder.map(i => r[i] ?? null)) }, fm && keepOrder.map(i => fm[i]));
    }
    case 'renameColumn': {
      const i = need(f, s.from);
      const to = s.to.trim();
      if (!to) throw new Error('The new column name is empty.');
      if (f.headers.some((h, j) => j !== i && lc(h) === lc(to))) throw new Error(`There is already a column called "${to}".`);
      return { ...f, headers: f.headers.map((h, j) => (j === i ? to : h)) };
    }
    case 'changeType': {
      const i = need(f, s.column);
      const formats = [...(fm ?? f.headers.map(() => undefined))];
      formats[i] = s.to === 'date' ? 'dd-mm-yyyy' : s.to === 'text' ? '@' : formats[i] === 'dd-mm-yyyy' || formats[i] === '@' ? undefined : formats[i];
      return { headers: f.headers, rows: f.rows.map(r => r.map((v, j) => (j === i ? convert(v, s.to, order) : v))), formats };
    }
    case 'filterRows': {
      const i = need(f, s.column);
      return { ...f, rows: f.rows.filter(r => matches(r[i] ?? null, s.op, s.value)) };
    }
    case 'sort': {
      const i = need(f, s.column);
      const dir = s.dir === 'desc' ? -1 : 1;
      const rows = f.rows.map((r, k) => ({ r, k }));
      rows.sort((a, b) => {
        const x = a.r[i] ?? null, y = b.r[i] ?? null;
        if (isBlank(x) !== isBlank(y)) return isBlank(x) ? 1 : -1;     // blanks last either way
        const c = typeof x === 'string' && typeof y === 'string' ? naturalCompare(x, y) : compareValues(x, y);
        return c * dir || a.k - b.k;
      });
      return { ...f, rows: rows.map(x => x.r) };
    }
    case 'keepTop': return { ...f, rows: f.rows.slice(0, Math.max(0, s.n)) };
    case 'removeTop': return { ...f, rows: f.rows.slice(Math.max(0, s.n)) };
    case 'promoteHeaders': {
      if (!f.rows.length) throw new Error('There is no row to use as headers.');
      const headers: string[] = [];
      f.rows[0].forEach((v, i) => headers.push(uniqueName(headers, text(v).trim() || `Column${i + 1}`)));
      return { headers, rows: f.rows.slice(1) };
    }
    case 'removeDuplicates': {
      const idx = s.columns?.length ? s.columns.map(c => need(f, c)) : f.headers.map((_, i) => i);
      const seen = new Set<string>();
      return { ...f, rows: f.rows.filter(r => { const k = JSON.stringify(idx.map(i => { const v = r[i] ?? null; return typeof v === 'string' ? v.trim().toLowerCase() : v; })); if (seen.has(k)) return false; seen.add(k); return true; }) };
    }
    case 'removeBlankRows': return { ...f, rows: f.rows.filter(r => r.some(v => !isBlank(v))) };
    case 'fillDown': case 'fillUp': {
      const idx = s.columns.map(c => need(f, c));
      const rows = f.rows.map(r => r.slice());
      for (const i of idx) {
        let last: Raw = null;
        const seq = s.kind === 'fillDown' ? rows : [...rows].reverse();
        for (const r of seq) { if (isBlank(r[i] ?? null)) r[i] = last; else last = r[i]; }
      }
      return { ...f, rows };
    }
    case 'replaceValues': {
      const i = need(f, s.column);
      return {
        ...f, rows: f.rows.map(r => {
          const v = r[i] ?? null;
          let nv: Raw = v;
          if (s.wholeCell) { if (lc(text(v)) === lc(s.find)) nv = coerceLike(v, s.replace); }
          else if (s.find !== '' && text(v).includes(s.find)) nv = typeof v === 'string' ? v.split(s.find).join(s.replace) : coerceLike(v, text(v).split(s.find).join(s.replace));
          if (nv === v) return r;
          const out = r.slice(); out[i] = nv; return out;
        }),
      };
    }
    case 'textOp': {
      const i = need(f, s.column);
      const fn = (x: string) => s.op === 'trim' ? x.trim().replace(/\s+/g, ' ') : s.op === 'clean' ? x.replace(/[\x00-\x1f ]/g, ' ').replace(/\s+/g, ' ').trim() : s.op === 'upper' ? x.toUpperCase() : s.op === 'lower' ? x.toLowerCase() : properCase(x);
      return { ...f, rows: f.rows.map(r => (typeof r[i] === 'string' ? r.map((v, j) => (j === i ? fn(v as string) : v)) : r)) };
    }
    case 'splitColumn': {
      const i = need(f, s.column);
      const parts = f.rows.map(r => {
        const v = text(r[i] ?? null);
        if (s.by === 'length') { const n = Math.max(1, s.length ?? 1); const out: string[] = []; for (let k = 0; k < v.length; k += n) out.push(v.slice(k, k + n)); return out.length ? out : ['']; }
        const d = s.delimiter ?? ',';
        if (!d) return [v];
        if (s.at === 'first') { const k = v.indexOf(d); return k < 0 ? [v] : [v.slice(0, k), v.slice(k + d.length)]; }
        if (s.at === 'last') { const k = v.lastIndexOf(d); return k < 0 ? [v] : [v.slice(0, k), v.slice(k + d.length)]; }
        return v.split(d);
      });
      const cell = (p: string): Raw => { const t = p.trim(); const n = parseInput(t, order); return typeof n.value === 'number' && !/^0\d/.test(t) ? n.value : t === '' ? null : t; };
      if (s.into === 'rows') {
        const rows: Raw[][] = [];
        f.rows.forEach((r, ri) => { for (const p of parts[ri]) { const out = r.slice(); out[i] = cell(p); rows.push(out); } });
        return { ...f, rows };
      }
      const width = Math.min(200, Math.max(1, ...parts.map(p => p.length)));
      const headers = [...f.headers];
      const names: string[] = [];
      for (let k = 0; k < width; k++) { const n = uniqueName([...headers, ...names].filter((_, j) => j !== i), `${f.headers[i]}.${k + 1}`); names.push(n); }
      headers.splice(i, 1, ...names);
      const rows = f.rows.map((r, ri) => { const out = r.slice(); out.splice(i, 1, ...Array.from({ length: width }, (_, k) => { const p = parts[ri][k]; return p === undefined ? null : cell(p); })); return out; });
      const formats = fm ? (() => { const x = [...fm]; x.splice(i, 1, ...names.map(() => undefined)); return x; })() : undefined;
      return withFormats({ headers, rows }, formats);
    }
    case 'mergeColumns': {
      const idx = s.columns.map(c => need(f, c));
      if (!idx.length) throw new Error('Pick the columns to merge.');
      const name = uniqueName(f.headers.filter((_, j) => !idx.includes(j)), s.name.trim() || 'Merged');
      const first = Math.min(...idx);
      const keep = f.headers.map((_, j) => j).filter(j => !idx.includes(j));
      const insertAt = keep.filter(j => j < first).length;
      const headers = keep.map(j => f.headers[j]); headers.splice(insertAt, 0, name);
      const rows = f.rows.map(r => { const out = keep.map(j => r[j] ?? null); out.splice(insertAt, 0, idx.map(j => text(r[j] ?? null)).filter(x => x !== '').join(s.separator)); return out; });
      const formats = fm ? (() => { const x = keep.map(j => fm[j]); x.splice(insertAt, 0, undefined); return x; })() : undefined;
      return withFormats({ headers, rows }, formats);
    }
    case 'unpivot': case 'unpivotOthers': {
      const pick = s.kind === 'unpivot' ? new Set(s.columns.map(c => need(f, c))) : new Set(f.headers.map((_, i) => i).filter(i => !s.keep.map(c => need(f, c)).includes(i)));
      if (!pick.size) throw new Error('Pick at least one column to unpivot.');
      const keep = f.headers.map((_, i) => i).filter(i => !pick.has(i));
      const attr = uniqueName(keep.map(i => f.headers[i]), s.attribute || 'Attribute');
      const val = uniqueName([...keep.map(i => f.headers[i]), attr], s.value || 'Value');
      const rows: Raw[][] = [];
      for (const r of f.rows) for (const i of pick) { const v = r[i] ?? null; if (isBlank(v)) continue; rows.push([...keep.map(k => r[k] ?? null), f.headers[i], v]); }
      const pickFmts = [...pick].map(i => fm?.[i]);
      const valFmt = pickFmts.every(x => x === pickFmts[0]) ? pickFmts[0] : undefined;
      return withFormats({ headers: [...keep.map(i => f.headers[i]), attr, val], rows }, fm && [...keep.map(i => fm[i]), undefined, valFmt]);
    }
    case 'pivot': {
      const ci = need(f, s.column), vi = need(f, s.values);
      const keep = f.headers.map((_, i) => i).filter(i => i !== ci && i !== vi);
      const colKeys: string[] = [];
      const colSeen = new Set<string>();
      const groups = new Map<string, { keys: Raw[]; accs: Map<string, Acc> }>();
      for (const r of f.rows) {
        const ck = text(r[ci] ?? null) || '(blank)';
        if (!colSeen.has(ck)) { colSeen.add(ck); colKeys.push(ck); }
        const keys = keep.map(i => r[i] ?? null);
        const gk = JSON.stringify(keys);
        let g = groups.get(gk);
        if (!g) { g = { keys, accs: new Map() }; groups.set(gk, g); }
        let a = g.accs.get(ck);
        if (!a) { a = new Acc(s.agg === 'none' ? 'first' : s.agg); g.accs.set(ck, a); }
        a.add(r[vi] ?? null);
      }
      if (colKeys.length > 500) throw new Error(`"${s.column}" has ${colKeys.length} different values. Pivot works with up to 500 new columns.`);
      const names: string[] = [];
      for (const k of colKeys) names.push(uniqueName([...keep.map(i => f.headers[i]), ...names], k));
      return {
        headers: [...keep.map(i => f.headers[i]), ...names],
        rows: [...groups.values()].map(g => [...g.keys, ...colKeys.map(k => { const a = g.accs.get(k); if (!a) return null; const res = s.agg === 'none' || s.agg === 'first' ? (a.first as Raw) : a.result(); return res; })]),
        formats: fm && [...keep.map(i => fm[i]), ...colKeys.map(() => (s.agg === 'count' || s.agg === 'countDistinct' ? undefined : fm[vi]))],
      };
    }
    case 'groupBy': {
      const ki = s.keys.map(k => need(f, k));
      const ai = s.aggs.map(a => need(f, a.column));
      if (!ki.length && !ai.length) throw new Error('Pick a column to group by or a value to summarize.');
      const groups = new Map<string, { keys: Raw[]; accs: Acc[] }>();
      for (const r of f.rows) {
        const keys = ki.map(i => r[i] ?? null);
        const gk = JSON.stringify(keys.map(v => (typeof v === 'string' ? v.trim().toLowerCase() : v)));
        let g = groups.get(gk);
        if (!g) { g = { keys, accs: s.aggs.map(a => new Acc(a.agg)) }; groups.set(gk, g); }
        ai.forEach((i, j) => g!.accs[j].add(r[i] ?? null));
      }
      const headers: string[] = ki.map(i => f.headers[i]);
      for (const a of s.aggs) headers.push(uniqueName(headers, a.as?.trim() || aggLabel(a.agg, a.column)));
      return {
        headers,
        rows: [...groups.values()].map(g => [...g.keys, ...g.accs.map((a, j) => (s.aggs[j].agg === 'first' ? (a.first as Raw) : a.result()))]),
        formats: fm && [...ki.map(i => fm[i]), ...s.aggs.map((a, j) => (a.agg === 'count' || a.agg === 'countDistinct' ? undefined : fm[ai[j]]))],
      };
    }
    case 'merge': {
      const other = ctx.table(s.table);
      if (!other) throw new Error(`Table "${s.table}" was not found.`);
      const li = need(f, s.leftKey), ri = need(other, s.rightKey);
      const rc = s.columns.map(c => need(other, c));
      const key = (v: Raw) => (v === null ? '\u0000' : typeof v === 'string' ? v.trim().toLowerCase() : String(v));
      const index = new Map<string, number[]>();
      other.rows.forEach((r, k) => { const kk = key(r[ri] ?? null); const l = index.get(kk); if (l) l.push(k); else index.set(kk, [k]); });
      const names: string[] = [];
      for (const c of rc) names.push(uniqueName([...f.headers, ...names], other.headers[c]));
      const headers = s.join === 'anti' ? f.headers : [...f.headers, ...names];
      // count the rows the merge makes before making them: a key repeated 10,000 times on both
      // sides makes 100 million rows, which would run the page out of memory
      if (s.join !== 'anti') {
        let out = 0;
        for (const r of f.rows) { const lk = key(r[li] ?? null); const n = lk === '\u0000' || lk === '' ? 0 : index.get(lk)?.length ?? 0; out += n || (s.join === 'left' || s.join === 'full' ? 1 : 0); }
        if (out > MERGE_ROW_LIMIT) throw new Error(`Merging with ${s.table} on ${s.leftKey} would make ${out.toLocaleString()} rows (keys repeat on both sides), more than the ${MERGE_ROW_LIMIT.toLocaleString()} a merge can make here. Remove the repeats on one side (Remove duplicates or Group by) so each key appears once.`);
      }
      const rows: Raw[][] = [];
      const used = new Set<number>();
      const blankLeft = () => f.headers.map(() => null as Raw);
      for (const r of f.rows) {
        // a blank key matches nothing: blank rows on both sides would otherwise pair up and multiply
        const lk = key(r[li] ?? null);
        const hits = lk === '\u0000' || lk === '' ? undefined : index.get(lk);
        if (s.join === 'anti') { if (!hits) rows.push(r); continue; }
        if (!hits) { if (s.join === 'left' || s.join === 'full') rows.push([...r, ...rc.map(() => null)]); continue; }
        for (const h of hits) { used.add(h); rows.push([...r, ...rc.map(c => other.rows[h][c] ?? null)]); }
      }
      if (s.join === 'right' || s.join === 'full') other.rows.forEach((r, k) => { if (used.has(k)) return; const left = blankLeft(); left[li] = r[ri] ?? null; rows.push([...left, ...rc.map(c => r[c] ?? null)]); });
      return withFormats({ headers, rows }, (fm || other.formats) && (s.join === 'anti' ? fm : [...(fm ?? f.headers.map(() => undefined)), ...rc.map(c => other.formats?.[c])]));
    }
    case 'append': {
      const sets = [f, ...s.tables.map(t => { const x = ctx.table(t); if (!x) throw new Error(`Table "${t}" was not found.`); return x; })];
      const headers = [...f.headers];
      for (const x of sets) for (const h of x.headers) if (colIndex({ headers, rows: [] }, h) < 0) headers.push(h);
      const rows: Raw[][] = [];
      for (const x of sets) { const map = headers.map(h => colIndex(x, h)); for (const r of x.rows) rows.push(map.map(i => (i < 0 ? null : r[i] ?? null))); }
      return withFormats({ headers, rows }, fm && headers.map((_, i) => fm[i]));
    }
    case 'addIndex': {
      const name = uniqueName(f.headers, s.name.trim() || 'Index');
      return withFormats({ headers: [...f.headers, name], rows: f.rows.map((r, k) => [...r, s.start + k]) }, fm && [...fm, undefined]);
    }
    case 'addConditional': {
      const i = need(f, s.column);
      const name = uniqueName(f.headers, s.name.trim() || 'Custom');
      const out = (x: string): Raw => { const p = parseInput(x, order); return typeof p.value === 'number' ? p.value : x === '' ? null : x; };
      return withFormats({ headers: [...f.headers, name], rows: f.rows.map(r => [...r, matches(r[i] ?? null, s.op, s.value) ? out(s.then) : out(s.else)]) }, fm && [...fm, undefined]);
    }
    case 'fromExamples': {
      const name = uniqueName(f.headers, s.name.trim() || 'Custom');
      const at = s.columns.map(c => f.headers.indexOf(c));
      if (at.some(i => i < 0)) throw new Error(`Column ${s.columns[at.findIndex(i => i < 0)]} not found`);
      return withFormats({ headers: [...f.headers, name], rows: f.rows.map(r => [...r, runProgram(s.pieces, at.map(i => (r[i] === null || r[i] === undefined ? '' : String(r[i]))))]) }, fm && [...fm, undefined]);
    }
    case 'addCustom': {
      const name = uniqueName(f.headers, s.name.trim() || 'Custom');
      const ev = compileExpression(s.expression, f.headers);
      return withFormats({ headers: [...f.headers, name], rows: f.rows.map(r => [...r, ev(r)]) }, fm && [...fm, undefined]);
    }
    default: return applyCleaningStep(f, s, order);
  }
}

// ── Data cleaning steps ───────────────────────────────────────────────────

const ERROR_TEXT = /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)$/;
/** A spreadsheet error carried as its code (#N/A, #VALUE! …). */
export const isErrorValue = (v: Raw): boolean => typeof v === 'string' && ERROR_TEXT.test(v);
export { isBlank as isBlankValue };

const HIDDEN = /[\u0000-\u001f\u007f-\u009f\u00a0\u200b-\u200d\u2060\ufeff]/g;
/** Trim, turn hidden characters and non-breaking spaces into spaces, and squeeze repeated spaces. */
export const cleanString = (x: string) => x.replace(HIDDEN, ' ').replace(/\s+/g, ' ').trim();

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
export const DATE_PART_LABEL: Record<DatePart, string> = {
  year: 'Year', quarter: 'Quarter', month: 'Month', monthName: 'Month Name', day: 'Day', dayOfWeek: 'Day of Week', dayName: 'Day Name',
  weekOfYear: 'Week of Year', startOfMonth: 'Start of Month', endOfMonth: 'End of Month', dateOnly: 'Date',
};
export const NUMBER_OP_LABEL: Record<NumberOp, string> = { round: 'Round', roundUp: 'Round up', roundDown: 'Round down', abs: 'Absolute value', multiply: 'Multiply by', divide: 'Divide by', add: 'Add', subtract: 'Subtract' };
export const EXTRACT_LABEL: Record<ExtractMode, string> = { first: 'First characters', last: 'Last characters', range: 'Characters from a position', before: 'Text before a delimiter', after: 'Text after a delimiter', between: 'Text between two delimiters', length: 'Length of the text', digits: 'Digits only' };

function roundTo(x: number, d: number, mode: 'round' | 'roundUp' | 'roundDown'): number {
  const f = 10 ** Math.max(-10, Math.min(10, Math.trunc(d)));
  const y = Number((x * f).toPrecision(15));
  const r = mode === 'roundUp' ? Math.ceil(y) : mode === 'roundDown' ? Math.floor(y) : Math.sign(y) * Math.round(Math.abs(y));
  return r / f || 0;
}

/** Drop floating-point noise (0.1 * 3 = 0.30000000000000004) the way a spreadsheet shows it. */
const tidy = (x: number) => (isFinite(x) ? Number(x.toPrecision(15)) : x);

function asNumber(v: Raw, order: 'dmy' | 'mdy'): number | null {
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean' || v === null || v === '') return null;
  const p = parseInput(String(v).trim(), order);
  return typeof p.value === 'number' ? p.value : null;
}

function datePartOf(serial: number, part: DatePart): Raw {
  const p = serialToParts(serial);
  switch (part) {
    case 'year': return p.y;
    case 'quarter': return Math.ceil(p.m / 3);
    case 'month': return p.m;
    case 'monthName': return MONTHS[p.m - 1];
    case 'day': return p.d;
    case 'dayOfWeek': return p.dow === 0 ? 7 : p.dow;
    case 'dayName': return DAYS[p.dow];
    case 'weekOfYear': {
      const jan1 = dateToSerial(p.y, 1, 1);
      const jan1Dow = serialToParts(jan1).dow;
      return Math.floor((Math.floor(serial) - jan1 + jan1Dow) / 7) + 1;
    }
    case 'startOfMonth': return dateToSerial(p.y, p.m, 1);
    case 'endOfMonth': return dateToSerial(p.y, p.m + 1, 0);
    case 'dateOnly': return Math.floor(serial);
  }
}

function extract(v: Raw, s: Extract<QueryStep, { kind: 'extractText' }>): Raw {
  if (v === null) return null;
  const t = text(v);
  let out: string;
  const n = Math.max(0, Math.floor(s.n ?? 1));
  const d = s.delimiter ?? '';
  switch (s.mode) {
    case 'first': out = t.slice(0, n); break;
    case 'last': out = n ? t.slice(-n) : ''; break;
    case 'range': { const at = Math.max(1, Math.floor(s.start ?? 1)) - 1; out = t.slice(at, at + n); break; }
    case 'before': { const k = d ? t.indexOf(d) : -1; out = k < 0 ? '' : t.slice(0, k); break; }
    case 'after': { const k = d ? t.indexOf(d) : -1; out = k < 0 ? '' : t.slice(k + d.length); break; }
    case 'between': {
      const k = d ? t.indexOf(d) : -1;
      if (k < 0) { out = ''; break; }
      const rest = t.slice(k + d.length);
      const e = s.end ? rest.indexOf(s.end) : -1;
      out = e < 0 ? (s.end ? '' : rest) : rest.slice(0, e);
      break;
    }
    case 'length': return t.length;
    case 'digits': out = t.replace(/\D+/g, ''); break;
  }
  return out === '' ? null : out;
}

function mapColumn(f: Frame, i: number, fn: (v: Raw) => Raw): Frame {
  return { ...f, rows: f.rows.map(r => { const v = r[i] ?? null; const nv = fn(v); if (nv === v) return r; const out = r.slice(); out[i] = nv; return out; }) };
}

function addColumn(f: Frame, name: string, values: (r: Raw[]) => Raw, format?: string): Frame {
  const n = uniqueName(f.headers, name);
  return withFormats({ headers: [...f.headers, n], rows: f.rows.map(r => [...r, values(r)]) }, (f.formats || format) ? [...(f.formats ?? f.headers.map(() => undefined)), format] : undefined);
}

function dupKey(r: Raw[], idx: number[]) { return JSON.stringify(idx.map(i => { const v = r[i] ?? null; return typeof v === 'string' ? v.trim().toLowerCase() : v; })); }

function applyCleaningStep(f: Frame, s: QueryStep, order: 'dmy' | 'mdy'): Frame {
  const fm = f.formats;
  switch (s.kind) {
    case 'changeTypes': {
      let cur = f;
      for (const c of s.columns) cur = applyStep(cur, { kind: 'changeType', column: c.column, to: c.to }, undefined, order);
      return cur;
    }
    case 'cleanText': {
      let cur = f;
      for (const c of s.columns) { const i = need(cur, c); cur = mapColumn(cur, i, v => { if (typeof v !== 'string') return v; const x = cleanString(v); return x === '' ? null : x === v ? v : x; }); }
      return cur;
    }
    case 'replaceBlanks': {
      const p = parseInput(s.value.trim(), order);
      const val: Raw = s.value.trim() !== '' && typeof p.value === 'number' ? p.value : s.value;
      let cur = f;
      for (const c of s.columns) { const i = need(cur, c); cur = mapColumn(cur, i, v => (isBlank(v) ? val : v)); }
      return cur;
    }
    case 'removeEmptyColumns': {
      const keep = f.headers.map((_, i) => i).filter(i => f.rows.some(r => !isBlank(r[i] ?? null)));
      if (!keep.length) throw new Error('Every column is empty, so removing empty columns would leave nothing.');
      return withFormats({ headers: keep.map(i => f.headers[i]), rows: f.rows.map(r => keep.map(i => r[i] ?? null)) }, fm && keep.map(i => fm[i]));
    }
    case 'removeErrors': {
      const idx = s.columns?.length ? s.columns.map(c => need(f, c)) : f.headers.map((_, i) => i);
      return { ...f, rows: f.rows.filter(r => !idx.some(i => isErrorValue(r[i] ?? null))) };
    }
    case 'keepDuplicates': {
      const idx = s.columns?.length ? s.columns.map(c => need(f, c)) : f.headers.map((_, i) => i);
      const counts = new Map<string, number>();
      const keys = f.rows.map(r => { const k = dupKey(r, idx); counts.set(k, (counts.get(k) ?? 0) + 1); return k; });
      return { ...f, rows: f.rows.filter((_, k) => (counts.get(keys[k]) ?? 0) > 1) };
    }
    case 'extractText': {
      const i = need(f, s.column);
      if (s.name?.trim()) return addColumn(f, s.name.trim(), r => extract(r[i] ?? null, s));
      const out = mapColumn(f, i, v => extract(v, s));
      return fm ? { ...out, formats: fm.map((x, j) => (j === i ? undefined : x)) } : out;
    }
    case 'numberOp': {
      const i = need(f, s.column);
      const k = s.value ?? 0;
      if (s.op === 'divide' && k === 0) throw new Error('Dividing by zero gives no answer. Pick another number.');
      return mapColumn(f, i, v => {
        const x = asNumber(v, order);
        if (x === null) return v;
        switch (s.op) {
          case 'round': case 'roundUp': case 'roundDown': return roundTo(x, k, s.op);
          case 'abs': return Math.abs(x);
          case 'multiply': return tidy(x * k);
          case 'divide': return tidy(x / k);
          case 'add': return tidy(x + k);
          case 'subtract': return tidy(x - k);
        }
      });
    }
    case 'datePart': {
      const i = need(f, s.column);
      const isDate = s.part === 'startOfMonth' || s.part === 'endOfMonth' || s.part === 'dateOnly';
      return addColumn(f, s.name?.trim() || DATE_PART_LABEL[s.part], r => { const x = asNumber(r[i] ?? null, order); return x === null ? null : datePartOf(x, s.part); }, isDate ? 'dd-mm-yyyy' : undefined);
    }
    case 'duplicateColumn': {
      const i = need(f, s.column);
      return addColumn(f, s.name?.trim() || `${f.headers[i]} - Copy`, r => r[i] ?? null, fm?.[i]);
    }
    case 'reorderColumns': {
      const first = s.columns.map(c => need(f, c));
      const order2 = [...first, ...f.headers.map((_, i) => i).filter(i => !first.includes(i))];
      return withFormats({ headers: order2.map(i => f.headers[i]), rows: f.rows.map(r => order2.map(i => r[i] ?? null)) }, fm && order2.map(i => fm[i]));
    }
    case 'keepBottom': return { ...f, rows: s.n > 0 ? f.rows.slice(-Math.floor(s.n)) : [] };
    case 'removeBottom': return { ...f, rows: f.rows.slice(0, Math.max(0, f.rows.length - Math.max(0, Math.floor(s.n)))) };
    case 'keepRange': { const at = Math.max(1, Math.floor(s.start)) - 1; return { ...f, rows: f.rows.slice(at, at + Math.max(0, Math.floor(s.n))) }; }
    case 'reverseRows': return { ...f, rows: [...f.rows].reverse() };
    case 'transpose': {
      const width = f.rows.length + 1;
      if (width > 16384) throw new Error(`Transposing ${f.rows.length.toLocaleString()} rows would make more than 16,384 columns. Filter or group the rows first.`);
      const headers = Array.from({ length: width }, (_, k) => `Column${k + 1}`);
      return { headers, rows: f.headers.map((h, i) => [h, ...f.rows.map(r => r[i] ?? null)]) };
    }
  }
  throw new Error('This step is not known to this version of MeeBI.');
}

export interface RunResult { frame: Frame; error?: { step: number; message: string } }

/** Run every step in order. Stops at the first failing step and reports it. */
export function runSteps(f: Frame, steps: QueryStep[], ctx?: StepContext, order: 'dmy' | 'mdy' = 'dmy', upTo = steps.length, onStep?: (i: number, before: Frame, after: Frame) => void): RunResult {
  let cur = f;
  for (let i = 0; i < Math.min(upTo, steps.length); i++) {
    if (steps[i].off) { onStep?.(i, cur, cur); continue; }
    try { const before = cur; cur = applyStep(cur, steps[i], ctx, order); onStep?.(i, before, cur); }
    catch (e) { return { frame: cur, error: { step: i, message: (e as Error).message } }; }
  }
  return { frame: cur };
}

const OP_WORDS: Record<FilterOp, string> = {
  eq: 'equals', ne: 'is not', gt: 'is greater than', ge: 'is at least', lt: 'is less than', le: 'is at most',
  contains: 'contains', notContains: 'does not contain', startsWith: 'starts with', endsWith: 'ends with', blank: 'is blank', notBlank: 'is not blank',
};
export const FILTER_OPS = (Object.keys(OP_WORDS) as FilterOp[]).map(k => ({ value: k, label: OP_WORDS[k] }));

const list = (xs: string[]) => (xs.length > 3 ? `${xs.slice(0, 3).join(', ')} and ${xs.length - 3} more` : xs.join(', '));

/** One short line for the Applied Steps list. */
export function describeQueryStep(s: QueryStep): string {
  switch (s.kind) {
    case 'keepColumns': return `Keep columns ${list(s.columns)}`;
    case 'removeColumns': return `Remove columns ${list(s.columns)}`;
    case 'renameColumn': return `Rename ${s.from} to ${s.to}`;
    case 'changeType': return `Change ${s.column} to ${s.to}`;
    case 'filterRows': return `Keep rows where ${s.column} ${OP_WORDS[s.op]}${s.op === 'blank' || s.op === 'notBlank' ? '' : ` ${s.value ?? ''}`}`;
    case 'sort': return `Sort by ${s.column} ${s.dir === 'asc' ? 'ascending' : 'descending'}`;
    case 'keepTop': return `Keep the first ${s.n.toLocaleString()} rows`;
    case 'removeTop': return `Remove the first ${s.n.toLocaleString()} rows`;
    case 'promoteHeaders': return 'Use first row as headers';
    case 'removeDuplicates': return s.columns?.length ? `Remove duplicates by ${list(s.columns)}` : 'Remove duplicate rows';
    case 'removeBlankRows': return 'Remove blank rows';
    case 'fillDown': return `Fill down ${list(s.columns)}`;
    case 'fillUp': return `Fill up ${list(s.columns)}`;
    case 'replaceValues': return `Replace "${s.find}" with "${s.replace}" in ${s.column}`;
    case 'textOp': return `${{ trim: 'Trim', clean: 'Clean', upper: 'UPPERCASE', lower: 'lowercase', proper: 'Capitalize each word in' }[s.op]} ${s.column}`;
    case 'splitColumn': return (s.by === 'length' ? `Split ${s.column} every ${s.length} characters` : `Split ${s.column} by "${s.delimiter}"${s.into !== 'rows' && s.at === 'first' ? ' (first one)' : s.into !== 'rows' && s.at === 'last' ? ' (last one)' : ''}`) + (s.into === 'rows' ? ' into rows' : '');
    case 'mergeColumns': return `Merge ${list(s.columns)} into ${s.name}`;
    case 'unpivot': return `Unpivot ${list(s.columns)}`;
    case 'unpivotOthers': return `Unpivot all columns except ${list(s.keep)}`;
    case 'pivot': return `Pivot ${s.column} with ${s.agg === 'none' ? '' : `${s.agg} of `}${s.values}`;
    case 'groupBy': return `Group by ${s.keys.length ? list(s.keys) : '(all rows)'}${s.aggs.length ? `: ${list(s.aggs.map(a => a.as || aggLabel(a.agg, a.column)))}` : ''}`;
    case 'merge': return `Merge with ${s.table} on ${s.leftKey} (${s.join} join)`;
    case 'append': return `Append ${list(s.tables)}`;
    case 'addIndex': return `Add index column ${s.name}`;
    case 'addConditional': return `Add column ${s.name}: if ${s.column} ${OP_WORDS[s.op]} ${s.value ?? ''} then ${s.then} else ${s.else}`;
    case 'addCustom': return `Add column ${s.name} = ${s.expression}`;
    case 'fromExamples': return `Add column ${s.name} from examples (${s.examples.slice(0, 2).map(e => `"${e.output}"`).join(', ')})`;
    case 'changeTypes': return s.columns.length === 1 ? `Change ${s.columns[0].column} to ${s.columns[0].to}` : `Set types: ${list(s.columns.map(c => `${c.column} (${c.to})`))}`;
    case 'cleanText': return `Trim and clean text in ${list(s.columns)}`;
    case 'replaceBlanks': return `Replace blanks in ${list(s.columns)} with "${s.value}"`;
    case 'removeEmptyColumns': return 'Remove empty columns';
    case 'removeErrors': return s.columns?.length ? `Remove rows with errors in ${list(s.columns)}` : 'Remove rows with errors';
    case 'keepDuplicates': return s.columns?.length ? `Keep only duplicates by ${list(s.columns)}` : 'Keep only duplicate rows';
    case 'extractText': {
      const what = s.mode === 'first' ? `the first ${s.n ?? 1} characters` : s.mode === 'last' ? `the last ${s.n ?? 1} characters` : s.mode === 'range' ? `${s.n ?? 1} characters from position ${s.start ?? 1}`
        : s.mode === 'before' ? `the text before "${s.delimiter ?? ''}"` : s.mode === 'after' ? `the text after "${s.delimiter ?? ''}"` : s.mode === 'between' ? `the text between "${s.delimiter ?? ''}" and "${s.end ?? ''}"`
        : s.mode === 'length' ? 'the length' : 'the digits';
      return `Extract ${what} of ${s.column}${s.name?.trim() ? ` into ${s.name.trim()}` : ''}`;
    }
    case 'numberOp': {
      const v = s.value ?? 0;
      switch (s.op) {
        case 'abs': return `Absolute value of ${s.column}`;
        case 'multiply': return `Multiply ${s.column} by ${v}`;
        case 'divide': return `Divide ${s.column} by ${v}`;
        case 'add': return `Add ${v} to ${s.column}`;
        case 'subtract': return `Subtract ${v} from ${s.column}`;
        default: return `${NUMBER_OP_LABEL[s.op]} ${s.column} to ${v} decimal${v === 1 ? '' : 's'}`;
      }
    }
    case 'datePart': return `Add ${s.name?.trim() || DATE_PART_LABEL[s.part]} from ${s.column}`;
    case 'duplicateColumn': return `Duplicate ${s.column}${s.name?.trim() ? ` as ${s.name.trim()}` : ''}`;
    case 'reorderColumns': return `Move ${list(s.columns)} to the front`;
    case 'keepBottom': return `Keep the last ${s.n.toLocaleString()} rows`;
    case 'removeBottom': return `Remove the last ${s.n.toLocaleString()} rows`;
    case 'keepRange': return `Keep ${s.n.toLocaleString()} rows from row ${s.start.toLocaleString()}`;
    case 'reverseRows': return 'Reverse the row order';
    case 'transpose': return 'Transpose (rows become columns)';
  }
}

// ── Custom column expressions ─────────────────────────────────────────────
// [Price] * [Quantity], [First] & " " & [Last], ([A] + [B]) / 2, -[x] , "text"
// Operators: + - * / ^ & and comparisons = <> < > <= >= (give TRUE/FALSE).

type Tok = { t: 'num'; v: number } | { t: 'str'; v: string } | { t: 'col'; v: string } | { t: 'op'; v: string };

function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '[') { const j = src.indexOf(']', i); if (j < 0) throw new Error('A column name is missing its closing ].'); out.push({ t: 'col', v: src.slice(i + 1, j) }); i = j + 1; continue; }
    if (ch === '"') { let j = i + 1, s = ''; while (j < src.length) { if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; } s += src[j++]; } if (j >= src.length) throw new Error('A text value is missing its closing quote.'); out.push({ t: 'str', v: s }); i = j + 1; continue; }
    const num = /^\d+(\.\d+)?|^\.\d+/.exec(src.slice(i));
    if (num) { out.push({ t: 'num', v: parseFloat(num[0]) }); i += num[0].length; continue; }
    const op = /^(<>|<=|>=|[-+*/^&=<>()])/.exec(src.slice(i));
    if (op) { out.push({ t: 'op', v: op[0] }); i += op[0].length; continue; }
    throw new Error(`I don't understand "${src.slice(i, i + 10)}". Put column names in [square brackets] and text in "quotes".`);
  }
  return out;
}

type Node = (r: Raw[]) => Raw;
const num = (v: Raw) => (typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 1 : 0) : v === null || v === '' ? 0 : Number(String(v).replace(/,/g, '')));

export function compileExpression(src: string, headers: string[]): Node {
  const toks = tokenize(src);
  if (!toks.length) throw new Error('The formula for the new column is empty.');
  let p = 0;
  const peek = () => toks[p];
  const opAt = () => { const tk = peek(); return tk?.t === 'op' ? tk.v : null; };
  const isOp = (v: string) => opAt() === v;
  const bin = (next: () => Node, ops: string[], fn: (op: string, a: Raw, b: Raw) => Raw) => (): Node => {
    let left = next();
    for (let op = opAt(); op && ops.includes(op); op = opAt()) { p++; const o = op, l = left, r = next(); left = row => fn(o, l(row), r(row)); }
    return left;
  };
  const arith = (op: string, a: Raw, b: Raw): Raw => {
    const x = num(a), y = num(b);
    if (isNaN(x) || isNaN(y)) return null;
    const v = op === '+' ? x + y : op === '-' ? x - y : op === '*' ? x * y : op === '/' ? (y === 0 ? null : x / y) : Math.pow(x, y);
    return v === null || !isFinite(v) ? null : v;
  };
  const primary = (): Node => {
    const tk = toks[p++];
    if (!tk) throw new Error('The formula ends too early.');
    if (tk.t === 'num') return () => tk.v;
    if (tk.t === 'str') return () => tk.v;
    if (tk.t === 'col') { const i = colIndex({ headers, rows: [] }, tk.v); if (i < 0) throw new Error(`Column "${tk.v}" is not in the data.`); return r => r[i] ?? null; }
    if (tk.v === '(') { const e = compare(); if (!isOp(')')) throw new Error('A bracket is not closed.'); p++; return e; }
    if (tk.v === '-') { const e = power(); return r => { const v = num(e(r)); return isNaN(v) ? null : -v; }; }
    throw new Error(`Unexpected "${tk.v}" in the formula.`);
  };
  const power = bin(primary, ['^'], arith);
  const mul = bin(power, ['*', '/'], arith);
  const add = bin(mul, ['+', '-'], arith);
  const concat = bin(add, ['&'], (_o, a, b) => text(a) + text(b));
  const compare = bin(concat, ['=', '<>', '<', '>', '<=', '>='], (op, a, b) => {
    const c = typeof a === 'string' && typeof b === 'string' ? a.toLowerCase().localeCompare(b.toLowerCase()) : compareValues(a, b);
    return op === '=' ? c === 0 : op === '<>' ? c !== 0 : op === '<' ? c < 0 : op === '>' ? c > 0 : op === '<=' ? c <= 0 : c >= 0;
  });
  const root = compare();
  if (p < toks.length) throw new Error(`Unexpected "${toks[p].t === 'op' ? toks[p].v : 'value'}" in the formula.`);
  return root;
}

// ── Query folding: run the leading steps inside the database or DuckDB ───

export type SqlDialect = 'duckdb' | 'postgres' | 'mysql' | 'sqlserver' | 'sqlite';

export function quoteIdent(name: string, d: SqlDialect): string {
  if (d === 'mysql') return '`' + name.replace(/`/g, '``') + '`';
  if (d === 'sqlserver') return '[' + name.replace(/]/g, ']]') + ']';
  return '"' + name.replace(/"/g, '""') + '"';
}
const sqlString = (s: string) => `'${s.replace(/'/g, "''")}'`;
const sqlLiteral = (s: string): string => { const t = s.trim(); return t !== '' && /^-?\d+(\.\d+)?$/.test(t) ? t : sqlString(s); };

/**
 * Turn the leading steps that a SQL engine can do into one SELECT around the
 * source query, so only the needed rows travel. Returns the SQL, how many
 * steps it covers, and the column list after them.
 */
export function foldSteps(baseSql: string, columns: string[], steps: QueryStep[], d: SqlDialect): { sql: string; folded: number; columns: string[] } {
  const q = (c: string) => quoteIdent(c, d);
  let cols = [...columns];
  let sql = baseSql.trim().replace(/;\s*$/, '');
  let n = 0;
  const find = (c: string) => cols.find(h => lc(h) === lc(c));
  const wrap = (select: string, tail = '') => `SELECT ${select} FROM (${sql}) AS t${n}${tail ? ' ' + tail : ''}`;
  const lower = (x: string) => (d === 'sqlserver' ? `LOWER(CAST(${x} AS NVARCHAR(MAX)))` : `LOWER(CAST(${x} AS ${d === 'mysql' ? 'CHAR' : 'VARCHAR'}))`);
  for (const s of steps) {
    if (s.off) { n++; continue; }   // a switched-off step does nothing, wherever it sits
    let next: string | null = null;
    let nextCols = cols;
    if (s.kind === 'keepColumns' || s.kind === 'removeColumns') {
      const pick = s.columns.map(find);
      if (pick.some(x => !x)) break;
      nextCols = s.kind === 'keepColumns' ? (pick as string[]) : cols.filter(c => !pick.includes(c));
      if (!nextCols.length) break;
      next = wrap(nextCols.map(q).join(', '));
    } else if (s.kind === 'renameColumn') {
      const from = find(s.from);
      if (!from || !s.to.trim() || cols.some(c => c !== from && lc(c) === lc(s.to))) break;
      nextCols = cols.map(c => (c === from ? s.to.trim() : c));
      next = wrap(cols.map(c => (c === from ? `${q(c)} AS ${q(s.to.trim())}` : q(c))).join(', '));
    } else if (s.kind === 'filterRows') {
      const c = find(s.column);
      if (!c) break;
      const col = q(c), v = s.value ?? '';
      const like = (pat: string) => `${lower(col)} LIKE ${sqlString(pat.toLowerCase())}`;
      const esc = (x: string) => x.replace(/[%_]/g, '');
      const cond =
        s.op === 'blank' ? `(${col} IS NULL OR CAST(${col} AS ${d === 'mysql' ? 'CHAR' : d === 'sqlserver' ? 'NVARCHAR(MAX)' : 'VARCHAR'}) = '')` :
        s.op === 'notBlank' ? `(${col} IS NOT NULL AND CAST(${col} AS ${d === 'mysql' ? 'CHAR' : d === 'sqlserver' ? 'NVARCHAR(MAX)' : 'VARCHAR'}) <> '')` :
        s.op === 'contains' ? like(`%${esc(v)}%`) : s.op === 'notContains' ? `NOT (${like(`%${esc(v)}%`)})` :
        s.op === 'startsWith' ? like(`${esc(v)}%`) : s.op === 'endsWith' ? like(`%${esc(v)}`) :
        /^-?\d+(\.\d+)?$/.test(v.trim()) ? `${col} ${{ eq: '=', ne: '<>', gt: '>', ge: '>=', lt: '<', le: '<=' }[s.op]} ${sqlLiteral(v)}` :
        s.op === 'eq' ? `${lower(col)} = ${sqlString(v.trim().toLowerCase())}` : s.op === 'ne' ? `${lower(col)} <> ${sqlString(v.trim().toLowerCase())}` : null;
      if (!cond) break;
      next = wrap('*', `WHERE ${cond}`);
    } else if (s.kind === 'sort') {
      // an ORDER BY only holds at the outermost query, so it ends the folded part
      const c = find(s.column);
      if (!c) break;
      const nulls = d === 'mysql' || d === 'sqlserver' ? `CASE WHEN ${q(c)} IS NULL THEN 1 ELSE 0 END, ` : '';
      const tail = d === 'mysql' || d === 'sqlserver' ? '' : ' NULLS LAST';
      const orderBy = `ORDER BY ${nulls}${q(c)} ${s.dir === 'desc' ? 'DESC' : 'ASC'}${tail}`;
      const after = steps[n + 1];
      const top = after?.kind === 'keepTop' ? Math.max(0, Math.floor(after.n)) : null;
      sql = d === 'sqlserver' ? `SELECT ${top !== null ? `TOP ${top} ` : ''}* FROM (${sql}) AS t${n} ${orderBy}` : wrap('*', `${orderBy}${top !== null ? ` LIMIT ${top}` : ''}`);
      n += top !== null ? 2 : 1;
      break;
    } else if (s.kind === 'keepTop') {
      next = d === 'sqlserver' ? `SELECT TOP ${Math.max(0, Math.floor(s.n))} * FROM (${sql}) AS t${n}` : wrap('*', `LIMIT ${Math.max(0, Math.floor(s.n))}`);
    } else if (s.kind === 'removeDuplicates' && !s.columns?.length) {
      next = `SELECT DISTINCT * FROM (${sql}) AS t${n}`;
    } else if (s.kind === 'groupBy') {
      const keys = s.keys.map(find);
      const vals = s.aggs.map(a => find(a.column));
      if (keys.some(x => !x) || vals.some(x => !x)) break;
      const fn: Partial<Record<Agg, (c: string) => string>> = { sum: c => `SUM(${c})`, avg: c => `AVG(${c})`, min: c => `MIN(${c})`, max: c => `MAX(${c})`, count: c => `COUNT(${c})`, countDistinct: c => `COUNT(DISTINCT ${c})` };
      if (s.aggs.some(a => !fn[a.agg])) break;
      const names: string[] = keys as string[];
      const out = [...names];
      const parts = [...names.map(q), ...s.aggs.map((a, i) => { const nm = uniqueName(out, a.as?.trim() || aggLabel(a.agg, a.column)); out.push(nm); return `${fn[a.agg]!(q(vals[i]!))} AS ${q(nm)}`; })];
      nextCols = out;
      next = wrap(parts.join(', '), names.length ? `GROUP BY ${names.map(q).join(', ')}` : '');
    }
    if (!next) break;
    sql = next; cols = nextCols; n++;
  }
  return { sql, folded: n, columns: cols };
}
