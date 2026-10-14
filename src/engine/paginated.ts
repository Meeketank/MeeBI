// Paginated reports (a small Report Builder): a table or matrix laid out for
// paper. A report is turned into lines (group headings, detail rows, subtotals,
// a grand total), then the lines are cut into pages of a fixed height. Every page
// repeats the column headings, and a page that starts inside a group repeats that
// group's heading marked "continued". Header and footer text takes the same codes
// as a sheet's (&[Page] of &[Pages], &[Date] ...), filled in per page.

import type { Agg, Value } from './types';
import { isError } from './types';
import type { QueryResult } from './query';
import type { CatKey, ColType } from './model';
import { formatValue } from './format';

export interface PagValue { column?: string; agg?: Agg; measure?: string; label?: string }

export interface PaginatedSpec {
  id: string;
  name: string;
  tableId: string;
  /** table: one line per row of data; matrix: one line per group, with values (and an across field) */
  kind: 'table' | 'matrix';
  title?: string;
  /** row groups, outermost first */
  groups: string[];
  /** table reports: the detail columns shown (group columns are shown on the group lines) */
  columns: string[];
  /** matrix reports: the values (columns summarised, or measures) */
  values: PagValue[];
  /** matrix reports: a column whose values become columns */
  across?: string;
  subtotals: boolean;
  grandTotal: boolean;
  paper: 'a4' | 'letter' | 'legal' | 'a3';
  orientation: 'portrait' | 'landscape';
  header?: { l?: string; c?: string; r?: string };
  footer?: { l?: string; c?: string; r?: string };
}

export interface ReportCell { text: string; num?: boolean }
export interface ReportLine { kind: 'group' | 'detail' | 'subtotal' | 'total'; level: number; cells: ReportCell[]; continued?: boolean }
export interface ReportLayout {
  /** heading rows (a matrix with an across field has two), each a list of cells with spans */
  head: { text: string; span: number; num?: boolean }[][];
  /** column count of the body */
  width: number;
  lines: ReportLine[];
}

/** Paper sizes in CSS pixels (96 per inch), portrait. */
export const PAPER_PX = { a4: { w: 794, h: 1123, label: 'A4' }, letter: { w: 816, h: 1056, label: 'Letter' }, legal: { w: 816, h: 1344, label: 'Legal' }, a3: { w: 1123, h: 1587, label: 'A3' } } as const;
export const PAGE_MARGIN = 48;
export const LINE_PX = 20;

export function pageSize(spec: Pick<PaginatedSpec, 'paper' | 'orientation'>): { w: number; h: number } {
  const p = PAPER_PX[spec.paper] ?? PAPER_PX.a4;
  return spec.orientation === 'landscape' ? { w: p.h, h: p.w } : { w: p.w, h: p.h };
}

/** How many body lines fit on a page under the header, the column headings and above the footer. */
export function linesPerPage(spec: Pick<PaginatedSpec, 'paper' | 'orientation'>, headRows: number, opts: { line?: number; title?: boolean } = {}): number {
  const line = opts.line ?? LINE_PX;
  const { h } = pageSize(spec);
  const header = 28, footer = 28, title = opts.title ? 40 : 0;
  return Math.max(3, Math.floor((h - PAGE_MARGIN * 2 - header - footer - title - headRows * (line + 4)) / line));
}

/** Text in reading order, numbers inside it by value (Item 2 before Item 10). */
const textCompare = (a: string, b: string) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
const cmpKey = (a: CatKey, b: CatKey) => (typeof a.sort === 'number' && typeof b.sort === 'number' ? a.sort - b.sort : textCompare(String(a.sort), String(b.sort)));

const show = (v: Value, nf?: string): ReportCell => {
  if (v === null || v === undefined || v === '') return { text: '' };
  if (isError(v)) return { text: v.code };
  return { text: formatValue(v, nf).text, num: typeof v === 'number' };
};

// ── table reports ─────────────────────────────────────────────────────────

export interface TableData { headers: string[]; rows: Value[][]; types: ColType[]; formats: (string | undefined)[] }

/** A table report: rows sorted by the group columns, with a heading and a subtotal for every group. */
export function tableLayout(data: TableData, spec: Pick<PaginatedSpec, 'groups' | 'columns' | 'subtotals' | 'grandTotal'>): ReportLayout | string {
  const idx = (n: string) => data.headers.findIndex(h => h.toLowerCase() === n.toLowerCase());
  const g = spec.groups.map(idx);
  if (g.some(i => i < 0)) return `Column ${spec.groups[g.findIndex(i => i < 0)]} is not in the table.`;
  const shown = (spec.columns.length ? spec.columns : data.headers).filter(c => !spec.groups.some(x => x.toLowerCase() === c.toLowerCase()));
  const cols = shown.map(idx);
  if (cols.some(i => i < 0)) return `Column ${shown[cols.findIndex(i => i < 0)]} is not in the table.`;
  if (!cols.length) return 'Pick at least one column to show.';
  const numeric = cols.map(i => data.types[i] === 'number' && !/date|time|yyyy|hh/i.test(data.formats[i] ?? ''));
  // percentages and rates don't add up, so their subtotal stays empty
  const summable = cols.map((i, k) => numeric[k] && !/%/.test(data.formats[i] ?? ''));
  const keyText = (r: Value[], i: number) => show(r[i], data.formats[i]).text;
  const order = data.rows.map((_, i) => i);
  if (g.length) {
    order.sort((a, b) => {
      for (const gi of g) {
        const va = data.rows[a][gi], vb = data.rows[b][gi];
        const c = typeof va === 'number' && typeof vb === 'number' ? va - vb : textCompare(keyText(data.rows[a], gi), keyText(data.rows[b], gi));
        if (c) return c;
      }
      return a - b;
    });
  }
  const lines: ReportLine[] = [];
  const sums = () => cols.map(() => 0);
  const stack: { label: string; sums: number[]; count: number }[] = [];
  const grand = { sums: sums(), count: 0 };
  const close = (to: number) => {
    while (stack.length > to) {
      const s = stack.pop()!;
      if (spec.subtotals) lines.push({ kind: 'subtotal', level: stack.length, cells: subtotalCells(`Total ${s.label}`, s.sums, s.count) });
    }
  };
  const subtotalCells = (label: string, totals: number[], count: number): ReportCell[] =>
    cols.map((ci, k) => (k === 0 ? { text: `${label} (${count.toLocaleString()} row${count === 1 ? '' : 's'})` } : summable[k] ? show(totals[k], data.formats[ci]) : { text: '' }));
  let prev: string[] | null = null;
  for (const ri of order) {
    const row = data.rows[ri];
    const keys = g.map(gi => keyText(row, gi) || '(Blank)');
    const change = prev ? keys.findIndex((k, i) => k !== prev![i]) : 0;
    if (change >= 0 && g.length) {
      close(change);
      for (let l = change; l < g.length; l++) {
        lines.push({ kind: 'group', level: l, cells: [{ text: `${data.headers[g[l]]}: ${keys[l]}` }] });
        stack.push({ label: keys[l], sums: sums(), count: 0 });
      }
    }
    prev = keys;
    lines.push({ kind: 'detail', level: g.length, cells: cols.map(ci => show(row[ci], data.formats[ci])) });
    cols.forEach((ci, k) => {
      const v = row[ci];
      if (numeric[k] && typeof v === 'number') { for (const s of stack) s.sums[k] += v; grand.sums[k] += v; }
    });
    for (const s of stack) s.count++;
    grand.count++;
  }
  close(0);
  if (spec.grandTotal && data.rows.length) lines.push({ kind: 'total', level: 0, cells: subtotalCells('Grand total', grand.sums, grand.count) });
  return { head: [shown.map((c, k) => ({ text: c, span: 1, num: numeric[k] }))], width: cols.length, lines };
}

// ── matrix reports ────────────────────────────────────────────────────────

/**
 * A matrix report from grouped query results. `run(depth, across)` answers the query
 * grouped by the first `depth` row groups (and by the across field when asked), so
 * subtotals and totals are worked out by the model, right for any measure.
 */
export function matrixLayout(
  run: (depth: number, across: boolean) => QueryResult,
  spec: Pick<PaginatedSpec, 'groups' | 'values' | 'across' | 'subtotals' | 'grandTotal'>,
  labels: { groups: string[]; values: string[]; formats: (string | undefined)[] },
): ReportLayout | string {
  if (!spec.groups.length) return 'Pick at least one row group.';
  if (!spec.values.length) return 'Pick at least one value.';
  const depth = spec.groups.length;
  const across = !!spec.across;
  const nv = spec.values.length;
  const keyOf = (keys: CatKey[], s?: CatKey) => keys.map(k => k.key).join('\u0001') + (s ? `\u0002${s.key}` : '');
  const results: { plain: Map<string, Value[]>; by?: Map<string, Value[]> }[] = [];
  let seriesKeys: CatKey[] = [];
  for (let d = 0; d <= depth; d++) {
    if (d < depth && !spec.subtotals && !(d === 0 && spec.grandTotal)) { results.push({ plain: new Map() }); continue; }
    const r = run(d, false);
    if (r.error) return r.error;
    const plain = new Map(r.rows.map(x => [keyOf(x.keys), x.values]));
    if (d === 0) plain.set('', r.rows[0]?.values ?? r.totals);
    let by: Map<string, Value[]> | undefined;
    if (across) {
      const ra = run(d, true);
      if (ra.error) return ra.error;
      by = new Map(ra.rows.map(x => [keyOf(x.keys, x.series), x.values]));
      if (d === depth) seriesKeys = [...ra.seriesKeys].sort(cmpKey);
    }
    results.push({ plain, by });
  }
  // leaf rows, sorted group by group
  const leafRun = run(depth, false);
  const leaves = [...leafRun.rows].sort((a, b) => { for (let i = 0; i < depth; i++) { const c = cmpKey(a.keys[i], b.keys[i]); if (c) return c; } return 0; });
  const valueCells = (d: number, keys: CatKey[]): ReportCell[] => {
    const res = results[d];
    const out: ReportCell[] = [];
    if (across) for (const s of seriesKeys) { const v = res.by?.get(keyOf(keys, s)); for (let i = 0; i < nv; i++) out.push(show(v?.[i] ?? null, labels.formats[i])); }
    const t = res.plain.get(keyOf(keys));
    for (let i = 0; i < nv; i++) out.push(show(t?.[i] ?? null, labels.formats[i]));
    return out;
  };
  const lines: ReportLine[] = [];
  let prev: CatKey[] | null = null;
  const closeTo = (to: number, keys: CatKey[]) => {
    for (let l = depth - 2; l >= to; l--) if (spec.subtotals) lines.push({ kind: 'subtotal', level: l, cells: [{ text: `Total ${keys[l].label}` }, ...valueCells(l + 1, keys.slice(0, l + 1))] });
  };
  for (const row of leaves) {
    const change = prev ? row.keys.findIndex((k, i) => i < depth && k.key !== prev![i].key) : 0;
    if (prev && change >= 0 && change < depth - 1) closeTo(change, prev);
    if (change >= 0) for (let l = Math.max(0, change); l < depth - 1; l++) lines.push({ kind: 'group', level: l, cells: [{ text: `${labels.groups[l]}: ${row.keys[l].label}` }] });
    lines.push({ kind: 'detail', level: depth - 1, cells: [{ text: row.keys[depth - 1].label }, ...valueCells(depth, row.keys)] });
    prev = row.keys;
  }
  if (prev) closeTo(0, prev);
  if (spec.grandTotal && leaves.length) lines.push({ kind: 'total', level: 0, cells: [{ text: 'Grand total' }, ...valueCells(0, [])] });
  const valueHead = labels.values.map(v => ({ text: v, span: 1, num: true }));
  const rowHead = labels.groups[depth - 1] ?? 'Group';
  const head = across
    ? [
      [{ text: '', span: 1 }, ...seriesKeys.map(s => ({ text: s.label, span: nv })), { text: 'Total', span: nv }],
      [{ text: rowHead, span: 1 }, ...seriesKeys.flatMap(() => valueHead), ...valueHead],
    ]
    : [[{ text: rowHead, span: 1 }, ...valueHead]];
  return { head: nv === 1 && across ? [[{ text: rowHead, span: 1 }, ...seriesKeys.map(s => ({ text: s.label, span: 1, num: true })), { text: 'Total', span: 1, num: true }]] : head, width: 1 + (across ? (seriesKeys.length + 1) * nv : nv), lines };
}

// ── pages ─────────────────────────────────────────────────────────────────

/**
 * Cut lines into pages of `perPage` lines. A group heading never sits alone at the
 * foot of a page, and a page that starts inside groups first repeats their headings
 * (marked continued), counted in its lines.
 */
export function paginate(lines: ReportLine[], perPage: number): ReportLine[][] {
  const per = Math.max(2, Math.floor(perPage));
  const pages: ReportLine[][] = [];
  let page: ReportLine[] = [];
  const open: ReportLine[] = [];   // the group headings in force, by level
  const track = (l: ReportLine) => {
    if (l.kind === 'group') { open.length = l.level; open[l.level] = l; }
    else if (l.kind === 'subtotal' || l.kind === 'total') open.length = Math.min(open.length, l.level);
  };
  let i = 0;
  while (i < lines.length) {
    if (!page.length && pages.length) {
      // repeat the headings of the groups this page carries on (not the one it starts with)
      const first = lines[i];
      const keep = first.kind === 'group' ? first.level : first.kind === 'detail' ? open.length : first.kind === 'total' ? 0 : Math.min(open.length, first.level + 1);
      for (const h of open.slice(0, Math.min(keep, per - 1))) if (h) page.push({ ...h, continued: true });
    }
    const l = lines[i];
    if (page.length >= per) { pages.push(page); page = []; continue; }
    // a run of group headings needs at least one line after it on the same page
    if (l.kind === 'group') {
      let j = i;
      while (j < lines.length && lines[j].kind === 'group') j++;
      const need = j - i + (j < lines.length ? 1 : 0);
      if (page.length + need > per && page.some(x => !x.continued) && need <= per) { pages.push(page); page = []; continue; }
    }
    page.push(l); track(l); i++;
  }
  if (page.length || !pages.length) pages.push(page);
  return pages;
}

/** A new report with sensible defaults: grouped by the first text column that repeats (not an ID). */
export function defaultSpec(id: string, table: { id: string; name: string }, data: Pick<TableData, 'headers' | 'types' | 'rows'>): PaginatedSpec {
  const n = data.rows.length;
  const distinct = (i: number) => { const s = new Set<string>(); for (let r = 0; r < Math.min(n, 5000); r++) s.add(String(data.rows[r][i] ?? '')); return s.size; };
  const group = data.headers.find((_, i) => data.types[i] === 'text' && (() => { const d = distinct(i); return d >= 2 && d <= Math.min(50, Math.max(2, n / 2)); })());
  const nums = data.headers.filter((_, i) => data.types[i] === 'number');
  return {
    id, name: `${table.name} report`, tableId: table.id, kind: 'table', title: `${table.name} report`,
    groups: group ? [group] : [], columns: data.headers.filter(h => h !== group).slice(0, 8), values: nums.slice(0, 1).map(c => ({ column: c, agg: 'sum' })),
    subtotals: true, grandTotal: true, paper: 'a4', orientation: 'portrait',
    header: { l: '&[File]', r: '&[Date]' }, footer: { c: 'Page &[Page] of &[Pages]' },
  };
}
