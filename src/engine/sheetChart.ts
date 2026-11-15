// Turns a cell range into chart series the way Excel does: a text header row
// becomes series names, a text/date first column becomes the categories, and
// every other column (or row, when series are in rows) is a series.

import type { Range, Value, SheetChartType, SummarizeFn, ChartMeasure, ChartSummary, ChartSeriesRef } from './types';
import { isError } from './types';
import { isIdName } from './understand';
import { boxStats, histogram, type BoxStats } from './chartMath';
import { maxOf, minOf } from './safeMath';

export interface ChartSeries { name: string; values: (number | null)[] }
export interface SheetChartData { categories: string[]; series: ChartSeries[]; boxes?: (BoxStats | null)[] }

export interface CellReader {
  value(r: number, c: number): Value;
  /** formatted text of a cell (dates come out as dates) */
  text(r: number, c: number): string;
  /** true when the cell holds a date (number with a date format) */
  isDate(r: number, c: number): boolean;
}

const MAX_POINTS = 5000;

/** Skip empty rows at the top and bottom of a range (whole-column selections, titles with gaps). */
export function tightRange(read: CellReader, rg: Range): Range {
  const empty = (r: number) => { for (let c = rg.c1; c <= rg.c2; c++) { const v = read.value(r, c); if (v !== null && v !== '') return false; } return true; };
  let r1 = rg.r1, r2 = Math.min(rg.r2, rg.r1 + 200000);
  while (r2 > r1 && empty(r2)) r2--;
  while (r1 < r2 && empty(r1)) r1++;
  return { ...rg, r1, r2 };
}

export const SUMMARIZE_LABEL: Record<SummarizeFn, string> = { count: 'Count', sum: 'Sum', avg: 'Average', min: 'Min', max: 'Max', countDistinct: 'Distinct count' };

/** Headings of a range (first row), for pickers. */
export function rangeHeaders(read: CellReader, rg: Range): string[] {
  const out: string[] = [];
  for (let c = rg.c1; c <= rg.c2; c++) { const t = read.text(rg.r1, c).trim(); out.push(t || `Column ${c - rg.c1 + 1}`); }
  return out;
}

/** Group identical values of one column and aggregate (count by default) — "count of Category". */
export function summarizeData(read: CellReader, rg0: Range, s: ChartSummary, maxBars = 25): SheetChartData {
  const rg = tightRange(read, rg0);
  const byC = rg.c1 + s.by;
  const head = read.value(rg.r1, byC);
  const hasHeader = typeof head === 'string' && rg.r2 > rg.r1;
  const body1 = hasHeader ? rg.r1 + 1 : rg.r1;
  const measures: ChartMeasure[] = [{ value: s.value, fn: s.fn }, ...(s.split === undefined ? s.extra ?? [] : [])];
  const splitC = s.split !== undefined && s.split !== s.by ? rg.c1 + s.split : undefined;
  type Acc = { vals: number[]; n: number; filled: number; distinct: Set<string> };
  const acc = (): Acc => ({ vals: [], n: 0, filled: 0, distinct: new Set<string>() });
  const labelOf = (r: number, c: number) => { const kv = read.value(r, c); return kv === null || kv === '' ? '(Blank)' : read.text(r, c).trim() || String(kv); };
  // groups keep the order they first appear in, and remember a sortable key (dates and numbers by value)
  const groups = new Map<string, { label: string; order: number; key: number | string; cells: Map<string, Acc[]> }>();
  const splits = new Map<string, { label: string; total: number }>();
  for (let r = body1; r <= rg.r2; r++) {
    const label = labelOf(r, byC);
    const k = label.toLowerCase();
    let g = groups.get(k);
    if (!g) { const raw = read.value(r, byC); g = { label, order: groups.size, key: typeof raw === 'number' ? raw : label, cells: new Map() }; groups.set(k, g); }
    const sl = splitC !== undefined ? labelOf(r, splitC) : '';
    const sk = sl.toLowerCase();
    if (splitC !== undefined) { const x = splits.get(sk) ?? { label: sl, total: 0 }; x.total++; splits.set(sk, x); }
    const cell = g.cells.get(sk) ?? measures.map(acc);
    g.cells.set(sk, cell);
    measures.forEach((m, i) => {
      const a = cell[i];
      a.n++;
      if (m.value !== undefined) { const v = read.value(r, rg.c1 + m.value); if (typeof v === 'number') a.vals.push(v); if (v !== null && v !== '') { a.filled++; a.distinct.add(String(v)); } }
    });
  }
  const agg = (m: ChartMeasure, a: Acc | undefined): number | null => {
    if (!a) return m.fn === 'count' || m.fn === 'sum' || m.fn === 'countDistinct' ? 0 : null;
    switch (m.fn) {
      case 'count': return m.value === undefined ? a.n : a.filled;
      case 'countDistinct': return a.distinct.size;
      case 'sum': return a.vals.reduce((x, y) => x + y, 0);
      case 'avg': return a.vals.length ? a.vals.reduce((x, y) => x + y, 0) / a.vals.length : null;
      case 'min': return a.vals.length ? minOf(a.vals) : null;
      case 'max': return a.vals.length ? maxOf(a.vals) : null;
    }
  };
  const nameOf = (m: ChartMeasure) => {
    const valName = m.value !== undefined ? read.text(rg.r1, rg.c1 + m.value).trim() || 'value' : '';
    return m.fn === 'count' && m.value === undefined ? 'Count of rows' : `${SUMMARIZE_LABEL[m.fn]} of ${valName}`;
  };
  // the series: one per measure, or one per split value (the 10 most common, the rest as Other)
  let seriesDefs: { name: string; get: (g: { cells: Map<string, Acc[]> }) => number | null }[];
  if (splitC !== undefined) {
    const top = [...splits.entries()].sort((a, b) => b[1].total - a[1].total);
    const keep = top.slice(0, 10), rest = top.slice(10).map(([k]) => k);
    const m = measures[0];
    seriesDefs = keep.map(([k, x]) => ({ name: x.label, get: g => agg(m, g.cells.get(k)?.[0]) }));
    if (rest.length && (m.fn === 'count' || m.fn === 'sum')) seriesDefs.push({ name: `Other (${rest.length})`, get: g => rest.reduce((t, k) => t + (agg(m, g.cells.get(k)?.[0]) ?? 0), 0) });
  } else {
    seriesDefs = measures.map((m, i) => ({ name: nameOf(m), get: g => agg(m, g.cells.get('')?.[i]) }));
  }
  let rows = [...groups.values()].map(g => ({ label: g.label, order: g.order, key: g.key, vs: seriesDefs.map(d => d.get(g)) }));
  const sort = s.sort ?? 'value';
  // biggest first by the first value (or by the whole stack when split into series)
  const total = (x: { vs: (number | null)[] }) => (splitC !== undefined ? x.vs.reduce<number>((t, v) => t + (v ?? 0), 0) : x.vs[0] ?? -Infinity);
  if (sort === 'value') rows.sort((a, b) => total(b) - total(a));
  else if (sort === 'label') rows.sort((a, b) => (typeof a.key === 'number' && typeof b.key === 'number' ? a.key - b.key : String(a.label).localeCompare(String(b.label), undefined, { numeric: true, sensitivity: 'base' })));
  else rows.sort((a, b) => a.order - b.order);
  const additive = measures.every(m => m.fn === 'count' || m.fn === 'sum' || m.fn === 'countDistinct');
  if (rows.length > maxBars && sort === 'value' && additive) {
    const rest = rows.slice(maxBars - 1);
    rows = [...rows.slice(0, maxBars - 1), { label: `Other (${rest.length})`, order: 0, key: '', vs: seriesDefs.map((_, i) => rest.reduce((t, r) => t + (r.vs[i] ?? 0), 0)) }];
  } else rows = rows.slice(0, Math.max(maxBars, 60));
  return { categories: rows.map(r => r.label), series: seriesDefs.map((d, i) => ({ name: d.name, values: rows.map(r => r.vs[i]) })) };
}

/** A plain title for a chart built from fields: "Count of rows and Sum of Ageing by Grade, split by Location". */
export function summaryTitle(read: CellReader, rg0: Range, s: ChartSummary): string {
  const rg = tightRange(read, rg0);
  const hs = rangeHeaders(read, rg);
  const name = (m: ChartMeasure) => (m.fn === 'count' && m.value === undefined ? 'Count of rows' : `${SUMMARIZE_LABEL[m.fn]} of ${hs[m.value ?? -1] ?? 'value'}`);
  const ms = [{ value: s.value, fn: s.fn }, ...(s.split === undefined ? s.extra ?? [] : [])].map(name);
  return `${ms.join(' and ')} by ${hs[s.by] ?? 'value'}${s.split !== undefined && hs[s.split] ? `, split by ${hs[s.split]}` : ''}`;
}

/**
 * Decide how to chart a selection: plain series (numbers laid out like a table) or a summary
 * (a text column with repeated values → count per value, or sum of a number column per value).
 */
export function suggestSummary(read: CellReader, rg0: Range): { by: number; value?: number; fn: SummarizeFn } | null {
  const rg = tightRange(read, rg0);
  const hasHead = rg.r2 > rg.r1 && typeof read.value(rg.r1, rg.c1) === 'string';
  const body1 = hasHead ? rg.r1 + 1 : rg.r1;
  const n = rg.r2 - body1 + 1;
  if (n < 2) return null;
  const cols = rg.c2 - rg.c1 + 1;
  const kind = (c: number) => {
    let nums = 0, texts = 0, ints = 0, lo = Infinity, hi = -Infinity; const seen = new Set<string>(); const nseen = new Set<number>();
    for (let r = body1; r <= Math.min(rg.r2, body1 + 2000); r++) {
      const v = read.value(r, c);
      if (typeof v === 'number' && !read.isDate(r, c)) { nums++; nseen.add(v); if (Number.isInteger(v)) ints++; lo = Math.min(lo, v); hi = Math.max(hi, v); }
      else if (v !== null && v !== '') { texts++; seen.add(read.text(r, c).toLowerCase()); }
    }
    const head = hasHead ? read.text(rg.r1, c) : '';
    // an identifier: named like one, or whole numbers that never repeat and run in an unbroken sequence (1, 2, 3… or 1001, 1002…)
    const id = isIdName(head) || (nums >= 5 && ints === nums && nseen.size === nums && hi - lo <= Math.ceil(nums * 1.2));
    return { nums, texts, distinct: seen.size, id };
  };
  const k = Array.from({ length: cols }, (_, i) => kind(rg.c1 + i));
  const textIdx = k.map((x, i) => (x.texts > x.nums && !x.id ? i : -1)).filter(i => i >= 0);
  if (!textIdx.length) return null;
  // group by the text column whose values repeat the most (Grade, City, Status) rather than one that is unique per row (names)
  const repeats = (i: number) => k[i].distinct < k[i].texts * 0.8 && k[i].distinct >= 1;
  const grouped = textIdx.filter(repeats).sort((a, b) => k[a].distinct - k[b].distinct);
  const measureIdx = k.findIndex(x => x.nums > x.texts && !x.id);
  const hasIdNumbers = k.some(x => x.nums > x.texts && x.id);
  if (cols === 1) return { by: 0, fn: 'count' };                  // only one text column: count per value
  if (grouped.length) return measureIdx >= 0 ? { by: grouped[0], value: measureIdx, fn: 'sum' } : { by: grouped[0], fn: 'count' };
  // labels that never repeat: a normal label + numbers table — unless the only numbers are identifiers
  if (hasIdNumbers) return measureIdx >= 0 ? { by: textIdx[0], value: measureIdx, fn: 'sum' } : null;
  if (measureIdx < 0) return { by: textIdx[0], fn: 'count' };
  return null;
}

/**
 * Where a plain range chart finds its parts. In "series in columns" orientation `header` is the
 * heading row, `cats` the category column, `body` the first and last data row and `series` the
 * columns; with series in rows the same fields hold the transposed positions (header is a column).
 */
export interface ChartLayout { seriesInRows: boolean; header: number | null; cats: number | null; body: [number, number]; series: number[] }

export function chartLayout(read: CellReader, rg: Range, seriesInRows = false, firstIsCategories = false): ChartLayout {
  rg = tightRange(read, rg);
  // work in "series in columns" orientation; transpose the reader if needed
  const R = seriesInRows ? transposeReader(read) : read;
  const box = seriesInRows ? { r1: rg.c1, c1: rg.r1, r2: rg.c2, c2: rg.r2 } : rg;
  // trim trailing empty rows (whole-column selections)
  let r2 = Math.min(box.r2, box.r1 + MAX_POINTS);
  const empty = (r: number) => { for (let c = box.c1; c <= box.c2; c++) { const v = R.value(r, c); if (v !== null && v !== '') return false; } return true; };
  while (r2 > box.r1 && empty(r2)) r2--;
  const isText = (v: Value) => typeof v === 'string' && v !== '';
  // header row: some cell after the first column is text
  let hasHeader = false;
  if (r2 > box.r1) for (let c = box.c1; c <= box.c2; c++) if (isText(R.value(box.r1, c)) && (c > box.c1 || box.c1 === box.c2)) hasHeader = true;
  const body1 = hasHeader ? box.r1 + 1 : box.r1;
  // category column: first column has text or dates, or the corner cell is blank above a header
  let hasCats = firstIsCategories && box.c2 > box.c1;
  if (box.c2 > box.c1 && !hasCats) {
    const corner = R.value(box.r1, box.c1);
    if (hasHeader && (corner === null || corner === '')) hasCats = true;
    for (let r = body1; r <= r2 && !hasCats; r++) { const v = R.value(r, box.c1); if (isText(v) || R.isDate(r, box.c1)) hasCats = true; }
  }
  const series: number[] = [];
  for (let c = hasCats ? box.c1 + 1 : box.c1; c <= box.c2; c++) series.push(c);
  return { seriesInRows, header: hasHeader ? box.r1 : null, cats: hasCats ? box.c1 : null, body: [body1, r2], series };
}

export function chartData(read: CellReader, rg: Range, seriesInRows = false, firstIsCategories = false): SheetChartData {
  const L = chartLayout(read, rg, seriesInRows, firstIsCategories);
  const R = seriesInRows ? transposeReader(read) : read;
  const [body1, r2] = L.body;
  const categories: string[] = [];
  for (let r = body1; r <= r2; r++) categories.push(L.cats !== null ? R.text(r, L.cats) : String(r - body1 + 1));
  const series: ChartSeries[] = [];
  for (const c of L.series) {
    const values: (number | null)[] = [];
    for (let r = body1; r <= r2; r++) {
      const v = R.value(r, c);
      values.push(typeof v === 'number' ? v : typeof v === 'boolean' ? +v : typeof v === 'string' && v.trim() !== '' && !isNaN(+v) ? +v : isError(v) ? null : null);
    }
    series.push({ name: L.header !== null ? R.text(L.header, c) : `Series ${series.length + 1}`, values });
  }
  return { categories, series };
}

function transposeReader(read: CellReader): CellReader {
  return { value: (r, c) => read.value(c, r), text: (r, c) => read.text(c, r), isDate: (r, c) => read.isDate(c, r) };
}

/** Excel's default orientation: series follow the longer side. */
export function defaultSeriesInRows(rg: Range): boolean {
  return rg.c2 - rg.c1 > rg.r2 - rg.r1;
}

/** Pick a sensible chart for the data ("Recommended charts"). */
export function recommendChart(read: CellReader, rg: Range): SheetChartType {
  const d = chartData(read, rg, defaultSeriesInRows(rg));
  const firstCatDate = (() => { for (let r = rg.r1 + 1; r <= Math.min(rg.r2, rg.r1 + 5); r++) if (read.isDate(r, rg.c1)) return true; return false; })();
  if (firstCatDate || d.categories.length > 12) return 'line';
  if (d.series.length === 1 && d.categories.length <= 6 && d.series[0].values.every(v => v === null || v >= 0)) return 'pie';
  return 'column';
}

/** The data a sheet chart shows (a plain range, or a summary of it). */
export function dataForChart(read: CellReader, ch: { type?: SheetChartType; source: { range: Range }; seriesInRows?: boolean; categoriesFirst?: boolean; summarize?: ChartSummary; blank?: boolean; bins?: number; series?: ChartSeriesRef[] }): SheetChartData {
  if (ch.blank) return { categories: [], series: [] };
  if (ch.type === 'histogram' || ch.type === 'boxWhisker') return distributionData(read, ch as Parameters<typeof distributionData>[1]);
  if (ch.series?.length && !ch.summarize) return seriesRefData(read, ch.series, ch.type);
  return ch.summarize ? summarizeData(read, ch.source.range, ch.summarize) : chartData(read, ch.source.range, ch.seriesInRows, ch.categoriesFirst);
}

/** The cells of a one-row or one-column range, in order. */
export function rangeCells(rg: Range): [number, number][] {
  const out: [number, number][] = [];
  for (let r = rg.r1; r <= rg.r2 && out.length <= MAX_POINTS; r++) for (let c = rg.c1; c <= rg.c2; c++) out.push([r, c]);
  return out;
}

/** Chart data from series that each name their own cells (charts read from Excel files). */
export function seriesRefData(read: CellReader, refs: ChartSeriesRef[], type?: SheetChartType): SheetChartData {
  const num = (v: Value) => (typeof v === 'number' ? v : typeof v === 'boolean' ? +v : typeof v === 'string' && v.trim() !== '' && !isNaN(+v) ? +v : null);
  const series: ChartSeries[] = refs.map((s, i) => ({
    name: s.name ?? (s.nameAt ? read.text(s.nameAt.r, s.nameAt.c) : '') ?? `Series ${i + 1}`,
    values: rangeCells(s.vals).map(([r, c]) => num(read.value(r, c))),
  }));
  series.forEach((s, i) => { if (!s.name) s.name = `Series ${i + 1}`; });
  const n = Math.max(0, ...series.map(s => s.values.length));
  const catRef = refs.find(s => s.cats)?.cats;
  const cells = catRef ? rangeCells(catRef) : [];
  const categories = Array.from({ length: n }, (_, i) => (cells[i] ? read.text(cells[i][0], cells[i][1]) : String(i + 1)));
  // XY charts take their X values from the first series (as a block of columns does)
  if ((type === 'scatter' || type === 'scatterLines' || type === 'bubble') && catRef) {
    const xs = cells.map(([r, c]) => num(read.value(r, c)));
    const xName = read.text(Math.max(0, catRef.r1 - 1), catRef.c1) || 'X';
    return { categories, series: [{ name: xName, values: xs }, ...series] };
  }
  return { categories, series };
}

/** Numbers in one column of a range (below its heading), optionally grouped by another column. */
function columnNumbers(read: CellReader, rg: Range, col: number, by?: number): { name: string; groups: Map<string, number[]> } {
  const hasHeader = rg.r2 > rg.r1 && typeof read.value(rg.r1, rg.c1 + col) === 'string';
  const name = hasHeader ? read.text(rg.r1, rg.c1 + col).trim() : `Column ${col + 1}`;
  const groups = new Map<string, number[]>();
  for (let r = hasHeader ? rg.r1 + 1 : rg.r1; r <= rg.r2; r++) {
    const v = read.value(r, rg.c1 + col);
    if (typeof v !== 'number' || read.isDate(r, rg.c1 + col)) continue;
    const g = by === undefined ? name : (read.text(r, rg.c1 + by).trim() || '(Blank)');
    const arr = groups.get(g) ?? [];
    arr.push(v);
    groups.set(g, arr);
  }
  return { name, groups };
}

/**
 * Raw numbers for a histogram (binned counts) or a box and whisker chart (one box per
 * column, or per value of a grouping column). Identifier columns are never used.
 */
export function distributionData(read: CellReader, ch: { type?: SheetChartType; source: { range: Range }; seriesInRows?: boolean; summarize?: ChartSummary; bins?: number }): SheetChartData {
  const rg = tightRange(read, ch.source.range);
  let groups: { name: string; values: number[] }[];
  let valueName = '';
  if (ch.summarize) {
    const s = ch.summarize;
    const col = s.value ?? s.by;
    const by = ch.type === 'boxWhisker' && s.value !== undefined && s.by !== s.value ? s.by : undefined;
    const got = columnNumbers(read, rg, col, by);
    valueName = got.name;
    groups = [...got.groups.entries()].map(([name, values]) => ({ name, values }));
    if (by !== undefined) groups.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' }));
  } else {
    const base = chartData(read, rg, ch.seriesInRows);
    groups = base.series.filter(x => !isIdName(x.name)).map(x => ({ name: x.name, values: x.values.filter((v): v is number => v !== null) })).filter(g => g.values.length);
    valueName = groups[0]?.name ?? '';
  }
  if (ch.type === 'histogram') {
    const h = histogram(ch.summarize ? groups.flatMap(g => g.values) : groups[0]?.values ?? [], ch.bins);
    return { categories: h.labels, series: [{ name: `Count of ${valueName || 'values'}`, values: h.counts }] };
  }
  const boxes = groups.map(g => boxStats(g.values));
  return { categories: groups.map(g => g.name), series: [{ name: `Median of ${valueName || 'values'}`, values: boxes.map(b => b?.median ?? null) }], boxes };
}

/** Which columns of a range hold numbers (for offering Sum / Average / Min / Max). */
export function numericColumns(read: CellReader, rg0: Range): boolean[] {
  const rg = tightRange(read, rg0);
  const out: boolean[] = [];
  for (let c = rg.c1; c <= rg.c2; c++) {
    let nums = 0, other = 0;
    for (let r = rg.r1 + 1; r <= Math.min(rg.r2, rg.r1 + 300); r++) { const v = read.value(r, c); if (typeof v === 'number' && !read.isDate(r, c)) nums++; else if (v !== null && v !== '') other++; }
    out.push(nums > 0 && nums >= other);
  }
  return out;
}
