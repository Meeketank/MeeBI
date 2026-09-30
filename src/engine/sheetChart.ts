// Turns a cell range into chart series the way Excel does: a text header row
// becomes series names, a text/date first column becomes the categories, and
// every other column (or row, when series are in rows) is a series.

import type { Range, Value, SheetChartType, SummarizeFn } from './types';
import { isError } from './types';

export interface ChartSeries { name: string; values: (number | null)[] }
export interface SheetChartData { categories: string[]; series: ChartSeries[] }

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
export function summarizeData(read: CellReader, rg0: Range, s: { by: number; value?: number; fn: SummarizeFn }, maxBars = 25): SheetChartData {
  const rg = tightRange(read, rg0);
  const byC = rg.c1 + s.by, valC = s.value !== undefined ? rg.c1 + s.value : undefined;
  const head = read.value(rg.r1, byC);
  const hasHeader = typeof head === 'string' && rg.r2 > rg.r1;
  const groups = new Map<string, { label: string; vals: number[]; n: number; distinct: Set<string> }>();
  for (let r = hasHeader ? rg.r1 + 1 : rg.r1; r <= rg.r2; r++) {
    const kv = read.value(r, byC);
    const label = kv === null || kv === '' ? '(Blank)' : read.text(r, byC).trim() || String(kv);
    const key = label.toLowerCase();
    const g = groups.get(key) ?? { label, vals: [], n: 0, distinct: new Set<string>() };
    g.n++;
    if (valC !== undefined) { const v = read.value(r, valC); if (typeof v === 'number') g.vals.push(v); if (v !== null && v !== '') g.distinct.add(String(v)); }
    groups.set(key, g);
  }
  const agg = (g: { vals: number[]; n: number; distinct: Set<string> }): number | null => {
    switch (s.fn) {
      case 'count': return valC === undefined ? g.n : g.vals.length;
      case 'countDistinct': return g.distinct.size;
      case 'sum': return g.vals.reduce((a, b) => a + b, 0);
      case 'avg': return g.vals.length ? g.vals.reduce((a, b) => a + b, 0) / g.vals.length : null;
      case 'min': return g.vals.length ? Math.min(...g.vals) : null;
      case 'max': return g.vals.length ? Math.max(...g.vals) : null;
    }
  };
  let rows = [...groups.values()].map(g => ({ label: g.label, v: agg(g) })).sort((a, b) => (b.v ?? -Infinity) - (a.v ?? -Infinity));
  if (rows.length > maxBars && (s.fn === 'count' || s.fn === 'sum' || s.fn === 'countDistinct')) {
    const rest = rows.slice(maxBars - 1);
    rows = [...rows.slice(0, maxBars - 1), { label: `Other (${rest.length})`, v: rest.reduce((a, b) => a + (b.v ?? 0), 0) }];
  } else rows = rows.slice(0, Math.max(maxBars, 60));
  const byName = hasHeader ? String(head) : 'values';
  const valName = valC !== undefined ? read.text(rg.r1, valC).trim() || 'value' : 'rows';
  const name = s.fn === 'count' && valC === undefined ? `Count of ${byName}` : `${SUMMARIZE_LABEL[s.fn]} of ${valName}`;
  return { categories: rows.map(r => r.label), series: [{ name, values: rows.map(r => r.v) }] };
}

/**
 * Decide how to chart a selection: plain series (numbers laid out like a table) or a summary
 * (a text column with repeated values → count per value, or sum of a number column per value).
 */
export function suggestSummary(read: CellReader, rg0: Range): { by: number; value?: number; fn: SummarizeFn } | null {
  const rg = tightRange(read, rg0);
  const body1 = rg.r2 > rg.r1 && typeof read.value(rg.r1, rg.c1) === 'string' ? rg.r1 + 1 : rg.r1;
  const n = rg.r2 - body1 + 1;
  if (n < 2) return null;
  const cols = rg.c2 - rg.c1 + 1;
  const kind = (c: number) => {
    let nums = 0, texts = 0; const seen = new Set<string>();
    for (let r = body1; r <= Math.min(rg.r2, body1 + 2000); r++) { const v = read.value(r, c); if (typeof v === 'number' && !read.isDate(r, c)) nums++; else if (v !== null && v !== '') { texts++; seen.add(read.text(r, c).toLowerCase()); } }
    return { nums, texts, distinct: seen.size };
  };
  const k = Array.from({ length: cols }, (_, i) => kind(rg.c1 + i));
  const byIdx = k.findIndex(x => x.texts > x.nums);
  const numIdx = k.findIndex(x => x.nums > x.texts);
  if (byIdx < 0) return null;
  const repeats = k[byIdx].distinct < k[byIdx].texts * 0.8;     // identical values appear more than once
  if (numIdx < 0) return { by: byIdx, fn: 'count' };             // only text: count per value
  if (repeats) return { by: byIdx, value: numIdx, fn: 'sum' };    // text + numbers with repeats: total per value
  return null;                                                      // a normal label + numbers table
}

export function chartData(read: CellReader, rg: Range, seriesInRows = false): SheetChartData {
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
  let hasCats = false;
  if (box.c2 > box.c1) {
    const corner = R.value(box.r1, box.c1);
    if (hasHeader && (corner === null || corner === '')) hasCats = true;
    for (let r = body1; r <= r2 && !hasCats; r++) { const v = R.value(r, box.c1); if (isText(v) || R.isDate(r, box.c1)) hasCats = true; }
  }
  const firstSeriesCol = hasCats ? box.c1 + 1 : box.c1;
  const categories: string[] = [];
  for (let r = body1; r <= r2; r++) categories.push(hasCats ? R.text(r, box.c1) : String(r - body1 + 1));
  const series: ChartSeries[] = [];
  for (let c = firstSeriesCol; c <= box.c2; c++) {
    const values: (number | null)[] = [];
    for (let r = body1; r <= r2; r++) {
      const v = R.value(r, c);
      values.push(typeof v === 'number' ? v : typeof v === 'boolean' ? +v : typeof v === 'string' && v.trim() !== '' && !isNaN(+v) ? +v : isError(v) ? null : null);
    }
    series.push({ name: hasHeader ? R.text(box.r1, c) : `Series ${series.length + 1}`, values });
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
export function dataForChart(read: CellReader, ch: { source: { range: Range }; seriesInRows?: boolean; summarize?: { by: number; value?: number; fn: SummarizeFn } }): SheetChartData {
  return ch.summarize ? summarizeData(read, ch.source.range, ch.summarize) : chartData(read, ch.source.range, ch.seriesInRows);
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
