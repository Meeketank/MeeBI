// Turns a cell range into chart series the way Excel does: a text header row
// becomes series names, a text/date first column becomes the categories, and
// every other column (or row, when series are in rows) is a series.

import type { Range, Value, SheetChartType } from './types';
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

export function chartData(read: CellReader, rg: Range, seriesInRows = false): SheetChartData {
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
