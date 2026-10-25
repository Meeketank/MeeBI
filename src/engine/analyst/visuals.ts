// Picks the chart that fits each result table, and says why in one line. The choice comes from
// the shape of the numbers, never from the dataset: labels in time order get a line, shares
// that add to 100% get a stacked bar, a grid of numbers across two things gets a heatmap,
// gaps that run both ways get bars either side of zero, a list of rows with two measures gets
// a scatter, and groups compared on one number get ranked bars.

import type { Cell, ChartKind, ResultTable } from './types';

const isNum = (c: Cell) => typeof c === 'number' && isFinite(c);
const MONTH = /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s*'?\d{2,4}$/i;
const PERIOD = /^((19|20)\d\d)([-/ ]?(0?[1-9]|1[0-2]|q[1-4]|h[12]))?$|^(fy\s*)?(19|20)?\d\d(-\d\d)?$|^q[1-4]\s*(19|20)\d\d$/i;
const COUNT_HEAD = /^(people|rows|headcount|employees|staff|orders|customers|count|records|n|number|machines|items|units|left|leavers|joined|stayed)\b/i;

/** Labels that run in time order (years, months, quarters). */
export function isTimeLabels(labels: Cell[]): boolean {
  const ls = labels.filter(l => l !== null && l !== '').map(l => String(l).trim());
  return ls.length >= 3 && ls.every(l => PERIOD.test(l) || MONTH.test(l));
}

/** Labels that are bands in a natural order (Low, Middle, High; 0 to 2, 3 to 5; 1, 2, 3, 4). */
function isOrderedBands(labels: Cell[]): boolean {
  const ls = labels.map(l => String(l ?? '').trim());
  if (ls.length < 2) return false;
  if (ls.every(l => /^-?\d+(\.\d+)?$/.test(l))) return true;
  return ls.every(l => /^(low|middle|mid|medium|high|very\s+(low|high)|bottom|second|third|top|band\s*\d|\d[\d,.]*\s*(to|-)\s*\d)/i.test(l));
}

function numericCols(t: ResultTable): number[] {
  const out: number[] = [];
  for (let k = 0; k < t.headers.length; k++) {
    const vals = t.rows.map(r => r[k]).filter(v => v !== null && v !== undefined && v !== '');
    if (vals.length && vals.filter(isNum).length >= vals.length * 0.9) out.push(k);
  }
  return out;
}

/** Columns that are shares of the same whole: per row they add to about 100%. */
function shareCols(t: ResultTable): number[] {
  const cand = t.headers.map((h, k) => ({ h, k })).filter(({ h, k }) => /^%\s|^share\s|\bshare$/i.test(h) || (t.formats?.[k]?.includes('%') && /^%/.test(h))).map(x => x.k);
  if (cand.length < 2) return [];
  const ok = t.rows.filter(r => { const s = cand.reduce((a, k) => a + (isNum(r[k]) ? (r[k] as number) : 0), 0); return Math.abs(s - 1) <= 0.03 || Math.abs(s - 100) <= 3; });
  return ok.length >= Math.max(2, t.rows.length * 0.9) ? cand : [];
}

const WHY: Record<ChartKind, string> = {
  line: 'A line, because the labels run in time order and the question is how it moved.',
  stacked: 'A 100% stacked bar, because each row splits into shares that add up to 100%, so the mix can be compared row by row.',
  heatmap: 'A heatmap, because the table crosses two things; the colour shows at a glance which combinations run high or low.',
  scatter: 'A scatter, one dot per row, because the question is about two measures together; dots far from the crowd are the ones to look at.',
  diverging: 'Bars either side of zero, because the values are gaps that run both ways; the side shows the direction and the length shows the size.',
  bar: 'Ranked bars, because the question compares groups on one number; the longest bar is the answer and the order shows the rest.',
  column: 'Columns in their natural order, because the groups are bands that run low to high; the slope across them shows the pattern.',
};

/** Give a table the chart that fits it (or leave it without one when a chart would not help), and say why. */
export function fitVisual(t: ResultTable): ResultTable {
  if (t.rows.length < 2) return t;
  const nums = numericCols(t);
  const label = t.chart?.label ?? t.headers.findIndex((_, k) => !nums.includes(k));
  if (label < 0) return t;
  const labels = t.rows.map(r => r[label]);
  const values = nums.filter(k => k !== label);
  if (!values.length) return t;
  // the same number on every row: a chart would show nothing
  const flat = (k: number) => new Set(t.rows.map(r => r[k]).filter(isNum)).size <= 1;
  if (!t.chart && values.every(flat)) return t;
  if (t.chart && t.chart.type !== 'line' && flat(t.chart.value) && !(t.chart.also ?? []).length) { delete t.chart; return t; }
  const set = (type: ChartKind, value: number, also?: number[]) => { t.chart = { label, value, type, ...(also?.length ? { also } : {}), why: t.chart?.why ?? WHY[type] }; };
  const c = t.chart;
  if (c?.type === 'heatmap' || c?.type === 'scatter' || c?.type === 'stacked') { c.why ??= WHY[c.type]; return t; }
  // time: a line
  if (isTimeLabels(labels) && (c?.type === 'line' || !c)) {
    const v = c?.value ?? values.find(k => !COUNT_HEAD.test(t.headers[k])) ?? values[0];
    set('line', v, c?.also);
    return t;
  }
  // shares of a whole: a 100% stacked bar
  const shares = shareCols(t);
  if (shares.length >= 2 && shares.length <= 8) { set('stacked', shares[0], shares.slice(1)); return t; }
  // a grid of the same kind of number across columns named "(group)": a heatmap
  // the same measure for several groups: the words before "(" match and the format matches
  const baseOf = (k: number) => /^(.*?)\s*\(.+\)\s*$/.exec(t.headers[k])?.[1].toLowerCase();
  const sameAs = (k: number, j: number) => baseOf(k) !== undefined && baseOf(k) === baseOf(j) && (t.formats?.[k] ?? '') === (t.formats?.[j] ?? '');
  const firstGrid = values.find(k => baseOf(k) !== undefined);
  const grid = firstGrid === undefined ? [] : values.filter(k => sameAs(k, firstGrid));
  if (grid.length >= 3 && t.rows.length >= 3) { set('heatmap', grid[0], grid.slice(1)); return t; }
  if (c) {
    const vals = t.rows.map(r => r[c.value]).filter(isNum) as number[];
    if (!c.also?.length && vals.some(v => v < 0) && vals.some(v => v > 0)) { set('diverging', c.value); return t; }
    if (c.type === 'column' && !isOrderedBands(labels) && t.rows.length > 6) { set('bar', c.value, c.also); return t; }
    c.why ??= WHY[c.type === 'column' ? 'column' : c.type === 'line' ? 'line' : 'bar'];
    return t;
  }
  // a key-value list (Item, Value) mixes units: it stays a table
  if (/^(item|measure|metric|step|check|what|field|column|question|assumption|setting|input)s?$/i.test(t.headers[label].trim())) return t;
  const distinctLabels = new Set(labels.map(String)).size;
  const idLike = /^row$|\b(id|number|no|code|key|ref)\b|[a-z](Id|ID|Number|No)$/.test(t.headers[label]) && distinctLabels === t.rows.length && t.rows.length > 8;
  // a list of rows (people, orders) with two measures that spread out: a scatter
  const spread = values.filter(k => new Set(t.rows.map(r => r[k]).filter(isNum)).size >= 8 && !COUNT_HEAD.test(t.headers[k]));
  if (idLike || distinctLabels > 25) {
    if (t.rows.length >= 8 && spread.length >= 2) set('scatter', spread[0], [spread[1]]);
    return t;
  }
  // the same number for two or three groups side by side ("Average pay (Male)", "Average pay (Female)"): grouped bars
  const side = grid;
  if (side.length >= 2 && side.length <= 3) {
    t.chart = { label, value: side[0], also: side.slice(1), type: isOrderedBands(labels) ? 'column' : 'bar', why: 'Bars side by side, because the question compares the same number for each group within every row; the gap between neighbouring bars is the answer.' };
    return t;
  }
  // groups on one number: ranked bars (or columns for ordered bands)
  const v = values.find(k => !COUNT_HEAD.test(t.headers[k])) ?? values[0];
  const vals = t.rows.map(r => r[v]).filter(isNum) as number[];
  set(vals.some(x => x < 0) && vals.some(x => x > 0) ? 'diverging' : isOrderedBands(labels) ? 'column' : 'bar', v);
  return t;
}
