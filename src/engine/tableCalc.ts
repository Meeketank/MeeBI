// Table calculations for report visuals, like Tableau's quick table calculations and Power BI's
// visual calculations: a value is worked out again from the rows the visual already shows
// (running total, share of the total, change from the row before, rank, moving average).
//
// They run after the query, along the order the visual draws its rows. Rows are worked out
// separately for each legend item and, on an axis with several levels (or small multiples),
// within each parent, so a running total starts again for every region or every small chart.
// Percent of total is the share of everything the visual shows.

import type { FieldRef, Value, TableCalc, TableCalcKind } from './types';
import type { QueryResult, QueryRow } from './query';

export const TABLE_CALC_LABEL: Record<TableCalcKind, string> = {
  runningTotal: 'Running total',
  pctTotal: 'Percent of total',
  pctRunningTotal: 'Running percent of total',
  difference: 'Difference from previous',
  pctDifference: 'Percent change from previous',
  rank: 'Rank',
  movingAvg: 'Moving average',
};

/** What each table calculation does, in one line (shown in menus and in the answer evidence). */
export const TABLE_CALC_HELP: Record<TableCalcKind, string> = {
  runningTotal: 'Adds each value to the ones before it.',
  pctTotal: 'Each value as a share of the total of everything shown.',
  pctRunningTotal: 'The running total as a share of the total (a Pareto line).',
  difference: 'Each value minus the one before it.',
  pctDifference: 'How much each value changed from the one before it, in percent.',
  rank: 'Where each value ranks, 1 being the largest.',
  movingAvg: 'The average of this value and the ones just before it.',
};

export const TABLE_CALC_KINDS = Object.keys(TABLE_CALC_LABEL) as TableCalcKind[];

/** True when the result of this table calculation is a percentage. */
export const isPercentCalc = (c?: TableCalc) => !!c && (c.kind === 'pctTotal' || c.kind === 'pctRunningTotal' || c.kind === 'pctDifference');

/** The label of a value with a table calculation, e.g. "Running total of Sales". */
export function tableCalcLabel(c: TableCalc, base: string): string {
  if (c.kind === 'movingAvg') return `Moving average (${windowOf(c)}) of ${base}`;
  if (c.kind === 'rank') return `Rank of ${base}`;
  return `${TABLE_CALC_LABEL[c.kind]} of ${base}`;
}

const windowOf = (c: TableCalc) => Math.max(2, Math.min(100, Math.round(c.n ?? 3)));

/** The same values without their table calculations: what the query itself has to work out. */
export function withoutTableCalcs(values: FieldRef[]): FieldRef[] {
  return values.map(v => (v.calc ? stripCalc(v) : v));
}

function stripCalc(v: FieldRef): FieldRef {
  const { calc, ...rest } = v;
  void calc;
  return rest;
}

export const hasTableCalcs = (values: FieldRef[]) => values.some(v => !!v.calc);

const num = (x: Value | undefined): number | null => (typeof x === 'number' && Number.isFinite(x) ? x : null);

/** The rows that are worked out together: one group per legend item and per parent level. */
function partitions(rows: QueryRow[]): number[][] {
  const groups = new Map<string, number[]>();
  rows.forEach((r, i) => {
    const parent = r.keys.slice(0, -1).map(k => k.key);
    const k = JSON.stringify([parent, r.series?.key ?? null]);
    const g = groups.get(k);
    if (g) g.push(i); else groups.set(k, [i]);
  });
  return [...groups.values()];
}

/** Work out the table calculations of `values` on a query result (which was run without them). */
export function applyTableCalcs(res: QueryResult, values: FieldRef[]): QueryResult {
  if (!hasTableCalcs(values) || res.error) return res;
  const rows = res.rows.map(r => ({ ...r, values: r.values.slice() }));
  const totals = res.totals.slice();
  const parts = partitions(rows);
  values.forEach((v, j) => {
    const c = v.calc;
    if (!c) return;
    const raw = res.rows.map(r => num(r.values[j]));
    const out: (number | null)[] = raw.slice();
    if (c.kind === 'pctTotal' || c.kind === 'pctRunningTotal') {
      // the grand total of what is shown: the query's total when it has one, else the sum of the rows
      const shown = raw.reduce<number>((a, x) => a + (x ?? 0), 0);
      const grand = num(res.totals[j]) ?? shown;
      const whole = c.kind === 'pctTotal' ? grand : shown;
      if (c.kind === 'pctTotal') raw.forEach((x, i) => { out[i] = x === null || !whole ? null : x / whole; });
      else for (const p of parts) {
        const partTotal = p.reduce((a, i) => a + (raw[i] ?? 0), 0);
        let run = 0;
        for (const i of p) { run += raw[i] ?? 0; out[i] = partTotal ? run / partTotal : null; }
      }
      totals[j] = whole ? 1 : null;
    } else {
      for (const p of parts) {
        if (c.kind === 'runningTotal') {
          let run = 0;
          for (const i of p) { if (raw[i] !== null) run += raw[i]!; out[i] = run; }
        } else if (c.kind === 'difference' || c.kind === 'pctDifference') {
          p.forEach((i, k) => {
            const prev = k > 0 ? raw[p[k - 1]] : null;
            const cur = raw[i];
            if (cur === null || prev === null) { out[i] = null; return; }
            out[i] = c.kind === 'difference' ? cur - prev : prev === 0 ? null : (cur - prev) / Math.abs(prev);
          });
        } else if (c.kind === 'rank') {
          const sorted = p.filter(i => raw[i] !== null).map(i => raw[i]!).sort((a, b) => b - a);
          for (const i of p) out[i] = raw[i] === null ? null : sorted.indexOf(raw[i]!) + 1;
        } else if (c.kind === 'movingAvg') {
          const n = windowOf(c);
          p.forEach((i, k) => {
            if (raw[i] === null) { out[i] = null; return; }
            const win = p.slice(Math.max(0, k - n + 1), k + 1).map(x => raw[x]).filter((x): x is number => x !== null);
            out[i] = win.reduce((a, x) => a + x, 0) / win.length;
          });
        }
      }
      // a running total ends at the grand total; the others have no single total
      totals[j] = c.kind === 'runningTotal' ? res.totals[j] : null;
    }
    rows.forEach((r, i) => { r.values[j] = out[i]; });
  });
  return { ...res, rows, totals };
}
