// The "Table calculation" items in a value's menu on a report visual (running total, percent of
// total, difference, rank, moving average). The maths is in engine/tableCalc.ts.

import type { FieldRef, TableCalc, Visual, VisualType } from '../../engine/types';
import { TABLE_CALC_KINDS, TABLE_CALC_LABEL } from '../../engine/tableCalc';
import { askText } from '../ask';
import type { MenuItem } from '../common';

/** Visuals whose values can carry a table calculation: the ones drawn from grouped rows. */
export const TABLE_CALC_TYPES: VisualType[] = [
  'bar', 'column', 'stackedBar', 'stackedColumn', 'percentColumn', 'percentBar', 'line', 'area', 'stackedArea', 'percentArea',
  'combo', 'comboStacked', 'pie', 'donut', 'treemap', 'funnel', 'waterfall', 'table', 'heatmap', 'radar', 'ribbon', 'bullet', 'filledMap',
];

export const supportsTableCalc = (v: Visual) => TABLE_CALC_TYPES.includes(v.type) && v.category.length > 0;

/** The menu items for value `i` of `fields`. */
export function tableCalcItems(fields: FieldRef[], i: number, onChange: (fields: FieldRef[]) => void): MenuItem[] {
  const f = fields[i];
  const set = (calc?: TableCalc) => onChange(fields.map((x, j) => (j === i ? { ...x, calc, label: undefined } : x)));
  return [
    { header: 'Table calculation' },
    { label: 'None (the value itself)', checked: !f.calc, onClick: () => set(undefined) },
    ...TABLE_CALC_KINDS.map(kind => ({
      label: kind === 'movingAvg' && f.calc?.kind === kind ? `${TABLE_CALC_LABEL[kind]} (${f.calc.n ?? 3} rows)…` : kind === 'movingAvg' ? `${TABLE_CALC_LABEL[kind]}…` : TABLE_CALC_LABEL[kind],
      checked: f.calc?.kind === kind,
      onClick: async () => {
        if (kind !== 'movingAvg') { set({ kind }); return; }
        const n = await askText('Average over how many rows (this one and the ones before it)?', String(f.calc?.n ?? 3));
        if (n === null) return;
        const w = Math.round(Number(n));
        set({ kind, n: Number.isFinite(w) && w >= 2 ? Math.min(w, 100) : 3 });
      },
    })),
  ];
}
