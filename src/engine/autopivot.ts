// Auto pivots: builds the pivot tables an analyst would make first, from what
// the data understanding found — counts across ordered buckets and yes/no
// flags, a summary per main group with the right averages, a cross-tab of the
// two best groups, a leaderboard of the main names, and a month-by-month view.

import type { FieldRef, PivotDef, Workbook } from './types';
import type { Model } from './model';
import { analyzeModel } from './recommend';
import { newId } from './address';

export interface PivotPlan { def: PivotDef; why: string }

export function recommendPivots(wb: Workbook, model: Model, tableId?: string): PivotPlan[] {
  const a = analyzeModel(wb, model, tableId);
  if (!a) return [];
  const { F, count, averages, small, buckets, entities, monthRef, values, main } = a;
  const plans: PivotPlan[] = [];
  const base = (name: string, rows: FieldRef[], cols: FieldRef[], vals: FieldRef[], extra: Partial<PivotDef> = {}): PivotDef => ({
    id: newId('pv'), name, tableId: F.id, rows, cols, values: vals, filters: [], showRowTotals: true, showColTotals: true, showSubtotals: true, valueDisplay: 'raw', ...extra,
  });
  const mainRef = main && !main.measure ? main.ref : count.ref;
  const mainLabel = main && !main.measure ? main.label : count.label;
  const extras = [...averages.slice(0, 2), ...values.filter(v => v !== main && v !== count && !v.measure && v.ref.agg === 'sum').slice(0, 2)].map(v => v.ref);
  const flag = small.find(d => d.profile?.role === 'flag');
  const cats = small.filter(d => d.profile?.role === 'category');

  if (buckets[0]) {
    const across = flag ?? cats.find(c => c.distinct <= 6);
    plans.push({ def: base(`${count.label} by ${buckets[0].label}${across ? ` and ${across.label}` : ''}`, [buckets[0].ref], across ? [across.ref] : [], [count.ref]), why: `${buckets[0].label} is an ordered grouping, so it reads best in order with counts.` });
  }
  if (cats[0]) {
    plans.push({ def: base(`${cats[0].label} summary`, [cats[0].ref], [], [mainRef, ...extras.filter(r => r !== mainRef)].slice(0, 4)), why: `${cats[0].label} is the most useful way to split the data; numbers are totalled or averaged as fits each one.` });
  }
  const second = cats[1] ?? flag;
  if (cats[0] && second && second.distinct <= 10) {
    plans.push({ def: base(`${cats[0].label} × ${second.label}`, [cats[0].ref], [second.ref], [mainRef]), why: `How ${second.label} splits within each ${cats[0].label}.` });
    plans.push({ def: base(`${cats[0].label} × ${second.label} (% of row)`, [cats[0].ref], [second.ref], [mainRef], { valueDisplay: 'pctRow' }), why: `The same cross-tab as shares, to compare mixes.` });
  }
  if (entities[0]) {
    plans.push({ def: base(`${entities[0].label} list`, [entities[0].ref], [], [mainRef, ...extras.filter(r => r !== mainRef)].slice(0, 3), { showSubtotals: false }), why: `Every ${entities[0].label} with its numbers.` });
  }
  if (monthRef) {
    const by = cats[0] && cats[0].distinct <= 8 ? [cats[0].ref] : [];
    plans.push({ def: base(`${mainLabel} by month`, [monthRef], by, [mainRef]), why: `Month by month, by ${a.dateCol?.name}.` });
  }
  if (!plans.length && values.length) {
    // nothing to group by: one row of totals
    plans.push({ def: base(`${F.name} totals`, [], [], values.slice(0, 4).filter(v => !v.measure).map(v => v.ref)), why: 'Headline totals.' });
  }
  return plans;
}
