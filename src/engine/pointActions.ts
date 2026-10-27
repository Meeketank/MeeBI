// What a click on a data point can do besides filtering the page, like Tableau's tooltip
// actions: keep only that item in the visual, exclude it, or open a web address built from it.

import type { FieldRef, Visual, VisualFilter } from './types';

const sameField = (a: FieldRef, b: FieldRef) => a.table === b.table && a.column === b.column && a.measure === b.measure && (a.dateLevel ?? '') === (b.dateLevel ?? '');

/** A visual's own filters on `field` that a person set (not the ones its rows or slicers set). */
const ownOn = (f: VisualFilter, field: FieldRef) => sameField(f.field, field) && !f.group && !f.slicer && !f.axis;

/** Keep only the clicked item: a filter per field of the point (any earlier one on that field is replaced). */
export function keepOnly(v: Visual, point: VisualFilter[]): Visual {
  const fields = point.filter(p => p.values?.length);
  if (!fields.length) return v;
  const rest = v.filters.filter(f => !fields.some(p => ownOn(f, p.field)));
  return { ...v, filters: [...rest, ...fields.map(p => ({ field: p.field, values: [...p.values!] }))] };
}

/**
 * The field a click excludes: the innermost axis field of the point (the bar or slice itself),
 * or its legend item when the point has no axis field.
 */
export function excludeField(v: Visual, point: VisualFilter[]): VisualFilter | undefined {
  const withValues = point.filter(p => p.values?.length);
  const onAxis = withValues.filter(p => v.category.some(c => sameField(c, p.field)));
  return onAxis[onAxis.length - 1] ?? withValues[0];
}

/**
 * Exclude the clicked item. A visual filter keeps a list of items, so this keeps every item that is
 * there now except the clicked one (`allKeys`: the field's items under the visual's filters).
 */
export function excludeItem(v: Visual, point: VisualFilter[], allKeys: string[]): Visual {
  const hit = excludeField(v, point);
  if (!hit?.values?.length) return v;
  const drop = new Set(hit.values);
  const prev = v.filters.find(f => ownOn(f, hit.field) && f.values);
  const keep = (prev?.values ?? allKeys).filter(k => !drop.has(k));
  const rest = v.filters.filter(f => !ownOn(f, hit.field));
  return { ...v, filters: [...rest, { field: hit.field, values: keep }] };
}

/**
 * A web address for a data point from a template such as https://example.com/search?q={value}.
 * {value} is the clicked item's name; {Field name} is the item of that field. Only http, https and
 * mailto addresses are opened.
 */
export function pointUrl(template: string, label: string, named: Record<string, string>): string | null {
  const lower = Object.fromEntries(Object.entries(named).map(([k, x]) => [k.toLowerCase(), x]));
  const url = template.trim().replace(/\{([^{}]+)\}/g, (_m, name: string) => {
    const k = name.trim().toLowerCase();
    const x = k === 'value' ? label : lower[k];
    return encodeURIComponent(x ?? '');
  });
  return /^(https?:\/\/|mailto:)/i.test(url) ? url : null;
}
