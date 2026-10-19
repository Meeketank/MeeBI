// Data model extras that close the gap with Power BI: hierarchies (drill from one level to the
// next), field parameters (a viewer picks which field a visual shows), perspectives (the part
// of the model a group of people needs), calculated tables (a DAX table written to a sheet) and
// the roles used for row-level security. Everything works from column meaning, on any data.

import { isError, type FieldRef, type Hierarchy, type Raw, type Visual, type VisualFilter, type Workbook, type FieldParameter, type Perspective } from './types';
import { keyOf, type Model } from './model';

// Hierarchies

export const hierarchyById = (wb: Workbook, id?: string): Hierarchy | undefined => (id ? wb.hierarchies?.find(h => h.id === id) : undefined);

/** The fields of a hierarchy, top level first. */
export function hierarchyFields(h: Hierarchy): FieldRef[] {
  return h.levels.map(column => ({ table: h.tableId, column, hier: h.id }));
}

/**
 * Drilling a hierarchy on a visual: after picking `path` (one key per level, from the top), the
 * visual shows the next level, filtered to what was picked. `more` says whether it can go deeper.
 */
export function drillHierarchy(wb: Workbook, cat: FieldRef, path: string[]): { category: FieldRef; filters: VisualFilter[]; more: boolean } | null {
  const h = hierarchyById(wb, cat.hier);
  if (!h || !h.levels.length) return null;
  const top = Math.max(0, h.levels.findIndex(l => l.toLowerCase() === (cat.column ?? '').toLowerCase()));
  const depth = Math.min(top + path.length, h.levels.length - 1);
  const filters: VisualFilter[] = path.slice(0, depth - top).map((key, i) => ({ field: { table: h.tableId, column: h.levels[top + i] }, values: [key] }));
  return { category: { ...cat, column: h.levels[depth], label: undefined }, filters, more: depth < h.levels.length - 1 };
}

/**
 * Natural hierarchies in the data: text columns where each value of one belongs to a single value
 * of another with fewer values (Category, Subcategory, Product; Country, State, City).
 */
export function suggestHierarchies(model: Model): { tableId: string; name: string; levels: string[] }[] {
  const out: { tableId: string; name: string; levels: string[] }[] = [];
  for (const t of model.wb.tables) {
    const ds = model.dataset(t.id);
    if (!ds || ds.rowCount < 4) continue;
    const cols = ds.headers.map((h, i) => ({ h, i, keys: ds.cols[i].map(v => keyOf(v, 'text').key) }))
      .filter(c => ds.types[c.i] === 'text')
      .map(c => ({ ...c, n: new Set(c.keys).size }))
      .filter(c => c.n >= 2 && c.n < ds.rowCount * 0.95);
    // parent of each column: the column with the fewest values above it that it always sits under
    const parent = new Map<number, number>();
    for (const child of cols) {
      let best: typeof cols[number] | undefined;
      for (const p of cols) {
        if (p.i === child.i || p.n >= child.n) continue;
        const seen = new Map<string, string>();
        let ok = true;
        for (let r = 0; r < ds.rowCount && ok; r++) { const k = child.keys[r], pk = p.keys[r]; const had = seen.get(k); if (had === undefined) seen.set(k, pk); else if (had !== pk) ok = false; }
        if (ok && (!best || p.n > best.n)) best = p;
      }
      if (best) parent.set(child.i, best.i);
    }
    const children = new Map<number, number[]>();
    for (const [c, p] of parent) (children.get(p) ?? children.set(p, []).get(p)!).push(c);
    for (const root of cols.filter(c => !parent.has(c.i) && children.has(c.i))) {
      const levels = [root.i];
      for (let at = root.i; children.get(at)?.length;) {
        const next = children.get(at)!.map(i => cols.find(c => c.i === i)!).sort((a, b) => a.n - b.n)[0];
        levels.push(next.i); at = next.i;
      }
      const names = levels.map(i => ds.headers[i]);
      if (!model.wb.hierarchies?.some(h => h.tableId === t.id && h.levels.join('|').toLowerCase() === names.join('|').toLowerCase())) out.push({ tableId: t.id, name: `${names[0]} hierarchy`, levels: names });
    }
  }
  return out;
}

// Field parameters

/** The field a parameter currently stands for. */
export function pickedField(p: FieldParameter): FieldRef | undefined {
  return p.fields[Math.min(Math.max(0, p.pick ?? 0), p.fields.length - 1)];
}

const swap = (wb: Workbook, f: FieldRef): FieldRef => {
  if (!f.param) return f;
  const p = wb.fieldParams?.find(x => x.id === f.param);
  const picked = p && pickedField(p);
  return picked ? { ...picked, ...(f.label ? { label: f.label } : {}) } : f;
};

/** A visual with every field parameter replaced by the field picked in it. */
export function resolveParams<V extends Pick<Visual, 'category' | 'values'> & Partial<Pick<Visual, 'series' | 'secondary' | 'multiples'>>>(v: V, wb: Workbook): V {
  const has = (f?: FieldRef) => !!f?.param;
  if (!v.category.some(has) && !v.values.some(has) && !has(v.series) && !(v.secondary ?? []).some(has) && !has(v.multiples)) return v;
  return {
    ...v,
    category: v.category.map(f => swap(wb, f)),
    values: v.values.map(f => swap(wb, f)),
    ...(v.series ? { series: swap(wb, v.series) } : {}),
    ...(v.secondary ? { secondary: v.secondary.map(f => swap(wb, f)) } : {}),
    ...(v.multiples ? { multiples: swap(wb, v.multiples) } : {}),
  };
}

/** The field parameters a visual uses. */
export function paramsIn(v: Pick<Visual, 'category' | 'values'> & Partial<Pick<Visual, 'series' | 'secondary'>>, wb: Workbook): FieldParameter[] {
  const ids = new Set([...v.category, ...v.values, ...(v.series ? [v.series] : []), ...(v.secondary ?? [])].map(f => f.param).filter(Boolean));
  return (wb.fieldParams ?? []).filter(p => ids.has(p.id));
}

// Perspectives

/** What a perspective shows: empty lists mean every table or every measure. */
export function perspectiveScope(wb: Workbook, id?: string): { table: (tid: string) => boolean; measure: (mid: string, tid: string) => boolean } {
  const p: Perspective | undefined = id ? wb.perspectives?.find(x => x.id === id) : undefined;
  if (!p) return { table: () => true, measure: () => true };
  const tables = new Set(p.tables), measures = new Set(p.measures);
  return {
    table: tid => !tables.size || tables.has(tid),
    measure: (mid, tid) => (measures.size ? measures.has(mid) : !tables.size || tables.has(tid)),
  };
}

// Calculated tables

/** A DAX table expression as a grid with a heading row, ready to write to a sheet. */
export function calcTableGrid(model: Model, dax: string): { grid: Raw[][]; formats: Record<string, string | undefined> } | { error: string } {
  const t = model.evalTable(dax);
  if (isError(t)) return { error: t.detail || t.code };
  const used = new Map<string, number>();
  const heads = t.cols.map(c => {
    const base = c.column || 'Value';
    const n = (used.get(base.toLowerCase()) ?? 0) + 1;
    used.set(base.toLowerCase(), n);
    return n > 1 ? `${base} ${n}` : base;
  });
  const formats: Record<string, string | undefined> = {};
  t.cols.forEach((c, j) => { if (c.table) { const col = model.column(c.table, c.source ?? c.column); if (col) formats[heads[j].toLowerCase()] = col.ds.formats[col.idx]; } });
  // the days of CALENDAR / CALENDARAUTO are date serials: shown and typed as dates, so the table can be the date table
  t.cols.forEach((c, j) => {
    const k = heads[j].toLowerCase();
    if (formats[k] || !/date/i.test(heads[j]) || !t.rows.length) return;
    if (t.rows.every(r => typeof r[j] === 'number' && Number.isInteger(r[j]) && (r[j] as number) > 0 && (r[j] as number) < 2958466)) formats[k] = 'dd-mm-yyyy';
  });
  const grid: Raw[][] = [heads, ...t.rows.map(r => r.map(v => (isError(v) ? v.code : v) as Raw))];
  return { grid, formats };
}

// Roles

/** A role filter in plain words: Customers[Region] = "North" reads "Region is North". */
export function describeRoleFilter(dax: string): string {
  const m = /^\s*'?[^'[]*'?\[([^\]]+)\]\s*(=|<>|>=|<=|>|<)\s*(.+?)\s*$/.exec(dax);
  if (!m) return dax;
  const word = { '=': 'is', '<>': 'is not', '>': 'is more than', '<': 'is less than', '>=': 'is at least', '<=': 'is at most' }[m[2]]!;
  const v = /^USERPRINCIPALNAME\(\)$|^USERNAME\(\)$/i.test(m[3]) ? 'the person viewing' : m[3].replace(/^"|"$/g, '');
  return `${m[1]} ${word} ${v}`;
}
