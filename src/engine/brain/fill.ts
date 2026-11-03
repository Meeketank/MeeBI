// The planner writes the answer's sentence with blanks ({f1.top}, {f1.topValue}...) and names the
// figures MeeBI must work out. MeeBI works them out from the data on this device and fills the
// blanks here, so every number and name in the answer comes from the data and none of it ever
// reaches the planner.

import { FIGURE_PARTS } from './plan';

/** One worked-out figure: a single number, or groups ranked by their number. */
export interface FigureResult {
  id: string;
  total: number | null;
  groups: { label: string; value: number }[];
  /** "%" when the value is a rate already (shown as a percent), else plain */
  unit?: '%';
}

export function sayNumber(x: number | null, unit?: '%'): string {
  if (x === null || !Number.isFinite(x)) return 'not available';
  if (unit === '%') return `${(x * 100).toLocaleString('en-US', { maximumFractionDigits: 1 })}%`;
  const a = Math.abs(x);
  return x.toLocaleString('en-US', { maximumFractionDigits: a >= 1000 ? 0 : a >= 10 ? 1 : 2 });
}

const share = (part: number | undefined, whole: number | null) => (part === undefined || !whole ? 'not available' : `${((part / whole) * 100).toLocaleString('en-US', { maximumFractionDigits: 1 })}%`);

/** The text for one blank, or null when the figure can't give it (a group name for a single number). */
export function partOf(r: FigureResult, part: string): string | null {
  const g = r.groups;
  const n = (x: number | undefined) => (x === undefined ? null : sayNumber(x, r.unit));
  switch (part) {
    case 'top': return g[0]?.label ?? null;
    case 'topValue': return n(g[0]?.value);
    case 'topShare': return g.length ? share(g[0].value, r.total) : null;
    case 'second': return g[1]?.label ?? null;
    case 'secondValue': return n(g[1]?.value);
    case 'gap': return g.length > 1 ? sayNumber(g[0].value - g[1].value, r.unit) : null;
    case 'bottom': return g.at(-1)?.label ?? null;
    case 'bottomValue': return n(g.at(-1)?.value);
    case 'bottomShare': return g.length ? share(g.at(-1)!.value, r.total) : null;
    case 'total': case 'value': return g.length && part === 'value' && r.total === null ? n(g[0].value) : sayNumber(r.total, r.unit);
    case 'count': return String(g.length);
    case 'list': {
      if (!g.length) return sayNumber(r.total, r.unit);
      const shown = g.slice(0, 12).map(x => `${x.label} ${sayNumber(x.value, r.unit)}`);
      return `${shown.join(', ')}${g.length > 12 ? ` and ${g.length - 12} more` : ''}`;
    }
    default: return null;
  }
}

/** Fill every blank. Blanks that can't be filled are listed, and shown as "(not available)". */
export function fillAnswer(text: string, results: FigureResult[]): { text: string; missing: string[] } {
  const byId = new Map(results.map(r => [r.id, r]));
  const missing: string[] = [];
  const parts = new Set<string>(FIGURE_PARTS);
  const out = text.replace(/\{\{?\s*(f\d{1,2})(?:\.([A-Za-z]+))?\s*\}?\}/g, (m, id: string, part?: string) => {
    const r = byId.get(id);
    const p = part ?? (r?.groups.length ? 'list' : 'value');
    const got = r && parts.has(p) ? partOf(r, p) : null;
    if (got === null) { missing.push(m); return '(not available)'; }
    return got;
  });
  return { text: out.replace(/\s+([,.])/g, '$1'), missing };
}
