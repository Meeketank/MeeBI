// Show Values As for pivot tables: % of grand / row / column / parent totals, Difference From,
// % Difference From, Running Total In and Rank, worked out from the plain numbers of a pivot.
//
// It works on the pivot's row and column headers (every level, with subtotals and grand totals)
// and the cell values, so it has no idea where the numbers came from and is easy to test.

import { CellError, type FieldRef, type ShowAsKind, type Value } from './types';

const SEP = '\u0001';

/** A Show Values As with its base field resolved to a row or column level. */
export interface ShowAsSpec { kind: ShowAsKind; axis?: 'rows' | 'cols'; level?: number; item?: string }

interface Hdr { keys: { key: string }[]; kind: 'item' | 'subtotal' | 'grand' }

/** How a row or column field is named as a base field ("column|dateLevel"). */
export const baseFieldKey = (f: FieldRef) => `${f.column ?? f.measure ?? ''}|${f.dateLevel ?? ''}`;

export const SHOW_AS_LABEL: Record<ShowAsKind, string> = {
  pctGrand: '% of Grand Total', pctCol: '% of Column Total', pctRow: '% of Row Total',
  pctParentRow: '% of Parent Row Total', pctParentCol: '% of Parent Column Total', pctParent: '% of Parent Total',
  difference: 'Difference From', pctDifference: '% Difference From', runningTotal: 'Running Total In', rank: 'Rank Largest to Smallest',
};

/** Kinds shown as a percentage. */
export const SHOW_AS_PERCENT = new Set<ShowAsKind>(['pctGrand', 'pctCol', 'pctRow', 'pctParentRow', 'pctParentCol', 'pctParent', 'pctDifference']);
/** Kinds that need a base field. */
export const SHOW_AS_NEEDS_BASE = new Set<ShowAsKind>(['pctParent', 'difference', 'pctDifference', 'runningTotal', 'rank']);

/** Resolve a value's Show Values As against the pivot's row and column fields. */
export function resolveShowAs(v: FieldRef, rows: FieldRef[], cols: FieldRef[], global?: 'raw' | 'pctGrand' | 'pctRow' | 'pctCol'): ShowAsSpec | undefined {
  const s = v.showAs ?? (global && global !== 'raw' ? { kind: global } : undefined);
  if (!s) return undefined;
  if (!SHOW_AS_NEEDS_BASE.has(s.kind)) return { kind: s.kind };
  let axis: 'rows' | 'cols' | undefined, level = 0;
  const ri = s.base ? rows.findIndex(f => baseFieldKey(f) === s.base) : -1;
  const ci = s.base && ri < 0 ? cols.findIndex(f => baseFieldKey(f) === s.base) : -1;
  if (ri >= 0) { axis = 'rows'; level = ri; }
  else if (ci >= 0) { axis = 'cols'; level = ci; }
  else if (rows.length) axis = 'rows';
  else if (cols.length) axis = 'cols';
  if (!axis) return undefined;
  return { kind: s.kind, axis, level, item: s.item };
}

const pathOf = (h: Hdr, n = h.keys.length) => h.keys.slice(0, n).map(k => k.key).join(SEP);
const num = (v: Value) => (typeof v === 'number' ? v : null);

/**
 * Turn the plain numbers into what each value field shows. `cells[row][col][value]` is changed in
 * place; the headers must include every subtotal and the grand totals (hide them afterwards).
 */
export function applyShowAs(rows: Hdr[], cols: Hdr[], cells: Value[][][], specs: (ShowAsSpec | undefined)[]): void {
  if (!specs.some(Boolean)) return;
  const orig = cells.map(r => r.map(c => c.slice()));
  const rIdx = new Map(rows.map((h, i) => [pathOf(h), i]));
  const cIdx = new Map(cols.map((h, j) => [pathOf(h), j]));
  const gr = rIdx.get(''), gc = cIdx.get('');
  const at = (i: number | undefined, j: number | undefined, vi: number): Value => (i === undefined || j === undefined ? null : orig[i]?.[j]?.[vi] ?? null);
  const ratio = (x: number, d: Value): Value => { const dn = num(d); return dn ? x / dn : dn === 0 ? new CellError('#DIV/0!') : null; };

  // headers that differ only in the item at one level, in the order they are shown
  const sibCache = new Map<string, Map<number, number[]>>();
  const siblings = (axis: 'rows' | 'cols', L: number, idx: number): number[] | null => {
    const ck = axis + L;
    let m = sibCache.get(ck);
    if (!m) {
      m = new Map();
      const hdrs = axis === 'rows' ? rows : cols;
      const byKey = new Map<string, number[]>();
      hdrs.forEach((h, k) => {
        if (h.keys.length <= L) return;
        const g = h.kind + ':' + h.keys.length + ':' + h.keys.map((x, p) => (p === L ? '' : x.key)).join(SEP);
        const list = byKey.get(g) ?? []; list.push(k); byKey.set(g, list);
      });
      for (const list of byKey.values()) for (const k of list) m.set(k, list);
      sibCache.set(ck, m);
    }
    return m.get(idx) ?? null;
  };

  for (let i = 0; i < rows.length; i++) for (let j = 0; j < cols.length; j++) {
    cells[i][j] = cells[i][j].map((v, vi) => {
      const s = specs[vi];
      if (!s) return v;
      const x = num(v);
      switch (s.kind) {
        case 'pctGrand': return x === null ? v : ratio(x, at(gr, gc, vi));
        case 'pctRow': return x === null ? v : ratio(x, at(i, gc, vi));
        case 'pctCol': return x === null ? v : ratio(x, at(gr, j, vi));
        case 'pctParentRow': { if (x === null) return v; const h = rows[i]; return ratio(x, at(rIdx.get(pathOf(h, Math.max(0, h.keys.length - 1))), j, vi)); }
        case 'pctParentCol': { if (x === null) return v; const h = cols[j]; return ratio(x, at(i, cIdx.get(pathOf(h, Math.max(0, h.keys.length - 1))), vi)); }
        default: break;
      }
      const onRows = s.axis !== 'cols';
      const L = s.level ?? 0;
      const idx = onRows ? i : j;
      const h = onRows ? rows[i] : cols[j];
      const cell = (k: number) => (onRows ? at(k, j, vi) : at(i, k, vi));
      if (s.kind === 'pctParent') {
        if (x === null) return v;
        const p = pathOf(h, Math.min(h.keys.length, L + 1));
        return ratio(x, cell((onRows ? rIdx : cIdx).get(p) ?? -1));
      }
      // the rest only apply below the base field
      if (h.keys.length <= L) return null;
      const sibs = siblings(onRows ? 'rows' : 'cols', L, idx);
      if (!sibs) return null;
      const pos = sibs.indexOf(idx);
      if (s.kind === 'runningTotal') {
        let sum = 0, any = false;
        for (let p = 0; p <= pos; p++) { const n = num(cell(sibs[p])); if (n !== null) { sum += n; any = true; } }
        return any ? sum : null;
      }
      if (s.kind === 'rank') {
        if (x === null) return null;
        let rank = 1;
        for (const k of sibs) { const n = num(cell(k)); if (n !== null && n > x) rank++; }
        return rank;
      }
      // difference from a base item: the previous or next one, or a named item
      const item = s.item ?? '(previous)';
      const base = item === '(previous)' ? sibs[pos - 1] : item === '(next)' ? sibs[pos + 1] : sibs.find(k => (onRows ? rows : cols)[k].keys[L].key === item);
      if (base === undefined || base === idx) return null;
      const b = num(cell(base));
      if (x === null && b === null) return null;
      if (s.kind === 'difference') return (x ?? 0) - (b ?? 0);
      return b ? ((x ?? 0) - b) / b : b === 0 ? new CellError('#DIV/0!') : null;
    });
  }
}
