// Conditional formatting on a big table. The rules are kept on the table's sheet, as on any sheet;
// the numbers a rule needs (lowest, highest, average, the top 10, repeated values) are worked out
// by DuckDB over every row, and each cell on screen is then judged as the sheet would judge it.
// Formula rules work when they read only the cell's own row (=$C2>100, =MOD(ROW(),2)=0): that
// row's cells are swapped for its values. A formula reading other rows is not applied here.

import type { CondFormat, Raw, Table } from '../../engine/types';
import { makeConditionTest } from '../../engine/model';
import { typeKind } from '../../engine/bigEdits';
import { tokenize, refToString, type Token } from '../../engine/formula/parser';
import { ICON_SETS, cfFormulaAt, type CfResult } from '../grid/condFormat';

const qi = (s: string) => '"' + s.replace(/"/g, '""') + '"';

function mix(a: string, b: string, t: number): string {
  const pa = [1, 3, 5].map(i => parseInt(a.slice(i, i + 2), 16));
  const pb = [1, 3, 5].map(i => parseInt(b.slice(i, i + 2), 16));
  return '#' + pa.map((x, i) => Math.round(x + (pb[i] - x) * t).toString(16).padStart(2, '0')).join('');
}

interface Stats { min: number; max: number; avg: number; thr: number; dups: Set<string> | null }

const qText = (s: string) => '"' + s.replace(/"/g, '""') + '"';

type FormulaRule = Extract<CondFormat, { kind: 'formula' }>;

/**
 * A formula rule's formula for one cell of a big table (row `pos` of the rows shown, column j of the
 * table), with the cells it reads on that row swapped for the row's values. Null when it reads other
 * rows of the table, which only DuckDB holds.
 */
export function bigFormulaText(table: Table, cf: Pick<FormulaRule, 'formula' | 'range'>, pos: number, j: number, row: readonly Raw[] | null, sheetName?: string): string | null {
  const cols = table.big!.columns;
  const r = table.headerRow + 1 + pos, c = table.c1 + j;
  const f = cfFormulaAt(cf.formula, cf.range, r, c);
  let toks: Token[];
  try { toks = tokenize(f.slice(1)); } catch { return null; }
  const lastCol = table.c1 + cols.length - 1;
  const lit = (jj: number): string => {
    const v = row?.[jj] ?? null;
    if (v === null) return typeKind(cols[jj].type) === 'text' ? '""' : '0';
    return typeof v === 'number' ? `(${v})` : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : qText(String(v));
  };
  let out = '=';
  for (const t of toks) {
    if (t.t !== 'ref') { out += t.s; continue; }
    const ref = t.ref;
    if (ref.sheet !== undefined && ref.sheet.toLowerCase() !== (sheetName ?? '').toLowerCase()) { out += t.s; continue; }
    const b = ref.b ?? ref.a;
    const rLo = Math.min(ref.a.row ?? 0, b.row ?? 0), rHi = Math.max(ref.a.row ?? Infinity, b.row ?? Infinity);
    const cLo = Math.min(ref.a.col ?? 0, b.col ?? 0), cHi = Math.max(ref.a.col ?? Infinity, b.col ?? Infinity);
    const inTable = rHi > table.headerRow && cHi >= table.c1 && cLo <= lastCol;
    if (!inTable) { out += refToString(ref); continue; }
    // only a single cell on this very row can be read from the row shown
    if (ref.b || ref.spill || rLo !== r || rHi !== r || cLo !== cHi) return null;
    out += lit(cLo - table.c1);
  }
  return out;
}

/** Whether a formula rule can be applied to a big table's rows (it reads only the cell's own row). */
export function bigFormulaSupported(table: Table, cf: Pick<FormulaRule, 'formula' | 'range'>, sheetName?: string): boolean {
  const j = Math.max(0, Math.min(table.big!.columns.length - 1, cf.range.c1 - table.c1));
  return bigFormulaText(table, cf, 0, j, null, sheetName) !== null && bigFormulaText(table, cf, 1, j, null, sheetName) !== null;
}

/** The rules that apply to the table's rows: those whose range covers its first data row. */
export function bigRules(table: Table, cfs: readonly CondFormat[]): CondFormat[] {
  const n = table.big!.columns.length;
  return cfs.filter(cf => cf.range.r1 <= table.headerRow + 1 && cf.range.r2 >= table.headerRow + 1 && cf.range.c2 >= table.c1 && cf.range.c1 < table.c1 + n);
}

/** The numbers each rule needs, from DuckDB, per rule and column. */
export async function bigRuleStats(table: Table, rules: readonly CondFormat[]): Promise<Map<string, Stats>> {
  const out = new Map<string, Stats>();
  const { queryFrame } = await import('../../io/duck');
  const big = table.big!;
  const t = qi(big.view);
  for (const cf of rules) {
    for (let j = Math.max(0, cf.range.c1 - table.c1); j <= Math.min(big.columns.length - 1, cf.range.c2 - table.c1); j++) {
      const col = big.columns[j], c = qi(col.name), num = typeKind(col.type) !== 'text' && typeKind(col.type) !== 'bool';
      const key = `${cf.id}|${j}`;
      if (cf.kind === 'formula') continue;
      const op = cf.kind === 'rule' ? cf.op : '';
      if (cf.kind === 'rule' && !['top10', 'bottom10', 'top10pct', 'bottom10pct', 'aboveAvg', 'belowAvg', 'duplicate', 'unique'].includes(op)) continue;
      try {
        if (op === 'duplicate' || op === 'unique') {
          const f = await queryFrame(`SELECT lower(CAST(${c} AS VARCHAR)) FROM ${t} WHERE ${c} IS NOT NULL GROUP BY 1 HAVING COUNT(*) > 1 LIMIT 200000`);
          out.set(key, { min: 0, max: 0, avg: 0, thr: 0, dups: new Set(f.rows.map(r => String(r[0]))) });
          continue;
        }
        if (!num) continue;
        const n = cf.kind === 'rule' ? Math.max(1, Math.floor(parseFloat(cf.value) || 10)) : 10;
        const thr = op === 'top10' ? `(SELECT min(x) FROM (SELECT ${c} AS x FROM ${t} WHERE ${c} IS NOT NULL ORDER BY 1 DESC LIMIT ${n}))`
          : op === 'bottom10' ? `(SELECT max(x) FROM (SELECT ${c} AS x FROM ${t} WHERE ${c} IS NOT NULL ORDER BY 1 LIMIT ${n}))`
          : op === 'top10pct' ? `quantile_disc(${c}, ${1 - Math.min(100, n) / 100})`
          : op === 'bottom10pct' ? `quantile_disc(${c}, ${Math.min(100, n) / 100})` : '0';
        const f = await queryFrame(`SELECT min(${c}), max(${c}), avg(${c}), ${thr} FROM ${t}`);
        const r = (f.rows[0] ?? []).map(v => Number(v ?? 0));
        out.set(key, { min: r[0], max: r[1], avg: r[2], thr: r[3], dups: null });
      } catch { /* that rule just shows nothing */ }
    }
  }
  return out;
}

/**
 * How a cell of column j (of the table) with value v looks under the rules. `formulaHit` judges a
 * formula rule for this cell (without it, formula rules are left out).
 */
export function bigCellFormat(table: Table, rules: readonly CondFormat[], stats: Map<string, Stats>, j: number, v: Raw, formulaHit?: (cf: FormulaRule) => boolean): CfResult | null {
  let out = null as CfResult | null;
  const c = table.c1 + j;
  for (const cf of rules) {
    if (c < cf.range.c1 || c > cf.range.c2) continue;
    const st = stats.get(`${cf.id}|${j}`);
    if (cf.kind === 'formula') {
      if (formulaHit?.(cf)) out = { ...(out || {}), style: { ...(out?.style || {}), ...cf.style } };
    } else if (cf.kind === 'rule') {
      let hit = false;
      switch (cf.op) {
        case 'top10': case 'top10pct': hit = !!st && typeof v === 'number' && v >= st.thr; break;
        case 'bottom10': case 'bottom10pct': hit = !!st && typeof v === 'number' && v <= st.thr; break;
        case 'aboveAvg': hit = !!st && typeof v === 'number' && v > st.avg; break;
        case 'belowAvg': hit = !!st && typeof v === 'number' && v < st.avg; break;
        case 'duplicate': hit = !!st?.dups && v !== null && v !== '' && st.dups.has(String(v).toLowerCase()); break;
        case 'unique': hit = !!st?.dups && v !== null && v !== '' && !st.dups.has(String(v).toLowerCase()); break;
        default: hit = (cf.op === 'blank' || cf.op === 'notBlank' || (v !== null && v !== '')) && makeConditionTest(cf.op, cf.value, cf.value2)(v);
      }
      if (hit) out = { ...(out || {}), style: { ...(out?.style || {}), ...cf.style } };
    } else if (st && typeof v === 'number') {
      const { min, max } = st;
      if (cf.kind === 'scale') {
        const t = max === min ? 0.5 : (v - min) / (max - min);
        const bg = cf.mid ? (t < 0.5 ? mix(cf.min, cf.mid, t * 2) : mix(cf.mid, cf.max, (t - 0.5) * 2)) : mix(cf.min, cf.max, t);
        out = { ...(out || {}), style: { ...(out?.style || {}), bg } };
      } else if (cf.kind === 'icons') {
        const icons = ICON_SETS[cf.set]?.icons ?? ICON_SETS.arrows3.icons;
        const t = max === min ? 1 : (v - min) / (max - min);
        let i = Math.min(icons.length - 1, Math.floor((1 - t) * icons.length));
        if (t >= 1) i = 0;
        if (cf.reverse) i = icons.length - 1 - i;
        out = { ...(out || {}), icon: icons[i] };
      } else if (cf.kind === 'bar') {
        const lo = Math.min(0, min);
        const pct = max === lo ? 0 : Math.max(0, Math.min(1, (v - lo) / (max - lo)));
        out = { ...(out || {}), bar: { pct, color: cf.color } };
      }
    }
  }
  return out;
}
