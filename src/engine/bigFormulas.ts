// Sheet formulas over a big table: =SUM(Sales[Revenue]), =COUNTIFS(Sales[Region], "North", Sales[Units], ">10").
// A big table's sheet holds only a preview of its rows, so these are worked out by DuckDB over every
// row instead. The answer arrives a moment later: until then the cell shows #GETTING_DATA, as Excel
// does for data it is fetching, and the formula is worked out again when the answer is in.

import { CellError, type Table, type Value } from './types';
import type { Node, StructInfo } from './formula/parser';
import { bigVersion, sqlLiteral, typeKind } from './bigEdits';
import { parseInput } from './values';

type Arg = Value | { rows: Value[][] };

const qi = (s: string) => '"' + s.replace(/"/g, '""') + '"';
const qs = (s: string) => "'" + s.replace(/'/g, "''") + "'";

/** Answers already worked out, by table version and SQL. */
const answers = new Map<string, Value>();
/** Questions waiting to be sent to DuckDB. */
const wanted = new Map<string, { tableId: string; sql: string }>();
let onWanted: (() => void) | null = null;

/** Called (once per batch) when formulas need answers from DuckDB. */
export function whenBigFormulasWanted(fn: () => void) { onWanted = fn; }

/** The questions waiting, taken off the list. */
export function takeBigFormulaQuestions(): { key: string; tableId: string; sql: string }[] {
  const out = [...wanted.entries()].map(([key, q]) => ({ key, ...q }));
  wanted.clear();
  return out;
}

export function putBigFormulaAnswer(key: string, v: Value) {
  if (answers.size > 5000) answers.clear();
  answers.set(key, v);
}

const SIMPLE: Record<string, (col: string, kind: string) => string | null> = {
  SUM: (c, k) => (k === 'number' ? `COALESCE(SUM(${c}), 0)` : '0'),
  AVERAGE: (c, k) => (k === 'number' ? `AVG(${c})` : null),
  MIN: (c, k) => (k === 'number' || k === 'date' ? `MIN(${c})` : '0'),
  MAX: (c, k) => (k === 'number' || k === 'date' ? `MAX(${c})` : '0'),
  MEDIAN: (c, k) => (k === 'number' ? `MEDIAN(${c})` : null),
  COUNT: (c, k) => (k === 'number' || k === 'date' ? `COUNT(${c})` : '0'),
  COUNTA: c => `COUNT(NULLIF(CAST(${c} AS VARCHAR), ''))`,
  COUNTBLANK: c => `COUNT(*) - COUNT(NULLIF(CAST(${c} AS VARCHAR), ''))`,
  ROWS: () => 'COUNT(*)',
};

/** "North", ">10", "<>", "S*" → a SQL condition on a column, as COUNTIF reads its criteria. */
export function criteriaSql(col: string, type: string, crit: Value): string | null {
  if (crit instanceof CellError) return null;
  const kind = typeKind(type);
  const text = `CAST(${col} AS VARCHAR)`;
  if (crit === null) return `(${col} IS NULL OR ${text} = '')`;
  if (typeof crit === 'boolean') return kind === 'bool' ? `${col} = ${crit ? 'TRUE' : 'FALSE'}` : `upper(${text}) = ${qs(crit ? 'TRUE' : 'FALSE')}`;
  let op = '=', rest: string;
  if (typeof crit === 'number') rest = String(crit);
  else {
    const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(crit)!;
    op = m[1] ?? '=';
    rest = m[2];
  }
  if (rest === '') return op === '<>' ? `(${col} IS NOT NULL AND ${text} <> '')` : op === '=' ? `(${col} IS NULL OR ${text} = '')` : 'FALSE';
  // a number (or a date, for a date column) compares as one
  if (kind === 'number' || kind === 'date') {
    const p = typeof crit === 'number' ? crit : parseInput(rest).value;
    if (typeof p === 'number') {
      const lit = kind === 'number' ? String(p) : sqlLiteral(p, type);
      return op === '<>' ? `(${col} IS NULL OR ${col} <> ${lit})` : `${col} ${op} ${lit}`;
    }
    // text against a number column: only "<>text" matches anything
    return op === '<>' ? 'TRUE' : 'FALSE';
  }
  if (op === '=' || op === '<>') {
    let match: string;
    if (/(^|[^~])[*?]/.test(rest)) {
      // Excel wildcards: * any run, ? one character, ~ escapes them
      let like = '';
      for (let i = 0; i < rest.length; i++) {
        const ch = rest[i];
        if (ch === '~' && i + 1 < rest.length) { const nx = rest[++i]; like += nx === '%' || nx === '_' || nx === '\\' ? '\\' + nx : nx; }
        else if (ch === '*') like += '%';
        else if (ch === '?') like += '_';
        else if (ch === '%' || ch === '_' || ch === '\\') like += '\\' + ch;
        else like += ch;
      }
      match = `${text} ILIKE ${qs(like)} ESCAPE '\\'`;
    } else match = `lower(${text}) = lower(${qs(rest)})`;
    return op === '=' ? `COALESCE(${match}, FALSE)` : `NOT COALESCE(${match}, FALSE)`;
  }
  return `lower(${text}) ${op} lower(${qs(rest)})`;
}

/**
 * A sheet formula call over a big table's columns, worked out by DuckDB: the answer when it is in,
 * #GETTING_DATA while it is fetched, or undefined when the call isn't one of these (it then runs
 * as usual, on the preview rows).
 */
export function bigFormulaCall(
  name: string,
  args: Node[],
  tableNamed: (name: string) => Table | undefined,
  ev: (n: Node) => Arg,
  tableAtCol?: (col: number, sheet?: string) => { t: Table; col: { name: string; type: string } } | null
): Value | undefined {
  const fn = name.toUpperCase();
  // which big table and column an argument names: Sales[Revenue], or the whole table for ROWS(Sales)
  const colOf = (n: Node): { t: Table; col?: { name: string; type: string }; slice?: { limit: number; offset: number } } | null => {
    let st: StructInfo | null = null;
    if (n.k === 'struct') st = n.st;
    else if (n.k === 'name') st = { table: n.v, thisRow: false, spec: 'data' };
    if (st?.table && !st.thisRow && st.spec === 'data') {
      const t = tableNamed(st.table);
      if (t?.big) {
        if (!st.cols) return { t };
        if (!st.cols[1] || st.cols[1].toLowerCase() === st.cols[0].toLowerCase()) {
          const col = t.big.columns.find(c => c.name.toLowerCase() === st!.cols![0].trim().toLowerCase());
          if (col) return { t, col };
        }
      }
    }
    // Also resolve cell ranges over big table columns (e.g. G2:G5000001, G:G, Sheet1!G:G)
    if (n.k === 'ref' && tableAtCol) {
      const a = n.ref.a, b = n.ref.b;
      if (a.col !== undefined && (b === undefined || b.col === undefined || b.col === a.col)) {
        const found = tableAtCol(a.col, n.ref.sheet);
        if (found) {
          let slice: { limit: number; offset: number } | undefined;
          if (a.row !== undefined && b?.row !== undefined && found.t.big) {
            const rMin = Math.min(a.row, b.row);
            const rMax = Math.max(a.row, b.row);
            const dataStart = found.t.headerRow + 1;
            const fullRows = found.t.big.rows;
            if (rMin > dataStart || rMax < dataStart + fullRows - 1) {
              const offset = Math.max(0, rMin - dataStart);
              const limit = Math.max(1, rMax - rMin + 1);
              slice = { limit, offset };
            }
          }
          return { ...found, slice };
        }
      }
    }
    return null;
  };
  let t: Table | undefined;
  let select: string | null = null;
  const where: string[] = [];
  const same = (x: { t: Table } | null) => !!x && (!t || x.t.id === t.id) && ((t = x.t), true);

  if (fn in SIMPLE) {
    if (args.length !== 1) return undefined;
    const a = colOf(args[0]);
    if (!a || (!a.col && fn !== 'ROWS') || !same(a)) return undefined;
    select = SIMPLE[fn](a.col ? qi(a.col.name) : '*', a.col ? typeKind(a.col.type) : 'text');
    if (select === null) return new CellError('#DIV/0!');
  } else if (['COUNTIF', 'SUMIF', 'AVERAGEIF', 'COUNTIFS', 'SUMIFS', 'AVERAGEIFS', 'MAXIFS', 'MINIFS'].includes(fn)) {
    const single = fn.endsWith('IF');
    const valuesFirst = !single && fn !== 'COUNTIFS';
    // COUNTIF(range, crit), SUMIF(range, crit, [sum_range]); SUMIFS(sum_range, range1, crit1, …), COUNTIFS(range1, crit1, …)
    const pairsFrom = valuesFirst ? 1 : 0;
    const pairEnd = single ? 2 : args.length;
    if (single ? args.length < 2 || args.length > 3 : (args.length - pairsFrom) % 2 !== 0 || args.length - pairsFrom < 2) return undefined;
    for (let i = pairsFrom; i < pairEnd; i += 2) {
      const r = colOf(args[i]);
      if (!r?.col || !same(r)) return undefined;
      let crit = ev(args[i + 1]);
      if (crit !== null && typeof crit === 'object' && 'rows' in crit && crit.rows.length === 1 && crit.rows[0].length === 1) crit = crit.rows[0][0];
      if (crit instanceof CellError) return crit;
      if (crit !== null && typeof crit === 'object') return undefined;   // an array of criteria: left to the preview
      const cond = criteriaSql(qi(r.col.name), r.col.type, crit);
      if (cond === null) return undefined;
      where.push(cond);
    }
    let valueCol: { name: string; type: string } | undefined;
    if (valuesFirst) { const v = colOf(args[0]); if (!v?.col || !same(v)) return undefined; valueCol = v.col; }
    else if (fn !== 'COUNTIF' && fn !== 'COUNTIFS') {
      const v = colOf(args[args.length === 3 ? 2 : 0]);
      if (!v?.col || !same(v)) return undefined;
      valueCol = v.col;
    }
    const vc = valueCol ? qi(valueCol.name) : '';
    const num = !valueCol || typeKind(valueCol.type) === 'number' || (typeKind(valueCol.type) === 'date' && /MAX|MIN/.test(fn));
    select = fn.startsWith('COUNT') ? 'COUNT(*)'
      : !num ? (fn.startsWith('AVERAGE') ? null : '0')
      : fn.startsWith('SUM') ? `COALESCE(SUM(${vc}), 0)`
      : fn.startsWith('AVERAGE') ? `AVG(${vc})`
      : fn === 'MAXIFS' ? `MAX(${vc})` : `MIN(${vc})`;
    if (select === null) return new CellError('#DIV/0!');
  } else return undefined;

  if (!t?.big) return undefined;
  const aFirst = colOf(args[0]);
  const sql = aFirst?.slice
    ? `SELECT ${select} FROM (SELECT ${aFirst.col ? qi(aFirst.col.name) : '*'} FROM ${qi(t.big.view)} LIMIT ${aFirst.slice.limit} OFFSET ${aFirst.slice.offset}) AS sub`
    : `SELECT ${select} FROM ${qi(t.big.view)}${where.length ? ` WHERE ${where.join(' AND ')}` : ''}`;
  const key = `${t.id}\u0001${bigVersion(t.big)}\u0001${sql}`;
  if (answers.has(key)) {
    const v = answers.get(key)!;
    // AVERAGE of nothing, as Excel
    return v === null ? (fn.startsWith('AVERAGE') || fn === 'MEDIAN' ? new CellError('#DIV/0!') : 0) : v;
  }
  if (!wanted.has(key)) {
    const first = wanted.size === 0;
    wanted.set(key, { tableId: t.id, sql });
    if (first) queueMicrotask(() => onWanted?.());
  }
  return new CellError('#GETTING_DATA', `Working this out over all ${t.big.rows.toLocaleString()} rows of ${t.name}`);
}
