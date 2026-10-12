// Edits to a big table. The rows stay in DuckDB, so an edit is kept in the workbook as a small
// step (set a cell, delete rows, add a row, add, rename or drop a column) and replayed on the
// DuckDB copy: after a reload the file is read again and the steps run on it, and undo or redo
// in MeeBI simply leaves a different list of steps, which the DuckDB copy is brought in line with.
//
// Rows are named by a stable id (__rid): the row's position in the file, or a new number for a
// row added later, so a step still finds its row after other rows are deleted.

import type { BigEdit, BigTableRef, Raw } from './types';

export type { BigEdit };

/** The hidden column that names each row. */
export const RID = '__rid';

const qi = (s: string) => '"' + s.replace(/"/g, '""') + '"';
const qs = (s: string) => "'" + s.replace(/'/g, "''") + "'";

const pad = (n: number) => String(n).padStart(2, '0');
function serialToIso(serial: number, time: boolean): string {
  const d = new Date(Math.round((serial - 25569) * 86_400_000));
  const day = `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  return time ? `${day} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}` : day;
}

/** What kind of value a DuckDB column holds. */
export function typeKind(type: string): 'number' | 'date' | 'bool' | 'text' {
  const t = type.toUpperCase();
  if (/^(TINYINT|SMALLINT|INTEGER|BIGINT|HUGEINT|UTINYINT|USMALLINT|UINTEGER|UBIGINT|FLOAT|REAL|DOUBLE|DECIMAL|NUMERIC|INT)/.test(t)) return 'number';
  if (/^(DATE|TIMESTAMP)/.test(t)) return 'date';
  if (t === 'BOOLEAN') return 'bool';
  return 'text';
}

/** A value as a SQL literal of the column's type (NULL when it doesn't fit). */
export function sqlLiteral(v: Raw, type: string): string {
  if (v === null || v === undefined || v === '') return 'NULL';
  const kind = typeKind(type);
  if (kind === 'date' && typeof v === 'number') return `TRY_CAST(${qs(serialToIso(v, /^TIMESTAMP/i.test(type)))} AS ${type})`;
  if (kind === 'number' && typeof v === 'number') return Number.isFinite(v) ? `CAST(${v} AS ${type})` : 'NULL';
  if (kind === 'bool' && typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (kind === 'text') return qs(typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v));
  return `TRY_CAST(${qs(String(v))} AS ${type})`;
}

/** Whether a typed value fits the column without asking DuckDB (text fits anywhere). */
export function fitsType(v: Raw, type: string): boolean {
  if (v === null || v === '') return true;
  const kind = typeKind(type);
  if (kind === 'text') return true;
  if (kind === 'number') return typeof v === 'number';
  if (kind === 'date') return typeof v === 'number';
  return typeof v === 'boolean';
}

/** The statements that apply a step to the DuckDB table. */
export function editSql(view: string, e: BigEdit, cols?: string[]): string[] {
  const t = qi(view);
  switch (e.op) {
    case 'set': return [`UPDATE ${t} SET ${qi(e.col)} = ${sqlLiteral(e.value, e.type)} WHERE ${RID} = ${e.rid}`];
    case 'delete': return e.rids.length ? [`DELETE FROM ${t} WHERE ${RID} IN (${e.rids.join(',')})`] : [];
    case 'deleteWhere': return [`DELETE FROM ${t} WHERE ${whereEquals(e.col, e.type, e.value)}`];
    case 'append': return [`INSERT INTO ${t} (${[...e.cols.map(qi), RID].join(', ')}) VALUES (${[...e.values.map((v, i) => sqlLiteral(v, e.types[i])), String(e.rid)].join(', ')})`];
    case 'addColumn': {
      const add = `ALTER TABLE ${t} ADD COLUMN ${qi(e.name)} ${e.type}`;
      const f = e.formula ? formulaToSql(e.formula, cols ?? []) : null;
      return f && 'sql' in f ? [add, `UPDATE ${t} SET ${qi(e.name)} = TRY_CAST(${f.sql} AS ${e.type})`] : [add];
    }
    case 'renameColumn': return [`ALTER TABLE ${t} RENAME COLUMN ${qi(e.from)} TO ${qi(e.to)}`];
    case 'dropColumn': return [`ALTER TABLE ${t} DROP COLUMN ${qi(e.name)}`];
  }
}

/** The statements that take a step back, or null when only reading the file again can (deleted rows are gone). */
export function undoSql(view: string, e: BigEdit): string[] | null {
  const t = qi(view);
  switch (e.op) {
    case 'set': return [`UPDATE ${t} SET ${qi(e.col)} = ${sqlLiteral(e.old, e.type)} WHERE ${RID} = ${e.rid}`];
    case 'append': return [`DELETE FROM ${t} WHERE ${RID} = ${e.rid}`];
    case 'addColumn': return [`ALTER TABLE ${t} DROP COLUMN ${qi(e.name)}`];
    case 'renameColumn': return [`ALTER TABLE ${t} RENAME COLUMN ${qi(e.to)} TO ${qi(e.from)}`];
    default: return null;
  }
}

export function whereEquals(col: string, type: string, value: Raw): string {
  return value === null || value === '' ? `${qi(col)} IS NULL` : `${qi(col)} = ${sqlLiteral(value, type)}`;
}

/** How many steps two lists share from the start. */
export function sharedSteps(a: readonly BigEdit[], b: readonly BigEdit[]): number {
  let k = 0;
  while (k < a.length && k < b.length && a[k].id === b[k].id) k++;
  return k;
}

/** The id the next added row gets. */
export function nextRid(ref: BigTableRef): number {
  let n = ref.fileRows ?? ref.rows;
  for (const e of ref.edits ?? []) if (e.op === 'append') n = Math.max(n, e.rid + 1);
  return n;
}

/** The table reference after a step: its row count, columns and list of steps. */
export function withBigEdit(ref: BigTableRef, e: BigEdit): BigTableRef {
  const next: BigTableRef = { ...ref, fileRows: ref.fileRows ?? ref.rows, edits: [...(ref.edits ?? []), e] };
  switch (e.op) {
    case 'delete': next.rows = Math.max(0, ref.rows - e.rids.length); break;
    case 'deleteWhere': next.rows = Math.max(0, ref.rows - e.count); break;
    case 'append': next.rows = ref.rows + 1; break;
    case 'addColumn': next.columns = [...ref.columns, { name: e.name, type: e.type }]; break;
    case 'renameColumn': next.columns = ref.columns.map(c => (c.name === e.from ? { ...c, name: e.to } : c)); break;
    case 'dropColumn': next.columns = ref.columns.filter(c => c.name !== e.name); break;
  }
  return next;
}

/** Changes whenever the rows do, so cached answers and summary tables are made again. */
export function bigVersion(ref: BigTableRef): string {
  const edits = ref.edits ?? [];
  return `${ref.fileName}|${ref.fileRows ?? ref.rows}|${edits.length ? edits[edits.length - 1].id : ''}`;
}

// ── formula columns: an Excel-style formula over the row's own columns, worked out by DuckDB ──

const FUNCS: Record<string, string> = {
  ROUND: 'round', ABS: 'abs', SQRT: 'sqrt', LN: 'ln', EXP: 'exp', POWER: 'pow', INT: 'floor', MOD: 'fmod', CEILING: 'ceil', FLOOR: 'floor',
  IF: 'if', AND: '__and', OR: '__or', NOT: '__not', MIN: 'least', MAX: 'greatest', COALESCE: 'coalesce', IFERROR: 'coalesce',
  UPPER: 'upper', LOWER: 'lower', PROPER: 'initcap', LEN: 'length', LEFT: 'left', RIGHT: 'right', MID: 'substr', TRIM: 'trim', CONCAT: 'concat', SUBSTITUTE: 'replace',
  YEAR: 'year', MONTH: 'month', DAY: 'day', WEEKDAY: 'dayofweek', TODAY: 'current_date', ISBLANK: '__isblank', TEXT: '__text', VALUE: '__value',
};

/**
 * An Excel-style formula over a row's columns ("=[Units]*[Price]", "=IF([Region]=\"North\",1,0)",
 * "=YEAR([Date])") as a DuckDB expression, with the columns it reads.
 */
export function formulaToSql(formula: string, columns: string[]): { sql: string; refs: string[] } | { error: string } {
  const src = formula.trim().replace(/^=/, '');
  if (!src) return { error: 'Type a formula, such as =[Units]*[Price].' };
  const refs = new Set<string>();
  const out: string[] = [];
  const stack: string[] = [];      // the function each open bracket belongs to
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '[') {
      const end = src.indexOf(']', i);
      if (end < 0) return { error: 'A [ has no closing ].' };
      const name = src.slice(i + 1, end).replace(/^@/, '').trim();
      const col = columns.find(c => c.toLowerCase() === name.toLowerCase());
      if (!col) return { error: `There is no column called ${name}.` };
      refs.add(col); out.push(qi(col)); i = end + 1; continue;
    }
    if (ch === '"') {
      let j = i + 1, text = '';
      for (; j < src.length; j++) { if (src[j] === '"') { if (src[j + 1] === '"') { text += '"'; j++; continue; } break; } text += src[j]; }
      if (j >= src.length) return { error: 'A piece of text has no closing quote.' };
      out.push(qs(text)); i = j + 1; continue;
    }
    const num = /^\d+(\.\d+)?([eE][+-]?\d+)?%?/.exec(src.slice(i));
    if (num) { const n = num[0]; out.push(n.endsWith('%') ? String(parseFloat(n) / 100) : n); i += n.length; continue; }
    const word = /^[A-Za-z_][A-Za-z0-9_.]*/.exec(src.slice(i));
    if (word) {
      const w = word[0].toUpperCase();
      i += word[0].length;
      if (w === 'TRUE' || w === 'FALSE') { out.push(w); continue; }
      const fn = FUNCS[w];
      const next = src.slice(i).trimStart()[0];
      if (!fn || next !== '(') return { error: fn ? `${w} needs brackets, as in ${w}(…).` : `${word[0]} isn't a function this can work out. Put column names in square brackets, as in [Units].` };
      out.push(`\u0000${w}`); continue;
    }
    if (ch === '(') {
      const prev = out[out.length - 1];
      const fn = prev?.startsWith('\u0000') ? prev.slice(1) : '';
      if (fn) out.pop();
      stack.push(fn);
      out.push(fn ? `\u0001${fn}(` : '(');
      i++; continue;
    }
    if (ch === ')') {
      if (!stack.length) return { error: 'There is a ) with no ( before it.' };
      stack.pop(); out.push(')'); i++; continue;
    }
    const two = src.slice(i, i + 2);
    if (two === '<>' || two === '<=' || two === '>=') { out.push(` ${two} `); i += 2; continue; }
    if ('+-*/^=<>,'.includes(ch)) { out.push(ch === ',' ? ', ' : ` ${ch} `); i++; continue; }
    if (ch === '&') { out.push(' || '); i++; continue; }
    return { error: `"${ch}" can't be used in a formula here.` };
  }
  if (stack.length) return { error: 'A ( is not closed.' };
  return { sql: rewriteCalls(out.join('')), refs: [...refs] };
}

/** Excel functions whose SQL form is not a plain function call. */
function rewriteCalls(s: string): string {
  // innermost first, so arguments are already plain SQL
  for (;;) {
    const m = /\u0001([A-Z]+)\(([^\u0001()]*(?:\([^\u0001()]*\)[^\u0001()]*)*)\)/.exec(s);
    if (!m) return s.replace(/\u0001/g, '');
    const [all, fn, args] = m;
    const parts = splitArgs(args);
    let sql: string;
    switch (fn) {
      case 'AND': sql = `(${parts.join(' AND ')})`; break;
      case 'OR': sql = `(${parts.join(' OR ')})`; break;
      case 'NOT': sql = `(NOT ${parts[0]})`; break;
      case 'ISBLANK': sql = `(${parts[0]} IS NULL)`; break;
      case 'TODAY': sql = 'current_date'; break;
      case 'TEXT': sql = `CAST(${parts[0]} AS VARCHAR)`; break;
      case 'VALUE': sql = `TRY_CAST(${parts[0]} AS DOUBLE)`; break;
      case 'IFERROR': sql = `coalesce(${parts.join(', ')})`; break;
      case 'IF': sql = `CASE WHEN ${parts[0]} THEN ${parts[1] ?? 'TRUE'} ELSE ${parts[2] ?? 'FALSE'} END`; break;
      case 'ROUND': sql = `round(${parts[0]}, ${parts[1] ?? '0'})`; break;
      default: sql = `${FUNCS[fn]}(${parts.join(', ')})`;
    }
    s = s.replace(all, sql);
  }
}

function splitArgs(args: string): string[] {
  const out: string[] = [];
  let depth = 0, cur = '', quote = false;
  for (const ch of args) {
    if (ch === "'") quote = !quote;
    if (!quote && ch === '(') depth++;
    if (!quote && ch === ')') depth--;
    if (!quote && depth === 0 && ch === ',') { out.push(cur.trim()); cur = ''; continue; }
    cur += ch;
  }
  if (cur.trim() || out.length) out.push(cur.trim());
  return out;
}

/** The formula columns a table has after its steps so far, with the columns each reads. */
export function formulaColumns(edits: readonly BigEdit[], base: string[]): Map<string, { formula: string; refs: string[]; type: string }> {
  const cols = base.slice();
  const out = new Map<string, { formula: string; refs: string[]; type: string }>();
  for (const e of edits) {
    if (e.op === 'addColumn') {
      if (e.formula) { const f = formulaToSql(e.formula, cols); if ('sql' in f) out.set(e.name, { formula: e.formula, refs: f.refs, type: e.type }); }
      cols.push(e.name);
    } else if (e.op === 'renameColumn') {
      const i = cols.indexOf(e.from); if (i >= 0) cols[i] = e.to;
      const rename = (f: string) => f.replace(/\[@?([^\]]+)\]/g, (m, n: string) => (n.trim().toLowerCase() === e.from.toLowerCase() ? `[${e.to}]` : m));
      for (const [k, v] of [...out]) { out.delete(k); out.set(k === e.from ? e.to : k, { ...v, formula: rename(v.formula), refs: v.refs.map(r => (r === e.from ? e.to : r)) }); }
    } else if (e.op === 'dropColumn') {
      cols.splice(cols.indexOf(e.name), 1);
      out.delete(e.name);
      // a formula that read the dropped column keeps the values it had
      for (const [k, v] of [...out]) if (v.refs.includes(e.name)) out.delete(k);
    }
  }
  return out;
}

/** After a row changes, its formula columns are worked out again. */
export function recalcSql(view: string, edits: readonly BigEdit[], base: string[], rid: number, changed: string | null): string[] {
  const cols = columnsAfter(edits, base);
  const out: string[] = [];
  for (const [name, f] of formulaColumns(edits, base)) {
    if (changed !== null && !f.refs.includes(changed)) continue;
    const s = formulaToSql(f.formula, cols);
    if ('sql' in s) out.push(`UPDATE ${qi(view)} SET ${qi(name)} = TRY_CAST(${s.sql} AS ${f.type}) WHERE ${RID} = ${rid}`);
  }
  return out;
}

/** Column names after a list of steps. */
export function columnsAfter(edits: readonly BigEdit[], base: string[]): string[] {
  const cols = base.slice();
  for (const e of edits) {
    if (e.op === 'addColumn') cols.push(e.name);
    else if (e.op === 'renameColumn') { const i = cols.indexOf(e.from); if (i >= 0) cols[i] = e.to; }
    else if (e.op === 'dropColumn') { const i = cols.indexOf(e.name); if (i >= 0) cols.splice(i, 1); }
  }
  return cols;
}
