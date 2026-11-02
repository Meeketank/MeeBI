// Edits to a big table. The rows stay in DuckDB, so an edit is kept in the workbook as a small
// step (set a cell, delete rows, add a row, add, rename or drop a column) and replayed on the
// DuckDB copy: after a reload the file is read again and the steps run on it, and undo or redo
// in MeeBI simply leaves a different list of steps, which the DuckDB copy is brought in line with.
//
// Rows are named by a stable id (__rid): the row's position in the file, or a new number for a
// row added later, so a step still finds its row after other rows are deleted.

import type { BigCellChange, BigEdit, BigFlashPiece, BigTableRef, BigTextFn, Raw } from './types';
import { properSql, rowFormulaToSql } from './bigFormulaSql';

export type { BigEdit, BigTextFn };

/** The hidden column that names each row. */
export const RID = '__rid';

/** A file's own column with the hidden row id's name (DuckDB names ignore case) and the free name it moves to. */
export function ridClash(columns: string[]): { from: string; to: string } | null {
  const from = columns.find(c => c.toLowerCase() === RID);
  if (!from) return null;
  const low = new Set(columns.map(c => c.toLowerCase()));
  let to = `${from} (file)`;
  for (let i = 2; low.has(to.toLowerCase()); i++) to = `${from} (file ${i})`;
  return { from, to };
}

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
    case 'set': return [`UPDATE ${t} SET ${qi(e.col)} = ${sqlLiteral(e.value, e.type)} WHERE ${RID} = ${e.rid}`, ...formulaCellSql(t, [e], cols)];
    case 'cells': return [...cellsSql(t, e.cells, 'value'), ...formulaCellSql(t, e.cells, cols)];
    case 'appendRows': return e.rows.length ? [`INSERT INTO ${t} (${[...e.cols.map(qi), RID].join(', ')}) VALUES ${e.rows.map((r, k) => `(${[...e.types.map((ty, i) => sqlLiteral(r[i] ?? null, ty)), String(e.rids[k])].join(', ')})`).join(', ')}`] : [];
    case 'fillColumn': {
      const f = e.formula ? formulaToSql(e.formula, cols ?? []) : null;
      return [f && 'sql' in f ? `UPDATE ${t} SET ${qi(e.col)} = TRY_CAST(${f.sql} AS ${e.type})` : `UPDATE ${t} SET ${qi(e.col)} = ${sqlLiteral(e.value, e.type)}`];
    }
    case 'delete': return e.rids.length ? [`DELETE FROM ${t} WHERE ${RID} IN (${e.rids.join(',')})`] : [];
    case 'deleteWhere': return [`DELETE FROM ${t} WHERE ${whereEquals(e.col, e.type, e.value)}`];
    case 'append': return [`INSERT INTO ${t} (${[...e.cols.map(qi), RID].join(', ')}) VALUES (${[...e.values.map((v, i) => sqlLiteral(v, e.types[i])), String(e.rid)].join(', ')})`];
    case 'addColumn': {
      const add = `ALTER TABLE ${t} ADD COLUMN ${qi(e.name)} ${e.type}`;
      const f = e.formula ? formulaToSql(e.formula, cols ?? []) : null;
      if (e.split) return [add, `UPDATE ${t} SET ${qi(e.name)} = TRY_CAST(NULLIF(trim(split_part(CAST(${qi(e.split.col)} AS VARCHAR), ${qs(e.split.delim)}, ${e.split.part})), '') AS ${e.type})`];
      return f && 'sql' in f ? [add, `UPDATE ${t} SET ${qi(e.name)} = TRY_CAST(${f.sql} AS ${e.type})`] : [add];
    }
    case 'renameColumn': return [`ALTER TABLE ${t} RENAME COLUMN ${qi(e.from)} TO ${qi(e.to)}`];
    case 'dropColumn': return [`ALTER TABLE ${t} DROP COLUMN ${qi(e.name)}`];
    case 'transform': {
      const c = qi(e.col);
      if (e.fn === 'fillDown') return [`UPDATE ${t} SET ${c} = f.v FROM (${fillDownFrom(t, c, e.type, RID)}) AS f WHERE ${t}.${RID} = f.r AND f.blank AND f.v IS NOT NULL`];
      if (typeKind(e.type) !== 'text') return [];
      const x = textFnSql(e.fn, c);
      return [`UPDATE ${t} SET ${c} = ${x} WHERE ${c} IS DISTINCT FROM ${x}`];
    }
    case 'replace': {
      const c = qi(e.col);
      const rx = replaceRegex(e);
      if (rx) {
        // match case off, whole cell or a pattern: worked out as a regular expression
        const s = typeKind(e.type) === 'text' ? c : `CAST(${c} AS VARCHAR)`;
        const to = e.regex ? e.to.replace(/\$(\d)/g, '\\$1') : e.to.replace(/\\/g, '\\\\');
        const out = `regexp_replace(${s}, ${qs(rx.re)}, ${qs(to)}, ${qs(rx.flags + 'g')})`;
        const hit = `regexp_matches(${s}, ${qs(rx.re)}, ${qs(rx.flags)})`;
        return typeKind(e.type) === 'text' ? [`UPDATE ${t} SET ${c} = ${out} WHERE ${hit}`] : [`UPDATE ${t} SET ${c} = coalesce(TRY_CAST(${out} AS ${e.type}), ${c}) WHERE ${hit}`];
      }
      if (typeKind(e.type) === 'text') return [`UPDATE ${t} SET ${c} = replace(${c}, ${qs(e.find)}, ${qs(e.to)}) WHERE strpos(${c}, ${qs(e.find)}) > 0`];
      // a number or date is changed as text and read back; one that no longer fits keeps its value
      const s = `CAST(${c} AS VARCHAR)`;
      return [`UPDATE ${t} SET ${c} = coalesce(TRY_CAST(replace(${s}, ${qs(e.find)}, ${qs(e.to)}) AS ${e.type}), ${c}) WHERE strpos(${s}, ${qs(e.find)}) > 0`];
    }
    case 'retype': return [`ALTER TABLE ${t} ALTER COLUMN ${qi(e.col)} SET DATA TYPE ${e.to} USING ${convertSql(qi(e.col), e.from, e.to, e.order)}`];
    case 'dedupe': {
      const keys = e.keys?.length ? e.keys : cols;
      if (!keys?.length) return [];
      return [`DELETE FROM ${t} WHERE ${RID} IN (SELECT r FROM (SELECT ${RID} AS r, row_number() OVER (PARTITION BY ${keys.map(qi).join(', ')} ORDER BY ${RID}) AS n FROM ${t}) WHERE n > 1)`];
    }
    case 'dropBlankRows': return cols?.length ? [`DELETE FROM ${t} WHERE ${blankRowSql(cols)}`] : [];
    case 'flashFill': {
      const x = flashFillSql(e.pieces);
      return x ? [`UPDATE ${t} SET ${qi(e.col)} = ${x} WHERE (${qi(e.col)} IS NULL OR ${qi(e.col)} = '') AND ${x} IS NOT NULL`] : [];
    }
  }
}

/** A value as the text Flash Fill reads its words from: the same text sourceTextSql gives in DuckDB. */
export function flashSourceText(v: Raw, type: string): string {
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') {
    if (typeKind(type) === 'date') return serialToIso(v, /^TIMESTAMP/i.test(type));
    return String(Number(v.toPrecision(15)));
  }
  return String(v);
}

// ── Flash Fill on every row: the pattern learnt in engine/flashfill.ts, written in SQL ──
const WORD = 'A-Za-z0-9À-ɏ';
/** A column's value as the text Flash Fill read its words from (flashSourceText gives the same in JS). */
function sourceTextSql(c: string): string {
  return `coalesce(CASE WHEN typeof(${c}) IN ('DOUBLE', 'FLOAT') OR typeof(${c}) LIKE 'DECIMAL%' THEN format('{:.15g}', CAST(${c} AS DOUBLE)) WHEN typeof(${c}) = 'BOOLEAN' THEN upper(CAST(${c} AS VARCHAR)) ELSE CAST(${c} AS VARCHAR) END, '')`;
}
/** A Flash Fill pattern as one SQL expression, or null when a part of it can't be written in SQL. */
export function flashFillSql(pieces: readonly BigFlashPiece[]): string | null {
  const parts: string[] = [];
  for (const p of pieces) {
    if (p.kind === 'lit') { parts.push(qs(p.text)); continue; }
    const src = sourceTextSql(qi(p.col));
    const words = `regexp_extract_all(${src}, '[${WORD}]+')`;
    const cased = (w: string) => (p.mode === 'upper' ? `upper(${w})` : p.mode === 'lower' ? `lower(${w})` : p.mode === 'proper' ? `(upper(left(${w}, 1)) || lower(substr(${w}, 2)))` : w);
    if (p.rest) {
      // the rest of the text from that word on; counted from the end it would need the word's place
      if (p.fromEnd) return null;
      const rest = `regexp_extract(${src}, '^(?:[^${WORD}]*[${WORD}]+){${p.idx}}[^${WORD}]*(.*)$', 1)`;
      parts.push(`CASE WHEN len(${words}) > ${p.idx} THEN ${cased(rest)} END`);
      continue;
    }
    const w = `${words}[${p.fromEnd ? -(p.idx + 1) : p.idx + 1}]`;
    parts.push(p.initial ? `left(${cased(w)}, 1)` : cased(w));
  }
  return parts.length ? `(${parts.join(' || ')})` : null;
}

// ── whole-column clean-ups, written in SQL so they run on every row in DuckDB ──

export { properSql };

/** A text clean-up of one value, as the in-memory tables do it. */
export function textFnSql(fn: Exclude<BigTextFn, 'fillDown'>, x: string): string {
  switch (fn) {
    case 'trim': return `trim(regexp_replace(${x}, '\\s+', ' ', 'g'))`;
    case 'clean': return `trim(regexp_replace(regexp_replace(${x}, '[\\x00-\\x1f\\x{a0}]', ' ', 'g'), '\\s+', ' ', 'g'))`;
    case 'upper': return `upper(${x})`;
    case 'lower': return `lower(${x})`;
    case 'proper': return properSql(x);
  }
}

/** Each row with whether its value is blank and the last value above it that isn't (in row order). */
function fillDownFrom(t: string, c: string, type: string, rid: string): string {
  const text = typeKind(type) === 'text';
  const blank = text ? `(${c} IS NULL OR ${c} = '')` : `${c} IS NULL`;
  const value = text ? `NULLIF(${c}, '')` : c;
  return `SELECT ${rid} AS r, ${blank} AS blank, last_value(${value} IGNORE NULLS) OVER (ORDER BY ${rid} ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW) AS v FROM ${t}`;
}

/** A row with every column empty. */
function blankRowSql(cols: string[]): string {
  return cols.map(c => `coalesce(CAST(${qi(c)} AS VARCHAR), '') = ''`).join(' AND ');
}

const DATE_FORMATS: Record<'dmy' | 'mdy' | 'ymd', string[]> = {
  dmy: ['%d/%m/%Y', '%d-%m-%Y', '%d.%m.%Y', '%d/%m/%y', '%d-%m-%y', '%d %b %Y', '%d-%b-%Y', '%d %B %Y', '%b %d, %Y', '%B %d, %Y', '%Y/%m/%d', '%Y-%m-%d %H:%M:%S', '%d/%m/%Y %H:%M', '%d/%m/%Y %H:%M:%S'],
  mdy: ['%m/%d/%Y', '%m-%d-%Y', '%m.%d.%Y', '%m/%d/%y', '%m-%d-%y', '%d %b %Y', '%d-%b-%Y', '%d %B %Y', '%b %d, %Y', '%B %d, %Y', '%Y/%m/%d', '%Y-%m-%d %H:%M:%S', '%m/%d/%Y %H:%M', '%m/%d/%Y %H:%M:%S'],
  ymd: ['%Y/%m/%d', '%Y.%m.%d', '%Y%m%d', '%Y-%m-%d %H:%M:%S', '%Y/%m/%d %H:%M', '%d %b %Y', '%b %d, %Y'],
};

/** A column's value converted to another type: NULL where it doesn't convert. */
export function convertSql(x: string, from: string, to: string, order: 'dmy' | 'mdy' | 'ymd' = 'dmy'): string {
  const kind = typeKind(to), text = typeKind(from) === 'text';
  if (kind === 'text') return `CAST(${x} AS VARCHAR)`;
  if (kind === 'number' && text) {
    // "1,234", "₹ 50", "(12)" for -12 and "15%" for 0.15, read as the in-memory tables read them
    return `CASE WHEN regexp_matches(${x}, '%\\s*$') THEN TRY_CAST(regexp_replace(${x}, '[%,\\s]', '', 'g') AS DOUBLE) / 100 ELSE TRY_CAST(regexp_replace(regexp_replace(${x}, '[,\\s₹$€£]', '', 'g'), '^\\((.*)\\)$', '-\\1') AS DOUBLE) END`;
  }
  if (kind === 'date' && text) return `coalesce(TRY_CAST(${x} AS DATE), TRY_CAST(try_strptime(${x}, [${DATE_FORMATS[order].map(qs).join(', ')}]) AS DATE))`;
  return `TRY_CAST(${x} AS ${to})`;
}

/**
 * How many values or rows a step would change, worked out before it is made (for the message, and so
 * a step that changes nothing isn't kept). For a retype: the values that convert, the ones that would
 * become blank, and one of those as an example.
 */
export function stepCountSql(view: string, e: BigEdit, cols: string[], rid = RID): string | null {
  const t = qi(view);
  switch (e.op) {
    case 'transform': {
      const c = qi(e.col);
      if (e.fn === 'fillDown') return `SELECT COUNT(*) FROM (${fillDownFrom(t, c, e.type, rid)}) WHERE blank AND v IS NOT NULL`;
      if (typeKind(e.type) !== 'text') return 'SELECT 0';
      return `SELECT COUNT(*) FROM ${t} WHERE ${c} IS DISTINCT FROM ${textFnSql(e.fn, c)}`;
    }
    case 'replace': {
      const rx = replaceRegex(e);
      return rx ? `SELECT COUNT(*) FROM ${t} WHERE regexp_matches(CAST(${qi(e.col)} AS VARCHAR), ${qs(rx.re)}, ${qs(rx.flags)})` : `SELECT COUNT(*) FROM ${t} WHERE strpos(CAST(${qi(e.col)} AS VARCHAR), ${qs(e.find)}) > 0`;
    }
    case 'retype': {
      const c = qi(e.col), v = convertSql(c, e.from, e.to, e.order);
      const filled = `coalesce(CAST(${c} AS VARCHAR), '') <> ''`;
      return `SELECT COUNT(*) FILTER (WHERE ${filled} AND ${v} IS NOT NULL), COUNT(*) FILTER (WHERE ${filled} AND ${v} IS NULL), first(CAST(${c} AS VARCHAR)) FILTER (WHERE ${filled} AND ${v} IS NULL) FROM ${t}`;
    }
    case 'dedupe': { const keys = e.keys?.length ? e.keys : cols; return keys.length ? `SELECT COUNT(*) FROM (SELECT row_number() OVER (PARTITION BY ${keys.map(qi).join(', ')}) AS n FROM ${t}) WHERE n > 1` : 'SELECT 0'; }
    case 'dropBlankRows': return cols.length ? `SELECT COUNT(*) FROM ${t} WHERE ${blankRowSql(cols)}` : 'SELECT 0';
    case 'flashFill': { const x = flashFillSql(e.pieces); return x ? `SELECT COUNT(*) FROM ${t} WHERE (${qi(e.col)} IS NULL OR ${qi(e.col)} = '') AND ${x} IS NOT NULL` : 'SELECT 0'; }
    default: return null;
  }
}

/**
 * Cells given a formula that reads only its own row: DuckDB works the value out (the value kept
 * in the step is what MeeBI showed when it was typed), so a fill down a million rows is one statement.
 */
function formulaCellSql(t: string, cells: readonly { rid: number; col: string; type: string; formula?: string }[], cols?: string[]): string[] {
  if (!cols) return [];
  const groups = new Map<string, { col: string; type: string; sql: string; rids: number[] }>();
  for (const c of cells) {
    if (!c.formula) continue;
    const s = formulaToSql(c.formula, cols);
    if (!('sql' in s) || s.refs.includes(c.col)) continue;
    const k = `${c.col}\u0001${c.type}\u0001${s.sql}`;
    const g = groups.get(k);
    if (g) g.rids.push(c.rid); else groups.set(k, { col: c.col, type: c.type, sql: s.sql, rids: [c.rid] });
  }
  const out: string[] = [];
  for (const g of groups.values()) for (let i = 0; i < g.rids.length; i += 5000) out.push(`UPDATE ${t} SET ${qi(g.col)} = TRY_CAST(${g.sql} AS ${g.type}) WHERE ${RID} IN (${g.rids.slice(i, i + 5000).join(',')})`);
  return out;
}

/** The columns a big table had before its steps (the file's own columns), from the columns it has now. */
export function baseColumns(ref: BigTableRef): string[] {
  const cols = ref.columns.map(c => c.name);
  const edits = ref.edits ?? [];
  for (let i = edits.length - 1; i >= 0; i--) {
    const e = edits[i];
    if (e.op === 'addColumn') { const k = cols.lastIndexOf(e.name); if (k >= 0) cols.splice(k, 1); }
    else if (e.op === 'renameColumn') { const k = cols.indexOf(e.to); if (k >= 0) cols[k] = e.from; }
    else if (e.op === 'dropColumn') cols.push(e.name);
  }
  return cols;
}

/** Many cells set in one statement per column: the new values, or the old ones to take it back. */
function cellsSql(t: string, cells: readonly BigCellChange[], which: 'value' | 'old'): string[] {
  const byCol = new Map<string, BigCellChange[]>();
  for (const c of cells) { const l = byCol.get(c.col); if (l) l.push(c); else byCol.set(c.col, [c]); }
  return [...byCol].map(([col, l]) => `UPDATE ${t} SET ${qi(col)} = CAST(v.x AS ${l[0].type}) FROM (VALUES ${l.map(c => `(${c.rid}, ${sqlLiteral(c[which], c.type)})`).join(', ')}) AS v(r, x) WHERE ${t}.${RID} = v.r`);
}

/** The statements that take a step back, or null when only reading the file again can (deleted rows are gone). */
export function undoSql(view: string, e: BigEdit): string[] | null {
  const t = qi(view);
  switch (e.op) {
    case 'set': return [`UPDATE ${t} SET ${qi(e.col)} = ${sqlLiteral(e.old, e.type)} WHERE ${RID} = ${e.rid}`];
    case 'append': return [`DELETE FROM ${t} WHERE ${RID} = ${e.rid}`];
    case 'cells': return cellsSql(t, e.cells, 'old');
    case 'appendRows': return e.rids.length ? [`DELETE FROM ${t} WHERE ${RID} IN (${e.rids.join(',')})`] : [];
    case 'addColumn': return [`ALTER TABLE ${t} DROP COLUMN ${qi(e.name)}`];
    case 'renameColumn': return [`ALTER TABLE ${t} RENAME COLUMN ${qi(e.to)} TO ${qi(e.from)}`];
    // numbers or dates made text read back exactly; other conversions lose what didn't convert
    case 'retype': return typeKind(e.to) === 'text' && typeKind(e.from) !== 'text' ? [`ALTER TABLE ${t} ALTER COLUMN ${qi(e.col)} SET DATA TYPE ${e.from} USING TRY_CAST(${qi(e.col)} AS ${e.from})`] : null;
    default: return null;
  }
}

/** A replace that is not a plain, case-sensitive piece of text, as a regular expression and its flags. */
function replaceRegex(e: Extract<BigEdit, { op: 'replace' }>): { re: string; flags: string } | null {
  if (!e.regex && !e.whole && e.matchCase !== false) return null;
  const body = e.regex ? e.find : e.find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return { re: e.whole ? `^(?:${body})$` : body, flags: e.matchCase === false ? 'i' : '' };
}

/** One condition of a big table's filter, as on a sheet's filter (values ticked, or a rule). */
export interface BigCriterion { col: string; type: string; op: string; value?: Raw; value2?: Raw; values?: Raw[] }

/** The SQL test for one filter condition over every row of the table. */
export function criterionSql(view: string, k: BigCriterion): string {
  const c = qi(k.col), t = qi(view), kind = typeKind(k.type);
  const s = `CAST(${c} AS VARCHAR)`;
  const blank = kind === 'text' ? `(${c} IS NULL OR ${c} = '')` : `${c} IS NULL`;
  const like = (pre: string, post: string) => `${s} ILIKE ${qs(pre + String(k.value ?? '').replace(/([%_\\])/g, '\\$1') + post)} ESCAPE '\\'`;
  const lit = (v: Raw | undefined) => (kind === 'text' ? qs(String(v ?? '')) : sqlLiteral(v ?? null, k.type));
  const cmp = (o: string) => (kind === 'text' ? `lower(${c}) ${o} lower(${lit(k.value)})` : `${c} ${o} ${lit(k.value)}`);
  const n = Math.max(1, Math.floor(Number(k.value) || 10));
  switch (k.op) {
    case 'values': {
      const vals = k.values ?? [];
      const some = vals.filter(v => v !== null && v !== '');
      const parts = some.length ? [`${c} IN (${some.map(v => sqlLiteral(v, k.type)).join(', ')})`] : [];
      if (some.length < vals.length) parts.push(blank);
      return parts.length ? `(${parts.join(' OR ')})` : 'FALSE';
    }
    case 'eq': return cmp('=');
    case 'neq': return `(${cmp('<>')} OR ${c} IS NULL)`;
    case 'gt': return cmp('>');
    case 'gte': return cmp('>=');
    case 'lt': return cmp('<');
    case 'lte': return cmp('<=');
    case 'between': return kind === 'text' ? `lower(${c}) BETWEEN lower(${lit(k.value)}) AND lower(${lit(k.value2)})` : `${c} BETWEEN ${lit(k.value)} AND ${lit(k.value2)}`;
    case 'contains': case 'has': return like('%', '%');
    case 'notContains': case 'hasNot': return `(${c} IS NULL OR NOT (${like('%', '%')}))`;
    case 'begins': return like('', '%');
    case 'ends': return like('%', '');
    case 'blank': return blank;
    case 'notBlank': return `NOT ${blank}`;
    case 'top10': return `${c} >= (SELECT min(x) FROM (SELECT ${c} AS x FROM ${t} WHERE ${c} IS NOT NULL ORDER BY ${c} DESC LIMIT ${n}))`;
    case 'bottom10': return `${c} <= (SELECT max(x) FROM (SELECT ${c} AS x FROM ${t} WHERE ${c} IS NOT NULL ORDER BY ${c} ASC LIMIT ${n}))`;
    case 'top10pct': return `${c} >= (SELECT quantile_disc(${c}, ${1 - Math.min(100, n) / 100}) FROM ${t})`;
    case 'bottom10pct': return `${c} <= (SELECT quantile_disc(${c}, ${Math.min(100, n) / 100}) FROM ${t})`;
    case 'aboveAvg': return `${c} > (SELECT avg(${c}) FROM ${t})`;
    case 'belowAvg': return `${c} < (SELECT avg(${c}) FROM ${t})`;
    case 'duplicate': return `${c} IN (SELECT ${c} FROM ${t} WHERE ${c} IS NOT NULL GROUP BY ${c} HAVING COUNT(*) > 1)`;
    case 'unique': return `${c} IN (SELECT ${c} FROM ${t} WHERE ${c} IS NOT NULL GROUP BY ${c} HAVING COUNT(*) = 1)`;
    default: return 'TRUE';
  }
}

export function whereEquals(col: string, type: string, value: Raw): string {
  return value === null || value === '' ? `${qi(col)} IS NULL` : `${qi(col)} = ${sqlLiteral(value, type)}`;
}

/**
 * One pass over every row for the Data tab's column list: the row count, then for each column its
 * distinct values, blanks, and smallest and largest value (numbers and dates only).
 */
export function columnStatsSql(view: string, columns: readonly { name: string; type: string }[]): string {
  const parts = ['COUNT(*)'];
  for (const col of columns) {
    const c = qi(col.name), kind = typeKind(col.type);
    if (kind === 'text') parts.push(`COUNT(DISTINCT NULLIF(${c}, ''))`, `COUNT(*) FILTER (WHERE ${c} IS NULL OR ${c} = '')`);
    else parts.push(`COUNT(DISTINCT ${c})`, `COUNT(*) - COUNT(${c})`);
    parts.push(...(kind === 'number' || kind === 'date' ? [`MIN(${c})`, `MAX(${c})`] : ['NULL', 'NULL']));
  }
  return `SELECT ${parts.join(', ')} FROM ${qi(view)}`;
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
  for (const e of ref.edits ?? []) {
    if (e.op === 'append') n = Math.max(n, e.rid + 1);
    else if (e.op === 'appendRows') for (const r of e.rids) n = Math.max(n, r + 1);
  }
  return n;
}

/** The table reference after a step: its row count, columns and list of steps. */
export function withBigEdit(ref: BigTableRef, e: BigEdit): BigTableRef {
  const next: BigTableRef = { ...ref, fileRows: ref.fileRows ?? ref.rows, edits: [...(ref.edits ?? []), e] };
  switch (e.op) {
    case 'delete': next.rows = Math.max(0, ref.rows - e.rids.length); break;
    case 'deleteWhere': next.rows = Math.max(0, ref.rows - e.count); break;
    case 'append': next.rows = ref.rows + 1; break;
    case 'appendRows': next.rows = ref.rows + e.rows.length; break;
    case 'addColumn': next.columns = [...ref.columns, { name: e.name, type: e.type }]; break;
    case 'renameColumn': next.columns = ref.columns.map(c => (c.name === e.from ? { ...c, name: e.to } : c)); break;
    case 'dropColumn': next.columns = ref.columns.filter(c => c.name !== e.name); break;
    case 'retype': next.columns = ref.columns.map(c => (c.name === e.col ? { ...c, type: e.to } : c)); break;
    case 'dedupe': case 'dropBlankRows': next.rows = Math.max(0, ref.rows - e.count); break;
  }
  return next;
}

/** Changes whenever the rows do, so cached answers and summary tables are made again. */
export function bigVersion(ref: BigTableRef): string {
  const edits = ref.edits ?? [];
  return `${ref.fileName}|${ref.fileRows ?? ref.rows}|${edits.length ? edits[edits.length - 1].id : ''}`;
}

// ── formula columns: an Excel-style formula over the row's own columns, worked out by DuckDB ──

/**
 * An Excel-style formula over a row's columns ("=[Units]*[Price]", "=IF([Region]=\"North\",1,0)",
 * "=YEAR([Date])") as a DuckDB expression, with the columns it reads (see bigFormulaSql.ts).
 */
export function formulaToSql(formula: string, columns: string[]): { sql: string; refs: string[] } | { error: string } {
  return rowFormulaToSql(formula, columns);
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
    } else if (e.op === 'transform' || e.op === 'replace' || e.op === 'retype') {
      // a formula column cleaned up or converted keeps its new values, as cells typed over do
      out.delete(e.col);
    } else if (e.op === 'fillColumn') {
      // a row formula filled down a whole column makes it a calculated column, as in an Excel table
      const f = e.formula ? formulaToSql(e.formula, cols) : null;
      if (f && 'sql' in f) out.set(e.col, { formula: e.formula!, refs: f.refs, type: e.type }); else out.delete(e.col);
    }
  }
  return out;
}

/** A formula kept in one cell of a big table's data, as on a sheet. */
export interface BigCellFormula { rid: number; col: string; type: string; formula: string }

const cellKeyOf = (rid: number, col: string) => `${rid}\u0001${col}`;
/** The key a cell formula is kept under in the map formulaCells gives. */
export const bigCellKey = cellKeyOf;

/**
 * The formulas typed into cells of the data, after a list of steps: a value typed over one, a
 * clean-up of its column or a whole-column fill takes it away; a renamed column keeps it.
 */
export function formulaCells(edits: readonly BigEdit[]): Map<string, BigCellFormula> {
  const out = new Map<string, BigCellFormula>();
  const put = (rid: number, col: string, type: string, formula: string | undefined) => {
    const k = cellKeyOf(rid, col);
    if (formula) out.set(k, { rid, col, type, formula }); else out.delete(k);
  };
  const dropCol = (col: string) => { for (const [k, v] of [...out]) if (v.col === col) out.delete(k); };
  for (const e of edits) {
    if (e.op === 'set') put(e.rid, e.col, e.type, e.formula);
    else if (e.op === 'cells') for (const c of e.cells) put(c.rid, c.col, c.type, c.formula);
    else if (e.op === 'fillColumn' || e.op === 'transform' || e.op === 'replace' || e.op === 'retype') dropCol(e.col);
    else if (e.op === 'delete') { const gone = new Set(e.rids); for (const [k, v] of [...out]) if (gone.has(v.rid)) out.delete(k); }
    else if (e.op === 'renameColumn') {
      const rename = (f: string) => f.replace(/\[@?(?:\[([^\]]*)\]|([^\[\]]+))\]/g, (m, a?: string, b?: string) => ((a ?? b ?? '').trim().toLowerCase() === e.from.toLowerCase() ? `[@[${e.to}]]` : m));
      for (const [k, v] of [...out]) {
        const col = v.col === e.from ? e.to : v.col;
        out.delete(k);
        out.set(cellKeyOf(v.rid, col), { ...v, col, formula: rename(v.formula) });
      }
    } else if (e.op === 'dropColumn') {
      dropCol(e.name);
      // a formula that read the dropped column keeps the value it had
      for (const [k, v] of [...out]) if (new RegExp(`\\[@?\\[?${e.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\]`, 'i').test(v.formula)) out.delete(k);
    }
  }
  return out;
}

/**
 * After a row (or, with no row id, every row) changes, its formula columns are worked out again,
 * and so is every formula that reads one of those (B=A*2, C=B+1: a change to A updates B, then C),
 * in an order where each formula runs after the ones it reads.
 */
export function recalcSql(view: string, edits: readonly BigEdit[], base: string[], rid: number | null, changed: string | null): string[] {
  const cols = columnsAfter(edits, base);
  const low = (x: string) => x.toLowerCase();
  interface Item { writes: string; reads: string[]; cell: boolean; sql: () => string[] }
  const items: Item[] = [];
  for (const [name, f] of formulaColumns(edits, base)) {
    const s = formulaToSql(f.formula, cols);
    if ('sql' in s) items.push({ writes: name, reads: s.refs, cell: false, sql: () => [`UPDATE ${qi(view)} SET ${qi(name)} = TRY_CAST(${s.sql} AS ${f.type})${rid === null ? '' : ` WHERE ${RID} = ${rid}`}`] });
  }
  // formulas typed into single cells that read their own row are worked out again too, one group per column
  const cellsByCol = new Map<string, BigCellFormula[]>();
  for (const f of formulaCells(edits).values()) {
    if (rid !== null && f.rid !== rid) continue;
    const s = formulaToSql(f.formula, cols);
    if (!('sql' in s) || s.refs.includes(f.col)) continue;
    const list = cellsByCol.get(f.col) ?? [];
    list.push(f); cellsByCol.set(f.col, list);
  }
  for (const [col, list] of cellsByCol) {
    const reads = [...new Set(list.flatMap(f => { const s = formulaToSql(f.formula, cols); return 'sql' in s ? s.refs : []; }))];
    items.push({ writes: col, reads, cell: true, sql: () => formulaCellSql(qi(view), list, cols) });
  }
  // which formulas are due: those reading the changed column, then those reading what they write, and so on
  let due: Item[];
  if (changed === null) due = items;
  else {
    const dirty = new Set([low(changed)]);
    const picked = new Set<Item>();
    for (let grew = true; grew;) {
      grew = false;
      for (const it of items) if (!picked.has(it) && it.reads.some(r => dirty.has(low(r)))) { picked.add(it); dirty.add(low(it.writes)); grew = true; }
    }
    due = items.filter(it => picked.has(it));
  }
  // each one after the formulas it reads (a column's own formula before single cells typed over it);
  // a loop between formulas keeps the order they were made in
  const ordered: Item[] = [];
  const placed = new Set<Item>();
  const visiting = new Set<Item>();
  const visit = (it: Item) => {
    if (placed.has(it) || visiting.has(it)) return;
    visiting.add(it);
    for (const dep of due) if (dep !== it && (it.reads.some(r => low(r) === low(dep.writes)) || (it.cell && !dep.cell && low(dep.writes) === low(it.writes)))) visit(dep);
    visiting.delete(it);
    placed.add(it); ordered.push(it);
  };
  due.forEach(visit);
  return ordered.flatMap(it => it.sql());
}

/**
 * Formulas typed into single cells that read other rows (=I3-I2, =SUM(I2:I10)). They are worked
 * out when typed but DuckDB can't work them out again, so after a change they may be out of date.
 */
export function crossRowFormulaCells(edits: readonly BigEdit[], base: string[]): BigCellFormula[] {
  const cols = columnsAfter(edits, base);
  return [...formulaCells(edits).values()].filter(f => { const s = formulaToSql(f.formula, cols); return !('sql' in s) || s.refs.includes(f.col); });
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
