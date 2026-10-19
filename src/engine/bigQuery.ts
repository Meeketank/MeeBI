// Visual queries on big tables: a table above the big-table threshold stays in
// DuckDB, and a visual's query (groups, filters, measures, relationships) is
// written as one SQL statement that DuckDB runs where the data is. Only the
// groups come back. The keys of the groups are made the same way as the
// in-memory path makes them, so slicers, cross-filtering and sorting work the
// same on both.
//
// What cannot be written as SQL returns null, and the caller runs the
// in-memory path instead.

import { finishQuery, type QueryInput, type QueryRow, type QueryResult } from './query';
import { keyOf, BLANK_KEY, type ColType, type CatKey, type Model, type Dataset } from './model';
import { fastMeasure, type FastAgg } from './columnar';
import { isError, type Relationship, type VisualFilter, type Value, type DateLevel, type Raw } from './types';

export interface SqlColumn { name: string; type: ColType }
export interface SqlTable {
  id: string;
  /** the SQL name of the view or table */
  relation: string;
  columns: SqlColumn[];
  /** a column holding the original row order (tables copied from the workbook have one) */
  rowNumber?: string;
}
export interface SqlSchema { tables: SqlTable[]; relationships: Relationship[] }
export interface SqlValue {
  table: string; column?: string; agg: FastAgg; measure?: boolean;
  /** read from a summary table: adds up partial sums, counts, minimums or maximums (avg: sum over count) */
  pre?: { kind: 'sum' | 'avg' | 'min' | 'max' | 'count'; col: string; den?: string };
}

export interface FoldedVisual {
  sql: string;
  totalsSql: string;
  dims: { type: ColType; level?: DateLevel }[];
  values: SqlValue[];
  limit: number;
}

const qi = (s: string) => '"' + s.replace(/"/g, '""') + '"';
const qs = (s: string) => `'${s.replace(/'/g, "''")}'`;
const num = (n: number) => `${qs(String(n))}::DOUBLE`;

/** DuckDB column type to the model's column type. */
export function duckType(t: string): ColType {
  const u = t.toUpperCase();
  if (/^(DATE|TIMESTAMP|TIMESTAMPTZ|TIMESTAMP WITH TIME ZONE|TIMESTAMP_S|TIMESTAMP_MS|TIMESTAMP_NS)$/.test(u)) return 'date';
  if (u === 'BOOLEAN') return 'bool';
  if (/^(TINYINT|SMALLINT|INTEGER|BIGINT|HUGEINT|UTINYINT|USMALLINT|UINTEGER|UBIGINT|FLOAT|DOUBLE|REAL)$/.test(u) || u.startsWith('DECIMAL')) return 'number';
  return 'text';
}

/** A date or timestamp as an Excel serial, exactly as the Arrow reader turns it into one. */
const serial = (x: string) => `(epoch_ms(CAST(${x} AS TIMESTAMP)) / 86400000.0 + 25569)`;
const asText = (x: string) => `CAST(${x} AS VARCHAR)`;
const isBlankText = (x: string) => `(${x} IS NULL OR ${asText(x)} = '')`;

/** The same key a relationship lookup uses (keyOf(v, 'text')), as SQL, with '#' for blank. */
function joinKey(x: string, type: ColType): string {
  const inner = type === 'number' ? `'n' || CAST(CAST(${x} AS DOUBLE) AS VARCHAR)`
    : type === 'date' ? `'n' || CAST(${serial(x)} AS VARCHAR)`
    : type === 'bool' ? `'b' || CAST(${x} AS VARCHAR)`
    : `'s' || NULLIF(lower(trim(${asText(x)})), '')`;
  return `coalesce(${inner}, '#')`;
}

/** A value that groups dates the way a date level does (any date in the same year, month and so on). */
export function levelExpr(x: string, level: DateLevel): string {
  // the CASE keeps a blank date blank (date_trunc on a missing date can give -infinity)
  return `CASE WHEN ${x} IS NULL THEN NULL ELSE ${levelValue(x, level)} END`;
}
function levelValue(x: string, level: DateLevel): string {
  switch (level) {
    case 'year': return `date_trunc('year', CAST(${x} AS DATE))`;
    case 'quarter': return `date_trunc('quarter', CAST(${x} AS DATE))`;
    case 'yearMonth': return `date_trunc('month', CAST(${x} AS DATE))`;
    case 'month': return `make_date(2000, month(${x}), 1)`;
    case 'day': return `CAST(${x} AS DATE)`;
    case 'weekday': return `(DATE '2000-01-02' + CAST(dayofweek(${x}) AS INTEGER))`;
  }
}

/** A filter on kept category keys, as SQL. */
function keysPredicate(x: string, type: ColType, level: DateLevel | undefined, keys: string[]): string {
  const parts: string[] = [];
  const texts: string[] = [], nums: number[] = [];
  for (const k of keys) {
    let m: RegExpMatchArray | null;
    if (k === BLANK_KEY) parts.push(type === 'text' ? isBlankText(x) : `${x} IS NULL`);
    else if (type === 'date' && level) {
      if ((m = k.match(/^ym(-?\d+)-(\d+)$/))) parts.push(`(year(${x}) = ${+m[1]} AND month(${x}) = ${+m[2]})`);
      else if ((m = k.match(/^y(-?\d+)$/))) parts.push(`year(${x}) = ${+m[1]}`);
      else if ((m = k.match(/^q(-?\d+)-(\d)$/))) parts.push(`(year(${x}) = ${+m[1]} AND quarter(${x}) = ${+m[2]})`);
      else if ((m = k.match(/^m(\d+)$/))) parts.push(`month(${x}) = ${+m[1]}`);
      else if ((m = k.match(/^wd(\d)$/))) parts.push(`dayofweek(${x}) = ${+m[1]}`);
      else if ((m = k.match(/^d(-?\d+)$/))) parts.push(`floor(${serial(x)}) = ${+m[1]}`);
    } else if (k.startsWith('n') && (type === 'number' || type === 'date')) { const n = Number(k.slice(1)); if (isFinite(n)) nums.push(n); }
    else if (k.startsWith('b') && type === 'bool') parts.push(`${x} = ${k === 'btrue' ? 'TRUE' : 'FALSE'}`);
    else if (k.startsWith('s') && type === 'text') texts.push(k.slice(1));
  }
  if (nums.length) parts.push(`${type === 'date' ? serial(x) : `CAST(${x} AS DOUBLE)`} IN (${nums.map(num).join(', ')})`);
  if (texts.length) parts.push(`lower(trim(${asText(x)})) IN (${texts.map(qs).join(', ')})`);
  return parts.length ? `(${parts.join(' OR ')})` : 'FALSE';
}

/** A condition filter (greater than, contains …) as SQL, or null when it cannot be written exactly. */
function opPredicate(x: string, type: ColType, f: VisualFilter): string | null {
  const v = f.value ?? '', n = Number(v), n2 = Number(f.value2);
  const low = qs(v.toLowerCase());
  const nx = type === 'date' ? serial(x) : `CAST(${x} AS DOUBLE)`;
  const str = `coalesce(lower(${asText(x)}), '')`;
  switch (f.op) {
    case 'blank': return type === 'text' ? isBlankText(x) : `${x} IS NULL`;
    case 'notBlank': return type === 'text' ? `NOT ${isBlankText(x)}` : `${x} IS NOT NULL`;
    case 'contains': case 'notContains': case 'begins': case 'ends': {
      if (type !== 'text') return null;
      const p = f.op === 'begins' ? `starts_with(${str}, ${low})` : f.op === 'ends' ? `ends_with(${str}, ${low})` : `strpos(${str}, ${low}) > 0`;
      return f.op === 'notContains' ? `NOT (${p})` : p;
    }
    case 'eq': case 'neq':
      if (type === 'text') return `${str} ${f.op === 'eq' ? '=' : '<>'} ${low}`;
      if ((type === 'number' || type === 'date') && v.trim() !== '' && !isNaN(n)) return f.op === 'eq' ? `coalesce(${nx} = ${num(n)}, FALSE)` : `coalesce(${nx} <> ${num(n)}, TRUE)`;
      return null;
    case 'gt': case 'gte': case 'lt': case 'lte': {
      if ((type !== 'number' && type !== 'date') || v.trim() === '' || isNaN(n)) return null;
      // blanks compare as text in the model ('' against the number), which only "less than" can match
      const op = { gt: '>', gte: '>=', lt: '<', lte: '<=' }[f.op];
      return `coalesce(${nx} ${op} ${num(n)}, FALSE)`;
    }
    case 'between':
      if ((type !== 'number' && type !== 'date') || isNaN(n) || isNaN(n2)) return null;
      return `coalesce(${nx} BETWEEN ${num(Math.min(n, n2))} AND ${num(Math.max(n, n2))}, FALSE)`;
  }
  return null;
}

type Hop = { fromTable: string; fromColumn: string; toTable: string; toColumn: string };

/** Many to one hops from base to target (the path the in-memory model follows), or null. */
function pathTo(rels: Relationship[], base: string, target: string): Hop[] | null {
  if (base === target) return [];
  const prev = new Map<string, Hop>();
  const seen = new Set([base]);
  const queue = [base];
  while (queue.length) {
    const t = queue.shift()!;
    if (t === target) break;
    for (const r of rels) if (r.fromTable === t && !seen.has(r.toTable)) { seen.add(r.toTable); prev.set(r.toTable, r); queue.push(r.toTable); }
  }
  if (!seen.has(target)) return null;
  const hops: Hop[] = [];
  for (let t = target; t !== base;) { const h = prev.get(t)!; hops.unshift(h); t = h.fromTable; }
  return hops;
}

/**
 * Write a visual query as SQL over the base table. `values` holds, per query value, the column
 * aggregation or fast measure it stands for (null when it has none, which stops the folding).
 */
export function foldVisualQuery(q: QueryInput, values: (SqlValue | null)[], base: string, schema: SqlSchema): FoldedVisual | null {
  const rels = schema.relationships.filter(r => r.active);
  // relationships that filter both ways change which rows a filter reaches; the in-memory path handles them
  if (rels.some(r => r.crossFilter === 'both' || r.cardinality === 'oneToOne')) return null;
  const table = (id?: string) => schema.tables.find(t => t.id === id);
  const column = (t: SqlTable, name: string) => t.columns.find(c => c.name.toLowerCase() === name.toLowerCase()) ?? t.columns.find(c => c.name.trim().toLowerCase() === name.trim().toLowerCase());
  const B = table(base);
  if (!B) return null;
  if (values.some(v => !v || v.table !== base || (!v.pre && (v.agg === 'first' || v.agg === 'none')))) return null;
  const vals = values as SqlValue[];

  // joins for dimensions on related tables (each related row once: the first one with the key)
  const joins: string[] = [];
  const aliasOf = new Map<string, string>();
  const joinPath = (hops: Hop[]): string | null => {
    let from = 'b', key = '';
    for (const h of hops) {
      key += '>' + h.toTable + ':' + h.toColumn + ':' + h.fromColumn;
      const ft = table(h.fromTable), tt = table(h.toTable);
      const fc = ft && column(ft, h.fromColumn), tc = tt && column(tt, h.toColumn);
      if (!ft || !tt || !fc || !tc) return null;
      let a = aliasOf.get(key);
      if (!a) {
        a = 'j' + (aliasOf.size + 1);
        aliasOf.set(key, a);
        const k = joinKey(qi(tc.name), tc.type);
        joins.push(`LEFT JOIN (SELECT *, 1 AS __hit FROM ${tt.relation} QUALIFY row_number() OVER (PARTITION BY ${k}${tt.rowNumber ? ` ORDER BY ${qi(tt.rowNumber)}` : ''}) = 1) ${a} ON ${joinKey(`${from}.${qi(fc.name)}`, fc.type)} = ${joinKey(`${a}.${qi(tc.name)}`, tc.type)}`);
      }
      from = a;
    }
    return from;
  };

  const dims = [...q.category, ...(q.series ? [q.series] : [])];
  const groupCols: string[] = [];
  const dimInfo: FoldedVisual['dims'] = [];
  const hitAliases = new Set<string>();
  for (const [i, d] of dims.entries()) {
    const t = table(d.table);
    const c = t && d.column ? column(t, d.column) : undefined;
    if (!t || !c) return null;
    const hops = pathTo(rels, base, t.id);
    if (!hops) return null;
    const a = joinPath(hops);
    if (!a) return null;
    // measures only see rows that reach the related row (as a filter on the dimension would)
    if (hops.length) hitAliases.add(a);
    const x = `${a}.${qi(c.name)}`;
    const level = c.type === 'date' ? d.dateLevel : undefined;
    if (c.type === 'text') groupCols.push(`CASE WHEN ${isBlankText(x)} THEN NULL ELSE lower(trim(${asText(x)})) END AS g${i}`, `min(trim(${asText(x)})) AS l${i}`);
    else groupCols.push(`${level ? levelExpr(x, level) : c.type === 'date' ? serial(x) : x} AS g${i}`);
    dimInfo.push({ type: c.type, level });
  }

  const where = foldFilters(q.filters, base, schema);
  if (!where) return null;

  // values
  const valueExpr = (v: SqlValue, grouped: boolean): string | null => {
    const filter = grouped && v.measure && hitAliases.size ? ` FILTER (WHERE ${[...hitAliases].map(a => `${a}.__hit IS NOT NULL`).join(' AND ')})` : '';
    if (v.pre) {
      const col = `b.${qi(v.pre.col)}`;
      switch (v.pre.kind) {
        case 'sum': return `SUM(${col})${filter}`;
        case 'min': return `MIN(${col})${filter}`;
        case 'max': return `MAX(${col})${filter}`;
        case 'count': return `coalesce(SUM(${col})${filter}, 0)`;
        case 'avg': return `(SUM(${col})${filter} / NULLIF(SUM(b.${qi(v.pre.den!)})${filter}, 0))`;
      }
    }
    if (v.agg === 'rows') return `COUNT(*)${filter}`;
    const c = v.column ? column(B, v.column) : undefined;
    if (!c) return null;
    const x = `b.${qi(c.name)}`;
    const nx = c.type === 'number' ? `CAST(${x} AS DOUBLE)` : c.type === 'date' ? serial(x) : 'CAST(NULL AS DOUBLE)';
    switch (v.agg) {
      case 'sum': return `SUM(${nx})${filter}`;
      case 'avg': return `AVG(${nx})${filter}`;
      case 'min': return `MIN(${nx})${filter}`;
      case 'max': return `MAX(${nx})${filter}`;
      case 'median': return `quantile_cont(${nx}, 0.5)${filter}`;
      case 'stdev': return `stddev_samp(${nx})${filter}`;
      case 'var': return `var_samp(${nx})${filter}`;
      case 'count': return `COUNT(${c.type === 'text' ? `NULLIF(${asText(x)}, '')` : x})${filter}`;
      case 'countDistinct': case 'dcount': return `COUNT(DISTINCT ${c.type === 'text' ? `NULLIF(lower(trim(${asText(x)})), '')` : x})${filter}`;
    }
    return null;
  };
  const grouped = vals.map(v => valueExpr(v, true));
  const plain = vals.map(v => valueExpr(v, false));
  if (grouped.some(x => !x) || plain.some(x => !x)) return null;
  const whereSql = where.length ? ` WHERE ${where.join(' AND ')}` : '';
  const limit = q.maxGroups ?? 5000;
  const select = [...groupCols, ...grouped.map((x, i) => `${x} AS v${i}`)];
  const sql = dims.length
    ? `SELECT ${select.join(', ')} FROM ${B.relation} b ${joins.join(' ')}${whereSql} GROUP BY ${dims.map((_, i) => i + 1 + dims.slice(0, i).filter((_d, j) => dimInfo[j].type === 'text').length).join(', ')} LIMIT ${limit + 1}`
    : '';
  const totalsSql = `SELECT ${plain.length ? plain.map((x, i) => `${x} AS t${i}`).join(', ') : '1 AS t'} FROM ${B.relation} b${whereSql}`;
  return { sql, totalsSql, dims: dimInfo, values: vals, limit };
}

/**
 * A query's filters as SQL conditions on the base table (named b): on its own columns directly,
 * on related tables through the keys they let through. Null when one cannot be written exactly.
 */
export function foldFilters(filters: VisualFilter[], base: string, schema: SqlSchema): string[] | null {
  const rels = schema.relationships.filter(r => r.active);
  const table = (id?: string) => schema.tables.find(t => t.id === id);
  const column = (t: SqlTable, name: string) => t.columns.find(c => c.name.toLowerCase() === name.toLowerCase()) ?? t.columns.find(c => c.name.trim().toLowerCase() === name.trim().toLowerCase());
  const B = table(base);
  if (!B) return null;
  if (filters.some(f => f.field.table && f.field.table !== base) && rels.some(r => r.crossFilter === 'both' || r.cardinality === 'oneToOne')) return null;
  const byTable = new Map<string, string[]>();
  for (const f of filters) {
    if (f.field.measure || f.field.agg) continue;   // measure filters apply to visual results, as in memory
    if (!f.field.table || !f.field.column) continue;
    if (f.field.table.startsWith('\u0000')) return null;
    const t = table(f.field.table);
    const c = t ? column(t, f.field.column) : undefined;
    if (!t || !c) return null;
    const l0 = byTable.get(t.id) ?? [];
    const x = t.id === base ? `b.${qi(c.name)}` : qi(c.name);
    const p = f.values ? keysPredicate(x, c.type, c.type === 'date' ? f.field.dateLevel : undefined, f.values) : f.op ? opPredicate(x, c.type, f) : null;
    if (p && f.op && f.and) {
      const p2 = opPredicate(x, c.type, { field: f.field, op: f.and.op, value: f.and.value, value2: f.and.value2 });
      if (!p2) return null;
      l0.push(`((${p}) ${f.and.or ? 'OR' : 'AND'} (${p2}))`);
      byTable.set(t.id, l0);
      continue;
    }
    if (f.values || f.op) { if (!p) return null; }
    else continue;
    const l = byTable.get(t.id) ?? [];
    l.push(p!);
    byTable.set(t.id, l);
  }
  const where: string[] = [];
  for (const [tid, preds] of byTable) {
    if (tid === base) { where.push(...preds); continue; }
    const hops = pathTo(rels, base, tid);
    if (!hops) continue;   // a table that does not reach the base table does not filter it
    let inner = '';
    for (let i = hops.length - 1; i >= 0; i--) {
      const h = hops[i];
      const tt = table(h.toTable)!, tc = column(tt, h.toColumn);
      if (!tc) return null;
      const cond = i === hops.length - 1 ? preds.map(p => `(${p})`).join(' AND ') : (() => { const n = hops[i + 1]; const fc = column(tt, n.fromColumn); return fc ? `${joinKey(qi(fc.name), fc.type)} IN (${inner})` : null; })();
      if (!cond) return null;
      inner = `SELECT ${joinKey(qi(tc.name), tc.type)} FROM ${tt.relation} WHERE ${cond}`;
    }
    const fc = column(B, hops[0].fromColumn);
    if (!fc) return null;
    where.push(`${joinKey(`b.${qi(fc.name)}`, fc.type)} IN (${inner})`);
  }
  return where;
}

const cleanSum = (n: number) => (Number.isInteger(n) ? n : parseFloat(n.toPrecision(15)));
const blankKey = (): CatKey => keyOf(null, 'text');

/** Turn the SQL rows (groups, then values) and totals back into a query result. */
export function foldedResult(q: QueryInput, f: FoldedVisual, rows: Raw[][], totalsRow: Raw[]): QueryResult {
  const fix = (v: Raw | undefined, i: number): Value => (v === null || v === undefined ? null : typeof v === 'number' && f.values[i].agg === 'sum' ? cleanSum(v) : v);
  const totals = f.values.map((_, i) => fix(totalsRow[i] ?? null, i));
  const nCat = q.category.length;
  if (!f.dims.length) return { rows: [{ keys: [], values: totals }], totals, seriesKeys: [] };
  const truncated = rows.length > f.limit;
  const out: QueryRow[] = [];
  for (const r of rows.slice(0, f.limit)) {
    let p = 0;
    const keys = f.dims.map(d => {
      const g = r[p++];
      if (d.type === 'text') {
        const label = r[p++];
        return g === null || g === undefined ? blankKey() : { key: 's' + String(g), label: String(label ?? g), sort: String(g) };
      }
      return keyOf((g ?? null) as Value, d.type, d.level);
    });
    const values = f.values.map((_, i) => fix(r[p + i] ?? null, i));
    out.push({ keys: keys.slice(0, nCat), series: q.series ? keys[nCat] : undefined, values });
  }
  return finishQuery(out, q, totals, truncated);
}

/** The SQL stand-in for each value of a query: columns of the base table, or measures that are plain aggregations of one. */
export function sqlValues(model: Model, q: QueryInput): (SqlValue | null)[] {
  return q.values.map(v => {
    if (!v.measure) return v.table && v.column ? { table: v.table, column: v.column, agg: v.agg ?? 'sum' } : null;
    const m = v.calcItem ? undefined : model.measure(v.measure);
    if (!m) return null;
    const simple = model.simpleMeasure(m);
    if (simple?.table) return { table: simple.table, column: simple.column, agg: simple.agg ?? 'sum' };
    const fm = fastMeasure(model, m);
    return fm ? { ...fm, measure: true } : null;
  });
}

/** One CSV field: numbers as JavaScript writes them (they read back exactly), text quoted. */
export function csvField(v: unknown): string {
  if (v === null || v === undefined || v === '') return '';
  if (typeof v === 'number') return isFinite(v) ? String(v) : '';
  if (typeof v === 'boolean') return v ? 'true' : 'false';
  return '"' + String(v).replace(/"/g, '""') + '"';
}

/**
 * A workbook table as CSV text plus the SQL that makes it a typed DuckDB table, so a big table can
 * be joined to it. CSV is read by DuckDB itself (JSON would need an extension from the internet).
 * Dates go in as serials and come out as timestamps; `__row` keeps the row order.
 */
export function modelTableLoad(ds: Dataset, relation: string, file: string): { csv: string; sql: string; table: Omit<SqlTable, 'id'> } {
  const n = ds.rowCount;
  const lines: string[] = new Array(n + 1);
  lines[0] = ds.headers.map((_, c) => 'c' + c).concat('__row').join(',');
  for (let r = 0; r < n; r++) {
    let line = '';
    for (let c = 0; c < ds.cols.length; c++) {
      const v = ds.cols[c][r], t = ds.types[c];
      line += csvField(v === null || v === '' ? null : t === 'number' || t === 'date' ? (typeof v === 'number' ? v : null) : t === 'bool' ? (typeof v === 'boolean' ? v : null) : isError(v) ? v.code : String(v)) + ',';
    }
    lines[r + 1] = line + r;
  }
  const sqlType = (t: ColType) => (t === 'number' || t === 'date' ? 'DOUBLE' : t === 'bool' ? 'BOOLEAN' : 'VARCHAR');
  const cols = ds.headers.map((_, c) => `${qs('c' + c)}: ${qs(sqlType(ds.types[c]))}`).concat(`'__row': 'BIGINT'`);
  const select = ds.headers.map((h, c) => ds.types[c] === 'date'
    ? `CAST(TIMESTAMP '1899-12-30' + to_microseconds(CAST(round(c${c} * 86400000000) AS BIGINT)) AS TIMESTAMP) AS ${qi(h)}`
    : `c${c} AS ${qi(h)}`).concat('__row');
  return {
    csv: lines.join('\n'),
    sql: `CREATE OR REPLACE TABLE ${relation} AS SELECT ${select.join(', ')} FROM read_csv(${qs(file)}, header = true, delim = ',', quote = '"', escape = '"', auto_detect = false, columns = {${cols.join(', ')}})`,
    table: { relation, columns: ds.headers.map((h, c) => ({ name: h, type: ds.types[c] })), rowNumber: '__row' },
  };
}
