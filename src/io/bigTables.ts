// Big tables: model tables whose rows stay in DuckDB. A visual on one is folded
// into SQL (engine/bigQuery) and run where the data is; the workbook tables it
// joins to are copied into DuckDB once per data version. The grid pages
// through a big table a window at a time.

import type { Model, Dataset } from '../engine/model';
import { bigAnswers, type QueryInput, type QueryResult } from '../engine/query';
import type { Table, FieldRef, AggregationDef } from '../engine/types';
import type { Frame } from '../engine/pipeline';
import { foldVisualQuery, foldedResult, sqlValues, modelTableLoad, duckType, type SqlSchema, type SqlTable } from '../engine/bigQuery';
import { pickAggregation, aggregationSql } from '../engine/aggregations';

/** Rows of a big table kept in its sheet, so the model knows its columns and types. */
export const BIG_PREVIEW_ROWS = 1000;

const qi = (s: string) => '"' + s.replace(/"/g, '""') + '"';

/** The big table a query should run on: the table its values (or simple measures) add up. */
export function bigTableFor(model: Model, q: QueryInput): Table | null {
  const tables = new Set<string>();
  const add = (f?: FieldRef) => {
    if (!f) return;
    if (f.table) tables.add(f.table);
    if (f.measure) { const m = model.measure(f.measure); if (m?.tableId) tables.add(m.tableId); }
  };
  q.values.forEach(add); q.category.forEach(add); add(q.series);
  for (const id of tables) { const t = model.table(id); if (t?.big) return t; }
  return null;
}

/** Copies of workbook tables in DuckDB, made again when the table's data changes. */
const copies = new WeakMap<Dataset, Promise<SqlTable>>();

async function copyIntoDuck(id: string, ds: Dataset): Promise<SqlTable> {
  let p = copies.get(ds);
  if (!p) {
    p = (async () => {
      const { runWithCsv } = await import('./duck');
      const relation = qi(`__mt_${id.replace(/[^A-Za-z0-9_]/g, '_')}`);
      const file = `__mt_${id.replace(/[^A-Za-z0-9_]/g, '_')}_${Date.now()}.csv`;
      const l = modelTableLoad(ds, relation, file);
      await runWithCsv(file, l.csv, l.sql);
      return { id, ...l.table };
    })();
    copies.set(ds, p);
    p.catch(() => copies.delete(ds));
  }
  return p;
}

export function bigSqlTable(t: Table): SqlTable {
  return { id: t.id, relation: qi(t.big!.view), columns: t.big!.columns.map(c => ({ name: c.name, type: duckType(c.type) })) };
}

/** The schema DuckDB sees: the big tables as they are, every other related table copied in. */
async function schemaFor(model: Model, base: Table): Promise<SqlSchema> {
  const reach = model.reachable(base.id);
  const tables: SqlTable[] = [];
  for (const t of model.wb.tables) {
    if (t.big) { tables.push(bigSqlTable(t)); continue; }
    if (!reach.has(t.id)) continue;
    const ds = model.dataset(t.id);
    if (ds) tables.push(await copyIntoDuck(t.id, ds));
  }
  return { tables, relationships: model.wb.relationships };
}

/**
 * A visual's result from DuckDB, or null when the query cannot be written as SQL, in which case
 * the caller shows the in-memory result of the preview.
 */
export async function runBigVisualQuery(model: Model, q: QueryInput): Promise<QueryResult | null> {
  const base = bigTableFor(model, q);
  if (!base?.big) return null;
  const { restoreBigSource, queryFrame } = await import('./duck');
  if (!(await restoreBigSource(base.big.view, base.big.rows))) throw new Error(`Open ${base.big.fileName} again from the ${base.name} sheet to show this. A browser can only read a file you pick.`);
  const schema = await schemaFor(model, base);
  const values = sqlValues(model, q);
  // a summary table answers when the visual's grain allows it (the smallest that fits)
  const aggs = (model.wb.aggregations ?? []).filter(a => a.tableId === base.id).sort((a, b) => a.groupBy.length - b.groupBy.length);
  const agg = pickAggregation(aggs, q, values, base.id, schema);
  let f = null;
  if (agg) {
    await ensureBuilt(agg.sql, `${base.big.fileName}|${base.big.rows}`);
    f = foldVisualQuery(agg.query, agg.values, agg.schema.tables[agg.schema.tables.length - 1].id, agg.schema);
  }
  f ??= foldVisualQuery(q, values, base.id, schema);
  if (!f) return null;
  const version = `${base.big.fileName}|${base.big.rows}|${model.engine.generation}`;
  const [rows, totals] = await Promise.all([f.sql ? memoFrame(queryFrame, f.sql, version) : Promise.resolve({ headers: [], rows: [] } as Frame), memoFrame(queryFrame, f.totalsSql, version)]);
  return foldedResult(q, f, rows.rows, totals.rows[0] ?? []);
}

/** Answers to the same SQL, shared between visuals and dashboard previews (most recent 300 kept). */
const frames = new Map<string, Promise<Frame>>();
function memoFrame(run: (sql: string) => Promise<Frame>, sql: string, version: string): Promise<Frame> {
  const key = version + '\u0001' + sql;
  let p = frames.get(key);
  if (p) { frames.delete(key); frames.set(key, p); return p; }
  p = run(sql);
  frames.set(key, p);
  p.catch(() => frames.delete(key));
  while (frames.size > 300) frames.delete(frames.keys().next().value!);
  return p;
}

/**
 * Summary tables worth having for a big table, the way Power BI suggests aggregations: grouped by
 * the text columns with few values and the main date by month, kept small enough to read at once.
 */
export async function suggestAggregations(t: Table): Promise<AggregationDef[]> {
  if (!t.big) return [];
  const { queryFrame } = await import('./duck');
  const cols = t.big.columns.map(c => ({ name: c.name, type: duckType(c.type) }));
  const texts = cols.filter(c => c.type === 'text' || c.type === 'bool');
  const date = cols.find(c => c.type === 'date');
  if (!texts.length && !date) return [];
  const parts = [...texts.map(c => `approx_count_distinct(${qi(c.name)})`), date ? `date_diff('month', MIN(${qi(date.name)})::DATE, MAX(${qi(date.name)})::DATE) + 1` : '1'];
  const row = (await queryFrame(`SELECT ${parts.join(', ')} FROM ${qi(t.big.view)}`)).rows[0] ?? [];
  const months = date ? Math.max(1, Number(row[texts.length]) || 1) : 1;
  const limit = Math.min(2_000_000, Math.max(1000, t.big.rows / 5));
  const keep: string[] = [];
  let size = months;
  for (const { c, n } of texts.map((c, i) => ({ c, n: Number(row[i]) || 0 })).filter(x => x.n >= 1 && x.n <= 1000).sort((a, b) => a.n - b.n)) {
    if (size * n > limit) continue;
    keep.push(c.name);
    size *= n;
  }
  const groupBy: AggregationDef['groupBy'] = [...keep.map(column => ({ column })), ...(date ? [{ column: date.name, dateLevel: 'yearMonth' as const }] : [])];
  return groupBy.length ? [{ id: `auto_${t.id}`.replace(/[^A-Za-z0-9_]/g, '_'), tableId: t.id, groupBy }] : [];
}

/** Build a table's summary tables now, in DuckDB's worker, so the first dashboard is quick. */
export async function warmAggregations(t: Table, defs: AggregationDef[]): Promise<void> {
  if (!t.big) return;
  const base = bigSqlTable(t);
  await Promise.all(defs.map(a => { const b = aggregationSql(a, base); return b ? ensureBuilt(b.sql, `${t.big!.fileName}|${t.big!.rows}`) : Promise.resolve(); }));
}

/**
 * Run a synchronous question-answering pass with the real numbers of big tables. Queries on a big
 * table that are not answered yet are noted on a pass, run in DuckDB, and the pass is repeated, so
 * Ask totals 10 million rows instead of the preview.
 */
export async function withBigAnswers<T>(model: Model, run: () => T, rounds = 4): Promise<T> {
  const { restoreBigSource } = await import('./duck');
  const open = await Promise.all(model.wb.tables.filter(t => t.big).map(t => restoreBigSource(t.big!.view, t.big!.rows)));
  if (!open.some(Boolean)) return run();
  const answers = new Map<string, QueryResult | null>();
  const keyOf = (q: QueryInput) => JSON.stringify(q);
  for (let i = 0; ; i++) {
    const missed = new Map<string, QueryInput>();
    bigAnswers.lookup = (m, q) => {
      if (m !== model || !bigTableFor(m, q)) return undefined;
      const k = keyOf(q);
      if (answers.has(k)) return answers.get(k) ?? undefined;
      missed.set(k, q);
      return undefined;
    };
    let out: T;
    try { out = run(); } finally { bigAnswers.lookup = null; }
    if (!missed.size || i >= rounds) return out;
    await Promise.all([...missed].map(async ([k, q]) => { try { answers.set(k, await runBigVisualQuery(model, q)); } catch { answers.set(k, null); } }));
  }
}

/** Summary tables built in this session, by the SQL that builds them (rebuilt when the file changes). */
const built = new Map<string, Promise<void>>();
async function ensureBuilt(sql: string, version: string) {
  const key = sql + '|' + version;
  let p = built.get(key);
  if (!p) {
    const { queryFrame } = await import('./duck');
    p = queryFrame(sql).then(() => undefined);
    built.set(key, p);
    p.catch(() => built.delete(key));
  }
  return p;
}

/** One window of a big table's rows, in file order. */
export async function bigPage(t: Table, offset: number, limit: number): Promise<Frame> {
  const { queryFrame, restoreBigSource } = await import('./duck');
  await restoreBigSource(t.big!.view, t.big!.rows);
  return queryFrame(`SELECT * FROM ${qi(t.big!.view)} LIMIT ${Math.max(0, Math.floor(limit))} OFFSET ${Math.max(0, Math.floor(offset))}`);
}
