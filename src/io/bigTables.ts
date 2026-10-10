// Big tables: model tables whose rows stay in DuckDB. A visual on one is folded
// into SQL (engine/bigQuery) and run where the data is; the workbook tables it
// joins to are copied into DuckDB once per data version. The grid pages
// through a big table a window at a time.

import type { Model, Dataset } from '../engine/model';
import type { QueryInput, QueryResult } from '../engine/query';
import type { Table, FieldRef } from '../engine/types';
import type { Frame } from '../engine/pipeline';
import { foldVisualQuery, foldedResult, sqlValues, modelTableLoad, duckType, type SqlSchema, type SqlTable } from '../engine/bigQuery';
import { pickAggregation } from '../engine/aggregations';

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
  const { bigSourceOpen, queryFrame } = await import('./duck');
  if (!bigSourceOpen(base.big.view)) throw new Error(`Open ${base.big.fileName} again from the ${base.name} sheet to show this. A browser can only read a file you pick.`);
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
  const [rows, totals] = await Promise.all([f.sql ? queryFrame(f.sql) : Promise.resolve({ headers: [], rows: [] } as Frame), queryFrame(f.totalsSql)]);
  return foldedResult(q, f, rows.rows, totals.rows[0] ?? []);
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
  const { queryFrame } = await import('./duck');
  return queryFrame(`SELECT * FROM ${qi(t.big!.view)} LIMIT ${Math.max(0, Math.floor(limit))} OFFSET ${Math.max(0, Math.floor(offset))}`);
}
