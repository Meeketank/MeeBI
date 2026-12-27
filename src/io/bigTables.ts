// Big tables: model tables whose rows stay in DuckDB. A visual on one is folded
// into SQL (engine/bigQuery) and run where the data is; the workbook tables it
// joins to are copied into DuckDB once per data version. The grid pages
// through a big table a window at a time.

import { loadLexicon } from '../engine/dictionary';
import { loadDictionary } from '../engine/english';
import type { Model, Dataset } from '../engine/model';
import { bigAnswers, type QueryInput, type QueryResult } from '../engine/query';
import type { Table, FieldRef, AggregationDef, Raw } from '../engine/types';
import type { Frame } from '../engine/pipeline';
import { foldVisualQuery, foldedResult, sqlValues, modelTableLoad, duckType, type SqlSchema, type SqlTable } from '../engine/bigQuery';
import { pickAggregation, aggregationSql } from '../engine/aggregations';
import { bigVersion, columnStatsSql, criterionSql, RID, whereEquals, type BigCriterion } from '../engine/bigEdits';
import { bigStats, type BigStat } from '../engine/bigStats';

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

/**
 * Make a big table ready to query: open again from the copy kept in this browser after a reload,
 * then bring its rows in line with the workbook's edits. False when the file has to be picked again.
 */
export async function readyBig(t: Table): Promise<boolean> {
  const { restoreBigSource, syncBigEdits } = await import('./duck');
  if (!(await restoreBigSource(t.big!.view, t.big!.fileRows ?? t.big!.rows))) return false;
  await syncBigEdits(t.big!.view, t.big!.edits ?? []);
  return true;
}

export function bigSqlTable(t: Table): SqlTable {
  return { id: t.id, relation: qi(t.big!.view), columns: t.big!.columns.map(c => ({ name: c.name, type: duckType(c.type) })) };
}

/** The schema DuckDB sees: the big tables as they are, every other related table copied in. */
export async function schemaFor(model: Model, base: Table): Promise<SqlSchema> {
  const reach = model.reachable(base.id);
  const tables: SqlTable[] = [];
  for (const t of model.wb.tables) {
    if (t.big) {
      // every big table a join can reach is opened again first (after a reload only the visual's own
      // table was), so a join straight after reopening finds its rows rather than a missing view
      if (t.id !== base.id && reach.has(t.id) && !(await readyBig(t))) throw new Error(`Open ${t.big.fileName} again from the ${t.name} sheet to show this. A browser can only read a file you pick.`);
      tables.push(bigSqlTable(t));
      continue;
    }
    if (!reach.has(t.id)) continue;
    const ds = model.dataset(t.id);
    if (ds) tables.push(await copyIntoDuck(t.id, ds));
  }
  return { tables, relationships: model.wb.relationships };
}

/**
 * What a visual shows when its query cannot be written as SQL. The in-memory engine only has the
 * preview rows, so its answer is used only when the preview holds every row; otherwise the visual
 * says so instead of showing totals of the first rows as if they were the whole table.
 */
export function previewFallback(model: Model, q: QueryInput, run: () => QueryResult): QueryResult {
  const base = bigTableFor(model, q);
  if (!base?.big) return run();
  const shown = Math.max(0, base.endRow - base.headerRow);
  if (base.big.rows <= shown) return run();
  return { rows: [], totals: [], seriesKeys: [], truncated: true, error: `This visual can't be worked out over all ${base.big.rows.toLocaleString()} rows of ${base.name}: something in it (a measure, filter or calculation) can't run on the big-table engine, and the ${shown.toLocaleString()} preview rows would give wrong totals. Use plain columns with Sum, Count, Average, Min or Max, or a simpler measure.` };
}

/**
 * A visual's result from DuckDB, or null when the query cannot be written as SQL, in which case
 * the caller uses previewFallback.
 */
export async function runBigVisualQuery(model: Model, q: QueryInput): Promise<QueryResult | null> {
  const base = bigTableFor(model, q);
  if (!base?.big) return null;
  const { queryFrame } = await import('./duck');
  if (!(await readyBig(base))) throw new Error(`Open ${base.big.fileName} again from the ${base.name} sheet to show this. A browser can only read a file you pick.`);
  const schema = await schemaFor(model, base);
  const values = sqlValues(model, q);
  // a summary table answers when the visual's grain allows it (the smallest that fits)
  const aggs = (model.wb.aggregations ?? []).filter(a => a.tableId === base.id).sort((a, b) => a.groupBy.length - b.groupBy.length);
  const agg = pickAggregation(aggs, q, values, base.id, schema);
  let f = null;
  if (agg) {
    await ensureBuilt(agg.sql, bigVersion(base.big));
    f = foldVisualQuery(agg.query, agg.values, agg.schema.tables[agg.schema.tables.length - 1].id, agg.schema);
  }
  f ??= foldVisualQuery(q, values, base.id, schema);
  if (!f) return null;
  const version = `${bigVersion(base.big)}|${model.engine.generation}`;
  const [rows, totals] = await Promise.all([f.sql ? memoFrame(queryFrame, f.sql, version) : Promise.resolve({ headers: [], rows: [] } as Frame), memoFrame(queryFrame, f.totalsSql, version)]);
  return foldedResult(q, f, rows.rows, totals.rows[0] ?? []);
}

/** Answers to the same SQL, shared between visuals and dashboard previews (most recent 300 kept). */
const frames = new Map<string, Promise<Frame>>();
/** Clear cached SQL frames to free memory when switching or deleting reports. */
export function clearBigFrames() {
  frames.clear();
}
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
  if (!(await readyBig(t))) return;
  await Promise.all(defs.map(a => { const b = aggregationSql(a, base); return b ? ensureBuilt(b.sql, bigVersion(t.big!)) : Promise.resolve(); }));
}

/**
 * Run a synchronous question-answering pass with the real numbers of big tables. Queries on a big
 * table that are not answered yet are noted on a pass, run in DuckDB, and the pass is repeated, so
 * Ask totals 10 million rows instead of the preview. Row-level statistics (engine/bigStats askBig:
 * outliers, months, correlations, samples) are answered the same way, and the column totals that
 * profiles read are worked out first (unless `totals` is false: a pivot needs no profile), so every
 * round already sees the whole table.
 */
export async function withBigAnswers<T>(model: Model, run: () => T, rounds = 4, opts: { totals?: boolean } = {}): Promise<T> {
  await Promise.all([loadLexicon(), loadDictionary()]); // every Ask goes through here: its word lookups need the lexicon
  const bigs = model.wb.tables.filter(t => t.big);
  const open = await Promise.all(bigs.map(t => readyBig(t).catch(() => false)));
  if (!open.some(Boolean)) return run();
  const { loadBigTotals, runBigStat } = await import('./bigStats');
  if (opts.totals !== false) await Promise.all(bigs.filter((_, i) => open[i]).map(t => loadBigTotals(t).catch(() => null)));
  const answers = new Map<string, QueryResult | null>();
  const stats = new Map<string, unknown>();
  const keyOf = (q: QueryInput) => JSON.stringify(q);
  for (let i = 0; ; i++) {
    const missed = new Map<string, QueryInput>();
    const missedStats = new Map<string, { t: Table; stat: BigStat }>();
    bigAnswers.lookup = (m, q) => {
      if (m !== model || !bigTableFor(m, q)) return undefined;
      const k = keyOf(q);
      if (answers.has(k)) return answers.get(k) ?? undefined;
      missed.set(k, q);
      return undefined;
    };
    bigStats.lookup = (m, tid, stat) => {
      const t = m === model ? m.table(tid) : undefined;
      if (!t?.big) return undefined;
      const k = tid + '\u0001' + JSON.stringify(stat);
      if (stats.has(k)) return stats.get(k) ?? undefined;
      missedStats.set(k, { t, stat });
      return undefined;
    };
    // work kept from an earlier round (an analyst's frame of a big table) is made again with this round's answers
    bigStats.epoch++;
    let out: T;
    try { out = run(); } finally { bigAnswers.lookup = null; bigStats.lookup = null; bigStats.epoch++; }
    if ((!missed.size && !missedStats.size) || i >= rounds) return out;
    await Promise.all([
      ...[...missed].map(async ([k, q]) => { try { answers.set(k, await runBigVisualQuery(model, q)); } catch { answers.set(k, null); } }),
      ...[...missedStats].map(async ([k, x]) => { try { stats.set(k, await runBigStat(model, x.t, x.stat)); } catch (e) { console.warn('Big-table statistic not worked out:', e); stats.set(k, null); } }),
    ]);
  }
}

/** Summary tables built in this session, by the SQL that builds them, with the version of the rows they were built from. */
const built = new Map<string, { version: string; p: Promise<void> }>();
async function ensureBuilt(sql: string, version: string) {
  const had = built.get(sql);
  if (had?.version === version) return had.p;
  const { queryFrame } = await import('./duck');
  const p = (had?.p ?? Promise.resolve()).catch(() => undefined).then(() => queryFrame(sql)).then(() => undefined);
  built.set(sql, { version, p });
  p.catch(() => { if (built.get(sql)?.p === p) built.delete(sql); });
  return p;
}

export interface BigView {
  sort?: { col: string; desc: boolean };
  /** more sort levels after the first (the Sort dialog's "Then by") */
  thenBy?: { col: string; desc: boolean }[];
  filter?: { col: string; type: string; value: Raw };
  /** the filter's conditions, one or more per column, all of which a row must meet */
  where?: BigCriterion[];
  search?: string;
}

/** ORDER BY for a sorted view (nothing when it isn't sorted). */
export function orderOf(view: BigView, rid: string): string {
  if (!view.sort) return '';
  const keys = [view.sort, ...(view.thenBy ?? [])].map(k => `${qi(k.col)} ${k.desc ? 'DESC' : 'ASC'} NULLS LAST`);
  return ` ORDER BY ${keys.join(', ')}${rid === 'NULL' ? '' : `, ${rid}`}`;
}

/** The WHERE of a filtered or searched view (a search looks in every column). */
export function whereOf(t: Table, view: BigView): string {
  const parts: string[] = [];
  if (view.filter) parts.push(whereEquals(view.filter.col, view.filter.type, view.filter.value));
  for (const k of view.where ?? []) parts.push(criterionSql(t.big!.view, k));
  const q = view.search?.trim();
  if (q) {
    const like = "'%" + q.replace(/'/g, "''").replace(/([%_\\])/g, '\\$1') + "%'";
    parts.push('(' + t.big!.columns.map(c => `CAST(${qi(c.name)} AS VARCHAR) ILIKE ${like} ESCAPE '\\'`).join(' OR ') + ')');
  }
  return parts.length ? ` WHERE ${parts.join(' AND ')}` : '';
}

/** The rows on screen and the id of each, in the order the grid shows them. */
export async function bigPage(t: Table, offset: number, limit: number, view: BigView = {}): Promise<Frame & { rids: number[] }> {
  const { queryFrame, ridExpr } = await import('./duck');
  if (!(await readyBig(t))) throw new Error('closed');
  const cols = t.big!.columns.map(c => qi(c.name)).join(', ');
  const rid = ridExpr(t.big!.view);
  const where = whereOf(t, view);
  const order = orderOf(view, rid);
  const f = await queryFrame(`SELECT ${rid} AS ${RID}, ${cols} FROM ${qi(t.big!.view)}${where}${order} LIMIT ${Math.max(0, Math.floor(limit))} OFFSET ${Math.max(0, Math.floor(offset))}`);
  return { headers: f.headers.slice(1), rows: f.rows.map(r => r.slice(1)), formats: f.formats?.slice(1), rids: f.rows.map(r => Number(r[0])) };
}

/** How many rows a filter keeps. */
export async function bigCount(t: Table, view: BigView = {}): Promise<number> {
  const { queryFrame } = await import('./duck');
  if (!(await readyBig(t))) return 0;
  const where = whereOf(t, view);
  return Number((await queryFrame(`SELECT COUNT(*) FROM ${qi(t.big!.view)}${where}`)).rows[0]?.[0] ?? 0);
}

/** A column's values with how many rows have each, most common first (the filter's tick list). */
export async function bigDistinct(t: Table, col: string, view: BigView = {}, limit = 500): Promise<{ values: { value: Raw; n: number }[]; more: boolean }> {
  const { queryFrame } = await import('./duck');
  if (!(await readyBig(t))) return { values: [], more: false };
  const c = qi(col);
  const f = await queryFrame(`SELECT ${c}, COUNT(*) AS n FROM ${qi(t.big!.view)}${whereOf(t, view)} GROUP BY 1 ORDER BY 2 DESC, 1 NULLS FIRST LIMIT ${limit + 1}`);
  const values = f.rows.slice(0, limit).map(r => ({ value: (r[0] ?? null) as Raw, n: Number(r[1] ?? 0) }));
  return { values, more: f.rows.length > limit };
}

export interface BigColumnStats { distinct: number; blanks: number; min: Raw; max: Raw }

/** Column statistics already worked out, by table version, so going back to the Data tab is instant. */
const statsCache = new Map<string, Promise<{ rows: number; columns: BigColumnStats[] }>>();

/** Distinct values, blanks and the range of every column, over all the rows (one query in DuckDB). */
export function bigColumnStats(t: Table): Promise<{ rows: number; columns: BigColumnStats[] }> {
  const big = t.big!;
  const key = `${bigVersion(big)}|${big.columns.map(c => `${c.name}:${c.type}`).join('\u0001')}`;
  let p = statsCache.get(key);
  if (!p) {
    p = (async () => {
      const { queryFrame } = await import('./duck');
      if (!(await readyBig(t))) throw new Error(`Open ${big.fileName} again to see its columns.`);
      const row = (await queryFrame(columnStatsSql(big.view, big.columns))).rows[0] ?? [];
      return { rows: Number(row[0] ?? 0), columns: big.columns.map((_, i) => ({ distinct: Number(row[1 + i * 4] ?? 0), blanks: Number(row[2 + i * 4] ?? 0), min: row[3 + i * 4] ?? null, max: row[4 + i * 4] ?? null })) };
    })();
    statsCache.set(key, p);
    p.catch(() => statsCache.delete(key));
    while (statsCache.size > 20) statsCache.delete(statsCache.keys().next().value!);
  }
  return p;
}

/** The whole table, with every change, as a CSV file. */
export async function bigCsv(t: Table, view: BigView = {}): Promise<Uint8Array> {
  const { exportCsv, ridExpr } = await import('./duck');
  if (!(await readyBig(t))) throw new Error(`Open ${t.big!.fileName} again first.`);
  const rid = ridExpr(t.big!.view);
  const where = whereOf(t, view);
  const order = orderOf(view, rid);
  // text that a spreadsheet would run as a formula is protected here as in every other CSV export
  const { guardCsvSql, csvMode } = await import('../security/csvSafety');
  const mode = csvMode();
  const col = (c: { name: string; type: string }) => (/CHAR|TEXT|STRING/i.test(c.type) ? `${guardCsvSql(qi(c.name), mode)} AS ${qi(c.name)}` : qi(c.name));
  return exportCsv(`SELECT ${t.big!.columns.map(col).join(', ')} FROM ${qi(t.big!.view)}${where}${order}`);
}

/** The DuckDB type a formula over the table's columns works out to, or why it can't be worked out. */
export async function formulaType(t: Table, sql: string): Promise<{ type: string } | { error: string }> {
  const { queryFrame } = await import('./duck');
  if (!(await readyBig(t))) return { error: `Open ${t.big!.fileName} again first.` };
  try {
    const d = await queryFrame(`DESCRIBE SELECT ${sql} AS x FROM ${qi(t.big!.view)} LIMIT 1`);
    let type = String(d.rows[0]?.[1] ?? 'VARCHAR');
    if (/_LITERAL$/.test(type)) type = type.startsWith('INTEGER') ? 'BIGINT' : type.startsWith('DECIMAL') ? 'DOUBLE' : 'VARCHAR';
    if (/^DECIMAL/.test(type)) type = 'DOUBLE';
    if (type === '"NULL"' || type === 'NULL') type = 'VARCHAR';
    return { type };
  } catch (e) { return { error: ((e as Error).message ?? String(e)).split('\n')[0].replace(/^[A-Za-z ]+Error:\s*/, '') }; }
}
