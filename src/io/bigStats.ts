// Runs the statistics of engine/bigStats in DuckDB, over every row of a big
// table: the column totals profiles use, and the row-level statistics the
// insights, the anomaly scan, Ask and the analyst ask for inside a pass.
// Answers are kept per version of the rows, so asking again is instant.

import type { Model } from '../engine/model';
import type { Table } from '../engine/types';
import { bigVersion } from '../engine/bigEdits';
import { foldFilters } from '../engine/bigQuery';
import {
  bigTotals, putBigTotals, totalsSql, readTotals, valuesSql, readValues, robustSql, robustFarSql, readRobust, monthsSql, readMonths,
  daysSql, readDays, corrSql, readCorr, dueSql, readDue, listSql, readList, recordsSql, readRecords, sampleSql, readSample,
  type BigStat, type BigTotals, type StatSource,
} from '../engine/bigStats';
import { readyBig, bigSqlTable, schemaFor } from './bigTables';

const loading = new Map<string, Promise<BigTotals | null>>();

/** Work out the column totals of a big table (once per version of its rows). */
export function loadBigTotals(t: Table): Promise<BigTotals | null> {
  if (!t.big) return Promise.resolve(null);
  const have = bigTotals(t);
  if (have) return Promise.resolve(have);
  const key = t.big.view + '\u0001' + bigVersion(t.big);
  let p = loading.get(key);
  if (!p) {
    const ref = t.big;
    p = (async () => {
      if (!(await readyBig(t))) return null;
      const { queryFrame } = await import('./duck');
      const base = bigSqlTable(t);
      const first = readTotals(base.columns, (await queryFrame(totalsSql(base.relation, base.columns))).rows[0] ?? []);
      const vs = valuesSql(base.relation, first);
      const out = vs ? readValues(first, (await queryFrame(vs)).rows) : first;
      putBigTotals(ref, out);
      return out;
    })();
    loading.set(key, p);
    p.catch(() => undefined).finally(() => loading.delete(key));
  }
  return p;
}

/** Totals of every big table in the workbook that can be read now. */
export async function loadAllBigTotals(model: Model): Promise<void> {
  await Promise.all(model.wb.tables.filter(t => t.big).map(t => loadBigTotals(t).catch(() => null)));
}

/** Answers per version of the rows and statistic (most recent 200 kept; samples, which are large, only 2). */
const answers = new Map<string, Promise<unknown>>();
const samples = new Map<string, Promise<unknown>>();
function memo(map: Map<string, Promise<unknown>>, max: number, key: string, run: () => Promise<unknown>): Promise<unknown> {
  let p = map.get(key);
  if (p) { map.delete(key); map.set(key, p); return p; }
  p = run();
  map.set(key, p);
  p.catch(() => map.delete(key));
  while (map.size > max) map.delete(map.keys().next().value!);
  return p;
}

/** One statistic over every row of a big table; throws when it cannot be worked out there. */
export function runBigStat(model: Model, t: Table, stat: BigStat): Promise<unknown> {
  if (!t.big) return Promise.reject(new Error('not a big table'));
  const key = `${t.big.view}\u0001${bigVersion(t.big)}\u0001${model.wb.relationships.length}\u0001${JSON.stringify(stat)}`;
  return memo(stat.kind === 'sample' ? samples : answers, stat.kind === 'sample' ? 2 : 200, key, () => compute(model, t, stat));
}

async function compute(model: Model, t: Table, stat: BigStat): Promise<unknown> {
  if (!(await readyBig(t))) throw new Error(`Open ${t.big!.fileName} again first.`);
  const { queryFrame } = await import('./duck');
  const base = bigSqlTable(t);
  const filters = 'filters' in stat ? stat.filters : [];
  // filters on related tables need those tables in DuckDB too
  const schema = filters.some(f => f.field.table && f.field.table !== t.id) ? await schemaFor(model, t) : { tables: [base], relationships: [] };
  const where = foldFilters(filters, t.id, schema);
  if (!where) throw new Error('These filters cannot be worked out over every row.');
  const src: StatSource = { relation: base.relation, columns: base.columns, where };
  const rows = async (sql: string | null) => { if (!sql) throw new Error('Not a column this can use.'); return (await queryFrame(sql)).rows; };
  switch (stat.kind) {
    case 'robust': {
      const first = (await rows(robustSql(src, stat)))[0] ?? [];
      const r = readRobust(stat, first, []);
      if (!r.n) return r;
      return readRobust(stat, first, await rows(robustFarSql(src, stat, r.median, r.spread)));
    }
    case 'months': return readMonths(await rows(monthsSql(src, stat)));
    case 'days': return readDays(await rows(daysSql(src, stat)));
    case 'corr': return readCorr((await rows(corrSql(src, stat)))[0] ?? []);
    case 'due': return readDue((await rows(dueSql(src, stat)))[0] ?? []);
    case 'list': return readList(await rows(listSql(src, stat)));
    case 'records': {
      const sql = recordsSql(src, stat);
      if (!sql) throw new Error('Not a column this can use.');
      const [head, list] = await Promise.all([rows(sql[0]), rows(sql[1])]);
      return readRecords(stat, head[0] ?? [], list);
    }
    case 'sample': {
      const [count, sample] = sampleSql(src, stat);
      const [of, list] = await Promise.all([rows(count), rows(sample)]);
      return readSample(stat, of[0] ?? [], list);
    }
  }
}
