import { describe, it, expect, beforeAll, beforeEach } from 'vitest';
import { createRequire } from 'module';
import type { BigEdit } from '../types';
import { editSql, stepCountSql, criterionSql, type BigCriterion } from '../bigEdits';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';

// The sheet's tools on a big table (filter conditions, find and replace, remove duplicates on
// key columns, text to columns) run as SQL over every row; these run that SQL in DuckDB itself.

const COLS = ['Name', 'City', 'Amt', 'Code'];
const step = (e: Record<string, unknown>) => ({ id: 'x', ...e }) as unknown as BigEdit;

describe('big table sheet tools in DuckDB', () => {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  let conn: any;
  beforeAll(async () => {
    const require = createRequire(import.meta.url);
    const duckdb = require('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs');
    const dir = require.resolve('@duckdb/duckdb-wasm/dist/duckdb-eh.wasm').replace(/duckdb-eh\.wasm$/, '');
    const db = await duckdb.createDuckDB({
      mvp: { mainModule: dir + 'duckdb-mvp.wasm', mainWorker: dir + 'duckdb-node-mvp.worker.cjs' },
      eh: { mainModule: dir + 'duckdb-eh.wasm', mainWorker: dir + 'duckdb-node-eh.worker.cjs' },
    }, new duckdb.VoidLogger(), duckdb.NODE_RUNTIME);
    await db.instantiate();
    db.open({ query: { castBigIntToDouble: true, castDecimalToDouble: true } });
    conn = db.connect();
  }, 60_000);
  beforeEach(() => {
    conn.query('DROP TABLE IF EXISTS t');
    conn.query(`CREATE TABLE t AS SELECT __rid::BIGINT AS __rid, "Name", "City", "Amt"::DOUBLE AS "Amt", "Code" FROM (VALUES
      (0, 'Asha', 'Pune', 10, 'A-1-x'),
      (1, 'bob', 'pune', 20, 'B-2'),
      (2, 'Cara', 'Delhi', 30, NULL),
      (3, 'Dev', NULL, 40, 'D-4-y'),
      (4, 'asha', 'Pune', 50, 'E-5'),
      (5, 'Asha', 'Pune', 10, 'A-1-x')
    ) v(__rid, "Name", "City", "Amt", "Code")`);
  });
  const rows = (sql: string) => arrowToFrame(conn.query(sql) as ArrowTable).rows;
  const col = (name: string) => rows(`SELECT "${name}" FROM t ORDER BY __rid`).map(r => r[0]);
  const ids = (k: BigCriterion) => rows(`SELECT __rid FROM t WHERE ${criterionSql('t', k)} ORDER BY __rid`).map(r => r[0]);
  const apply = (e: BigEdit) => { for (const s of editSql('t', e, COLS)) conn.query(s); };

  it('filters by ticked values, conditions and the top of a column', () => {
    expect(ids({ col: 'City', type: 'VARCHAR', op: 'values', values: ['Delhi', null] })).toEqual([2, 3]);
    expect(ids({ col: 'Name', type: 'VARCHAR', op: 'eq', value: 'ASHA' })).toEqual([0, 4, 5]);
    expect(ids({ col: 'Amt', type: 'DOUBLE', op: 'between', value: 15, value2: 40 })).toEqual([1, 2, 3]);
    expect(ids({ col: 'Code', type: 'VARCHAR', op: 'contains', value: '-x' })).toEqual([0, 5]);
    expect(ids({ col: 'Code', type: 'VARCHAR', op: 'blank' })).toEqual([2]);
    expect(ids({ col: 'Amt', type: 'DOUBLE', op: 'top10', value: 2 })).toEqual([3, 4]);
    expect(ids({ col: 'Amt', type: 'DOUBLE', op: 'aboveAvg' })).toEqual([2, 3, 4]);
    expect(ids({ col: 'Code', type: 'VARCHAR', op: 'duplicate' })).toEqual([0, 5]);
  });

  it('replaces ignoring case, whole cells only, and by pattern', () => {
    apply(step({ op: 'replace', col: 'City', type: 'VARCHAR', find: 'PUNE', to: 'Mumbai', matchCase: false }));
    expect(col('City')).toEqual(['Mumbai', 'Mumbai', 'Delhi', null, 'Mumbai', 'Mumbai']);
    const whole = step({ op: 'replace', col: 'Name', type: 'VARCHAR', find: 'asha', to: 'A', whole: true, matchCase: false });
    expect(rows(stepCountSql('t', whole, COLS)!)[0]).toEqual([3]);
    apply(whole);
    expect(col('Name')).toEqual(['A', 'bob', 'Cara', 'Dev', 'A', 'A']);
    apply(step({ op: 'replace', col: 'Code', type: 'VARCHAR', find: '-(\\d)', to: '#$1', regex: true }));
    expect(col('Code')).toEqual(['A#1-x', 'B#2', null, 'D#4-y', 'E#5', 'A#1-x']);
    apply(step({ op: 'replace', col: 'Amt', type: 'DOUBLE', find: '1', to: '9', matchCase: false }));
    expect(col('Amt')).toEqual([90, 20, 30, 40, 50, 90]);
  });

  it('removes duplicates on the chosen key columns only', () => {
    const d = step({ op: 'dedupe', count: 0, keys: ['City'] });
    expect(rows(stepCountSql('t', d, COLS)!)[0]).toEqual([2]);
    apply(d);
    expect(rows('SELECT __rid FROM t ORDER BY __rid').map(r => r[0])).toEqual([0, 1, 2, 3]);
  });

  it('splits text into new columns, part by part', () => {
    for (let i = 1; i <= 3; i++) {
      apply(step({ op: 'addColumn', name: `Code ${i}`, type: i === 2 ? 'DOUBLE' : 'VARCHAR', split: { col: 'Code', delim: '-', part: i } }));
    }
    expect(col('Code 1')).toEqual(['A', 'B', null, 'D', 'E', 'A']);
    expect(col('Code 2')).toEqual([1, 2, null, 4, 5, 1]);
    expect(col('Code 3')).toEqual(['x', null, null, 'y', null, 'x']);
  });
});
