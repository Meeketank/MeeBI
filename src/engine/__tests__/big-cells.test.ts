import { describe, it, expect, beforeAll, beforeEach } from 'vitest';
import { createRequire } from 'module';
import type { BigEdit, BigTableRef } from '../types';
import { editSql, undoSql, withBigEdit, nextRid } from '../bigEdits';

// Pastes, fills and clearing a block on a big table change many cells in one step; this runs that
// SQL in DuckDB itself.

const step = <T extends Omit<BigEdit, 'id'>>(e: T) => ({ id: 'x', ...e }) as unknown as BigEdit;

describe('big table block changes in DuckDB', () => {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  let conn: any;
  const rows = (sql: string) => conn.query(sql).toArray().map((r: { toJSON(): Record<string, unknown> }) => Object.values(r.toJSON()));
  const run = (sql: string[]) => { for (const q of sql) conn.query(q); };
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
    conn.query(`CREATE TABLE t AS SELECT r::BIGINT AS __rid, n AS "Name", a::DOUBLE AS "Amt" FROM (VALUES (0, 'a', 1), (1, 'b', 2), (2, 'c', 3)) AS v(r, n, a)`);
  });

  it('sets a block of cells and takes it back', () => {
    const e = step({ op: 'cells', cells: [
      { rid: 0, col: 'Name', type: 'VARCHAR', value: 'x', old: 'a' },
      { rid: 2, col: 'Name', type: 'VARCHAR', value: null, old: 'c' },
      { rid: 1, col: 'Amt', type: 'DOUBLE', value: 9, old: 2 },
    ] });
    run(editSql('t', e));
    expect(rows('SELECT "Name", "Amt" FROM t ORDER BY __rid')).toEqual([['x', 1], ['b', 9], [null, 3]]);
    run(undoSql('t', e)!);
    expect(rows('SELECT "Name", "Amt" FROM t ORDER BY __rid')).toEqual([['a', 1], ['b', 2], ['c', 3]]);
  });

  it('adds several rows and takes them back', () => {
    const ref: BigTableRef = { view: 't', fileName: 't.csv', kind: 'csv', rows: 3, columns: [{ name: 'Name', type: 'VARCHAR' }, { name: 'Amt', type: 'DOUBLE' }], inMemory: true };
    const e = step({ op: 'appendRows', rids: [3, 4], rows: [['d', 4], ['e', null]], cols: ['Name', 'Amt'], types: ['VARCHAR', 'DOUBLE'] });
    run(editSql('t', e));
    expect(rows('SELECT COUNT(*), SUM("Amt") FROM t')).toEqual([[5, 10]]);
    const next = withBigEdit(ref, e);
    expect(next.rows).toBe(5);
    expect(nextRid(next)).toBe(5);
    run(undoSql('t', e)!);
    expect(rows('SELECT COUNT(*) FROM t')).toEqual([[3]]);
  });

  it('fills a whole column', () => {
    run(editSql('t', step({ op: 'fillColumn', col: 'Amt', type: 'DOUBLE', value: 7 })));
    expect(rows('SELECT SUM("Amt") FROM t')).toEqual([[21]]);
    expect(undoSql('t', step({ op: 'fillColumn', col: 'Amt', type: 'DOUBLE', value: 7 }))).toBeNull();
  });
});
