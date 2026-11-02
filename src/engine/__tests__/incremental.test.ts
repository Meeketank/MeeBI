import { describe, it, expect, beforeAll } from 'vitest';
import { createRequire } from 'module';
import { watermark, rowsAfter, appendRows, incrementalSql, incrementalBlocker, serialToIso } from '../incremental';
import type { Frame } from '../pipeline';
import { dateToSerial } from '../values';
import { runSavedQuery } from '../../io/sources';
import type { SavedQuery } from '../queries';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';

const d = (y: number, m: number, day: number) => dateToSerial(y, m, day);
const loaded: Frame = { headers: ['Id', 'Day', 'Amount'], rows: [[1, d(2024, 1, 1), 10], [2, d(2024, 1, 2), 20], [3, d(2024, 1, 3), 30]], formats: [undefined, 'dd-mm-yyyy', undefined] };

describe('incremental refresh', () => {
  it('finds the highest value and keeps only rows past it', () => {
    expect(watermark(loaded, 'id')).toBe(3);
    expect(watermark(loaded, 'Day')).toBe(d(2024, 1, 3));
    expect(watermark({ headers: ['Code'], rows: [['A9'], ['A10'], [null]] }, 'Code')).toBe('A10');
    const source: Frame = { headers: ['Id', 'Day', 'Amount'], rows: [...loaded.rows, [4, d(2024, 1, 4), 40], [5, d(2024, 1, 5), 50]] };
    expect(rowsAfter(source, 'Id', 3).rows.map(r => r[0])).toEqual([4, 5]);
    expect(rowsAfter(source, 'Day', d(2024, 1, 4)).rows.map(r => r[0])).toEqual([5]);
    expect(() => rowsAfter(source, 'Nope', 1)).toThrow(/not in the query's result/);
  });

  it('adds new rows to the old ones, matching columns by name', () => {
    const fresh: Frame = { headers: ['amount', 'Id', 'Extra'], rows: [[40, 4, 'x']] };
    const all = appendRows(loaded, fresh);
    // a column only the new rows have is added, not dropped (second audit B20)
    expect(all.headers).toEqual([...loaded.headers, 'Extra']);
    expect(all.rows.at(-1)).toEqual([4, null, 40, 'x']);
    expect(all.rows[0]).toEqual([1, d(2024, 1, 1), 10, null]);
    expect(all.formats).toEqual([...loaded.formats!, undefined]);
  });

  it('refuses steps that need the whole table', () => {
    expect(incrementalBlocker([{ kind: 'filterRows', column: 'Id', op: 'gt', value: '0' }, { kind: 'renameColumn', from: 'Id', to: 'Key' }])).toBeNull();
    expect(incrementalBlocker([{ kind: 'groupBy', keys: ['Id'], aggs: [] }])).toMatch(/whole table/);
  });

  it('reads only the new rows of a workbook table source', async () => {
    const source: Frame = { headers: ['Id', 'Day', 'Amount'], rows: [...loaded.rows, [4, d(2024, 1, 4), 40]] };
    const q: SavedQuery = { id: 'q', name: 'Q', source: { kind: 'table', table: 'Src' }, steps: [{ kind: 'renameColumn', from: 'Amount', to: 'Sales' }], incremental: { column: 'Id' } };
    const out = await runSavedQuery(q, { dateOrder: 'dmy', table: () => source }, { after: { column: 'Id', value: 3, isDate: false } });
    expect(out.frame.headers).toEqual(['Id', 'Day', 'Sales']);
    expect(out.frame.rows).toEqual([[4, d(2024, 1, 4), 40]]);
  });

  describe('in SQL', () => {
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
      db.open({ query: { castBigIntToDouble: true } });
      conn = db.connect();
      conn.query(`CREATE TABLE orders AS SELECT i AS id, DATE '2024-01-01' + CAST(i AS INTEGER) AS day, TIMESTAMP '2024-01-01 06:00:00' + to_hours(i) AS at, 'R' || i AS ref FROM range(0, 100) t(i)`);
    }, 60_000);
    const count = (sql: string) => arrowToFrame(conn.query(`SELECT COUNT(*) FROM (${sql})`) as ArrowTable).rows[0][0];

    it('sends only rows past an ID, a date or a timestamp', () => {
      expect(count(incrementalSql('SELECT * FROM orders', 'id', 89, false, 'duckdb'))).toBe(10);
      expect(count(incrementalSql('SELECT * FROM orders', 'day', d(2024, 1, 31), true, 'duckdb'))).toBe(69);
      expect(count(incrementalSql('SELECT * FROM orders;', 'at', d(2024, 1, 3) + 0.25, true, 'duckdb'))).toBe(51);
      expect(count(incrementalSql('SELECT * FROM orders', 'ref', "R9", false, 'duckdb'))).toBe(10);
      expect(incrementalSql('SELECT 1', 'id', null, false, 'duckdb')).toBe('SELECT 1');
      expect(serialToIso(d(2024, 2, 29) + 0.5)).toBe('2024-02-29 12:00:00');
    });
  });
});
