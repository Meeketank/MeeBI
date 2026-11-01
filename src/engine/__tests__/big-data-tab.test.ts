import { describe, it, expect, beforeAll, beforeEach } from 'vitest';
import { createRequire } from 'module';
import type { BigEdit, BigTableRef } from '../types';
import { editSql, undoSql, stepCountSql, withBigEdit, columnStatsSql, formulaToSql, formulaColumns, recalcSql, properSql, bigVersion } from '../bigEdits';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';
import { dateToSerial } from '../values';

// The Data tab's clean-ups on a big table run as SQL on every row in DuckDB. These run that SQL on a
// small table in DuckDB itself, so the answers are DuckDB's, not a guess at them.

const COLS = ['Name', 'Amt', 'When', 'Price'];
const ref: BigTableRef = { view: 't', fileName: 't.csv', kind: 'csv', rows: 8, columns: [{ name: 'Name', type: 'VARCHAR' }, { name: 'Amt', type: 'VARCHAR' }, { name: 'When', type: 'VARCHAR' }, { name: 'Price', type: 'DOUBLE' }], inMemory: true };
const step = <T extends Omit<BigEdit, 'id'>>(e: T) => ({ id: 'x', ...e }) as unknown as BigEdit;

describe('big table clean-ups in DuckDB', () => {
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
    conn.query(`CREATE TABLE t AS SELECT __rid::BIGINT AS __rid, "Name", "Amt", "When", "Price"::DOUBLE AS "Price" FROM (VALUES
      (0, '  joHN   o''neil ', '1,234', '05/01/2024', 2.5),
      (1, NULL, '(12)', '2024-02-03', NULL),
      (2, 'élan-über 2nd', '15%', 'nope', 4.0),
      (3, '', 'abc', NULL, NULL),
      (4, 'tab' || chr(9) || 'x', '₹ 50', '31/12/2023', 4.0),
      (5, NULL, NULL, NULL, NULL),
      (6, NULL, NULL, NULL, NULL),
      (7, 'élan-über 2nd', '15%', 'nope', 4.0)
    ) v(__rid, "Name", "Amt", "When", "Price")`);
  });
  const rows = (sql: string) => arrowToFrame(conn.query(sql) as ArrowTable).rows;
  const col = (name: string) => rows(`SELECT "${name}" FROM t ORDER BY __rid`).map(r => r[0]);
  const apply = (e: BigEdit) => { for (const s of editSql('t', e, COLS)) conn.query(s); };
  const count = (e: BigEdit) => rows(stepCountSql('t', e, COLS)!)[0];

  it('trims, cleans and changes case of every value, as the workbook tables do', () => {
    const trim = step({ op: 'transform', col: 'Name', type: 'VARCHAR', fn: 'trim' });
    expect(count(trim)).toEqual([2]);
    apply(trim);
    expect(col('Name')).toEqual(["joHN o'neil", null, 'élan-über 2nd', '', 'tab x', null, null, 'élan-über 2nd']);
    conn.query("UPDATE t SET \"Name\" = 'a' || chr(160) || chr(7) || 'b ' WHERE __rid = 0");
    apply(step({ op: 'transform', col: 'Name', type: 'VARCHAR', fn: 'clean' }));
    expect(col('Name')[0]).toBe('a b');
    apply(step({ op: 'transform', col: 'Name', type: 'VARCHAR', fn: 'upper' }));
    expect(col('Name')[2]).toBe('ÉLAN-ÜBER 2ND');
    apply(step({ op: 'transform', col: 'Name', type: 'VARCHAR', fn: 'lower' }));
    expect(col('Name')[4]).toBe('tab x');
  });

  it('makes Proper Case like Excel, with accents and empty text kept', () => {
    const proper = step({ op: 'transform', col: 'Name', type: 'VARCHAR', fn: 'proper' });
    expect(count(proper)).toEqual([4]);
    apply(proper);
    expect(col('Name')).toEqual(["  John   O'Neil ", null, 'Élan-Über 2Nd', '', 'Tab\tX', null, null, 'Élan-Über 2Nd']);
    expect(rows(`SELECT ${properSql("'mARY-jane mcDONALD'")}, ${properSql('NULL::VARCHAR')}`)[0]).toEqual(['Mary-Jane Mcdonald', null]);
    // in a formula column too (DuckDB has no initcap)
    const f = formulaToSql('=LEFT(PROPER([@[Name]]), 4)', COLS);
    expect('sql' in f && rows(`SELECT ${f.sql} FROM t WHERE __rid = 2`)[0][0]).toBe('Élan');
  });

  it('fills blanks down in row order, in text and number columns', () => {
    const text = step({ op: 'transform', col: 'Name', type: 'VARCHAR', fn: 'fillDown' });
    expect(count(text)).toEqual([4]);
    apply(text);
    expect(col('Name')).toEqual(['  joHN   o\'neil ', '  joHN   o\'neil ', 'élan-über 2nd', 'élan-über 2nd', 'tab\tx', 'tab\tx', 'tab\tx', 'élan-über 2nd']);
    apply(step({ op: 'transform', col: 'Price', type: 'DOUBLE', fn: 'fillDown' }));
    expect(col('Price')).toEqual([2.5, 2.5, 4, 4, 4, 4, 4, 4]);
    // before the first edit there is no __rid yet: the count reads the row's place instead
    expect(rows(stepCountSql('t', step({ op: 'transform', col: 'Price', type: 'DOUBLE', fn: 'fillDown' }), COLS, 'rowid')!)[0]).toEqual([0]);
  });

  it('replaces text inside values, and in numbers only where the result is still a number', () => {
    const r = step({ op: 'replace', col: 'Name', type: 'VARCHAR', find: 'élan', to: 'X' });
    expect(count(r)).toEqual([2]);
    apply(r);
    expect(col('Name')[2]).toBe('X-über 2nd');
    apply(step({ op: 'replace', col: 'Price', type: 'DOUBLE', find: '4', to: '7' }));
    expect(col('Price')).toEqual([2.5, null, 7, null, 7, null, null, 7]);
    apply(step({ op: 'replace', col: 'Price', type: 'DOUBLE', find: '7', to: 'x' }));
    expect(col('Price')[2]).toBe(7);
    expect(undoSql('t', r)).toBeNull();
  });

  it('converts text to numbers, reading 1,234 and (12) and 15% and ₹ 50', () => {
    const e = step({ op: 'retype', col: 'Amt', from: 'VARCHAR', to: 'DOUBLE' });
    expect(count(e)).toEqual([5, 1, 'abc']);
    apply(e);
    expect(col('Amt')).toEqual([1234, -12, 0.15, null, 50, null, null, 0.15]);
    expect(rows(`SELECT data_type FROM information_schema.columns WHERE table_name = 't' AND column_name = 'Amt'`)[0][0]).toBe('DOUBLE');
    expect(undoSql('t', e)).toBeNull();
    expect(withBigEdit(ref, e).columns[1]).toEqual({ name: 'Amt', type: 'DOUBLE' });
  });

  it('converts text to dates in the workbook date order', () => {
    const e = step({ op: 'retype', col: 'When', from: 'VARCHAR', to: 'DATE', order: 'dmy' });
    expect(count(e)).toEqual([3, 2, 'nope']);
    apply(e);
    expect(col('When')).toEqual([dateToSerial(2024, 1, 5), dateToSerial(2024, 2, 3), null, null, dateToSerial(2023, 12, 31), null, null, null]);
    conn.query('DROP TABLE t');
    conn.query(`CREATE TABLE t AS SELECT 0::BIGINT AS __rid, '05/01/2024' AS "When"`);
    apply(step({ op: 'retype', col: 'When', from: 'VARCHAR', to: 'DATE', order: 'mdy' }));
    expect(col('When')).toEqual([dateToSerial(2024, 5, 1)]);
  });

  it('converts to text and back exactly on undo', () => {
    const e = step({ op: 'retype', col: 'Price', from: 'DOUBLE', to: 'VARCHAR' });
    apply(e);
    expect(col('Price')).toEqual(['2.5', null, '4.0', null, '4.0', null, null, '4.0']);
    for (const s of undoSql('t', e)!) conn.query(s);
    expect(col('Price')).toEqual([2.5, null, 4, null, 4, null, null, 4]);
  });

  it('removes duplicate and blank rows, keeping the first of each', () => {
    const d = step({ op: 'dedupe', count: 2 });
    expect(count(d)).toEqual([2]);
    apply(d);
    expect(rows('SELECT __rid FROM t ORDER BY __rid').map(r => r[0])).toEqual([0, 1, 2, 3, 4, 5]);
    const b = step({ op: 'dropBlankRows', count: 1 });
    expect(count(b)).toEqual([1]);
    apply(b);
    expect(rows('SELECT __rid FROM t ORDER BY __rid').map(r => r[0])).toEqual([0, 1, 2, 3, 4]);
    expect(undoSql('t', d)).toBeNull();
    expect(undoSql('t', b)).toBeNull();
    const after = withBigEdit(withBigEdit(ref, d), b);
    expect(after.rows).toBe(5);
    expect(bigVersion(after)).not.toBe(bigVersion(ref));
  });

  it('counts every column in one pass for the Data tab', () => {
    const [n, ...rest] = rows(columnStatsSql('t', ref.columns))[0];
    expect(n).toBe(8);
    // Name: 3 distinct non-blank texts, 4 blank (NULL or empty); Price: 2 distinct, 4 blank, 2.5 to 4
    expect(rest.slice(0, 4)).toEqual([3, 4, null, null]);
    expect(rest.slice(12, 16)).toEqual([2, 4, 2.5, 4]);
  });

  it('works formula columns out again for every row after a clean-up of a column they read', () => {
    conn.query('ALTER TABLE t ADD COLUMN "P2" DOUBLE');
    const edits: BigEdit[] = [{ id: 'a', op: 'addColumn', name: 'P2', type: 'DOUBLE', formula: '=[@Price]*2' }, step({ op: 'transform', col: 'Price', type: 'DOUBLE', fn: 'fillDown' })];
    apply(edits[1]);
    for (const s of recalcSql('t', edits, COLS, null, 'Price')) conn.query(s);
    expect(col('P2')).toEqual([5, 5, 8, 8, 8, 8, 8, 8]);
    // a formula column cleaned up itself keeps its new values
    expect([...formulaColumns([...edits, step({ op: 'transform', col: 'P2', type: 'DOUBLE', fn: 'fillDown' })], COLS).keys()]).toEqual([]);
  });
});

describe('big table clean-ups as SQL', () => {
  it('leaves number columns alone for text clean-ups', () => {
    expect(editSql('t', step({ op: 'transform', col: 'Price', type: 'DOUBLE', fn: 'upper' }), COLS)).toEqual([]);
  });
  it('keeps formulas inside formulas readable however deep they go', () => {
    const f = formulaToSql('=IF(ROUND(ABS([Price]),0)>3, "big", "small")', COLS);
    expect('sql' in f && f.sql).toBe(`CASE WHEN (round(CAST(abs("Price") AS DOUBLE), CAST(0 AS INTEGER)) > 3) THEN 'big' ELSE 'small' END`);
  });
});
