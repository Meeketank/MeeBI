import { describe, it, expect, beforeAll, beforeEach } from 'vitest';
import { createRequire } from 'module';
import type { BigEdit, BigTableRef } from '../types';
import { editSql, undoSql, recalcSql, formulaCells, formulaColumns, baseColumns, bigCellKey, columnsAfter } from '../bigEdits';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';

// Formulas typed into cells of a big table's data, and row formulas filled down whole columns,
// run here on DuckDB itself so the values are DuckDB's own.

const BASE = ['Units', 'Price', 'Total', 'Note'];
let n = 0;
const step = <T extends Omit<BigEdit, 'id'>>(e: T) => ({ id: `s${n++}`, ...e }) as unknown as BigEdit;

describe('formulas in the cells of a big table', () => {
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
    conn.query(`CREATE TABLE t AS SELECT i::BIGINT AS __rid, (i + 1)::DOUBLE AS "Units", 2.5::DOUBLE AS "Price", NULL::DOUBLE AS "Total", 'x' AS "Note" FROM range(0, 5) r(i)`);
  });
  const col = (c: string) => arrowToFrame(conn.query(`SELECT "${c}" FROM t ORDER BY __rid`) as ArrowTable).rows.map(r => r[0]);
  /** Apply steps as the app does: each step, then the formulas that read what it changed. */
  const play = (edits: BigEdit[], from = 0) => {
    edits.forEach((e, j) => {
      if (j < from) return;
      for (const q of editSql('t', e, columnsAfter(edits.slice(0, j), BASE))) conn.query(q);
      const list = edits.slice(0, j + 1);
      const again = e.op === 'set' ? recalcSql('t', list, BASE, e.rid, e.col) : e.op === 'cells' ? [...new Set(e.cells.map(c => c.col))].flatMap(c => recalcSql('t', list, BASE, null, c)) : [];
      for (const q of again) conn.query(q);
    });
  };

  it('works out a formula on the row\'s own columns in DuckDB and keeps it', () => {
    const edits = [step({ op: 'set', rid: 1, col: 'Total', type: 'DOUBLE', value: 0, old: null, formula: '=[@[Units]]*[@[Price]]' })];
    play(edits);
    expect(col('Total')).toEqual([null, 5, null, null, null]);
    expect(formulaCells(edits).get(bigCellKey(1, 'Total'))?.formula).toBe('=[@[Units]]*[@[Price]]');
  });

  it('works the cell out again when a cell it reads changes, and not other rows', () => {
    const edits = [
      step({ op: 'set', rid: 1, col: 'Total', type: 'DOUBLE', value: 5, old: null, formula: '=[@[Units]]*[@[Price]]' }),
      step({ op: 'set', rid: 1, col: 'Units', type: 'DOUBLE', value: 10, old: 2 }),
      step({ op: 'set', rid: 2, col: 'Units', type: 'DOUBLE', value: 10, old: 3 }),
    ];
    play(edits);
    expect(col('Total')).toEqual([null, 25, null, null, null]);
    // a block change (a paste) over the column it reads recalculates it too
    const more = [...edits, step({ op: 'cells', cells: [{ rid: 1, col: 'Price', type: 'DOUBLE', value: 1, old: 2.5 }] })];
    play(more, edits.length);
    expect(col('Total')[1]).toBe(10);
  });

  it('fills a block with a formula in one statement per formula', () => {
    const e = step({ op: 'cells', cells: [0, 1, 2, 3, 4].map(rid => ({ rid, col: 'Total', type: 'DOUBLE', value: null, old: null, formula: '=[@[Units]]+1' })) });
    expect(editSql('t', e, BASE).filter(q => q.includes('TRY_CAST'))).toHaveLength(1);
    play([e]);
    expect(col('Total')).toEqual([2, 3, 4, 5, 6]);
  });

  it('takes the formula away when a value is typed over it, and undo puts the old value back', () => {
    const f = step({ op: 'set', rid: 0, col: 'Total', type: 'DOUBLE', value: 2.5, old: null, formula: '=[@[Units]]*[@[Price]]' });
    const v = step({ op: 'set', rid: 0, col: 'Total', type: 'DOUBLE', value: 7, old: 2.5 });
    play([f, v]);
    expect(formulaCells([f, v]).size).toBe(0);
    for (const q of undoSql('t', v)!) conn.query(q);
    expect(col('Total')[0]).toBe(2.5);
    // with the value gone, the formula is back in the list of steps and follows its row again
    const after = [f, step({ op: 'set', rid: 0, col: 'Units', type: 'DOUBLE', value: 4, old: 1 })];
    play(after, 1);
    expect(col('Total')[0]).toBe(10);
  });

  it('a row formula filled down a whole column becomes a calculated column', () => {
    const fill = step({ op: 'fillColumn', col: 'Total', type: 'DOUBLE', value: null, formula: '=[@[Units]]*2' });
    play([fill]);
    expect(col('Total')).toEqual([2, 4, 6, 8, 10]);
    expect(formulaColumns([fill], BASE).get('Total')?.formula).toBe('=[@[Units]]*2');
    // a later edit to Units is worked out again by the column formula
    const edits = [fill, step({ op: 'set', rid: 4, col: 'Units', type: 'DOUBLE', value: 50, old: 5 })];
    for (const q of editSql('t', edits[1], BASE)) conn.query(q);
    for (const q of recalcSql('t', edits, BASE, 4, 'Units')) conn.query(q);
    expect(col('Total')[4]).toBe(100);
    // clearing the column ends it
    expect(formulaColumns([...edits, step({ op: 'fillColumn', col: 'Total', type: 'DOUBLE', value: null })], BASE).has('Total')).toBe(false);
  });

  it('keeps cell formulas through a column rename and drops them with the column they read', () => {
    const f = step({ op: 'set', rid: 2, col: 'Total', type: 'DOUBLE', value: 0, old: null, formula: '=[@[Units]]*[@[Price]]' });
    const ren = step({ op: 'renameColumn', from: 'Units', to: 'Qty' });
    expect(formulaCells([f, ren]).get(bigCellKey(2, 'Total'))?.formula).toBe('=[@[Qty]]*[@[Price]]');
    expect(formulaCells([f, ren, step({ op: 'dropColumn', name: 'Qty' })]).size).toBe(0);
    expect(formulaCells([f, step({ op: 'delete', rids: [2] })]).size).toBe(0);
  });

  it('finds the file\'s own columns from the columns after the steps', () => {
    const ref: BigTableRef = { view: 't', fileName: 't.csv', kind: 'csv', rows: 5, inMemory: true,
      columns: [{ name: 'Qty', type: 'DOUBLE' }, { name: 'Price', type: 'DOUBLE' }, { name: 'Total', type: 'DOUBLE' }, { name: 'Note', type: 'VARCHAR' }, { name: 'Extra', type: 'DOUBLE' }],
      edits: [step({ op: 'renameColumn', from: 'Units', to: 'Qty' }), step({ op: 'addColumn', name: 'Extra', type: 'DOUBLE' })] };
    expect(baseColumns(ref)).toEqual(BASE);
  });
});
