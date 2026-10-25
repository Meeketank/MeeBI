import { describe, it, expect } from 'vitest';
import type { BigEdit, BigTableRef } from '../types';
import { editSql, undoSql, sqlLiteral, sharedSteps, withBigEdit, nextRid, bigVersion, fitsType, typeKind, formulaToSql, formulaColumns, recalcSql } from '../bigEdits';

const ref: BigTableRef = { view: 'sales', fileName: 'sales.csv', kind: 'csv', rows: 5_000_000, columns: [{ name: 'Region', type: 'VARCHAR' }, { name: 'Units', type: 'BIGINT' }, { name: 'Date', type: 'DATE' }], inMemory: true };

describe('big table edits', () => {
  it('writes values as literals of the column type', () => {
    expect(sqlLiteral('O\'Neil', 'VARCHAR')).toBe("'O''Neil'");
    expect(sqlLiteral(12, 'BIGINT')).toBe('CAST(12 AS BIGINT)');
    expect(sqlLiteral(45292, 'DATE')).toBe("TRY_CAST('2024-01-01' AS DATE)");
    expect(sqlLiteral(null, 'DATE')).toBe('NULL');
    expect(sqlLiteral(7, 'VARCHAR')).toBe("'7'");
  });
  it('knows which values fit a column', () => {
    expect(fitsType('abc', 'BIGINT')).toBe(false);
    expect(fitsType(3, 'DOUBLE')).toBe(true);
    expect(fitsType('anything', 'VARCHAR')).toBe(true);
    expect(fitsType(null, 'DATE')).toBe(true);
    expect(typeKind('DECIMAL(18,2)')).toBe('number');
    expect(typeKind('TIMESTAMP WITH TIME ZONE')).toBe('date');
  });
  it('turns each step into SQL on the hidden row id, and back again', () => {
    const set: BigEdit = { id: 'a', op: 'set', rid: 9, col: 'Units', type: 'BIGINT', value: 5, old: 2 };
    expect(editSql('sales', set)).toEqual(['UPDATE "sales" SET "Units" = CAST(5 AS BIGINT) WHERE __rid = 9']);
    expect(undoSql('sales', set)).toEqual(['UPDATE "sales" SET "Units" = CAST(2 AS BIGINT) WHERE __rid = 9']);
    const app: BigEdit = { id: 'b', op: 'append', rid: 5_000_000, values: ['North', 1, null], cols: ['Region', 'Units', 'Date'], types: ['VARCHAR', 'BIGINT', 'DATE'] };
    expect(editSql('sales', app)[0]).toBe('INSERT INTO "sales" ("Region", "Units", "Date", __rid) VALUES (\'North\', CAST(1 AS BIGINT), NULL, 5000000)');
    expect(undoSql('sales', app)).toEqual(['DELETE FROM "sales" WHERE __rid = 5000000']);
    expect(undoSql('sales', { id: 'c', op: 'delete', rids: [1, 2] })).toBeNull();
    expect(editSql('sales', { id: 'd', op: 'deleteWhere', col: 'Region', type: 'VARCHAR', value: null, count: 3 })).toEqual(['DELETE FROM "sales" WHERE "Region" IS NULL']);
    expect(undoSql('sales', { id: 'e', op: 'renameColumn', from: 'Units', to: 'Qty' })).toEqual(['ALTER TABLE "sales" RENAME COLUMN "Qty" TO "Units"']);
  });
  it('keeps the row count, columns, next row id and version in step', () => {
    let r = withBigEdit(ref, { id: '1', op: 'append', rid: nextRid(ref), values: [], cols: [], types: [] });
    expect(r.rows).toBe(5_000_001);
    expect(r.fileRows).toBe(5_000_000);
    expect(nextRid(r)).toBe(5_000_001);
    r = withBigEdit(r, { id: '2', op: 'delete', rids: [0, 1, 2] });
    expect(r.rows).toBe(4_999_998);
    r = withBigEdit(r, { id: '3', op: 'renameColumn', from: 'Units', to: 'Qty' });
    r = withBigEdit(r, { id: '4', op: 'addColumn', name: 'Notes', type: 'VARCHAR' });
    r = withBigEdit(r, { id: '5', op: 'dropColumn', name: 'Date' });
    expect(r.columns.map(c => c.name)).toEqual(['Region', 'Qty', 'Notes']);
    expect(bigVersion(r)).not.toBe(bigVersion(ref));
    expect(bigVersion(r)).toBe('sales.csv|5000000|5');
  });
  it('finds where an undone list parts from the applied one', () => {
    const a = [{ id: '1' }, { id: '2' }, { id: '3' }] as BigEdit[];
    expect(sharedSteps(a, a.slice(0, 2))).toBe(2);
    expect(sharedSteps(a, [a[0], { id: 'x' } as BigEdit])).toBe(1);
  });
});

describe('formula columns on big tables', () => {
  const cols = ['Region', 'Units', 'Price', 'Date'];
  const sql = (f: string) => { const r = formulaToSql(f, cols); if ('error' in r) throw new Error(r.error); return r.sql; };
  it('reads columns in brackets and Excel operators', () => {
    expect(sql('=[Units]*[Price]')).toBe('"Units" * "Price"');
    expect(sql('=[@Region]&" - "&[Units]')).toBe('"Region" || \' - \' || "Units"');
    expect(sql('=[Units]^2/10%')).toBe('"Units" ^ 2 / 0.1');
  });
  it('turns Excel functions into DuckDB ones', () => {
    expect(sql('=IF([Region]="North",[Units],0)')).toBe('CASE WHEN "Region" = \'North\' THEN "Units" ELSE 0 END');
    expect(sql('=ROUND([Price]*1.18, 2)')).toBe('round("Price" * 1.18, 2)');
    expect(sql('=YEAR([Date])')).toBe('year("Date")');
    expect(sql('=IF(AND([Units]>10,[Price]<500),"Bulk","Normal")')).toBe('CASE WHEN ("Units" > 10 AND "Price" < 500) THEN \'Bulk\' ELSE \'Normal\' END');
    expect(sql('=UPPER(LEFT([Region],3))')).toBe('upper(left("Region", 3))');
  });
  it('says what is wrong', () => {
    expect(formulaToSql('=[Qty]*2', cols)).toEqual({ error: 'There is no column called Qty.' });
    expect('error' in formulaToSql('=Units*2', cols)).toBe(true);
    expect('error' in formulaToSql('=ROUND([Units]', cols)).toBe(true);
  });
  it('follows renames and works out a changed row again', () => {
    const edits: BigEdit[] = [
      { id: '1', op: 'addColumn', name: 'Total', type: 'DOUBLE', formula: '=[Units]*[Price]' },
      { id: '2', op: 'renameColumn', from: 'Units', to: 'Qty' },
    ];
    expect(formulaColumns(edits, cols).get('Total')).toEqual({ formula: '=[Qty]*[Price]', refs: ['Qty', 'Price'], type: 'DOUBLE' });
    expect(recalcSql('sales', edits, cols, 7, 'Qty')).toEqual(['UPDATE "sales" SET "Total" = TRY_CAST("Qty" * "Price" AS DOUBLE) WHERE __rid = 7']);
    expect(recalcSql('sales', edits, cols, 7, 'Region')).toEqual([]);
    expect(editSql('sales', edits[0], cols)).toEqual(['ALTER TABLE "sales" ADD COLUMN "Total" DOUBLE', 'UPDATE "sales" SET "Total" = TRY_CAST("Units" * "Price" AS DOUBLE)']);
    expect(formulaColumns([...edits, { id: '3', op: 'dropColumn', name: 'Price' }], cols).size).toBe(0);
  });
});
