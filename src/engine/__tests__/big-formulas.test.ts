import { describe, it, expect } from 'vitest';
import { CellError } from '../types';
import { createWorkbook, addSheet, createTable } from '../workbook';
import { CalcEngine } from '../calc';
import { criteriaSql, takeBigFormulaQuestions, putBigFormulaAnswer } from '../bigFormulas';

function bigBook(formula: string) {
  let wb = createWorkbook('t');
  const a = addSheet(wb, 'Sales', [['Region', 'Units', 'Date'], ['North', 5, 45292], ['South', 7, 45293]]);
  const tb = createTable(a.wb, a.sheet.id, { r1: 0, c1: 0, r2: 2, c2: 2 }, 'Sales');
  wb = { ...tb.wb, tables: tb.wb.tables.map(t => (t.id === tb.table.id ? { ...t, big: { view: 'sales', fileName: 'sales.csv', kind: 'csv' as const, rows: 5_000_000, columns: [{ name: 'Region', type: 'VARCHAR' }, { name: 'Units', type: 'BIGINT' }, { name: 'Date', type: 'DATE' }], inMemory: true } } : t)) };
  const b = addSheet(wb, 'Report', [[formula]]);
  return { wb: b.wb, sid: b.sheet.id };
}

describe('sheet formulas over a big table', () => {
  it('reads Excel criteria as SQL', () => {
    expect(criteriaSql('"Region"', 'VARCHAR', 'North')).toBe(`COALESCE(lower(CAST("Region" AS VARCHAR)) = lower('North'), FALSE)`);
    expect(criteriaSql('"Units"', 'BIGINT', '>10')).toBe('"Units" > 10');
    expect(criteriaSql('"Units"', 'BIGINT', 3)).toBe('"Units" = 3');
    expect(criteriaSql('"Region"', 'VARCHAR', 'S*')).toBe(`COALESCE(CAST("Region" AS VARCHAR) ILIKE 'S%' ESCAPE '\\', FALSE)`);
    expect(criteriaSql('"Region"', 'VARCHAR', '<>North')).toBe(`NOT COALESCE(lower(CAST("Region" AS VARCHAR)) = lower('North'), FALSE)`);
    expect(criteriaSql('"Date"', 'DATE', '>=1/1/2024')).toBe(`"Date" >= TRY_CAST('2024-01-01' AS DATE)`);
    expect(criteriaSql('"Region"', 'VARCHAR', '')).toBe(`("Region" IS NULL OR CAST("Region" AS VARCHAR) = '')`);
  });

  it('asks DuckDB for every row, shows #GETTING_DATA, then the answer', () => {
    takeBigFormulaQuestions();
    const { wb, sid } = bigBook('=SUMIFS(Sales[Units], Sales[Region], "North")');
    const e = new CalcEngine(wb);
    const v = e.getValue(sid, 0, 0);
    expect(v).toBeInstanceOf(CellError);
    expect((v as CellError).code).toBe('#GETTING_DATA');
    const asked = takeBigFormulaQuestions();
    expect(asked).toHaveLength(1);
    expect(asked[0].sql).toBe(`SELECT COALESCE(SUM("Units"), 0) FROM "sales" WHERE COALESCE(lower(CAST("Region" AS VARCHAR)) = lower('North'), FALSE)`);
    putBigFormulaAnswer(asked[0].key, 1234567);
    e.recalcVolatile();
    expect(e.getValue(sid, 0, 0)).toBe(1234567);
  });

  it('covers the common aggregates', () => {
    const sqlOf = (f: string) => { takeBigFormulaQuestions(); const { wb, sid } = bigBook(f); new CalcEngine(wb).getValue(sid, 0, 0); return takeBigFormulaQuestions()[0]?.sql; };
    expect(sqlOf('=SUM(Sales[Units])')).toBe('SELECT COALESCE(SUM("Units"), 0) FROM "sales"');
    expect(sqlOf('=COUNTA(Sales[Region])')).toBe(`SELECT COUNT(NULLIF(CAST("Region" AS VARCHAR), '')) FROM "sales"`);
    expect(sqlOf('=ROWS(Sales)')).toBe('SELECT COUNT(*) FROM "sales"');
    expect(sqlOf('=COUNTIF(Sales[Units], ">5")')).toBe('SELECT COUNT(*) FROM "sales" WHERE "Units" > 5');
    expect(sqlOf('=MAX(Sales[Date])')).toBe('SELECT MAX("Date") FROM "sales"');
    expect(sqlOf('=AVERAGEIF(Sales[Region], "South", Sales[Units])')).toBe(`SELECT AVG("Units") FROM "sales" WHERE COALESCE(lower(CAST("Region" AS VARCHAR)) = lower('South'), FALSE)`);
    // other functions run on the preview rows as before
    expect(sqlOf('=VLOOKUP("North", Sales, 2, FALSE)')).toBeUndefined();
  });

  it('covers A1 range references over big table columns (e.g. Sales!B2:B5000001)', () => {
    const sqlOf = (f: string) => { takeBigFormulaQuestions(); const { wb, sid } = bigBook(f); new CalcEngine(wb).getValue(sid, 0, 0); return takeBigFormulaQuestions()[0]?.sql; };
    expect(sqlOf('=SUM(Sales!B2:B5000001)')).toBe('SELECT COALESCE(SUM("Units"), 0) FROM "sales"');
  });
});
