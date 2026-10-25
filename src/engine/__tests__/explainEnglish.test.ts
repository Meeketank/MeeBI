import { describe, it, expect } from 'vitest';
import { formulaEnglish, daxEnglish, WORDED_FUNCTIONS } from '../explainEnglish';
import { explainFormula } from '../explain';
import { FUNCTION_HELP } from '../formula/help';
import { DAX_HELP } from '../formula/help-dax';
import { toDax } from '../daxWrite';
import { queryToM, mText, mName } from '../powerQueryM';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';

const DASHES = /[‒-―←-⇿]/;

/** A call of `name` with as many arguments as its signature asks for. */
function callOf(name: string, sig: string): string {
  const inner = sig.slice(sig.indexOf('(') + 1, sig.lastIndexOf(')')).replace(/\[[^\]]*\]/g, '').trim();
  const n = inner ? inner.split(',').map(s => s.trim()).filter(s => s && s !== '...').length : 0;
  const pool = ['A1', '2', 'B1:B5', '"x"', 'C1', '3'];
  return `${name}(${Array.from({ length: n }, (_, i) => pool[i % pool.length]).join(',')})`;
}

describe('formulas in plain English', () => {
  it('reads nested Excel formulas from the inside out', () => {
    expect(formulaEnglish('=IF(AND(B2>100,C2<>"Closed"),ROUND(B2*1.1,2),"")')).toBe('If B2 is more than 100 and C2 is not Closed then B2 times 1.1 rounded to 2 decimal places, otherwise empty text.');
    expect(formulaEnglish('=SUMIFS(Sales[Revenue],Sales[Region],"East",Sales[Units],">5")')).toBe('Sum of Revenue where Region is East and Units is more than 5.');
    expect(formulaEnglish('=IFERROR(SUMIFS(Sales[Revenue],Sales[Region],"East")/SUM(Sales[Revenue]),0)')).toBe('Sum of Revenue where Region is East, divided by sum of Revenue, or 0 if that gives an error.');
    expect(formulaEnglish('=INDEX(B:B,MATCH(E2,A:A,0))')).toBe('The value in column B on the row where column A matches E2.');
    expect(formulaEnglish('=[@Units]*XLOOKUP([@Product],Products[Product],Products[Unit Price])*(1-[@Discount])')).toBe("This row's Units times the Unit Price where Product matches this row's Product, times (1 minus this row's Discount).");
    expect(formulaEnglish('=TEXT(TODAY(),"dd-mm-yyyy")')).toBe('Today\'s date written in the format "dd-mm-yyyy".');
    expect(formulaEnglish('=LET(x,A1*2,x+1)')).toMatch(/plus 1, where x is A1 times 2\.$/);
    expect(formulaEnglish('=BESSELJ(A1,2)')).toBe('Bessel function Jn(x), using x = A1 and n = 2.');
  });

  it('reads nested DAX measures', () => {
    const isMeasure = (n: string) => ['Total Revenue', 'Cost', 'Sales'].includes(n);
    expect(daxEnglish('CALCULATE([Total Revenue], SAMEPERIODLASTYEAR(Calendar[Date]))', { isMeasure })).toBe('Total Revenue for the same period last year.');
    expect(daxEnglish('DIVIDE(CALCULATE(SUM(Sales[Sales]), Sales[Region] = "East"), CALCULATE(SUM(Sales[Sales]), ALL(Sales[Region])))')).toBe('Sum of Sales where Region is East, divided by sum of Sales across all regions.');
    expect(daxEnglish('SUMX(FILTER(Sales, Sales[Units] > 10), Sales[Units] * RELATED(Products[Price]))')).toBe('Sum of Units times the related Price for Sales where Units is more than 10.');
    expect(daxEnglish('TOPN(5, VALUES(Products[Name]), [Sales])', { isMeasure })).toBe('The 5 names with the highest Sales.');
    const yoy = daxEnglish('VAR prev = CALCULATE([Sales], DATEADD(Calendar[Date], -1, YEAR)) RETURN DIVIDE([Sales] - prev, prev)', { isMeasure })!;
    expect(yoy).toMatch(/^Sales minus prev, divided by prev, where prev is Sales/);
  });

  it('has a reading for every Excel and DAX function, with no raw function calls and no dashes', () => {
    const missing: string[] = [];
    for (const [name, h] of Object.entries(FUNCTION_HELP)) {
      const f = callOf(name, h.sig);
      const e = formulaEnglish('=' + f);
      if (!e || e.includes(`${name}(`) || DASHES.test(e)) missing.push(`${f}: ${e}`);
    }
    for (const [name, sig] of DAX_HELP) {
      if (name === 'VAR') continue;
      const f = callOf(name, sig).replace(/A1/g, 'Sales[Units]').replace(/B1:B5/g, 'Sales').replace(/C1/g, 'Sales[Region]');
      const e = daxEnglish(f);
      if (!e || e.includes(`${name}(`) || DASHES.test(e)) missing.push(`${f}: ${e}`);
    }
    expect(missing).toEqual([]);
    expect(WORDED_FUNCTIONS.size).toBeGreaterThan(200);
  });

  it('adds an English reading to each part in the explain tree', () => {
    const wb = sampleWorkbook();
    const engine = new CalcEngine(wb);
    const tree = explainFormula('=ROUND(SUM(1,2)*1.5,0)', engine, wb.sheets[0].id, 0, 10);
    if (!('children' in tree)) throw new Error(tree.error);
    expect(tree.english).toBe('sum of 1 and 2 times 1.5 rounded to a whole number');
    expect(tree.children[0].english).toMatch(/sum of 1 and 2/i);
  });
});

describe('formulas written as DAX', () => {
  const ctx = { table: (n: string) => (['Sales', 'Products'].includes(n) ? n : null), measure: (n: string) => (n === 'Total Revenue' ? n : undefined) };
  it('rewrites Excel functions DAX does not have', () => {
    expect(toDax('SUMIFS(Sales[Revenue],Sales[Region],"East")', ctx)).toEqual({ dax: 'CALCULATE(SUM(Sales[Revenue]), Sales[Region] = "East")', problems: [] });
    expect(toDax('COUNTIFS(Sales[Units],">5")', ctx).dax).toBe('CALCULATE(COUNTROWS(Sales), Sales[Units] > 5)');
    expect(toDax('IFS([Total Revenue]>100,"High",TRUE,"Low")', ctx).dax).toBe('SWITCH(TRUE(), [Total Revenue] > 100, "High", "Low")');
    expect(toDax('LET(r,[Total Revenue],r*2)', ctx).dax).toBe('VAR r = [Total Revenue]\nRETURN r * 2');
    expect(toDax('AND(TRUE,FALSE,TRUE)', ctx).dax).toBe('(TRUE() && FALSE() && TRUE())');
  });
  it('says what it cannot carry over', () => {
    expect(toDax('SUM(A1:A5)', ctx).problems.join(' ')).toMatch(/cell reference/);
  });
  it('writes this-row references against the home table of a calculated column', () => {
    expect(toDax('=[@Units]*XLOOKUP([@Product],Products[Product],Products[Unit Price])', { ...ctx, home: 'Sales' }).dax).toBe('Sales[Units] * LOOKUPVALUE(Products[Unit Price], Products[Product], Sales[Product])');
  });
});

describe('queries written as Power Query M', () => {
  it('writes the source and every step, each with its English', () => {
    const q = queryToM({
      id: 'q', name: 'Q', source: { kind: 'rest', url: 'https://x.test/api', method: 'GET', headers: [], recordsPath: 'data.items', paging: { kind: 'none' } },
      steps: [
        { kind: 'filterRows', column: 'Region', op: 'eq', value: 'East' }, { kind: 'renameColumn', from: 'Amt', to: 'Amount' },
        { kind: 'groupBy', keys: ['Region'], aggs: [{ column: 'Amount', agg: 'sum', as: 'Total' }] }, { kind: 'changeType', column: 'Total', to: 'number' },
        { kind: 'merge', table: 'Other', leftKey: 'Region', rightKey: 'Region', join: 'left', columns: ['Manager'] }, { kind: 'append', tables: ['Other'] },
        { kind: 'unpivot', columns: ['Jan', 'Feb'] }, { kind: 'pivot', column: 'Attribute', values: 'Value', agg: 'sum' },
      ],
    }, { tableRef: n => mName(n) });
    expect(q.refreshable).toBe(true);
    expect(q.expression).toMatch(/^let\n {4}Source = Json\.Document\(Web\.Contents\("https:\/\/x\.test\/api"\)\),\n {4}Records = Table\.FromRecords\(Source\[data\]\[items\]\),/);
    for (const fn of ['Table.SelectRows', 'Table.RenameColumns', 'Table.Group', 'Table.TransformColumnTypes', 'Table.NestedJoin', 'Table.Combine', 'Table.Unpivot', 'Table.Pivot']) expect(q.expression).toContain(fn);
    expect(q.steps.map(s => s.english)).toContain('Rename Amt to Amount');
    expect(q.expression).toMatch(/\nin\n {4}#"[^"]+"$/);
  });
  it('quotes M text and names', () => {
    expect(mText('say "hi"')).toBe('"say ""hi"""');
    expect(mName('Source')).toBe('Source');
    expect(mName('Filtered Rows')).toBe('#"Filtered Rows"');
  });
});
