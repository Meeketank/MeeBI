import { describe, it, expect } from 'vitest';
import { daxTokens, formatDax } from '../dax';

describe('DAX editor helpers', () => {
  it('colours tokens and pairs brackets', () => {
    const t = daxTokens(`CALCULATE([Sales], 'Date Table'[Year] = 2025, Sales[Qty] > 1) // note`);
    const kinds = t.filter(x => x.k !== 'ws').map(x => `${x.k}:${x.s}`);
    expect(kinds).toEqual(['function:CALCULATE', 'paren:(', 'measure:[Sales]', 'op:,', "table:'Date Table'", 'column:[Year]', 'op:=', 'number:2025', 'op:,', 'table:Sales', 'column:[Qty]', 'op:>', 'number:1', 'paren:)', 'comment:// note']);
    const open = t.findIndex(x => x.s === '(');
    expect(t[t[open].mate!].s).toBe(')');
    expect(daxTokens('SUM((1)').find(x => x.s === '(')!.bad).toBe(true);
    expect(daxTokens('VAR x = 1 RETURN x').filter(x => x.k === 'keyword').map(x => x.s)).toEqual(['VAR', 'RETURN']);
  });

  it('lays out long formulas', () => {
    expect(formatDax('sum(Sales[Revenue])')).toBe('SUM(Sales[Revenue])');
    const long = formatDax('CALCULATE(SUM(Sales[Revenue]), FILTER(ALL(Customers[Region]), Customers[Region] = "South"), USERELATIONSHIP(Sales[ShipDate], Calendar[Date]))');
    expect(long).toBe([
      'CALCULATE(',
      '    SUM(Sales[Revenue]),',
      '    FILTER(ALL(Customers[Region]), Customers[Region] = "South"),',
      '    USERELATIONSHIP(Sales[ShipDate], Calendar[Date])',
      ')',
    ].join('\n'));
    expect(formatDax('var a = SUM(Sales[Units]) var b = a * 2 return DIVIDE(b, a)')).toBe('VAR a = SUM(Sales[Units])\nVAR b = a * 2\nRETURN DIVIDE(b, a)');
  });
});
