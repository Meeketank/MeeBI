import { describe, it, expect } from 'vitest';
import { learn, runProgram } from '../flashfill';
import { checkValidation, listOptions } from '../validation';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import type { DataValidation } from '../types';

describe('flash fill', () => {
  const cases: [string[][], string[], string[][], string[]][] = [
    [[['John Smith']], ['John'], [['Mary Jones'], ['Ann Lee']], ['Mary', 'Ann']],
    [[['John Smith']], ['Smith, John'], [['Mary Jones']], ['Jones, Mary']],
    [[['john smith']], ['J.S.'], [['mary jones']], ['M.J.']],
    [[['alice@example.com']], ['alice'], [['bob.k@corp.io']], ['bob']],
    [[['2025-03-14']], ['14/03/2025'], [['2024-12-01']], ['01/12/2024']],
    [[['John', 'Smith']], ['JOHN SMITH'], [['Mary', 'Jones']], ['MARY JONES']],
  ];
  for (const [src, out, test, expected] of cases) {
    it(`${src[0].join('|')} → ${out[0]}`, () => {
      const prog = learn(src.map((s, i) => ({ sources: s, output: out[i] })));
      expect(prog).not.toBeNull();
      expect(test.map(t => runProgram(prog!, t))).toEqual(expected);
    });
  }
});

describe('data validation', () => {
  const wb = createWorkbook();
  wb.sheets[0] = { ...wb.sheets[0], rows: [['North'], ['South'], ['East']] };
  const eng = new CalcEngine(wb);
  const sid = wb.sheets[0].id;
  const v = (rule: DataValidation['rule']): DataValidation => ({ id: 'v', range: { r1: 0, c1: 1, r2: 9, c2: 1 }, rule, allowBlank: true, strict: true });
  it('lists from literals and ranges', () => {
    expect(listOptions(v({ kind: 'list', source: 'a, b ,c' }), eng, sid)).toEqual(['a', 'b', 'c']);
    expect(listOptions(v({ kind: 'list', source: '=A1:A3' }), eng, sid)).toEqual(['North', 'South', 'East']);
    expect(checkValidation(v({ kind: 'list', source: '=A1:A3' }), 'south', eng, sid, 0, 1)).toBeNull();
    expect(checkValidation(v({ kind: 'list', source: '=A1:A3' }), 'West', eng, sid, 0, 1)).toBeTruthy();
  });
  it('checks numbers, dates, text length and custom formulas', () => {
    expect(checkValidation(v({ kind: 'whole', op: 'between', v1: '1', v2: '10' }), 5, eng, sid, 0, 1)).toBeNull();
    expect(checkValidation(v({ kind: 'whole', op: 'between', v1: '1', v2: '10' }), 5.5, eng, sid, 0, 1)).toBeTruthy();
    expect(checkValidation(v({ kind: 'date', op: 'gte', v1: '2025-01-01' }), 45000, eng, sid, 0, 1)).toBeTruthy();
    expect(checkValidation(v({ kind: 'textLength', op: 'lte', v1: '3' }), 'abcd', eng, sid, 0, 1)).toBeTruthy();
    expect(checkValidation(v({ kind: 'custom', formula: '=ISNUMBER(B1)' }), 1, eng, sid, 0, 1)).not.toBe(undefined);
  });
});

describe('named ranges', () => {
  it('evaluates names in formulas', () => {
    const wb = createWorkbook();
    wb.sheets[0] = { ...wb.sheets[0], rows: [[1], [2], [3], ['=SUM(Data)*TaxRate']] };
    wb.names = [{ name: 'Data', ref: 'Sheet1!$A$1:$A$3' }, { name: 'TaxRate', ref: '0.5' }];
    const eng = new CalcEngine(wb);
    expect(eng.getValue(wb.sheets[0].id, 3, 0)).toBe(3);
  });
});

import { sampleWorkbook } from '../../io/sample';
import { Model } from '../model';
import { answer } from '../nlq';
import { runQuery } from '../query';

describe('natural-language questions', () => {
  const wb = sampleWorkbook();
  const model = new Model(wb, new CalcEngine(wb));
  const ask = (q: string) => answer(q, model)!;
  it('understands measures, categories, filters, top N and chart words', () => {
    const a = ask('total revenue by region');
    expect(a.visual.type).toBe('column');
    expect(model.fieldLabel(a.visual.values[0])).toBe('Total Revenue');
    expect(a.visual.category[0].column).toBe('Region');
    const b = ask('top 5 customers by revenue as a pie');
    expect(b.visual.type).toBe('pie');
    expect(b.visual.topN).toBe(5);
    expect(b.visual.category[0].column).toBe('Customer');
    const c = ask('units sold by month in 2025');
    expect(c.visual.type).toBe('line');
    expect(c.visual.category[0].dateLevel).toBe('yearMonth');
    expect(c.visual.filters[0].values).toEqual(['y2025']);
    const d = ask('how many orders for north');
    expect(d.visual.type).toBe('card');
    const res = runQuery(model, { category: [], values: d.visual.values, filters: d.visual.filters });
    expect(typeof res.totals[0]).toBe('number');
    expect(res.totals[0] as number).toBeLessThan(600);
    const e = ask('average units by product category');
    expect(e.visual.values[0].agg).toBe('avg');
    expect(e.visual.category[0].column).toBe('Category');
  });
});
