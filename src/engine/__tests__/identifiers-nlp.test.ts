// Product data (a RIDGID-style catalog): catalog numbers, UPC/EAN barcodes and HS tariff codes are codes,
// not amounts, so nothing adds them up; everyday phrasing and short forms read the same as the formal words.

import { describe, it, expect } from 'vitest';
import { createWorkbook, createTable } from '../workbook';
import { Model } from '../model';
import { CalcEngine } from '../calc';
import { isIdName, isIdentifierColumn, profileWorkbook } from '../understand';
import { everydayPhrases } from '../english';
import { generateCode } from '../code/generate';
import { uselessVisual } from '../visualCheck';
import { toRephrase, recallRephrase, mergeRephrase } from '../brain/rephrase';
import { COMMON } from '../shortForms';
import type { Workbook, Raw, Visual } from '../types';
import type { BrainSchema } from '../brain/plan';

const ROWS: Raw[][] = [['Catalog Number', 'Group', 'Calculated Price', 'UPC-EAN', 'HSC-Tariff Number', 'Package Width', 'Wattage', 'Allow StD Pack to be Broken']];
const groups = ['Price', 'Master Data', 'Motor Specifications', 'Shipping Data Package'];
for (let i = 0; i < 40; i++) {
  ROWS.push([i === 7 ? '39748R' : 10000 + i * 137, groups[i % 4], 5 + (i * 7.3) % 90, 648846000000 + i * 11, i % 3 ? 8467290051 : 8205400000 + (i % 5), 3 + (i % 6) * 0.5, 500 + (i % 4) * 250, i % 25 === 0 ? 'Yes' : 'No']);
}
function makeModel(): Model {
  let wb: Workbook = createWorkbook();
  wb.sheets[0] = { ...wb.sheets[0], name: 'Products', rows: ROWS };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: ROWS.length - 1, c2: ROWS[0].length - 1 }, 'Products').wb;
  return new Model(wb, new CalcEngine(wb));
}
const model = makeModel();
const ds = model.dataset(model.wb.tables[0].id)!;
const col = (h: string) => ds.cols[ds.headers.indexOf(h)];

describe('identifier columns', () => {
  it('reads product, barcode and tariff codes by their names and short forms', () => {
    for (const h of ['SKU', 'UPC-EAN', 'UPC', 'EAN13', 'GTIN', 'HSC-Tariff Number', 'HS Code', 'HTS', 'ECCN', 'Catalog Number', 'Cat No', 'Part #', 'Model No.', 'Serial Number', 'Item Code', 'ASIN', 'MPN', 'Phone Number', 'Order No'])
      expect(isIdName(h), h).toBe(true);
    for (const h of ['Number of Orders', 'Total Number', 'No. of items', 'Price', 'Package Width', 'Wattage', 'Units', 'Sales'])
      expect(isIdName(h), h).toBe(false);
  });

  it('reads codes from the shape of the values whatever the heading', () => {
    expect(isIdentifierColumn('Barcode Value', col('UPC-EAN'))).toBe(true);
    expect(isIdentifierColumn('Ref', [1, 2, 3, 4, 5, 6])).toBe(true);
    expect(isIdentifierColumn('Mystery', [648846000001, 648846000012, 648846000023, 648846000034, 648846000045, 648846000056])).toBe(true);
    // amounts with long values are not codes when the heading says they are amounts
    expect(isIdentifierColumn('Revenue', [123456789, 223456789, 323456789, 423456789, 523456789])).toBe(false);
    expect(isIdentifierColumn('Calculated Price', col('Calculated Price'))).toBe(false);
    expect(isIdentifierColumn('Wattage', col('Wattage'))).toBe(false);
  });

  it('never adds up codes when profiling the data for dashboards', () => {
    const p = profileWorkbook(model)[0];
    const summed = p.sums.map(c => c.name);
    const averaged = p.averages.map(c => c.name);
    for (const h of ['UPC-EAN', 'HSC-Tariff Number', 'Catalog Number']) {
      expect(summed, h).not.toContain(h);
      expect(averaged, h).not.toContain(h);
    }
    expect([...summed, ...averaged]).toContain('Calculated Price');
  });

  it('English to code counts a code instead of adding it up', () => {
    const g = generateCode(model, 'sum of upc-ean by group', 'dax');
    expect(g.code).toContain('DISTINCTCOUNT');
    expect(g.code).not.toMatch(/SUM\([^)]*UPC/);
    const s = generateCode(model, 'total HSC-Tariff Number', 'sql');
    expect(s.code).not.toMatch(/SUM\([^)]*Tariff/i);
  });
});

describe('charts that say nothing', () => {
  const t = model.wb.tables[0];
  const bar = (values: Visual['values']): Visual => ({ id: 'v', type: 'bar', layout: { x: 0, y: 0, w: 6, h: 6 }, category: [{ table: t.id, column: 'Group' }], values, filters: [], format: {} });
  it('drops a total of an identifier and a chart where every bar ties', () => {
    expect(uselessVisual(model, bar([{ table: t.id, column: 'UPC-EAN', agg: 'sum' }]))).toMatch(/identifier/);
    // ten rows in each group: the row count is the same for all four
    expect(uselessVisual(model, bar([{ table: t.id, column: 'Group', agg: 'count' }]))).toMatch(/same value/);
    expect(uselessVisual(model, bar([{ table: t.id, column: 'Calculated Price', agg: 'sum' }]))).toBeNull();
  });
});

describe('everyday English', () => {
  it('says casual phrasing the way the readers know it', () => {
    // "region wise" is read by the question reader itself, which knows where a heading of several words starts
    expect(generateCode(model, 'gimme avg calculated price group wise', 'dax').code).toMatch(/AVERAGE\(Products\[Calculated Price\]\)[\s\S]*Products\[Group\]/);
    expect(everydayPhrases('no. of orders by city')).toBe('number of orders by city');
    expect(everydayPhrases('# of tickets')).toBe('number of tickets');
    expect(everydayPhrases('% of total sales by region')).toBe('share of sales by region');
    expect(everydayPhrases('AOV by region')).toBe('average order value by region');
    expect(everydayPhrases('which region made the most money')).toBe('which region had the most revenue');
    expect(everydayPhrases('AOV by region', new Set(['aov']))).toBe('AOV by region');
  });

  it('knows product, packaging and trade short forms', () => {
    for (const k of ['upc', 'ean', 'gtin', 'hts', 'eccn', 'msrp', 'moq', 'pkg', 'rpm', 'mfr', 'fob']) expect(COMMON[k]?.length, k).toBeGreaterThan(0);
  });
});

describe('reworded questions are remembered', () => {
  const schema: BrainSchema = { tables: [{ name: 'Sales', columns: [{ name: 'Region', type: 'text' }, { name: 'Revenue', type: 'number' }, { name: 'City', type: 'text' }] }] };
  it('answers the same kind of question from memory, with the columns of the new question', () => {
    const e = toRephrase('whats the dough per Region', 'total Revenue by Region', schema)!;
    expect(e).not.toBeNull();
    const mem = mergeRephrase([], e);
    expect(recallRephrase('whats the dough per City', schema, mem)).toBe('total Revenue by City');
    expect(recallRephrase('something else entirely', schema, mem)).toBeNull();
  });
});
