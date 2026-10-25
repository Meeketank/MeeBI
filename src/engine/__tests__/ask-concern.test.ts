// "Concern" is a request to find the problem, not a value to look for in the data.
import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse, type Reply } from '../assistant';
import { CONCERN } from '../analyst/index';
import { globalSuperstore } from './fixtures/globalSuperstore';

const all = (r: Reply) => [r.text, ...r.points].join(' ');
beforeAll(() => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(globalSuperstore(1500)), 'Sheet1');
  useStore.getState().openWorkbook(mergeImport(createWorkbook('S'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
});

describe('questions about a concern', () => {
  it('reads concern phrasings as asking for the problem', () => {
    for (const q of ['the most important area of concern in the business', 'what is the biggest concern?', 'any concerns about discounting', 'areas of concern', 'what is going wrong', 'red flags in sales'])
      expect(CONCERN.test(q), q).toBe(true);
    for (const q of ['total sales by region', 'top 5 products by profit', 'concert ticket sales'])
      expect(CONCERN.test(q), q).toBe(false);
  });

  it('finds the problem for the case-study question, with a visual', () => {
    const r = converse('Identify the most important area of concern in the business. You may investigate: • Region • Product category • Channel • Customer segment • Discounting • Returns You must use an appropriate visual to demonstrate the problem.', useStore.getState().model)!;
    expect(all(r)).not.toMatch(/could not find "concern|no column for concern/i);
    expect(r.text).toMatch(/biggest leak is Furniture/);
    expect(r.text).not.toMatch(/^Yes,/);
    expect(r.analyst?.analyses[0].tables.some(t => t.chart)).toBe(true);
  });

  it('answers short concern questions with the problem, not a list of records', () => {
    for (const q of ['what is the biggest concern in the business?', 'Identify the most important area of concern in the business']) {
      const r = converse(q, useStore.getState().model)!;
      expect(all(r), q).not.toMatch(/could not find "concern|no column for concern|records for/i);
      expect(r.text, q).toMatch(/Profit|margin|lose/i);
    }
  });

  it('a concern about discounting looks at losses from discounts', () => {
    const r = converse('any concerns about discounting?', useStore.getState().model)!;
    expect(all(r)).toMatch(/lose money/);
  });
});
