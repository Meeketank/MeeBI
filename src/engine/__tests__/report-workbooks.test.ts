import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { createWorkbook } from '../workbook';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { profileWorkbook } from '../understand';
import { suggestRelationships } from '../autoRelate';

// MIS-style workbooks: two heading rows, note blocks between the figures,
// remarks typed beside them, and lookup lists other sheets point to.

const toBuf = (sheets: [string, unknown[][], XLSX.Range[]?][]) => {
  const wb = XLSX.utils.book_new();
  for (const [n, rows, merges] of sheets) { const ws = XLSX.utils.aoa_to_sheet(rows); if (merges) ws['!merges'] = merges; XLSX.utils.book_append_sheet(wb, ws, n); }
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
};
const open = (buf: Uint8Array) => { const wb = mergeImport(createWorkbook(), importSpreadsheet(buf), true); return { wb, model: new Model(wb, new CalcEngine(wb)) }; };

describe('report-style sheets', () => {
  it('names columns from two heading rows and reads "@" as the rate', () => {
    const rows = [
      [null, 'Apr-26', null, null, 'May-26', null, null],
      ['Facility', 'Utilisation', '@', 'Interest', 'Utilisation', '@', 'Interest'],
      ['Term loan', 100, 0.08, 8, 110, 0.081, 9],
      ['CP', 50, 0.07, 3.5, 40, 0.072, 2.9],
      ['ECB', 70, 0.06, 4.2, 70, 0.06, 4.2],
    ];
    const merges = [{ s: { r: 0, c: 1 }, e: { r: 0, c: 3 } }, { s: { r: 0, c: 4 }, e: { r: 0, c: 6 } }];
    const { wb, model } = open(toBuf([['ABP', rows, merges]]));
    expect(model.dataset(wb.tables[0].id)!.headers).toEqual(['Facility', 'Apr-26 Utilisation', 'Apr-26 Rate', 'Apr-26 Interest', 'May-26 Utilisation', 'May-26 Rate', 'May-26 Interest']);
  });

  it('leaves note blocks and one-line fragments out of the tables', () => {
    const rows = [
      ['A', 'USD Acceptance'], [null, 'check the LC opened this month'], [null, 'reason for lesser LC to be shared'], [null, 'details of the repo rate change'],
      [], [],
      ['Particulars', 'Vol - Crs', 'Rate', 'Tenor'], ['Commercial paper', null, null, null],
      [], [],
      ['Lender', 'Amount', 'Rate'], ['Bank A', 100, 0.08], ['Bank B', 200, 0.07], ['Bank C', 150, 0.09],
    ];
    const res = importSpreadsheet(toBuf([['MIS', rows]]));
    expect(res.tables.map(t => t.range.r1)).toEqual([10]);
  });

  it('treats remarks beside the figures as notes, not groups', () => {
    const rows: unknown[][] = [['Facility', 'Amount', 'Remarks']];
    const remarks = ['check and change commission', 'reason for lesser LC', 'Tata impact to check', 'SOFR and spread required'];
    for (let i = 0; i < 30; i++) rows.push([`F${i % 6}`, 100 + i, i % 7 === 0 ? remarks[(i / 7) % 4] : null]);
    const { model } = open(toBuf([['Loans', rows]]));
    const p = profileWorkbook(model)[0];
    expect(p.columns.find(c => c.name === 'Remarks')?.role).toBe('text');
  });
});

describe('linking tables across sheets', () => {
  const lists = [['Instrument', null, 'Lender'], ['Bond', null, 'Bank A'], ['Loan', null, 'Bank B'], ['ECB', null, 'Bank C'], ['CP', null, 'Bank D'], [null, null, 'Bank E'], [null, null, 'Bank F']];
  const loans = [['Lender', 'Instrument', 'Amount']];
  for (let i = 0; i < 12; i++) loans.push([`Bank ${'ABCDE'[i % 5]}`, ['Bond', 'Loan', 'ECB', 'CP'][i % 4], String(100 + i)]);
  const repay = [['Lender', 'Instrument', 'Repaid']];
  for (let i = 0; i < 8; i++) repay.push([`Bank ${'ABC'[i % 3]}`, ['Bond', 'Loan'][i % 2], String(10 + i)]);
  const num = (rows: string[][]) => rows.map((r, i) => (i ? r.map((v, j) => (j === 2 ? +v : v)) : r));

  it('links the sheets that name a lender or instrument to the lists of them', () => {
    const { wb, model } = open(toBuf([['Inputs', lists], ['Loans', num(loans)], ['Repayment', num(repay)]]));
    const name = (id: string) => wb.tables.find(t => t.id === id)!.name;
    const got = suggestRelationships(model).map(s => `${name(s.fromTable)}[${s.fromColumn}]->${name(s.toTable)}[${s.toColumn}]${s.active ? '' : ' inactive'}`).sort();
    expect(got).toEqual(['Loans[Instrument]->Inputs[Instrument]', 'Loans[Lender]->Inputs2[Lender]', 'Repayment[Instrument]->Inputs[Instrument]', 'Repayment[Lender]->Inputs2[Lender]']);
  });

  it('never links amounts that happen to match', () => {
    const a = [['Loan ID', 'Amount'], ['L1', 100], ['L2', 200], ['L3', 300], ['L4', 400]];
    const b = [['Loan ID', 'Amount', 'Month'], ['L1', 100, 'Apr'], ['L2', 200, 'Apr'], ['L1', 300, 'May'], ['L2', 400, 'May']];
    const { model } = open(toBuf([['Loans', a], ['Monthly', b]]));
    expect(suggestRelationships(model).map(s => `${s.fromColumn}->${s.toColumn}`)).toEqual(['Loan ID->Loan ID']);
  });
});
