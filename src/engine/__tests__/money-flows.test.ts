import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook, createTable } from '../workbook';
import { flowPlansFor, flowSummary } from '../moneyFlows';

// a borrowings sheet: 8-digit amounts under finance headings must stay amounts, not codes
function debtWorkbook() {
  let wb = createWorkbook();
  const banks = ['HDFC Bank', 'SBI', 'Axis Bank', 'ICICI Bank', 'Kotak', 'Yes Bank'];
  const rows: (string | number)[][] = [['Lender', 'Sanctioned Limit', 'Opening Outstanding', 'Drawdown', 'Repayment', 'Closing Outstanding', 'Interest Rate', 'Payment Frequency']];
  for (let i = 0; i < 24; i++) {
    const open = 10000000 + i * 1234567, draw = 2000000 + i * 54321, rep = 1500000 + i * 12345;
    rows.push([banks[i % 6], 50000000 + i * 1000000, open, draw, rep, open + draw - rep, 8.1 + (i % 5) * 0.4, [1, 6, 12][i % 3]]);
  }
  wb = { ...wb, sheets: [{ ...wb.sheets[0], name: 'Master', rows: rows as never }] };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: rows.length - 1, c2: rows[0].length - 1 }, 'Master').wb;
  return wb;
}

describe('money in and out', () => {
  it('reads limits, drawdowns, repayments and balances, and plans position and movement pages', () => {
    useStore.getState().openWorkbook(debtWorkbook());
    const { wb, model } = useStore.getState();
    const t = wb.tables[0];
    expect(flowSummary(wb, model, t.id)).toMatch(/balances/);
    const plans = flowPlansFor(wb, model, t.id);
    expect(plans.some(p => p.id.startsWith('flow:position'))).toBe(true);
    expect(plans.some(p => p.id.startsWith('flow:moves'))).toBe(true);
    for (const p of plans) expect(p.visuals.length).toBeGreaterThan(3);
  });
  it('does not treat a payment frequency as money', () => {
    useStore.getState().openWorkbook(debtWorkbook());
    const { wb, model } = useStore.getState();
    const text = JSON.stringify(flowPlansFor(wb, model, wb.tables[0].id).map(p => p.measures.map(m => m.formula)));
    expect(text).not.toMatch(/Payment Frequency/);
  });
});
