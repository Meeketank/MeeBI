// QA verification (26 Nov 2026), Part 5: the a/an caveat (N1) and "Value" read as money (N3).
import { describe, it, expect } from 'vitest';
import { createWorkbook, createSheet } from '../workbook';
import { autoFormatSheet } from '../autoformat';
import { article } from '../bridge';
import { MONEY_VALUE } from '../understand';
import type { Workbook } from '../types';

describe('N1: "a" or "an" before the bridging table', () => {
  it('picks the article from the next word', () => {
    expect(article('order item')).toBe('an');
    expect(article('product')).toBe('a');
    expect(article('hour')).toBe('an');
    expect(article('user')).toBe('a');
    expect(article('Invoice')).toBe('an');
  });
});

describe('N3: a column named just "Value" is not money', () => {
  const fmtOf = (header: string) => {
    const wb0 = createWorkbook();
    const rows = [['Run', header], ...Array.from({ length: 20 }, (_, i) => [`Run-${i + 1}`, 2])];
    const sh = createSheet('Data', rows);
    const wb: Workbook = { ...wb0, sheets: [sh] };
    const s = autoFormatSheet(wb, sh.id, () => null, '₹').wb.sheets[0];
    return s.colStyles?.[1]?.nf ?? s.styles['1:1']?.nf ?? '';
  };
  it('leaves "Value" without a currency', () => expect(fmtOf('Value')).not.toMatch(/₹/));
  it('still formats money names as currency', () => {
    expect(fmtOf('Order Value')).toMatch(/₹/);
    expect(fmtOf('Revenue')).toMatch(/₹/);
  });
  it('reads "value" as money only with a money word or a currency', () => {
    for (const n of ['Order Value', 'TradeValue', 'Value (₹)', 'value_inr', 'Gross value']) expect(MONEY_VALUE.test(n)).toBe(true);
    for (const n of ['Value', 'value', 'Sensor value', 'Value 2']) expect(MONEY_VALUE.test(n)).toBe(false);
  });
});
