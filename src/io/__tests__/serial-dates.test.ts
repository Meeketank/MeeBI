import { describe, it, expect } from 'vitest';
import { createWorkbook } from '../../engine/workbook';
import { serialDates } from '../typefix';

describe('dates that arrive as bare numbers', () => {
  const mk = (head: string, vals: (number | string)[]) => {
    const wb = createWorkbook();
    const s = wb.sheets[0];
    s.rows = [[head], ...vals.map(v => [v])];
    const range = { r1: 0, c1: 0, r2: vals.length, c2: 0 };
    return { s, fixes: serialDates(s, s, range) };
  };
  it('formats serial numbers in a date-named column, including Maturity_Date and snake_case names', () => {
    for (const h of ['Maturity Date', 'Maturity_Date', 'invoice_date', 'DOB', 'Due']) {
      const { s, fixes } = mk(h, [47971, 46000, 45123, 44000]);
      expect(fixes.length, h).toBe(1);
      expect(s.styles['1,0']?.nf ?? Object.values(s.styles)[0]?.nf, h).toBe('dd-mmm-yyyy');
    }
  });
  it('leaves amounts alone', () => {
    expect(mk('Amount', [47971, 46000, 45123, 44000]).fixes.length).toBe(0);
    expect(mk('Updated Total', [100, 200, 300]).fixes.length).toBe(0);
  });
});
