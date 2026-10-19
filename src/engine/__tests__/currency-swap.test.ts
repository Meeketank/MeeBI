import { describe, it, expect } from 'vitest';
import { swapFormatCurrency, swapCurrency } from '../currency';
import { createWorkbook, createSheet } from '../workbook';

describe('switching the workbook currency', () => {
  it('rewrites quoted, bare and tagged currency labels', () => {
    expect(swapFormatCurrency('"$"#,##0.00', '₹')).toBe('"₹"#,##0.00');
    expect(swapFormatCurrency('$#,##0;[Red]-$#,##0', '€')).toBe('"€"#,##0;[Red]-"€"#,##0');
    expect(swapFormatCurrency('[$€-407] #,##0.00', '₹')).toBe('"₹" #,##0.00');
    expect(swapFormatCurrency('"USD "#,##0', 'AED ')).toBe('"AED "#,##0');
  });
  it('leaves non-currency formats alone', () => {
    for (const f of ['0.0%', '#,##0', 'dd/mm/yyyy', 'General', '"units"#,##0', '[$-409]mmm yy']) expect(swapFormatCurrency(f, '₹')).toBe(f);
  });
  it('new workbooks default to rupees', () => {
    expect(createWorkbook('x').settings.currency).toBe('₹');
  });
  it('updates cells, columns, measures and visuals', () => {
    const wb0 = createWorkbook('x');
    const sh = { ...createSheet('S'), styles: { '1:1': { nf: '"₹"#,##0.00', b: true }, '1:2': { nf: '0%' } }, colStyles: { 3: { nf: '₹#,##0' } } };
    const wb = { ...wb0, sheets: [sh], measures: [{ id: 'm', name: 'Sales', expr: 'SUM(T[Sales])', format: '"₹"#,##0' }] } as unknown as typeof wb0;
    const out = swapCurrency(wb, 'USD');
    expect(out.settings.currency).toBe('$');
    expect(out.settings.currencyCode).toBe('USD');
    expect(out.sheets[0].styles['1:1']).toEqual({ nf: '"$"#,##0.00', b: true });
    expect(out.sheets[0].styles['1:2'].nf).toBe('0%');
    expect(out.sheets[0].colStyles[3].nf).toBe('"$"#,##0');
    expect(out.measures[0].format).toBe('"$"#,##0');
  });
});

describe('one column in another currency', () => {
  it('reads the currency of a format', async () => {
    const { formatCurrencyCode, measureOfColumn } = await import('../currency');
    expect(formatCurrencyCode('"$"#,##0.00')).toBe('USD');
    expect(formatCurrencyCode('₹#,##0')).toBe('INR');
    expect(formatCurrencyCode('[$€-407] #,##0')).toBe('EUR');
    expect(formatCurrencyCode('#,##0.00')).toBeNull();
    expect(formatCurrencyCode('0.0%')).toBeNull();
    expect(measureOfColumn('SUM ( Orders[Sales] )', 'Orders', 'Sales')).toBe(true);
    expect(measureOfColumn('SUM(Orders[Sales]) - SUM(Orders[Profit])', 'Orders', 'Sales')).toBe(false);
    expect(measureOfColumn("SUMX('Orders', 'Orders'[Sales])", 'Orders', 'Sales')).toBe(true);
  });
});
