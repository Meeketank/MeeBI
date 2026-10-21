import { describe, it, expect } from 'vitest';
import { formatCompactNumber } from '../format';
import { createSheet } from '../workbook';
import { fitColumnWidths } from '../../ui/grid/autofit';

describe('formatCompactNumber', () => {
  it('keeps small unformatted numbers short enough for a phone card', () => {
    expect(formatCompactNumber(39.1054421768, 'auto')).toBe('39.11');
    expect(formatCompactNumber(0.195238095, 'auto')).toBe('0.1952');
    expect(formatCompactNumber(42, 'auto')).toBe('42');
  });

  it('formats billions with currency and decimals', () => {
    expect(formatCompactNumber(133606673066.41, 'auto', '$#,##0.00')).toBe('$133.61 Bln');
    expect(formatCompactNumber(94197549336.80, 'auto', '$#,##0.00')).toBe('$94.2 Bln');
    expect(formatCompactNumber(643230000000, 'auto')).toBe('643.23 Bln');
    expect(formatCompactNumber(6880000000, 'auto')).toBe('6.88 Bln');
  });

  it('formats millions and thousands cleanly', () => {
    expect(formatCompactNumber(3400000, 'auto')).toBe('3.4 Mln');
    expect(formatCompactNumber(125000000, 'auto', '$#,##0')).toBe('$125 Mln');
    expect(formatCompactNumber(10500, 'auto')).toBe('10.5 K');
    expect(formatCompactNumber(913819038193, 'auto')).toBe('913.82 Bln');
  });

  it('supports expanded full value when displayUnits is none', () => {
    expect(formatCompactNumber(133606673066.41, 'none', '$#,##0.00')).toBe('$133,606,673,066.41');
    expect(formatCompactNumber(913819038193, 'none', '#,##0')).toBe('913,819,038,193');
  });

  it('supports specific display unit overrides', () => {
    expect(formatCompactNumber(5000000, 'thousands', '$#,##0')).toBe('$5,000 K');
    expect(formatCompactNumber(5000000, 'millions', '$#,##0')).toBe('$5 Mln');
    expect(formatCompactNumber(5000000000, 'billions', '$#,##0')).toBe('$5 Bln');
  });
});

describe('AutoFit column width with full line measurements', () => {
  it('sizes column to fit the longest line in the entire column without collapsing to single words', () => {
    const sheet = createSheet('Test', [
      ['Title', 'Notes'],
      ['Short', 'Small'],
      ['Longer Company Name For Global Expansion', 'Brief'],
    ]);
    const val = (r: number, c: number) => sheet.rows[r]?.[c] ?? null;
    const widths = fitColumnWidths(sheet, [0, 1], val);
    // Column 0 has "Longer Company Name For Global Expansion" which must be measured wide enough
    expect(widths[0]).toBeGreaterThan(200);
  });
});
