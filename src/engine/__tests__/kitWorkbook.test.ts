import { describe, it, expect } from 'vitest';
import { readBusiness } from '../kit';
import { kitWorkbook } from '../kitWorkbook';
describe('kitWorkbook', () => {
  it('has headers and formulas but no figures', () => {
    const wb = kitWorkbook(readBusiness('I run a bakery in Pune'));
    expect(wb.sheets.map(s => s.name)).toEqual(['Sales', 'Summary']);
    expect(wb.sheets[0]!.rows).toHaveLength(1);
    expect(wb.sheets[1]!.rows.flat().filter(v => typeof v === 'number')).toHaveLength(0);
    expect(String(wb.sheets[1]!.rows[1]![1])).toMatch(/^=COUNTIF/);
  });
});
