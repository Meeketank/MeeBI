import { describe, it, expect } from 'vitest';
import { readBusiness } from '../kit';
import { kitWorkbook } from '../kitWorkbook';
import { useStore } from '../../store/store';
import { setCells } from '../workbook';
describe('kitWorkbook', () => {
  it('has headers and formulas but no figures', () => {
    const wb = kitWorkbook(readBusiness('I run a bakery in Pune'));
    expect(wb.sheets.map(s => s.name)).toEqual(['Sales', 'Summary']);
    expect(wb.sheets[0]!.rows).toHaveLength(1);
    expect(wb.sheets[1]!.rows.flat().filter(v => typeof v === 'number')).toHaveLength(0);
    expect(String(wb.sheets[1]!.rows[1]![1])).toMatch(/^=COUNTIF/);
  });
  it('Summary adds up what is typed on Sales', () => {
    const k = readBusiness('I run a bakery in Pune'); let wb = kitWorkbook(k);
    const sales = setCells(wb.sheets[0]!, [
      { r: 1, c: 2, v: 'Cakes' }, { r: 1, c: 3, v: 2 }, { r: 1, c: 4, v: 900 },
      { r: 2, c: 2, v: 'Cakes' }, { r: 2, c: 3, v: 1 }, { r: 2, c: 4, v: 450 },
      { r: 3, c: 2, v: 'Breads' }, { r: 3, c: 3, v: 4 }, { r: 3, c: 4, v: 200 },
    ]);
    wb = { ...wb, sheets: [sales, wb.sheets[1]!] };
    useStore.getState().openWorkbook(wb);
    const st = useStore.getState(), sum = st.wb.sheets[1]!, v = (r: number, c: number) => st.engine.getValue(sum.id, r, c);
    expect([v(1, 1), v(1, 2), v(1, 3)]).toEqual([2, 3, 1350]);
    expect([v(2, 1), v(2, 3)]).toEqual([1, 200]);
    expect([v(k.items.length + 1, 1), v(k.items.length + 1, 3)]).toEqual([3, 1550]);
  });
});
