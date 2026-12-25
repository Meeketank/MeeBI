import type { Kit } from './kit';
import type { Raw, Workbook } from './types';
import { createSheet, createWorkbook, setStyles } from './workbook';

const LAST = 2000;
/** A blank sales book for a business: headers and formulas only, no made-up figures. Fill the Sales sheet and Summary updates. */
export function kitWorkbook(k: Kit): Workbook {
  const wb = createWorkbook(`${k.name} sales`);
  const head = ['Date', 'Customer', 'Item', 'Quantity', 'Amount', 'Paid by', 'Source'];
  const sales = createSheet('Sales', [head]);
  const rows: Raw[][] = [['Item', 'Entries', 'Quantity', 'Amount']];
  k.items.forEach((it, i) => { const r = i + 2; rows.push([it, `=COUNTIF(Sales!$C$2:$C$${LAST},A${r})`, `=SUMIF(Sales!$C$2:$C$${LAST},A${r},Sales!$D$2:$D$${LAST})`, `=SUMIF(Sales!$C$2:$C$${LAST},A${r},Sales!$E$2:$E$${LAST})`]); });
  const t = k.items.length + 2;
  rows.push(['Total', `=SUM(B2:B${t - 1})`, `=SUM(C2:C${t - 1})`, `=SUM(D2:D${t - 1})`]);
  const summary = createSheet('Summary', rows);
  const style = (s: typeof sales, c2: number) => setStyles(s, { r1: 0, c1: 0, r2: 0, c2 }, () => ({ b: true, fc: '#ffffff', bg: k.palette.primary }));
  let a = style(sales, head.length - 1), b = style(summary, 3);
  b = setStyles(b, { r1: t - 1, c1: 0, r2: t - 1, c2: 3 }, () => ({ b: true, bg: k.palette.soft }));
  a = { ...a, colWidths: { 0: 96, 1: 160, 2: 160, 5: 110, 6: 110 } };
  return { ...wb, sheets: [a, b] };
}
