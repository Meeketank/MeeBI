import { it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook, setCells } from '../workbook';
import type { Raw } from '../types';

it('handles 50k formula rows quickly', () => {
  const rows: Raw[][] = [];
  for (let i = 0; i < 50_000; i++) rows.push([i, i * 2, `=A${i + 1}*B${i + 1}`]);
  rows.push([null, null, '=SUM(C1:C50000)']);
  let wb = createWorkbook();
  wb.sheets[0] = { ...wb.sheets[0], rows };
  let t = performance.now();
  const eng = new CalcEngine(wb);
  const full = performance.now() - t;
  const sid = wb.sheets[0].id;
  expect(eng.getValue(sid, 50_000, 2)).toBeGreaterThan(0);
  wb = { ...wb, sheets: [setCells(wb.sheets[0], [{ r: 10, c: 0, v: 1000 }])] };
  t = performance.now();
  eng.update(wb);
  const inc = performance.now() - t;
  console.log(`full ${full.toFixed(0)}ms, incremental ${inc.toFixed(1)}ms`);
  expect(eng.getValue(sid, 10, 2)).toBe(20000);
  expect(full).toBeLessThan(3000);
  expect(inc).toBeLessThan(300);
});
