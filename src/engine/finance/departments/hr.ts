// Department add-on. HR and people: headcount and attrition, and the payroll register.
// Loaded only once the add-on is installed; it registers its sheets with the add-on registry.

import type { Sheet } from '../../types';
import { newId } from '../../address';
import { Builder, A, pick, TITLE, NOTE, TOTAL, NUM, NUM2, PCT } from '../builder';
import { range, head, results } from './shared';
import type { HeadcountOptions, PayrollOptions } from './shared';
import { registerBuilders } from '../addonRegistry';

// ── HR: headcount and attrition ─────────────────────────────────────────

export function headcountTemplate(o: HeadcountOptions = {}, name = 'Headcount & Attrition'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Headcount and attrition', TITLE);
  b.put(1, 0, 'Fill in the blue cells month by month. Attrition is leavers over average headcount; the annual figure scales the months filled in so far to a year.', NOTE);
  b.put(3, 0, 'Opening headcount'); b.input(3, 1, pick(o.opening, 240, o), '0');
  b.put(4, 0, 'First month'); b.input(4, 1, pick(o.start, 46113, o), 'mmm yyyy');
  b.put(5, 0, 'Average annual salary (for the cost of attrition)'); b.input(5, 1, pick(undefined, 900000, o), NUM);
  b.put(6, 0, 'Cost to replace a leaver, % of salary'); b.input(6, 1, pick(undefined, 0.3, o), PCT);
  const [OPEN, START, SAL, REPL] = [3, 4, 5, 6].map(r => A(r, 1, true));
  const H = 8, first = 9, last = first + 11;
  head(b, H, ['Month', 'Opening', 'Hires', 'Voluntary leavers', 'Involuntary leavers', 'Transfers in less out', 'Closing', 'Average', 'Attrition %', 'Voluntary attrition %', 'Hire rate %', 'Has data']);
  const ex = [[6, 3, 1, 0], [4, 2, 0, 1], [8, 4, 1, 0], [5, 5, 2, 0], [3, 2, 0, -1], [7, 3, 1, 0], [6, 4, 0, 0], [5, 6, 1, 0], [4, 2, 0, 0], [9, 3, 1, 2], [3, 4, 0, 0], [2, 3, 1, 0]];
  for (let r = first; r <= last; r++) {
    const i = r - first;
    b.put(r, 0, `=IF(${START}="","",EDATE(${START},${i}))`, { nf: 'mmm yyyy', ha: 'left' });
    b.put(r, 1, i === 0 ? `=IF(${OPEN}="","",${OPEN})` : `=${A(r - 1, 6)}`, { nf: '0' });
    for (let c = 2; c <= 5; c++) b.input(r, c, o.example ? ex[i][c - 2] : null, '0');
    const [op, hi, vo, inv, tr, cl, av] = [1, 2, 3, 4, 5, 6, 7].map(c => A(r, c));
    b.put(r, 6, `=IF(${op}="","",${op}+N(${hi})-N(${vo})-N(${inv})+N(${tr}))`, { nf: '0', b: true });
    b.put(r, 7, `=IF(${cl}="","",(${op}+${cl})/2)`, { nf: '0.0' });
    b.put(r, 8, `=IF(OR(${av}="",${A(r, 11)}=0),"",(N(${vo})+N(${inv}))/${av})`, { nf: '0.00%' });
    b.put(r, 9, `=IF(OR(${av}="",${A(r, 11)}=0),"",N(${vo})/${av})`, { nf: '0.00%' });
    b.put(r, 10, `=IF(OR(${av}="",${A(r, 11)}=0),"",N(${hi})/${av})`, { nf: '0.00%' });
    b.put(r, 11, `=IF(COUNT(${hi}:${tr})>0,1,0)`, { nf: '0', ...NOTE });
  }
  const rng = range(first, last), S = last + 2;
  b.section(S, 'Year so far', 2);
  const months = `SUM(${rng(11)})`;
  results(b, S + 1, [
    ['Months with data', `=${months}`, '0'],
    ['Hires', `=SUM(${rng(2)})`, '0'],
    ['Leavers', `=SUM(${rng(3)})+SUM(${rng(4)})`, '0'],
    ['Voluntary leavers', `=SUM(${rng(3)})`, '0'],
    ['Closing headcount', `=IF(${months}=0,"",INDEX(${rng(6)},${months}))`, '0', { b: true }],
    ['Average headcount', `=IF(${months}=0,"",SUMIFS(${rng(7)},${rng(11)},1)/${months})`, '0.0'],
    ['Attrition so far', `=IF(B${S + 7}="","",B${S + 4}/B${S + 7})`, PCT],
    ['Annualised attrition', `=IF(B${S + 8}="","",B${S + 8}*12/${months})`, PCT, { b: true }],
    ['Annualised voluntary attrition', `=IF(B${S + 7}="","",B${S + 5}/B${S + 7}*12/${months})`, PCT],
    ['Retention (1 less annualised attrition)', `=IF(B${S + 9}="","",1-B${S + 9})`, PCT],
    ['Headcount growth', `=IF(OR(B${S + 6}="",N(${OPEN})=0),"",B${S + 6}/${OPEN}-1)`, PCT],
    ['Estimated cost of attrition', `=IF(OR(${SAL}="",${REPL}=""),"",B${S + 4}*${SAL}*${REPL})`, NUM, TOTAL],
  ]);
  b.put(S + 14, 0, 'For attrition by department, put a Department column in your people list and use Insert > PivotTable.', NOTE);
  return b.sheet(name, { 0: 330, 1: 90, 2: 80, 3: 100, 4: 100, 5: 100, 6: 80, 7: 80, 8: 90, 9: 100, 10: 90, 11: 70 });
}

// ── HR: payroll register ────────────────────────────────────────────────

const DEPTS = ['Sales', 'Marketing', 'Finance', 'HR', 'Operations', 'Engineering', 'Customer support', 'Administration'];

export function payrollTemplate(o: PayrollOptions = {}, name = 'Payroll Register'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Payroll register', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Rates apply to every employee; income tax is typed per person because it depends on local rules.', NOTE);
  const ins: [string, string | number | null, string][] = [
    ['Pay period', o.example ? 'October 2026' : null, ''],
    ['Employee pension / provident fund, % of basic', pick(undefined, 0.12, o), '0.00%'],
    ['Employer pension / provident fund, % of basic', pick(undefined, 0.12, o), '0.00%'],
    ['Employer social security and insurance, % of gross', pick(undefined, 0.0325, o), '0.00%'],
    ['Overtime pay factor', 1.5, '0.00'],
  ];
  ins.forEach(([l, v, nf], i) => { b.put(3 + i, 0, l); b.input(3 + i, 1, v, nf); });
  const [EEP, ERP, ERS, OTF] = [4, 5, 6, 7].map(r => A(r, 1, true));
  const H = 10, first = 11, rows = 40, last = first + rows - 1;
  head(b, H, ['Employee ID', 'Name', 'Department', 'Basic pay', 'Allowances', 'Overtime hours', 'Hourly rate', 'Overtime pay', 'Bonus', 'Gross pay', 'Pension / PF', 'Income tax withheld', 'Other deductions', 'Total deductions', 'Net pay', 'Employer contributions', 'Total employer cost'], [0, 1, 2]);
  const ex: [string, string, string, number, number, number, number, number, number, number][] = [
    ['E001', 'Asha Rao', 'Sales', 60000, 24000, 6, 400, 5000, 9000, 500],
    ['E002', 'Vikram Shah', 'Engineering', 90000, 36000, 0, 0, 0, 16000, 500],
    ['E003', 'Meera Iyer', 'Finance', 70000, 28000, 4, 450, 0, 11000, 500],
    ['E004', 'Rohan Das', 'Operations', 45000, 18000, 12, 300, 2000, 4500, 200],
  ];
  for (let r = first; r <= last; r++) {
    const e = o.example ? ex[r - first] : undefined;
    b.input(r, 0, e?.[0] ?? null); b.input(r, 1, e?.[1] ?? null); b.input(r, 2, e?.[2] ?? null);
    b.input(r, 3, e?.[3] ?? null, NUM); b.input(r, 4, e?.[4] ?? null, NUM); b.input(r, 5, e?.[5] ?? null, '0.0'); b.input(r, 6, e?.[6] ?? null, NUM2);
    b.input(r, 8, e?.[7] ?? null, NUM); b.input(r, 11, e?.[8] ?? null, NUM); b.input(r, 12, e?.[9] ?? null, NUM);
    const [basic, allow, hrs, rate, ot, bonus, gross, pf, tax, other, ded] = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13].map(c => A(r, c));
    const has = `COUNT(${basic},${allow},${hrs},${bonus})=0`;
    b.put(r, 7, `=N(${hrs})*N(${rate})*N(${OTF})`, { nf: NUM });
    b.put(r, 9, `=IF(${has},"",N(${basic})+N(${allow})+${ot}+N(${bonus}))`, { nf: NUM, b: true });
    b.put(r, 10, `=IF(${gross}="","",ROUND(N(${basic})*N(${EEP}),0))`, { nf: NUM });
    b.put(r, 13, `=IF(${gross}="","",${pf}+N(${tax})+N(${other}))`, { nf: NUM });
    b.put(r, 14, `=IF(${gross}="","",${gross}-${ded})`, { nf: NUM, b: true });
    b.put(r, 15, `=IF(${gross}="","",ROUND(N(${basic})*N(${ERP})+${gross}*N(${ERS}),0))`, { nf: NUM });
    b.put(r, 16, `=IF(${gross}="","",${gross}+${A(r, 15)})`, { nf: NUM });
  }
  b.validations.push({ id: newId('dv'), range: { r1: first, c1: 2, r2: last, c2: 2 }, rule: { kind: 'list', source: DEPTS.join(',') }, allowBlank: true, strict: false, errorStyle: 'information', inputMessage: 'Pick a department or type your own' });
  const rng = range(first, last), tot = last + 1;
  b.put(tot, 0, 'Total');
  b.put(tot, 1, `=COUNTA(${rng(1)})&" employees"`);
  for (const c of [3, 4, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16]) b.put(tot, c, `=SUM(${rng(c)})`, { nf: NUM });
  b.styleRow(tot, 0, 16, TOTAL);
  const S = tot + 2;
  b.section(S, 'Cost by department', 5);
  head(b, S + 1, ['Department', 'Employees', 'Gross pay', 'Net pay', 'Employer cost', '% of total cost']);
  [...DEPTS, 'Other or not set'].forEach((d, i) => {
    const r = S + 2 + i, key = A(r, 0), other = i === DEPTS.length;
    b.put(r, 0, d);
    const sumOf = (c: number) => `=SUMIFS(${rng(c)},${rng(2)},${key})`;
    b.put(r, 1, other ? `=COUNTA(${rng(1)})-SUM(${A(S + 2, 1)}:${A(r - 1, 1)})` : `=COUNTIFS(${rng(2)},${key},${rng(1)},"<>")`, { nf: '0' });
    b.put(r, 2, other ? `=${A(tot, 9, true)}-SUM(${A(S + 2, 2)}:${A(r - 1, 2)})` : sumOf(9), { nf: NUM });
    b.put(r, 3, other ? `=${A(tot, 14, true)}-SUM(${A(S + 2, 3)}:${A(r - 1, 3)})` : sumOf(14), { nf: NUM });
    b.put(r, 4, other ? `=${A(tot, 16, true)}-SUM(${A(S + 2, 4)}:${A(r - 1, 4)})` : sumOf(16), { nf: NUM });
    b.put(r, 5, `=${A(r, 4)}/${A(tot, 16, true)}`, { nf: PCT });
  });
  return b.sheet(name, { 0: 330, 1: 150, 2: 130, 3: 100, 4: 100, 5: 80, 6: 90, 7: 100, 8: 90, 9: 110, 10: 100, 11: 110, 12: 100, 13: 110, 14: 110, 15: 110, 16: 120 });
}

registerBuilders({ headcount: headcountTemplate, payroll: payrollTemplate } as never);
