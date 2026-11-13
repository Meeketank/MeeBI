// Treasury and month-end tools for finance teams, built as live-formula sheets
// in the same style as the models in templates.ts:
//
//   cashFlow13        13-week cash flow forecast with a minimum-cash buffer and funding need
//   bankReconciliation bank statement against the cash book, matched by amount, with
//                     deposits in transit, uncleared payments and bank-only items
//   payablesAgeing    supplier bills aged into buckets, with what falls due in the next 7 and 30 days
//   leaseSchedule     IFRS 16 / ASC 842 lease: liability, right-of-use asset, interest and depreciation
//   monthEndClose     month-end close checklist with owners, working-day deadlines and progress
//
// Inputs start blank; `example: true` fills a worked example for tests and demos.

import type { CellStyle, Sheet } from '../types';
import { newId } from '../address';
import { registerBuilders } from './addonRegistry';
import { Builder, A, pick, TITLE, NOTE, SECTION, HEAD, TOTAL, SUBTOTAL, NUM, NUM2, PCT, DATE } from './builder';

interface Example { example?: boolean }
export interface CashFlow13Options extends Example { opening?: number; buffer?: number; start?: number }
export type BankReconciliationOptions = Example;
export interface PayablesAgeingOptions extends Example { asOf?: number }
export interface LeaseOptions extends Example { payment?: number; termMonths?: number; rate?: number; start?: number }
export interface MonthEndCloseOptions extends Example { monthEnd?: number }

const BAD: CellStyle = { fc: '#b91c1c', b: true };
const GOOD: CellStyle = { fc: '#15803d', b: true };

// ── 13-week cash flow ───────────────────────────────────────────────────

export function cashFlow13Template(o: CashFlow13Options = {}, name = '13-Week Cash Flow'): Sheet {
  const b = new Builder();
  b.put(0, 0, '13-week cash flow forecast', TITLE);
  b.put(1, 0, 'Fill in the blue cells: expected receipts and payments for each week. Closing cash, the buffer check and the funding need work themselves out.', NOTE);
  const ins: [string, number | null, string][] = [
    ['First week starting', pick(o.start, 46328, o), DATE],   // 02-11-2026
    ['Opening cash balance', pick(o.opening, 250000, o), NUM],
    ['Minimum cash buffer', pick(o.buffer, 100000, o), NUM],
    ['Undrawn credit line', pick(undefined, 150000, o), NUM],
  ];
  ins.forEach(([l, v, nf], i) => { b.put(3 + i, 0, l); b.input(3 + i, 1, v, nf); });
  const [START, OPEN, BUF, LINE] = [3, 4, 5, 6].map(r => A(r, 1, true));
  const W = 13, TOT = W + 1;
  const H = 8;
  b.put(H, 0, 'Week', HEAD);
  for (let w = 1; w <= W; w++) b.put(H, w, w, { ...HEAD, nf: '"Week "0' });
  b.put(H, TOT, 'Total', HEAD);
  b.put(H + 1, 0, 'Week starting', NOTE);
  for (let w = 1; w <= W; w++) b.put(H + 1, w, w === 1 ? `=IF(${START}="","",${START})` : `=IF(${A(H + 1, w - 1)}="","",${A(H + 1, w - 1)}+7)`, { nf: DATE, ...NOTE });
  const receipts = ['Customer collections', 'Cash sales', 'Other income and refunds', 'Asset sales', 'Loans and equity raised'];
  const payments = ['Suppliers and inventory', 'Payroll and benefits', 'Rent and utilities', 'Marketing', 'Taxes (GST, VAT, payroll, income)', 'Loan repayments and interest', 'Capital expenditure', 'Other payments'];
  // worked example: one row of weekly amounts per line
  const exR = [[60, 55, 70, 65, 50, 80, 75, 60, 55, 70, 65, 85, 90], [10, 8, 12, 10, 9, 11, 10, 12, 9, 10, 11, 13, 12], [0, 2, 0, 0, 0, 3, 0, 0, 0, 2, 0, 0, 0], [0, 0, 0, 0, 0, 0, 0, 25, 0, 0, 0, 0, 0], [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]];
  const exP = [[30, 45, 35, 40, 30, 50, 40, 35, 45, 30, 40, 50, 45], [0, 0, 0, 95, 0, 0, 0, 95, 0, 0, 0, 0, 95], [0, 0, 0, 18, 0, 0, 0, 18, 0, 0, 0, 0, 18], [5, 5, 8, 5, 5, 10, 5, 5, 5, 8, 5, 5, 5], [0, 0, 22, 0, 0, 0, 0, 0, 22, 0, 0, 0, 0], [0, 0, 0, 12, 0, 0, 0, 12, 0, 0, 0, 0, 12], [0, 0, 0, 0, 40, 0, 0, 0, 0, 0, 0, 0, 0], [2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2]];
  const lines = (r0: number, labels: string[], ex: number[][]) => {
    labels.forEach((l, i) => {
      const r = r0 + i;
      b.put(r, 0, l);
      for (let w = 1; w <= W; w++) b.input(r, w, o.example ? ex[i][w - 1] * 1000 : null, NUM);
      b.put(r, TOT, `=SUM(${A(r, 1)}:${A(r, W)})`, { nf: NUM, b: true });
    });
    return r0 + labels.length;
  };
  b.section(H + 2, 'Cash receipts', TOT);
  const rTot = lines(H + 3, receipts, exR);
  b.put(rTot, 0, 'Total receipts');
  for (let w = 1; w <= TOT; w++) b.put(rTot, w, `=SUM(${A(H + 3, w)}:${A(rTot - 1, w)})`, { nf: NUM });
  b.styleRow(rTot, 0, TOT, SUBTOTAL);
  b.section(rTot + 2, 'Cash payments', TOT);
  const pTot = lines(rTot + 3, payments, exP);
  b.put(pTot, 0, 'Total payments');
  for (let w = 1; w <= TOT; w++) b.put(pTot, w, `=SUM(${A(rTot + 3, w)}:${A(pTot - 1, w)})`, { nf: NUM });
  b.styleRow(pTot, 0, TOT, SUBTOTAL);
  const P = pTot + 2;
  b.section(P, 'Cash position', TOT);
  const NET = P + 1, OP = P + 2, CL = P + 3, HEADROOM = P + 4, FUND = P + 5, LIQ = P + 6, STATUS = P + 7;
  ['Net cash flow', 'Opening cash', 'Closing cash', 'Headroom over the buffer', 'Funding needed to keep the buffer', 'Liquidity (cash plus undrawn credit line)', 'Status'].forEach((l, i) => b.put(P + 1 + i, 0, l));
  for (let w = 1; w <= W; w++) {
    b.put(NET, w, `=${A(rTot, w)}-${A(pTot, w)}`, { nf: NUM });
    b.put(OP, w, w === 1 ? `=IF(${OPEN}="","",${OPEN})` : `=${A(CL, w - 1)}`, { nf: NUM });
    b.put(CL, w, `=IF(${A(OP, w)}="","",${A(OP, w)}+${A(NET, w)})`, { nf: NUM, ...TOTAL });
    b.put(HEADROOM, w, `=IF(${A(CL, w)}="","",${A(CL, w)}-N(${BUF}))`, { nf: NUM });
    b.put(FUND, w, `=IF(${A(CL, w)}="","",MAX(0,-${A(HEADROOM, w)}))`, { nf: NUM });
    b.put(LIQ, w, `=IF(${A(CL, w)}="","",${A(CL, w)}+N(${LINE}))`, { nf: NUM });
    b.put(STATUS, w, `=IF(${A(CL, w)}="","",IF(${A(CL, w)}<0,"Overdrawn",IF(${A(CL, w)}<N(${BUF}),"Below buffer","OK")))`, { ha: 'right' });
  }
  b.put(NET, TOT, `=SUM(${A(NET, 1)}:${A(NET, W)})`, { nf: NUM, b: true });
  const S = STATUS + 2, cl = `${A(CL, 1, true)}:${A(CL, W, true)}`, st = `${A(STATUS, 1, true)}:${A(STATUS, W, true)}`;
  b.section(S, 'Summary', 2);
  const res: [string, string, string, CellStyle?][] = [
    ['Lowest closing cash', `=IF(${OPEN}="","",MIN(${cl}))`, NUM, { b: true }],
    ['Week of the lowest cash', `=IF(${OPEN}="","",MATCH(MIN(${cl}),${cl},0))`, '"Week "0'],
    ['Weeks below the buffer', `=IF(${OPEN}="","",COUNTIF(${st},"Below buffer")+COUNTIF(${st},"Overdrawn"))`, '0'],
    ['Largest funding need', `=IF(${OPEN}="","",MAX(${A(FUND, 1, true)}:${A(FUND, W, true)}))`, NUM],
    ['Covered by the credit line?', `=IF(${OPEN}="","",IF(B${S + 5}<=N(${LINE}),"Yes","No: arrange more funding"))`, NUM, { ha: 'right' }],
    ['Closing cash after 13 weeks', `=${A(CL, W)}`, NUM, TOTAL],
  ];
  res.forEach(([l, f, nf, sty], i) => { b.put(S + 1 + i, 0, l); b.put(S + 1 + i, 1, f, { nf, ...(sty ?? {}) }); });
  b.put(S + 8, 0, 'Roll it forward each week: replace the forecast for the week just gone with actuals, and add a new week at the end.', NOTE);
  return b.sheet(name, { 0: 290, ...Object.fromEntries(Array.from({ length: TOT }, (_, i) => [i + 1, 92])) });
}

// ── bank reconciliation ─────────────────────────────────────────────────

export function bankReconciliationTemplate(o: BankReconciliationOptions = {}, name = 'Bank Reconciliation'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Bank reconciliation', TITLE);
  b.put(1, 0, 'Paste the cash book on the left and the bank statement on the right (receipts plus, payments minus). Items are matched by amount, one for one.', NOTE);
  b.put(3, 0, 'Statement date'); b.input(3, 1, pick(undefined, 46326, o), DATE);
  b.put(4, 0, 'Closing balance per bank statement'); b.input(4, 1, pick(undefined, 182400, o), NUM2);
  b.put(5, 0, 'Closing balance per books (cash book)'); b.input(5, 1, pick(undefined, 184500, o), NUM2);
  const [BANK, BOOKS] = ['$B$5', '$B$6'];
  const L = 24, first = L + 1, rows = 60, last = first + rows - 1;
  const BK = 0, BN = 6;   // books in A:E, bank in G:K
  const bookAmt = `${A(first, BK + 3, true)}:${A(last, BK + 3, true)}`, bookSt = `${A(first, BK + 4, true)}:${A(last, BK + 4, true)}`;
  const bankAmt = `${A(first, BN + 3, true)}:${A(last, BN + 3, true)}`, bankSt = `${A(first, BN + 4, true)}:${A(last, BN + 4, true)}`;
  b.section(7, 'Reconciliation', 2);
  const rec: [string, string, CellStyle?][] = [
    ['Balance per bank statement', `=N(${BANK})`],
    ['Add: deposits in transit (in the books, not yet on the statement)', `=SUMIFS(${bookAmt},${bookSt},"Not on statement",${bookAmt},">0")`],
    ['Less: payments not yet cleared (in the books, not yet on the statement)', `=-SUMIFS(${bookAmt},${bookSt},"Not on statement",${bookAmt},"<0")`],
    ['Adjusted bank balance', '=B9+B10-B11', SUBTOTAL],
    ['', ''],
    ['Balance per books', `=N(${BOOKS})`],
    ['Add: bank credits not in the books (interest, direct receipts)', `=SUMIFS(${bankAmt},${bankSt},"Not in books",${bankAmt},">0")`],
    ['Less: bank debits not in the books (charges, direct debits, returned cheques)', `=-SUMIFS(${bankAmt},${bankSt},"Not in books",${bankAmt},"<0")`],
    ['Adjusted book balance', '=B14+B15-B16', SUBTOTAL],
    ['', ''],
    ['Difference (should be zero)', '=ROUND(B12-B17,2)', TOTAL],
    ['Status', `=IF(OR(${BANK}="",${BOOKS}=""),"",IF(B19=0,"Reconciled","Not reconciled: check the unmatched items and amounts"))`],
    ['Bank items to record in the books', `=COUNTIF(${bankSt},"Not in books")`],
    ['Book items waiting to clear', `=COUNTIF(${bookSt},"Not on statement")`],
  ];
  rec.forEach(([l, f, sty], i) => { if (!l) return; b.put(8 + i, 0, l); b.put(8 + i, 1, f, { nf: /items/.test(l) ? '0' : NUM2, ...(l === 'Status' ? { ha: 'right', b: true } : {}), ...(sty ?? {}) }); });
  b.section(L - 1, 'Cash book (books)', BK + 4);
  b.put(L - 1, BN, 'Bank statement'); b.styleRow(L - 1, BN, BN + 4, SECTION);
  for (const [c0, what] of [[BK, 'On statement?'], [BN, 'In books?']] as const) {
    ['Date', 'Reference', 'Description', 'Amount', what].forEach((h, i) => b.put(L, c0 + i, h, { ...HEAD, ha: i === 3 ? 'right' : 'left' }));
  }
  // [date, ref, description, amount]
  const exBooks: [number, string, string, number][] = [
    [46300, 'R-501', 'Receipt: Sharma Traders', 45000], [46305, 'CHQ-1201', 'Supplier: Patel Industries', -18500], [46310, 'R-502', 'Receipt: Mehta and Sons', 22000],
    [46318, 'CHQ-1202', 'Rent for October', -30000], [46324, 'R-503', 'Receipt: Rao Electronics', 15000], [46325, 'CHQ-1203', 'Supplier: Gupta Logistics', -12400],
  ];
  const exBank: [number, string, string, number][] = [
    [46301, 'NEFT', 'Sharma Traders', 45000], [46307, '1201', 'Cheque 1201', -18500], [46311, 'NEFT', 'Mehta and Sons', 22000],
    [46320, '1202', 'Cheque 1202', -30000], [46322, 'INT', 'Interest credited', 850], [46326, 'CHG', 'Bank charges', -350],
  ];
  for (let r = first; r <= last; r++) {
    for (const [c0, ex] of [[BK, exBooks], [BN, exBank]] as const) {
      const e = o.example ? ex[r - first] : undefined;
      b.input(r, c0, e ? e[0] : null, DATE); b.input(r, c0 + 1, e ? e[1] : null); b.input(r, c0 + 2, e ? e[2] : null); b.input(r, c0 + 3, e ? e[3] : null, NUM2);
    }
    // the n-th appearance of an amount on one side is matched if the other side has it at least n times
    const amtB = A(r, BK + 3), amtN = A(r, BN + 3);
    b.put(r, BK + 4, `=IF(${amtB}="","",IF(COUNTIF(${A(first, BK + 3, true)}:${amtB},${amtB})<=COUNTIF(${bankAmt},${amtB}),"Matched","Not on statement"))`);
    b.put(r, BN + 4, `=IF(${amtN}="","",IF(COUNTIF(${A(first, BN + 3, true)}:${amtN},${amtN})<=COUNTIF(${bookAmt},${amtN}),"Matched","Not in books"))`);
  }
  const tot = last + 1;
  b.put(tot, 0, 'Total'); b.put(tot, BK + 3, `=SUM(${bookAmt})`, { nf: NUM2 }); b.put(tot, BN, 'Total'); b.put(tot, BN + 3, `=SUM(${bankAmt})`, { nf: NUM2 });
  b.styleRow(tot, BK, BK + 4, TOTAL); b.styleRow(tot, BN, BN + 4, TOTAL);
  b.put(tot + 2, 0, 'After the review, post the bank-only items (interest, charges, direct debits) in the books; deposits in transit and uncleared payments clear on next month\'s statement.', NOTE);
  return b.sheet(name, { 0: 400, 1: 120, 2: 200, 3: 120, 4: 130, 5: 24, 6: 110, 7: 110, 8: 200, 9: 120, 10: 120 });
}

// ── payables ageing ─────────────────────────────────────────────────────

const BUCKETS = ['Not due', '0-30', '31-60', '61-90', '90+'];

export function payablesAgeingTemplate(o: PayablesAgeingOptions = {}, name = 'Payables Ageing'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Payables ageing and payment plan', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Bills are aged by days past the due date as of the date in B4, and the plan shows what falls due soon.', NOTE);
  b.put(3, 0, 'Ageing as of', { b: true }); b.input(3, 1, pick(o.asOf, 46295, o), DATE);
  const ASOF = A(3, 1, true);
  const H = 5, first = 6, rows = 40, last = first + rows - 1;
  ['Supplier', 'Bill no', 'Bill date', 'Due date', 'Bill amount', 'Paid', 'Outstanding', 'Days overdue', 'Bucket', 'Days until due'].forEach((h, c) => b.put(H, c, h, { ...HEAD, ha: c < 2 || c === 8 ? 'left' : 'right' }));
  const ex: [string, string, number, number, number, number][] = [
    ['Patel Industries', 'B-201', 46280, 46295 + 5, 90000, 0],
    ['Gupta Logistics', 'B-202', 46260, 46295 + 20, 42000, 0],
    ['Sharma Traders', 'B-203', 46230, 46295 - 12, 65000, 15000],
    ['Iyer Foods', 'B-204', 46190, 46295 - 50, 28000, 0],
    ['Rao Electronics', 'B-205', 46120, 46295 - 100, 18000, 8000],
  ];
  for (let r = first; r <= last; r++) {
    const e = o.example ? ex[r - first] : undefined;
    b.input(r, 0, e ? e[0] : null); b.input(r, 1, e ? e[1] : null);
    b.input(r, 2, e ? e[2] : null, DATE); b.input(r, 3, e ? e[3] : null, DATE);
    b.input(r, 4, e ? e[4] : null, NUM2); b.input(r, 5, e ? e[5] : null, NUM2);
    const [bill, due, amt, paid, out, days] = [A(r, 2), A(r, 3), A(r, 4), A(r, 5), A(r, 6), A(r, 7)];
    b.put(r, 6, `=IF(${amt}="","",${amt}-N(${paid}))`, { nf: NUM2 });
    b.put(r, 7, `=IF(OR(${out}="",${ASOF}="",AND(${bill}="",${due}="")),"",IF(${out}<=0,"",${ASOF}-IF(${due}<>"",${due},${bill})))`, { nf: '0' });
    b.put(r, 8, `=IF(${days}="","",IF(${days}<=0,"Not due",IF(${days}<=30,"0-30",IF(${days}<=60,"31-60",IF(${days}<=90,"61-90","90+")))))`);
    b.put(r, 9, `=IF(OR(${days}="",${due}=""),"",IF(${days}<=0,-${days},""))`, { nf: '0' });
  }
  const tot = last + 1, rng = (c: number) => `${A(first, c, true)}:${A(last, c, true)}`;
  b.put(tot, 0, 'Total');
  for (const c of [4, 5, 6]) b.put(tot, c, `=SUM(${rng(c)})`, { nf: NUM2 });
  b.styleRow(tot, 0, 9, TOTAL);
  const S = tot + 2;
  b.section(S, 'Ageing summary', 3);
  ['Bucket (days overdue)', 'Outstanding', '% of total', 'Bills'].forEach((h, c) => b.put(S + 1, c, h, { ...HEAD, ha: c ? 'right' : 'left' }));
  BUCKETS.forEach((k, i) => {
    const r = S + 2 + i;
    b.put(r, 0, k);
    b.put(r, 1, `=SUMIFS(${rng(6)},${rng(8)},${A(r, 0)})`, { nf: NUM2 });
    b.put(r, 2, `=${A(r, 1)}/${A(S + 2 + BUCKETS.length, 1, true)}`, { nf: PCT });
    b.put(r, 3, `=COUNTIF(${rng(8)},${A(r, 0)})`, { nf: '0' });
  });
  const st = S + 2 + BUCKETS.length;
  b.put(st, 0, 'Total outstanding');
  b.put(st, 1, `=SUM(${A(S + 2, 1)}:${A(st - 1, 1)})`, { nf: NUM2 }); b.put(st, 2, `=SUM(${A(S + 2, 2)}:${A(st - 1, 2)})`, { nf: PCT }); b.put(st, 3, `=SUM(${A(S + 2, 3)}:${A(st - 1, 3)})`, { nf: '0' });
  b.styleRow(st, 0, 3, TOTAL);
  const pl = st + 2;
  b.section(pl, 'Payment plan', 1);
  b.put(pl + 1, 0, 'Overdue now: pay first'); b.put(pl + 1, 1, `=${A(st, 1)}-${A(S + 2, 1)}`, { nf: NUM2, ...BAD });
  b.put(pl + 2, 0, 'Falls due in the next 7 days'); b.put(pl + 2, 1, `=SUMIFS(${rng(6)},${rng(9)},"<=7")`, { nf: NUM2 });
  b.put(pl + 3, 0, 'Falls due in 8 to 30 days'); b.put(pl + 3, 1, `=SUMIFS(${rng(6)},${rng(9)},">7",${rng(9)},"<=30")`, { nf: NUM2 });
  b.put(pl + 4, 0, 'Falls due after 30 days'); b.put(pl + 4, 1, `=SUMIFS(${rng(6)},${rng(9)},">30")`, { nf: NUM2 });
  b.put(pl + 5, 0, 'Cash needed in the next 30 days'); b.put(pl + 5, 1, `=B${pl + 2}+B${pl + 3}+B${pl + 4}`, { nf: NUM2, ...TOTAL });
  b.put(pl + 7, 0, 'Copy the cash needed into the 13-week cash flow (Finance > Treasury) as supplier payments.', NOTE);
  return b.sheet(name, { 0: 260, 1: 120, 2: 110, 3: 110, 4: 120, 5: 120, 6: 120, 7: 100, 8: 90, 9: 110 });
}

// ── lease accounting (IFRS 16 / ASC 842) ────────────────────────────────

export function leaseScheduleTemplate(o: LeaseOptions = {}, name = 'Lease Schedule'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Lease accounting schedule (IFRS 16 / ASC 842 finance lease)', TITLE);
  b.put(1, 0, 'Fill in the blue cells. The lease liability is the present value of the payments at the discount rate; the right-of-use asset is depreciated straight-line over the term.', NOTE);
  const term = pick(o.termMonths, 60, o);
  const ins: [string, string | number | null, string][] = [
    ['Commencement date', pick(o.start, 46113, o), DATE],
    ['Lease term (months)', term, '0'],
    ['Payment each period', pick(o.payment, 50000, o), NUM2],
    ['Payments per year', o.example || o.payment !== undefined ? 12 : null, '0'],
    ['Payments made in advance or arrears', o.example ? 'Advance' : null, ''],
    ['Discount rate (rate implicit in the lease, or incremental borrowing rate)', pick(o.rate, 0.09, o), '0.00%'],
    ['Initial direct costs', null, NUM2],
    ['Lease incentives received', null, NUM2],
  ];
  ins.forEach(([l, v, nf], i) => { b.put(3 + i, 0, l); b.input(3 + i, 1, v, nf); });
  b.validations.push({ id: newId('dv'), range: { r1: 7, c1: 1, r2: 7, c2: 1 }, rule: { kind: 'list', source: 'Advance,Arrears' }, allowBlank: true, strict: true, inputMessage: 'Advance: paid at the start of each period. Arrears: at the end.' });
  const [START, TERM, PMT, PPY, TIMING, RATE, IDC, INC] = [3, 4, 5, 6, 7, 8, 9, 10].map(r => A(r, 1, true));
  b.section(12, 'At commencement', 2);
  const N = '$B$14', ADV = `IF(${TIMING}="Advance",1,0)`;
  const atStart: [string, string, string, CellStyle?][] = [
    ['Number of payments', `=ROUND(${TERM}*${PPY}/12,0)`, '0'],
    ['Lease liability (present value of payments)', `=PV(${RATE}/${PPY},${N},-${PMT},0,${ADV})`, NUM2, { b: true }],
    ['Right-of-use asset', `=B15+N(${IDC})-N(${INC})`, NUM2, { b: true }],
    ['Depreciation each period', `=B16/${N}`, NUM2],
    ['Total payments over the lease', `=${PMT}*${N}`, NUM2],
    ['Total interest over the lease', `=B18-B15`, NUM2],
    ['Current portion of the liability (due within 12 months)', '=CURRENT', NUM2],
    ['Non-current portion', `=B15-B20`, NUM2],
  ];
  const H = 23, first = 24;
  const n = term !== null ? Math.max(1, Math.min(600, Math.round(term))) : 120;
  const last = first + n - 1;
  const rng = (c: number) => `${A(first, c, true)}:${A(last, c, true)}`;
  atStart.forEach(([l, f, nf, sty], i) => {
    b.put(13 + i, 0, l);
    // principal paid in the first year is the part of the liability that is current
    b.put(13 + i, 1, f === '=CURRENT' ? `=IF(B15="","",SUMIFS(${rng(5)},${rng(0)},"<="&${PPY}))` : f, { nf, ...(sty ?? {}) });
  });
  ['Period', 'Payment date', 'Opening liability', 'Payment', 'Interest', 'Principal', 'Closing liability', 'Depreciation', 'Right-of-use asset, closing', 'Expense in profit or loss'].forEach((h, c) => b.put(H, c, h, { ...HEAD, ha: c < 2 ? 'left' : 'right', wrap: true }));
  for (let r = first; r <= last; r++) {
    const p = A(r, 0), live = `${p}<=${N}`;
    b.put(r, 0, r === first ? 1 : `=${A(r - 1, 0)}+1`, { nf: '0', ha: 'left' });
    b.put(r, 1, `=IF(AND(${live},${START}<>""),EDATE(${START},(${p}-1+IF(${ADV}=1,0,1))*12/${PPY}),"")`, { nf: DATE });
    b.put(r, 2, r === first ? `=IF(${live},$B$15,0)` : `=IF(${live},${A(r - 1, 6)},0)`, { nf: NUM2 });
    b.put(r, 3, `=IF(${live},${PMT},0)`, { nf: NUM2 });
    b.put(r, 4, `=IF(${live},(${A(r, 2)}-IF(${ADV}=1,${A(r, 3)},0))*${RATE}/${PPY},0)`, { nf: NUM2 });
    b.put(r, 5, `=${A(r, 3)}-${A(r, 4)}`, { nf: NUM2 });
    b.put(r, 6, `=IF(${live},ROUND(${A(r, 2)}-${A(r, 5)},6),0)`, { nf: NUM2 });
    b.put(r, 7, `=IF(${live},$B$17,0)`, { nf: NUM2 });
    b.put(r, 8, `=IF(${live},$B$16-$B$17*${p},0)`, { nf: NUM2 });
    b.put(r, 9, `=${A(r, 4)}+${A(r, 7)}`, { nf: NUM2 });
  }
  const tot = last + 1;
  b.put(tot, 0, 'Total');
  for (const c of [3, 4, 5, 7, 9]) b.put(tot, c, `=SUM(${rng(c)})`, { nf: NUM2 });
  b.styleRow(tot, 0, 9, TOTAL);
  b.put(tot + 2, 0, 'Journal at commencement: Dr Right-of-use asset, Cr Lease liability. Each period: Dr Interest expense and Lease liability, Cr Cash; Dr Depreciation, Cr Accumulated depreciation.', NOTE);
  return b.sheet(name, { 0: 430, 1: 120, 2: 130, 3: 120, 4: 120, 5: 120, 6: 130, 7: 120, 8: 140, 9: 130 });
}

// ── month-end close checklist ───────────────────────────────────────────

const CLOSE_TASKS: [string, string, number][] = [
  ['Bank reconciliations for every account', 'Cash', 1],
  ['Record bank charges, interest and direct debits', 'Cash', 1],
  ['Sales cut-off: all invoices for the month raised', 'Revenue', 1],
  ['Revenue recognition and deferred revenue', 'Revenue', 2],
  ['Receivables review and bad debt provision', 'Receivables', 2],
  ['Supplier bills and goods received not invoiced', 'Payables', 2],
  ['Payables reconciled to supplier statements', 'Payables', 3],
  ['Accrued expenses', 'Expenses', 2],
  ['Prepaid expenses amortised', 'Expenses', 2],
  ['Payroll, payroll taxes and benefits journal', 'Payroll', 2],
  ['Inventory count and valuation', 'Inventory', 3],
  ['Fixed asset additions, disposals and depreciation', 'Fixed assets', 3],
  ['Lease schedules updated (interest and depreciation)', 'Fixed assets', 3],
  ['Foreign currency revaluation', 'Treasury', 3],
  ['Intercompany reconciliation and eliminations', 'Consolidation', 4],
  ['Indirect tax (GST / VAT / sales tax) reconciliation', 'Tax', 4],
  ['Income tax provision', 'Tax', 4],
  ['Balance sheet account reconciliations', 'Review', 4],
  ['Trial balance review', 'Review', 5],
  ['Variance (flux) analysis against budget and last month', 'Review', 5],
  ['Management reports and board pack', 'Reporting', 6],
  ['Lock the period in the accounting system', 'Reporting', 6],
];
const STATUSES = ['Not started', 'In progress', 'Done', 'Blocked'];

export function monthEndCloseTemplate(o: MonthEndCloseOptions = {}, name = 'Month-End Close'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Month-end close checklist', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Due dates count working days after the month end (Monday to Friday). Change the tasks and working days to suit your close.', NOTE);
  b.put(3, 0, 'Month end being closed'); b.input(3, 1, pick(o.monthEnd, 46326, o), DATE);   // 31-10-2026
  b.put(4, 0, 'Status as of (blank for today)'); b.input(4, 1, pick(undefined, 46330, o), DATE);
  const [ME, ASOF] = ['$B$4', 'IF($B$5="",TODAY(),$B$5)'];
  const H = 14, first = 15, spare = 6, last = first + CLOSE_TASKS.length + spare - 1;
  ['Task', 'Area', 'Owner', 'Reviewer', 'Due on working day', 'Due date', 'Status', 'Completed on', 'Days late', 'Notes'].forEach((h, c) => b.put(H, c, h, { ...HEAD, ha: c === 4 || c === 5 || c === 7 || c === 8 ? 'right' : 'left', wrap: true }));
  const exStatus = ['Done', 'Done', 'Done', 'Done', 'In progress', 'Done', 'Not started', 'Done', 'Done', 'Done', 'In progress', 'Not started', 'Not started', 'Not started', 'Blocked'];
  for (let r = first; r <= last; r++) {
    const t = CLOSE_TASKS[r - first];
    if (t) { b.put(r, 0, t[0]); b.put(r, 1, t[1]); b.put(r, 4, t[2], { nf: '0' }); }
    b.input(r, 2, null); b.input(r, 3, null);
    const s = o.example ? exStatus[r - first] ?? null : null;
    b.input(r, 6, s); b.input(r, 7, s === 'Done' ? 46327 : null, DATE);
    const [task, wd, due, status, done] = [A(r, 0), A(r, 4), A(r, 5), A(r, 6), A(r, 7)];
    b.put(r, 5, `=IF(OR(${task}="",${ME}="",${wd}=""),"",WORKDAY(${ME},${wd}))`, { nf: DATE });
    b.put(r, 8, `=IF(${due}="","",MAX(0,IF(${status}="Done",IF(${done}="",0,${done}-${due}),${ASOF}-${due})))`, { nf: '0' });
    b.input(r, 9, null);
  }
  b.validations.push({ id: newId('dv'), range: { r1: first, c1: 6, r2: last, c2: 6 }, rule: { kind: 'list', source: STATUSES.join(',') }, allowBlank: true, strict: true, inputMessage: STATUSES.join(', ') });
  const rng = (c: number) => `${A(first, c, true)}:${A(last, c, true)}`;
  b.section(6, 'Progress', 2);
  const prog: [string, string, string, CellStyle?][] = [
    ['Tasks', `=COUNTA(${rng(0)})`, '0'],
    ['Done', `=COUNTIF(${rng(6)},"Done")`, '0', GOOD],
    ['In progress', `=COUNTIF(${rng(6)},"In progress")`, '0'],
    ['Blocked', `=COUNTIF(${rng(6)},"Blocked")`, '0', BAD],
    ['Late (past due and not done)', `=COUNTIFS(${rng(8)},">0",${rng(6)},"<>Done")`, '0', BAD],
    ['Close complete', `=IF(B8=0,"",B9/B8)`, PCT, { b: true }],
  ];
  prog.forEach(([l, f, nf, sty], i) => { b.put(7 + i, 0, l); b.put(7 + i, 1, f, { nf, ...(sty ?? {}) }); });
  b.put(7, 2, `=IF(${ME}="","","Close finishes on "&TEXT(MAX(${rng(5)}),"dd-mm-yyyy"))`, NOTE);
  // progress by area
  const S = last + 2;
  b.section(S, 'Progress by area', 3);
  ['Area', 'Tasks', 'Done', '% done'].forEach((h, c) => b.put(S + 1, c, h, { ...HEAD, ha: c ? 'right' : 'left' }));
  const areas = [...new Set(CLOSE_TASKS.map(t => t[1]))];
  areas.forEach((a, i) => {
    const r = S + 2 + i;
    b.put(r, 0, a);
    b.put(r, 1, `=COUNTIF(${rng(1)},${A(r, 0)})`, { nf: '0' });
    b.put(r, 2, `=COUNTIFS(${rng(1)},${A(r, 0)},${rng(6)},"Done")`, { nf: '0' });
    b.put(r, 3, `=IF(${A(r, 1)}=0,"",${A(r, 2)}/${A(r, 1)})`, { nf: PCT });
  });
  return b.sheet(name, { 0: 400, 1: 110, 2: 120, 3: 120, 4: 90, 5: 110, 6: 110, 7: 110, 8: 80, 9: 220 });
}

// The treasury add-on: loaded only once it is installed.
registerBuilders({ cashFlow13: cashFlow13Template, bankReconciliation: bankReconciliationTemplate, payablesAgeing: payablesAgeingTemplate, leaseSchedule: leaseScheduleTemplate, monthEndClose: monthEndCloseTemplate } as never);
