import { describe, it, expect, beforeEach } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { readRowConditions, sayCond, listItems, sharedWords, type ColumnInfo } from '../conditions';
import { makeConditionTest } from '../model';
import { translateEnglish } from '../../macros/english';
import { blockHeaders, blockValues } from '../../macros/block';
import { runMacro } from '../../macros/runtime';
import { converse, type Reply, type Turn } from '../assistant';
import { copyVisualToAllPages } from '../reportOps';
import { effectiveFilters } from '../../ui/report/visualData';
import type { Report, Visual } from '../types';

// Cells that hold lists, two headings sharing a word, everyday ways of asking for the top or
// bottom, on files nobody has seen.

let seed = 7;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];

/** An HR export: skills written as lists in one cell, and two experience columns. */
function hrRows(): unknown[][] {
  seed = 7;
  const rows: unknown[][] = [['Employee ID', 'Employee Name', 'Location', 'Date of Joining', 'Xoriant Experience', 'Total Experience', 'Primary Skills', 'Secondary Skills', 'Primary Skills Family']];
  for (let i = 0; i < 500; i++) {
    const skills = [...new Set([pick(['Testing', 'Java', 'Python', 'Selenium']), pick(['Selenium', 'API Testing', 'SQL', 'Java', 'Testing']), pick(['Jira', 'Postman', 'C#'])])];
    const xo = Math.round(rnd() * 150) / 10;
    rows.push([10000 + i, `Person ${i} ${String.fromCharCode(65 + (i % 26))}${String.fromCharCode(65 + ((i * 7) % 26))}`, pick(['Pune Office', 'Mumbai Office', 'Sunnyvale Office']),
      new Date(Date.UTC(2010, 0, 1) + (i === 42 ? 0 : 5 + Math.floor(rnd() * 5000)) * 86400000), xo, Math.round((xo + rnd() * 20) * 100) / 100,
      skills.join(', '), pick(['Testing', 'SQL', 'Automation', 'Java']), pick(['QE++', 'QE', '.Net++', 'Java++'])]);
  }
  return rows;
}

/** Orders with a fractional discount column. */
function storeRows(): unknown[][] {
  seed = 3;
  const rows: unknown[][] = [['Row ID', 'Order ID', 'Order Date', 'Ship Date', 'Ship Mode', 'Customer Name', 'Segment', 'Region', 'Category', 'Product Name', 'Sales', 'Quantity', 'Discount', 'Profit']];
  for (let i = 0; i < 600; i++) {
    const d = Date.UTC(2021, 0, 1) + Math.floor(rnd() * 1400) * 86400000;
    const sales = Math.round(rnd() * 2000 * 100) / 100;
    rows.push([i + 1, `CA-${2021 + (i % 4)}-${100000 + i}`, new Date(d), new Date(d + 4 * 86400000), pick(['Standard Class', 'Second Class', 'First Class']), `${pick(['Claire', 'Andrew', 'Irene', 'Harold'])} ${pick(['Gute', 'Hoffman', 'Allen', 'Maddox'])}`,
      pick(['Consumer', 'Corporate', 'Home Office']), pick(['East', 'West', 'Central', 'South']), pick(['Furniture', 'Office Supplies', 'Technology']), `Item ${i % 90}`, sales, 1 + Math.floor(rnd() * 9), pick([0, 0.1, 0.2]), Math.round((rnd() - 0.3) * sales * 30) / 100]);
  }
  return rows;
}

const open = (rows: unknown[][], sheet: string, countName?: string) => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), sheet);
  useStore.getState().openWorkbook(mergeImport(createWorkbook('T'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', cellDates: true }))), true));
  const st = useStore.getState();
  // the row count an auto-built dashboard adds
  if (countName) st.addMeasure({ name: countName, tableId: st.wb.tables[0].id, formula: `COUNTROWS(${st.wb.tables[0].name})`, format: '#,##0' });
};
const say = (r: Reply | null) => (r ? [r.text, ...r.points].join(' ') : '');
const ask = (q: string, history: Turn[] = []) => converse(q, useStore.getState().model, { history });
const plan = (text: string) => {
  const s = useStore.getState();
  const sh = (n: string | null) => (n ? s.wb.sheets.find(x => x.name.toLowerCase() === n.toLowerCase()) : undefined) ?? s.wb.sheets.find(x => x.id === s.activeSheetId)!;
  return translateEnglish(text, s.wb.sheets.map(x => x.name), n => blockHeaders(sh(n), s.wb.tables), n => blockValues(sh(n), s.wb.tables, (r, c) => s.engine.getValue(sh(n).id, r, c)));
};
const itemsOf = (cell: unknown) => String(cell).split(',').map(x => x.trim());

describe('cells that hold lists', () => {
  const COLS: ColumnInfo[] = [
    { name: 'Primary Skills', numeric: false, values: ['Testing, Selenium, Jira', 'Java, SQL, Postman', 'Python, Testing, C#', 'Selenium, Java, Jira'] },
    { name: 'Secondary Skills', numeric: false, values: ['Testing', 'SQL', 'Java'] },
    { name: 'Location', numeric: false, values: ['Pune Office', 'Mumbai Office'] },
  ];
  const read = (s: string) => readRowConditions(s, COLS).conds.map(sayCond).join(' AND ');

  it('finds the items, and reads a value said alone as one of them', () => {
    expect(listItems(COLS[0].values)).toEqual(expect.arrayContaining(['Testing', 'Selenium', 'Jira', 'Java', 'Python', 'C#']));
    expect(listItems(['Pune', 'Chennai', 'Mumbai'])).toBeUndefined();
    expect(read('primary skills include jira')).toBe('Primary Skills includes "Jira"');
    expect(read('primary skills include java and selenium')).toBe('Primary Skills includes "Java" AND Primary Skills includes "Selenium"');
    expect(read('primary skill is java or python')).toBe('Primary Skills includes "Java" or "Python"');
    expect(read('primary skills have testing but not selenium')).toBe('Primary Skills includes "Testing" AND Primary Skills doesn\'t include "Selenium"');
    expect(read('people in pune')).toBe('Location is "Pune Office"');
  });

  it('tests a cell item by item, not as a piece of text', () => {
    const has = makeConditionTest('has', 'Testing');
    expect(has('API Testing, Java')).toBe(false);
    expect(has('Java, Testing')).toBe(true);
    expect(makeConditionTest('has', 'Jira|Postman')('C#; Postman')).toBe(true);
    expect(makeConditionTest('hasNot', 'Testing')('Java, Testing')).toBe(false);
  });

  it('copies the Non-QE rows when Primary Skills holds lists, leaving the original alone', async () => {
    open(hrRows(), 'Skills');
    const before = JSON.stringify(useStore.getState().wb.sheets[0].rows);
    const p = plan("Create a new sheet called 'Non-QE' containing filtered data where the primary and secondary skills are both 'testing', excluding any records where the primary skill family is 'qe++'");
    expect(p.problems).toEqual([]);
    expect(p.steps[0].say).toBe('Copy rows where Primary Skills includes "Testing" and Secondary Skills is "Testing" and Primary Skills Family is not "QE++" to a new sheet "Non-QE"');
    const r = await runMacro({ name: 't', code: p.code });
    const want = hrRows().slice(1).filter(x => itemsOf(x[6]).includes('Testing') && x[7] === 'Testing' && x[8] !== 'QE++').length;
    expect(want).toBeGreaterThan(10);
    expect(r.output.join(' ')).toContain(`Copied ${want} rows`);
    expect(JSON.stringify(useStore.getState().wb.sheets[0].rows)).toBe(before);
  });

  it('says which column it means instead of guessing between two experience columns', () => {
    open(hrRows(), 'Skills');
    const p = plan('copy employees with more than 10 years experience to a sheet called Senior');
    expect(p.problems.join(' ')).toMatch(/"experience" could mean Xoriant Experience or Total Experience/);
    expect(plan('copy rows with total experience above 10 to sheet T').steps[0].say).toBe('Copy rows where Total Experience is more than 10 to a new sheet "T"');
    // "location pune and skill java": the value the heading doesn't hold is its own condition
    expect(plan('filter location pune and primary skill java').steps.map(s => s.say)).toEqual(['Filter to rows where Location is "Pune Office"', 'Filter to rows where Primary Skills includes "Java"']);
  });
});

describe('Ask on an HR file with list cells and two experience columns', () => {
  beforeEach(() => open(hrRows(), 'Data', 'Employees'));
  const rows = () => hrRows().slice(1);

  it('asks which experience is meant, with a button for each, and answers the pick', () => {
    expect(sharedWords(['Xoriant Experience', 'Total Experience', 'Customer ID', 'Customer Name']).get('experience')).toEqual(['Xoriant Experience', 'Total Experience']);
    expect(sharedWords(['Customer ID', 'Customer Name']).size).toBe(0);
    for (const q of ['Most experienced employee', 'who is the senior most employee', 'employee with max experience', 'highest experience', 'least experienced employee']) {
      const r = ask(q);
      expect(r?.text, q).toBe('Which experience do you mean: Xoriant Experience or Total Experience?');
      expect(r?.choices?.map(c => c.label)).toEqual(['Xoriant Experience', 'Total Experience']);
      expect(say(r)).not.toMatch(/Employees is/);
    }
    const first = ask('Most experienced employee')!;
    const best = rows().reduce((a, b) => ((b[5] as number) > (a[5] as number) ? b : a));
    // typing the one meant answers the question asked before
    expect(say(ask('total', [{ question: 'Most experienced employee', reply: first }]))).toMatch(new RegExp(`^${best[1]} \\(${best[0]}\\)|^${best[1]} has the highest Total Experience: ${best[5]}`));
    expect(say(ask(first.choices![1].ask))).toContain(`has the highest Total Experience: ${best[5]}`);
    expect(say(ask('least experienced employee', []))).not.toMatch(/Employees/);
  });

  it('reads dates and short forms when asked who is first, newest or has the max', () => {
    expect(say(ask('who joined first'))).toMatch(/^Person 42 \w+ has the earliest Date of Joining: 01-01-2010/);
    for (const q of ['who is the newest employee', 'who joined most recently', 'latest joiner']) expect(say(ask(q)), q).toMatch(/has the latest Date of Joining/);
    for (const q of ['whos got the max total exp', 'employee having maximum Total Experience', 'top total exp employee', 'largest total experience'])
      expect(say(ask(q)), q).toMatch(/has the highest Total Experience/);
  });

  it('counts and lists people by an item of their skills list', () => {
    const n = rows().filter(x => itemsOf(x[6]).includes('Java') && itemsOf(x[6]).includes('Selenium')).length;
    expect(say(ask('how many employees know both java and selenium'))).toMatch(new RegExp(`^There are ${n} employees where Primary Skills includes Java and Selenium`));
    const m = rows().filter(x => x[2] === 'Mumbai Office' && (x[5] as number) > 20).length;
    expect(say(ask('show me employees in mumbai with more than 20 years total experience'))).toMatch(new RegExp(`^${m} employees match`));
    const t = rows().filter(x => itemsOf(x[6]).includes('Testing')).length;
    expect(say(ask('give me the list of testers'))).toMatch(new RegExp(`^${t} employees match where Primary Skills includes Testing`));
    expect(say(ask('how many employees'))).toBe('There are 500 employees.');
  });
});

describe('Ask when people share names', () => {
  it('still names and counts people, not names', () => {
    const rows = hrRows().map((r, i) => (i ? [r[0], `Person ${i % 150}`, ...r.slice(2)] : r));
    open(rows, 'Data');
    const best = rows.slice(1).reduce((a, b) => ((b[5] as number) > (a[5] as number) ? b : a));
    expect(say(ask('Most Total Experience employee'))).toMatch(new RegExp(`has the highest Total Experience: ${best[5]}`));
    const n = rows.slice(1).filter(x => itemsOf(x[6]).includes('Java') && itemsOf(x[6]).includes('Selenium')).length;
    expect(say(ask('how many employees know both java and selenium'))).toMatch(new RegExp(`^There are ${n} employees`));
  });
});

describe('Ask on an orders file, said the everyday way', () => {
  beforeEach(() => open(storeRows(), 'Data', 'Orders'));
  const rows = () => storeRows().slice(1);

  it('reads selling, ordering and performing words as the right numbers', () => {
    expect(say(ask('best selling product'))).toMatch(/highest total Sales/);
    expect(say(ask('which city sells the most'))).not.toMatch(/Orders/);
    expect(say(ask('most ordered product'))).toMatch(/highest total Quantity/);
    expect(say(ask('worst performing category'))).toMatch(/lowest total Profit/);
    expect(say(ask('top customer'))).toMatch(/highest total Sales/);
    const big = rows().reduce((a, b) => ((b[10] as number) > (a[10] as number) ? b : a));
    expect(say(ask('largest order'))).toMatch(new RegExp(`^Order ID ${big[1]} has the highest Sales`));
    expect(say(ask('sales by ship mode'))).toMatch(/highest total Sales/);
  });

  it('reads a percent against a column of fractions', () => {
    const n = rows().filter(x => (x[12] as number) > 0.1).length;
    expect(say(ask('how many orders have discount above 10 percent'))).toMatch(new RegExp(`\\b${n}\\b`));
    expect(say(ask('orders with discount over 10%'))).toMatch(new RegExp(`^${n} records match`));
  });
});

describe('slicers and visuals on every page', () => {
  const vis = (p: Partial<Visual>): Visual => ({ id: 'v', type: 'column', layout: { x: 0, y: 0, w: 4, h: 4 }, category: [], values: [], filters: [], format: {}, ...p });
  const region = { table: 't', column: 'Region' };
  it('copies a chart to the other pages once, and puts a slicer on them synced', () => {
    const chart = vis({ id: 'c', values: [{ table: 't', column: 'Sales', agg: 'sum' }], category: [region] });
    const slicer = vis({ id: 's', type: 'slicer', category: [region] });
    const rep: Report = { id: 'r', name: 'R', pages: [{ id: 'p1', name: 'A', visuals: [chart, slicer], filters: [] }, { id: 'p2', name: 'B', visuals: [], filters: [] }, { id: 'p3', name: 'C', visuals: [], filters: [] }] } as unknown as Report;
    let k = 0;
    const out = copyVisualToAllPages(rep, 'c', () => `n${k++}`);
    expect(out.added).toBe(2);
    expect(copyVisualToAllPages(out.report, 'c', () => `m${k++}`).added).toBe(0);
    const sl = copyVisualToAllPages(rep, 's', () => `x${k++}`);
    expect(sl.report.pages[1].visuals[0].format.syncGroup).toBeTruthy();
  });
  it('lets a slicer set to filter every page reach pages it is not on', () => {
    const slicer = vis({ id: 's', type: 'slicer', category: [region], filters: [{ field: region, values: ['sWest'] }], format: { allPages: true } });
    const chart = vis({ id: 'c' });
    const rep = { id: 'r', name: 'R', pages: [{ id: 'p1', name: 'A', visuals: [slicer], filters: [] }, { id: 'p2', name: 'B', visuals: [chart], filters: [] }] } as unknown as Report;
    expect(effectiveFilters(rep.pages[1], chart, undefined, undefined, rep)).toEqual([{ field: region, values: ['sWest'] }]);
    expect(effectiveFilters(rep.pages[1], chart)).toEqual([]);
    const off = { ...rep, pages: [{ ...rep.pages[0], visuals: [{ ...slicer, format: {} }] }, rep.pages[1]] } as Report;
    expect(effectiveFilters(off.pages[1], chart, undefined, undefined, off)).toEqual([]);
  });
});
