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

/** People placed at customers, with a second name column and a list column. */
function staffRows(): unknown[][] {
  seed = 5;
  const rows: unknown[][] = [['Employee ID', 'Employee Name', 'Customer Name', 'Location', 'Total Experience', 'Bill Rate', 'Primary Skills']];
  for (let i = 0; i < 300; i++) rows.push([5000 + i, `Person ${i}`, pick(['Acme Corp', 'Globex', 'Initech', 'Umbrella', 'Stark Industries']), pick(['Pune', 'Mumbai']), Math.round(rnd() * 200) / 10, Math.round(rnd() * 80), pick(['Java, SQL', 'Testing, Selenium', 'Python'])]);
  return rows;
}

describe('a number per group, however it is said', () => {
  const perCustomer = () => {
    const m = new Map<string, number>();
    for (const r of staffRows().slice(1)) m.set(r[2] as string, (m.get(r[2] as string) ?? 0) + 1);
    return [...m.entries()].sort((a, b) => b[1] - a[1]);
  };

  it('reads every way of asking for a count per customer in Macros', () => {
    open(staffRows(), 'Resources');
    for (const q of ['count where Count of employees as per customer name.', 'count of employees per customer', 'how many employees for each customer name', 'employee count customer name wise', 'customer name wise count',
      'count of employees according to customer name', 'group by customer name and count employees', 'customer name and count of employees', 'count of employees with customer name', 'headcount by customer', 'count employees grouped by customer name']) {
      const p = plan(q);
      expect(p.problems, q).toEqual([]);
      expect(p.steps.length, q).toBe(1);
      expect(p.steps[0].say, q).toMatch(/^Show the number of (?:rows|employees \(different Employee ID\)|people \(different Employee ID\)) for each Customer Name$/);
    }
    expect(plan('number of people location wise').steps[0].say).toMatch(/^Show the number of (?:rows|people \(different Employee ID\)) for each Location$/);
    expect(plan('average bill rate as per location').steps[0].say).toBe('Show the average of Bill Rate for each Location');
    expect(plan('how many employees per customer where location is Pune').steps[0].say).toBe('Show the number of employees (different Employee ID) for each Customer Name where Location is "Pune"');
  });

  it("makes the 'count' sheet from the user's two lines and leaves the original alone", async () => {
    open(staffRows(), 'Resources');
    const before = JSON.stringify(useStore.getState().wb.sheets[0].rows);
    const p = plan("count where Count of employees as per customer name.\ncopy data in new sheet called 'count' having count of employees and customer name");
    expect(p.problems).toEqual([]);
    expect(p.steps.map(s => s.say)).toEqual(['Make a new sheet "count" with the number of employees (different Employee ID) for each Customer Name: columns Customer Name and Count of Employees']);
    const r = await runMacro({ name: 't', code: p.code });
    expect(r.output.join(' ')).toContain('Wrote 5 rows to "count"');
    const st = useStore.getState();
    const out = st.wb.sheets.find(s => s.name === 'count')!;
    const got: unknown[][] = [];
    for (let i = 0; i <= 5; i++) got.push([st.engine.getValue(out.id, i, 0), st.engine.getValue(out.id, i, 1)]);
    expect(got).toEqual([['Customer Name', 'Count of Employees'], ...perCustomer()]);
    expect(JSON.stringify(st.wb.sheets[0].rows)).toBe(before);
  });

  it('chains steps in one sentence: from the new count sheet, counts above 4 go to count5', async () => {
    open(staffRows().slice(0, 41).map((r, i) => (i && i > 20 ? [r[0], r[1], `Small ${i % 9}`, ...r.slice(3)] : r)), 'Resources');
    const before = JSON.stringify(useStore.getState().wb.sheets[0].rows);
    const p = plan("count where Count of employees as per customer name.\ncopy data in new sheet called 'count' having count of employees and customer name and from that new count sheet whereever the count is greater than 4 make a new sheet called count5 and add copy that details over there.");
    expect(p.problems).toEqual([]);
    expect(p.steps.map(s => s.say)).toEqual([
      'Make a new sheet "count" with the number of employees (different Employee ID) for each Customer Name: columns Customer Name and Count of Employees',
      'Go to sheet "count"',
      'Copy rows where Count of Employees is more than 4 to a new sheet "count5"',
    ]);
    await runMacro({ name: 't', code: p.code });
    const st = useStore.getState();
    const read = (name: string) => { const o = st.wb.sheets.find(s => s.name === name)!; const g: unknown[][] = []; for (let i = 0; st.engine.getValue(o.id, i, 0) !== null; i++) g.push([st.engine.getValue(o.id, i, 0), st.engine.getValue(o.id, i, 1)]); return g; };
    const counts = read('count'), big = read('count5');
    expect(counts.length).toBeGreaterThan(5);
    expect(big).toEqual([counts[0], ...counts.slice(1).filter(r => (r[1] as number) > 4)]);
    expect(big.length).toBeGreaterThan(1);
    expect(big.length).toBeLessThan(counts.length);
    expect(JSON.stringify(st.wb.sheets[0].rows)).toBe(before);
    open(staffRows().slice(0, 41), 'Resources');
    expect(plan('make a new sheet called count with employee count customer wise. in that sheet, wherever count is at least 3, create sheet top and copy those rows there').steps.map(s => s.say).slice(1)).toEqual(['Go to sheet "count"', 'Copy rows where Count of Employees is at least 3 to a new sheet "top"']);
  });

  it('puts other grouped numbers on a new sheet, said before or after', () => {
    open(staffRows(), 'Resources');
    expect(plan('make a new sheet called Summary with count of employees per customer name').steps.map(s => s.say)).toEqual(['Make a new sheet "Summary" with the number of employees (different Employee ID) for each Customer Name: columns Customer Name and Count of Employees']);
    expect(plan('total bill rate according to location to a new sheet called Totals').steps.map(s => s.say)).toEqual(['Make a new sheet "Totals" with the sum of Bill Rate for each Location: columns Location and Sum of Bill Rate']);
    expect(plan('count of employees per customer. copy it to a new sheet called Clients').steps.map(s => s.say)).toEqual(['Make a new sheet "Clients" with the number of employees (different Employee ID) for each Customer Name: columns Customer Name and Count of Employees']);
    // plain copies are not tables
    expect(plan('copy rows with total experience above 10 into a new sheet called Senior').steps[0].say).toBe('Copy rows where Total Experience is more than 10 to a new sheet "Senior"');
  });

  it('answers a count per customer in Ask with every customer listed', () => {
    open(staffRows(), 'Resources');
    const want = `By Customer Name: ${perCustomer().map(([k, n], i, a) => `${i === a.length - 1 ? 'and ' : ''}${k} ${n}`).join(', ').replace(/, and /, ' and ')}, 300 in all.`;
    for (const q of ['count where Count of employees as per customer name.', 'customer name wise count of employees', 'headcount by customer']) expect(say(ask(q)), q).toContain(want);
    // a command for a new sheet: the counts, and the steps to run in Macros
    const cmd = ask("copy data in new sheet called 'count' having count of employees and customer name");
    expect(say(cmd)).toContain(want);
    expect(cmd?.macro).toBe("copy data in new sheet called 'count' having count of employees and customer name");
  });
});

/** Allocations: some people sit on two rows of the same customer, and each customer has a Customer Success Unit. */
function allocRows(): unknown[][] {
  const rows: unknown[][] = [['Employee ID', 'Employee Name', 'Customer Name', 'Customer Success Unit', 'Location']];
  const cust = ['Acme', 'Acme', 'Acme', 'Globex', 'Initech', 'Initech', 'Hooli'];
  const csu: Record<string, string> = { Acme: 'CSU East', Globex: 'CSU West', Initech: 'CSU East', Hooli: 'CSU North' };
  for (let i = 0; i < 42; i++) rows.push([5000 + (i % 35), `Person ${i % 35}`, cust[i % 7], csu[cust[i % 7]], pick(['Pune', 'Mumbai'])]);
  return rows;
}

describe('a grouped count said over several clauses', () => {
  const people = () => {
    const m = new Map<string, Set<unknown>>();
    for (const r of allocRows().slice(1)) (m.get(r[2] as string) ?? m.set(r[2] as string, new Set()).get(r[2] as string)!).add(r[0]);
    return new Map([...m].map(([k, v]) => [k, v.size]));
  };
  const read = (name: string) => {
    const st = useStore.getState();
    const o = st.wb.sheets.find(s => s.name === name)!;
    const g: unknown[][] = [];
    for (let i = 0; st.engine.getValue(o.id, i, 0) !== null; i++) g.push([0, 1, 2].map(c => st.engine.getValue(o.id, i, c)));
    return g;
  };
  const MAKE = 'Make a new sheet "count" with the number of employees (different Employee ID) for each Customer Name: columns Customer Name, Count of Employees and Customer Success Unit';

  it("reads the user's reworded macro: count, its Customer Success Unit, then the customers above 4", async () => {
    open(allocRows(), 'Resources');
    const before = JSON.stringify(useStore.getState().wb.sheets[0].rows);
    const p = plan("count the employees per customer and save this in a new sheet called 'count', add column name Customer Success Unit as per customer name. Then, pull the customers with more than 4 employees and put them in another sheet called 'count5'");
    expect(p.problems).toEqual([]);
    expect(p.steps.map(s => s.say).slice(0, 3)).toEqual([MAKE, 'Go to sheet "count"', 'Copy rows where Count of Employees is more than 4 to a new sheet "count5"']);
    await runMacro({ name: 't', code: p.code });
    const counts = read('count');
    expect(counts[0]).toEqual(['Customer Name', 'Count of Employees', 'Customer Success Unit']);
    // people on two rows of one customer count once
    for (const [k, n, u] of counts.slice(1)) { expect(n).toBe(people().get(k as string)); expect(u).toBe(allocRows().find(r => r[2] === k)![3]); }
    expect(counts.find(r => r[0] === 'Acme')![1]).toBe(15);
    expect(read('count5')).toEqual([counts[0], ...counts.slice(1).filter(r => (r[1] as number) > 4)]);
    expect(JSON.stringify(useStore.getState().wb.sheets[0].rows)).toBe(before);
  });

  it('holds when the clauses come in another order or other words', () => {
    open(allocRows(), 'Resources');
    for (const q of [
      "for every customer name count the employees, put the result in a new sheet 'count' and include Customer Success Unit. After that pull customers with over 4 employees into a new sheet called count5",
      'make a new sheet called count with employee count for each customer name and add the customer success unit column. then copy the customers having more than 4 employees to a new sheet called count5',
    ]) {
      const p = plan(q);
      expect(p.problems, q).toEqual([]);
      expect(p.steps.map(s => s.say).slice(0, 3), q).toEqual([MAKE, 'Go to sheet "count"', 'Copy rows where Count of Employees is more than 4 to a new sheet "count5"']);
    }
  });

  it('counts people in Ask, never adds up their IDs', () => {
    open(allocRows(), 'Resources');
    const a = say(ask('how many employees per customer'));
    expect(a).not.toMatch(/total Employee ID/);
    expect(a).toContain('By Customer Name: Acme 15, Initech 10');
  });
});

describe('only the columns asked for', () => {
  /** People with a code, a name, a category and the customer's name too (two "name" columns). */
  const rows = () => {
    const r: unknown[][] = [['Employee Code', 'Employee Name', 'Category', 'Customer Name', 'Location', 'Total Experience']];
    for (let i = 0; i < 40; i++) r.push([`E${1000 + i}`, `Person ${i}`, ['Technical', 'Functional', 'Management'][i % 3], ['Acme', 'Globex'][i % 2], ['Pune', 'Mumbai'][i % 2], i % 15]);
    return r;
  };
  const sheetRows = (name: string) => {
    const st = useStore.getState();
    const o = st.wb.sheets.find(s => s.name === name)!;
    const g: unknown[][] = [];
    for (let i = 0; st.engine.getValue(o.id, i, 0) !== null; i++) { const row: unknown[] = []; for (let c = 0; st.engine.getValue(o.id, 0, c) !== null; c++) row.push(st.engine.getValue(o.id, i, c)); g.push(row); }
    return g;
  };

  it("copies just the name and employee code for the user's sentence, and leaves the original alone", async () => {
    open(rows(), 'Resources');
    const before = JSON.stringify(useStore.getState().wb.sheets[0].rows);
    const p = plan('Give me just the name and employee code of employees nothing else in Technical category in a new sheet called technical');
    expect(p.problems).toEqual([]);
    expect(p.steps[0].say).toBe('Copy rows where Category is "Technical" to a new sheet "technical", keeping only Employee Name and Employee Code');
    const r = await runMacro({ name: 't', code: p.code });
    expect(r.output.join(' ')).toContain('Copied 14 rows');
    const got = sheetRows('technical');
    expect(got[0]).toEqual(['Employee Name', 'Employee Code']);
    expect(got.slice(1)).toEqual(rows().slice(1).filter(x => x[2] === 'Technical').map(x => [x[1], x[0]]));
    expect(JSON.stringify(useStore.getState().wb.sheets[0].rows)).toBe(before);
  });

  it('reads other ways of naming the columns, and keeps every column when none are named', () => {
    open(rows(), 'Resources');
    const keep = (q: string) => plan(q).steps.find(s => s.code.includes('copyRowsTo'))!.say.replace(/^.*?(?:, keeping only (.*))?$/, '$1');
    expect(keep('copy only employee code, location and total experience of technical employees to a new sheet called T2')).toBe('Employee Code, Location and Total Experience');
    expect(keep('put the employee names and their codes only for Functional category into a sheet named F')).toBe('Employee Name and Employee Code');
    expect(keep('Show only Employee Name and Location where category is Management in new sheet called M')).toBe('Employee Name and Location');
    expect(keep('copy employee name and customer name where location is Pune to a new sheet called P')).toBe('Employee Name and Customer Name');
    expect(keep('copy technical employees to a new sheet called Tech')).toBe('');
    expect(keep('copy rows with category technical to a new sheet called Tech')).toBe('');
  });
});

describe('charts asked for in words', () => {
  beforeEach(() => open(storeRows(), 'Orders'));
  const vis = (q: string) => { const r = ask(q); return r?.visual ? { type: r.visual.type, by: r.visual.category.map(c => c.column), across: r.visual.series?.column, y: r.visual.secondary?.map(c => c.column) } : null; };

  it('draws a waterfall of a number by month', () => {
    const r = ask('make a waterfall model of profit by month');
    expect(r?.visual?.type).toBe('waterfall');
    expect(r?.visual?.category[0].column).toBe('Order Date');
    expect(say(r)).toMatch(/waterfall builds total Profit step by step/);
    expect(vis('draw something showing how profit adds up over the months')?.type).toBe('waterfall');
  });

  it('draws a heatmap of a value against two columns, however it is said', () => {
    expect(vis('make a heat map of sales by region and category')).toMatchObject({ type: 'heatmap', by: ['Region'], across: 'Category' });
    expect(vis('heat model representing profit with respect to segment and region')).toMatchObject({ type: 'heatmap', by: ['Segment'], across: 'Region' });
    expect(vis('show me the colourful grid of profit across region and category')).toMatchObject({ type: 'heatmap', by: ['Region'], across: 'Category' });
    expect(say(ask('make a heat map of sales by region and category'))).toMatch(/the highest cell is \w+ with [\w ]+ at/);
    expect(vis('show me a matrix of profit by region and category')).toMatchObject({ type: 'matrix', across: 'Category' });
  });

  it('draws the other kinds named, and a second split said as "split by"', () => {
    expect(vis('show sales by region as a treemap')?.type).toBe('treemap');
    expect(vis('create a funnel of sales by category')?.type).toBe('funnel');
    expect(vis('draw a pie of profit by segment')?.type).toBe('pie');
    expect(vis('chart sales by category split by region')).toMatchObject({ type: 'stackedColumn', by: ['Category'], across: 'Region' });
    expect(vis('sales by region broken down by segment')).toMatchObject({ type: 'stackedColumn', by: ['Region'], across: 'Segment' });
  });

  it('sets two numbers against each other as a scatter', () => {
    const r = ask('plot quantity against sales');
    expect(r?.visual).toMatchObject({ type: 'scatter' });
    expect(r?.visual?.secondary?.[0].column).toBe('Sales');
    expect(r?.text).toMatch(/correlation -?\d\.\d\d/);
  });
});

describe('loosely worded sentences', () => {
  beforeEach(() => open(storeRows(), 'Orders'));

  it('reads everyday questions in Ask', () => {
    expect(ask('could you kindly let me know the overall quantity sold to corporate folks')?.visual?.values.map(v => v.column)).toEqual(['Quantity']);
    expect(ask('i wanna know sales numbers for furniture stuff')?.text).toMatch(/^Total Sales for Furniture is/);
    expect(ask('whats the avg profit per order in west')?.text).toMatch(/^Average Profit for West is/);
  });

  it('reads casual macro sentences', () => {
    const say1 = (t: string) => { const p = plan(t); expect(p.problems).toEqual([]); return p.steps[0].say; };
    expect(say1("i'd like you to grab every east region record and dump it into a sheet called eastside")).toBe('Copy rows where Region is "East" to a new sheet "eastside"');
    expect(say1('can you highlight the rows where profit went negative in red')).toBe('Highlight rows where Profit is less than 0 in red');
    expect(say1('whatever orders have profit more than 100 move them to big wins sheet')).toBe('Copy rows where Profit is more than 100 to a new sheet "big wins"');
    expect(say1('kindly make a separate tab containing just customer name and sales for corporate guys')).toBe('Copy rows where Segment is "Corporate" to a new sheet "Corporate", keeping only Customer Name and Sales');
    expect(say1('hey could you pls pull out every furniture order with sales above 300 and stick them in a new tab')).toBe('Copy rows where Category is "Furniture" and Sales is more than 300 to a new sheet "Furniture"');
    expect(say1('ditch the rows where segment is consumer')).toBe('Delete rows where Segment is "Consumer"');
  });
});

describe('more everyday English', () => {
  beforeEach(() => open(storeRows(), 'Orders'));
  const sheetRows = (name: string) => { const st = useStore.getState(); const o = st.wb.sheets.find(s => s.name === name)!; let n = 0; for (let i = 1; st.engine.getValue(o.id, i, 0) !== null; i++) n++; return n; };
  const src = () => storeRows().slice(1);

  it('answers money, counts and periods said loosely in Ask', () => {
    expect(ask('how much money did we make')?.text).toMatch(/^Total Profit is/);
    expect(ask('how much did we sell')?.text).toMatch(/^Total Sales is/);
    expect(ask('number of customers')?.visual?.values[0]).toMatchObject({ column: 'Customer Name', agg: 'countDistinct' });
    const lost = src().filter(r => (r[13] as number) < 0).length;
    expect(ask('how many orders lost money')?.text).toContain(`${lost} orders where Profit is below 0`);
    expect(ask('avg order value')?.visual?.values[0]).toMatchObject({ column: 'Sales', agg: 'avg' });
    expect(ask('sales in q2')?.text).toMatch(/Q2 20\d\d/);
    expect(ask('sales ytd')?.text).toMatch(/20\d\d so far/);
    expect(ask('range of profit')?.text).toMatch(/^Profit runs from -?[\d,.]+ to [\d,.]+, a range of/);
    // sales per customer, worked out in each region (a measure Ask makes in the report)
    const spc = ask('sales per customer per region');
    expect(spc?.build?.visuals[0].category[0].column).toBe('Region');
    expect(spc?.build?.measures.map(m => m.name)).toContain('Sales per Customer');
  });

  it('runs casual macros: losses, years, blanks, unnamed and multi-word sheets', async () => {
    const run = async (t: string) => { const p = plan(t); expect(p.problems).toEqual([]); await runMacro({ name: 't', code: p.code }); return p.steps.map(s => s.say); };
    await run('copy orders from 2023 to sheet y2023');
    expect(sheetRows('y2023')).toBe(src().filter(r => (r[2] as Date).getUTCFullYear() === 2023).length);
    open(storeRows(), 'Orders');
    expect((await run('put loss making orders on a new tab named losses'))[0]).toBe('Copy rows where Profit is less than 0 to a new sheet "losses"');
    expect(sheetRows('losses')).toBe(src().filter(r => (r[13] as number) < 0).length);
    open(storeRows(), 'Orders');
    expect((await run('sum of sales by category in a new sheet called cat totals'))[0]).toMatch(/^Make a new sheet "cat totals"/);
    open(storeRows(), 'Orders');
    expect(plan('make a new sheet with total profit by customer').steps[0].say).toMatch(/^Make a new sheet "Total Profit By Customer"/);
    expect(plan('delete rows with blank customer').steps[0].say).toBe('Delete rows where Customer Name is empty');
    expect(plan('total sales for furniture').steps[0].say).toBe('Show the sum of Sales where Category is "Furniture"');
    expect(plan('copy andrew allen orders to aa').steps[0].say).toMatch(/to a new sheet "aa"$/);
  });

  it('splits the data into one sheet per value, leaving it as it was', async () => {
    const before = JSON.stringify(useStore.getState().wb.sheets[0].rows);
    for (const t of ['split by region into sheets', 'one sheet per region', 'split the data region wise into separate tabs']) expect(plan(t).steps).toHaveLength(4);
    const p = plan('separate corporate and consumer into two sheets');
    expect(p.steps.map(s => s.say)).toEqual(['Copy rows where Segment is "Corporate" to a new sheet "Corporate"', 'Copy rows where Segment is "Consumer" to a new sheet "Consumer"']);
    await runMacro({ name: 't', code: plan('split by segment into sheets').code });
    expect(sheetRows('Home Office')).toBe(src().filter(r => r[6] === 'Home Office').length);
    expect(JSON.stringify(useStore.getState().wb.sheets[0].rows)).toBe(before);
  });
});
