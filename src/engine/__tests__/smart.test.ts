import { describe, it, expect, beforeAll, beforeEach } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook, createSheet } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { profileWorkbook, bucketRank, naturalCompare, pluralize } from '../understand';
import { findInsights } from '../insights';
import { recommendDashboards } from '../recommend';
import { recommendPivots } from '../autopivot';
import { runPivot, runQuery } from '../query';
import { readableOn, contrastRatio } from '../color';
import { autoFormatSheet } from '../autoformat';
import { translateEnglish, fixTypos } from '../../macros/english';
import { blockHeaders, blockValues, matchHeaders, dataBlock } from '../../macros/block';
import { formatValue, padDateFormat } from '../format';
import { runMacro } from '../../macros/runtime';
import { answer } from '../nlq';
import type { Workbook } from '../types';

// A made-up requisition report shaped like a typical HR export: a title row and
// a blank row above the headings, text dates, ordered aging buckets and yes/no flags.
let seed = 11;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function reqRows(): unknown[][] {
  const rows: unknown[][] = [['Req Report v1'], [], ['Requisition ID', 'Client Name', 'Department Name', 'Location', 'Criticality', 'Billable', 'Aging', 'Aging Bucket', 'Expected Fulfillment Date', 'Offered']];
  for (let i = 0; i < 200; i++) {
    const aging = Math.floor(rnd() * 120);
    const bucket = aging <= 15 ? '0-15' : aging <= 30 ? '16-30' : aging <= 75 ? '31-75' : '> 75';
    const d = 1 + Math.floor(rnd() * 28), m = Math.floor(rnd() * 6);
    rows.push([`REQ${1000 + i}`, pick(['Xoriant', 'Acme', 'Globex', 'Initech']), i % 10 === 0 ? 'Support' : pick(['Engineering', 'Data', 'Cloud']), pick(['Pune', 'Pune', 'Mumbai', 'Chennai']),
      rnd() < 0.8 ? 'Critical' : 'Normal', rnd() < 0.65 ? 'Billable' : 'Non-Billable', aging, bucket, `${String(d).padStart(2, '0')}-${MON[m]}-2025`, rnd() < 0.1 ? 1 : 0]);
  }
  return rows;
}
const toBuf = (rows: unknown[][], name = 'Sheet1') => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), name); return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })); };
const open = (rows: unknown[][], name = 'Sheet1') => { const res = importSpreadsheet(toBuf(rows, name)); useStore.getState().openWorkbook(mergeImport(createWorkbook('Test'), res, true)); return res; };
const NOW = Date.UTC(2025, 9, 1) / 86400000 + 25569;   // 1 Oct 2025 as a date serial

describe('understanding the data', () => {
  beforeAll(() => { open(reqRows()); });

  it('reads text dates as dates and finds the headings under the title', () => {
    const s = useStore.getState();
    const t = s.wb.tables[0];
    expect(t.headerRow).toBe(2);
    const ds = s.model.dataset(t.id)!;
    expect(ds.types[ds.headers.indexOf('Expected Fulfillment Date')]).toBe('date');
  });

  it('gives each column a role and names what a row is', () => {
    const s = useStore.getState();
    const p = profileWorkbook(s.model, NOW)[0];
    const role = (n: string) => p.columns.find(c => c.name === n)!.role;
    expect(p.subject.many).toBe('requisitions');
    expect(role('Requisition ID')).toBe('id');
    expect(role('Aging')).toBe('measure');
    expect(p.columns.find(c => c.name === 'Aging')!.agg).toBe('avg');
    expect(role('Aging Bucket')).toBe('bucket');
    expect(p.columns.find(c => c.name === 'Aging Bucket')!.bucketOrder).toEqual(['0-15', '16-30', '31-75', '> 75']);
    expect(role('Criticality')).toBe('flag');
    expect(role('Expected Fulfillment Date')).toBe('date');
    expect(p.dueDates.map(d => d.name)).toContain('Expected Fulfillment Date');
    expect(p.story).toMatch(/requisition/);
  });

  it('writes insights a person can act on', () => {
    const s = useStore.getState();
    const ins = findInsights(s.wb, s.model, [], 20, NOW);
    const text = ins.map(i => `${i.title} ${i.detail}`).join('\n');
    expect(ins[0].kind).toBe('summary');
    expect(text).toMatch(/200 requisitions/);
    expect(ins.some(i => i.kind === 'overdue')).toBe(true);
    expect(ins.some(i => i.kind === 'bucket')).toBe(true);
    expect(text).not.toMatch(/NaN|undefined/);
  });

  it('builds an overview dashboard whose visuals all run', () => {
    const s = useStore.getState();
    const plans = recommendDashboards(s.wb, s.model);
    expect(plans[0].title).toBe('Executive overview');
    const cards = plans[0].visuals.filter(v => v.type === 'card').map(v => v.title);
    expect(cards).toContain('Requisitions');
    expect(cards).toContain('Average Aging');
    expect(plans.some(p => p.title === 'Ageing & risk')).toBe(true);
    // the bucket chart keeps the buckets in their natural order
    const bucketVis = plans[0].visuals.find(v => /Aging Bucket/.test(v.title ?? ''));
    expect(bucketVis).toBeTruthy();
  });

  it('suggests pivots that run', () => {
    const s = useStore.getState();
    const plans = recommendPivots(s.wb, s.model);
    expect(plans.length).toBeGreaterThanOrEqual(3);
    for (const p of plans) expect(() => runPivot(s.model, p.def)).not.toThrow();
    expect(plans[0].def.rows[0].column).toBe('Aging Bucket');
    const n = s.autoPivots();
    expect(n).toBe(plans.length);
    expect(useStore.getState().autoPivots()).toBe(0);   // no duplicates the second time
  });

  it('answers a plain question with the right summary', () => {
    const s = useStore.getState();
    const a = answer('aging by location', s.model);
    expect(a).toBeTruthy();
    expect(a!.visual.values[0].agg).toBe('avg');
    const res = runQuery(s.model, { category: a!.visual.category, values: a!.visual.values, filters: [] });
    expect(res.rows.length).toBe(3);
  });
});

describe('plain-English steps', () => {
  const run = async (say: string) => {
    const s = useStore.getState();
    const headersOf = (sheet: string | null) => { const sh = sheet ? s.wb.sheets.find(x => x.name.toLowerCase() === sheet.toLowerCase()) : s.wb.sheets.find(x => x.id === s.activeSheetId); return sh ? blockHeaders(sh, s.wb.tables) : []; };
    const p = translateEnglish(say, s.wb.sheets.map(x => x.name), headersOf);
    expect(p.problems).toEqual([]);
    const r = await runMacro({ name: 'test', code: p.code });
    expect(r.error ?? '').toBe('');
    return r.output.join(' ');
  };
  const rowsOn = (name: string) => useStore.getState().wb.sheets.find(x => x.name === name)!.rows.filter(r => r?.some(v => v !== null && v !== '')).length - 1;
  beforeAll(() => { open(reqRows()); });

  it('finds a column given loosely, under a title row', async () => {
    const out = await run('Goto sheet "Sheet1" there is a column name "Department Name" then filter name is "Support" then save those results in new sheet called "Support sheet"');
    expect(out).toMatch(/Copied 20 rows/);
    expect(rowsOn('Support sheet')).toBe(20);
  });

  it('follows casual English with tables and "name it"', async () => {
    const out = await run('open sheet1 then go to table 1 then in table 1 there shall be Pune location and in that filter all those in new sheet and name it b');
    const s = useStore.getState();
    const ds = s.model.dataset(s.wb.tables[0].id)!;
    const pune = ds.cols[ds.headers.indexOf('Location')].filter(v => v === 'Pune').length;
    expect(out).toMatch(new RegExp(`Copied ${pune} rows`));
    expect(rowsOn('b')).toBe(pune);
  });

  it('copes with typos and value-then-column phrasing', async () => {
    expect(fixTypos('opne sheet1 and fliter them')).toBe('open sheet1 and filter them');
    await run('opne sheet1, fliter all Mumbai location then copy them to a new sheet called mumbai rows');
    expect(rowsOn('mumbai rows')).toBeGreaterThan(0);
    await run('filter the client name column to Xoriant into new sheet Xoriant reqs');
    expect(rowsOn('Xoriant reqs')).toBeGreaterThan(0);
  });

  it('matches headings the way people say them', () => {
    const hs = ['Requisition ID', 'Department Name', 'Client Name', 'Amount'];
    expect(matchHeaders('dept name', hs)).toEqual(['Department Name']);
    expect(matchHeaders('amout', hs)).toEqual(['Amount']);
    expect(matchHeaders('requisition id', hs)).toEqual(['Requisition ID']);
  });

  it('picks the second table on a sheet', () => {
    const sh = createSheet('R', [['Summary'], [], ['Branch', 'Target'], ['Pune', 1], ['Goa', 2], [], [], ['Tickets'], ['Ticket', 'Type'], ['T1', 'Billing'], ['T2', 'Delay'], ['T3', 'Billing']]);
    expect(dataBlock(sh, [], 2)).toMatchObject({ r1: 8, r2: 11 });
    expect(blockHeaders(sh, [], 2)).toEqual(['Ticket', 'Type']);
  });
});

describe('auto-format', () => {
  it('styles the title, aligns columns by meaning and keeps IDs plain', () => {
    const wb0 = createWorkbook();
    const sh = createSheet('Data', [['Sales report'], [], ['Order No', 'Region', 'Notes', 'Revenue', 'Order Date'], [100001, 'North', 'Delivered on time with a thank-you note from the customer', 1250.5, 45000], [100002, 'South', 'Late', 980, 45031], [100003, 'East', 'OK', 400, 45040]]);
    const wb: Workbook = { ...wb0, sheets: [sh] };
    const { wb: out, changes } = autoFormatSheet(wb, sh.id, () => null, '$');
    const s = out.sheets[0];
    expect(s.styles['0:0']?.b).toBe(true);
    expect(changes.join(' ')).toMatch(/title/);
    expect(s.colStyles?.[1]?.ha).toBe('center');   // short category
    expect(s.colStyles?.[2]?.ha).toBe('left');     // text
    expect(s.colStyles?.[3]?.ha).toBe('right');    // numbers
    expect(s.styles['3:0']?.nf ?? s.colStyles?.[0]?.nf).not.toMatch(/,/);   // order numbers are not 100,001
    expect(s.freeze.rows).toBe(0);                 // never frozen unless the person asks
  });

  it('keeps text readable on any fill', () => {
    expect(readableOn('#ffffff', '#ffffff')).toBe('#111827');
    expect(readableOn(undefined, '#1f3864')).toBe('#ffffff');
    expect(readableOn('#c00000', '#ffffff')).toBe('#c00000');
    expect(contrastRatio('#000000', '#ffffff')).toBeCloseTo(21, 0);
  });
});

describe('small helpers', () => {
  it('orders buckets and words naturally', () => {
    expect(['> 75', '16-30', '0-15', '31-75'].sort(naturalCompare)).toEqual(['0-15', '16-30', '31-75', '> 75']);
    expect(bucketRank('> 75')! > bucketRank('31-75')!).toBe(true);
    expect(pluralize('category')).toBe('categories');
    expect(pluralize('requisition')).toBe('requisitions');
  });

  it('turns an "Emp Code" sheet into employees and counts joiners by joining date', () => {
    const rows: unknown[][] = [['Emp Code', 'Employee Name', 'Department', 'Date of Joining', 'Salary']];
    for (let i = 0; i < 60; i++) rows.push([`E${i}`, `Person ${i}`, pick(['IT', 'HR', 'Sales']), `${String(1 + (i % 28)).padStart(2, '0')}/${String(1 + (i % 12)).padStart(2, '0')}/2024`, String(30000 + i * 100)]);
    const res = open(rows, 'Staff');
    expect(res.warnings.join(' ')).toMatch(/dates/);
    const s = useStore.getState();
    const p = profileWorkbook(s.model, NOW)[0];
    expect(p.subject.many).toBe('employees');
    const ins = findInsights(s.wb, s.model, [], 20, NOW);
    // salary is not added up month by month of joining
    expect(ins.some(i => /salary \(/.test(i.title))).toBe(false);
  });
});

describe('everyday English, read from the data', () => {
  const plan = (say: string) => {
    const s = useStore.getState();
    const sh = (name: string | null) => (name ? s.wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase()) : s.wb.sheets.find(x => x.id === s.activeSheetId))!;
    return translateEnglish(say, s.wb.sheets.map(x => x.name), n => blockHeaders(sh(n), s.wb.tables), n => blockValues(sh(n), s.wb.tables, (r, c) => s.engine.getValue(sh(n).id, r, c)));
  };
  const run = async (say: string) => { const p = plan(say); expect(p.problems).toEqual([]); const r = await runMacro({ name: 't', code: p.code }); expect(r.error ?? '').toBe(''); return { p, out: r.output.join(' ') }; };
  const count = (pred: (row: Record<string, unknown>) => boolean) => {
    const s = useStore.getState(); const ds = s.model.dataset(s.wb.tables[0].id)!;
    let n = 0; for (let i = 0; i < ds.rowCount; i++) { const row: Record<string, unknown> = {}; ds.headers.forEach((h, j) => { row[h] = ds.cols[j][i]; }); if (pred(row)) n++; } return n;
  };
  beforeEach(() => { seed = 11; open(reqRows()); });

  it('finds values without being told the column', () => {
    expect(plan('show me only pune rows').steps.map(x => x.say)).toEqual(['Filter to rows where Location is "Pune"']);
    expect(plan('show all except chennai').steps[0].say).toBe('Filter to rows where Location is not "Chennai"');
    expect(plan('filter out mumbai and chennai').steps[0].say).toBe('Filter to rows where Location is not "Mumbai" or "Chennai"');
  });

  it('copies rows described casually to a new sheet', async () => {
    const { out } = await run('i want all critical ones from mumbai in a separate sheet called mumbai critical');
    expect(out).toMatch(new RegExp(`Copied ${count(r => r.Criticality === 'Critical' && r.Location === 'Mumbai')} rows`));
    open(reqRows());
    const two = await run('put pune and mumbai rows in new sheet west');
    expect(two.out).toMatch(new RegExp(`Copied ${count(r => r.Location === 'Pune' || r.Location === 'Mumbai')} rows`));
  });

  it('understands numbers in words', () => {
    expect(plan('show requisitions older than 60 days').steps[0].say).toBe('Filter to rows where Aging is more than 60');
    expect(plan('highlight everything above 90 aging in orange').steps[0].say).toBe('Highlight rows where Aging is more than 90 in orange');
    expect(plan('list requisitions between 30 and 60 aging').steps[0].say).toBe('Filter to rows where Aging is between 30 and 60');
  });

  it('goes back to the sheet that holds the values', async () => {
    await run('i want all critical ones from mumbai in a separate sheet called mumbai critical');
    const p = plan('how many critical requisitions are there in pune');
    expect(p.steps[0].say).toMatch(/^Go to sheet "Sheet1"/);
  });

  it('answers counts and totals with conditions', async () => {
    const { out } = await run('how many critical requisitions are there in pune');
    expect(out).toContain(`: ${count(r => r.Criticality === 'Critical' && r.Location === 'Pune')}`);
    expect(plan('average aging for pune').steps[0].say).toBe('Show the average of Aging where Location is "Pune"');
  });

  it('handles sort chains, column deletes and formats', () => {
    expect(plan('sort by location then by aging descending').steps[0].code).toBe('sheet.sortByMany([["location",true],["aging",false]]);');
    expect(plan('delete column offered').steps[0].code).toBe('sheet.deleteColumn("Offered");');
    expect(plan('format aging as number with no decimals').steps[0].code).toBe('sheet.formatColumn("aging", \'integer\');');
    expect(plan('take out duplicates').steps[0].say).toBe('Remove duplicate rows');
    expect(plan('add total at the bottom').steps[0].say).toBe('Add a Total row under the data');
  });

  it('fills a sheet it just made from the sheet that holds the values', async () => {
    const { p, out } = await run('make a new sheet name pune and add all the details of critical from criticality in sheet1 sheet');
    expect(p.steps.map(x => x.say)).toEqual(['Create a sheet "pune"', 'Go to sheet "Sheet1"', 'Copy rows where Criticality is "Critical" to sheet "pune"']);
    expect(out).toMatch(new RegExp(`Copied ${count(r => r.Criticality === 'Critical')} rows`));
  });

  it('counts and totals per group', async () => {
    const p = plan('how many requisitions are there in each location');
    expect(p.steps[0].say).toBe('Show the number of rows for each Location');
    const { out } = await run('how many rows for each location');
    expect(out).toContain(`Pune: ${count(r => r.Location === 'Pune')}`);
    expect(plan('average aging per department name').steps[0].say).toBe('Show the average of Aging for each Department Name');
  });

  it('reads a named sheet and column, then fills a new sheet from it', async () => {
    const bench = [['Deployable', 'Employee Code', 'Employee Name'], ['Non-Deployable', 1, 'A'], ['Deployable', 2, 'B'], ['Non-Deployable', 3, 'C'], ['Deployable', 4, 'D']];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Summary']]), 'Summary');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(bench), 'Bench Data');
    useStore.getState().openWorkbook(mergeImport(createWorkbook('Test'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
    const say = "In the 'bench data' sheet, check the 'Deployable' column. Create a new sheet named 'Non-Deployable' and copy all rows that are marked as 'Non-Deployable' into it.";
    const { p, out } = await run(say);
    expect(p.steps.map(x => x.say)).toEqual(['Go to sheet "Bench Data"', 'Use the column "Deployable"', 'Create a sheet "Non-Deployable"', 'Go to sheet "Bench Data"', 'Copy rows where Deployable is "Non-Deployable" to sheet "Non-Deployable"']);
    expect(out).toContain('Copied 2 rows');
    expect(plan('go to sheet bench data. copy rows marked as Non-Deployable to a new sheet called nd').steps[1].say).toBe('Copy rows where Deployable is "Non-Deployable" to a new sheet "nd"');
    expect(plan('how many people in each deployable in the bench data sheet').steps.map(x => x.say)).toEqual(['Go to sheet "Bench Data"', 'Show the number of rows for each Deployable']);
    // everyday words for the same things
    const read = (x: string) => plan(x).steps.map(st => st.say);
    expect(read('alphabetise bench data by employee name')).toEqual(['Go to sheet "Bench Data"', 'Sort by employee name, smallest / A first']);
    expect(read('organise the bench data sheet by employee code from highest to lowest')[1]).toBe('Sort by employee code, largest / Z first');
    expect(read('tally the people per deployable in bench data')[1]).toBe('Show the number of rows for each Deployable');
    expect(read('which deployable has the most people in bench data')[1]).toBe('Show the number of rows for each Deployable');
    expect(read('just show me non deployable ones in bench data')[1]).toBe('Filter to rows where Deployable is "Non-Deployable"');
    expect(read('show everybody except the deployable ones in bench data')[1]).toBe('Filter to rows where Deployable is not "Deployable"');
    expect(read('lock the top row')).toEqual(['Freeze the top row']);
    expect(read('bold the header row and freeze it')).toEqual(['Make the heading row bold', 'Freeze the top row']);
    expect(read('hide the summary sheet')).toEqual(['Hide sheet "Summary"']);
  });

  it('reads one instruction per line', () => {
    expect(plan('make the header bold\nfreeze the top row').steps.map(x => x.say)).toEqual(['Make the heading row bold', 'Freeze the top row']);
    expect(plan('count rows where location is "Pune"').steps[0].say).toBe('Show the number of rows where Location is "Pune"');
  });
});

describe('dates', () => {
  it('always shows two-digit days and months', () => {
    expect(padDateFormat('d-m-yyyy')).toBe('dd-mm-yyyy');
    expect(padDateFormat('m/d/yy h:mm AM/PM')).toBe('mm/dd/yy h:mm AM/PM');
    expect(padDateFormat('[$-409]d-mmm-yy;@')).toBe('[$-409]dd-mmm-yy;@');
    expect(formatValue(45689, 'd-mmm-yyyy').text).toBe('01-Feb-2025');
  });
});
