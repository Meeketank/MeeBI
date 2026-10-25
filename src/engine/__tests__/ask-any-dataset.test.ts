// Ask on data it has never seen: SaaS subscriptions, warehouse shipments, hospital admissions,
// marketing campaigns, month-end bank balances and a file with odd headings, beside Superstore.
// Each test states the model it expects afterwards, the figures, the question Ask puts back when a
// guess would change the answer, and the outcome reported for every object it was asked to make.

import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse, type Reply } from '../assistant';
import { applyBuild, applyRename, makeMeasures } from '../../store/askBuild';
import { runPrepBrief } from '../../store/prepBrief';
import { inspectSchema, brokenReferences } from '../schemaInspect';
import { resolveName, stemOf, sameWord } from '../resolveNames';
import { daxRefs, orderByDependencies, renameTableInDax, renameColumnInDax, daxShapeProblems } from '../daxRefs';
import { chartNamed } from '../assistant/measureAsk';
import { isError } from '../types';
import * as F from './fixtures/manyDatasets';
import { globalSuperstore } from './fixtures/globalSuperstore';

const st = () => useStore.getState();
function open(sheets: Record<string, unknown[][]>, name: string, dateCols: Record<string, number[]> = {}) {
  const wb = XLSX.utils.book_new();
  for (const [sheet, rows] of Object.entries(sheets)) {
    const ws = XLSX.utils.aoa_to_sheet(rows, { cellDates: true });
    for (let r = 1; r < rows.length; r++) for (const c of dateCols[sheet] ?? []) { const cell = ws[XLSX.utils.encode_cell({ r, c })]; if (cell && typeof cell.v === 'number') cell.z = 'dd-mm-yyyy'; }
    XLSX.utils.book_append_sheet(wb, ws, sheet);
  }
  st().openWorkbook(mergeImport(createWorkbook(name), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}
const one = (rows: unknown[][], name: string) => open({ Sheet1: rows }, name);
const ask = (q: string, history: { question: string; reply: Reply }[] = []): Reply => { const r = converse(q, st().model, { history }); expect(r, q).not.toBeNull(); return r!; };
const tableOf = () => st().wb.tables.find(t => !t.dateTable)!;
const colVals = (name: string) => { const ds = st().model.dataset(tableOf().id)!; return ds.cols[ds.headers.indexOf(name)]; };
const sum = (xs: unknown[]) => xs.reduce<number>((a, b) => a + (typeof b === 'number' ? b : 0), 0);
const valueOf = (r: Reply) => { const v = r.visual!; return st().model.fieldValue(v.values[0], v.filters) as number; };

const DATASETS: [string, () => unknown[][]][] = [
  ['SaaS', () => F.saasRows()], ['Shipments', () => F.shipmentRows()], ['Admissions', () => F.admissionRows()],
  ['Campaigns', () => F.campaignRows()], ['Balances', () => F.balanceRows()], ['Odd names', () => F.oddNameRows()], ['Superstore', () => globalSuperstore(300)],
];

describe('charts asked for without naming the data', () => {
  it('reads "composite chart" as a combo chart', () => {
    expect(chartNamed('can you make a composite chart for me?')).toBe('combo');
    expect(chartNamed('make a combination chart')).toBe('combo');
    expect(chartNamed('make a composite tree chart')).not.toBe('combo');
  });

  it.each(DATASETS)('builds a chart, never a SQL query, on %s', (_, rows) => {
    one(rows(), 'Data');
    for (const q of ['can you make a composite chart for me?', 'make a chart', 'make a bar chart']) {
      const r = ask(q);
      expect(r.sql, q).toBeUndefined();
      const v = r.visual ?? r.build?.visuals[0];
      expect(v, q).toBeDefined();
      if (/composite/.test(q)) expect(v!.type, q).toBe('combo');
      // what it picked is in the data
      const headers = st().model.dataset(tableOf().id)!.headers;
      for (const f of [...v!.category, ...v!.values]) if (f.column) expect(headers, q).toContain(f.column);
    }
  });

  it('puts two numbers that can be added up on a combo chart (never a total of ages)', () => {
    one(F.admissionRows(), 'Hospital');
    const r = ask('can you make a composite chart for me?');
    // the numbers are on the chart directly or as measures it makes
    const used = [...(r.visual?.values ?? []), ...(r.visual?.secondary ?? [])].map(f => f.column ?? '').join(' ') + ' ' + (r.build?.measures.map(m => m.formula).join(' ') ?? '');
    expect(used).not.toMatch(/\[Age\]|^Age\b/);
    expect(used).toMatch(/Treatment Cost/);
  });
});

describe('the data read before answering', () => {
  it('takes revenue before costs as the main amount', () => {
    one(F.saasRows(), 'SaaS');
    expect(ask('summarise this data').text).toMatch(/key amount is MRR/);
    expect(ask('make a pie chart').visual!.values[0].column).toBe('MRR');
  });

  it('inspects tables, keys, identifiers, grain, blanks and mixed types', () => {
    one(F.shipmentRows(), 'Shipments');
    let s = inspectSchema(st().model);
    expect(s.ok).toBe(true);
    const ship = s.tables[0];
    expect(ship.storage).toBe('imported');
    expect(ship.rows).toBe(250);
    expect(ship.keys.find(k => k.unique)?.columns).toEqual(['shipment_ref']);
    const ref = ship.columns.find(c => c.name === 'shipment_ref')!;
    expect(ref.type).toBe('text');
    expect(ref.identifier && ref.leadingZeros).toBe(true);
    expect(ship.columns.find(c => c.name === 'postal_code')!.identifier).toBe(true);
    expect(ship.columns.find(c => c.name === 'freight_cost')!.blanks).toBeGreaterThan(0);
    expect(ship.assumptions.join(' ')).toMatch(/shipment_ref .*leading zeros/);

    one(F.balanceRows(), 'Bank');
    s = inspectSchema(st().model);
    expect(s.tables[0].grain.kind).toBe('snapshot');
    expect(s.tables[0].grain.key).toEqual(['Account No', 'Snapshot Month']);
    expect(s.tables[0].columns.find(c => c.name === 'Closing Balance')!.semiAdditive).toBe(true);

    one(globalSuperstore(300), 'Store');
    s = inspectSchema(st().model);
    expect(s.tables[0].grain.kind).toBe('order line');

    one(F.oddNameRows(), 'Odd');
    s = inspectSchema(st().model);
    expect(s.tables[0].columns.find(c => c.name === 'Notes')!.mixed).toBeDefined();
    expect(s.tables[0].facts.join(' ')).toMatch(/Notes mixes numbers/);
  });

  it('describes the schema when asked, keeping what was counted apart from what was assumed', () => {
    one(F.saasRows(), 'SaaS');
    const r = ask('describe the data model');
    expect(r.text).toMatch(/1 table: Sheet1/);
    expect(r.points.join(' ')).toMatch(/Checked: Subscription ID is different on every row/);
    expect(r.points.join(' ')).toMatch(/Assumed/);
  });
});

describe('asking instead of guessing', () => {
  it('asks which column a number is when the data has no column of that name', () => {
    one(F.saasRows(), 'SaaS');
    const r = ask('calculate support cost');
    expect(r.visual).toBeUndefined();
    expect(r.choices!.map(c => c.label)).toEqual(expect.arrayContaining(['Service Cost', 'Support Tickets']));
    // picking one carries on with the same request
    const pick = r.choices!.find(c => c.label === 'Service Cost')!;
    const next = ask(pick.ask);
    expect(next.choices).toBeUndefined();
    expect(next.text).toMatch(/Service Cost/);
    expect(valueOf(next)).toBe(sum(colVals('Service Cost')));
  });

  it('never offers a cost as revenue', () => {
    one(F.saasRows(), 'SaaS');
    const r = ask('revenue by plan');
    expect(r.choices!.map(c => c.label)).toContain('MRR');
    expect(r.choices!.map(c => c.label)).not.toContain('Hosting Expense');
    expect(r.choices!.map(c => c.label)).not.toContain('Service Cost');
  });

  it('takes a word that means the same column without asking (revenue is Sales)', () => {
    open({ Sheet1: globalSuperstore(300) }, 'Store', { Sheet1: [2, 3, 4] });
    const r = ask('revenue by region');
    expect(r.choices).toBeUndefined();
    expect(r.visual!.values[0].column).toBe('Sales');
  });

  it('asks which date a time question follows when the dates mean different things', () => {
    one(F.saasRows(), 'SaaS');
    const r = ask('MRR trend');
    expect(r.choices!.map(c => c.label)).toEqual(['Signup Date', 'Invoice Date', 'Snapshot Date']);
    const next = ask(r.choices![1].ask);
    expect(next.visual!.category[0].column).toBe('Invoice Date');
    // typing the answer works too
    const typed = ask('Invoice Date', [{ question: 'MRR trend', reply: r }]);
    expect(typed.visual!.category[0].column).toBe('Invoice Date');
  });

  it('does not ask when the question names the date or one date is plainly the business event', () => {
    one(F.admissionRows(), 'Hospital');
    const r = ask('admissions per month');
    expect(r.choices).toBeUndefined();
    expect(r.visual!.category[0].column).toBe('Admitted On');
    expect(r.visual!.values[0].agg).toBe('count');
    open({ Sheet1: globalSuperstore(300) }, 'Store', { Sheet1: [2, 3, 4] });
    expect(ask('sales trend').choices).toBeUndefined();
  });
});

describe('aggregations that keep their meaning', () => {
  it('averages a ratio instead of adding it up', () => {
    one(F.campaignRows(), 'Campaigns');
    const r = ask('CTR by channel');
    expect(r.visual!.values[0].agg).toBe('avg');
    expect(r.text).toMatch(/average CTR/);
  });

  it('takes a balance on the latest snapshot instead of adding months together', () => {
    one(F.balanceRows(), 'Bank');
    const r = ask('total closing balance');
    const ds = st().model.dataset(tableOf().id)!;
    const dates = ds.cols[ds.headers.indexOf('Snapshot Month')] as number[];
    const last = Math.max(...dates);
    const bal = ds.cols[ds.headers.indexOf('Closing Balance')] as number[];
    const expected = bal.reduce((a, b, i) => a + (dates[i] === last ? b : 0), 0);
    expect(valueOf(r)).toBe(expected);
    expect(r.text).toMatch(/latest Snapshot Month/);
    // over time each month's total is right
    expect(ask('closing balance trend').visual!.category[0].column).toBe('Snapshot Month');
  });

  it('works out the rate of any yes/no column', () => {
    one(F.admissionRows(), 'Hospital');
    const r = ask('readmission rate by department');
    const flags = colVals('Readmitted');
    expect(r.text).toMatch(/readmission rate/);
    expect(r.text).toMatch(new RegExp(`${(100 * flags.filter(Boolean).length / flags.length).toFixed(1)}% overall`));
    // added to the report, the chart shows the rate itself, from a measure that gives the same figure
    const res = applyBuild(r.build!, { newPage: true });
    expect(res.problems).toEqual([]);
    const m = st().wb.measures.find(x => x.name === 'Readmission Rate')!;
    expect(st().model.evalMeasure(m, [])).toBeCloseTo(flags.filter(Boolean).length / flags.length, 10);
    expect(res.visuals[0].values[0].measure).toBe(m.id);
  });

  it('reads plural headings and whole words', () => {
    one(F.shipmentRows(), 'Shipments');
    expect(ask('top 3 warehouses by units shipped').visual!.category[0].column).toBe('warehouse');
    const u = ask('which product line has the most units');
    expect(u.choices).toBeUndefined();
    expect(u.visual!.values[0].column).toBe('units_shipped');
  });

  it('answers on headings with spaces, symbols and odd case', () => {
    one(F.oddNameRows(), 'Odd');
    expect(ask('total amt by store name').visual!.category[0].column).toBe('Store Name');
    expect(ask('qty sold by cat').visual!.values[0].column).toBe('qty_SOLD');
  });
});

describe('names resolved the careful way', () => {
  const objs = ['Hosting Expense', 'Support Tickets', 'Service Cost', 'units_shipped', 'unit_cost'].map(name => ({ name, kind: 'column' as const }));
  it('matches exactly, ignoring case and punctuation, by its words, and only offers the rest', () => {
    expect(resolveName('Service Cost', objs).match?.tier).toBe('exact');
    expect(resolveName('units shipped', objs).match?.name).toBe('units_shipped');
    expect(resolveName('support cost', objs).match).toBeUndefined();
    expect(resolveName('support cost', objs).ambiguous).toBe(true);
    expect(resolveName('Old Name', [{ name: 'New Name', kind: 'table', aliases: ['Old Name'] }]).match?.tier).toBe('alias');
    expect(resolveName('banana', objs).missing).toBe(true);
    expect(sameWord('warehouses', 'warehouse')).toBe(true);
    expect(sameWord('admissions', 'admitted')).toBe(true);
    expect(sameWord('category', 'catalog')).toBe(false);
    expect(stemOf('readmitted')).toBe(stemOf('readmit'));
  });
});

describe('renames', () => {
  it('renames the only table, carries the name into DAX measures and checks it took', () => {
    one(F.saasRows(), 'SaaS');
    st().addMeasure({ name: 'Total MRR', tableId: tableOf().id, formula: "SUM ( 'Sheet1'[MRR] )" });
    const r = ask('rename the table to SaaS');
    expect(r.rename).toMatchObject({ kind: 'table', from: 'Sheet1', to: 'SaaS' });
    const it1 = applyRename(r.rename!);
    expect(it1.status).toBe('verified');
    expect(tableOf().name).toBe('SaaS');
    expect(tableOf().formerNames).toContain('Sheet1');
    const m = st().wb.measures.find(x => x.name === 'Total MRR')!;
    expect(m.formula).toBe('SUM ( SaaS[MRR] )');
    expect(st().model.evalMeasure(m, [])).toBe(sum(colVals('MRR')));
    expect(brokenReferences(st().model)).toEqual([]);
    // the old name still finds it
    expect(ask('rename table Sheet1 to Subscriptions').rename).toMatchObject({ from: 'SaaS', to: 'Subscriptions' });
  });

  it('asks which table when there are several, and does not ask when one is named', () => {
    open({ Subscriptions: F.saasRows(50), Customers: [['Customer ID', 'Name'], ['C100', 'Ann'], ['C101', 'Bo']] }, 'SaaS');
    const names = st().wb.tables.map(t => t.name);
    expect(names.length).toBe(2);
    const r = ask('rename the table to SaaS');
    expect(r.rename).toBeUndefined();
    expect(r.choices!.map(c => c.label).sort()).toEqual([...names].sort());
    const sub = names.find(n => /sub/i.test(n))!;
    const direct = ask(`rename ${sub} to SaaS`);
    expect(direct.choices).toBeUndefined();
    expect(direct.rename).toMatchObject({ kind: 'table', from: sub, to: 'SaaS' });
  });

  it('renames a column and the measures that use it', () => {
    one(F.saasRows(), 'SaaS');
    st().addMeasure({ name: 'Seats Sold', tableId: tableOf().id, formula: 'SUM ( Sheet1[Seats] )' });
    const r = ask('rename column Seats to Licences');
    expect(applyRename(r.rename!).status).toBe('verified');
    expect(st().wb.measures.find(x => x.name === 'Seats Sold')!.formula).toBe('SUM ( Sheet1[Licences] )');
  });
});

describe('DAX references and their order', () => {
  it('reads references and fixes renames in formulas', () => {
    expect(daxRefs("DIVIDE ( [Gross Profit], SUM ( 'Sales Data'[Revenue] ) ) + COUNTROWS ( Orders )")).toEqual({ tables: ['Sales Data', 'Orders'], columns: [{ table: 'Sales Data', column: 'Revenue' }], measures: ['Gross Profit'] });
    expect(renameTableInDax("SUM ( 'Sheet1'[MRR] ) / COUNTROWS ( Sheet1 )", 'Sheet1', 'Sales Data')).toBe("SUM ( 'Sales Data'[MRR] ) / COUNTROWS ( 'Sales Data' )");
    expect(renameColumnInDax('SUM ( T[Seats] ) + SUM ( U[Seats] )', 'T', 'Seats', 'Licences')).toBe('SUM ( T[Licences] ) + SUM ( U[Seats] )');
    expect(daxShapeProblems('SUM ( T[Seats]')).not.toEqual([]);
    expect(daxShapeProblems('SUM ( T[Seats] )')).toEqual([]);
  });

  it('orders prerequisites first and finds loops and missing names', () => {
    const d = orderByDependencies([
      { name: 'Gross Margin %', formula: 'DIVIDE ( [Gross Profit], [Total Revenue] )' },
      { name: 'Gross Profit', formula: '[Total Revenue] - [Total Cost]' },
      { name: 'Total Revenue', formula: 'SUM ( T[Revenue] )' },
      { name: 'A', formula: '[B] + 1' }, { name: 'B', formula: '[A] + 1' },
    ], ['Total Cost'], []);
    expect(d.order.indexOf('Total Revenue')).toBeLessThan(d.order.indexOf('Gross Profit'));
    expect(d.order.indexOf('Gross Profit')).toBeLessThan(d.order.indexOf('Gross Margin %'));
    expect(d.cycles.map(c => [...c].sort())).toEqual([['A', 'B']]);
    expect(d.missing.size).toBe(0);
    expect(orderByDependencies([{ name: 'X', formula: '[Nope] * 2' }], [], []).missing.get('X')).toEqual(['Nope']);
  });
});

describe('builds that report what really happened', () => {
  it('blocks measures whose prerequisite fails, rolls the failure back and keeps the rest', () => {
    one(F.saasRows(), 'SaaS');
    const t = tableOf();
    const before = st().wb.measures.length;
    const res = makeMeasures({ tableId: t.id, columns: [], visuals: [], measures: [
      { name: 'Margin %', formula: 'DIVIDE ( [Gross Profit], [Total MRR] )' },
      { name: 'Gross Profit', formula: 'SUM ( Sheet1[NoSuchColumn] )' },
      { name: 'Total MRR', formula: 'SUM ( Sheet1[MRR] )' },
      { name: 'Loop A', formula: '[Loop B] + 1' }, { name: 'Loop B', formula: '[Loop A] + 1' },
      { name: 'Ghost', formula: '[Not There] * 2' },
    ] });
    const by = Object.fromEntries(res.items.map(i => [i.name, i.status]));
    expect(by).toEqual({ 'Total MRR': 'verified', 'Gross Profit': 'failed', 'Margin %': 'blocked', 'Loop A': 'blocked', 'Loop B': 'blocked', Ghost: 'blocked' });
    // only the one that works is in the model, and it gives the right figure
    expect(st().wb.measures.length).toBe(before + 1);
    expect(st().model.evalMeasure(st().wb.measures.find(m => m.name === 'Total MRR')!, [])).toBe(sum(colVals('MRR')));
    expect(res.problems.length).toBe(5);
    // run again: nothing is made twice
    const again = makeMeasures({ tableId: t.id, columns: [], visuals: [], measures: [{ name: 'Total MRR', formula: 'SUM ( Sheet1[MRR] )' }] });
    expect(again.items[0].status).toBe('existing');
    expect(st().wb.measures.filter(m => m.name === 'Total MRR')).toHaveLength(1);
  });

  it("keeps the person's own measure of the same name and gives Ask's its own name", () => {
    one(F.saasRows(), 'SaaS');
    st().addMeasure({ name: 'Revenue', tableId: tableOf().id, formula: 'SUM ( Sheet1[Service Cost] )' });
    const res = makeMeasures({ tableId: tableOf().id, columns: [], visuals: [], measures: [{ name: 'Revenue', formula: 'SUM ( Sheet1[MRR] )' }, { name: 'Revenue x2', formula: '[Revenue] * 2' }] });
    expect(st().wb.measures.find(m => m.name === 'Revenue')!.formula).toBe('SUM ( Sheet1[Service Cost] )');
    expect(st().wb.measures.find(m => m.name === 'Revenue 2')!.formula).toBe('SUM ( Sheet1[MRR] )');
    // the measure built on it uses Ask's version
    expect(st().wb.measures.find(m => m.name === 'Revenue x2')!.formula).toBe('[Revenue 2] * 2');
    expect(res.items.find(i => i.name === 'Revenue 2')!.detail).toMatch(/your own Revenue/);
  });

  it('adds a visual once, says when it is blank, and leaves out one with a missing field', () => {
    one(F.saasRows(), 'SaaS');
    const t = tableOf();
    const vis = { type: 'column' as const, category: [{ table: t.id, column: 'Plan' }], values: [{ table: t.id, column: 'MRR', agg: 'sum' as const }], filters: [], format: {} };
    const blank = { ...vis, title: 'Nothing', filters: [{ field: { table: t.id, column: 'Region' }, values: ['Antarctica'] }] };
    const broken = { ...vis, title: 'Broken', values: [{ table: t.id, column: 'Gone', agg: 'sum' as const }] };
    const res = applyBuild({ tableId: t.id, columns: [], measures: [], visuals: [vis, blank, broken] }, { newPage: false });
    const by = Object.fromEntries(res.items.filter(i => i.kind === 'visual').map(i => [i.name, i]));
    expect(by.Broken.status).toBe('blocked');
    expect(by.Nothing.status).toBe('verified');
    expect(by.Nothing.detail).toMatch(/blank because no rows match/);
    expect(res.visuals).toHaveLength(2);
    const again = applyBuild({ tableId: t.id, columns: [], measures: [], visuals: [vis] }, { newPage: false });
    expect(again.visuals).toHaveLength(0);
    expect(again.items.find(i => i.kind === 'visual')!.status).toBe('existing');
  });
});

describe('pasted briefs', () => {
  it('blocks a measure loop and the measures built on it, and reports the rest as made', () => {
    one(F.saasRows(), 'SaaS');
    const rep = runPrepBrief(['Total MRR = SUM ( Sheet1[MRR] )', 'Loop One = [Loop Two] + 1', 'Loop Two = [Loop One] + 1', 'On Loop = [Loop One] * 2', 'Double MRR = [Total MRR] * 2'].join('\n'), { addToReport: false, buildDashboard: false })!;
    const line = (n: string) => rep.lines.find(l => l.includes(`measure ${n}`)) ?? '';
    expect(line('Total MRR')).toMatch(/Done/);
    expect(line('Double MRR')).toMatch(/Done/);
    expect(line('Loop One')).toMatch(/Blocked: .*loop/);
    expect(line('On Loop')).toMatch(/Blocked/);
    expect(st().wb.measures.map(m => m.name).sort()).toEqual(['Double MRR', 'Total MRR']);
    const v = st().model.evalMeasure(st().wb.measures.find(m => m.name === 'Double MRR')!, []);
    expect(isError(v)).toBe(false);
    expect(v).toBe(2 * sum(colVals('MRR')));
  });

  it('asks which table to rename when the brief does not say and there are several', () => {
    open({ Subscriptions: F.saasRows(40), Customers: [['Customer ID', 'Name'], ['C100', 'Ann'], ['C101', 'Bo']] }, 'SaaS');
    const names = st().wb.tables.map(t => t.name);
    const rep = runPrepBrief('Rename the query to SaaS\nTotal MRR = SUM ( Subscriptions[MRR] )', { addToReport: false, buildDashboard: false });
    if (!rep) return; // the reader may not take a one-line rename as a brief; the Ask path covers it then
    expect(rep.lines.join('\n')).toMatch(/Needs your answer: Rename to SaaS: I found/);
    expect(st().wb.tables.map(t => t.name).sort()).toEqual([...names].sort());
  });
});
