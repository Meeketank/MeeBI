import { describe, expect, it } from 'vitest';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { useStore } from '../../store/store';
import { workbookContext } from '../taskPlan/context';
import { validateTaskPlan } from '../taskPlan/validate';
import { executeTaskPlan } from '../taskPlan/execute';
import { type TaskPlan } from '../taskPlan/contracts';
import { evaluateArithmetic } from '../taskPlan/arithmetic';

function open(name = 'Subscriptions') {
  let wb = createWorkbook('Neural evaluation');
  const sh = createSheet(name, [['Record ID', 'Region', 'Revenue', 'Cost', 'Profit', 'Churn Date'], [1, 'East', 100, 40, 60, null], [2, 'West', 200, 70, 130, null], [3, 'East', 150, 50, 99, 45000]]);
  wb = { ...wb, sheets: [sh], tables: [] };
  wb = createTable(wb, sh.id, { r1: 0, c1: 0, r2: 3, c2: 5 }, name).wb;
  useStore.getState().openWorkbook(wb);
  return workbookContext(useStore.getState().model);
}
const plan = (steps: TaskPlan['steps']): TaskPlan => ({ version: 1, summary: 'Requested tasks', clarifications: [], steps });
const query = (name = 'Subscriptions') => ({ table: name, groupBy: ['Region'], metrics: [{ column: 'Revenue', aggregation: 'sum' as const }], filters: [] });

describe('local task plan validation and execution', () => {
  it('calculates the same answer and chart, then performs a schema-grounded edit in one plan', async () => {
    const ctx = open();
    const p = plan([
      { id: 'q', kind: 'query', dependsOn: [], query: query() },
      { id: 'c', kind: 'chart', dependsOn: ['q'], query: query(), chartType: 'bar', title: 'Revenue by region' },
      { id: 'r', kind: 'prepare', dependsOn: ['c'], action: { kind: 'rename', from: 'Subscriptions', to: 'Billing' } },
    ]);
    expect(validateTaskPlan(p, ctx).problems).toEqual([]);
    const result = await executeTaskPlan(p, ctx);
    expect(result.outcomes.map(o => o.status)).toEqual(['done', 'done', 'done']);
    expect(result.outcomes[0].evidence?.join(' ')).toContain('Totals: 450');
    expect(result.outcomes[0].evidence?.join(' ')).toContain('East: 250');
    expect(useStore.getState().wb.tables[0].name).toBe('Billing');
    expect(useStore.getState().wb.reports.flatMap(r => r.pages.flatMap(p => p.visuals)).some(v => v.title === 'Revenue by region')).toBe(true);
    useStore.getState().undo();
    expect(useStore.getState().wb.tables[0].name).toBe('Subscriptions');
    expect(useStore.getState().wb.reports).toHaveLength(0);
  });
  it('runs a subscription-month brief with a renamed table, calendar, relationship and base DAX', async () => {
    const serial = (y: number, m: number, d: number) => (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000;
    let wb = createWorkbook('Recurring revenue');
    const sh = createSheet('Ledger', [
      ['Record ID', 'Subscription ID', 'Customer ID', 'Period Date', 'List Revenue', 'Discount %', 'Net Revenue', 'Service Cost', 'Support Cost', 'Gross Profit', 'Churn Date', 'Avg Resolution Hours'],
      [1, 'S1', 'C1', serial(2023, 1, 1), 100, 0.1, 90, 30, 5, 55, null, null],
      [2, 'S1', 'C1', serial(2023, 2, 1), 200, 0.1, 180, 40, 10, 130, null, 2],
    ]);
    wb = createTable({ ...wb, sheets: [sh], tables: [] }, sh.id, { r1: 0, c1: 0, r2: 2, c2: 11 }, 'Ledger').wb;
    useStore.getState().openWorkbook(wb);
    const ctx = workbookContext(useStore.getState().model);
    const actions: TaskPlan['steps'] = [
      { id: 'load', dependsOn: [], kind: 'prepare', action: { kind: 'load', source: 'Ledger' } },
      { id: 'rename', dependsOn: ['load'], kind: 'prepare', action: { kind: 'rename', from: 'Ledger', to: 'Billing' } },
      { id: 'types', dependsOn: ['rename'], kind: 'prepare', action: { kind: 'types', columns: 'Period Date, Churn Date', type: 'date', label: 'Date' } },
      { id: 'calendar', dependsOn: ['types'], kind: 'prepare', action: { kind: 'table', name: 'Dates', dax: 'ADDCOLUMNS(CALENDAR(DATE(2023,1,1), DATE(2025,12,31)), "Year", YEAR([Date]), "Month No", MONTH([Date]), "Month", FORMAT([Date], "MMM"))' }, outputColumns: ['Date', 'Year', 'Month No', 'Month'] },
      { id: 'mark', dependsOn: ['calendar'], kind: 'prepare', action: { kind: 'markDate', table: 'Dates', column: 'Date' } },
      { id: 'link', dependsOn: ['mark'], kind: 'prepare', action: { kind: 'relate', a: 'Billing[Period Date]', b: 'Dates[Date]' } },
      ...[
        ['Total Revenue', 'SUM(Billing[Net Revenue])'], ['Gross Profit', 'SUM(Billing[Gross Profit])'],
        ['Gross Margin %', 'DIVIDE([Gross Profit], [Total Revenue])'], ['Subscription Months', 'COUNTROWS(Billing)'],
        ['Unique Subscriptions', 'DISTINCTCOUNT(Billing[Subscription ID])'], ['Unique Customers', 'DISTINCTCOUNT(Billing[Customer ID])'],
      ].map(([name, dax], i) => ({ id: 'm' + i, dependsOn: [i ? 'm' + (i - 1) : 'link'], kind: 'prepare' as const, action: { kind: 'measure' as const, name, dax } })),
      { id: 'q', dependsOn: ['m5'], kind: 'query', query: { table: 'Billing', groupBy: [], filters: [], metrics: [{ measure: 'Total Revenue' }, { measure: 'Subscription Months' }, { measure: 'Unique Subscriptions' }, { measure: 'Unique Customers' }] } },
    ];
    expect(validateTaskPlan(plan(actions), ctx).problems).toEqual([]);
    const result = await executeTaskPlan(plan(actions), ctx);
    expect(result.outcomes.filter(o => o.status !== 'done')).toEqual([]);
    expect(result.outcomes.at(-1)?.evidence?.join(' ')).toContain('Totals: 270 | 2 | 1 | 1');
    const state = useStore.getState(), dates = state.wb.tables.find(t => t.name === 'Dates')!;
    expect(state.model.dataset(dates.id)?.rowCount).toBe(1096);
    expect(dates.dateTable?.column).toBe('Date');
    expect(state.wb.relationships).toHaveLength(1);
    expect(state.wb.sheets[0].rows[1][10]).toBeNull();
    expect(state.wb.sheets[0].rows[1][11]).toBeNull();
  });
  it('rejects hallucinated names, unsafe identifier sums, unknown tools and forward dependencies', () => {
    const ctx = open();
    for (const bad of [
      plan([{ id: 'q', kind: 'query', dependsOn: [], query: { ...query(), table: 'Absent' } }]),
      plan([{ id: 'q', kind: 'query', dependsOn: [], query: { ...query(), metrics: [{ column: 'Record ID', aggregation: 'sum' }] } }]),
      plan([{ id: 'q', kind: 'query', dependsOn: ['later'], query: query() }]),
      { ...plan([]), steps: [{ id: 'x', kind: 'shell', dependsOn: [], command: 'anything' }] },
    ]) expect(validateTaskPlan(bad, ctx).plan).toBeUndefined();
  });
  it('checks references against earlier renames instead of dataset-specific names', async () => {
    const ctx = open('Ledger');
    const p = plan([
      { id: 'r', kind: 'prepare', dependsOn: [], action: { kind: 'rename', from: 'Ledger', to: 'Billing' } },
      { id: 'q', kind: 'query', dependsOn: ['r'], query: query('Billing') },
    ]);
    const result = await executeTaskPlan(p, ctx);
    expect(result.outcomes.every(o => o.status === 'done')).toBe(true);
    expect(result.outcomes[1].evidence?.join(' ')).toContain('Totals: 450');
  });
  it('rolls back earlier edits when a later DAX step fails', async () => {
    const ctx = open(), before = useStore.getState().wb;
    const p = plan([
      { id: 'r', kind: 'prepare', dependsOn: [], action: { kind: 'rename', from: 'Subscriptions', to: 'Billing' } },
      { id: 'l', kind: 'prepare', dependsOn: ['r'], action: { kind: 'load', source: 'Billing' } },
      { id: 'm', kind: 'prepare', dependsOn: ['l'], action: { kind: 'measure', name: 'Bad', dax: 'NOTAFUNCTION(Billing[Revenue])' } },
    ]);
    const result = await executeTaskPlan(p, ctx);
    expect(result.changed).toBe(false);
    expect(result.outcomes.some(o => o.status === 'failed')).toBe(true);
    expect(useStore.getState().wb).toBe(before);
  });
  it('preserves blanks and checks arbitrary arithmetic identities with tolerance', async () => {
    const ctx = open();
    const p = plan([
      { id: 'p', kind: 'profile', dependsOn: [], table: 'Subscriptions', columns: ['Churn Date'] },
      { id: 'v', kind: 'verify', dependsOn: [], table: 'Subscriptions', actual: 'Profit', expected: { op: 'subtract', left: { column: 'Revenue' }, right: { column: 'Cost' } }, tolerance: 0.01 },
    ]);
    const result = await executeTaskPlan(p, ctx);
    expect(result.outcomes[0].evidence?.join(' ')).toContain('2 blank of 3');
    expect(result.outcomes[1].detail).toContain('1 mismatches among 3');
    expect(useStore.getState().wb.sheets[0].rows[1][5]).toBeNull();
  });
  it('blocks stale proposals and clarification plans before mutations', async () => {
    const ctx = open(), wb = useStore.getState().wb;
    const p = plan([{ id: 'q', kind: 'query', dependsOn: [], query: query() }]);
    useStore.getState().renameTable(useStore.getState().wb.tables[0].id, 'New');
    await expect(executeTaskPlan(p, ctx, { workbook: wb })).rejects.toThrow('changed');
    const fresh = open();
    await expect(executeTaskPlan({ ...p, clarifications: ['Which revenue?'] }, fresh)).rejects.toThrow('clarification');
  });
  it('keeps missing arithmetic missing and rejects executable expression payloads', () => {
    expect(evaluateArithmetic({ op: 'divide', left: { number: 1 }, right: { number: 0 } }, () => 0)).toBeNull();
    expect(evaluateArithmetic({ column: 'Absent' }, () => null)).toBeNull();
    const ctx = open();
    expect(validateTaskPlan(plan([{ id: 'v', kind: 'verify', dependsOn: [], table: 'Subscriptions', actual: 'Profit', expected: { code: 'eval()' } as never, tolerance: 0 }]), ctx).plan).toBeUndefined();
  });
});

