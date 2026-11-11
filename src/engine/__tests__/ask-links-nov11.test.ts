// Ask links to the rest of MeeBI: a request for a part of the app gets a button that opens it, sheet
// changes go to Macros, and "which X are declining", new customers, retention and moving averages
// are worked out from the rows.

import { describe, it, expect, beforeAll } from 'vitest';
import { readFileSync } from 'fs';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importCsv, mergeImport } from '../../io/importer';
import { converse } from '../assistant';

const st = () => useStore.getState();
const ask = (q: string) => converse(q, st().model, { history: [] })!;

function sales(): string {
  // customers 0-29 buy every year; 30-39 stop after 2024; 40-49 start in 2025; East falls in 2025
  let csv = 'Order ID,Order Date,Region,Customer Name,Sales\n';
  let id = 0;
  for (const y of [2024, 2025]) {
    for (let c = 0; c < 50; c++) {
      if (y === 2024 && c >= 40) continue;
      if (y === 2025 && c >= 30 && c < 40) continue;
      for (let m = 1; m <= 12; m += 3) {
        const region = ['East', 'West', 'North', 'South'][c % 4];
        const amt = 100 + c + (region === 'East' && y === 2025 ? -60 : 0) + (region === 'West' && y === 2025 ? 40 : 0);
        csv += `O${id++},${y}-${String(m).padStart(2, '0')}-15,${region},Cust ${c},${amt}\n`;
      }
    }
  }
  return csv;
}

describe('requests for a part of the app', () => {
  beforeAll(() => { st().openWorkbook(mergeImport(createWorkbook('Links'), importCsv(sales(), 'Orders', 'ymd'), true)); });

  it('opens dashboards, Autopilot, reports, cleaning, pivots and insights', () => {
    const cmd = (q: string) => ask(q).open?.map(o => o.command);
    expect(cmd('Auto-build dashboards')).toEqual(['autopilot', 'recommend']);
    expect(cmd('build a dashboard')).toEqual(['recommend', 'autopilot']);
    expect(cmd('kpi cards')).toEqual(['recommend', 'autopilot']);
    expect(cmd('make a report')).toEqual(['recommend', 'print:consolidated', 'paginated']);
    expect(cmd('clean my data')).toEqual(['doctor', 'dataFixer']);
    expect(cmd('make a pivot table')).toEqual(['view:pivot']);
    expect(cmd('show insights')).toEqual(['insights', 'anomalies']);
    expect(cmd('export to excel')).toEqual(['export']);
    expect(cmd('download as pdf')).toEqual(['print:sheet', 'print:consolidated']);
    expect(cmd('export to power bi')).toEqual(['export:pbi']);
  });

  it('leaves real questions alone', () => {
    expect(ask('create dashboard for sales').open).toBeUndefined();
    expect(ask('pivot sales by region').open).toBeUndefined();
    expect(ask('total sales by region').open).toBeUndefined();
  });

  it('every button names a command the app has', () => {
    const src = readFileSync('src/ui/shell/CommandPalette.tsx', 'utf8');
    const ids = ['autopilot', 'recommend', 'print:consolidated', 'paginated', 'doctor', 'dataFixer', 'view:pivot', 'insights', 'anomalies', 'export', 'print:sheet', 'export:pbi', 'export:ods', 'save', 'save-encrypted'];
    for (const id of ids) expect(src).toContain(`id: '${id}'`);
  });

  it('sends sort and filter to Macros', () => {
    const s = ask('sort by sales descending');
    expect(s.macro).toBe('sort by sales descending');
    expect(s.text).not.toMatch(/highest total/);
    expect(ask('filter region east').macro).toBe('filter region east');
  });
});

describe('who is going up or down', () => {
  beforeAll(() => { st().openWorkbook(mergeImport(createWorkbook('Links'), importCsv(sales(), 'Orders', 'ymd'), true)); });

  it('lists the customers and regions that fell or rose', () => {
    const d = ask('which customers are declining');
    expect(d.text).toMatch(/^\d+ of 50 customers have lower Sales, comparing 1 January to 15 October 2025 against the same days of 2024/);
    expect(d.points.join(' ')).toMatch(/10 of them had none at all in 2025/);
    expect(ask('customers with falling sales').text).toMatch(/customers have lower Sales/);
    expect(ask('which regions are growing').text).toMatch(/^1 of 4 regions has higher Sales.*West/);
    expect(ask('declining regions').text).toMatch(/^3 of 4 regions have lower Sales.*The biggest drop: East 4,720 to 2,736 \(down 42%\)/);
  });

  it('says when the data has no such column', () => {
    expect(ask('which products are declining').text).toBe('There is no product column in this data, so I cannot tell which products are declining.');
  });

  it('counts new customers and retention', () => {
    expect(ask('new customers this year').text).toBe('10 new customers bought for the first time in 2025, 25% of the 40 who bought that year.');
    expect(ask('customer retention').text).toBe('75% of the 40 customers who bought in 2024 bought again in 2025 (30 kept, 10 did not come back).');
  });

  it('works out a moving average by month', () => {
    const r = ask('3 month moving average of sales');
    expect(r.text).toMatch(/^The 3-month moving average of Sales is [\d,.]+ in Oct 2025, against [\d,.]+ a year before/);
    expect(r.visual?.type).toBe('line');
  });
});
