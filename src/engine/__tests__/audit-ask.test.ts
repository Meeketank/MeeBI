// Regression tests for the Ask problems found in the failure-point audit (A1–A20).
import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importCsv, mergeImport } from '../../io/importer';
import { converse } from '../assistant';

const open = (csv: string) => { useStore.getState().openWorkbook(mergeImport(createWorkbook('T'), importCsv(csv, 'T', 'dmy'), true)); return useStore.getState().model; };
const ask = (q: string) => converse(q, useStore.getState().model, { history: [] })!;

function orders(): string {
  const regions = ['East', 'West', 'North', 'South'], prods = ['Chair', 'Desk', 'Lamp', 'Phone', 'Pen'];
  let csv = 'Order ID,Order Date,Region,Product,Customer ID,Sales,Sales Target,Profit,Discount,Quantity\n';
  for (let i = 0; i < 40; i++) {
    const d = new Date(Date.UTC(2024, i % 12, 1 + (i % 27)));
    const date = `${String(d.getUTCDate()).padStart(2, '0')}/${String(d.getUTCMonth() + 1).padStart(2, '0')}/${d.getUTCFullYear() + (i >= 24 ? 1 : 0)}`;
    const sales = i === 5 ? 'N/A' : i === 6 ? '' : i === 7 ? '"1,200"' : String(100 + (i * 37) % 900);
    csv += `${5000 + i},${date},${regions[i % 4]},${prods[i % 5]},${1000 + (i % 13)},${sales},1000,${((i * 53) % 300) - 120},${(i % 4) * 5}%,${1 + (i % 5)}\n`;
  }
  return csv + csv.trim().split('\n').slice(-1)[0] + '\n';
}

describe('audit: Ask on an orders table', () => {
  it('counts customers instead of adding up their IDs (A1)', () => {
    open(orders());
    expect(ask('how many customers').text).toMatch(/13 different Customer IDs/);
    expect(ask('sum of customer id').text).toMatch(/identifier/);
  });
  it('honours "with no" (A2) and "first half" (A3)', () => {
    open(orders());
    expect(ask('count of orders with no sales').text).toMatch(/^2 of 41 rows/);
    expect(ask('total sales in the first half of 2024').text).toMatch(/H1 2024/);
  });
  it('compares two number columns side by side (A10)', () => {
    open(orders());
    expect(ask('compare sales vs target').text).toMatch(/Sales is 20,237 against total Sales Target of 41,000/);
  });
  it('gives one share for "what percent of orders have a discount" (A11)', () => {
    open(orders());
    expect(ask('what percent of orders have a discount').text).toMatch(/^75\.6% of orders/);
  });
  it('turns down gibberish, markup and delete commands (A13, A14)', () => {
    open(orders());
    expect(ask('asdkjh qwe').confidence).toBeLessThan(0.3);
    expect(ask('<script>alert(1)</script>').text).toMatch(/code or markup/);
    expect(ask('delete all rows').text).toMatch(/never deletes/);
    expect(ask('drop table orders').text).toMatch(/never deletes/);
  });
  it('says "last month" is counted from the data (A17), and notes skipped rows (A18) and copies (A19)', () => {
    open(orders());
    expect(ask('sales last month').points.join(' ')).toMatch(/latest date in the data/);
    const pts = ask('total sales').points.join(' ');
    expect(pts).toMatch(/no number in Sales/);
    expect(pts).toMatch(/exact copy/);
  });
  it('keeps conditions it already handled', () => {
    open(orders());
    { const r = ask('how many orders over 500'); expect(r.text).toMatch(/^There are 20 orders where Sales is above 500/); expect(r.points.join(' ')).toMatch(/different Order IDs/); }
    expect(ask('sales not in East').text).toMatch(/15,277/);
  });
  it('lowers confidence when words go unused (A20)', () => {
    open(orders());
    const r = ask('total sales zorblax');
    expect(r.confidence).toBeLessThan(0.75);
  });
});

describe('audit: Ask on small tables', () => {
  it('says there is no date to trend or forecast (A12)', () => {
    open('Name,Score\nA,10\nB,20\n');
    expect(ask('trend of score over time').text).toMatch(/no date or period/);
    expect(ask('forecast score next year').text).toMatch(/no date or period/);
  });
  it('lists the names above average (A6)', () => {
    open('Name,Score\nA,10\nB,20\n');
    expect(ask('names with score above average').text).toMatch(/above the average of 15: B \(20\)/);
  });
  it('compares years held in a Year column (A4, A5)', () => {
    open('Dept,Profit,Margin,Year\nA,100,10%,2023\nB,-80,-5%,2023\nC,30,50%,2023\nA,50,10%,2024\nB,-200,-50%,2024\nC,0,0%,2024\n');
    expect(ask('profit growth from 2023 to 2024').text).toMatch(/50 in 2023 to -150 in 2024/);
    expect(ask('which dept grew the most').text).toMatch(/No Dept grew/);
  });
  it('does not add or plainly average percentages (A7, A8)', () => {
    open('Dept,Profit,Margin,Year\nA,100,10%,2023\nB,-80,-5%,2023\nC,30,50%,2023\nA,50,10%,2024\nB,-200,-50%,2024\nC,0,0%,2024\n');
    expect(ask('total margin').text).toMatch(/cannot be added up/);
    expect(ask('average margin').points.join(' ')).toMatch(/counts every row the same/);
    open('Dept,Revenue,Profit,Margin\nA,100,10,10%\nB,300,60,20%\nC,100,30,30%\n');
    expect(ask('average margin').text).toMatch(/Overall Margin is 20%/);
  });
  it('leaves out shares of a total that crosses zero (A9)', () => {
    open('Dept,Profit\nA,150\nB,-280\nC,30\n');
    const r = ask('share of profit by dept');
    expect(r.text).not.toMatch(/-?\d+% of the total/);
    expect(r.points.join(' ')).toMatch(/below zero/);
  });
  it('does not count subtotal lines (A15) and fills merged labels (A16)', () => {
    open('Region,Product,Sales\nEast,A,10\nEast,B,20\nEast Total,,30\nWest,A,5\nWest,B,5\nWest Total,,10\nGrand Total,,40\n');
    expect(ask('total sales').text).toMatch(/Sales is 40\b/);
  });
});
