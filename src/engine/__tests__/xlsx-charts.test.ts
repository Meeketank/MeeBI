import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { createWorkbook, createSheet } from '../workbook';
import { CalcEngine } from '../calc';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet } from '../../io/importer';
import { excelKind, parseChartXml, splitRef, pixelToCell } from '../../io/xlsxCharts';
import type { SheetChart, SheetChartType, Workbook } from '../types';

export function book(): Workbook {
  const wb = createWorkbook('charts');
  const sh = createSheet('Sales data', [
    ['Month', 'North', 'South', 'West'],
    ['Jan', 120, 80, 30],
    ['Feb', 140, 95, 42],
    ['Mar', 160, 70, 55],
    ['Apr', 150, 110, 61],
  ]);
  const xy = createSheet('XY', [['Height', 'Weight', 'Age'], [150, 50, 20], [160, 58, 30], [170, 66, 40], [180, 80, 50]]);
  const list = createSheet('List', [['Region', 'Amount'], ['East', 5], ['West', 7], ['East', 3], ['North', 2], ['West', 1]]);
  const rg = { r1: 0, c1: 0, r2: 4, c2: 3 };
  const base = (id: string, type: SheetChartType, extra: Partial<SheetChart> = {}): SheetChart => ({ id, type, source: { sheetId: sh.id, range: rg }, x: 300, y: 20, w: 480, h: 300, ...extra });
  sh.charts = [
    base('c1', 'column', { title: 'Sales by month', xTitle: 'Month', yTitle: 'Units', legend: 'bottom', dataLabels: true, colors: ['#ff0000', '#00ff00', '#0000ff'] }),
    base('c2', 'percentBar', { y: 340 }),
    base('c3', 'smoothLine', { y: 660, legend: 'top' }),
    base('c4', 'pie', { y: 980, title: 'Share' }),
    base('c5', 'combo', { y: 1300 }),
    base('c6', 'stackedArea', { y: 1620, noGridlines: true }),
    base('c7', 'treemap', { y: 1940 }),
  ];
  xy.charts = [{ id: 'c8', type: 'scatter', source: { sheetId: xy.id, range: { r1: 0, c1: 0, r2: 4, c2: 1 } }, x: 200, y: 10, w: 400, h: 260, trendline: true, xTitle: 'Height', yTitle: 'Weight' }];
  // a chart built from fields: count of rows per region
  list.charts = [{ id: 'c9', type: 'donut', source: { sheetId: list.id, range: { r1: 0, c1: 0, r2: 5, c2: 1 } }, summarize: { by: 0, value: 1, fn: 'sum' }, x: 200, y: 10, w: 360, h: 260, title: 'Amount by region' }];
  return { ...wb, sheets: [sh, xy, list] };
}

async function exported(wb: Workbook) {
  const blob = await exportXlsx(wb, new CalcEngine(wb));
  const buf = new Uint8Array(await blob.arrayBuffer());
  return { buf, zip: await JSZip.loadAsync(buf) };
}

describe('native Excel charts', () => {
  it('maps every MeeBI chart type to an Excel chart', () => {
    const types: SheetChartType[] = ['column', 'stackedColumn', 'percentColumn', 'bar', 'stackedBar', 'percentBar', 'line', 'lineMarkers', 'smoothLine', 'stackedLine', 'stepLine', 'area', 'stackedArea', 'percentArea', 'combo', 'comboArea', 'pie', 'donut', 'halfDonut', 'polarArea', 'sunburst', 'treemap', 'scatter', 'scatterLines', 'bubble', 'radar', 'filledRadar', 'histogram', 'pareto', 'boxWhisker', 'waterfall', 'funnel', 'stock', 'gauge', 'kpi', 'heatmap'];
    for (const t of types) expect(excelKind(t).family).toBeTruthy();
  });

  it('writes chart parts that point at the sheet cells', async () => {
    const { zip } = await exported(book());
    const charts = Object.keys(zip.files).filter(f => /^xl\/charts\/chart\d+\.xml$/.test(f));
    expect(charts.length).toBe(9);
    const ct = await zip.file('[Content_Types].xml')!.async('string');
    for (const c of charts) expect(ct).toContain(`PartName="/${c}"`);
    const all = await Promise.all(charts.map(c => zip.file(c)!.async('string')));
    const first = all.find(x => x.includes('Sales by month'))!;
    expect(first).toContain('<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>');
    expect(first).toContain("<c:f>'Sales data'!$B$2:$B$5</c:f>");
    expect(first).toContain("<c:f>'Sales data'!$A$2:$A$5</c:f>");
    expect(first).toContain("<c:f>'Sales data'!$B$1</c:f>");
    expect(first).toContain('<a:srgbClr val="FF0000"/>');
    expect(first).toContain('<c:showVal val="1"/>');
    expect(first).toContain('<c:legendPos val="b"/>');
    expect(first).toContain('>Units</a:t>');
    expect(all.some(x => x.includes('<c:grouping val="percentStacked"/>') && x.includes('<c:barDir val="bar"/>'))).toBe(true);
    expect(all.some(x => x.includes('<c:pieChart>'))).toBe(true);
    expect(all.some(x => x.includes('<c:barChart>') && x.includes('<c:lineChart>'))).toBe(true);
    expect(all.some(x => x.includes('<c:scatterChart>') && x.includes('<c:trendline>') && x.includes('<c:xVal>'))).toBe(true);
    // the summary chart points at the hidden chart data sheet
    const donut = all.find(x => x.includes('<c:doughnutChart>'))!;
    expect(donut).toContain("'Chart data'!$A$2:$A$4");
    const wbXml = await zip.file('xl/workbook.xml')!.async('string');
    expect(wbXml).toMatch(/name="Chart data"[^>]*state="hidden"|state="hidden"[^>]*name="Chart data"/);
    // each sheet with charts has a drawing that holds the chart frames
    const s1 = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(s1).toMatch(/<drawing r:id="[^"]+"\/>/);
    const drawing = Object.keys(zip.files).find(f => /^xl\/drawings\/drawing\d+\.xml$/.test(f))!;
    expect((await zip.file(drawing)!.async('string')).match(/<c:chart /g)?.length).toBeGreaterThan(0);
  });

  it('opens in ExcelJS and comes back as sheet charts', async () => {
    const wb = book();
    const { buf } = await exported(wb);
    const mod = await import('exceljs');
    const ExcelJS = (mod as unknown as { default?: typeof mod }).default ?? mod;
    const x = new ExcelJS.Workbook();
    await x.xlsx.load(buf as unknown as ArrayBuffer);
    expect(x.getWorksheet('Sales data')!.getCell('B2').value).toBe(120);

    const res = importSpreadsheet(buf);
    const sales = res.sheets.find(s => s.name === 'Sales data')!;
    expect(sales.charts?.length).toBe(7);
    const c1 = sales.charts!.find(c => c.title === 'Sales by month')!;
    expect(c1).toMatchObject({ type: 'column', xTitle: 'Month', yTitle: 'Units', legend: 'bottom', dataLabels: true, source: { sheetId: sales.id, range: { r1: 0, c1: 0, r2: 4, c2: 3 } } });
    expect(c1.colors?.slice(0, 3)).toEqual(['#ff0000', '#00ff00', '#0000ff']);
    // it stays over the same cells (column widths may differ after import)
    const was = pixelToCell(wb.sheets[0], 300, 20), now = pixelToCell(sales, c1.x, c1.y);
    expect([now.col, now.row]).toEqual([was.col, was.row]);
    const wasEnd = pixelToCell(wb.sheets[0], 780, 320), nowEnd = pixelToCell(sales, c1.x + c1.w, c1.y + c1.h);
    expect([nowEnd.col, nowEnd.row]).toEqual([wasEnd.col, wasEnd.row]);
    const types = sales.charts!.map(c => c.type);
    expect(types).toEqual(expect.arrayContaining(['column', 'percentBar', 'smoothLine', 'pie', 'combo', 'stackedArea']));
    expect(sales.charts!.find(c => c.type === 'stackedArea')!.noGridlines).toBe(true);
    expect(sales.charts!.find(c => c.type === 'smoothLine')!.legend).toBe('top');
    const xy = res.sheets.find(s => s.name === 'XY')!;
    expect(xy.charts![0]).toMatchObject({ type: 'scatter', trendline: true, xTitle: 'Height', yTitle: 'Weight', source: { range: { r1: 0, c1: 0, r2: 4, c2: 1 } } });
    const list = res.sheets.find(s => s.name === 'List')!;
    const helper = res.sheets.find(s => s.name === 'Chart data')!;
    expect(helper.hidden).toBe(true);
    expect(list.charts![0]).toMatchObject({ type: 'donut', title: 'Amount by region', source: { sheetId: helper.id } });
    // the summary numbers: West 8, East 8, North 2
    expect(helper.rows.slice(1, 4).map(r => r[1]).sort()).toEqual([2, 8, 8]);
  });

  it('reads chart XML written by Excel', () => {
    const xml = `<?xml version="1.0"?><c:chartSpace xmlns:c="x" xmlns:a="y"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Revenue</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:layout/>
      <c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$C$1</c:f></c:strRef></c:tx><c:spPr><a:ln><a:solidFill><a:srgbClr val="70AD47"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="circle"/></c:marker>
      <c:cat><c:strRef><c:f>Sheet1!$A$2:$A$9</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$C$2:$C$9</c:f></c:numRef></c:val><c:smooth val="0"/></c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart>
      <c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/><c:majorGridlines/></c:valAx></c:plotArea><c:legend><c:legendPos val="r"/></c:legend></c:chart></c:chartSpace>`;
    const rc = parseChartXml(xml)!;
    expect(rc.chart).toMatchObject({ type: 'lineMarkers', title: 'Revenue', legend: 'right', colors: ['#70ad47'] });
    expect(rc.refs).toEqual(['Sheet1!$A$2:$A$9', 'Sheet1!$C$2:$C$9', 'Sheet1!$C$1']);
    expect(splitRef("'It''s'!$A$1:$B$2")).toEqual({ sheet: "It's", range: { r1: 0, c1: 0, r2: 1, c2: 1 } });
  });
});
