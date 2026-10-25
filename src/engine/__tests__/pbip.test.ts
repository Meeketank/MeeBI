import { describe, it, expect } from 'vitest';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { createSheet, createTable } from '../workbook';
import { calendarRows } from '../calendar';
import { dateToSerial } from '../values';
import { buildPowerBiProject, PBI_VISUAL } from '../../io/powerbi';
import { validatePbip, parseTmdl, daxRefs } from '../../io/pbiValidate';
import { TmdlWriter, tmdlName } from '../../io/tmdl';
import type { Workbook, Visual, FieldRef, VisualType, Report } from '../types';
import type { ZipEntry } from '../../io/zip';

const text = (e: ZipEntry) => (typeof e.data === 'string' ? e.data : new TextDecoder().decode(e.data));

/** The sample workbook plus a calendar, a calculation group, a query, a role and harder measures. */
function richWorkbook(): Workbook {
  let wb = sampleWorkbook();
  const cal = createSheet('Calendar', calendarRows(dateToSerial(2024, 1, 1), dateToSerial(2025, 12, 31), 4));
  const summary = createSheet('Region summary', [['Region', 'Revenue'], ['North', 1], ['South', 2]]);
  wb = { ...wb, sheets: [...wb.sheets, cal, summary] };
  const ct = createTable(wb, cal.id, { r1: 0, c1: 0, r2: cal.rows.length - 1, c2: 11 }, 'Calendar');
  wb = { ...ct.wb, tables: ct.wb.tables.map(t => (t.id === ct.table.id ? { ...t, dateTable: { column: 'Date', fiscalYearStart: 4 } } : t)) };
  const rt = createTable(wb, summary.id, { r1: 0, c1: 0, r2: 2, c2: 1 }, 'Region summary');
  wb = rt.wb;
  const [S, C, , K] = wb.tables;
  wb.relationships = [...wb.relationships, { id: 'rcal', fromTable: S.id, fromColumn: 'Date', toTable: K.id, toColumn: 'Date', active: true }];
  wb.measures = [
    ...wb.measures,
    { id: 'm-east', name: 'East share', tableId: S.id, formula: 'IFERROR(SUMIFS(Sales[Revenue],Sales[Units],">5")/SUM(Sales[Revenue]),0)', format: '0.0%', folder: 'Shares / Regions', description: 'Revenue from big orders' },
    { id: 'm-ytd', name: 'Revenue YTD', tableId: S.id, formula: 'TOTALYTD([Total Revenue], Calendar[Date], "03-31")', format: '#,##0' },
    { id: 'm-let', name: 'Margin band', tableId: S.id, formula: 'VAR r = [Total Revenue] RETURN IF(r > 100000, "High", "Low")' },
  ];
  wb.calcGroups = [{ id: 'cg', name: 'Time Calcs', items: [
    { id: 'ci-cur', name: 'Current', formula: 'SELECTEDMEASURE()' },
    { id: 'ci-py', name: 'Prior year', formula: 'CALCULATE(SELECTEDMEASURE(), SAMEPERIODLASTYEAR(Calendar[Date]))' },
    { id: 'ci-yoy', name: 'YoY %', formula: 'DIVIDE(SELECTEDMEASURE() - CALCULATE(SELECTEDMEASURE(), SAMEPERIODLASTYEAR(Calendar[Date])), CALCULATE(SELECTEDMEASURE(), SAMEPERIODLASTYEAR(Calendar[Date])))', format: '0.0%' },
  ] }];
  wb.queries = [{
    id: 'q1', name: 'Region summary', tableId: rt.table.id, source: { kind: 'table', table: 'Sales' },
    steps: [
      { kind: 'merge', table: 'Customers', leftKey: 'CustomerID', rightKey: 'CustomerID', join: 'left', columns: ['Region'] },
      { kind: 'filterRows', column: 'Units', op: 'gt', value: '0' },
      { kind: 'groupBy', keys: ['Region'], aggs: [{ column: 'Revenue', agg: 'sum', as: 'Revenue' }] },
      { kind: 'changeType', column: 'Revenue', to: 'number' },
    ],
  }];
  (wb as unknown as { roles: unknown }).roles = [{ name: 'East only', filters: [{ tableId: C.id, formula: '[Region] = "East"' }] }];
  return wb;
}

/** One page holding one visual of every type MeeBI has, plus filters and a drillthrough page. */
function everyVisualReport(wb: Workbook): Report {
  const [S, C, P, K] = wb.tables;
  const f = (table: string, column: string, extra: Partial<FieldRef> = {}): FieldRef => ({ table, column, ...extra });
  const rev: FieldRef = { measure: wb.measures[0].id };
  const types = Object.keys(PBI_VISUAL).filter(t => !/^(image|button|bubble|bubbleMap|percentBar|stackedArea|choropleth|shapeMap|azureMap)$/.test(t)) as VisualType[];
  const visuals: Visual[] = types.map((type, i) => ({
    id: `v${i}`, type, title: `${type} visual`, layout: { x: (i % 3) * 4, y: Math.floor(i / 3) * 4, w: 4, h: 4 },
    category: [f(P.id, 'Category'), f(C.id, 'Region')].slice(0, type === 'matrix' || type === 'decomposition' ? 2 : 1),
    values: type === 'scatter' ? [rev, f(S.id, 'Units', { agg: 'avg' })] : [rev],
    secondary: type === 'combo' || type === 'gauge' || type === 'kpi' ? [{ measure: wb.measures[1].id }] : undefined,
    series: type === 'stackedColumn' ? f(C.id, 'Segment') : undefined,
    filters: [{ field: f(C.id, 'Region'), values: ['snorth', 'seast'] }, { field: f(S.id, 'Units'), op: 'gt', value: '2' }],
    format: { showLabels: true, showLegend: true, color: '#ff0000', text: type === 'text' ? 'Hello\nWorld' : undefined, slicerStyle: type === 'slicer' ? 'dropdown' : undefined },
    sort: { by: 'value', dir: 'desc' },
    topN: type === 'bar' ? 5 : undefined,
  }));
  visuals.push({ id: 'cal', type: 'column', title: 'By month', layout: { x: 0, y: 40, w: 6, h: 4 }, category: [f(K.id, 'MonthName')], values: [{ measure: wb.measures[0].id, calcItem: 'ci-py' }], filters: [{ field: f(S.id, 'Date', { dateLevel: 'year' }), values: ['y2024'] }], format: { interactions: 'none' } } as Visual);
  return {
    id: 'r', name: 'Everything', pages: [
      { id: 'p1', name: 'All visuals', visuals, filters: [{ field: f(P.id, 'Category'), op: 'contains', value: 'e' }] },
      { id: 'p2', name: 'Customer detail', visuals: [{ id: 'd1', type: 'table', layout: { x: 0, y: 0, w: 6, h: 6 }, category: [f(C.id, 'Customer')], values: [rev], filters: [], format: {} }], filters: [], drillThrough: [f(C.id, 'Customer')] },
      { id: 'p3', name: 'Tip', tooltip: true, visuals: [{ id: 't1', type: 'card', layout: { x: 0, y: 0, w: 3, h: 3 }, category: [], values: [rev], filters: [], format: {} }], filters: [] },
    ],
  };
}

describe('Power BI project (PBIP) validator', () => {
  it('passes the sample workbook export with no problems', () => {
    const wb = sampleWorkbook();
    const model = new Model(wb, new CalcEngine(wb));
    const out = buildPowerBiProject(wb, model, wb.reports[0], ['#2a78d6']);
    const check = validatePbip(out.entries);
    expect(check.problems).toEqual([]);
    expect([...check.model.tables.keys()].sort()).toEqual(['Customers', 'Products', 'Sales']);
    expect(check.model.relationships).toHaveLength(2);
  });

  it('passes a workbook with a calendar, calculation group, query, role and every visual type', () => {
    const wb = richWorkbook();
    const model = new Model(wb, new CalcEngine(wb));
    const out = buildPowerBiProject(wb, model, everyVisualReport(wb), ['#2a78d6', '#eb6834']);
    const check = validatePbip(out.entries);
    expect(check.problems).toEqual([]);
    expect(check.model.tables.get('Calendar')!.isDate).toBe(true);
    expect(check.model.tables.get('Time Calcs')!.calcGroup).toBe(true);
    expect(check.model.roles).toEqual(['East only']);
    const visuals = out.entries.filter(e => e.path.endsWith('/visual.json'));
    expect(visuals.length).toBe(out.visuals);
    expect(out.visuals).toBe(everyVisualReport(wb).pages.reduce((n, p) => n + p.visuals.length, 0));
  });

  it('writes the calendar as the date table with months in calendar order', () => {
    const wb = richWorkbook();
    const model = new Model(wb, new CalcEngine(wb));
    const out = buildPowerBiProject(wb, model, wb.reports[0], ['#2a78d6']);
    const cal = text(out.entries.find(e => e.path.endsWith('/tables/Calendar.tmdl'))!);
    expect(cal).toMatch(/^table Calendar\n\tlineageTag: [0-9a-f-]+\n\tdataCategory: Time/);
    expect(cal).toMatch(/\tcolumn Date\n\t\tdataType: dateTime\n\t\tisKey/);
    expect(cal).toMatch(/column MonthName\n(\t\t.*\n)*\t\tsortByColumn: MonthNumber/);
    expect(cal).toMatch(/hierarchy Calendar\n/);
  });

  it('writes measures as DAX with format, folder and description', () => {
    const wb = richWorkbook();
    const model = new Model(wb, new CalcEngine(wb));
    const out = buildPowerBiProject(wb, model, wb.reports[0], ['#2a78d6']);
    const sales = text(out.entries.find(e => e.path.endsWith('/tables/Sales.tmdl'))!);
    expect(sales).toContain("\t/// Revenue from big orders\n\tmeasure 'East share' = IFERROR(CALCULATE(SUM(Sales[Revenue]), Sales[Units] > 5) / SUM(Sales[Revenue]), 0)");
    expect(sales).toMatch(/formatString: 0\.0%\n\t\tdisplayFolder: Shares\\Regions/);
    expect(sales).toMatch(/measure 'Margin band' =\n\t\t\tVAR r = \[Total Revenue\]\n\t\t\tRETURN/);
    expect(sales).toContain('column Revenue = Sales[Units] * LOOKUPVALUE(Products[Unit Price], Products[Product], Sales[Product]) * (1 - Sales[Discount])');
    const cg = text(out.entries.find(e => e.path.endsWith("/tables/Time Calcs.tmdl"))!);
    expect(cg).toMatch(/\tcalculationGroup\n/);
    expect(cg).toMatch(/\t\tcalculationItem 'Prior year' = CALCULATE\(SELECTEDMEASURE\(\), SAMEPERIODLASTYEAR\(Calendar\[Date\]\)\)/);
    expect(cg).toMatch(/\t\t\tformatStringDefinition = "0\.0%"/);
    const role = text(out.entries.find(e => e.path.endsWith('/roles/East only.tmdl'))!);
    expect(role).toBe("role 'East only'\n\tmodelPermission: read\n\n\ttablePermission Customers = Customers[Region] = \"East\"\n");
  });

  it('keeps a MeeBI query as Power Query M steps', () => {
    const wb = richWorkbook();
    const model = new Model(wb, new CalcEngine(wb));
    const out = buildPowerBiProject(wb, model, wb.reports[0], ['#2a78d6']);
    const t = text(out.entries.find(e => /\/tables\/Region.summary\.tmdl$/.test(e.path))!);
    expect(t).toContain('Source = Sales');
    expect(t).toMatch(/Table\.NestedJoin\(/);
    expect(t).toMatch(/Table\.SelectRows\(/);
    expect(t).toMatch(/Table\.Group\(/);
    expect(t).toMatch(/Table\.TransformColumnTypes\(/);
    expect(t).not.toMatch(/Binary\.FromText/);
  });

  it('maps filters, Top N, drillthrough and tooltip pages', () => {
    const wb = richWorkbook();
    const model = new Model(wb, new CalcEngine(wb));
    const out = buildPowerBiProject(wb, model, everyVisualReport(wb), ['#2a78d6']);
    const pages = out.entries.filter(e => e.path.endsWith('/page.json')).map(e => JSON.parse(text(e)));
    const drill = pages.find(p => p.displayName === 'Customer detail');
    expect(drill.type).toBe('Drillthrough');
    expect(drill.pageBinding.parameters).toHaveLength(1);
    expect(pages.find(p => p.displayName === 'Tip').type).toBe('Tooltip');
    const all = pages.find(p => p.displayName === 'All visuals');
    expect(all.filterConfig.filters[0].filter.Where[0].Condition.Contains).toBeTruthy();
    expect(all.visualInteractions.length).toBeGreaterThan(0);
    const visuals = out.entries.filter(e => e.path.endsWith('/visual.json')).map(e => JSON.parse(text(e)));
    const bar = visuals.find(v => v.visual.visualType === 'clusteredBarChart');
    const types = bar.filterConfig.filters.map((f: { type: string }) => f.type);
    expect(types).toEqual(['Categorical', 'Advanced', 'TopN']);
    expect(bar.filterConfig.filters[0].filter.Where[0].Condition.In.Values).toEqual([[{ Literal: { Value: "'North'" } }], [{ Literal: { Value: "'East'" } }]]);
    // Top N as Power BI Desktop saves it: the column kept to a subquery of the top 5 by the measure
    const top = bar.filterConfig.filters[2].filter;
    const sub = top.From[0].Expression.Subquery.Query;
    expect(top.From[0]).toMatchObject({ Name: 'subquery', Type: 2 });
    expect(sub.Top).toBe(5);
    expect(sub.OrderBy[0].Direction).toBe(2);
    expect(sub.OrderBy[0].Expression.Measure.Property).toBe('Total Revenue');
    expect(top.Where[0].Condition.In.Table.SourceRef.Source).toBe('subquery');
    const byMonth = visuals.find(v => v.visual.visualContainerObjects?.title?.[0].properties.text.expr.Literal.Value === "'By month'");
    expect(byMonth.visual.query.queryState.Y.projections[0].queryRef).toBe('Sales.Total Revenue (Prior year)');
    expect(byMonth.filterConfig.filters[0].filter.Where[0].Condition.In.Values[0][0].Literal.Value).toBe('2024L');
  });

  it('writes map wells, every filter kind and the analytics lines', () => {
    const wb = richWorkbook();
    const model = new Model(wb, new CalcEngine(wb));
    const [S, C, P] = wb.tables;
    const rev: FieldRef = { measure: wb.measures[0].id };
    const f = (table: string, column: string, extra: Partial<FieldRef> = {}): FieldRef => ({ table, column, ...extra });
    const base = { layout: { x: 0, y: 0, w: 6, h: 6 }, format: {} };
    const visuals: Visual[] = [
      { ...base, id: 'm1', type: 'map', title: 'Bubbles', category: [f(C.id, 'Region')], series: f(C.id, 'Segment'), values: [rev], tooltips: [f(S.id, 'Units', { agg: 'sum' })], filters: [
        { field: f(C.id, 'Region'), op: 'begins', value: 'N', and: { op: 'contains', value: 'th', or: true } },
        { field: f(P.id, 'Category'), topN: { n: 3, by: rev } },
        { field: rev, op: 'gt', value: '100' },
        { field: f(S.id, 'Date'), rel: { when: 'last', n: 6, unit: 'month' } },
      ] },
      { ...base, id: 'm2', type: 'filledMap', title: 'Shaded', category: [f(C.id, 'Region')], series: f(C.id, 'Segment'), values: [], filters: [] },
      { ...base, id: 's1', type: 'scatter', title: 'Dots', category: [f(C.id, 'Customer')], values: [rev], secondary: [f(S.id, 'Units', { agg: 'sum' })], size: f(S.id, 'Units', { agg: 'avg' }), play: f(S.id, 'Date', { dateLevel: 'year' }), filters: [], format: { trend: true, ratioLine: true, symmetry: true, logX: true, logY: true } },
    ];
    const out = buildPowerBiProject(wb, model, { id: 'r', name: 'Maps', pages: [{ id: 'p', name: 'Maps', visuals, filters: [] }] }, ['#2a78d6']);
    expect(validatePbip(out.entries).problems).toEqual([]);
    const vs = out.entries.filter(e => e.path.endsWith('/visual.json')).map(e => JSON.parse(text(e)));
    const map = vs.find(v => v.visual.visualType === 'azureMap' || v.visual.visualType === 'map');
    expect(Object.keys(map.visual.query.queryState).sort()).toEqual(expect.arrayContaining(['Category', 'Location', 'Series', 'Size', 'Tooltips']));
    const fs = map.filterConfig.filters;
    expect(fs.map((x: { type: string }) => x.type)).toEqual(['Advanced', 'TopN', 'Advanced', 'RelativeDate']);
    expect(fs[0].filter.Where[0].Condition.Or).toBeTruthy();
    expect(fs[2].filter.Where[0].Condition.Comparison.Left.Measure.Property).toBe('Total Revenue');
    expect(fs[3].filter.Where[0].Condition.Between.LowerBound.DateSpan).toBeTruthy();
    const filled = vs.find(v => v !== map && (v.visual.visualType === 'azureMap' || v.visual.visualType === 'filledMap'));
    expect(Object.keys(filled.visual.query.queryState).sort()).toEqual(expect.arrayContaining(['Category', 'Location', 'Series']));
    const sc = vs.find(v => v.visual.visualType === 'scatterChart');
    expect(Object.keys(sc.visual.query.queryState)).toEqual(expect.arrayContaining(['Size', 'Play']));
    expect(Object.keys(sc.visual.objects)).toEqual(expect.arrayContaining(['trend', 'ratioLine', 'symmetryShading', 'categoryAxis', 'valueAxis']));
  });

  it('sorts a date axis in time order and keeps big tables inside the model', () => {
    const wb = sampleWorkbook();
    const S = wb.tables[0];
    const rep: Report = { id: 'r', name: 'Months', pages: [{ id: 'p', name: 'P', filters: [], visuals: [
      { id: 'm', type: 'column', title: 'By month', layout: { x: 0, y: 0, w: 6, h: 4 }, category: [{ table: S.id, column: 'Date', dateLevel: 'yearMonth' }], values: [{ measure: wb.measures[0].id }], filters: [], format: {} },
    ] }] };
    // a table of 600,000 cells: too big for the old limit, still inside the project now
    const big = createSheet('Big', [['Key', 'Group', 'Amount', 'When', 'Flag'], ...Array.from({ length: 120_000 }, (_, i) => [`K${i}`, `G${i % 40}`, i % 997, 45000 + (i % 700), i % 3 ? 'yes' : 'no'])]);
    let w2: Workbook = { ...wb, sheets: [...wb.sheets, big] };
    w2 = createTable(w2, big.id, { r1: 0, c1: 0, r2: 120_000, c2: 4 }, 'Big').wb;
    const out = buildPowerBiProject(w2, new Model(w2, new CalcEngine(w2)), rep, ['#2a78d6']);
    const v = JSON.parse(text(out.entries.find(e => e.path.endsWith('/visual.json'))!));
    expect(v.visual.query.sortDefinition.sort[0]).toMatchObject({ direction: 'Ascending', field: { Column: { Property: 'Date Year-Month' } } });
    expect(out.csvTables).toEqual([]);
    const bigTmdl = text(out.entries.find(e => e.path.endsWith('/tables/Big.tmdl'))!);
    expect(bigTmdl).toMatch(/Compression\.Deflate/);
    expect(bigTmdl).not.toMatch(/File\.Contents/);
    expect(validatePbip(out.entries).problems).toEqual([]);
  });

  it('catches broken projects', () => {
    const wb = sampleWorkbook();
    const model = new Model(wb, new CalcEngine(wb));
    const out = buildPowerBiProject(wb, model, wb.reports[0], ['#2a78d6']);
    const edit = (match: RegExp, fn: (s: string) => string) => out.entries.map(e => (match.test(e.path) ? { ...e, data: fn(text(e)) } : e));
    const problems = (entries: ZipEntry[]) => validatePbip(entries).problems.join('\n');
    expect(problems(out.entries.filter(e => !e.path.endsWith('model.tmdl')))).toMatch(/missing .*model\.tmdl/);
    expect(problems(edit(/report\.json$/, s => s.slice(0, -2)))).toMatch(/not valid JSON/);
    expect(problems(edit(/Sales\.tmdl$/, s => s.replace('\tcolumn Units', '    column Units')))).toMatch(/spaces/);
    expect(problems(edit(/Sales\.tmdl$/, s => s.replace('\t\tsummarizeBy: sum', '\t\t\tsummarizeBy: sum')))).toMatch(/indented 3 levels/);
    expect(problems(edit(/Sales\.tmdl$/, s => s.replace("measure 'Total Revenue'", 'measure Total Revenue')))).toMatch(/unexpected text/);
    expect(problems(edit(/Sales\.tmdl$/, s => s.replace('SUM(Sales[Units])', 'SUM(Sales[Unitz])')))).toMatch(/Sales\[Unitz\] is not a column/);
    expect(problems(edit(/Sales\.tmdl$/, s => s.replace('COUNTA(Sales[OrderID])', 'COUNTA(Sales[OrderID]')))).toMatch(/brackets do not balance/);
    expect(problems(edit(/relationships\.tmdl$/, s => s.replace('Customers.CustomerID', 'Customers.CustomerKey')))).toMatch(/Customers\.CustomerKey, which is not a column/);
    expect(problems(edit(/visual\.json$/, s => s.replace('"queryRef": "Sales.Total Revenue"', '"queryRef": "Sales.Revenue total"')))).toMatch(/queryRef Sales\.Revenue total should be Sales\.Total Revenue/);
    expect(problems(edit(/visual\.json$/, s => s.replace(/"Property": "Region"/g, '"Property": "Area"')))).toMatch(/Customers\[Area\] is not a column/);
    expect(problems(edit(/pages\.json$/, s => s.replace(/"pageOrder": \[\s*"[^"]+"/, '"pageOrder": ["nope"')))).toMatch(/pages\.json lists page nope/);
    expect(problems(edit(/definition\.pbir$/, s => s.replace('.SemanticModel', '.Model')))).toMatch(/not in the project/);
  });
});

describe('TMDL pieces', () => {
  it('quotes names that are not plain identifiers', () => {
    expect(tmdlName('Sales')).toBe('Sales');
    expect(tmdlName('Total Revenue')).toBe("'Total Revenue'");
    expect(tmdlName("Bob's")).toBe("'Bob''s'");
  });
  it('puts a multi-line expression two levels under its object', () => {
    const w = new TmdlWriter().object(0, 'table T').object(1, 'measure M', 'VAR x = 1\nRETURN\n    x + 1').prop(2, 'formatString', '0');
    expect(w.toString()).toBe('table T\n\tmeasure M =\n\t\t\tVAR x = 1\n\t\t\tRETURN\n\t\t\t    x + 1\n\t\tformatString: 0\n');
    const problems: string[] = [];
    const tree = parseTmdl(w.toString(), 't.tmdl', problems);
    expect(problems).toEqual([]);
    expect(tree.children[0].children[0].expr).toBe('VAR x = 1\nRETURN\n    x + 1');
  });
  it('finds column and measure references in DAX, skipping strings and variables', () => {
    const r = daxRefs(`VAR t = FILTER(Sales, 'Bob''s'[A] > 1) RETURN SUMX(t, t[x]) + [M] & "[not a ref]"`);
    expect(r.balanced).toBe(true);
    expect(r.refs).toEqual([{ table: "Bob's", name: 'A' }, { table: undefined, name: 'M' }]);
  });
});
