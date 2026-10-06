// Export a dashboard (report) and its data model as a Power BI Project
// (.pbip): a folder Power BI Desktop opens directly, holding the semantic
// model (tables with their data, relationships and DAX measures) and the
// report pages with each visual mapped to the matching Power BI visual.
//
// The data rides inside the model as Power Query "entered data", so the
// project opens anywhere without a file path to fix. Very large tables are
// read from the CSV files next to the project instead (one folder parameter).
// CSV files, a theme and a plain list of the measures go in the bundle too,
// so the same model can be rebuilt by hand with Get data if needed.

import type { Workbook, Visual, FieldRef, Agg, DateLevel, Report } from '../engine/types';
import { isError } from '../engine/types';
import type { Model, ColType } from '../engine/model';
import { serialToParts } from '../engine/values';
import { isIdName } from '../engine/understand';
import { toCsv } from './csv';
import type { ZipEntry } from './zip';

/** Tables bigger than this (cells) load from their CSV file instead of travelling inside the model. */
export const EMBED_LIMIT = 300_000;

export const PBI_VISUAL: Record<Visual['type'], string> = {
  card: 'card', multiCard: 'multiRowCard', bar: 'clusteredBarChart', column: 'clusteredColumnChart', stackedBar: 'barChart',
  stackedColumn: 'columnChart', percentColumn: 'hundredPercentStackedColumnChart', line: 'lineChart', area: 'areaChart',
  combo: 'lineClusteredColumnComboChart', pie: 'pieChart', donut: 'donutChart', scatter: 'scatterChart', waterfall: 'waterfallChart',
  funnel: 'funnel', gauge: 'gauge', table: 'tableEx', matrix: 'pivotTable', slicer: 'slicer', text: 'textbox', treemap: 'treemap', narrative: 'textbox',
  kpi: 'kpi', decomposition: 'decompositionTreeVisual',
  // the nearest built-in Power BI visual where Power BI has none of its own (noted in the read-me)
  filledMap: 'filledMap', map: 'map', sankey: 'tableEx', gantt: 'tableEx', boxPlot: 'tableEx', histogram: 'clusteredColumnChart',
  heatmap: 'pivotTable', bullet: 'clusteredBarChart', radar: 'lineChart', ribbon: 'ribbonChart', keyInfluencers: 'decompositionTreeVisual', qa: 'textbox',
};

const PAGE_W = 1280, COLS = 12, ROW_H = 36, GAP = 12;

let uid = 0;
function guid(): string {
  const c = (globalThis as { crypto?: { randomUUID?: () => string } }).crypto;
  if (c?.randomUUID) return c.randomUUID();
  uid++;
  const h = (n: number, len: number) => Math.floor(n).toString(16).padStart(len, '0').slice(-len);
  return `${h(Date.now(), 8)}-${h(uid, 4)}-4${h(Math.random() * 0xfff, 3)}-a${h(Math.random() * 0xfff, 3)}-${h(Math.random() * 0xffffffffffff, 12)}`;
}
const hex20 = () => guid().replace(/-/g, '').slice(0, 20);

/** A name Power BI accepts: trimmed, no brackets or control characters, unique within `taken`. */
function cleanName(raw: string, fallback: string, taken: Set<string>): string {
  let base = raw.replace(/[\u0000-\u001f]/g, ' ').replace(/\[/g, '(').replace(/\]/g, ')').replace(/\s+/g, ' ').trim() || fallback;
  if (base.length > 100) base = base.slice(0, 100).trim();
  let name = base, i = 2;
  while (taken.has(name.toLowerCase())) name = `${base} ${i++}`;
  taken.add(name.toLowerCase());
  return name;
}

/** DAX reference to a table: bare when it is a plain identifier, quoted otherwise. */
export const daxTable = (name: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);
export const daxColumn = (table: string, col: string) => `${daxTable(table)}[${col.replace(/\]/g, ']]')}]`;
const mText = (s: string) => `"${s.replace(/"/g, '""')}"`;

/** Excel number format → Power BI format string (plain numbers, percentages and currency; dates use dd-mm-yyyy). */
export function pbiFormat(nf: string | undefined, type: ColType): string | undefined {
  if (type === 'date') return 'dd-mm-yyyy';
  if (!nf || nf === 'General') return undefined;
  let f = nf.split(';')[0].replace(/\[[^\]]*\]/g, '').replace(/_./g, '').replace(/\*./g, '');
  f = f.replace(/"([^"]*)"/g, (_, lit: string) => lit.split('').map(ch => '\\' + ch).join(''));
  f = f.replace(/#,##0/g, '#,0').replace(/#,#0/g, '#,0').trim();
  return /[0#]/.test(f) ? f : undefined;
}

interface ColInfo { name: string; src: string; type: ColType; dataType: string; int: boolean; timed: boolean; format?: string; idx: number }
interface TableOut { id: string; name: string; cols: ColInfo[]; rows: (string | number | boolean | null)[][]; embed: boolean; calc: { name: string; expression: string; dataType: string; format?: string }[]; measures: { name: string; expression: string; format?: string; folder?: string; description?: string }[]; dateKey?: string }

const DATE_LEVEL_DAX: Record<Exclude<DateLevel, 'day'>, { suffix: string; expr: (c: string) => string; dataType: string }> = {
  year: { suffix: 'Year', expr: c => `YEAR(${c})`, dataType: 'int64' },
  quarter: { suffix: 'Quarter', expr: c => `"Q" & QUARTER(${c})`, dataType: 'string' },
  month: { suffix: 'Month', expr: c => `FORMAT(${c}, "MM mmm")`, dataType: 'string' },
  yearMonth: { suffix: 'Year-Month', expr: c => `FORMAT(${c}, "yyyy-mm")`, dataType: 'string' },
  weekday: { suffix: 'Weekday', expr: c => `WEEKDAY(${c}, 2) & " " & FORMAT(${c}, "ddd")`, dataType: 'string' },
};

const AGG_DAX: Record<Exclude<Agg, 'none'>, { label: string; fn: (c: string) => string }> = {
  sum: { label: 'Sum', fn: c => `SUM(${c})` },
  avg: { label: 'Average', fn: c => `AVERAGE(${c})` },
  count: { label: 'Count', fn: c => `COUNTA(${c})` },
  countDistinct: { label: 'Distinct count', fn: c => `DISTINCTCOUNT(${c})` },
  min: { label: 'Min', fn: c => `MIN(${c})` },
  max: { label: 'Max', fn: c => `MAX(${c})` },
  median: { label: 'Median', fn: c => `MEDIAN(${c})` },
  first: { label: 'First', fn: c => `FIRSTNONBLANK(${c}, 1)` },
};

function isoDate(serial: number, withTime: boolean): string {
  const p = serialToParts(serial);
  const d = `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`;
  if (!withTime) return d;
  const secs = Math.round((serial - Math.floor(serial)) * 86400);
  const hh = Math.floor(secs / 3600), mm = Math.floor((secs % 3600) / 60), ss = secs % 60;
  return `${d}T${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}:${String(ss).padStart(2, '0')}`;
}

function base64Utf8(text: string): string {
  const bytes = new TextEncoder().encode(text);
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

export interface PowerBiExport { name: string; entries: ZipEntry[]; tables: number; measures: number; pages: number; visuals: number; skipped: string[]; csvTables: string[] }

/** Everything Power BI needs for one report: the project files, data as CSV, a theme and notes. */
export function buildPowerBiProject(wb: Workbook, model: Model, report: Report, palette: string[]): PowerBiExport {
  const projName = (report.name && report.name !== 'Report' ? `${wb.name} - ${report.name}` : wb.name).replace(/[\\/:*?"<>|]/g, ' ').replace(/\s+/g, ' ').trim() || 'MeeBI';
  const tableNames = new Set<string>();
  const measureNames = new Set<string>();
  const tables: TableOut[] = [];
  const byId = new Map<string, TableOut>();
  const skipped: string[] = [];

  // ── tables and their data ──
  for (const t of wb.tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    const name = cleanName(t.name, 'Table', tableNames);
    const colNames = new Set<string>();
    const cols: ColInfo[] = ds.headers.map((h, i) => {
      const type = ds.types[i];
      const vals = ds.cols[i];
      const int = type === 'number' && vals.every(v => typeof v !== 'number' || Number.isInteger(v));
      const timed = type === 'date' && vals.some(v => typeof v === 'number' && !Number.isInteger(v));
      const dataType = type === 'number' ? (int ? 'int64' : 'double') : type === 'date' ? 'dateTime' : type === 'bool' ? 'boolean' : 'string';
      return { name: cleanName(h, `Column ${i + 1}`, colNames), src: h, type, dataType, int, timed, format: timed ? 'dd-mm-yyyy hh:nn' : pbiFormat(ds.formats[i], type), idx: i };
    });
    const rows: TableOut['rows'] = [];
    for (let r = 0; r < ds.rowCount; r++) {
      rows.push(cols.map(c => {
        const v = ds.cols[c.idx][r];
        if (v === null || v === '' || isError(v)) return null;
        if (c.type === 'number') return typeof v === 'number' ? v : null;
        if (c.type === 'date') return typeof v === 'number' ? isoDate(v, c.timed) : null;
        if (c.type === 'bool') return typeof v === 'boolean' ? v : null;
        return String(v);
      }));
    }
    const dateKey = t.dateTable ? cols.find(c => c.src.toLowerCase() === t.dateTable!.column.toLowerCase() && c.type === 'date')?.name : undefined;
    const out: TableOut = { id: t.id, name, cols, rows, embed: rows.length * cols.length <= EMBED_LIMIT, calc: [], measures: [], dateKey };
    tables.push(out);
    byId.set(t.id, out);
  }
  for (const t of tables) for (const c of t.cols) measureNames.add(c.name.toLowerCase());

  // ── measures written in MeeBI, rewritten to the exported table names ──
  const renames = wb.tables.map(t => ({ from: t.name, to: byId.get(t.id)?.name })).filter((r): r is { from: string; to: string } => !!r.to);
  const toDax = (formula: string) => {
    let f = formula.replace(/^=/, '').trim();
    for (const r of renames) {
      const esc = r.from.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      f = f.replace(new RegExp(`(^|[^A-Za-z0-9_'.])(?:'${esc}'|${esc})\\[`, 'gi'), (_, pre: string) => `${pre}${daxTable(r.to)}[`);
    }
    return f;
  };
  const measureName = new Map<string, string>();
  for (const m of wb.measures) {
    const home = byId.get(m.tableId) ?? tables[0];
    if (!home) continue;
    const name = cleanName(m.name, 'Measure', measureNames);
    measureName.set(m.id, name);
    home.measures.push({ name, expression: toDax(m.formula), format: m.format ? pbiFormat(m.format, 'number') : undefined, folder: m.folder?.trim() ? displayFolder(m.folder) : undefined, description: m.description?.trim() || undefined });
  }
  // rename references to measures whose names had to change
  for (const m of wb.measures) {
    const nn = measureName.get(m.id);
    if (!nn || nn === m.name) continue;
    for (const t of tables) for (const x of t.measures) x.expression = x.expression.split(`[${m.name}]`).join(`[${nn}]`);
  }

  // ── calculation groups: a table each, with one calculation item per row ──
  const calcGroups = (wb.calcGroups ?? []).filter(g => g.items.length).map(g => {
    const name = cleanName(g.name, 'Calculation group', tableNames);
    const itemNames = new Set<string>();
    return {
      id: g.id, name, column: (g.column ?? 'Name').trim() || 'Name', precedence: g.precedence ?? 0,
      items: g.items.map((it, ordinal) => ({ id: it.id, name: cleanName(it.name, `Item ${ordinal + 1}`, itemNames), expression: toDax(it.formula), ordinal, format: it.format ? pbiFormat(it.format, 'number') : undefined })),
    };
  });
  for (const g of calcGroups) for (const it of g.items) for (const m of wb.measures) {
    const nn = measureName.get(m.id);
    if (nn && nn !== m.name) it.expression = it.expression.split(`[${m.name}]`).join(`[${nn}]`);
  }

  // ── fields used by the visuals ──
  const colOf = (f: FieldRef) => { const t = f.table ? byId.get(f.table) : undefined; const c = t?.cols.find(x => x.src.toLowerCase() === (f.column ?? '').toLowerCase() || x.name.toLowerCase() === (f.column ?? '').toLowerCase()); return t && c ? { t, c } : null; };
  const aggMeasures = new Map<string, { table: string; name: string }>();
  /** A field as a value: an existing measure, or a measure made for "Sum of Revenue" and the like. */
  const valueField = (f: FieldRef): { table: string; measure: string } | null => {
    if (f.measure) {
      const m = wb.measures.find(x => x.id === f.measure);
      const home = m ? byId.get(m.tableId) ?? tables[0] : undefined;
      const name = measureName.get(f.measure);
      if (!home || !name) return null;
      const g = f.calcItem ? calcGroups.find(x => x.items.some(i => i.id === f.calcItem)) : undefined;
      if (g) {
        // a measure seen through a calculation item becomes its own measure, so the visual needs no extra filter
        const it = g.items.find(i => i.id === f.calcItem)!;
        const key = `${f.measure}|${it.id}`;
        let got = aggMeasures.get(key);
        if (!got) {
          const mn = cleanName(`${name} (${it.name})`, 'Value', measureNames);
          home.measures.push({ name: mn, expression: `CALCULATE([${name}], ${daxColumn(g.name, g.column)} = ${mText(it.name)})`, format: it.format ? pbiFormat(it.format, 'number') : home.measures.find(x => x.name === name)?.format });
          got = { table: home.name, name: mn };
          aggMeasures.set(key, got);
        }
        return { table: got.table, measure: got.name };
      }
      return { table: home.name, measure: name };
    }
    const hit = colOf(f);
    if (!hit) return null;
    const agg: Exclude<Agg, 'none'> = f.agg && f.agg !== 'none' ? f.agg : hit.c.type === 'number' ? 'sum' : 'count';
    const key = `${hit.t.id}|${hit.c.name}|${agg}`;
    let got = aggMeasures.get(key);
    if (!got) {
      const name = cleanName(f.label || `${AGG_DAX[agg].label} of ${hit.c.name}`, 'Value', measureNames);
      hit.t.measures.push({ name, expression: AGG_DAX[agg].fn(daxColumn(hit.t.name, hit.c.name)), format: agg === 'count' || agg === 'countDistinct' ? '#,0' : hit.c.format });
      got = { table: hit.t.name, name };
      aggMeasures.set(key, got);
    }
    return { table: got.table, measure: got.name };
  };
  /** A field as a category (axis, rows, slicer): a column, or a calculated Year / Month column for date levels. */
  const categoryField = (f: FieldRef): { table: string; column: string } | null => {
    if (f.measure) return null;
    const hit = colOf(f);
    if (!hit) return null;
    if (f.dateLevel && f.dateLevel !== 'day' && hit.c.type === 'date') {
      const lv = DATE_LEVEL_DAX[f.dateLevel];
      const name = `${hit.c.name} ${lv.suffix}`;
      if (!hit.t.calc.some(c => c.name === name) && !hit.t.cols.some(c => c.name === name)) hit.t.calc.push({ name, expression: lv.expr(daxColumn(hit.t.name, hit.c.name)), dataType: lv.dataType });
      return { table: hit.t.name, column: name };
    }
    return { table: hit.t.name, column: hit.c.name };
  };

  // ── report pages ──
  let visualCount = 0;
  const sections = report.pages.map((page, pi) => {
    let bottom = 0;
    const containers = page.visuals.map((v, vi) => {
      const x = Math.round((v.layout.x * PAGE_W) / COLS), y = v.layout.y * (ROW_H + GAP);
      const width = Math.round((v.layout.w * PAGE_W) / COLS) - GAP, height = v.layout.h * (ROW_H + GAP) - GAP;
      bottom = Math.max(bottom, y + height);
      const config = visualConfig(v, { x, y, width, height, z: vi * 1000, tab: vi * 1000 }, categoryField, valueField, skipped);
      if (config) visualCount++;
      return config ? { x, y, z: vi * 1000, width, height, config: JSON.stringify(config), filters: '[]' } : null;
    }).filter(Boolean);
    return { name: `ReportSection${hex20()}`, displayName: page.name, displayOption: 1, width: PAGE_W, height: Math.max(720, bottom + 24), ordinal: pi, filters: '[]', config: '{}', visualContainers: containers };
  });

  // ── semantic model (TMSL, model.bim) ──
  const csvTables = tables.filter(t => !t.embed).map(t => t.name);
  const folderParam = 'MeeBI data folder';
  const partition = (t: TableOut) => {
    const typed = `{${t.cols.map(c => `{${mText(c.name)}, ${c.type === 'number' ? (c.int ? 'Int64.Type' : 'type number') : c.type === 'date' ? (c.timed ? 'type datetime' : 'type date') : c.type === 'bool' ? 'type logical' : 'type text'}}`).join(', ')}}`;
    const lines = t.embed ? [
      'let',
      `    Source = Table.FromRows(Json.Document(Text.FromBinary(Binary.FromText("${base64Utf8(JSON.stringify(t.rows))}", BinaryEncoding.Base64), TextEncoding.Utf8)), {${t.cols.map(c => mText(c.name)).join(', ')}}),`,
      `    Typed = Table.TransformColumnTypes(Source, ${typed}, "en-US")`,
      'in',
      '    Typed',
    ] : [
      'let',
      `    Source = Csv.Document(File.Contents(#${mText(folderParam)} & ${mText('\\' + csvName(t.name))}), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),`,
      '    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),',
      `    Typed = Table.TransformColumnTypes(Promoted, ${typed}, "en-US")`,
      'in',
      '    Typed',
    ];
    return { name: `${t.name}-${hex20().slice(0, 8)}`, mode: 'import', source: { type: 'm', expression: lines } };
  };
  const modelBim = {
    compatibilityLevel: 1567,
    model: {
      culture: 'en-US',
      dataAccessOptions: { legacyRedirects: true, returnErrorValuesAsNull: true },
      defaultPowerBIDataSourceVersion: 'powerBI_V3',
      sourceQueryCulture: 'en-US',
      ...(calcGroups.length ? { discourageImplicitMeasures: true } : {}),
      tables: [...tables.map(t => ({
        name: t.name,
        lineageTag: guid(),
        ...(t.dateKey ? { dataCategory: 'Time' } : {}),
        columns: [
          ...t.cols.map(c => ({
            name: c.name, dataType: c.dataType, sourceColumn: c.name, lineageTag: guid(),
            ...(c.name === t.dateKey ? { isKey: true } : {}),
            summarizeBy: c.type === 'number' && !isIdName(c.name) ? 'sum' : 'none',
            ...(c.format ? { formatString: c.format } : {}),
            annotations: [{ name: 'SummarizationSetBy', value: 'Automatic' }],
          })),
          ...t.calc.map(c => ({ type: 'calculated', name: c.name, dataType: c.dataType, isDataTypeInferred: true, expression: c.expression, lineageTag: guid(), summarizeBy: 'none', annotations: [{ name: 'SummarizationSetBy', value: 'Automatic' }] })),
        ],
        partitions: [partition(t)],
        measures: t.measures.map(m => ({ name: m.name, expression: m.expression, lineageTag: guid(), ...(m.format ? { formatString: m.format } : {}), ...(m.folder ? { displayFolder: m.folder } : {}), ...(m.description ? { description: m.description } : {}) })),
        annotations: [{ name: 'PBI_ResultType', value: 'Table' }],
      })), ...calcGroups.map(g => ({
        name: g.name,
        lineageTag: guid(),
        calculationGroup: {
          ...(g.precedence ? { precedence: g.precedence } : {}),
          calculationItems: g.items.map(it => ({ name: it.name, expression: it.expression, ordinal: it.ordinal, ...(it.format ? { formatStringDefinition: { expression: `"${it.format.replace(/"/g, '""')}"` } } : {}) })),
        },
        columns: [
          { name: g.column, dataType: 'string', sourceColumn: 'Name', sortByColumn: 'Ordinal', lineageTag: guid(), summarizeBy: 'none' },
          { name: 'Ordinal', dataType: 'int64', isHidden: true, sourceColumn: 'Ordinal', lineageTag: guid(), summarizeBy: 'sum' },
        ],
        partitions: [{ name: `${g.name}-partition`, mode: 'import', source: { type: 'calculationGroup' } }],
      }))],
      relationships: wb.relationships.map(r => {
        const from = byId.get(r.fromTable), to = byId.get(r.toTable);
        const fc = from?.cols.find(c => c.src.toLowerCase() === r.fromColumn.toLowerCase()), tc = to?.cols.find(c => c.src.toLowerCase() === r.toColumn.toLowerCase());
        if (!from || !to || !fc || !tc) { skipped.push(`relationship ${r.fromColumn} to ${r.toColumn}`); return null; }
        const card = r.cardinality ?? 'manyToOne';
        return {
          name: guid(), fromTable: from.name, fromColumn: fc.name, toTable: to.name, toColumn: tc.name,
          ...(r.active ? {} : { isActive: false }),
          ...(card === 'oneToOne' ? { fromCardinality: 'one' } : card === 'manyToMany' ? { toCardinality: 'many' } : {}),
          ...(r.crossFilter === 'both' || card === 'oneToOne' ? { crossFilteringBehavior: 'bothDirections' } : {}),
        };
      }).filter(Boolean),
      ...(csvTables.length ? {
        expressions: [{
          name: folderParam, kind: 'm', lineageTag: guid(),
          expression: `"C:\\MeeBI" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]`,
          annotations: [{ name: 'PBI_ResultType', value: 'Text' }],
        }],
      } : {}),
      annotations: [
        { name: 'PBI_QueryOrder', value: JSON.stringify([...(csvTables.length ? [folderParam] : []), ...tables.map(t => t.name)]) },
        { name: '__PBI_TimeIntelligenceEnabled', value: '1' },
        { name: 'PBIDesktopVersion', value: '2.130.0' },
      ],
    },
  };

  const reportJson = {
    config: JSON.stringify({ version: '5.43', activeSectionIndex: 0, defaultDrillFilterOtherVisuals: true, settings: { useStylableVisualContainerHeader: true, exportDataMode: 1, useNewFilterPaneExperience: true, allowChangeFilterTypes: true } }),
    layoutOptimization: 0,
    filters: '[]',
    resourcePackages: [],
    sections,
  };

  const rt = report.theme;
  const theme = { name: rt ? `MeeBI ${rt.name}` : 'MeeBI', dataColors: palette, background: rt?.card ?? '#FFFFFF', foreground: rt?.foreground ?? '#0F172A', tableAccent: rt?.accent ?? palette[0] ?? '#2A78D6', ...(rt ? { good: rt.good, bad: rt.bad } : {}) };
  const daxList = [
    ...tables.flatMap(t => t.measures.map(m => `-- ${t.name}${m.folder ? ` (folder ${m.folder})` : ''}\n${m.name} =\n${m.expression}\n`)),
    ...calcGroups.flatMap(g => g.items.map(it => `-- Calculation group ${g.name}, item ${it.name}\n${it.expression}\n`)),
  ].join('\n');
  const root = projName;
  const json = (o: unknown) => JSON.stringify(o, null, 2);
  const entries: ZipEntry[] = [
    { path: `${root}/${projName}.pbip`, data: json({ version: '1.0', artifacts: [{ report: { path: `${projName}.Report` } }], settings: { enableAutoRecovery: true } }) },
    { path: `${root}/${projName}.Report/definition.pbir`, data: json({ version: '1.0', datasetReference: { byPath: { path: `../${projName}.SemanticModel` }, byConnection: null } }) },
    { path: `${root}/${projName}.Report/report.json`, data: json(reportJson) },
    { path: `${root}/${projName}.Report/.platform`, data: json({ $schema: 'https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json', metadata: { type: 'Report', displayName: projName }, config: { version: '2.0', logicalId: guid() } }) },
    { path: `${root}/${projName}.SemanticModel/definition.pbism`, data: json({ version: '1.0', settings: {} }) },
    { path: `${root}/${projName}.SemanticModel/model.bim`, data: json(modelBim) },
    { path: `${root}/${projName}.SemanticModel/.platform`, data: json({ $schema: 'https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json', metadata: { type: 'SemanticModel', displayName: projName }, config: { version: '2.0', logicalId: guid() } }) },
    ...tables.map(t => ({ path: `${root}/Data/${csvName(t.name)}`, data: '\ufeff' + toCsv([t.cols.map(c => c.name), ...t.rows.map(r => r.map(v => (v === null ? '' : String(v))))]) })),
    { path: `${root}/MeeBI theme.json`, data: json(theme) },
    { path: `${root}/Measures.dax`, data: daxList || '-- No measures\n' },
    { path: `${root}/README.txt`, data: readme(projName, tables.length, csvTables, skipped) },
  ];
  return { name: projName, entries, tables: tables.length, measures: tables.reduce((n, t) => n + t.measures.length, 0), pages: sections.length, visuals: visualCount, skipped, csvTables };
}

/** A MeeBI folder path ("Financials / Margins" or "Financials\\Margins") as a Power BI display folder. */
export const displayFolder = (f: string) => f.split(/[\\/]/).map(x => x.trim()).filter(Boolean).join('\\');

const csvName = (table: string) => `${table.replace(/[\\/:*?"<>|]/g, '_')}.csv`;

type Pos = { x: number; y: number; width: number; height: number; z: number; tab: number };
type CatFn = (f: FieldRef) => { table: string; column: string } | null;
type ValFn = (f: FieldRef) => { table: string; measure: string } | null;

const lit = (v: string) => ({ expr: { Literal: { Value: v } } });
const bool = (b: boolean) => lit(b ? 'true' : 'false');
const str = (s: string) => lit(`'${s.replace(/'/g, "''")}'`);

/** The config of one visual container (legacy report.json layout). */
export function visualConfig(v: Visual, pos: Pos, cat: CatFn, val: ValFn, skipped: string[]): Record<string, unknown> | null {
  const visualType = PBI_VISUAL[v.type];
  const base = { name: hex20(), layouts: [{ id: 0, position: { x: pos.x, y: pos.y, z: pos.z, width: pos.width, height: pos.height, tabOrder: pos.tab } }] };
  if (v.type === 'text' || v.type === 'narrative' || v.type === 'qa') {
    const text = v.type === 'text' ? v.format.text ?? v.title ?? '' : v.type === 'qa' ? `${v.title ?? 'Q&A'}${v.format.question ? `\n${v.format.question}` : ''}` : v.title ?? 'Summary';
    if (v.type === 'qa') skipped.push(`the Q&A visual "${v.title ?? 'Q&A'}" (it opens as a text box with the question; add a Q&A visual in Power BI)`);
    return { ...base, singleVisual: { visualType: 'textbox', drillFilterOtherVisuals: true, objects: { general: [{ properties: { paragraphs: text.split('\n').map(line => ({ textRuns: [{ value: line }] })) } }] } } };
  }
  const from = new Map<string, string>();
  const alias = (table: string) => { let a = from.get(table); if (!a) { a = from.size ? `s${from.size}` : 's'; from.set(table, a); } return a; };
  const select: Record<string, unknown>[] = [];
  const exprOf: Record<string, unknown> = {};
  const addCat = (f: FieldRef | undefined): string | null => {
    if (!f) return null;
    const c = cat(f);
    if (!c) { if (f.measure) return addVal(f); skipped.push(`a field in "${v.title ?? visualType}"`); return null; }
    const ref = `${c.table}.${c.column}`;
    if (!exprOf[ref]) { const e = { Column: { Expression: { SourceRef: { Source: alias(c.table) } }, Property: c.column } }; exprOf[ref] = e; select.push({ ...e, Name: ref, NativeReferenceName: c.column }); }
    return ref;
  };
  const addVal = (f: FieldRef | undefined): string | null => {
    if (!f) return null;
    const m = val(f);
    if (!m) { skipped.push(`a value in "${v.title ?? visualType}"`); return null; }
    const ref = `${m.table}.${m.measure}`;
    if (!exprOf[ref]) { const e = { Measure: { Expression: { SourceRef: { Source: alias(m.table) } }, Property: m.measure } }; exprOf[ref] = e; select.push({ ...e, Name: ref, NativeReferenceName: m.measure }); }
    return ref;
  };
  const role = (refs: (string | null)[]) => refs.filter((r): r is string => !!r).map((queryRef, i) => ({ queryRef, ...(i === 0 ? { active: true } : {}) }));
  const projections: Record<string, { queryRef: string; active?: boolean }[]> = {};
  const put = (name: string, refs: (string | null)[]) => { const r = role(refs); if (r.length) projections[name] = r; };
  const vals = () => v.values.map(addVal);
  switch (v.type) {
    case 'card': put('Values', [addVal(v.values[0])]); break;
    case 'multiCard': put('Values', vals()); break;
    case 'pie': case 'donut': case 'funnel': put('Category', [addCat(v.category[0])]); put('Y', [addVal(v.values[0])]); break;
    case 'treemap': put('Group', [addCat(v.category[0])]); put('Values', [addVal(v.values[0])]); if (v.series) put('Details', [addCat(v.series)]); break;
    case 'waterfall': put('Category', [addCat(v.category[0])]); put('Y', [addVal(v.values[0])]); if (v.series) put('Breakdown', [addCat(v.series)]); break;
    case 'gauge': put('Y', [addVal(v.values[0])]); if (v.secondary?.[0]) put('TargetValue', [addVal(v.secondary[0])]); break;
    case 'scatter': put('Category', [addCat(v.category[0])]); put('X', [addVal(v.values[0])]); put('Y', [addVal(v.secondary?.[0] ?? v.values[1])]); if (v.series) put('Series', [addCat(v.series)]); break;
    case 'combo': put('Category', v.category.map(addCat)); put('Y', vals()); put('Y2', (v.secondary ?? []).map(addVal)); break;
    case 'table': put('Values', [...v.category.map(addCat), ...(v.series ? [addCat(v.series)] : []), ...vals()]); break;
    case 'matrix': put('Rows', v.category.map(addCat)); if (v.series) put('Columns', [addCat(v.series)]); put('Values', vals()); break;
    case 'slicer': put('Values', [addCat(v.category[0])]); break;
    case 'kpi': put('Indicator', [addVal(v.values[0])]); put('TrendLine', [addCat(v.category[0])]); if (v.secondary?.[0]) put('Goal', [addVal(v.secondary[0])]); break;
    case 'decomposition': put('Analyze', [addVal(v.values[0])]); put('ExplainBy', v.category.map(addCat)); break;
    case 'filledMap': put('Category', [addCat(v.category[0])]); put('Gradient', [addVal(v.values[0])]); break;
    case 'map': put('Category', [addCat(v.category[0])]); put('Size', [addVal(v.values[0])]); if (v.secondary?.length === 2) { put('Y', [addVal({ ...v.secondary[0], agg: 'avg' })]); put('X', [addVal({ ...v.secondary[1], agg: 'avg' })]); } break;
    case 'sankey': case 'gantt': case 'boxPlot':
      put('Values', [...v.category.map(addCat), ...(v.series ? [addCat(v.series)] : []), ...vals(), ...(v.secondary ?? []).map(addVal)]);
      skipped.push(`the ${v.type === 'sankey' ? 'Sankey diagram' : v.type === 'gantt' ? 'Gantt chart' : 'box plot'} "${v.title ?? visualType}" (Power BI has no built-in one, so it opens as a table of its fields)`);
      break;
    case 'histogram': put('Category', [addCat(v.values[0])]); put('Y', [addVal(v.values[0] && { ...v.values[0], agg: 'count', label: undefined })]);
      skipped.push(`the bins of "${v.title ?? 'Histogram'}" (in Power BI, right-click the field and choose New group > Bins)`); break;
    case 'heatmap': put('Rows', v.category.map(addCat)); if (v.series) put('Columns', [addCat(v.series)]); put('Values', vals());
      skipped.push(`the colours of "${v.title ?? 'Highlight table'}" (it opens as a matrix; add a background colour scale under Cell elements)`); break;
    case 'bullet': put('Category', v.category.map(addCat)); put('Y', [...vals(), ...(v.secondary ?? []).map(addVal)]);
      skipped.push(`"${v.title ?? 'Bullet chart'}" opens as a bar chart of the actual and target values`); break;
    case 'radar': put('Category', v.category.map(addCat)); put('Y', vals()); if (v.series) put('Series', [addCat(v.series)]);
      skipped.push(`"${v.title ?? 'Radar chart'}" opens as a line chart (Power BI has no built-in radar)`); break;
    case 'keyInfluencers': put('Analyze', [addVal(v.values[0] && { ...v.values[0], agg: v.values[0].agg ?? 'avg' })]); put('ExplainBy', v.category.map(addCat));
      skipped.push(`"${v.title ?? 'Key influencers'}" opens as a decomposition tree with the same fields (Power BI's own Key influencers visual can take them too)`); break;
    default: put('Category', v.category.map(addCat)); put('Y', vals()); if (v.series) put('Series', [addCat(v.series)]); if (v.multiples) skipped.push(`the small multiples split in "${v.title ?? visualType}" (set it again in Power BI)`);
  }
  if (!select.length) return null;
  const orderBy = v.sort ? (() => {
    const ref = v.sort.by === 'category' ? projections.Category?.[0]?.queryRef ?? projections.Group?.[0]?.queryRef : projections.Y?.[0]?.queryRef ?? projections.Values?.[0]?.queryRef;
    return ref && exprOf[ref] ? [{ Direction: v.sort.dir === 'asc' ? 1 : 2, Expression: exprOf[ref] }] : undefined;
  })() : undefined;
  const objects: Record<string, unknown> = {};
  if (v.format.showLabels !== undefined && v.type !== 'card' && v.type !== 'slicer' && v.type !== 'table' && v.type !== 'matrix') objects.labels = [{ properties: { show: bool(!!v.format.showLabels) } }];
  if (v.format.showLegend !== undefined && ['pie', 'donut', 'line', 'area', 'column', 'bar', 'stackedBar', 'stackedColumn', 'percentColumn', 'combo', 'scatter', 'treemap'].includes(v.type)) objects.legend = [{ properties: { show: bool(!!v.format.showLegend) } }];
  if (v.type === 'gauge' && v.format.target) objects.axis = [{ properties: { max: lit(`${v.format.target}D`) } }];
  if (v.type === 'slicer' && v.format.slicerStyle === 'dropdown') objects.data = [{ properties: { mode: str('Dropdown') } }];
  if (v.type === 'slicer' && v.format.slicerStyle === 'between') objects.data = [{ properties: { mode: str('Between') } }];
  return {
    ...base,
    singleVisual: {
      visualType,
      projections,
      prototypeQuery: { Version: 2, From: [...from.entries()].map(([Entity, Name]) => ({ Name, Entity, Type: 0 })), Select: select, ...(orderBy ? { OrderBy: orderBy } : {}) },
      drillFilterOtherVisuals: true,
      ...(Object.keys(objects).length ? { objects } : {}),
      ...(v.title ? { vcObjects: { title: [{ properties: { show: bool(true), text: str(v.title) } }] } } : {}),
    },
  };
}

function readme(name: string, tables: number, csvTables: string[], skipped: string[]): string {
  const lines = [
    `${name}: Power BI export from MeeBI`,
    '',
    'WHAT IS IN THIS FOLDER',
    `  ${name}.pbip            The Power BI project. Open this one.`,
    `  ${name}.Report          The report pages and visuals.`,
    `  ${name}.SemanticModel   The data model: ${tables} table${tables === 1 ? '' : 's'}, relationships and DAX measures.`,
    '  Data\\                  Every table as a CSV file.',
    '  MeeBI theme.json        The dashboard colours as a Power BI theme.',
    '  Measures.dax            Every measure in DAX, to copy by hand if you need to.',
    '',
    'OPEN IT IN POWER BI DESKTOP',
    '  1. Unzip this file to a folder on your computer.',
    `  2. Double-click ${name}.pbip (or File > Open in Power BI Desktop).`,
    '     If Power BI says projects are a preview feature, turn on',
    '     File > Options and settings > Options > Preview features > "Power BI Project (.pbip) save option",',
    '     restart Power BI Desktop and open the file again.',
    '  3. Click Home > Refresh once. The data is stored inside the project, so it loads right away.',
    '  4. Optional: View > Themes > Browse for themes > MeeBI theme.json for the same colours.',
    '  5. To keep a single file, use File > Save as and choose .pbix.',
    '',
  ];
  if (csvTables.length) lines.push(
    'LARGE TABLES',
    `  ${csvTables.join(', ')} ${csvTables.length === 1 ? 'is' : 'are'} too big to store inside the project and ${csvTables.length === 1 ? 'loads' : 'load'} from the Data folder.`,
    '  Before refreshing: Home > Transform data > Edit parameters, set "MeeBI data folder" to the full path',
    '  of the Data folder (for example C:\\Users\\you\\Downloads\\' + name + '\\Data), then click Refresh.',
    '',
  );
  lines.push(
    'IF THE PROJECT WILL NOT OPEN',
    '  Build the same model by hand: Get data > Text/CSV for each file in the Data folder,',
    '  then Modeling > New measure and paste each measure from Measures.dax.',
    '',
    'WHAT CARRIES OVER',
    '  Tables, column types and number formats, relationships, measures, report pages, visual types,',
    '  positions, titles, data labels, legends and sort order.',
    '  Filters set on visuals or pages, Top N limits, cross-filter selections and custom colours on single',
    '  visuals do not carry over; set them again in Power BI if you need them.',
    '  Measures are copied as written in MeeBI. A function that DAX does not have (for example SUMIFS)',
    '  needs a small edit in Power BI.',
  );
  if (skipped.length) lines.push('', 'LEFT OUT', ...[...new Set(skipped)].map(s => `  ${s}`));
  return lines.join('\r\n') + '\r\n';
}
