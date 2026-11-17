// Export a dashboard (report) and its data model as a Power BI Project
// (.pbip), the folder format current Power BI Desktop opens directly:
//
//   <name>.pbip                         the file to open
//   <name>.SemanticModel/definition/    the model in TMDL (tables, columns, measures, relationships, ...)
//   <name>.Report/definition/           the report in PBIR (report.json, pages, visuals)
//
// The data rides inside the model as Power Query, so the project opens
// anywhere without a file path to fix. A table that came from a MeeBI query
// keeps that query, written as M, so Refresh reads the source again. Very large
// tables load from the CSV files next to the project (one folder parameter).
//
// The same build also carries the parts of a Power BI template (Version,
// DataModelSchema, DiagramLayout, Report/Layout, Settings, Metadata). The app
// downloads those alone as a .pbit, which Desktop opens with a double-click and
// fills from the Power Query steps inside, and the project folder as a zip.
// Neither has been opened in a real Power BI Desktop from this code base yet.

import type { Workbook, Report } from '../engine/types';
import type { Model } from '../engine/model';
import { deflateSync } from 'fflate';
import { toCsv } from './csv';
import type { ZipEntry } from './zip';
import { buildModel, modelFiles, modelExpressions, guid, csvName, fileSafe, FOLDER_PARAM, type ModelBuild, type DataJob } from './pbiModel';
import { reportFiles, type LayoutSection } from './pbiReport';

import { pbipCodeEntries } from './codeExport';
export { EMBED_LIMIT, pbiFormat, displayFolder, daxTable, daxColumn } from './pbiModel';
export { PBI_VISUAL, pbiVisualType, PBIR_SCHEMAS } from './pbiReport';

export const PBIP_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json';
export const PLATFORM_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json';
export const PBISM_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json';

export interface PowerBiExport {
  name: string; entries: ZipEntry[]; tables: number; measures: number; pages: number; visuals: number;
  skipped: string[]; csvTables: string[];
  /** measures or columns that need a look in Power BI (a function DAX has no match for, and the like) */
  problems: string[];
}

function toUtf16Le(str: string): Uint8Array {
  const buf = new Uint8Array(str.length * 2);
  const le = new Uint8Array(new Uint16Array([1]).buffer)[0] === 1;
  if (le) {
    const u16 = new Uint16Array(buf.buffer);
    for (let i = 0; i < str.length; i++) u16[i] = str.charCodeAt(i);
    return buf;
  }
  for (let i = 0; i < str.length; i++) {
    const code = str.charCodeAt(i);
    buf[i * 2] = code & 0xff;
    buf[i * 2 + 1] = (code >> 8) & 0xff;
  }
  return buf;
}

function contentTypesXml(): string {
  return `<?xml version="1.0" encoding="utf-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="json" ContentType="" />
  <Default Extension="xml" ContentType="application/xml" />
  <Default Extension="csv" ContentType="text/csv" />
  <Default Extension="tmdl" ContentType="text/plain" />
  <Default Extension="pbir" ContentType="application/json" />
  <Default Extension="pbism" ContentType="application/json" />
  <Default Extension="pbip" ContentType="application/json" />
  <Override PartName="/Version" ContentType="" />
  <Override PartName="/DiagramLayout" ContentType="" />
  <Override PartName="/Report/Layout" ContentType="" />
  <Override PartName="/Settings" ContentType="application/json" />
  <Override PartName="/Metadata" ContentType="application/json" />
  <Override PartName="/SecurityBindings" ContentType="" />
  <Override PartName="/DataModelSchema" ContentType="" />
  <Override PartName="/DataModel" ContentType="" />
</Types>`;
}

const SCHEMA_TYPES = new Set(['dateTime', 'int64', 'double', 'decimal', 'boolean', 'string']);
const schemaType = (t: string) => (SCHEMA_TYPES.has(t) ? t : 'string');

/** The model of a template (.pbit) as Power BI Desktop writes it: DataModelSchema, JSON in UTF-16. */
export function buildDataModelSchema(b: ModelBuild, projName: string, queries: { name: string; m: string }[] = []): Uint8Array {
  return toUtf16Le(dataModelSchemaJson(b, projName, queries));
}

export function dataModelSchemaJson(b: ModelBuild, projName: string, queries: { name: string; m: string }[] = []): string {
  const ex = modelExpressions(b, queries);
  const lines = (m: string) => m.split('\n');
  const schema = {
    name: projName,
    compatibilityLevel: 1550,
    model: {
      culture: 'en-US',
      dataAccessOptions: {
        legacyRedirects: true,
        returnErrorValuesAsNull: true,
      },
      defaultPowerBIDataSourceVersion: 'powerBI_V3',
      discourageImplicitMeasures: b.calcGroups.length > 0 || undefined,
      sourceQueryCulture: 'en-US',
      tables: [
        ...b.tables.map(t => ({
          name: t.name,
          lineageTag: guid(),
          dataCategory: t.isDate ? 'Time' : undefined,
          columns: [
            ...t.cols.map(c => ({
              name: c.name,
              dataType: schemaType(c.dataType),
              sourceColumn: c.name,
              formatString: c.format,
              lineageTag: guid(),
              summarizeBy: c.summarizeBy,
              sortByColumn: c.sortBy,
              isHidden: c.hidden || undefined,
              isKey: c.isKey || undefined,
              dataCategory: c.dataCategory,
              annotations: [{ name: 'SummarizationSetBy', value: 'Automatic' }],
            })),
            ...t.calc.map(c => ({
              name: c.name,
              dataType: schemaType(c.dataType),
              type: 'calculated',
              isDataTypeInferred: true,
              expression: c.expression,
              lineageTag: guid(),
              formatString: c.format,
              sortByColumn: c.sortBy,
              isHidden: c.hidden || undefined,
            })),
          ],
          measures: t.measures.map(m => ({
            name: m.name,
            expression: m.expression,
            formatString: m.format,
            displayFolder: m.folder,
            description: m.description,
            lineageTag: guid(),
          })),
          hierarchies: t.hierarchies.length ? t.hierarchies.map(h => ({
            name: h.name,
            lineageTag: guid(),
            levels: h.levels.map((l, ordinal) => ({ name: l.name, ordinal, column: l.column, lineageTag: guid() })),
          })) : undefined,
          partitions: [
            {
              name: t.name,
              mode: 'import',
              source: {
                type: 'm',
                expression: lines(t.m ?? ''),
              },
            },
          ],
          annotations: [{ name: 'PBI_ResultType', value: 'Table' }],
        })),
        ...b.calcGroups.map(g => ({
          name: g.name,
          calculationGroup: {
            precedence: g.precedence || undefined,
            calculationItems: g.items.map(it => ({
              name: it.name,
              expression: it.expression,
              formatStringDefinition: it.format ? { expression: `"${it.format.replace(/"/g, '""')}"` } : undefined,
            })),
          },
          columns: [
            {
              name: g.column,
              dataType: 'string',
              sourceColumn: 'Name',
              sortByColumn: 'Ordinal',
              summarizeBy: 'none',
            },
            {
              name: 'Ordinal',
              dataType: 'int64',
              sourceColumn: 'Ordinal',
              isHidden: true,
              summarizeBy: 'sum',
            },
          ],
          partitions: [
            {
              name: g.name,
              mode: 'import',
              source: {
                type: 'calculationGroup',
              },
            },
          ],
        })),
      ],
      relationships: b.relationships.map(r => ({
        name: `${r.from}_${r.fromCol}_to_${r.to}_${r.toCol}`,
        fromTable: r.from,
        fromColumn: r.fromCol,
        toTable: r.to,
        toColumn: r.toCol,
        isActive: r.active,
        crossFilteringBehavior: r.both || r.card === 'oneToOne' ? 'bothDirections' : 'oneDirection',
        fromCardinality: r.card === 'oneToOne' ? 'one' : 'many',
        toCardinality: r.card === 'manyToMany' ? 'many' : 'one',
        joinOnDateBehavior: r.dates ? 'datePartOnly' : undefined,
      })),
      roles: b.roles.map(ro => ({
        name: ro.name,
        modelPermission: 'read',
        tablePermissions: ro.filters.map(f => ({
          name: f.table,
          filterExpression: f.expression,
        })),
      })),
      expressions: ex.usesFolder || ex.extra.length ? [
        ...(ex.usesFolder ? [{ name: FOLDER_PARAM, kind: 'm', expression: lines(ex.folderM), lineageTag: guid(), annotations: [{ name: 'PBI_ResultType', value: 'Text' }] }] : []),
        ...ex.extra.map(q => ({ name: q.name, kind: 'm', expression: lines(q.m), lineageTag: guid(), annotations: [{ name: 'PBI_ResultType', value: 'Table' }] })),
      ] : undefined,
      annotations: [
        { name: 'PBI_QueryOrder', value: JSON.stringify(ex.queryOrder) },
        { name: '__PBI_TimeIntelligenceEnabled', value: ex.timeIntelligence },
        { name: 'PBIDesktopVersion', value: '2.159.1231.0' },
      ],
    },
  };
  return JSON.stringify(schema);
}

export function buildReportLayout(report: Report, layoutSections: LayoutSection[]): Uint8Array {
  const layout = {
    id: 0,
    theme: `MeeBI_${(report.theme?.name ?? 'Theme').replace(/[^A-Za-z0-9]+/g, '_')}`,
    sections: layoutSections,
  };
  return toUtf16Le(JSON.stringify(layout, null, 2));
}

/** Everything Power BI needs for one report: the PBIX container, project files, data as CSV, a theme and notes. */
export function buildPowerBiProject(wb: Workbook, model: Model, report: Report, palette: string[], only?: 'template' | 'project'): PowerBiExport {
  const projName = projectName(wb, report);
  const b = buildModel(wb, model, projName);
  return assemble(wb, model, report, palette, b, projName, only);
}

/**
 * The same export in slices: the rows are packed a block at a time with a pause between blocks
 * (`pause` gives the page a frame, so the loading screen keeps moving and Chrome never asks
 * whether to wait), and `deflate` may hand the compression to a worker.
 */
export async function buildPowerBiProjectAsync(
  wb: Workbook, model: Model, report: Report, palette: string[], only: 'template' | 'project' | undefined,
  pause: (done?: number) => Promise<void>, deflate?: (bytes: Uint8Array) => Promise<Uint8Array>,
): Promise<PowerBiExport> {
  const projName = projectName(wb, report);
  const b = buildModel(wb, model, projName, { data: false });
  await runAsync(b.dataJob(), pause, deflate);
  await pause();
  return assemble(wb, model, report, palette, b, projName, only);
}

async function runAsync(job: DataJob, pause: (done?: number) => Promise<void>, deflate?: (bytes: Uint8Array) => Promise<Uint8Array>): Promise<void> {
  let r = job.next();
  let last = performance.now();
  while (!r.done) {
    let reply: Uint8Array | undefined;
    if ('deflate' in r.value) reply = deflate ? await deflate(r.value.deflate) : deflateSync(r.value.deflate, { level: 6 });
    // pause about every 50 ms of work, not at every step
    else if (performance.now() - last > 50) { await pause(r.value.done); last = performance.now(); }
    r = job.next(reply);
  }
}

const projectName = (wb: Workbook, report: Report) => fileSafe(report.name && report.name !== 'Report' ? `${wb.name} - ${report.name}` : wb.name).replace(/_/g, ' ').replace(/\s+/g, ' ').trim() || 'MeeBI';

function assemble(wb: Workbook, model: Model, report: Report, palette: string[], b: ModelBuild, projName: string, only?: 'template' | 'project'): PowerBiExport {
  const root = projName;
  const sm = `${root}/${projName}.SemanticModel`, rp = `${root}/${projName}.Report`;
  const json = (o: unknown) => JSON.stringify(o, null, 2);

  // the report goes first: it adds measures for values such as "Sum of Revenue"
  const rep = reportFiles(wb, model, report, b, palette, rp);
  const code = pbipCodeEntries(wb, sm, root);
  const modelEntries = only === 'template' ? [] : modelFiles(b, `${sm}/definition`, code.expressions);
  const csvTables = b.tables.filter(t => t.load === 'csv').map(t => t.name);

  const platform = (type: string) => json({ $schema: PLATFORM_SCHEMA, metadata: { type, displayName: projName }, config: { version: '2.0', logicalId: guid() } });
  const rt = report.theme;
  const theme = { name: rt ? `MeeBI ${rt.name}` : 'MeeBI', dataColors: palette, background: rt?.card ?? '#FFFFFF', foreground: rt?.foreground ?? '#0F172A', tableAccent: rt?.accent ?? palette[0] ?? '#2A78D6', ...(rt ? { good: rt.good, bad: rt.bad } : {}) };
  const daxList = [
    ...b.tables.flatMap(t => t.measures.map(m => `-- ${t.name}${m.folder ? ` (folder ${m.folder})` : ''}\n${m.name} =\n${m.expression}\n`)),
    ...b.tables.flatMap(t => t.calc.filter(c => !c.hidden).map(c => `-- Calculated column in ${t.name}\n${c.name} =\n${c.expression}\n`)),
    ...b.calcGroups.flatMap(g => g.items.map(it => `-- Calculation group ${g.name}, item ${it.name}\n${it.expression}\n`)),
  ].join('\n');

  const settingsJson = JSON.stringify({
    Version: 3,
    ReportSettings: { IsRelationshipAutodetectionEnabled: false },
    QueriesSettings: { TypeDetectionEnabled: true, RunBackgroundAnalysis: true, Version: '2.97.921.0' },
  });
  const metadataJson = JSON.stringify({
    Version: 5,
    AutoCreatedRelationships: [],
    CreatedFrom: 'Cloud',
    CreatedFromRelease: '2022.05',
  });
  const diagramLayoutJson = JSON.stringify({
    version: '1.1.0',
    diagrams: [{
      ordinal: 0,
      scrollPosition: { x: 0, y: 0 },
      nodes: b.tables.map((t, idx) => ({
        location: { x: 100 + (idx % 3) * 260, y: 50 + Math.floor(idx / 3) * 200 },
        nodeIndex: t.name,
        size: { height: 200, width: 220 },
        zIndex: 0,
      })),
      name: 'All tables',
      zoomValue: 100,
      pinKeyFieldsToTop: false,
      showExtraHeaderInfo: false,
      hideKeyFieldsWhenCollapsed: false,
    }],
    selectedDiagram: 'All tables',
    defaultDiagram: 'All tables',
  });

  const template: ZipEntry[] = only === 'project' ? [] : [
    // template parts: the app downloads these alone as a .pbit (see exportPowerBiFile)
    { path: '[Content_Types].xml', data: contentTypesXml() },
    { path: 'Version', data: toUtf16Le('1.25') },
    { path: 'Settings', data: toUtf16Le(settingsJson) },
    { path: 'Metadata', data: toUtf16Le(metadataJson) },
    { path: 'DiagramLayout', data: toUtf16Le(diagramLayoutJson) },
    { path: 'DataModelSchema', data: buildDataModelSchema(b, projName, code.expressions) },
    { path: 'Report/Layout', data: buildReportLayout(report, rep.layoutSections) },
  ];
  const project: ZipEntry[] = only === 'template' ? [] : [
    { path: `${root}/${projName}.pbip`, data: json({ $schema: PBIP_SCHEMA, version: '1.0', artifacts: [{ report: { path: `${projName}.Report` } }], settings: { enableAutoRecovery: true } }) },
    { path: `${root}/.gitignore`, data: '**/.pbi/localSettings.json\n**/.pbi/cache.abf\n' },
    { path: `${sm}/definition.pbism`, data: json({ $schema: PBISM_SCHEMA, version: '4.2', settings: {} }) },
    { path: `${sm}/.platform`, data: platform('SemanticModel') },
    ...modelEntries,
    { path: `${rp}/definition.pbir`, data: json({ $schema: 'https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json', version: '4.0', datasetReference: { byPath: { path: `../${projName}.SemanticModel` } } }) },
    { path: `${rp}/.platform`, data: platform('Report') },
    ...rep.entries,
    ...b.tables.map(t => ({ path: `${root}/Data/${csvName(t.name)}`, data: '\ufeff' + toCsv([t.cols.map(c => c.name), ...t.rows.map(r => r.map(v => (v === null ? '' : String(v))))]) })),
    { path: `${root}/MeeBI theme.json`, data: json(theme) },
    { path: `${root}/Measures.dax`, data: daxList || '-- No measures\n' },
    ...code.entries,
    { path: `${root}/README.txt`, data: readme(projName, b.tables.length, csvTables, b.skipped, b.problems, b.tables.filter(t => t.load === 'query').map(t => t.name), code.notes) },
  ];
  const entries = [...template, ...project];
  return {
    name: projName, entries, tables: b.tables.length, measures: b.tables.reduce((n, t) => n + t.measures.length, 0),
    pages: rep.pages, visuals: rep.visuals, skipped: b.skipped, csvTables, problems: b.problems,
  };
}

function readme(name: string, tables: number, csvTables: string[], skipped: string[], problems: string[], queried: string[], codeNotes: string[] = []): string {
  const lines = [
    `${name}: Power BI export from MeeBI`,
    '',
    'WHAT IS IN THIS FOLDER',
    `  ${name}.pbip            The Power BI project. Open this one.`,
    `  ${name}.Report          The report pages and visuals (PBIR format).`,
    `  ${name}.SemanticModel   The data model in TMDL: ${tables} table${tables === 1 ? '' : 's'}, relationships and DAX measures.`,
    '  Data\\                  Every table as a CSV file.',
    '  MeeBI theme.json        The dashboard colours as a Power BI theme (already applied to the report).',
    '  Measures.dax            Every measure in DAX, to read or copy by hand.',
    ...(codeNotes.length ? ['  Code\\                  Every script saved in the Code studio (DAX, Power Query, SQL, Python).'] : []),
    '',
    'OPEN IT IN POWER BI DESKTOP',
    '  1. Unzip this file to a folder on your computer.',
    `  2. Double-click ${name}.pbip (or File > Open in Power BI Desktop).`,
    '     Older versions of Power BI Desktop may ask you to turn on',
    '     File > Options and settings > Options > Preview features > "Power BI Project (.pbip) save option"',
    '     and "Store semantic model using TMDL format" and "Store reports using enhanced metadata format (PBIR)".',
    '  3. Click Home > Refresh once to load the data.',
    '  4. To keep a single file, use File > Save as and choose .pbix. For a template, choose .pbit.',
    '',
  ];
  if (queried.length) lines.push(
    'QUERIES',
    `  ${queried.join(', ')} ${queried.length === 1 ? 'keeps its' : 'keep their'} MeeBI query as Power Query steps, so Refresh reads the source again.`,
    '  Power BI may ask you to sign in to the source the first time.',
    '',
  );
  for (const n of codeNotes) lines.push(...n.split('\r\n'), '');
  if (csvTables.length) lines.push(
    'LARGE TABLES',
    `  ${csvTables.join(', ')} ${csvTables.length === 1 ? 'is' : 'are'} too big to store inside the project and ${csvTables.length === 1 ? 'loads' : 'load'} from the Data folder.`,
    `  Before refreshing: Home > Transform data > Edit parameters, set "${FOLDER_PARAM}" to the full path`,
    '  of the Data folder (for example C:\\Users\\you\\Downloads\\' + name + '\\Data), then click Refresh.',
    '',
  );
  lines.push(
    'WHAT CARRIES OVER',
    '  Tables, column types and number formats, calculated columns, the calendar as the date table, relationships,',
    '  measures with their folders and formats, calculation groups, security roles, report pages, visual types,',
    '  positions, titles, data labels, legends, colours, sort order, filters, Top N limits and slicer selections.',
  );
  if (problems.length) lines.push('', 'CHECK THESE IN POWER BI', ...[...new Set(problems)].map(s => `  ${s}`));
  if (skipped.length) lines.push('', 'LEFT OUT', ...[...new Set(skipped)].map(s => `  ${s}`));
  return lines.join('\r\n') + '\r\n';
}
