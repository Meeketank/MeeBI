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
// Why no .pbit: a template file is a zip whose DataModelSchema, report Layout
// and content types follow an internal format Microsoft does not document,
// and Desktop refuses a template with any part out of place. The project
// format here is the documented one, and Desktop can turn it into a template
// with File > Save as > Power BI template (.pbit), so the export stops at .pbip.

import type { Workbook, Report } from '../engine/types';
import type { Model } from '../engine/model';
import { toCsv } from './csv';
import type { ZipEntry } from './zip';
import { buildModel, modelFiles, guid, csvName, fileSafe, FOLDER_PARAM } from './pbiModel';
import { reportFiles } from './pbiReport';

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

/** Everything Power BI needs for one report: the project files, data as CSV, a theme and notes. */
export function buildPowerBiProject(wb: Workbook, model: Model, report: Report, palette: string[]): PowerBiExport {
  const projName = fileSafe(report.name && report.name !== 'Report' ? `${wb.name} - ${report.name}` : wb.name).replace(/_/g, ' ').replace(/\s+/g, ' ').trim() || 'MeeBI';
  const root = projName;
  const sm = `${root}/${projName}.SemanticModel`, rp = `${root}/${projName}.Report`;
  const json = (o: unknown) => JSON.stringify(o, null, 2);

  const b = buildModel(wb, model, projName);
  // the report goes first: it adds measures for values such as "Sum of Revenue"
  const rep = reportFiles(wb, model, report, b, palette, rp);
  const code = pbipCodeEntries(wb, sm, root);
  const modelEntries = modelFiles(b, `${sm}/definition`, code.expressions);
  const csvTables = b.tables.filter(t => t.load === 'csv').map(t => t.name);

  const platform = (type: string) => json({ $schema: PLATFORM_SCHEMA, metadata: { type, displayName: projName }, config: { version: '2.0', logicalId: guid() } });
  const rt = report.theme;
  const theme = { name: rt ? `MeeBI ${rt.name}` : 'MeeBI', dataColors: palette, background: rt?.card ?? '#FFFFFF', foreground: rt?.foreground ?? '#0F172A', tableAccent: rt?.accent ?? palette[0] ?? '#2A78D6', ...(rt ? { good: rt.good, bad: rt.bad } : {}) };
  const daxList = [
    ...b.tables.flatMap(t => t.measures.map(m => `-- ${t.name}${m.folder ? ` (folder ${m.folder})` : ''}\n${m.name} =\n${m.expression}\n`)),
    ...b.tables.flatMap(t => t.calc.filter(c => !c.hidden).map(c => `-- Calculated column in ${t.name}\n${c.name} =\n${c.expression}\n`)),
    ...b.calcGroups.flatMap(g => g.items.map(it => `-- Calculation group ${g.name}, item ${it.name}\n${it.expression}\n`)),
  ].join('\n');

  const entries: ZipEntry[] = [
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
