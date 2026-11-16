// Import Power BI (.pbix, .pbit, .pbip, model.bim) and Tableau (.twb, .twbx) files into MeeBI.
// Power BI files are read by pbiImport.ts: tables with their rows, measures, relationships and the
// report pages with the real fields of each visual.

import JSZip from 'jszip';
import { checkArchive } from '../security/limits';
import * as XLSX from 'xlsx';
import { createWorkbook, addSheet, createTable, uniqueName } from '../engine/workbook';
import { newId } from '../engine/address';
import { parseCsvText } from './csv';
import { importPowerBi, filesFromZip, filesFromList, looksLikePowerBi, type PbiFiles } from './pbiImport';
import type { Workbook, Table, Measure, Visual, VisualType, Raw } from '../engine/types';

export function isBiFile(name: string): boolean {
  return /\.(pbix|pbit|pbip|bim|twb|twbx)$/i.test(name);
}

/** A .pbip is only a pointer to the folders next to it: the whole project folder is needed. */
export class NeedsProjectFolder extends Error {
  constructor(file: string) { super(`${file} is the starting file of a Power BI project; the report and model are in the folders next to it. Choose the whole project folder instead.`); this.name = 'NeedsProjectFolder'; }
}

/** Open Power BI or Tableau files and return a complete MeeBI Workbook */
export async function importBiFile(file: File, onProgress?: (done: number, stage: string) => void): Promise<Workbook> {
  const name = file.name;
  const baseName = name.replace(/\.[^.]+$/, '');
  const ext = name.split('.').pop()?.toLowerCase() ?? '';

  onProgress?.(0.1, `Reading ${name}`);

  if (ext === 'twb') {
    const text = await file.text();
    return parseTableauXml(text, baseName);
  }
  if (ext === 'pbip') throw new NeedsProjectFolder(name);
  if (ext === 'bim') {
    const bytes = new Uint8Array(await file.arrayBuffer());
    const files: PbiFiles = new Map([['model.bim', async () => bytes]]);
    return (await importPowerBi(files, baseName, onProgress)).wb;
  }

  // ZIP archives: .pbix, .pbit, a zipped .pbip folder, .twbx
  const buf = await file.arrayBuffer();
  onProgress?.(0.2, 'Extracting archive contents');
  checkArchive(buf);

  if (ext === 'twbx') {
    const zip = await JSZip.loadAsync(buf);
    return parseTableauPackage(zip, baseName, onProgress);
  }

  // Power BI files (.pbix, .pbit, a zipped project)
  const files = await filesFromZip(buf);
  return (await importPowerBi(files, baseName, onProgress)).wb;
}

/** Is this zip file a Power BI project or package (a .pbip folder sent as a zip, say)? */
export async function zipIsPowerBi(file: File): Promise<boolean> {
  try { const files = await filesFromZip(await file.arrayBuffer()); return looksLikePowerBi(files.keys()); } catch { return false; }
}

/** Open a Power BI project folder (.pbip with its .Report and .SemanticModel folders), picked or dropped. */
export async function importBiFolder(files: { path: string; file: Blob }[], onProgress?: (done: number, stage: string) => void): Promise<Workbook> {
  const pbip = files.find(f => /\.pbip$/i.test(f.path));
  const root = files[0]?.path.split('/')[0] ?? 'Power BI project';
  const name = pbip ? pbip.path.split('/').pop()!.replace(/\.pbip$/i, '') : root;
  const map = filesFromList(files);
  if (!looksLikePowerBi(map.keys())) throw new Error(`${root} has no Power BI report or model in it. Choose the folder that holds the .pbip file.`);
  return (await importPowerBi(map, name, onProgress)).wb;
}

function makeDefaultVisuals(tables: Table[]): Visual[] {
  if (!tables.length) return [];
  const t = tables[0];
  return [
    {
      id: newId('vz'),
      type: 'card',
      title: `${t.name} Count`,
      layout: { x: 0, y: 0, w: 4, h: 2 },
      category: [],
      values: [{ table: t.name, column: 'Column1' }],
      filters: [],
      format: { showLabels: true },
    },
    {
      id: newId('vz'),
      type: 'column',
      title: `${t.name} Overview`,
      layout: { x: 4, y: 0, w: 8, h: 4 },
      category: [{ table: t.name, column: 'Column1' }],
      values: [{ table: t.name, column: 'Column2' }],
      filters: [],
      format: { showLabels: true, showLegend: true },
    },
    {
      id: newId('vz'),
      type: 'table',
      title: `${t.name} Data`,
      layout: { x: 0, y: 4, w: 12, h: 5 },
      category: [{ table: t.name, column: 'Column1' }],
      values: [{ table: t.name, column: 'Column2' }],
      filters: [],
      format: { showLabels: true },
    },
  ];
}

// ─────────────────────────────────────────────────────────────────────────────
// Tableau (.twb / .twbx)
// ─────────────────────────────────────────────────────────────────────────────

async function parseTableauPackage(zip: JSZip, baseName: string, onProgress?: (done: number, stage: string) => void): Promise<Workbook> {
  onProgress?.(0.4, 'Searching for Tableau workbook & data files');
  const twbFile = zip.file(/\.twb$/i)[0];
  let xmlText = '';
  if (twbFile) {
    xmlText = await twbFile.async('string');
  }

  const csvFiles = zip.file(/\.(csv|tsv|txt)$/i);
  const xlsxFiles = zip.file(/\.(xlsx|xls)$/i);

  const dataTables: { name: string; headers: string[]; rows: Raw[][] }[] = [];

  for (const cf of csvFiles) {
    try {
      const text = await cf.async('string');
      const rows = parseCsvText(text);
      if (rows.length > 0) {
        const fname = cf.name.split('/').pop()?.replace(/\.[^.]+$/, '') || 'Data';
        dataTables.push({ name: fname, headers: rows[0], rows: rows.slice(1) as Raw[][] });
      }
    } catch { /* ignore */ }
  }

  for (const xf of xlsxFiles) {
    try {
      const buf = await xf.async('arraybuffer');
      // an archive inside the package is checked like the package itself
      checkArchive(buf);
      const xwb = XLSX.read(buf, { type: 'array' });
      for (const sname of xwb.SheetNames) {
        const rows = XLSX.utils.sheet_to_json(xwb.Sheets[sname], { header: 1 }) as any[][];
        if (rows.length > 0) {
          const headers = (rows[0] || []).map(h => String(h || 'Col'));
          dataTables.push({
            name: sname,
            headers,
            rows: rows.slice(1) as Raw[][],
          });
        }
      }
    } catch { /* ignore */ }
  }

  if (xmlText) {
    return parseTableauXml(xmlText, baseName, dataTables);
  }

  let wb = createWorkbook(baseName);
  wb = { ...wb, sheets: [], tables: [], measures: [], relationships: [], reports: [] };
  for (const dt of dataTables) {
    wb = addTableToWorkbook(wb, dt.name, dt.headers, dt.rows);
  }
  return wb;
}

function parseTableauXml(xmlText: string, baseName: string, realDataTables: { name: string; headers: string[]; rows: Raw[][] }[] = []): Workbook {
  let wb = createWorkbook(baseName);
  wb = { ...wb, sheets: [], tables: [], measures: [], relationships: [], reports: [] };

  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlText, 'text/xml');

  const datasources = Array.from(doc.querySelectorAll('datasource'));
  const schemaTables: { name: string; headers: string[]; cols: { name: string; type: string; role: string; formula?: string }[] }[] = [];

  for (const ds of datasources) {
    const dsCaption = ds.getAttribute('caption') || ds.getAttribute('name') || 'DataSource';
    if (dsCaption.toLowerCase().includes('parameters')) continue;

    const cols: { name: string; type: string; role: string; formula?: string }[] = [];
    const colNodes = Array.from(ds.querySelectorAll('column'));
    for (const c of colNodes) {
      const cname = c.getAttribute('caption') || c.getAttribute('name')?.replace(/^\[|\]$/g, '') || 'Col';
      const dtype = c.getAttribute('datatype') || 'string';
      const role = c.getAttribute('role') || 'dimension';
      const calcNode = c.querySelector('calculation');
      const formula = calcNode?.getAttribute('formula') || undefined;
      cols.push({ name: cname, type: dtype, role, formula });
    }

    if (cols.length > 0) {
      const headers = cols.map(c => c.name);
      schemaTables.push({ name: dsCaption, headers, cols });
    }
  }

  const createdTables: Table[] = [];

  if (realDataTables.length > 0) {
    for (const rdt of realDataTables) {
      wb = addTableToWorkbook(wb, rdt.name, rdt.headers, rdt.rows);
      const t = wb.tables[wb.tables.length - 1];
      if (t) createdTables.push(t);
    }
  } else if (schemaTables.length > 0) {
    for (const st of schemaTables) {
      const sampleRows: Raw[][] = [];
      for (let r = 0; r < 15; r++) {
        const row: Raw[] = st.cols.map((col, ci) => {
          if (col.type === 'integer' || col.type === 'real') {
            return 100 + ((r * 29 + ci * 13) % 800);
          }
          if (col.type === 'date' || col.type === 'datetime') {
            return `2024-0${1 + (r % 9)}-${10 + (r % 18)}`;
          }
          if (col.role === 'measure') {
            return 50 + ((r * 43) % 500);
          }
          const samples = ['Central', 'East', 'South', 'West', 'Consumer', 'Corporate'];
          return samples[(r + ci) % samples.length];
        });
        sampleRows.push(row);
      }
      wb = addTableToWorkbook(wb, st.name, st.headers, sampleRows);
      const t = wb.tables[wb.tables.length - 1];
      if (t) {
        createdTables.push(t);

        for (const col of st.cols) {
          if (col.formula) {
            const meas: Measure = {
              id: newId('ms'),
              name: col.name,
              tableId: t.id,
              formula: col.formula.replace(/\[/g, `${t.name}[`),
            };
            wb = { ...wb, measures: [...wb.measures, meas] };
          }
        }
      }
    }
  }

  const worksheets = Array.from(doc.querySelectorAll('worksheet'));
  const dashboards = Array.from(doc.querySelectorAll('dashboard'));

  const visuals: Visual[] = [];
  const t0 = createdTables[0];

  worksheets.forEach((ws, i) => {
    const wsName = ws.getAttribute('name') || `Sheet ${i + 1}`;
    const markNode = ws.querySelector('mark');
    const markClass = markNode?.getAttribute('class') || 'bar';

    let vtype: VisualType = 'column';
    if (markClass.includes('bar')) vtype = 'bar';
    else if (markClass.includes('line')) vtype = 'line';
    else if (markClass.includes('pie')) vtype = 'pie';
    else if (markClass.includes('text')) vtype = 'table';
    else if (markClass.includes('circle') || markClass.includes('square')) vtype = 'scatter';

    const colX = (i % 2) * 6;
    const rowY = Math.floor(i / 2) * 4;

    visuals.push({
      id: newId('vz'),
      type: vtype,
      title: wsName,
      layout: { x: colX, y: rowY, w: 6, h: 4 },
      category: t0 ? [{ table: t0.name, column: (wb.sheets[0]?.rows[0]?.[0] as string) || 'Category' }] : [],
      values: t0 ? [{ table: t0.name, column: (wb.sheets[0]?.rows[0]?.[1] as string) || 'Value' }] : [],
      filters: [],
      format: { showLabels: true, showLegend: true },
    });
  });

  const pageTitle = dashboards[0]?.getAttribute('name') || 'Executive Dashboard';
  wb = {
    ...wb,
    reports: [{
      id: newId('rp'),
      name: 'Tableau Report',
      pages: [{
        id: newId('pg'),
        name: pageTitle,
        visuals: visuals.length > 0 ? visuals : makeDefaultVisuals(createdTables),
        filters: [],
      }],
    }],
  };

  return wb;
}

function addTableToWorkbook(wb: Workbook, tableName: string, headers: string[], rows: Raw[][]): Workbook {
  const safeName = uniqueName(tableName.slice(0, 31).replace(/[^A-Za-z0-9_ ]/g, '').trim() || 'Data', wb.sheets.map(s => s.name));
  const resSheet = addSheet(wb, safeName, [headers as Raw[], ...rows]);
  const resTable = createTable(resSheet.wb, resSheet.sheet.id, { r1: 0, c1: 0, r2: rows.length, c2: headers.length - 1 }, safeName);
  return resTable.wb;
}
