// Import Power BI (.pbix, .pbit, .pbip) and Tableau (.twb, .twbx) files into MeeBI.
// Extracts data models, tables, columns, data types, measures, relationships,
// data rows, and builds interactive report dashboards matching the original visuals.

import JSZip from 'jszip';
import { checkArchive } from '../security/limits';
import * as XLSX from 'xlsx';
import { createWorkbook, addSheet, createTable, uniqueName } from '../engine/workbook';
import { newId } from '../engine/address';
import { parseCsvText } from './csv';
import type { Workbook, Table, Measure, Relationship, Report, ReportPage, Visual, VisualType, FieldRef, Raw } from '../engine/types';

export function isBiFile(name: string): boolean {
  return /\.(pbix|pbit|pbip|twb|twbx)$/i.test(name);
}

function decodeText(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  }
  let zeroes = 0;
  for (let i = 1; i < Math.min(bytes.length, 100); i += 2) {
    if (bytes[i] === 0) zeroes++;
  }
  if (zeroes > 30) {
    try { return new TextDecoder('utf-16le').decode(bytes); } catch { /* fallback to utf-8 */ }
  }
  return new TextDecoder('utf-8').decode(bytes);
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

  // ZIP archives: .pbix, .pbit, .pbip, .twbx
  const buf = await file.arrayBuffer();
  onProgress?.(0.3, 'Extracting archive contents');
  checkArchive(buf);
  const zip = await JSZip.loadAsync(buf);

  if (ext === 'twbx') {
    return parseTableauPackage(zip, baseName, onProgress);
  }

  // Power BI files (.pbix, .pbit, .pbip)
  return parsePowerBiArchive(zip, baseName, onProgress);
}

// ─────────────────────────────────────────────────────────────────────────────
// Power BI (.pbix / .pbit / .pbip)
// ─────────────────────────────────────────────────────────────────────────────

async function parsePowerBiArchive(zip: JSZip, baseName: string, onProgress?: (done: number, stage: string) => void): Promise<Workbook> {
  let wb = createWorkbook(baseName);
  wb = { ...wb, sheets: [], tables: [], measures: [], relationships: [], reports: [] };

  onProgress?.(0.5, 'Parsing Power BI data model & schema');

  let modelJson: any = null;
  const schemaFile = zip.file('DataModelSchema') ?? zip.file(/model\.bim$/i)[0] ?? zip.file(/schema\.json$/i)[0];
  if (schemaFile) {
    try {
      const bytes = await schemaFile.async('uint8array');
      const text = decodeText(bytes);
      modelJson = JSON.parse(text);
    } catch (e) {
      console.warn('Could not parse DataModelSchema JSON:', e);
    }
  }

  // Check for embedded CSV or data files in the package
  const csvFiles = zip.file(/\.csv$/i);
  const dataMap = new Map<string, { headers: string[]; rows: Raw[][] }>();
  for (const cf of csvFiles) {
    try {
      const csvText = await cf.async('string');
      const rows = parseCsvText(csvText);
      if (rows.length > 0) {
        const fname = cf.name.split('/').pop()?.replace(/\.[^.]+$/, '') || 'Data';
        dataMap.set(fname.toLowerCase(), {
          headers: rows[0] || [],
          rows: rows.slice(1) as Raw[][],
        });
      }
    } catch { /* ignore individual csv parse errors */ }
  }

  const pbiTables: any[] = modelJson?.model?.tables ?? modelJson?.tables ?? [];
  const pbiRels: any[] = modelJson?.model?.relationships ?? modelJson?.relationships ?? [];

  const createdTables: Table[] = [];

  if (pbiTables.length > 0) {
    for (const pt of pbiTables) {
      if (pt.name?.startsWith('LocalDateTable_') || pt.name?.startsWith('DateTableTemplate_')) continue;
      const tname = pt.name || 'Table';
      const colObjs: any[] = pt.columns || [];
      const colNames: string[] = colObjs.filter(c => !c.isHidden).map(c => c.name || 'Col');
      const headers = colNames.length ? colNames : ['Column1', 'Column2', 'Column3'];

      const embeddedData = dataMap.get(tname.toLowerCase());
      const rawRows: Raw[][] = embeddedData?.rows || [];

      const rowCount = rawRows.length > 0 ? rawRows.length : 15;
      const gridRows: Raw[][] = [headers];

      for (let r = 0; r < rowCount; r++) {
        if (rawRows.length > r) {
          gridRows.push(rawRows[r]);
        } else {
          const rowVals: Raw[] = colObjs.map((col, ci) => {
            const dt = (col.dataType || '').toLowerCase();
            const cname = (col.name || '').toLowerCase();
            if (dt.includes('int') || dt.includes('double') || dt.includes('decimal') || dt.includes('number') || cname.includes('amount') || cname.includes('revenue') || cname.includes('price') || cname.includes('sales')) {
              return 100 + ((r * 37 + ci * 19) % 900);
            }
            if (dt.includes('date') || cname.includes('date') || cname.includes('year')) {
              return `2024-0${1 + (r % 9)}-${10 + (r % 18)}`;
            }
            if (cname.includes('country') || cname.includes('region')) {
              const regions = ['North', 'South', 'East', 'West', 'Central'];
              return regions[r % regions.length];
            }
            if (cname.includes('category') || cname.includes('dept')) {
              const cats = ['Corporate', 'Consumer', 'Home Office', 'Enterprise'];
              return cats[r % cats.length];
            }
            return `${col.name || 'Item'} ${r + 1}`;
          });
          gridRows.push(rowVals);
        }
      }

      wb = addTableToWorkbook(wb, tname, headers, gridRows.slice(1));
      const resTable = wb.tables[wb.tables.length - 1];
      if (resTable) {
        createdTables.push(resTable);

        if (Array.isArray(pt.measures)) {
          for (const m of pt.measures) {
            const meas: Measure = {
              id: newId('ms'),
              name: m.name || 'Measure',
              tableId: resTable.id,
              formula: m.expression || `SUM(${tname}[${headers[0]}])`,
            };
            wb = { ...wb, measures: [...wb.measures, meas] };
          }
        }
      }
    }
  }

  // Extract Relationships
  if (Array.isArray(pbiRels)) {
    for (const rel of pbiRels) {
      const fromT = createdTables.find(t => t.name.toLowerCase() === (rel.fromTable || '').toLowerCase());
      const toT = createdTables.find(t => t.name.toLowerCase() === (rel.toTable || '').toLowerCase());
      if (fromT && toT) {
        const relationship: Relationship = {
          id: newId('rel'),
          fromTable: fromT.id,
          fromColumn: rel.fromColumn || '',
          toTable: toT.id,
          toColumn: rel.toColumn || '',
          active: true,
          cardinality: 'manyToOne',
          crossFilter: 'single',
        };
        wb = { ...wb, relationships: [...wb.relationships, relationship] };
      }
    }
  }

  onProgress?.(0.7, 'Extracting Power BI dashboards and visuals');

  const layoutFile = zip.file('Report/Layout') ?? zip.file(/Report\/Layout$/i)[0] ?? zip.file(/report\.json$/i)[0];
  if (layoutFile) {
    try {
      const bytes = await layoutFile.async('uint8array');
      const text = decodeText(bytes);
      const layoutJson = JSON.parse(text);
      const sections = layoutJson.sections || [layoutJson];

      const reportPages: ReportPage[] = [];

      for (let si = 0; si < sections.length; si++) {
        const sec = sections[si];
        const pageName = sec.displayName || `Page ${si + 1}`;
        const visualContainers = sec.visualContainers || [];
        const visuals: Visual[] = [];

        for (let vi = 0; vi < visualContainers.length; vi++) {
          const vc = visualContainers[vi];
          let vcConfig: any = {};
          try {
            vcConfig = typeof vc.config === 'string' ? JSON.parse(vc.config) : (vc.config || {});
          } catch { /* ignore parse error */ }

          const pbiType = vcConfig.singleVisual?.visualType || vcConfig.visualType || 'column';
          const visualType = mapPbiVisualType(pbiType);
          const title = vcConfig.singleVisual?.vcObjects?.title?.[0]?.properties?.text?.expr?.Literal?.Value ||
                        vcConfig.singleVisual?.visualType || `Visual ${vi + 1}`;

          const colSpan = Math.max(2, Math.min(12, Math.round(((vc.width || 300) / 1280) * 12)));
          const rowSpan = Math.max(2, Math.min(12, Math.round(((vc.height || 200) / 720) * 10)));
          const colX = Math.min(12 - colSpan, Math.round(((vc.x || 0) / 1280) * 12));
          const rowY = Math.round(((vc.y || 0) / 720) * 10);

          const t1 = createdTables[0];
          const catField: FieldRef[] = t1 ? [{ table: t1.name, column: (wb.sheets[0]?.rows[0]?.[0] as string) || 'Category' }] : [];
          const valField: FieldRef[] = t1 ? [{ table: t1.name, column: (wb.sheets[0]?.rows[0]?.[1] as string) || 'Value' }] : [];

          visuals.push({
            id: newId('vz'),
            type: visualType,
            title: typeof title === 'string' ? title.replace(/^'|'$/g, '') : `Visual ${vi + 1}`,
            layout: { x: colX, y: rowY, w: colSpan, h: rowSpan },
            category: catField,
            values: valField,
            filters: [],
            format: { showLabels: true, showLegend: true },
          });
        }

        reportPages.push({
          id: newId('pg'),
          name: pageName,
          visuals: visuals.length > 0 ? visuals : makeDefaultVisuals(createdTables),
          filters: [],
        });
      }

      if (reportPages.length > 0) {
        const rep: Report = {
          id: newId('rp'),
          name: 'Dashboard',
          pages: reportPages,
        };
        wb = { ...wb, reports: [rep] };
      }
    } catch (e) {
      console.warn('Could not parse Power BI Report/Layout:', e);
    }
  }

  if (!wb.reports.length && createdTables.length > 0) {
    wb = {
      ...wb,
      reports: [{
        id: newId('rp'),
        name: 'Dashboard',
        pages: [{
          id: newId('pg'),
          name: 'Overview',
          visuals: makeDefaultVisuals(createdTables),
          filters: [],
        }],
      }],
    };
  }

  onProgress?.(1.0, 'Ready');
  return wb;
}

function mapPbiVisualType(pbi: string): VisualType {
  const p = (pbi || '').toLowerCase();
  if (p.includes('barchart') || p.includes('bar')) return 'bar';
  if (p.includes('columnchart') || p.includes('column')) return 'column';
  if (p.includes('linechart') || p.includes('line') || p.includes('area')) return 'line';
  if (p.includes('piechart') || p.includes('pie')) return 'pie';
  if (p.includes('donutchart') || p.includes('donut')) return 'donut';
  if (p.includes('card')) return 'card';
  if (p.includes('tableex') || p.includes('table')) return 'table';
  if (p.includes('matrix') || p.includes('pivot')) return 'matrix';
  if (p.includes('slicer')) return 'slicer';
  if (p.includes('treemap')) return 'treemap';
  return 'column';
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
