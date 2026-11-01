// Getting tables into the tools: from files (Excel, CSV, JSON, XML …), from the open workbook, from
// pasted text. Each source gives a list of sheets as plain DataSets.

import * as XLSX from 'xlsx';
import { dataSetFromGrid, type Cell, type DataSet } from '../../engine/tools/tableData';
import { parseData, sniffFormat } from '../../engine/tools/formatTranslate';
import { pickHeader } from '../../io/tableHeader';
import { parsePastedData } from '../../io/pasteParser';
import { useStore } from '../../store/store';
import { usedExtent } from '../../engine/workbook';
import { isError } from '../../engine/types';
import type { Raw } from '../../engine/types';

export interface Source {
  id: string;
  /** shown in the pickers: a file name, "This workbook", "Pasted text" */
  name: string;
  sheets: DataSet[];
}

let counter = 0;
export const sourceId = () => `src${++counter}`;

export const FILE_ACCEPT = '.xlsx,.xlsm,.xls,.ods,.csv,.tsv,.txt,.json,.jsonl,.ndjson,.xml,.html,.htm,.md,.sql,.yaml,.yml,.meebi';

const SHEET_EXT = /\.(xlsx|xlsm|xlsb|xls|ods|fods|numbers)$/i;

const iso = (d: Date) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;

/** A sheet read as a DataSet; the first row is the header unless the rows say otherwise. */
export function gridToDataSet(name: string, grid: unknown[][]): DataSet {
  const trimmed = grid.filter(r => r.some(c => c !== null && c !== undefined && String(c).trim() !== ''));
  if (!trimmed.length) return { name, headers: [], rows: [] };
  const pick = pickHeader(trimmed as unknown[][]);
  // a title above the table (rows with one or two cells) is skipped
  const start = pick.header >= 0 ? pick.header : 0;
  const rows = trimmed.slice(start);
  return dataSetFromGrid(name, rows as unknown[][], { header: pick.header >= 0 });
}

export async function readFileSource(file: File): Promise<Source> {
  const name = file.name;
  if (SHEET_EXT.test(name)) {
    const wb = XLSX.read(new Uint8Array(await file.arrayBuffer()), { type: 'array', cellDates: true });
    const sheets = wb.SheetNames.map(n => {
      const aoa = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[n], { header: 1, raw: true, defval: null, blankrows: true });
      return gridToDataSet(n, aoa.map(r => r.map(c => (c instanceof Date ? iso(c) : (c as Cell)))));
    }).filter(s => s.headers.length);
    if (!sheets.length) throw new Error('That workbook has no data in it.');
    return { id: sourceId(), name, sheets };
  }
  if (/\.meebi$/i.test(name)) {
    const { loadWorkbookFile } = await import('../grid/CompareDialog');
    const { CalcEngine } = await import('../../engine/calc');
    const wb = await loadWorkbookFile(file, 'dmy');
    const eng = new CalcEngine(wb);
    return {
      id: sourceId(), name,
      sheets: wb.sheets.map(sh => {
        const ext = usedExtent(sh);
        return gridToDataSet(sh.name, Array.from({ length: ext.rows }, (_, r) => Array.from({ length: ext.cols }, (_, c) => { const v = eng.getValue(sh.id, r, c); return isError(v) ? v.code : (v as Cell); })));
      }).filter(s => s.headers.length),
    };
  }
  const buf = new Uint8Array(await file.arrayBuffer());
  const text = new TextDecoder('utf-8').decode(buf);
  const ds = parseData(text, sniffFormat(text, name), name.replace(/\.[^.]+$/, ''));
  return { id: sourceId(), name, sheets: [ds] };
}

/** The open workbook's sheets, with formulas worked out. */
export function workbookSource(): Source | null {
  const s = useStore.getState();
  if (!s.started) return null;
  const sheets = s.wb.sheets.map(sh => {
    const ext = usedExtent(sh);
    const grid = Array.from({ length: ext.rows }, (_, r) => Array.from({ length: ext.cols }, (_, c) => {
      const v = s.engine.getValue(sh.id, r, c);
      return isError(v) ? v.code : (v as Cell);
    }));
    return gridToDataSet(sh.name, grid);
  }).filter(d => d.headers.length);
  return { id: 'this-workbook', name: 'This workbook', sheets };
}

export function pastedSource(text: string, html = ''): Source | null {
  if (!text.trim() && !html) return null;
  const p = parsePastedData(text, html);
  if (!p.rowCount) return null;
  return { id: sourceId(), name: 'Pasted text', sheets: [{ name: p.sheetName, headers: p.headers, rows: p.rows as Cell[][] }] };
}

/** Rows as sheet values, for writing to a workbook. */
export const toRaw = (ds: DataSet): Raw[][] => [ds.headers, ...ds.rows].map(r => r.map(c => (c === null ? null : (c as Raw))));
