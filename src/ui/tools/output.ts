// Putting a tool's result somewhere useful: new sheets in the open workbook, or a new workbook when
// nothing is open (on the home screen).

import type { Cell, DataSet } from '../../engine/tools/tableData';
import { addSheetFromPastedData, createWorkbookFromPastedData, type ParsedTableData } from '../../io/pasteParser';
import { useStore } from '../../store/store';
import type { Workbook } from '../../engine/types';

export interface SheetOut { ds: DataSet; preamble?: string[]; table?: boolean; /** merged cells, in the data's own rows (0 = the heading row) */ merges?: { r1: number; c1: number; r2: number; c2: number }[] }

function withMerges(wb: Workbook, sheetId: string, o: SheetOut): Workbook {
  if (!o.merges?.length) return wb;
  const top = o.preamble?.length ? o.preamble.length + 1 : 0;
  return { ...wb, sheets: wb.sheets.map(sh => (sh.id === sheetId ? { ...sh, merges: [...sh.merges, ...o.merges!.map(m => ({ r1: m.r1 + top, c1: m.c1, r2: m.r2 + top, c2: m.c2 }))] } : sh)) };
}

export function parsedFrom(ds: DataSet, title = ds.name, preamble: string[] = []): ParsedTableData {
  return {
    title, sheetName: ds.name.slice(0, 31) || 'Sheet', tableName: (ds.name.replace(/[^A-Za-z0-9_]/g, '') || 'Table'),
    headers: ds.headers, rows: ds.rows, detectedFormat: 'Tool result', rowCount: ds.rows.length, colCount: ds.headers.length, samplePreview: ds.rows.slice(0, 5),
    ...(preamble.length ? { preamble } : {}),
  };
}

/** Put `sets` into the open workbook as new sheets, or start a new workbook with them. Returns a message for the toast. */
export function sendSheets(sets: SheetOut[], title: string): string {
  const st = useStore.getState();
  const pick = sets.filter(s => s.ds.headers.length);
  if (!pick.length) return 'Nothing to send.';
  if (!st.started) {
    let wb = createWorkbookFromPastedData(parsedFrom(pick[0].ds, title, pick[0].preamble), { table: pick[0].table !== false });
    wb = withMerges(wb, wb.sheets[0].id, pick[0]);
    for (const s of pick.slice(1)) { const r = addSheetFromPastedData(wb, parsedFrom(s.ds, s.ds.name, s.preamble), { table: s.table !== false }); wb = withMerges(r.wb, r.sheetId, s); }
    st.openWorkbook(wb, `${title}: ${pick.length} sheet${pick.length > 1 ? 's' : ''}`);
    st.setView('sheet');
    return `Opened a new workbook with ${pick.length} sheet${pick.length > 1 ? 's' : ''}.`;
  }
  let first = '';
  st.commit(title, w => {
    let wb = w;
    pick.forEach((s, i) => { const r = addSheetFromPastedData(wb, parsedFrom(s.ds, s.ds.name, s.preamble), { table: s.table !== false }); wb = withMerges(r.wb, r.sheetId, s); if (i === 0) first = r.sheetId; });
    return wb;
  });
  if (first) st.setActiveSheet(first);
  st.setView('sheet');
  return `Added ${pick.length} sheet${pick.length > 1 ? 's' : ''} to this workbook.`;
}

export function download(name: string, text: string | Blob, mime = 'text/plain') {
  const blob = text instanceof Blob ? text : new Blob([text], { type: `${mime};charset=utf-8` });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

export const toCells = (rows: unknown[][]): Cell[][] => rows as Cell[][];
