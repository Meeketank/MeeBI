// Tables as real Excel tables (table parts with their columns, filter
// buttons, banded style and Total Row), and the Total Row read back.

import type { Table, TotalFn, Workbook } from '../engine/types';
import type { CalcEngine } from '../engine/calc';
import { colToLetters } from '../engine/address';
import { totalFnOf } from '../engine/tableTotals';
import { addRel, addOverride, insertInWorksheet } from './xlsxCharts';

type Zip = import('jszip');
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unxml = (t: string) => t.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

// Excel's names for the Total Row functions
const FN_OUT: Record<Exclude<TotalFn, 'none'>, string> = { sum: 'sum', average: 'average', count: 'count', countNums: 'countNums', min: 'min', max: 'max', stdDev: 'stdDev', var: 'var' };
const FN_IN = Object.fromEntries(Object.entries(FN_OUT).map(([k, v]) => [v, k])) as Record<string, TotalFn>;

export interface TablePlan { table: Table; sheetIndex: number; headers: string[]; /** per column: the formula every data row has (a calculated column), as written in the file */ calc?: (string | undefined)[] }

/**
 * Tables Excel can hold as tables: headings typed as text, all different, and no merged cells.
 * The rest keep only a filter.
 */
export function planTables(wb: Workbook, engine: CalcEngine): TablePlan[] {
  const out: TablePlan[] = [];
  for (const t of wb.tables) {
    // a table MeeBI found in a plain range of the opened file goes back as the plain range it was
    if (t.detected) continue;
    const si = wb.sheets.findIndex(s => s.id === t.sheetId);
    if (si < 0) continue;
    const sheet = wb.sheets[si];
    const info = engine.tableInfo(t);
    if (!info) continue;
    const raw = (c: number) => sheet.rows[t.headerRow]?.[c];
    let ok = info.headers.every((h, i) => typeof raw(t.c1 + i) === 'string' && !String(raw(t.c1 + i)).startsWith('=') && h.trim() !== '');
    ok = ok && new Set(info.headers.map(h => h.toLowerCase())).size === info.headers.length;
    const last = t.endRow + (t.totals ? 1 : 0);
    ok = ok && !sheet.merges.some(m => m.r1 <= last && m.r2 >= t.headerRow && m.c1 <= t.c2 && m.c2 >= t.c1);
    // tables on one sheet must not overlap
    ok = ok && !out.some(p => p.table.sheetId === t.sheetId && p.table.headerRow <= last && p.table.endRow + (p.table.totals ? 1 : 0) >= t.headerRow && p.table.c1 <= t.c2 && p.table.c2 >= t.c1);
    if (ok && /^[A-Za-z_\\][A-Za-z0-9_.]*$/.test(t.name)) out.push({ table: t, sheetIndex: si, headers: info.headers });
  }
  return out;
}

export function tableXml(p: TablePlan, id: number): string {
  const t = p.table;
  const last = t.endRow + (t.totals ? 1 : 0);
  const ref = `${colToLetters(t.c1)}${t.headerRow + 1}:${colToLetters(t.c2)}${last + 1}`;
  const filterRef = `${colToLetters(t.c1)}${t.headerRow + 1}:${colToLetters(t.c2)}${t.endRow + 1}`;
  const cols = p.headers.map((h, i) => {
    const fn = t.totals?.[h] ?? 'none';
    const extra = !t.totals ? '' : fn !== 'none' ? ` totalsRowFunction="${FN_OUT[fn]}"` : i === 0 ? ' totalsRowLabel="Total"' : '';
    const calc = p.calc?.[i];
    return calc ? `<tableColumn id="${i + 1}" name="${esc(h)}"${extra}><calculatedColumnFormula>${esc(calc)}</calculatedColumnFormula></tableColumn>` : `<tableColumn id="${i + 1}" name="${esc(h)}"${extra}/>`;
  }).join('');
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    + `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${id}" name="${esc(t.name)}" displayName="${esc(t.name)}" ref="${ref}"${t.totals ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}>`
    + `<autoFilter ref="${filterRef}"/><tableColumns count="${p.headers.length}">${cols}</tableColumns>`
    + `<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="${t.banded === false ? 0 : 1}" showColumnStripes="0"/></table>`;
}

/** Write table parts into a finished .xlsx. */
export async function addTableParts(zip: Zip, plans: TablePlan[]) {
  if (!plans.length) return;
  let n = 1;
  const bySheet = new Map<number, string[]>();
  for (const p of plans) {
    while (zip.file(`xl/tables/table${n}.xml`)) n++;
    zip.file(`xl/tables/table${n}.xml`, tableXml(p, n));
    await addOverride(zip, `/xl/tables/table${n}.xml`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml');
    const rid = await addRel(zip, `xl/worksheets/_rels/sheet${p.sheetIndex + 1}.xml.rels`, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table', `../tables/table${n}.xml`, 'rIdTbl');
    bySheet.set(p.sheetIndex, [...(bySheet.get(p.sheetIndex) ?? []), rid]);
    n++;
  }
  for (const [si, rids] of bySheet) {
    const path = `xl/worksheets/sheet${si + 1}.xml`;
    let xml = await zip.file(path)!.async('string');
    const parts = rids.map(r => `<tablePart r:id="${r}"/>`).join('');
    if (/<tableParts\b[^>]*>/.test(xml)) xml = xml.replace(/<tableParts\b([^>]*)count="(\d+)"([^>]*)>/, (_m, a, c, b) => `<tableParts${a}count="${+c + rids.length}"${b}>`).replace('</tableParts>', parts + '</tableParts>');
    else xml = insertInWorksheet(xml, `<tableParts count="${rids.length}">${parts}</tableParts>`, ['extLst']);
    if (!/xmlns:r=/.test(xml.slice(0, xml.indexOf('>', xml.indexOf('<worksheet'))))) xml = xml.replace('<worksheet', '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"');
    zip.file(path, xml);
  }
}

/** The Total Row of a table part (column heading to function), or undefined without one. */
export function readTotals(tableXmlText: string, totalCells?: (i: number) => unknown): Record<string, TotalFn> | undefined {
  const head = /<table\b[^>]*>/.exec(tableXmlText)?.[0] ?? '';
  if (!/totalsRowCount="[1-9]/.test(head)) return undefined;
  const out: Record<string, TotalFn> = {};
  [...tableXmlText.matchAll(/<tableColumn\b([^>]*?)\/?>/g)].forEach((m, i) => {
    const name = unxml(/\bname="([^"]*)"/.exec(m[1])?.[1] ?? '');
    const fn = /\btotalsRowFunction="([^"]*)"/.exec(m[1])?.[1];
    out[name] = (fn && FN_IN[fn]) || (fn === 'custom' ? totalFnOf(totalCells?.(i)) ?? 'none' : 'none');
  });
  return out;
}
