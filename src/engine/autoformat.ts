// Auto-format ("self-formatting sheet"): tidies a sheet in one step — removes
// empty rows/columns above and left of the data, styles and freezes the header
// row, picks number formats per column and fits column widths.

import type { Workbook, Sheet, Raw, CellStyle, Value } from './types';
import { insertOrDelete, getStyle, usedExtent, setStyles, patchStyle, DEFAULT_COL_WIDTH } from './workbook';
import { formatValue } from './format';
import { isFormula } from './formula/parser';

const MONEY = /revenue|sales|amount|price|cost|profit|income|spend|value|payable|receivable|balance|total|salary|fee|budget|gmv|margin/i;
const PERCENT = /%|percent|pct|rate|ratio|share|margin %|roi|growth|yield/i;
const DATE_NAME = /date|day|month|period|dob|created|updated|time/i;
const WHOLE = /count|qty|quantity|units|number|no\.?$|#|orders|items|people|headcount/i;

export interface AutoFormatResult { wb: Workbook; changes: string[] }

function emptyRow(s: Sheet, r: number) { const row = s.rows[r]; return !row || row.every(v => v === null || v === ''); }
function emptyCol(s: Sheet, c: number, rows: number) { for (let r = 0; r < rows; r++) { const v = s.rows[r]?.[c]; if (v !== null && v !== undefined && v !== '') return false; } return true; }

export function autoFormatSheet(wb0: Workbook, sid: string, getValue: (sid: string, r: number, c: number) => Value, currency = '₹'): AutoFormatResult {
  let wb = wb0;
  const changes: string[] = [];
  let sheet = wb.sheets.find(s => s.id === sid);
  if (!sheet) return { wb, changes };
  const ext0 = usedExtent(sheet);
  if (!ext0.rows) return { wb, changes };

  // 1. empty rows above and columns left of the data
  let top = 0; while (top < ext0.rows - 1 && emptyRow(sheet, top)) top++;
  if (top > 0) { wb = insertOrDelete(wb, sid, 'row', 0, -top); changes.push(`removed ${top} empty row${top > 1 ? 's' : ''} at the top`); }
  sheet = wb.sheets.find(s => s.id === sid)!;
  let left = 0; const ext1 = usedExtent(sheet);
  while (left < ext1.cols - 1 && emptyCol(sheet, left, ext1.rows)) left++;
  if (left > 0) { wb = insertOrDelete(wb, sid, 'col', 0, -left); changes.push(`removed ${left} empty column${left > 1 ? 's' : ''} on the left`); }
  sheet = wb.sheets.find(s => s.id === sid)!;
  const ext = usedExtent(sheet);

  // 2. the header row: a table's header, or the first row that is mostly text above rows with numbers
  const table = wb.tables.find(t => t.sheetId === sid);
  let header = table ? table.headerRow : -1;
  if (header < 0) {
    for (let r = 0; r < Math.min(ext.rows - 1, 15); r++) {
      const row = sheet.rows[r] ?? [];
      const filled = row.filter(v => v !== null && v !== ''), texts = filled.filter(v => typeof v === 'string' && !isFormula(v));
      const next = sheet.rows[r + 1] ?? [];
      if (filled.length >= 2 && texts.length >= filled.length * 0.8 && next.some(v => typeof v === 'number' || (typeof v === 'string' && v !== ''))) { header = r; break; }
    }
  }
  const c2 = ext.cols - 1;
  const styles: Record<string, CellStyle> = { ...sheet.styles };
  let fmtCols = 0;
  if (header >= 0) {
    if (!table) {
      const hs = setStyles({ ...sheet, styles }, { r1: header, c1: 0, r2: header, c2 }, patchStyle({ b: true, bg: '#dbe5f5', fc: '#1e3a8a' }));
      Object.assign(styles, hs.styles);
      changes.push('styled the header row');
    }
    // 3. number formats by column, for numbers that have none yet
    for (let c = 0; c <= c2; c++) {
      const name = String(sheet.rows[header]?.[c] ?? '');
      let nums = 0, frac = 0, small = 0, big = 0, total = 0, formatted = 0;
      for (let r = header + 1; r < Math.min(ext.rows, header + 2001); r++) {
        const raw: Raw = sheet.rows[r]?.[c] ?? null;
        const v = isFormula(raw) ? getValue(sid, r, c) : raw;
        if (typeof v !== 'number') continue;
        nums++; total++;
        if (!Number.isInteger(v)) frac++;
        if (Math.abs(v) <= 1.5) small++;
        if (Math.abs(v) >= 1000) big++;
        const nf = getStyle(sheet, r, c)?.nf;
        if (nf && nf !== 'General') formatted++;
      }
      if (!nums || formatted >= nums * 0.5) continue;
      let nf: string | undefined;
      if (DATE_NAME.test(name) && !WHOLE.test(name) && total && sheet.rows.slice(header + 1, header + 50).every(r => { const v = r?.[c]; return v === null || v === undefined || (typeof v === 'number' && v > 20000 && v < 80000 && Number.isInteger(v)); })) nf = 'dd-mmm-yyyy';
      else if (PERCENT.test(name) && small >= nums * 0.9) nf = '0.0%';
      else if (MONEY.test(name)) nf = `"${currency}"#,##0${frac ? '.00' : ''}`;
      else if (WHOLE.test(name) || !frac) nf = big ? '#,##0' : undefined;
      else nf = '#,##0.00';
      if (!nf) continue;
      for (let r = header + 1; r < ext.rows; r++) {
        const v = sheet.rows[r]?.[c];
        if (v === null || v === undefined || v === '') continue;
        const k = `${r}:${c}`;
        if (!styles[k]?.nf || styles[k]?.nf === 'General') styles[k] = { ...(styles[k] ?? sheet.colStyles[c] ?? {}), nf };
      }
      fmtCols++;
    }
    if (fmtCols) changes.push(`chose number formats for ${fmtCols} column${fmtCols > 1 ? 's' : ''}`);
  }
  let next: Sheet = { ...sheet, styles };
  // 4. freeze the header so it stays visible
  if (header >= 0 && header < 20 && !sheet.freeze.rows) { next = { ...next, freeze: { rows: header + 1, cols: sheet.freeze.cols } }; changes.push('froze the header row'); }
  // 5. fit column widths to the content
  const widths: Record<number, number> = { ...next.colWidths };
  let fitted = 0;
  for (let c = 0; c <= c2; c++) {
    let max = 4;
    for (let r = 0; r < Math.min(ext.rows, 800); r++) {
      const raw: Raw = next.rows[r]?.[c] ?? null;
      if (raw === null || raw === '') continue;
      const v = isFormula(raw) ? getValue(sid, r, c) : raw;
      const st = getStyle(next, r, c);
      const t = formatValue(v, st?.nf).text;
      max = Math.max(max, t.length * (st?.b || r === header ? 1.1 : 1));
    }
    const w = Math.round(Math.min(360, Math.max(56, max * 7.4 + 18)));
    if (Math.abs((widths[c] ?? DEFAULT_COL_WIDTH) - w) > 6) { widths[c] = w; fitted++; }
  }
  if (fitted) { next = { ...next, colWidths: widths }; changes.push(`fitted ${fitted} column width${fitted > 1 ? 's' : ''}`); }
  wb = { ...wb, sheets: wb.sheets.map(s => (s.id === sid ? next : s)) };
  return { wb, changes };
}
