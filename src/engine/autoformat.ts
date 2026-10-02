// Auto-format ("self-formatting sheet"): tidies a sheet in one step, the way a
// careful analyst would — removes empty rows/columns above and left of the
// data, styles a title above the table, makes the heading row bold, centred
// and wrapped, aligns each column by what it holds (text left, numbers right,
// dates, yes/no values, codes and short groups centred), picks number formats
// (money, %, days, rates, plain integers — never thousands separators in IDs),
// bolds a totals row, freezes the heading, fits column widths and fixes any
// text that can't be read on its fill colour.

import type { Workbook, Sheet, Raw, CellStyle, Value, Range } from './types';
import { insertOrDelete, getStyle, usedExtent, DEFAULT_COL_WIDTH } from './workbook';
import { formatValue, isDateFormat } from './format';
import { isFormula } from './formula/parser';
import { profileColumn, type ColumnProfile } from './understand';
import { readableOn, contrastRatio } from './color';
import { detectTables } from '../io/detect';

const MONEY = /revenue|sales|amount|price|cost|profit|income|spend|value|payable|receivable|balance|total|salary|fee|budget|gmv|margin|ctc|pay\b|wage|invoice|expense/i;
const PERCENT = /%|percent|pct|rate|ratio|share|margin %|roi|growth|yield/i;
const DATE_NAME = /date|day|month|period|dob|created|updated|time/i;
const WHOLE = /count|qty|quantity|units|number|no\.?$|#|orders|items|people|headcount/i;
const ID_WORD = /(^|[\s_\-./(])(id|ids|code|no|nos|num|number|key|sku|uuid|ref|zip|pin|pincode|phone|mobile|account|acct)\.?\)?\s*$|\b(id|code|phone|mobile|zip|pin)\b/i;
const ID_NAME = { test: (n: string) => ID_WORD.test(n) || /[a-z](ID|Id|No|Code)$/.test(n) };
const TOTAL_ROW = /^\s*(grand\s+)?(sub)?\s*totals?\b/i;

export interface AutoFormatResult { wb: Workbook; changes: string[] }

function emptyRow(s: Sheet, r: number) { const row = s.rows[r]; return !row || row.every(v => v === null || v === ''); }
function emptyCol(s: Sheet, c: number, rows: number) { for (let r = 0; r < rows; r++) { const v = s.rows[r]?.[c]; if (v !== null && v !== undefined && v !== '') return false; } return true; }
const filled = (v: unknown) => v !== null && v !== undefined && v !== '';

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

  // 2. the tables: workbook tables, then detected blocks (titles above the headings, several
  //    tables on one sheet, a second table stacked right under the first), else the first mostly-text row
  const findBlocks = (sh: Sheet): Range[] => {
    const own = wb.tables.filter(t => t.sheetId === sid).map(t => ({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }));
    const out: Range[] = [...own, ...detectTables(sh, own).map(d => d.range)];
    if (!out.length) {
      const e = usedExtent(sh);
      for (let r = 0; r < Math.min(e.rows - 1, 15); r++) {
        const row = sh.rows[r] ?? [];
        const f = row.filter(filled), texts = f.filter(v => typeof v === 'string' && !isFormula(v));
        if (f.length >= 2 && texts.length >= f.length * 0.8 && (sh.rows[r + 1] ?? []).some(filled)) { out.push({ r1: r, c1: 0, r2: e.rows - 1, c2: e.cols - 1 }); break; }
      }
    }
    return out.sort((a, b) => a.r1 - b.r1 || a.c1 - b.c1);
  };
  let blocks = findBlocks(sheet);
  const added: number[] = [];

  // 3. give stacked tables room: a blank row between tables that touch, so each reads as its own table
  const touching = blocks.filter(b => blocks.some(a => a !== b && a.r2 === b.r1 - 1 && a.c1 <= b.c2 && b.c1 <= a.c2)).map(b => b.r1).sort((a, b) => b - a);
  if (touching.length) {
    for (const r of [...new Set(touching)]) { wb = insertOrDelete(wb, sid, 'row', r, 1); added.push(r); }
    changes.push(`added a blank row between ${touching.length + 1} stacked tables`);
    sheet = wb.sheets.find(s => s.id === sid)!;
    blocks = findBlocks(sheet);
  }
  const ext = usedExtent(sheet);
  // formula results come from the engine, which still sees the sheet as it was before rows moved
  const ins = [...added].sort((a, b) => a - b);
  const oldRow = (r: number) => { let o = r; ins.forEach((p, i) => { if (r > p + i) o--; }); return o + top; };
  const val = (r: number, c: number): Value => { const raw: Raw = sheet!.rows[r]?.[c] ?? null; return isFormula(raw) ? getValue(sid, oldRow(r), c + left) : raw; };
  const tableAt = (b: Range) => wb.tables.find(t => t.sheetId === sid && t.headerRow === b.r1 && t.c1 === b.c1);

  const styles: Record<string, CellStyle> = { ...sheet.styles };
  const colStyles: Record<number, CellStyle> = { ...sheet.colStyles };
  const rowHeights: Record<number, number> = { ...sheet.rowHeights };
  const put = (r: number, c: number, patch: CellStyle) => { const k = `${r}:${c}`; styles[k] = { ...(styles[k] ?? {}), ...patch }; };
  // a column that holds more than one table gets its formats cell by cell; otherwise the column carries them
  // (one entry instead of one per row keeps big sheets quick to edit and save)
  const shared = (c: number) => blocks.filter(b => c >= b.c1 && c <= b.c2).length > 1;
  const headings = new Set<string>();
  const firstProfiles: (ColumnProfile | null)[] = [];
  let fmtCols = 0, titled = 0, totals = 0;
  const alignedCols = new Set<number>();

  for (const block of blocks) {
    const header = block.r1, { c1, c2 } = block;
    const table = tableAt(block);
    const profiles: (ColumnProfile | null)[] = [];
    let r2 = block.r2;
    // 4. a title above the headings ("ROG Report v1"), looking only as far up as the table above
    const above = blocks.filter(b => b !== block && b.r2 < header && b.c1 <= c2 && c1 <= b.c2).reduce((m, b) => Math.max(m, b.r2), -1);
    let t = 0;
    for (let r = above + 1; r < header; r++) {
      const cells = (sheet.rows[r] ?? []).map((v, c) => ({ v, c })).filter(x => filled(x.v) && x.c >= c1 && x.c <= c2);
      if (!cells.length || cells.length > 2) continue;
      cells.forEach(({ c }, i) => put(r, c, i === 0 && t === 0 ? { b: true, fs: 16, fc: '#1f3864', ha: 'left' } : { b: true, fc: '#334155', ha: 'left' }));
      if (t === 0) rowHeights[r] = Math.max(rowHeights[r] ?? 0, 28);
      t++;
    }
    titled += t;

    // 5. totals row at the bottom
    let totalRow = -1;
    for (let r = r2 + 1; r <= Math.min(ext.rows - 1, r2 + 2); r++) if (typeof sheet.rows[r]?.[c1] === 'string' && TOTAL_ROW.test(String(sheet.rows[r]![c1]))) totalRow = r;
    if (totalRow < 0 && typeof sheet.rows[r2]?.[c1] === 'string' && TOTAL_ROW.test(String(sheet.rows[r2]![c1]))) { totalRow = r2; r2--; }

    // 6. understand each column, then align and format it
    for (let c = c1; c <= c2; c++) {
      const name = String(val(header, c) ?? '').trim();
      const vals: Value[] = [];
      let nums = 0, dateFmt = 0;
      for (let r = header + 1; r <= Math.min(r2, header + 3000); r++) {
        const v = val(r, c); vals.push(v);
        if (typeof v === 'number') { nums++; const nf = getStyle(sheet, r, c)?.nf; if (nf && isDateFormat(nf)) dateFmt++; }
      }
      const texts = vals.filter(v => typeof v === 'string' && v !== '').length;
      const looksDate = nums > 0 && (dateFmt >= nums * 0.5 || (DATE_NAME.test(name) && !WHOLE.test(name) && vals.every(v => v === null || v === '' || (typeof v === 'number' && v > 20000 && v < 80000 && Number.isInteger(v)))));
      const type = nums > 0 && nums >= texts ? (looksDate ? 'date' : 'number') : 'text';
      const p = name ? profileColumn(name, c, type, vals, vals.length, 0) : null;
      profiles.push(p);
      if (!p || !vals.length) continue;
      const own = !shared(c);
      // alignment by meaning
      const avgLen = texts ? vals.reduce((s: number, v) => s + (typeof v === 'string' ? v.length : 0), 0) / texts : 0;
      const isId = p.role === 'id' || ID_NAME.test(name);
      const center = p.role === 'date' || p.role === 'flag' || p.role === 'bucket' || (isId && avgLen <= 16) || (p.role === 'category' && avgLen > 0 && avgLen <= 10 && p.distinct <= 20);
      const ha: CellStyle['ha'] = center ? 'center' : type === 'number' ? 'right' : 'left';
      const wrap = type === 'text' && avgLen > 50;
      const look: CellStyle = { ha, ...(wrap ? { wrap: true, va: 'top' } : {}) };
      if (own) {
        const cur = colStyles[c] ?? {};
        if (cur.ha !== ha) { colStyles[c] = { ...cur, ...look }; alignedCols.add(c); }
      } else {
        for (let r = header + 1; r <= r2; r++) if (filled(sheet.rows[r]?.[c])) put(r, c, look);
        alignedCols.add(c);
      }

      // number formats, for numbers that have none yet
      if (type === 'text') continue;
      let fmtd = 0, frac = 0, small = 0, big = 0, n = 0;
      vals.forEach((v, i) => {
        if (typeof v !== 'number') return;
        n++;
        if (!Number.isInteger(v)) frac++;
        if (Math.abs(v) <= 1.5) small++;
        if (Math.abs(v) >= 1000) big++;
        const nf = getStyle(sheet!, header + 1 + i, c)?.nf;
        if (nf && nf !== 'General') fmtd++;
      });
      if (!n || fmtd >= n * 0.5) continue;
      let nf: string | undefined;
      if (type === 'date') nf = 'dd-mmm-yyyy';
      else if (isId) nf = '0';
      else if (p.kind === 'percent' || (PERCENT.test(name) && small >= n * 0.9)) nf = small >= n * 0.9 ? '0.0%' : '0.0"%"';
      else if (p.kind === 'money' || (MONEY.test(name) && p.kind !== 'rate' && p.kind !== 'duration')) nf = `"${currency}"#,##0${frac ? '.00' : ''}`;
      else if (p.kind === 'rate' && /price|rate|cost|fee/i.test(name)) nf = frac ? '#,##0.00' : '#,##0';
      else if (p.kind === 'year') nf = '0';
      else if (WHOLE.test(name) || !frac) nf = big ? '#,##0' : undefined;
      else nf = '#,##0.00';
      if (!nf) continue;
      if (own) colStyles[c] = { ...(colStyles[c] ?? {}), nf };
      for (let r = header + 1; r <= r2; r++) {
        const k = `${r}:${c}`;
        const cur = styles[k];
        if (own) { if (cur?.nf === 'General') { const { nf: _drop, ...rest } = cur; void _drop; if (Object.keys(rest).length) styles[k] = rest; else delete styles[k]; } continue; }
        if (!filled(sheet.rows[r]?.[c])) continue;
        if (!cur?.nf || cur.nf === 'General') styles[k] = { ...(cur ?? {}), nf };
      }
      fmtCols++;
    }

    // 7. the heading row: bold, centred, wrapped; a fill only where no table theme draws one
    for (let c = c1; c <= c2; c++) {
      if (!filled(sheet.rows[header]?.[c])) continue;
      headings.add(`${header}:${c}`);
      put(header, c, table ? { b: true, ha: 'center', va: 'middle', wrap: true } : { b: true, ha: 'center', va: 'middle', wrap: true, bg: '#dbe5f5', fc: '#1e3a8a', bd: { b: '#94a3b8' } });
    }
    if (totalRow >= 0) {
      for (let c = c1; c <= c2; c++) put(totalRow, c, { b: true, bd: { t: '#1f3864', b: '#1f3864' } });
      totals++;
    }
    if (block === blocks[0]) firstProfiles.push(...profiles);
  }
  if (titled) changes.push(titled > 1 ? `styled ${titled} titles` : 'styled the title');
  const aligned = alignedCols.size;
  if (aligned) changes.push(`aligned ${aligned} column${aligned > 1 ? 's' : ''} by what they hold`);
  if (fmtCols) changes.push(`chose number formats for ${fmtCols} column${fmtCols > 1 ? 's' : ''}`);
  if (blocks.length) changes.push(blocks.length > 1 ? `styled the heading rows of ${blocks.length} tables` : 'styled the heading row');
  if (totals) changes.push(totals > 1 ? `made ${totals} totals rows bold` : 'made the totals row bold');
  const block: Range | null = blocks[0] ?? null;
  const header = block ? block.r1 : -1;
  const profiles = firstProfiles;

  // 7. text that can't be read on its fill
  let fixed = 0;
  for (const [k, st] of Object.entries(styles)) {
    if (!st.fc && !st.bg) continue;
    const cs = colStyles[+k.slice(k.indexOf(':') + 1)];
    const fc = st.fc ?? cs?.fc, bg = st.bg ?? cs?.bg;
    if (contrastRatio(fc ?? '#111827', bg ?? '#ffffff') >= 3) continue;
    const better = readableOn(fc, bg);
    if (better && better !== fc) { styles[k] = { ...st, fc: better }; fixed++; }
  }
  for (const [c, st] of Object.entries(colStyles)) {
    if ((st.fc || st.bg) && contrastRatio(st.fc ?? '#111827', st.bg ?? '#ffffff') < 3) { colStyles[+c] = { ...st, fc: readableOn(st.fc, st.bg) }; fixed++; }
  }
  if (fixed) changes.push(`made ${fixed} hard-to-read cell${fixed > 1 ? 's' : ''} readable`);

  let next: Sheet = { ...sheet, styles, colStyles, rowHeights };
  // 8. keep headings in view. One table at the top: freeze its heading row (and the first column
  //    when it names each row of a wide table). Several tables: each heading sticks to the top while
  //    its own rows scroll past, so no single frozen row is right for all of them.
  if (blocks.length > 1) {
    next = { ...next, headerBlocks: blocks };
    changes.push(`kept the heading of each of the ${blocks.length} tables in view while scrolling`);
    // an earlier auto-format froze only the first table's heading; that would hide the others' headings
    if (sheet.freeze.rows === header + 1 && !sheet.freeze.cols) next = { ...next, freeze: { rows: 0, cols: 0 } };
  } else {
    next = { ...next, headerBlocks: block && header >= 20 ? [block] : undefined };
    if (header >= 0 && header < 20 && !sheet.freeze.rows) {
      // a title in the first column would be cut off at the frozen edge, so then only the heading row is frozen
      const titleAbove = !!block && Array.from({ length: header }, (_, r) => sheet!.rows[r]?.[block.c1]).some(filled);
      const firstNames = !titleAbove && profiles[0] && (profiles[0].role === 'id' || profiles[0].role === 'entity') && profiles.length > 8;
      next = { ...next, freeze: { rows: header + 1, cols: firstNames ? (block?.c1 ?? 0) + 1 : sheet.freeze.cols } };
      changes.push(firstNames ? 'froze the heading row and first column' : 'froze the heading row');
    }
  }

  // 9. fit column widths to the content; long headings wrap instead of making columns huge
  const widths: Record<number, number> = { ...next.colWidths };
  let fitted = 0;
  const c2 = ext.cols - 1;
  let headerLines = 1;
  for (let c = 0; c <= c2; c++) {
    let data = 4, head = 0;
    for (let r = 0; r < Math.min(ext.rows, 800); r++) {
      const raw: Raw = next.rows[r]?.[c] ?? null;
      if (raw === null || raw === '') continue;
      const inCol = (b: Range) => c >= b.c1 && c <= b.c2;
      if (!blocks.some(b => inCol(b) && r >= b.r1 && r <= b.r2) && blocks.some(b => inCol(b) && r < b.r1) && (next.rows[r] ?? []).filter(filled).length <= 2) continue;   // titles overflow, they don't widen
      const v = isFormula(raw) ? val(r, c) : raw;
      const st = getStyle(next, r, c);
      const t = formatValue(v, st?.nf).text;
      if (headings.has(`${r}:${c}`)) head = Math.max(head, t.length * 1.1); else data = Math.max(data, t.length * (st?.b ? 1.1 : 1));
    }
    const wrapCol = next.colStyles[c]?.wrap;
    const chars = Math.max(data, Math.min(head, Math.max(data, 14)));
    const w = Math.round(Math.min(wrapCol ? 320 : 360, Math.max(56, chars * 7.4 + 18)));
    if (head) headerLines = Math.max(headerLines, Math.min(3, Math.ceil((head * 7.4 + 12) / w)));
    if (Math.abs((widths[c] ?? DEFAULT_COL_WIDTH) - w) > 6) { widths[c] = w; fitted++; }
  }
  if (fitted) { next = { ...next, colWidths: widths }; changes.push(`fitted ${fitted} column width${fitted > 1 ? 's' : ''}`); }
  if (headerLines > 1) { const rh = { ...next.rowHeights }; for (const b of blocks) rh[b.r1] = Math.max(rh[b.r1] ?? 0, 16 * headerLines + 8); next = { ...next, rowHeights: rh }; }
  wb = { ...wb, sheets: wb.sheets.map(s => (s.id === sid ? next : s)) };
  return { wb, changes };
}
