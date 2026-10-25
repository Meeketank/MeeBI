// Auto sheet: one sheet read the way an analyst reads it (see reportReader.ts),
// its figures laid out as plain tables on a sheet of their own (which charts,
// pivots and questions then use), and a report beside it: what the sheet
// holds, plan against actual where both are there, month by month, the
// biggest differences, and what was assumed along the way.

import type { Range, Sheet, Value, Workbook, CellStyle, Visual, FieldRef, PivotDef, VisualFilter } from './types';
import type { DashboardPlan } from './recommend';
import { newId } from './address';
import { addSheet, createTable, setCells, type CellUpdate } from './workbook';
import { readSheet, comparePlanActual, type Question, type SheetReading, type TidyTable, type Comparison } from './reportReader';

export interface AutoSheetResult {
  wb: Workbook;
  dataSheetId?: string;
  reportSheetId?: string;
  /** the plain tables made, best first */
  tableIds: string[];
  /** the plain tables as read, in the order of tableIds */
  tidy: TidyTable[];
  reading: SheetReading;
  comparisons: { table: string; c: Comparison }[];
}

type Val = (sheetId: string, r: number, c: number) => Value;

const seedsOf = (wb: Workbook, sheetId: string): Range[] => wb.tables.filter(t => t.sheetId === sheetId && !t.readFrom).map(t => ({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }));

/** How MeeBI reads one sheet, with the user's answers to its questions. */
export function readWorkbookSheet(wb: Workbook, sheetId: string, val: Val, answers: Record<string, number> = {}): SheetReading | null {
  const sheet = wb.sheets.find(s => s.id === sheetId);
  if (!sheet) return null;
  return readSheet({ sheet, val: (r, c) => val(sheetId, r, c) }, seedsOf(wb, sheetId), answers);
}

const NF: Record<TidyTable['kinds'][number], string | undefined> = { text: undefined, date: 'mmm-yy', rate: '0.00%', number: '#,##0.00' };

/** Writes plain tables onto a sheet from row `at`, one under another, and makes each a table. */
function writeTables(wb: Workbook, sheetId: string, tables: TidyTable[], at: number, baseName: string, from: string): { wb: Workbook; ids: string[]; next: number } {
  const ids: string[] = [];
  let r = at;
  for (const t of tables) {
    let sheet = wb.sheets.find(s => s.id === sheetId)!;
    const ups: CellUpdate[] = [];
    if (t.name) ups.push({ r, c: 0, v: t.name });
    const h = r + (t.name ? 1 : 0);
    t.headers.forEach((x, c) => ups.push({ r: h, c, v: x }));
    t.rows.forEach((row, i) => row.forEach((v, c) => ups.push({ r: h + 1 + i, c, v })));
    sheet = setCells(sheet, ups);
    const styles: Record<string, CellStyle> = { ...sheet.styles };
    t.kinds.forEach((k, c) => { const nf = NF[k]; if (!nf) return; for (let i = 0; i < t.rows.length; i++) styles[`${h + 1 + i}:${c}`] = { ...(styles[`${h + 1 + i}:${c}`] ?? {}), nf }; });
    sheet = { ...sheet, styles };
    wb = { ...wb, sheets: wb.sheets.map(s => (s.id === sheetId ? sheet : s)) };
    const made = createTable(wb, sheetId, { r1: h, c1: 0, r2: h + t.rows.length, c2: t.headers.length - 1 }, `${baseName}${t.name ? ' ' + t.name : ''}`);
    wb = { ...made.wb, tables: made.wb.tables.map(x => (x.id === made.table.id ? { ...x, readFrom: from } : x)) };
    ids.push(made.table.id);
    r = h + t.rows.length + 3;
  }
  return { wb, ids, next: r };
}

/** Puts a new sheet right after another one. */
function placeAfter(wb: Workbook, afterId: string, sheetId: string): Workbook {
  const sheets = wb.sheets.filter(s => s.id !== sheetId);
  const moved = wb.sheets.find(s => s.id === sheetId)!;
  const i = sheets.findIndex(s => s.id === afterId);
  sheets.splice(i + 1, 0, moved);
  return { ...wb, sheets };
}

/** Removes what an earlier Auto sheet made for this sheet, so building again replaces it. */
function clearEarlier(wb: Workbook, sheetId: string): Workbook {
  const made = new Set(wb.sheets.filter(s => s.autoFrom === sheetId).map(s => s.id));
  if (!made.size) return wb;
  const gone = new Set(wb.tables.filter(t => made.has(t.sheetId)).map(t => t.id));
  return {
    ...wb,
    sheets: wb.sheets.filter(s => !made.has(s.id)),
    tables: wb.tables.filter(t => !gone.has(t.id)).map(t => (t.readAs && gone.has(t.readAs) ? { ...t, readAs: undefined } : t)),
    pivots: wb.pivots.filter(p => !gone.has(p.tableId)),
    relationships: wb.relationships.filter(r => !gone.has(r.fromTable) && !gone.has(r.toTable)),
  };
}

const fmt = (n: number) => (Math.abs(n) >= 100 ? n.toLocaleString('en-IN', { maximumFractionDigits: 0 }) : n.toLocaleString('en-IN', { maximumFractionDigits: 2 }));
const pct = (a: number, b: number) => (b ? (a - b) / Math.abs(b) : null);

/**
 * Reads a sheet and builds its plain tables and its report, each on a new
 * sheet placed right after it. The report's figures are worked out when it is
 * built; building again brings them up to date.
 */
export function buildAutoSheet(wb: Workbook, sheetId: string, val: Val, answers: Record<string, number> = {}): AutoSheetResult | null {
  wb = clearEarlier(wb, sheetId);
  const source = wb.sheets.find(s => s.id === sheetId);
  if (!source) return null;
  const reading = readWorkbookSheet(wb, sheetId, val, answers);
  if (!reading || !reading.tables.length) return { wb, tableIds: [], tidy: [], reading: reading ?? { blocks: [], report: false, tables: [], notes: [], questions: [] }, comparisons: [] };
  const base = source.name.replace(/[^A-Za-z0-9 ]+/g, ' ').trim() || 'Sheet';

  // ── the figures, plainly ──
  let r1 = addSheet(wb, `${source.name.slice(0, 24)} data`);
  wb = r1.wb;
  const dataId = r1.sheet.id;
  wb = { ...wb, sheets: wb.sheets.map(s => (s.id === dataId ? { ...s, autoFrom: sheetId } : s)) };
  // the biggest tables first: they are what the sheet is about
  const tables = [...reading.tables].sort((a, b) => b.rows.length * b.headers.length - a.rows.length * a.headers.length);
  const written = writeTables(wb, dataId, tables, 0, base, sheetId);
  wb = written.wb;
  // the report's own tables are now read from the plain ones
  const main = written.ids[0];
  const blockRanges = reading.blocks.map(b => b.range);
  wb = { ...wb, tables: wb.tables.map(t => (t.sheetId === sheetId && !t.readFrom && blockRanges.some(rg => t.headerRow <= rg.r2 && t.endRow >= rg.r1) ? { ...t, readAs: main } : t)) };

  // ── the report ──
  const comparisons = tables.flatMap((t, i) => comparePlanActual(t).map(c => ({ table: written.ids[i], c, t })));
  r1 = addSheet(wb, `${source.name.slice(0, 22)} report`);
  wb = r1.wb;
  const repId = r1.sheet.id;
  const ups: CellUpdate[] = [];
  const bold: string[] = [], heads: string[] = [], pctCells: string[] = [], numCells: string[] = [], neg: string[] = [];
  let r = 0;
  const line = (c: number, v: string | number | null) => ups.push({ r, c, v });
  line(0, `${source.name}: what it says`); bold.push(`${r}:0`); r += 2;

  // what the sheet holds
  line(0, 'What the sheet holds'); bold.push(`${r}:0`); r++;
  for (const t of tables) {
    const measureStart = t.kinds.findIndex(k => k === 'number' || k === 'rate');
    const dims = t.headers.slice(0, measureStart).filter(h => h !== 'Month' && h !== 'Period' && h !== 'Scenario');
    const distinct = (h: string) => new Set(t.rows.map(x => x[t.headers.indexOf(h)])).size;
    const bits = dims.map(h => `${h} ${distinct(h)}`);
    const periods = t.headers.includes('Period') ? [...new Set(t.rows.map(x => String(x[t.headers.indexOf('Period')])))].filter(Boolean) : [];
    line(0, `• ${t.name || base}: ${t.rows.length} lines (${bits.join(', ') || 'no groups'}); figures: ${t.headers.slice(measureStart).join(', ')}${periods.length ? `; ${periods.length} period${periods.length > 1 ? 's' : ''} (${periods[0]}${periods.length > 1 ? ` to ${periods[periods.length - 1]}` : ''})` : ''}${t.scenarios.length ? `; ${t.scenarios.join(' and ').toLowerCase()}` : ''}.`);
    r++;
    for (const sc of ['Plan', 'Actual'] as const) {
      const f = t.filled[sc];
      if (f?.length && t.scenarios.includes(sc)) { line(0, `   ${sc} filled in for ${f[0]}${f.length > 1 ? ` to ${f[f.length - 1]}` : ''}.`); r++; }
    }
  }
  r++;

  // plan against actual
  for (const { c, t } of comparisons.slice(0, 4)) {
    line(0, `${c.measure}: plan against actual${t.name ? ` (${t.name})` : ''}, ${c.periods.length > 1 ? `${c.periods[0]} to ${c.periods[c.periods.length - 1]}` : c.periods[0]}`); bold.push(`${r}:0`); r++;
    line(0, 'Only periods that have actual figures are compared.'); r++;
    ['Line', 'Plan', 'Actual', 'Difference', 'Difference %'].forEach((h, i) => { line(i, h); heads.push(`${r}:${i}`); }); r++;
    const lines = [...c.lines].sort((a, b) => Math.abs(b.actual - b.plan) - Math.abs(a.actual - a.plan)).slice(0, 20);
    let tp = 0, ta = 0;
    for (const l of lines) {
      line(0, l.key); line(1, l.plan); line(2, l.actual); line(3, l.actual - l.plan); line(4, pct(l.actual, l.plan));
      numCells.push(`${r}:1`, `${r}:2`, `${r}:3`); pctCells.push(`${r}:4`);
      if (l.actual - l.plan < 0) neg.push(`${r}:3`);
      r++;
    }
    for (const l of c.lines) { tp += l.plan; ta += l.actual; }
    line(0, c.lines.length > lines.length ? `Total (all ${c.lines.length} lines)` : 'Total'); line(1, tp); line(2, ta); line(3, ta - tp); line(4, pct(ta, tp));
    numCells.push(`${r}:1`, `${r}:2`, `${r}:3`); pctCells.push(`${r}:4`); bold.push(`${r}:0`, `${r}:1`, `${r}:2`, `${r}:3`, `${r}:4`);
    r += 2;
    if (c.byPeriod.length > 1) {
      ['Period', 'Plan', 'Actual', 'Difference', 'Difference %'].forEach((h, i) => { line(i, h); heads.push(`${r}:${i}`); }); r++;
      for (const p of c.byPeriod) { line(0, p.period); line(1, p.plan); line(2, p.actual); line(3, p.actual - p.plan); line(4, pct(p.actual, p.plan)); numCells.push(`${r}:1`, `${r}:2`, `${r}:3`); pctCells.push(`${r}:4`); r++; }
      r++;
    }
    // in words
    const big = [...c.lines].sort((a, b) => Math.abs(b.actual - b.plan) - Math.abs(a.actual - a.plan)).filter(l => l.actual !== l.plan).slice(0, 3);
    if (big.length) {
      line(0, `In short: ${c.measure.toLowerCase()} came to ${fmt(ta)} against a plan of ${fmt(tp)} (${ta >= tp ? 'up' : 'down'} ${fmt(Math.abs(ta - tp))}${tp ? `, ${Math.abs(((ta - tp) / tp) * 100).toFixed(1)}%` : ''}). Biggest differences: ${big.map(l => `${l.key} ${l.actual >= l.plan ? '+' : '-'}${fmt(Math.abs(l.actual - l.plan))}`).join('; ')}.`);
      r += 2;
    }
  }
  if (!comparisons.length) {
    const scen = new Set(tables.flatMap(t => t.scenarios));
    line(0, scen.size ? `Only ${[...scen].join(' and ').toLowerCase()} figures are on this sheet, so there is nothing to compare them with.` : 'The sheet has no plan or estimate beside its actual figures, so there is no comparison.');
    r += 2;
  }

  // what was assumed
  if (reading.questions.length || reading.notes.length) {
    line(0, 'How the sheet was read (check these)'); bold.push(`${r}:0`); r++;
    for (const q of reading.questions) { line(0, `? ${q.text} Used: ${q.options[q.answer]}.`); r++; }
    for (const n of reading.notes) { line(0, `• ${n}`); r++; }
    line(0, 'Change any of these with Auto sheet again, then build.'); r++;
  }

  let rep = setCells(wb.sheets.find(s => s.id === repId)!, ups);
  const styles: Record<string, CellStyle> = { ...rep.styles };
  const put = (k: string, st: CellStyle) => (styles[k] = { ...(styles[k] ?? {}), ...st });
  put('0:0', { b: true, fs: 18 });
  bold.forEach(k => put(k, { b: true }));
  heads.forEach(k => put(k, { b: true, bg: '#e8eef7' }));
  numCells.forEach(k => put(k, { nf: '#,##0.00' }));
  pctCells.forEach(k => put(k, { nf: '0.0%' }));
  neg.forEach(k => put(k, { fc: '#b91c1c' }));
  rep = { ...rep, styles, colWidths: { ...rep.colWidths, 0: 320, 1: 110, 2: 110, 3: 110, 4: 100 }, autoFrom: sheetId };
  wb = { ...wb, sheets: wb.sheets.map(s => (s.id === repId ? rep : s)) };
  wb = placeAfter(wb, sheetId, repId);
  wb = placeAfter(wb, repId, dataId);
  return { wb, dataSheetId: dataId, reportSheetId: repId, tableIds: written.ids, tidy: tables, reading, comparisons: comparisons.map(({ table, c }) => ({ table, c })) };
}

/**
 * Every report-style sheet of the workbook laid out plainly on one sheet, for
 * Autopilot: the report tables point to their plain version, which analysis
 * then uses. Questions take their assumed answers.
 */
export function tidyWorkbook(wb: Workbook, val: Val): { wb: Workbook; tableIds: string[]; tidy: TidyTable[]; sheets: number; questions: (Question & { sheet: string })[]; dataSheetId?: string } {
  const readings: { sheet: Sheet; reading: SheetReading }[] = [];
  for (const sheet of wb.sheets) {
    if (sheet.hidden || sheet.autoFrom || wb.tables.some(t => t.sheetId === sheet.id && (t.readAs || t.big))) continue;
    if (!wb.tables.some(t => t.sheetId === sheet.id)) continue;
    const reading = readWorkbookSheet(wb, sheet.id, val);
    if (reading?.report && reading.tables.length) readings.push({ sheet, reading });
  }
  if (!readings.length) return { wb, tableIds: [], tidy: [], sheets: 0, questions: [] };
  const made = addSheet(wb, 'Model data');
  wb = { ...made.wb, sheets: made.wb.sheets.map(s => (s.id === made.sheet.id ? { ...s, autoFrom: 'workbook' } : s)) };
  const ids: string[] = [];
  const tidy: TidyTable[] = [];
  let at = 0;
  for (const { sheet, reading } of readings) {
    const tables = [...reading.tables].sort((a, b) => b.rows.length * b.headers.length - a.rows.length * a.headers.length);
    const named = tables.map(t => ({ ...t, name: `${sheet.name}${t.name ? ' · ' + t.name : ''}` }));
    const w = writeTables(wb, made.sheet.id, named, at, sheet.name.replace(/[^A-Za-z0-9 ]+/g, ' ').trim() || 'Sheet', sheet.id);
    wb = w.wb; at = w.next;
    ids.push(...w.ids);
    tidy.push(...named);
    const blockRanges = reading.blocks.map(b => b.range);
    wb = { ...wb, tables: wb.tables.map(t => (t.sheetId === sheet.id && !t.readFrom && blockRanges.some(rg => t.headerRow <= rg.r2 && t.endRow >= rg.r1) ? { ...t, readAs: w.ids[0] } : t)) };
  }
  return { wb, tableIds: ids, tidy, sheets: readings.length, questions: readings.flatMap(x => x.reading.questions.map(q => ({ ...q, sheet: x.sheet.name }))), dataSheetId: made.sheet.id };
}

// ── charts and pivots for a plain table ──

/** The figure a report is about: the one worked out from a quantity and a rate (Utilisation, @, Interest → Interest), else the last that adds up. */
export function mainFigure(t: TidyTable): string | undefined {
  const first = t.kinds.findIndex(k => k === 'number' || k === 'rate');
  if (first < 0) return undefined;
  const ms = t.headers.slice(first).map((h, i) => ({ h, k: t.kinds[first + i] }));
  const afterRate = ms.findIndex((m, i) => i > 0 && ms[i - 1].k === 'rate' && m.k === 'number');
  if (afterRate >= 0) return ms[afterRate].h;
  return [...ms].reverse().find(m => m.k === 'number')?.h ?? ms[0].h;
}

function dimsOf(t: TidyTable) {
  const first = t.kinds.findIndex(k => k === 'number' || k === 'rate');
  const heads = t.headers.slice(0, first);
  const distinct = (h: string) => new Set(t.rows.map(r => r[t.headers.indexOf(h)])).size;
  const item = heads.filter(h => !['Period', 'Month', 'Scenario', 'Section', 'Group', 'Company'].includes(h)).pop();
  const slicers = heads.filter(h => ['Group', 'Company', 'Section'].includes(h) && distinct(h) > 1 && distinct(h) <= 40);
  return { item, slicers, month: heads.includes('Month'), period: heads.includes('Period'), scenario: heads.includes('Scenario') && t.scenarios.length > 1 };
}

/** A dashboard for a plain table: plan against actual when both are there, the figure by month and by line, its rate over time. */
export function figuresPlan(tableId: string, t: TidyTable, title: string): DashboardPlan | null {
  const main = mainFigure(t);
  if (!main) return null;
  const d = dimsOf(t);
  const col = (column: string, extra: Partial<FieldRef> = {}): FieldRef => ({ table: tableId, column, ...extra });
  const val = col(main, { agg: 'sum', label: main });
  const rate = t.headers.find((h, i) => t.kinds[i] === 'rate');
  const when: FieldRef | undefined = d.month ? col('Month', { dateLevel: 'yearMonth' }) : d.period ? col('Period') : undefined;
  const actualMonths = t.filled.Actual ?? [];
  // a filter keeps category keys: text is keyed by its lower-case form
  const key = (x: string) => 's' + x.trim().toLowerCase();
  const sameMonths: VisualFilter[] = d.scenario && actualMonths.length && d.period ? [{ field: col('Period'), values: actualMonths.map(key) }] : [];
  const sc = d.scenario ? col('Scenario') : undefined;
  const vis: Visual[] = [];
  const mk = (v: Omit<Visual, 'id' | 'filters' | 'format'> & { filters?: VisualFilter[]; format?: Visual['format'] }): void => { vis.push({ id: newId('vz'), filters: [], ...v, format: { showLegend: true, ...(v.format ?? {}) } }); };
  let y = 0;
  d.slicers.slice(0, 3).forEach((h, i) => mk({ type: 'slicer', title: h, category: [col(h)], values: [], layout: { x: i * 4, y, w: 4, h: 2 }, format: { slicerStyle: 'dropdown' } }));
  if (d.slicers.length) y += 2;
  if (d.scenario) {
    for (const [i, s] of (['Actual', 'Plan'] as const).entries()) mk({ type: 'card', title: `${main}: ${s}${actualMonths.length ? ` (${actualMonths[0]}${actualMonths.length > 1 ? ` to ${actualMonths[actualMonths.length - 1]}` : ''})` : ''}`, category: [], values: [val], filters: [{ field: col('Scenario'), values: [key(s)] }, ...sameMonths], layout: { x: i * 4, y, w: 4, h: 3 } });
    if (rate) mk({ type: 'card', title: `Average ${rate}: Actual`, category: [], values: [col(rate, { agg: 'avg', label: rate })], filters: [{ field: col('Scenario'), values: [key('Actual')] }], layout: { x: 8, y, w: 4, h: 3 }, format: { numberFormat: '0.00%' } });
  } else {
    mk({ type: 'card', title: `Total ${main}`, category: [], values: [val], layout: { x: 0, y, w: 4, h: 3 } });
    if (rate) mk({ type: 'card', title: `Average ${rate}`, category: [], values: [col(rate, { agg: 'avg', label: rate })], layout: { x: 4, y, w: 4, h: 3 }, format: { numberFormat: '0.00%' } });
  }
  y += 3;
  if (when) { mk({ type: 'column', title: `${main} by month${sc ? ': plan and actual' : ''}`, category: [when], ...(sc ? { series: sc } : {}), values: [val], layout: { x: 0, y, w: 12, h: 7 } }); y += 7; }
  if (d.item) {
    mk({ type: 'bar', title: `${main} by ${d.item}${sc ? ': plan and actual, same months' : ''}`, category: [col(d.item)], ...(sc ? { series: sc } : {}), values: [val], filters: sameMonths, sort: { by: 'value', dir: 'desc' }, topN: 12, layout: { x: 0, y, w: 7, h: 8 } });
    mk({ type: 'matrix', title: `${d.item} × ${sc ? 'Scenario' : when ? 'period' : main}`, category: [col(d.item)], ...(sc ? { series: sc } : when && d.period ? { series: col('Period') } : {}), values: [val], filters: sameMonths, layout: { x: 7, y, w: 5, h: 8 } });
    y += 8;
  }
  if (rate && when) { mk({ type: 'line', title: `Average ${rate} by month`, category: [when], ...(sc ? { series: sc } : {}), values: [col(rate, { agg: 'avg', label: rate })], layout: { x: 0, y, w: 12, h: 6 }, format: { numberFormat: '0.00%' } }); y += 6; }
  return { id: newId('plan'), title, summary: `${main}${sc ? ', plan against actual' : ''}, by month and by ${d.item ?? 'line'}`, why: 'Built from the figures of the sheet as Auto sheet read them.', answers: [], score: 1, visuals: vis, measures: [] };
}

/** Pivot tables for a plain table: the main figure by line (plan and actual side by side), by month, and by group. */
export function figuresPivots(tableId: string, t: TidyTable, name: string): PivotDef[] {
  const main = mainFigure(t);
  if (!main) return [];
  const d = dimsOf(t);
  const col = (column: string, extra: Partial<FieldRef> = {}): FieldRef => ({ table: tableId, column, ...extra });
  const val = col(main, { agg: 'sum' });
  const sc = d.scenario ? [col('Scenario')] : [];
  const base = (title: string, rows: FieldRef[], cols: FieldRef[]): PivotDef => ({ id: newId('pv'), name: title, tableId, rows, cols, values: [val], filters: [], showRowTotals: true, showColTotals: true, showSubtotals: true, valueDisplay: 'raw', layout: 'tabular' });
  const out: PivotDef[] = [];
  if (d.item) out.push(base(`${name}: ${main} by ${d.item}`, [...d.slicers.filter(h => h === 'Section').map(h => col(h)), col(d.item)], sc.length ? sc : d.period ? [col('Period')] : []));
  if (d.period) out.push(base(`${name}: ${main} by month`, [d.month ? col('Month', { dateLevel: 'yearMonth' }) : col('Period')], sc));
  const g = d.slicers.find(h => h === 'Group' || h === 'Company');
  if (g) out.push(base(`${name}: ${main} by ${g}`, [col(g)], sc));
  return out;
}
