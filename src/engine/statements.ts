// Financial statements and other "periods across" sheets: line items down the side
// (Revenue, EBITDA, Net income…) and one column per year, quarter or month. Read as
// a plain table, every year looks like a separate measure and a dashboard adds
// Revenue to Growth % to Tax. Here each such table gets a long companion on a
// "Model data" sheet (line item, period, value) whose cells are formulas pointing
// back at the statement, so it stays live when the model changes, and analysis,
// Ask and Auto-build read that instead.

import type { Sheet, Table, Value, Workbook, CellStyle } from './types';
import type { CalcEngine } from './calc';
import { addSheet, createTable, setCells, sanitizeTableName, uniqueName, type CellUpdate } from './workbook';
import { colToLetters } from './address';
import { isDateFormat } from './format';

export type PeriodKind = 'year' | 'quarter' | 'month' | 'date' | 'step';
export interface StatementPeriod { c: number; label: string; kind: PeriodKind; /** a date serial for the period, when it names one */ date?: number }
export interface Statement {
  table: Table;
  sheet: Sheet;
  /** text columns left of the periods: the last is the line item */
  dims: { c: number; name: string }[];
  periods: StatementPeriod[];
  /** sheet rows holding figures */
  rows: number[];
  /** columns that are neither text nor a period (Budget, Variance, Flag…): when there are any, the table stays visible too */
  others: number[];
}

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

/** Excel date serial for a calendar day. */
export function serialOf(y: number, m: number, d: number): number {
  return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
}
const fullYear = (y: string) => (y.length === 2 ? 2000 + +y : +y);
const okYear = (y: number) => y >= 1950 && y <= 2150;

/** Reads a column heading as a period: 2024, FY24, 2025E, Q1 2024, Jan-24, March 2025, Year 1, or a date. */
export function readPeriodHeading(v: Value, nf?: string): Omit<StatementPeriod, 'c'> | null {
  if (typeof v === 'number') {
    if (nf && isDateFormat(nf) && v > 0) {
      const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
      return { label: d.toISOString().slice(0, 10), kind: 'date', date: Math.round(v) };
    }
    if (Number.isInteger(v) && okYear(v)) return { label: String(v), kind: 'year', date: serialOf(v, 1, 1) };
    return null;
  }
  if (typeof v !== 'string') return null;
  const t = v.trim();
  if (!t || t.length > 24) return null;
  let m = /^(?:FY|CY|F|Y)?\s*'?(\d{4}|\d{2})\s*([AEFBPR]|act(?:ual)?|est|fcst|forecast|budget|plan|proj)?$/i.exec(t);
  if (m && (m[1].length === 4 || /^(FY|CY|F|Y)/i.test(t) || m[2])) {
    const y = fullYear(m[1]);
    if (okYear(y)) return { label: t, kind: 'year', date: serialOf(y, 1, 1) };
  }
  m = /^(?:FY)?\s*(\d{4})\s*[-/ ]?\s*Q([1-4])$/i.exec(t) ?? null;
  if (m) { const y = +m[1], q = +m[2]; return { label: t, kind: 'quarter', date: serialOf(y, q * 3 - 2, 1) }; }
  m = /^Q([1-4])\s*[-/' ]?\s*(?:FY)?\s*'?(\d{4}|\d{2})$/i.exec(t);
  if (m) { const y = fullYear(m[2]), q = +m[1]; if (okYear(y)) return { label: t, kind: 'quarter', date: serialOf(y, q * 3 - 2, 1) }; }
  m = /^([A-Za-z]{3,9})\.?\s*[-/' ]?\s*(\d{4}|\d{2})?$/.exec(t);
  if (m) {
    const mi = MONTHS.indexOf(m[1].slice(0, 3).toLowerCase());
    const whole = m[1].toLowerCase();
    if (mi >= 0 && ('january february march april may june july august september october november december'.split(' ')[mi].startsWith(whole) || whole === 'sept')) {
      if (!m[2]) return { label: t, kind: 'month' };
      const y = fullYear(m[2]);
      if (okYear(y)) return { label: t, kind: 'month', date: serialOf(y, mi + 1, 1) };
    }
  }
  m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(t);
  if (m && okYear(+m[1]) && +m[2] >= 1 && +m[2] <= 12) return { label: t, kind: 'date', date: serialOf(+m[1], +m[2], +m[3]) };
  m = /^(?:year|yr|y|period|month|quarter|q)\s*(\d{1,2})$/i.exec(t);
  if (m) return { label: t, kind: 'step' };
  return null;
}

const UNIT_HEAD = /^(year|years|date|dates|period|periods|month|months|quarter|fy|line|item|items|metric|metrics|kpi|kpis|particulars|description|account|accounts|(usd|eur|gbp|inr|aud|cad|\$|€|£|₹|rs\.?)\b.*|.*\b(m|mn|mm|bn|k|000s?|'000|thousands?|millions?|billions?|crores?|lakhs?)\)?|column\d+|)$/i;

/** Statement-like tables of the workbook: three or more period columns and a text column of line items to their left. */
export function findStatements(wb: Workbook, engine: CalcEngine): Statement[] {
  const out: Statement[] = [];
  for (const t of wb.tables) {
    if (t.big || t.readFrom || t.calcTable || t.dateTable) continue;
    const sheet = wb.sheets.find(s => s.id === t.sheetId);
    if (!sheet || sheet.hidden || sheet.autoFrom) continue;
    const info = engine.tableInfo(t);
    if (!info) continue;
    const periods: StatementPeriod[] = [];
    const nonPeriod: number[] = [];
    for (let c = t.c1; c <= t.c2; c++) {
      const v = engine.getValue(sheet.id, t.headerRow, c);
      const nf = sheet.styles[`${t.headerRow}:${c}`]?.nf ?? sheet.colStyles[c]?.nf;
      const p = readPeriodHeading(v as Value, nf);
      if (p) periods.push({ c, ...p }); else nonPeriod.push(c);
    }
    if (periods.length < 3) continue;
    // all one kind of period, and the steps one apart in time (no "2024 | 2025 | Units sold" mixes)
    const kinds = new Set(periods.map(p => (p.kind === 'date' ? 'month' : p.kind)));
    if (kinds.size > 1) continue;
    const firstP = periods[0].c;
    // the body: periods hold numbers, the line-item column holds text
    const body: number[] = [];
    for (let r = t.headerRow + 1; r <= t.endRow; r++) body.push(r);
    if (body.length < 1) continue;
    const textCols = nonPeriod.filter(c => c < firstP).filter(c => {
      let s = 0, n = 0;
      for (const r of body) { const v = engine.getValue(sheet.id, r, c); if (v === null || v === '') continue; n++; if (typeof v === 'string') s++; }
      return n > 0 && s / n >= 0.6;
    });
    if (!textCols.length) continue;
    const line = textCols[textCols.length - 1];
    let numeric = 0, filled = 0;
    const rows: number[] = [];
    for (const r of body) {
      const label = engine.getValue(sheet.id, r, line);
      if (label === null || label === '' || typeof label !== 'string') continue;
      let has = false;
      for (const p of periods) { const v = engine.getValue(sheet.id, r, p.c); if (v === null || v === '') continue; filled++; if (typeof v === 'number') { numeric++; has = true; } }
      if (has) rows.push(r);
    }
    if (!rows.length || numeric < filled * 0.7) continue;
    // a plain list has one row per record: a statement's line items are mostly different from each other
    const labels = rows.map(r => String(engine.getValue(sheet.id, r, line)).trim().toLowerCase());
    if (new Set(labels).size < labels.length * 0.6) continue;
    const used = new Set<string>();
    const dims = textCols.map(c => {
      const h = info.headers[c - t.c1]?.trim() ?? '';
      let name = c === line && UNIT_HEAD.test(h) ? 'Line item' : h || 'Line item';
      if (/^(period|value)$/i.test(name)) name = c === line ? 'Line item' : `${name} group`;
      name = uniqueName(name, [...used]);
      used.add(name);
      return { c, name };
    });
    const others = nonPeriod.filter(c => !textCols.includes(c) && !/^(total|grand total|sum|fy total|full year|ytd|ltm|ttm|cagr)\b/i.test(info.headers[c - t.c1]?.trim() ?? ''));
    out.push({ table: t, sheet, dims, periods, rows, others });
  }
  return out;
}

const quote = (name: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);

/**
 * Gives every statement-like table a live long companion on the "Model data" sheet,
 * once. The statement itself is left as it is; when it holds nothing but line items
 * and periods (and totals), analysis reads the companion in its place.
 */
export function tidyStatements(wb: Workbook, engine: CalcEngine): { wb: Workbook; made: string[] } {
  const todo = findStatements(wb, engine).filter(s => !wb.tables.some(t => t.readFrom === s.table.id));
  if (!todo.length) return { wb, made: [] };
  let dataSheet = wb.sheets.find(s => s.autoFrom === 'statements');
  if (!dataSheet) {
    const made = addSheet(wb, 'Model data');
    dataSheet = { ...made.sheet, autoFrom: 'statements' };
    wb = { ...made.wb, sheets: made.wb.sheets.map(s => (s.id === made.sheet.id ? dataSheet! : s)) };
  }
  const sid = dataSheet.id;
  // below whatever is there already
  let at = 0;
  for (const t of wb.tables) if (t.sheetId === sid) at = Math.max(at, t.endRow + 3);
  const made: string[] = [];
  for (const st of todo) {
    const src = quote(st.sheet.name);
    const dated = st.periods.every(p => p.date !== undefined);
    // year-end dates a year apart (30 Jun 2025, 30 Jun 2026…) are years
    if (dated && st.periods.every(p => p.kind === 'date') && spaced(st.periods, 330, 400) && new Set(st.periods.map(p => yearOf(p.date!))).size === st.periods.length)
      st.periods = st.periods.map(p => ({ ...p, kind: 'year', date: serialOf(yearOf(p.date!), 1, 1) }));
    const yearly = dated && st.periods.every(p => p.kind === 'year');
    const nf = !dated ? undefined : yearly ? 'yyyy' : st.periods.every(p => p.kind === 'quarter') ? 'mmm-yy' : st.periods.every(p => p.kind === 'month' || (p.kind === 'date' && monthly(st.periods))) ? 'mmm-yy' : 'yyyy-mm-dd';
    const headers = [...st.dims.map(d => d.name), 'Period', 'Value'];
    const ups: CellUpdate[] = [];
    const styles: Record<string, CellStyle> = {};
    ups.push({ r: at, c: 0, v: `${st.table.name} by period` });
    const h = at + 1;
    headers.forEach((x, c) => ups.push({ r: h, c, v: x }));
    let r = h + 1;
    for (const row of st.rows) {
      for (const p of st.periods) {
        const v = engine.getValue(st.sheet.id, row, p.c);
        if (typeof v !== 'number') continue;
        st.dims.forEach((d, i) => ups.push({ r, c: i, v: `=${src}!$${colToLetters(d.c)}$${row + 1}` }));
        const pc = st.dims.length;
        ups.push({ r, c: pc, v: dated ? p.date! : p.label });
        if (nf) styles[`${r}:${pc}`] = { nf };
        ups.push({ r, c: pc + 1, v: `=${src}!${colToLetters(p.c)}${row + 1}` });
        // the figure keeps the statement's own format (%, $, decimals); plain figures show two decimals
        const snf = st.sheet.styles[`${row}:${p.c}`]?.nf ?? st.sheet.colStyles[p.c]?.nf;
        styles[`${r}:${pc + 1}`] = { nf: snf && snf !== 'General' ? snf : '#,##0.00' };
        r++;
      }
    }
    if (r === h + 1) continue;
    let sheet = wb.sheets.find(s => s.id === sid)!;
    sheet = setCells(sheet, ups);
    sheet = { ...sheet, styles: { ...sheet.styles, ...styles, [`${at}:0`]: { ...(sheet.styles[`${at}:0`] ?? {}), b: true } } };
    wb = { ...wb, sheets: wb.sheets.map(s => (s.id === sid ? sheet : s)) };
    const name = uniqueName(sanitizeTableName(`${st.table.name}_by_period`), wb.tables.map(t => t.name));
    const t = createTable(wb, sid, { r1: h, c1: 0, r2: r - 1, c2: headers.length - 1 }, name);
    wb = { ...t.wb, tables: t.wb.tables.map(x => (x.id === t.table.id ? { ...x, readFrom: st.table.id } : !st.others.length && x.id === st.table.id ? { ...x, readAs: t.table.id } : x)) };
    made.push(t.table.id);
    at = r + 2;
  }
  return { wb, made };
}

const yearOf = (serial: number) => new Date(Date.UTC(1899, 11, 30) + serial * 86400000).getUTCFullYear();
function spaced(ps: StatementPeriod[], lo: number, hi: number): boolean {
  for (let i = 1; i < ps.length; i++) { const g = Math.abs((ps[i].date ?? 0) - (ps[i - 1].date ?? 0)); if (g < lo || g > hi) return false; }
  return true;
}
const monthly = (ps: StatementPeriod[]) => spaced(ps, 27, 32);

// ── Auto-build pages for statements ──

const KEY_LINES: [RegExp, number][] = [
  [/^(total\s+)?(net\s+)?(revenue|revenues|sales|turnover|income from operations)$/i, 10],
  [/^ebitda$/i, 9], [/^(net income|net profit|pat|profit after tax|net earnings)$/i, 9],
  [/^(fcf|free cash flow|unlevered fcf|ufcf|fcfe|fcff)$/i, 9], [/^(gross profit)$/i, 7], [/^(ebit|operating (income|profit))$/i, 7],
  [/^(closing )?cash( balance)?$|^closing cash$/i, 7], [/^total assets$/i, 6], [/^(total )?(net )?debt( close)?$|^debt close$/i, 6], [/^(mrr|arr)$/i, 9],
  [/^(customers|users|subscribers)$/i, 6], [/^(cfo|operating cash flow|cash from operations)$/i, 6], [/^equity$/i, 5],
];

/** The plain words a line goes by in a title. */
const short = (s: string) => (s.length > 28 ? s.slice(0, 26).trim() + '…' : s);

/**
 * One page per statement read as a long table: the main lines' latest figures, those lines
 * over the periods, the rates (margins, growth) as their own chart, and the statement itself
 * as a matrix. No line is added to another.
 */
export function statementPlans(wb: Workbook, model: import('./model').Model, tableId?: string): import('./recommend').DashboardPlan[] {
  const longs = wb.tables.filter(t => t.readFrom && wb.tables.some(x => x.id === t.readFrom) && (!tableId || t.id === tableId || t.readFrom === tableId));
  const plans: import('./recommend').DashboardPlan[] = [];
  let n = 0;
  for (const t of longs) {
    const ds = model.dataset(t.id);
    if (!ds || ds.headers.length < 3) continue;
    const vi = ds.headers.length - 1, pi = ds.headers.length - 2, li = ds.headers.length - 3;
    const lineCol = ds.headers[li], perCol = ds.headers[pi], valCol = ds.headers[vi];
    const dated = ds.types[pi] === 'date';
    const lines = new Map<string, { label: string; sum: number; vals: number[]; first: number }>();
    let latest = -Infinity;
    ds.cols[li].forEach((v, i) => {
      const label = String(v ?? '').trim();
      const x = ds.cols[vi][i];
      if (!label || typeof x !== 'number') return;
      const k = label.toLowerCase();
      const e = lines.get(k) ?? lines.set(k, { label, sum: 0, vals: [], first: i }).get(k)!;
      e.sum += Math.abs(x); e.vals.push(x);
      const p = ds.cols[pi][i];
      if (typeof p === 'number' && p > latest) latest = p;
    });
    if (!lines.size) continue;
    const all = [...lines.values()];
    const isRate = (l: { vals: number[] }) => l.vals.every(v => Math.abs(v) <= 1.5) && l.vals.some(v => v !== 0 && !Number.isInteger(v));
    const amounts = all.filter(l => !isRate(l));
    const rates = all.filter(isRate);
    const score = (l: { label: string; sum: number; first: number }) => (KEY_LINES.find(([re]) => re.test(l.label))?.[1] ?? 0) * 1e12 + l.sum;
    const key = [...amounts].sort((a, b) => score(b) - score(a)).slice(0, 4).sort((a, b) => a.first - b.first);
    if (!key.length) continue;
    const ref = (column: string, extra: Partial<import('./types').FieldRef> = {}) => ({ table: t.id, column, ...extra });
    const level = dated ? (ds.headers && wb.sheets.find(s => s.id === t.sheetId)?.styles[`${t.headerRow + 1}:${pi}`]?.nf === 'yyyy' ? 'year' as const : 'yearMonth' as const) : undefined;
    const when = ref(perCol, level ? { dateLevel: level } : {});
    const sumOf = (label: string) => ref(valCol, { agg: 'sum' as const, label });
    const lineIs = (ls: { label: string }[]) => ({ field: ref(lineCol), values: ls.map(l => 's' + l.label.trim().toLowerCase()) });
    const vis: import('./types').Visual[] = [];
    const mk = (v: Omit<import('./types').Visual, 'id' | 'format'> & { format?: import('./types').Visual['format'] }) => vis.push({ id: `vz_st_${n}_${vis.length}`, ...v, format: { showLegend: true, ...(v.format ?? {}) } });
    const latestLabel = dated && Number.isFinite(latest) ? (level === 'year' ? String(new Date(Date.UTC(1899, 11, 30) + latest * 86400000).getUTCFullYear()) : new Date(Date.UTC(1899, 11, 30) + latest * 86400000).toISOString().slice(0, 7)) : '';
    const atLatest = dated && Number.isFinite(latest) ? [{ field: ref(perCol), op: 'between' as const, value: String(latest), value2: String(latest + 0.99999) }] : [];
    const w = Math.floor(12 / key.length);
    key.forEach((l, i) => mk({ type: 'card', title: `${short(l.label)}${latestLabel ? `, ${latestLabel}` : ''}`, category: [], values: [sumOf(l.label)], filters: [lineIs([l]), ...atLatest], layout: { x: i * w, y: 0, w, h: 3 } }));
    mk({ type: 'line', title: `${key.map(l => short(l.label)).join(', ')} over time`, category: [when], series: ref(lineCol), values: [sumOf(valCol)], filters: [lineIs(key)], layout: { x: 0, y: 3, w: 7, h: 7 } });
    mk({ type: 'column', title: `${short(key[0].label)} by period`, category: [when], values: [sumOf(key[0].label)], filters: [lineIs([key[0]])], layout: { x: 7, y: 3, w: 5, h: 7 }, format: { showLabels: true } });
    let y = 10;
    if (rates.length) {
      const rs = rates.slice(0, 5);
      mk({ type: 'line', title: `${rs.map(l => short(l.label)).join(', ')}`, category: [when], series: ref(lineCol), values: [ref(valCol, { agg: 'avg' as const, label: valCol })], filters: [lineIs(rs)], layout: { x: 0, y, w: 12, h: 6 }, format: { numberFormat: '0.0%' } });
      y += 6;
    }
    mk({ type: 'matrix', title: `${wb.tables.find(x => x.id === t.readFrom)?.name ?? t.name} by period`, category: [ref(lineCol)], series: when, values: [sumOf(valCol)], filters: [], layout: { x: 0, y, w: 12, h: 9 } });
    const src = wb.tables.find(x => x.id === t.readFrom)!;
    plans.push({
      id: `statement-${src.id}`, title: `${src.name}: lines over time`, score: 150 - n,
      summary: `${key.map(l => l.label).join(', ')} by ${dated ? (level === 'year' ? 'year' : 'month') : 'period'}${rates.length ? `, with ${rates.length} rate${rates.length > 1 ? 's' : ''} on their own` : ''}, and the statement as a matrix.`,
      why: `${src.name} has line items down the side and periods across, so each line is followed over the periods and no line is added to another.`,
      answers: [`How does ${key[0].label} move over time?`, `What was ${key[0].label} in the latest period?`], visuals: vis, measures: [],
    });
    n++;
  }
  return plans;
}
