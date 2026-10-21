// Reading a report the way an analyst does. Finance and MIS sheets are laid out
// for people, not for analysis: line items down the side ("Particulars"),
// section lines ("Fund Based:"), total lines, and across the top a band of
// groups or months ("April 2026 (Plan)", "Consolidated") over the same few
// figures ("Utilisation", "@", "Interest"). This reader works out, from the
// sheet's own words and numbers alone, what every row and column is:
//   - each column: its period (Apr-26, Q1, FY 2026-27, Till May-26), whether it
//     is an actual, a plan / budget / estimate or a variance, the figure it
//     holds and the group it belongs to;
//   - each row: a line item, a section heading, a total (by its wording or
//     because it adds up the lines above it) or an empty line;
//   - which months are not filled in yet (a yearly sheet filled month by month);
// and then lays the figures out as a plain table, one line per item, period
// and scenario, that charts and pivots can use. Whatever it is unsure about it
// says, as a question with the answer it assumed.

import type { Range, Sheet, Value } from './types';
import { isError } from './types';
import { shownHeading } from './workbook';
import { isDateFormat } from './format';
import { dateToSerial } from './values';
import { spellOutHeading } from './shortForms';

// ── words ──

export type Scenario = 'Actual' | 'Plan' | 'Variance';
export type PeriodKind = 'month' | 'quarter' | 'half' | 'part' | 'year' | 'ytd' | 'total';
export interface Period { label: string; kind: PeriodKind; /** months since year 0, for months */ order?: number }

const MONTH_NAMES = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const MONTH_RE = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';
const MONTH_YEAR = new RegExp(`(?:\\b(till|upto|up\\s+to|ytd|cumulative|cum)\\b[\\s:-]*)?\\b${MONTH_RE}\\b[\\s'’,.\\-/]*'?(\\d{4}|\\d{2})\\b`, 'i');
const MONTH_ONLY = new RegExp(`^\\s*${MONTH_RE}\\s*$`, 'i');
const QUARTER = /\b(?:q|qtr|quarter)\s*-?\s*([1-4])\b|\b([1-4])(?:st|nd|rd|th)?\s*(?:qtr|quarter)\b/i;
const HALF = /\b(?:h|half)\s*-?\s*([12])\b/i;
const PART = /\b(\d{1,2})\s*-?\s*m\b/i;
const FY = /\b(?:fy|f\.y\.|financial\s+year|year)\s*'?(\d{4}|\d{2})(?:\s*[-/]\s*'?(\d{4}|\d{2}))?\b|\b((?:19|20)\d{2})\s*[-/]\s*(\d{2,4})\b/i;
const YEAR_ONLY = /^\s*((?:19|20)\d{2})\s*$/;
const TOTAL_WORD = /^\s*(grand\s+)?totals?\s*$/i;
const YTD_WORD = /\b(ytd|year\s+to\s+date|till\s+date|cumulative)\b/i;

const yy = (s: string) => { const n = +s; return s.length === 2 ? 2000 + n : n; };
const monthLabel = (m: number, y: number) => `${MONTH_NAMES[m][0].toUpperCase()}${MONTH_NAMES[m].slice(1)}-${String(y % 100).padStart(2, '0')}`;

/** The period a heading names, and the heading with it taken out. */
export function readPeriod(text: string): { period?: Period; rest: string } {
  let m = MONTH_YEAR.exec(text);
  if (m) {
    const mi = MONTH_NAMES.indexOf(m[2].slice(0, 3).toLowerCase());
    const y = yy(m[3]);
    const rest = text.slice(0, m.index) + ' ' + text.slice(m.index + m[0].length);
    if (m[1]) return { period: { label: `Till ${monthLabel(mi, y)}`, kind: 'ytd' }, rest };
    return { period: { label: monthLabel(mi, y), kind: 'month', order: y * 12 + mi }, rest };
  }
  if ((m = MONTH_ONLY.exec(text))) {
    const mi = MONTH_NAMES.indexOf(m[1].slice(0, 3).toLowerCase());
    return { period: { label: monthLabel(mi, 0).replace(/-00$/, ''), kind: 'month', order: mi }, rest: '' };
  }
  const cut = (mm: RegExpExecArray) => text.slice(0, mm.index) + ' ' + text.slice(mm.index + mm[0].length);
  const fy = FY.exec(text);
  const fyLabel = fy ? (fy[1] ? `FY ${fy[1]}${fy[2] ? `-${fy[2]}` : ''}` : `FY ${fy[3]}-${fy[4]}`) : '';
  if ((m = QUARTER.exec(text))) return { period: { label: `Q${m[1] ?? m[2]}${fyLabel ? ' ' + fyLabel : ''}`, kind: 'quarter' }, rest: fy ? cut(FY.exec(cut(m))!) : cut(m) };
  if ((m = HALF.exec(text))) return { period: { label: `H${m[1]}${fyLabel ? ' ' + fyLabel : ''}`, kind: 'half' }, rest: cut(m) };
  if ((m = PART.exec(text)) && +m[1] >= 2 && +m[1] <= 12) return { period: { label: `${m[1]}M`, kind: +m[1] === 12 ? 'year' : 'part' }, rest: cut(m) };
  if (fy) return { period: { label: fyLabel, kind: 'year' }, rest: cut(fy) };
  if ((m = YEAR_ONLY.exec(text))) return { period: { label: m[1], kind: 'year' }, rest: '' };
  if (TOTAL_WORD.test(text)) return { period: { label: 'Total', kind: 'total' }, rest: '' };
  if ((m = YTD_WORD.exec(text) as RegExpExecArray | null)) return { period: { label: 'YTD', kind: 'ytd' }, rest: cut(m) };
  return { rest: text };
}

const PLAN_WORDS = new Set(['plan', 'planned', 'budget', 'budgeted', 'estimate', 'estimates', 'estimated', 'forecast', 'forecasted', 'target', 'targets', 'projected', 'projection', 'projections', 'expected', 'business plan', 'operating plan', 'best estimate', 'revised estimate']);
const ACTUAL_WORDS = new Set(['actual', 'actuals', 'achieved', 'achievement', 'real', 'realised', 'realized']);
const VARIANCE_WORDS = new Set(['variance', 'variances', 'var', 'deviation', 'difference', 'diff', 'gap', 'increase', 'decrease']);

/** Whether a heading is an actual, a plan (budget, estimate, forecast, ABP) or a variance, and the heading without those words. */
export function readScenario(text: string): { scenario?: Scenario; rest: string } {
  const plain = text.replace(/\binc\s*\/\s*\(?\s*dec\s*\)?/gi, ' variance ').replace(/\bv\s*\/\s*s\b|\bvs\.?\b|\bversus\b/gi, ' vs ');
  // the words, with short forms spelled out (ABP is the annual business plan, Bgt the budget)
  const spelled = (spellOutHeading(plain)[0] ?? plain.split(/[^A-Za-z0-9&/]+/)).join(' ').toLowerCase();
  const words = spelled.split(/[^a-z]+/).filter(Boolean);
  const has = (set: Set<string>) => words.some(w => set.has(w)) || [...set].some(p => p.includes(' ') && spelled.includes(p));
  const plan = has(PLAN_WORDS), actual = has(ACTUAL_WORDS), variance = has(VARIANCE_WORDS) || (plan && actual && /\bvs\b/.test(plain));
  const scenario: Scenario | undefined = variance ? 'Variance' : plan && !actual ? 'Plan' : actual && !plan ? 'Actual' : undefined;
  if (!scenario) return { rest: text };
  // take the scenario words (as written, or as their short form) out of the heading
  const drop = (w: string) => {
    const meant = (spellOutHeading(w)[0] ?? [w]).join(' ').toLowerCase();
    return [...PLAN_WORDS, ...ACTUAL_WORDS, ...VARIANCE_WORDS].some(x => x === meant || meant.split(' ').some(y => y === x) && meant.split(' ').length <= 3) || /^(vs|v\/s|analysis|inc|dec)$/i.test(w);
  };
  const rest = plain.replace(/\(([^)]*)\)/g, ' $1 ').split(/\s+/).filter(w => w && !drop(w.replace(/[^A-Za-z/]/g, ''))).join(' ');
  return { scenario, rest };
}

/** Tidy a heading's leftovers: no stray punctuation or joining words at its ends. */
const tidy = (s: string) => s.replace(/[()[\]]/g, ' ').replace(/\s+/g, ' ').replace(/^[\s\-–:,/&@.]+|[\s\-–:,/&.]+$/g, '').replace(/^(and|of|for|in|the|vs)\s+|\s+(and|of|for|in|the|vs)$/gi, '').trim();

// ── the grid ──

export interface Grid {
  sheet: Sheet;
  /** the value a cell shows (formulas worked out) */
  val(r: number, c: number): Value;
}

/** A cell's text: lines written one letter each ("C\nO\nN\nS…") read as one word. */
function cellText(v: Value): string {
  if (typeof v !== 'string' || v.startsWith('=')) return '';
  const lines = v.split(/\r?\n/).map(x => x.trim()).filter(Boolean);
  if (lines.length >= 3 && lines.every(l => l.length <= 1)) return lines.join('');
  return v.replace(/\s+/g, ' ').trim();
}

const GENERATED = /^column\s?\d+$/i;

function headingAt(g: Grid, r: number, c: number): string {
  let v = g.val(r, c);
  let rr = r, cc = c;
  if (v === null || v === '' || v === undefined || (typeof v === 'string' && GENERATED.test(v.trim()))) {
    const m = g.sheet.merges.find(x => x.r1 <= r && x.r2 >= r && x.c1 <= c && x.c2 >= c);
    if (!m) return '';
    rr = m.r1; cc = m.c1; v = g.val(rr, cc);
  }
  if (typeof v === 'number') {
    const nf = g.sheet.styles[`${rr}:${cc}`]?.nf ?? g.sheet.colStyles[cc]?.nf;
    if (nf && isDateFormat(nf)) return shownHeading(v, nf);
    return Number.isInteger(v) && v >= 1900 && v <= 2100 ? String(v) : '';
  }
  const t = cellText(v);
  // "Column3" is a name a table gave an empty heading cell, not the sheet's own words
  return GENERATED.test(t) ? '' : t;
}

const num = (v: Value): number | null => (typeof v === 'number' && Number.isFinite(v) ? v : null);
const isBlank = (v: Value) => v === null || v === undefined || v === '' || (typeof v === 'string' && !v.trim());
/** A number written as a heading (a date shown as Apr-26, a year). */
function headingNumber(g: Grid, r: number, c: number): boolean {
  const v = g.val(r, c);
  if (typeof v !== 'number') return false;
  if (Number.isInteger(v) && v >= 1900 && v <= 2100) return true;
  const nf = g.sheet.styles[`${r}:${c}`]?.nf ?? g.sheet.colStyles[c]?.nf;
  return !!nf && isDateFormat(nf);
}

/** A row of headings over the columns c1..c2: text (or dates) only, at least `min` of them. */
function headingRow(g: Grid, r: number, c1: number, c2: number, min = 2): boolean {
  let n = 0;
  for (let c = c1; c <= c2; c++) {
    const v = g.val(r, c);
    if (isBlank(v)) continue;
    if (typeof v === 'number' && !headingNumber(g, r, c)) return false;
    if (isError(v)) return false;
    n++;
  }
  return n >= min;
}

function rowEmpty(g: Grid, r: number, c1: number, c2: number) {
  for (let c = c1; c <= c2; c++) if (!isBlank(g.val(r, c))) return false;
  return true;
}
function colEmpty(g: Grid, c: number, r1: number, r2: number) {
  for (let r = r1; r <= r2; r++) if (!isBlank(g.val(r, c))) return false;
  return true;
}

// ── blocks ──

export interface ReportColumn {
  c: number;
  /** the heading rows over it, top first */
  parts: string[];
  heading: string;
  period?: Period;
  scenario?: Scenario;
  measure: string;
  group?: string;
  /** a rate or percentage: averaged, never added up */
  rate: boolean;
  use: boolean;
  why?: string;
}

export interface ReportRow { r: number; item: string; section?: string; attrs?: string[]; kind: 'item' | 'total' | 'section' | 'blank'; period?: Period; why?: string }

export interface ReportBlock {
  range: Range;
  headerRows: number[];
  labelCol: number;
  /** other text columns that describe each line (a type or category beside the name) */
  attrs: { c: number; name: string }[];
  /** what the label column is called ("Particulars", "Bank") */
  itemName: string;
  /** the group this whole block is about (a company written down the side, a title above) */
  group?: string;
  title?: string;
  /** the rows are the periods (a month per row) */
  rowPeriods: boolean;
  columns: ReportColumn[];
  rows: ReportRow[];
}

const TOTAL_LABEL = /^\s*(grand\s+|sub\s*-?\s*)?totals?\b|\btotals?\s*(\(.*\))?\s*$|^\s*net\s+total\b/i;
const RATE_NAME = /(^|[^a-z])(rate|rates|roi|yield|%|percent|percentage|wacc|spread|coupon|irr|margin %)([^a-z]|$)|^@$/i;

/** The heading row of the block a seed range belongs to: the seed's own top row, or a row of headings a little above it. */
function findHeader(g: Grid, seed: Range): number {
  const width = seed.c2 - seed.c1 + 1;
  const min = width >= 3 ? 2 : 1;
  let blanks = 0;
  for (let r = seed.r1; r >= Math.max(0, seed.r1 - 25); r--) {
    if (rowEmpty(g, r, seed.c1, seed.c2)) { if (++blanks >= 2) break; continue; }
    blanks = 0;
    if (headingRow(g, r, seed.c1, seed.c2, min) && !(r === seed.r1 && /:\s*$/.test(headingAt(g, r, seed.c1)))) return r;
  }
  return seed.r1;
}

/** The text columns at the left of a block, up to the first column of figures. */
function textColumnsOf(g: Grid, r1: number, r2: number, c1: number, c2: number): { c: number; text: number; distinct: number }[] {
  const out: { c: number; text: number; distinct: number }[] = [];
  for (let c = c1; c <= c2; c++) {
    let text = 0, nums = 0;
    const seen = new Set<string>();
    for (let r = r1; r <= Math.min(r2, r1 + 400); r++) {
      const v = g.val(r, c);
      if (typeof v === 'string' && v.trim() && !v.startsWith('=')) { text++; seen.add(v.trim().toLowerCase()); }
      else if (typeof v === 'number') nums++;
    }
    if (nums > text) break;
    out.push({ c, text, distinct: seen.size });
  }
  return out;
}

/** The column naming each line: of the text columns, the one with the most different names (the nearest the figures on a tie). */
function labelColumnOf(cols: { c: number; text: number; distinct: number }[], c1: number): number {
  const real = cols.filter(x => x.text >= 2);
  if (!real.length) return c1;
  return real.reduce((best, x) => (x.distinct >= best.distinct ? x : best)).c;
}

/** One report block, grown from a seed (a detected table) to its full heading rows, columns and lines. */
export function readBlock(g: Grid, seed: Range): (ReportBlock & { rest?: Range }) | null {
  const nCols = Math.max(seed.c2 + 1, ...g.sheet.rows.slice(seed.r1, seed.r2 + 1).map(r => r?.length ?? 0));
  let H = findHeader(g, seed);
  let c1 = seed.c1, c2 = seed.c2;
  const headerRows = [H];
  // a second heading row under the first ("Utilisation | @ | Interest" under "Consolidated")
  const figuresBelow = (c: number, from: number) => { for (let r = from; r <= from + 15; r++) if (num(g.val(r, c)) !== null && !headingNumber(g, r, c)) return true; return false; };
  if (headingRow(g, H + 1, c1 + 1, c2, 2) && !headingRow(g, H + 2, c1 + 1, c2, 2) && [2, 3, 4, 5, 6, 7].some(k => rowHasNumbers(g, H + k, c1 + 1, c2))) { headerRows.push(H + 1); }
  // band rows above ("April 2026 (Plan)" over its three columns): headings over the figures, no numbers
  for (let r = H - 1; r >= Math.max(0, H - 2); r--) {
    let over = 0, bad = false;
    for (let c = c1; c <= c2; c++) {
      const v = g.val(r, c);
      if (isBlank(v)) continue;
      if (typeof v === 'number' && !headingNumber(g, r, c)) { bad = true; break; }
      const span = g.sheet.merges.find(m => m.r1 === r && m.c1 === c);
      if (c > c1 && (figuresBelow(c, H + 1) || (span && span.c2 > c && figuresBelow(span.c2, H + 1)))) over++;
    }
    if (bad || !over) break;
    // a lone title over the whole block is a title, not a band
    const merged = g.sheet.merges.find(m => m.r1 === r && m.c1 <= c1 && m.c2 >= c2 - 1);
    if (merged) break;
    headerRows.unshift(r);
    H = r;
  }
  const top = headerRows[0], last = headerRows[headerRows.length - 1];
  let end = Math.max(seed.r2, last + 1);
  // more columns to the right, past a blank spacer column or two, under the same heading rows
  let gap = 0;
  for (let c = c2 + 1; c < nCols + 2; c++) {
    if (colEmpty(g, c, top, end)) { if (++gap > 2) break; continue; }
    const head = headerRows.some(hr => headingAt(g, hr, c));
    let numbers = 0;
    for (let r = last + 1; r <= end; r++) if (num(g.val(r, c)) !== null) numbers++;
    if (!head || !numbers) break;
    c2 = c; gap = 0;
  }
  const textCols = textColumnsOf(g, last + 1, end, c1, c2);
  const labelCol = labelColumnOf(textCols, c1);
  // a second copy of the layout beside the first ("Estimates" then "Actual", each with its own Particulars) is a block of its own
  let rest: Range | undefined;
  const labelHead = headingAt(g, last, labelCol).toLowerCase();
  for (let c = labelCol + 2; c <= c2; c++) {
    let text = 0, nums = 0;
    for (let r = last + 1; r <= end; r++) { const v = g.val(r, c); if (typeof v === 'string' && v.trim() && !v.startsWith('=')) text++; else if (typeof v === 'number') nums++; }
    const sameHead = !!labelHead && headingAt(g, last, c).toLowerCase() === labelHead;
    if (text >= 2 && text > nums && (sameHead || colEmpty(g, c - 1, last + 1, end))) {
      rest = { r1: seed.r1, c1: c, r2: seed.r2, c2 };
      c2 = c - 1;
      while (c2 > labelCol && colEmpty(g, c2, top, end)) c2--;
      break;
    }
  }
  // more lines underneath: past section lines and single blank lines, up to the next heading or two blank lines
  const repeats = new Set(headerRows.flatMap(hr => { const out: string[] = []; for (let c = c1; c <= c2; c++) { const h = headingAt(g, hr, c).toLowerCase(); if (h) out.push(h); } return out; }));
  const isRepeat = (r: number) => {
    let same = 0, filled = 0;
    for (let c = c1; c <= c2; c++) { const h = headingAt(g, r, c).toLowerCase(); if (!h) continue; filled++; if (repeats.has(h)) same++; }
    return filled >= 2 && same >= Math.ceil(filled * 0.5);
  };
  let blanks = 0;
  for (let r = last + 1; r < Math.min(g.sheet.rows.length, last + 5000); r++) {
    if (rowEmpty(g, r, c1, c2)) { if (++blanks >= 2) break; continue; }
    if (isRepeat(r) || (r > end && headingRow(g, r, labelCol + 1, c2, 2) && !rowHasNumbers(g, r, labelCol + 1, c2))) break;
    // a line after a gap that sits right on top of a new heading belongs to the next block
    if (blanks && r + 1 < g.sheet.rows.length && isRepeat(r + 1)) break;
    if (r > end) end = r;
    blanks = 0;
  }
  if (end <= last) return null;
  const textCols2 = textColumnsOf(g, last + 1, end, c1, c2);
  // other text columns filled on most lines describe each line (a type beside the name); sparse ones name the block
  const lines = Math.max(1, end - last);
  const attrs = textCols2.filter(x => x.c !== labelCol && x.text >= Math.max(2, lines * 0.4) && x.distinct >= 2).map(x => ({ c: x.c, name: headingAt(g, last, x.c) || headingAt(g, top, x.c) || 'Type' }));

  // the block's own name: written down the side (a company, spelled one letter a line), or a title line above
  let group: string | undefined, title: string | undefined;
  for (let c = c1; c < labelCol; c++) {
    if (attrs.some(a => a.c === c)) continue;
    for (let r = top; r <= Math.min(end, top + 2); r++) { const t = headingAt(g, r, c); if (t && !group) group = t; }
  }
  for (let r = top - 1; r >= Math.max(0, top - 3); r--) {
    if (rowEmpty(g, r, 0, c2)) continue;
    let only = '', n = 0;
    for (let c = 0; c <= c2; c++) { const t = headingAt(g, r, c); if (t) { n++; only = only || t; } }
    if (n === 1 && only && !TOTAL_LABEL.test(only)) { title = only; break; }
    break;
  }

  // ── columns ──
  const columns: ReportColumn[] = [];
  const rowHeadings = new Map(headerRows.map(hr => { const set = new Set<string>(); for (let c = c1; c <= c2; c++) { const h = headingAt(g, hr, c); if (h) set.add(h.toLowerCase()); } return [hr, set] as const; }));
  const bandFill = headerRows.slice(0, -1).map(hr => {
    let carry = '';
    const out = new Map<number, string>();
    for (let c = labelCol + 1; c <= c2; c++) {
      const own = headingAt(g, hr, c);
      const inMerge = g.sheet.merges.some(m => m.r1 <= hr && m.r2 >= hr && m.c1 <= c && m.c2 >= c);
      if (own) carry = own;
      else if (inMerge) carry = '';
      else if (colEmpty(g, c, top, end)) carry = '';
      out.set(c, own || carry);
    }
    return out;
  });
  for (let c = labelCol + 1; c <= c2; c++) {
    let numbers = 0;
    for (let r = last + 1; r <= end; r++) if (num(g.val(r, c)) !== null) numbers++;
    const parts = [...bandFill.map(m => m.get(c) ?? ''), headingAt(g, last, c)].map(p => undupe(p, rowHeadings.get(last)!));
    if (!numbers) continue;
    // a heading that already carries the band over it ("April 2026 (Plan) Utilisation" under "April 2026 (Plan)")
    for (let i = parts.length - 1; i > 0; i--) for (let j = 0; j < i; j++) if (parts[j] && parts[i].toLowerCase().startsWith(parts[j].toLowerCase()) && parts[i].length > parts[j].length) parts[i] = parts[i].slice(parts[j].length).trim();
    const heading = parts.filter(Boolean).filter((p, i, a) => a.indexOf(p) === i).join(' ');
    let period: Period | undefined, scenario: Scenario | undefined;
    const rests: string[] = [];
    for (const p of parts) {
      let rest = p;
      const pr = readPeriod(rest); if (pr.period && !period) { period = pr.period; rest = pr.rest; }
      const sc = readScenario(rest); if (sc.scenario && !scenario) { scenario = sc.scenario; rest = sc.rest; }
      rests.push(tidy(rest));
    }
    const lowest = rests[rests.length - 1];
    let measure = lowest === '@' || /^@\s*$/.test(parts[parts.length - 1]) ? 'Rate' : lowest;
    const upper = rests.slice(0, -1).filter(Boolean).filter(x => x.toLowerCase() !== measure.toLowerCase());
    let grp = upper.length ? upper.join(' ') : undefined;
    if (!measure && grp && !bandFill.length) { measure = grp; grp = undefined; }
    columns.push({ c, parts, heading: heading || `Column ${c + 1}`, period, scenario, measure: measure || '', group: grp, rate: false, use: !!heading, why: heading ? undefined : 'it has figures but no heading' });
  }
  // the title can say what the whole block is ("ABP - FY 2026-27": a plan for a year)
  if (title) {
    const tp = readPeriod(title), ts = readScenario(tp.rest);
    const anyPeriod = columns.some(x => x.period);
    for (const col of columns) {
      if (!col.scenario && ts.scenario) col.scenario = ts.scenario;
      if (!col.period && tp.period && tp.period.kind !== 'total' && !anyPeriod) col.period = tp.period;
    }
  }
  // a figure with no name of its own
  for (const col of columns) if (!col.measure) col.measure = 'Value';
  for (const col of columns) {
    const vals: number[] = [];
    for (let r = last + 1; r <= end; r++) { const v = num(g.val(r, col.c)); if (v !== null && v !== 0) vals.push(v); }
    col.rate = RATE_NAME.test(col.measure) || /^@/.test(col.parts[col.parts.length - 1] ?? '') || (vals.length >= 3 && vals.every(v => Math.abs(v) < 1) && /rate|%|@|roi|yield/i.test(col.heading));
  }

  // ── rows ──
  const itemName = headingAt(g, last, labelCol) || headingAt(g, top, labelCol) || 'Item';
  const used = columns.filter(c => c.use);
  const rows: ReportRow[] = [];
  let section: string | undefined;
  let prevItem = '';
  // the lines are months: their labels are periods, never rates
  const rowPeriodsHint = (() => { let p = 0, n = 0; for (let r = last + 1; r <= Math.min(end, last + 30); r++) { const t = headingAt(g, r, labelCol); if (!t) continue; n++; if (readPeriod(t).period) p++; } return n >= 3 && p >= n * 0.6; })();
  const numbersIn = (r: number) => used.reduce((n, col) => n + (num(g.val(r, col.c)) !== null ? 1 : 0), 0);
  for (let r = last + 1; r <= end; r++) {
    let label = headingAt(g, r, labelCol);
    const n = numbersIn(r);
    if (!label) {
      if (n) rows.push({ r, item: '', kind: 'blank', why: 'it has figures but no name' });
      continue;
    }
    // "- Domestic" under "LC opening - Import" is "LC opening - Domestic"
    const raw = g.val(r, labelCol);
    if (typeof raw === 'string' && /^\s*[-–]\s*\S/.test(raw) && prevItem) label = `${prevItem.split(' - ')[0]} - ${label.replace(/^[-–]\s*/, '')}`;
    // "Non-Fund Based:" with only zeros beside it (sums of empty columns) is still a section heading
    if (n && /:\s*$/.test(label) && used.every(col => !num(g.val(r, col.c)))) {
      section = label.replace(/:\s*$/, '').replace(/^(add|less)\s*:\s*/i, '').trim();
      rows.push({ r, item: label, kind: 'section' });
      prevItem = '';
      continue;
    }
    if (!n && TOTAL_LABEL.test(label)) { rows.push({ r, item: label, section, kind: 'blank', why: 'a total line with no figures' }); continue; }
    if (!n) {
      const next = (k: number) => r + k <= end && numbersIn(r + k) > 0 && !TOTAL_LABEL.test(headingAt(g, r + k, labelCol));
      if (/:\s*$/.test(label) || (next(1) && next(2))) {
        section = label.replace(/:\s*$/, '').replace(/^(add|less)\s*:\s*/i, '').trim();
        rows.push({ r, item: label, kind: 'section' });
        prevItem = '';
        continue;
      }
      rows.push({ r, item: label, section, kind: 'blank', why: 'no figures' });
      continue;
    }
    const period = readPeriod(label).period;
    // a line of rates (WACC, Yield %) is worked out from the others: it is never added up
    if (RATE_NAME.test(label) && label.split(/\s+/).length <= 3 && !rowPeriodsHint) { rows.push({ r, item: label, section, kind: 'blank', why: 'a rate worked out from the other lines' }); continue; }
    const kind: ReportRow['kind'] = TOTAL_LABEL.test(label) ? 'total' : 'item';
    const at = attrs.map(a => headingAt(g, r, a.c));
    rows.push({ r, item: label, section, kind, period, ...(attrs.length ? { attrs: at } : {}), why: kind === 'total' ? 'it is a total line' : undefined });
    if (kind === 'item') prevItem = label;
  }
  // a line that adds up the lines above it is a total, whatever it is called
  const addCols = used.filter(c => !c.rate);
  let seg: ReportRow[] = [];
  for (const row of rows) {
    if (row.kind === 'section') { seg = []; continue; }
    if (row.kind === 'total') { seg = []; continue; }
    if (row.kind !== 'item') continue;
    if (seg.length >= 2 && addCols.length) {
      let match = 0, tried = 0;
      for (const col of addCols) {
        const v = num(g.val(row.r, col.c));
        if (v === null || v === 0) continue;
        tried++;
        const sum = seg.reduce((s, x) => s + (num(g.val(x.r, col.c)) ?? 0), 0);
        if (Math.abs(sum - v) <= Math.abs(v) * 0.005 + 0.01) match++;
      }
      if (tried >= 1 && match >= Math.max(1, Math.ceil(tried * 0.8))) { row.kind = 'total'; row.why = 'it adds up the lines above it'; seg = []; continue; }
    }
    seg.push(row);
  }
  // the rows are the periods (a month a line): sums of months (Q-1, H-1, FY) are totals
  const labelled = rows.filter(r => r.kind === 'item' || r.kind === 'total');
  const rowPeriods = labelled.length >= 3 && labelled.filter(r => r.period).length >= labelled.length * 0.6;
  if (rowPeriods) {
    const months = labelled.some(r => r.period?.kind === 'month');
    for (const r of labelled) if (r.kind === 'item' && (!r.period || (months && r.period.kind !== 'month'))) { r.kind = 'total'; r.why = r.period ? `${r.period.label} adds up months` : 'not a period'; }
  }
  return { rest, range: { r1: top, c1: Math.min(c1, labelCol), r2: end, c2 }, headerRows, labelCol, attrs, itemName, group, title, rowPeriods, columns, rows };
}

/** "ABP Q12" written for a second "ABP Q1" (a table's headings must differ): the heading as the sheet meant it. */
function undupe(h: string, row: Set<string>): string {
  if (!/\d$/.test(h)) return h;
  for (const k of [1, 2]) { const stem = h.slice(0, -k).trim(); if (stem && stem !== h && row.has(stem.toLowerCase())) return stem; }
  return h;
}

function rowHasNumbers(g: Grid, r: number, c1: number, c2: number) {
  for (let c = c1; c <= c2; c++) if (num(g.val(r, c)) !== null && !headingNumber(g, r, c)) return true;
  return false;
}

/** Where tables start on a sheet nobody marked up: a row of headings with figures under it. */
export function findSeeds(g: Grid): Range[] {
  const out: Range[] = [];
  const nRows = Math.min(g.sheet.rows.length, 20_000);
  for (let r = 0; r < nRows - 1; r++) {
    const row = g.sheet.rows[r];
    if (!row || out.some(x => r >= x.r1 && r <= x.r2)) continue;
    let c1 = -1, c2 = -1;
    for (let c = 0; c < row.length; c++) if (!isBlank(g.val(r, c))) { if (c1 < 0) c1 = c; c2 = c; }
    if (c1 < 0 || c2 - c1 < 1 || !headingRow(g, r, c1, c2, 2)) continue;
    let end = r, blanks = 0;
    for (let k = r + 1; k < nRows && blanks < 2; k++) { if (rowEmpty(g, k, c1, c2)) { blanks++; continue; } blanks = 0; end = k; }
    if (end > r && [1, 2, 3, 4, 5, 6].some(k => r + k <= end && rowHasNumbers(g, r + k, c1, c2))) out.push({ r1: r, c1, r2: end, c2 });
  }
  return out;
}

// ── what to keep ──

export interface Question {
  id: string;
  text: string;
  options: string[];
  /** the option assumed until the user picks another */
  answer: number;
}

export interface SheetReading {
  blocks: ReportBlock[];
  /** true when the sheet is laid out as a report (bands, sections, totals, periods across), not a plain list */
  report: boolean;
  tables: TidyTable[];
  notes: string[];
  questions: Question[];
}

export interface TidyTable {
  name: string;
  headers: string[];
  rows: (string | number | null)[][];
  /** which columns are dates, rates and figures */
  kinds: ('text' | 'date' | 'rate' | 'number')[];
  blocks: number[];
  scenarios: Scenario[];
  /** months with figures, in order, per scenario */
  filled: Partial<Record<Scenario | 'All', string[]>>;
}

const FINER: PeriodKind[] = ['month', 'quarter', 'half', 'part', 'year', 'ytd', 'total'];

/** Decide which columns carry the figures, so nothing is counted twice (totals, quarters next to their months, variances next to plan and actual). */
function chooseColumns(b: ReportBlock, notes: string[]) {
  const used = b.columns.filter(c => c.use);
  const kinds = new Set(used.map(c => c.period?.kind).filter(Boolean) as PeriodKind[]);
  const finest = FINER.find(k => kinds.has(k));
  const dropped = new Map<string, string[]>();
  const drop = (c: ReportColumn, why: string) => { c.use = false; c.why = why; const l = dropped.get(why) ?? dropped.set(why, []).get(why)!; l.push(c.heading); };
  for (const c of used) {
    if (c.period && finest && c.period.kind !== finest) drop(c, finest === 'month' ? 'it adds up months shown in their own columns' : 'it adds up periods shown in their own columns');
    else if (!c.period && finest && /^(total|grand total)$/i.test(c.measure)) drop(c, 'it is a total of other columns');
    else if (c.period?.kind === 'total' && finest === 'total' && used.some(x => !x.period)) drop(c, 'it is a total of other columns');
  }
  const scen = new Set(used.filter(c => c.use).map(c => c.scenario));
  if (scen.has('Plan') && scen.has('Actual')) for (const c of used) if (c.use && c.scenario === 'Variance') drop(c, 'it is the difference of plan and actual, which is worked out again');
  // a group band named "Total" next to its parts
  const groups = new Set(used.filter(c => c.use && c.group).map(c => c.group!.toLowerCase()));
  if (groups.size >= 2) for (const c of used) if (c.use && c.group && /^(grand\s+)?total$/i.test(c.group)) drop(c, 'it is a total of other columns');
  const short = (h: string) => (h.length > 32 ? h.slice(0, 30).trim() + '…' : h);
  for (const [why, hs] of dropped) notes.push(`Left out ${hs.length} column${hs.length > 1 ? 's' : ''} (${[...new Set(hs.map(short))].slice(0, 3).join('; ')}${hs.length > 3 ? '; …' : ''}) because ${why}.`);
}

const scenarioOrder: Scenario[] = ['Plan', 'Actual', 'Variance'];

/**
 * Reads a whole sheet: every report block grown from the seed ranges (the
 * tables found on it), the columns each figure comes from, and the figures as
 * plain tables. `answers` are the user's picks for the questions (by id).
 */
export function readSheet(g: Grid, seeds: Range[], answers: Record<string, number> = {}): SheetReading {
  if (!seeds.length) seeds = findSeeds(g);
  const blocks: ReportBlock[] = [];
  const inside = (a: Range, b: Range) => a.r1 >= b.r1 && a.r2 <= b.r2 && a.c1 >= b.c1 && a.c2 <= b.c2;
  const overlaps = (a: Range, b: Range) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
  const queue = [...seeds].sort((a, b) => a.r1 - b.r1 || a.c1 - b.c1);
  for (let qi = 0; qi < queue.length && qi < 500; qi++) {
    const seed = queue[qi];
    if (blocks.some(b => inside(seed, b.range) || (overlaps(seed, b.range) && seed.r1 >= b.range.r1 && seed.r1 <= b.range.r2 && seed.c1 <= b.range.c2))) continue;
    const b = readBlock(g, seed);
    if (b?.rest) queue.splice(qi + 1, 0, b.rest);
    if (!b || !b.columns.some(c => c.use) || !b.rows.some(r => r.kind === 'item')) continue;
    if (blocks.some(x => overlaps(x.range, b.range))) continue;
    blocks.push(b);
  }
  const notes: string[] = [];
  const questions: Question[] = [];
  for (const b of blocks) chooseColumns(b, notes);

  // headings with a month but no plan / actual word, beside ones that have it: most likely actuals
  const all = blocks.flatMap(b => b.columns.filter(c => c.use));
  const named = new Set(all.map(c => c.scenario).filter(Boolean));
  const bare = all.filter(c => !c.scenario && c.period);
  if (named.size && bare.length) {
    const q: Question = { id: 'bare-periods', text: `${bare.length} column${bare.length > 1 ? 's' : ''} (${bare.slice(0, 3).map(c => c.heading).join(', ')}${bare.length > 3 ? '…' : ''}) name${bare.length > 1 ? '' : 's'} a period but not whether ${bare.length > 1 ? 'they are' : 'it is'} actual or plan.`, options: ['Actual', 'Plan', 'Leave them out'], answer: answers['bare-periods'] ?? (named.has('Plan') && !named.has('Actual') ? 0 : named.has('Actual') && !named.has('Plan') ? 1 : 0) };
    questions.push(q);
    for (const c of bare) { if (q.answer === 2) { c.use = false; c.why = 'you chose to leave it out'; } else c.scenario = q.options[q.answer] as Scenario; }
  }
  const noHeading = all.filter(c => !c.use && c.why === 'it has figures but no heading');
  if (noHeading.length) notes.push(`Left out ${noHeading.length} column${noHeading.length > 1 ? 's' : ''} that ha${noHeading.length > 1 ? 've' : 's'} figures but no heading.`);

  const report = blocks.some(b => b.headerRows.length > 1 || b.rows.some(r => r.kind === 'section' || r.kind === 'total') || b.columns.filter(c => c.period).length >= 3 || b.rowPeriods);

  // ── the figures as plain tables: blocks with the same columns go together ──
  const sig = (b: ReportBlock) => [b.rowPeriods ? 'rows' : 'cols', ...new Set(b.columns.filter(c => c.use).map(c => `${c.group ?? ''}|${c.measure}`))].join('§');
  const groupsOf = new Map<string, number[]>();
  blocks.forEach((b, i) => { const k = sig(b); groupsOf.set(k, [...(groupsOf.get(k) ?? []), i]); });
  const tables: TidyTable[] = [];
  let emptyAsked = false;
  for (const idxs of groupsOf.values()) {
    const bs = idxs.map(i => blocks[i]);
    type Rec = { group?: string; section?: string; attrs?: string[]; item: string; period?: Period; scenario?: Scenario; measure: string; value: number; rate: boolean };
    const recs: Rec[] = [];
    bs.forEach((b, k) => {
      const blockGroup = b.group ?? (bs.length > 1 && new Set(bs.map(x => x.title)).size > 1 ? b.title : undefined);
      void k;
      for (const row of b.rows) {
        if (row.kind !== 'item') continue;
        for (const col of b.columns) {
          if (!col.use) continue;
          const v = num(g.val(row.r, col.c));
          if (v === null) continue;
          const groupName = [blockGroup, col.group].filter(Boolean).join(' · ') || undefined;
          recs.push({ group: groupName, section: row.section, attrs: row.attrs, item: b.rowPeriods ? '' : row.item, period: b.rowPeriods ? row.period : col.period, scenario: col.scenario, measure: b.rowPeriods && col.group ? `${col.group} ${col.measure}` : col.measure, value: v, rate: col.rate });
        }
      }
    });
    if (!recs.length) continue;
    // a group that adds up the others ("Consolidated" beside each company) would count everything twice
    const groupNames = [...new Set(recs.map(r => r.group).filter((x): x is string => !!x))];
    if (groupNames.length >= 2) {
      const cell = new Map<string, number>();
      const k = (r: Rec) => [r.section, ...(r.attrs ?? []), r.item, r.period?.label, r.scenario, r.measure].join('§');
      for (const r of recs) if (!r.rate) cell.set(`${r.group}§${k(r)}`, r.value);
      for (const g0 of groupNames) {
        let tried = 0, match = 0;
        for (const r of recs) {
          if (r.group !== g0 || r.rate || !r.value) continue;
          tried++;
          const rest = groupNames.filter(x => x !== g0).reduce((sum, x) => sum + (cell.get(`${x}§${k(r)}`) ?? 0), 0);
          if (Math.abs(rest - r.value) <= Math.abs(r.value) * 0.005 + 0.01) match++;
        }
        // a total covers every line the others have
        let uncovered = 0;
        for (const r of recs) if (r.group !== g0 && !r.rate && r.value && !cell.get(`${g0}§${k(r)}`)) uncovered++;
        if (tried >= 3 && match >= tried * 0.8 && uncovered <= tried * 0.1) {
          notes.push(`Left out "${g0}": it adds up the other groups, so keeping it would count everything twice.`);
          for (let i = recs.length - 1; i >= 0; i--) if (recs[i].group === g0) recs.splice(i, 1);
          break;
        }
      }
    }
    if (bs[0].rowPeriods) for (const r of recs) if (r.group) r.group = r.group.split(' · ').filter(x => !r.measure.startsWith(x)).join(' · ') || undefined;
    // months with no figures yet (zero or empty in every line) at the end of a yearly sheet
    const filled: TidyTable['filled'] = {};
    const months = [...new Map(recs.filter(r => r.period?.kind === 'month' && r.period.order !== undefined).map(r => [r.period!.label, r.period!])).values()].sort((a, b) => a.order! - b.order!);
    const unfilled = new Set<string>();
    if (months.length >= 3) {
      for (const sc of [...new Set(recs.map(r => r.scenario))]) {
        const has = new Set(recs.filter(r => r.scenario === sc && r.period?.kind === 'month' && r.value !== 0 && !r.rate).map(r => r.period!.label));
        let lastFilled = -1;
        months.forEach((m, i) => { if (has.has(m.label)) lastFilled = i; });
        const empty = months.slice(lastFilled + 1).map(m => m.label);
        filled[sc ?? 'All'] = months.slice(0, lastFilled + 1).map(m => m.label);
        if (empty.length && lastFilled >= 0) {
          const id = `empty-months${sc ? '-' + sc : ''}`;
          const q: Question = { id, text: `${empty[0]}${empty.length > 1 ? ` to ${empty[empty.length - 1]}` : ''}${sc ? ` (${sc.toLowerCase()})` : ''} ha${empty.length > 1 ? 've' : 's'} no figures yet. I read ${empty.length > 1 ? 'them' : 'it'} as not filled in yet.`, options: ['Not filled in yet: leave out', 'They are real zeros: keep'], answer: answers[id] ?? 0 };
          if (!questions.some(x => x.id === id)) questions.push(q);
          emptyAsked = true;
          if (q.answer === 0) for (const m of empty) unfilled.add(`${sc ?? ''}|${m}`);
        }
      }
    }
    const kept = recs.filter(r => !(r.period && unfilled.has(`${r.scenario ?? ''}|${r.period.label}`)));
    // one line per group, section, item, period and scenario; one column per figure
    const measures: string[] = [];
    const rateOf = new Map<string, boolean>();
    for (const r of kept) { if (!measures.includes(r.measure)) measures.push(r.measure); rateOf.set(r.measure, (rateOf.get(r.measure) ?? true) && r.rate); }
    const attrNames = bs[0].attrs.map(a => a.name);
    const hasGroup = kept.some(r => r.group), hasSection = kept.some(r => r.section), hasItem = kept.some(r => r.item), hasPeriod = kept.some(r => r.period), hasScenario = kept.some(r => r.scenario);
    const allMonths = hasPeriod && kept.every(r => r.period?.kind === 'month' && r.period.order !== undefined && r.period.order > 12);
    const groupName = kept.some(r => r.group && /\b(ltd|limited|pvt|inc|llc|corp|plc|gmbh|company)\b/i.test(r.group)) ? 'Company' : 'Group';
    const itemName = bs[0].itemName && !/^(item|column\s*\d+)$/i.test(bs[0].itemName) ? bs[0].itemName : 'Item';
    const headers = [
      ...(hasGroup ? [groupName] : []), ...(hasSection ? ['Section'] : []), ...attrNames, ...(hasItem ? [itemName] : []),
      ...(hasPeriod ? ['Period'] : []), ...(allMonths ? ['Month'] : []), ...(hasScenario ? ['Scenario'] : []), ...measures,
    ];
    const kinds: TidyTable['kinds'] = headers.map((h, i) => (i < headers.length - measures.length ? (h === 'Month' ? 'date' : 'text') : rateOf.get(h) ? 'rate' : 'number'));
    const lines = new Map<string, (string | number | null)[]>();
    for (const r of kept) {
      const key = [r.group, r.section, ...(r.attrs ?? []), r.item, r.period?.label, r.scenario].join('§');
      let line = lines.get(key);
      if (!line) {
        line = [
          ...(hasGroup ? [r.group ?? ''] : []), ...(hasSection ? [r.section ?? ''] : []), ...attrNames.map((_, i) => r.attrs?.[i] ?? ''), ...(hasItem ? [r.item] : []),
          ...(hasPeriod ? [r.period?.label ?? ''] : []), ...(allMonths ? [dateToSerial(Math.floor(r.period!.order! / 12), (r.period!.order! % 12) + 1, 1)] : []),
          ...(hasScenario ? [r.scenario ?? ''] : []), ...measures.map(() => null),
        ];
        lines.set(key, line);
      }
      line[headers.length - measures.length + measures.indexOf(r.measure)] = r.value;
    }
    // lines with nothing but zeros say nothing
    const rows = [...lines.values()].filter(l => l.slice(headers.length - measures.length).some(v => v !== null && v !== 0));
    if (!rows.length) continue;
    // plan first, then actual, in period order
    if (hasScenario) {
      const si = headers.indexOf('Scenario');
      rows.sort((a, b) => scenarioOrder.indexOf(a[si] as Scenario) - scenarioOrder.indexOf(b[si] as Scenario));
    }
    const name = bs.length === 1 ? (bs[0].title ?? bs[0].group ?? '') : '';
    tables.push({ name, headers, rows, kinds, blocks: idxs, scenarios: scenarioOrder.filter(s => kept.some(r => r.scenario === s)), filled });
  }
  const totals = blocks.reduce((n, b) => n + b.rows.filter(r => r.kind === 'total').length, 0);
  if (totals) notes.push(`Left out ${totals} total line${totals > 1 ? 's' : ''} so nothing is counted twice; totals are worked out again from the lines.`);
  const nameless = blocks.reduce((n, b) => n + b.rows.filter(r => r.kind === 'blank' && r.why === 'it has figures but no name').length, 0);
  if (nameless) notes.push(`Left out ${nameless} line${nameless > 1 ? 's' : ''} with figures but no name (often a check or a rate worked out under a table).`);
  void emptyAsked;
  return { blocks, report, tables, notes, questions };
}

// ── comparing plan and actual ──

export interface Comparison {
  measure: string;
  /** months where both an actual and a plan figure exist */
  periods: string[];
  lines: { key: string; plan: number; actual: number }[];
  byPeriod: { period: string; plan: number; actual: number }[];
}

/**
 * Plan against actual for each figure that adds up (not rates), over the
 * periods that have actuals only, so a half-filled year is compared fairly.
 */
export function comparePlanActual(t: TidyTable): Comparison[] {
  const si = t.headers.indexOf('Scenario'), pi = t.headers.indexOf('Period');
  if (si < 0 || !t.scenarios.includes('Plan') || !t.scenarios.includes('Actual')) return [];
  const firstMeasure = t.kinds.findIndex((k, i) => i > si && (k === 'number' || k === 'rate'));
  const keyCols = t.headers.map((_, i) => i).filter(i => i < firstMeasure && i !== si && i !== pi && t.headers[i] !== 'Month');
  const out: Comparison[] = [];
  for (let mi = firstMeasure; mi < t.headers.length; mi++) {
    if (t.kinds[mi] !== 'number') continue;
    const actualPeriods = new Set<string>();
    for (const row of t.rows) if (row[si] === 'Actual' && row[mi] !== null) actualPeriods.add(pi >= 0 ? String(row[pi]) : '');
    const planPeriods = new Set<string>();
    for (const row of t.rows) if (row[si] === 'Plan' && row[mi] !== null) planPeriods.add(pi >= 0 ? String(row[pi]) : '');
    const periods = [...actualPeriods].filter(p => planPeriods.has(p));
    if (!periods.length) continue;
    const lines = new Map<string, { key: string; plan: number; actual: number }>();
    const byPeriod = new Map<string, { period: string; plan: number; actual: number }>();
    for (const row of t.rows) {
      const p = pi >= 0 ? String(row[pi]) : '';
      if (!periods.includes(p)) continue;
      const v = row[mi];
      if (typeof v !== 'number') continue;
      const key = keyCols.map(i => row[i]).filter(Boolean).join(' · ') || 'All';
      const l = lines.get(key) ?? lines.set(key, { key, plan: 0, actual: 0 }).get(key)!;
      const bp = byPeriod.get(p) ?? byPeriod.set(p, { period: p, plan: 0, actual: 0 }).get(p)!;
      if (row[si] === 'Plan') { l.plan += v; bp.plan += v; } else if (row[si] === 'Actual') { l.actual += v; bp.actual += v; }
    }
    out.push({ measure: t.headers[mi], periods, lines: [...lines.values()].filter(l => l.plan || l.actual), byPeriod: [...byPeriod.values()] });
  }
  return out;
}
