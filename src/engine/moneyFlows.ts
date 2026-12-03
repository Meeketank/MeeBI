// Money stories: reads a table the way a treasury, lending or finance analyst would before building
// anything. Each figure gets a part in the story of money: a limit (sanctioned, approved), a balance
// (outstanding, closing, opening), money coming in (drawals, receipts, collections), money going out
// (repayments, payments, redemptions), an adjustment (exchange gain or loss, revaluation), a cost
// (interest) or a rate (ROI, coupon, weighted average rate). Columns that repeat one figure for each
// period (Q1_Drawals … Q4_Drawals, Base and Current, a row of month headings) are read as one figure
// over time. From that it plans pages a finance team reads: position and exposure, money in and out
// with a bridge from opening to closing, rates and cost, the schedule over time and a comparison
// across sheets that share a dimension, and it writes the findings in plain words.
// Nothing here knows any file's headings: every rule reads words a finance sheet uses, or the values.

import type { Workbook, Visual, FieldRef, VisualFilter } from './types';
import type { Model } from './model';
import { profileTable, type ColumnProfile, type TableProfile } from './understand';
import { runQuery } from './query';
import { BLANK_KEY } from './model';

export type FlowRole = 'limit' | 'balance' | 'drawn' | 'undrawn' | 'inflow' | 'outflow' | 'adjust' | 'cost' | 'rate' | 'amount';

export interface PeriodInfo { label: string; order: number; kind: 'opening' | 'closing' | 'ytd' | 'quarter' | 'half' | 'month' | 'year' | 'date' }
export interface FlowColumn { col: ColumnProfile; role: FlowRole; stem: string; stemKey: string; period?: PeriodInfo; ccy: 'reporting' | 'foreign' | 'original' | 'none' }
export interface PeriodGroup { stem: string; stemKey: string; role: FlowRole; cols: FlowColumn[] }

export interface FlowRead {
  tableId: string;
  tableName: string;
  /** what the page calls the table (its sheet's name) */
  label: string;
  profile: TableProfile;
  columns: FlowColumn[];
  closing?: FlowColumn; opening?: FlowColumn; limit?: FlowColumn; drawn?: FlowColumn; undrawn?: FlowColumn;
  inflow?: FlowColumn; outflow?: FlowColumn; adjust?: FlowColumn; cost?: FlowColumn; rate?: FlowColumn;
  /** the same figure for each period, in period order (two or more periods) */
  groups: PeriodGroup[];
  /** a long run of month or date headings with no figure name (a repayment or cash-flow schedule) */
  schedule?: PeriodGroup;
  /** the counterparty: lender, bank, customer, vendor (who the money is with) */
  who?: ColumnProfile;
  /** the other ways to split the money, best first */
  whats: ColumnProfile[];
  flags: ColumnProfile[];
  maturity?: ColumnProfile;
  currency?: ColumnProfile;
  /** enough of a money story for pages of their own */
  story: boolean;
}

// ── reading the headings ────────────────────────────────────────────────────

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const MONTH_RE = '(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';
const TOKEN = `(q[1-4](?:[\\s'_-]*(?:fy)?[\\s'_-]*\\d{2,4})?|h[12](?:[\\s'_-]*\\d{2,4})?|fy[\\s'_-]*\\d{2,4}(?:[\\s/_-]*\\d{2,4})?|${MONTH_RE}\\.?(?:[\\s'_-]*\\d{2,4})?|(?:19|20)\\d{2}|base|opening|open|beginning|start|prior|previous|prev|last\\s*year|ly|py|current|closing|close|end|cy|ytd|mtd|qtd)`;
const PREFIX = new RegExp(`^${TOKEN}(?:[\\s_:-]+)(.+)$`, 'i');
const SUFFIX = new RegExp(`^(.+?)(?:[\\s_:-]+(?:in|for|of|at|as\\s+of|during))?[\\s_:-]+${TOKEN}$`, 'i');
const WHOLE = new RegExp(`^${TOKEN}$`, 'i');

/** A period word or heading: Q1, H2, FY24, Apr-25, 2024, Base, Current, YTD (null for anything else). */
export function periodOf(tok: string): PeriodInfo | null {
  const t = tok.trim().toLowerCase().replace(/\s+/g, ' ');
  let m: RegExpExecArray | null;
  const year = (s?: string) => { if (!s) return 0; const n = +s.replace(/\D/g, '').slice(0, 4); return n < 100 ? 2000 + n : n; };
  if (/^(base|opening|open|beginning|start|prior|previous|prev|last ?year|ly|py)$/.test(t)) return { label: tok.trim(), order: -1e9, kind: 'opening' };
  if (/^(current|closing|close|end|cy)$/.test(t)) return { label: tok.trim(), order: 1e9, kind: 'closing' };
  if (/^(ytd|mtd|qtd)$/.test(t)) return { label: tok.trim().toUpperCase(), order: 1e9 + 1, kind: 'ytd' };
  if ((m = /^q([1-4])(?:[\s'_-]*(?:fy)?[\s'_-]*(\d{2,4}))?$/.exec(t))) return { label: tok.trim(), order: year(m[2]) * 10 + +m[1] * 2, kind: 'quarter' };
  if ((m = /^h([12])(?:[\s'_-]*(\d{2,4}))?$/.exec(t))) return { label: tok.trim(), order: year(m[2]) * 10 + +m[1] * 4 - 1, kind: 'half' };
  if ((m = /^fy[\s'_-]*(\d{2,4})/.exec(t))) return { label: tok.trim(), order: year(m[1]) * 10, kind: 'year' };
  if ((m = new RegExp(`^(${MONTH_RE})\\.?(?:[\\s'_-]*(\\d{2,4}))?$`, 'i').exec(t))) {
    const mi = MONTHS.indexOf(m[1].slice(0, 3).toLowerCase());
    return { label: tok.trim(), order: year(m[2]) * 100 + mi, kind: m[2] ? 'date' : 'month' };
  }
  if ((m = /^((?:19|20)\d{2})$/.exec(t))) return { label: tok.trim(), order: +m[1] * 100, kind: 'year' };
  // a whole heading that is a date (2024-01, 01/2024, 2024-01-31)
  if ((m = /^((?:19|20)\d{2})[-/.](\d{1,2})(?:[-/.]\d{1,2})?$/.exec(t))) return { label: tok.trim(), order: +m[1] * 100 + +m[2] - 1, kind: 'date' };
  if ((m = /^(\d{1,2})[-/.]((?:19|20)\d{2})$/.exec(t))) return { label: tok.trim(), order: +m[2] * 100 + +m[1] - 1, kind: 'date' };
  return null;
}

/** A heading split into the figure it names and its period: "Q1_Drawals" → Drawals, Q1; "Drawals in Current" → Drawals, Current. */
export function splitPeriod(name: string): { stem: string; period?: PeriodInfo } {
  const n = name.trim();
  if (WHOLE.test(n)) { const p = periodOf(n); if (p) return { stem: '', period: p }; }
  let m = SUFFIX.exec(n);
  if (m) { const p = periodOf(m[2]); if (p && !/^(open|start|end|close)$/i.test(m[2].trim()) && m[1].trim().length >= 2) return { stem: m[1].trim(), period: p }; }
  m = PREFIX.exec(n);
  if (m) { const p = periodOf(m[1]); if (p && m[2].trim().length >= 2) return { stem: m[2].trim(), period: p }; }
  return { stem: n };
}

const stemKeyOf = (stem: string) => stem.toLowerCase().replace(/[^a-z0-9%]+/g, ' ').trim().split(' ').map(w => (w.length > 3 && w.endsWith('s') && !w.endsWith('ss') ? w.slice(0, -1) : w)).join(' ');

const ROLE_TESTS: [FlowRole, RegExp][] = [
  ['rate', /\b(roi|wair|wacc|irr|ytm|yield|coupon\s*rate|spread|rate|interest\s*rate|apr|apy|%|percent|pct)\b|\broi[\s_]/i],
  ['adjust', /exch|forex|\bfx\b|revaluation|\breval\b|\bmtm\b|mark\s*to\s*market|translation|gain\s*\/?\s*loss|adjustment/i],
  ['undrawn', /\bun[\s-]*(?:disburs|drawn|utili[sz]|used|availed)|undrawn|headroom|unavailed|available\s*(?:limit|balance|line)/i],
  ['limit', /sanction|\blimits?\b|approved|commitment|ceiling|credit\s*line|facility\s*amount/i],
  ['cost', /interest|coupon|\bwai\b|finance\s*cost|borrowing\s*cost|charges|commission/i],
  ['inflow', /drawals?\b|drawdowns?|draw\s*downs?|disbursements?\b|receipts?|inflows?|collections?|deposits?|proceeds|raised|cash\s*in|money\s*in|\bcredits?\b|\bincome\b|revenue|sales|fresh\s*(?:loan|borrowing)/i],
  ['outflow', /repay|redemption|redeemed|payments?\b|\bpaid\b|outflows?|withdrawals?|\bdebits?\b|expenses?|\bcosts?\b|spend|prepay|settle|cash\s*out|money\s*out|\bemi\b|instal+ments?/i],
  ['drawn', /disbursed|\bdrawn\b|utili[sz]ed|availed/i],
  ['balance', /\bcash\b(?!\s*(?:in|out|flows?)\b)|\bbank\s*balance|liquidity|outstanding|\bo\s*\/\s*s\b|\bo\s*s\b|balance|closing|opening|exposure|principal|position|\baum\b|holding|inventory|stock|book\s*value|carrying|net\s*debt|\bdebt\b|\bloans?\b|borrowings?/i],
];

function roleOf(stem: string, p: ColumnProfile): FlowRole {
  if (p.kind === 'percent') return 'rate';
  for (const [role, re] of ROLE_TESTS) if (re.test(stem)) return role;
  if (p.kind === 'rate') return 'rate';
  return 'amount';
}

function ccyOf(name: string): FlowColumn['ccy'] {
  const n = ` ${name.toLowerCase().replace(/[^a-z₹$€£¥]+/g, ' ')} `;
  if (/ (oc|fc|fcy|original|orig|txn ccy|transaction currency) /.test(n)) return 'original';
  if (/ (rs|inr|lcy|lc|reporting|base ccy|functional) |₹/.test(n)) return 'reporting';
  if (/ (usd|eur|gbp|jpy|chf|aud|sgd|aed) |\$|€|£|¥/.test(n)) return 'foreign';
  return 'none';
}

const WHO = /lender|bank|institution|counterpart|customer|client|vendor|supplier|party|investor|borrower|debtor|creditor|payee|payer|account\s*name|company|entity|subsidiar|branch|issuer|holder|name/i;
const MATURITY = /maturity|matures|expiry|expires|\bdue\b|repayment\s*date|end\s*date|tenor\s*end|redemption\s*date/i;
const CURRENCY = /currency|\bccy\b|\bcur\b/i;

/** Reads one table's money story (null when it has no figures). */
export function readFlows(wb: Workbook, model: Model, tableId: string): FlowRead | null {
  const t = wb.tables.find(x => x.id === tableId);
  if (!t) return null;
  const profile = profileTable(model, t);
  if (!profile || !profile.rows) return null;
  const label = wb.sheets.find(s => s.id === t.sheetId)?.name ?? t.name;
  const columns: FlowColumn[] = [];
  for (const c of profile.columns) {
    if (c.role !== 'measure' || c.type !== 'number' || c.binary || c.geo) continue;
    const { stem, period } = splitPeriod(c.name);
    // a heading that is only a period (Q1, Base, Apr-25) is the figure the sheet is named after (Cash, Loans)
    const role = stem ? roleOf(stem, c) : roleOf(label, c);
    columns.push({ col: c, role, stem: stem || label, stemKey: stemKeyOf(stem), period, ccy: ccyOf(stem || c.name) });
  }
  if (!columns.length) return null;

  // the same figure over periods
  const byStem = new Map<string, FlowColumn[]>();
  for (const f of columns) if (f.period && f.period.kind !== 'ytd') byStem.set(f.stemKey, [...(byStem.get(f.stemKey) ?? []), f]);
  const groups: PeriodGroup[] = [];
  let schedule: PeriodGroup | undefined;
  for (const [k, cols] of byStem) {
    const uniq = new Map<number, FlowColumn>();
    for (const c of cols) if (!uniq.has(c.period!.order)) uniq.set(c.period!.order, c);
    if (uniq.size < 2) continue;
    const sorted = [...uniq.values()].sort((a, b) => a.period!.order - b.period!.order);
    const g: PeriodGroup = { stem: sorted[0].stem, stemKey: k, role: sorted[0].role, cols: sorted };
    // a long row of months or dates with no figure name is a schedule (repayments, cash flows by date)
    const dated = sorted.filter(c => c.period!.kind === 'date' || c.period!.kind === 'month' || c.period!.kind === 'year').length;
    if (!k && sorted.length >= 6 && dated >= sorted.length * 0.8) { if (!schedule || sorted.length > schedule.cols.length) schedule = g; continue; }
    groups.push(k ? g : { ...g, stem: label });
  }

  // a currency column with more than one value: original-currency figures cannot be added up across rows
  const currency = profile.columns.find(c => CURRENCY.test(c.name) && (c.role === 'category' || c.role === 'flag'));
  const mixed = !!currency && currency.distinct > 1;
  const ccyRank = (f: FlowColumn) => ({ reporting: 3, none: 2, foreign: 1, original: mixed ? -5 : 0 }[f.ccy]);
  const pick = (role: FlowRole, want: 'now' | 'opening' = 'now'): FlowColumn | undefined => {
    const cands = columns.filter(f => f.role === role && f.col.fillRate >= 0.3);
    const periodRank = (f: FlowColumn) => {
      const k = f.period?.kind;
      if (want === 'opening') return k === 'opening' ? 4 : -9;
      return !k ? 3 : k === 'closing' ? (role === 'balance' ? 4 : 3) : k === 'ytd' ? 1 : k === 'opening' ? (role === 'balance' ? -9 : -1) : 0;
    };
    const ytdPenalty = (f: FlowColumn) => (/\bytd\b|for\s+ytd/i.test(f.col.name) && f.period?.kind !== 'ytd' ? -2 : 0);
    return cands.sort((a, b) => (ccyRank(b) + periodRank(b) + ytdPenalty(b)) - (ccyRank(a) + periodRank(a) + ytdPenalty(a)) || Math.abs(b.col.sum ?? 0) - Math.abs(a.col.sum ?? 0))[0];
  };
  const closing = pick('balance');
  // the opening balance pairs with the closing one: the same figure (stem and currency) at the opening period
  const opening = closing ? columns.find(f => f.role === 'balance' && f.period?.kind === 'opening' && f.stemKey === closing.stemKey && !/\bytd\b/i.test(f.col.name)) ?? pick('balance', 'opening') : undefined;
  const limit = pick('limit');
  const drawn = pick('drawn');
  const undrawn = pick('undrawn');
  const inflow = pick('inflow');
  const outflow = pick('outflow');
  const adjust = pick('adjust');
  const cost = pick('cost');
  const rate = columns.filter(f => f.role === 'rate').sort((a, b) => (b.period?.kind === 'closing' ? 2 : !b.period ? 1 : 0) - (a.period?.kind === 'closing' ? 2 : !a.period ? 1 : 0))[0];

  // who the money is with, and the other splits
  const splits = [...profile.categories, ...profile.entities, ...profile.flags].filter(c => c.distinct >= 2 && c.fillRate >= 0.5 && c !== currency);
  const who = splits.filter(c => WHO.test(c.name) && c.distinct >= 3 && c.distinct <= Math.max(60, profile.rows * 0.9) && !/type|category|group|class/i.test(c.name)).sort((a, b) => b.distinct - a.distinct)[0];
  const whats = profile.categories.filter(c => c !== who && c !== currency && c.distinct >= 2 && c.distinct <= 15 && c.topShare < 0.97 && !/^column\d+$/i.test(c.name.trim())).sort((a, b) => b.useful - a.useful);
  const flags = profile.flags.filter(c => c !== currency && c.topShare < 0.95);
  const maturity = profile.dates.find(d => MATURITY.test(d.name) || d.dateMeaning === 'due');

  const story = !!(closing || (inflow && outflow) || (limit && (drawn || closing)) || schedule || groups.some(g => g.role !== 'amount' && g.role !== 'rate' && g.cols.length >= 3));
  return { tableId, tableName: t.name, label, profile, columns, closing, opening, limit, drawn, undrawn, inflow, outflow, adjust, cost, rate, groups, schedule, who, whats, flags, maturity, currency: mixed ? currency : undefined, story };
}

// ── pages ───────────────────────────────────────────────────────────────────

export interface FlowMeasure { key: string; name: string; formula: string; format?: string }
export interface FlowPlan { id: string; title: string; summary: string; why: string; answers: string[]; score: number; visuals: Visual[]; measures: FlowMeasure[] }

const NEW = '@new:';
const qt = (t: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(t) ? t : `'${t.replace(/'/g, "''")}'`);
const cref = (table: string, col: string) => `${qt(table)}[${col.trim()}]`;
let seq = 0;
const vid = () => `mf${Date.now().toString(36)}${(seq++).toString(36)}`;
const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);

/** Readable names for the parts of the story, in the sheet's own words where it has them. */
function nameOf(f: FlowColumn | undefined, fallback: string): string {
  if (!f) return fallback;
  let s = (f.stem || f.col.name).replace(/[_]+/g, ' ');
  // the currency a figure is in is not part of its name (O/s - Rs. is the outstanding)
  s = s.replace(/(?:^|[\s(-])+(?:oc|fc|fcy|lcy|rs\.?|inr|usd|eur|gbp|jpy|₹)(?=$|[\s)])\)?/gi, ' ');
  s = s.replace(/\bo\s*\/\s*s\b/gi, 'Outstanding').replace(/\bwair\b/gi, 'Interest rate').replace(/\bwai\b/gi, 'Interest').replace(/\broi\b/gi, 'Rate of interest');
  s = s.replace(/[\s\-:/]+$/g, '').replace(/^[\s\-:/]+/g, '').replace(/\s+/g, ' ').trim();
  if (!s) return fallback;
  return s.length <= 28 ? cap(s) : fallback;
}

/** Plans the money pages of one table (none when it tells no money story). */
export function flowPlans(wb: Workbook, model: Model, tableId: string, opts: { suffix?: boolean } = {}): FlowPlan[] {
  const r = readFlows(wb, model, tableId);
  if (!r || !r.story) return [];
  const T = r.tableName, tid = r.tableId;
  // the same measure name in two tables would be one measure: name them by their sheet when the workbook has others
  const many = opts.suffix ?? wb.tables.filter(t => readFlowsCached(wb, model, t.id)?.story).length > 1;
  const nm = (s: string) => (many ? `${s} (${r.label})` : s);
  const measures = new Map<string, FlowMeasure>();
  const ref = (key: string, name: string, formula: string, format?: string): FieldRef => {
    const k = `flow:${tid}:${key}`;
    if (!measures.has(k)) measures.set(k, { key: k, name: nm(name), formula, format });
    return { measure: NEW + k };
  };
  const fmtOf = (f?: FlowColumn) => model.dataset(tid)?.formats[f?.col.index ?? -1] ?? '#,##0';
  const sum = (f: FlowColumn, name: string) => ref(`sum:${f.col.name}`, name, `SUM(${cref(T, f.col.name)})`, fmtOf(f));
  const col = (f: FlowColumn, label?: string, agg: 'sum' | 'avg' | 'min' | 'max' = 'sum'): FieldRef => ({ table: tid, column: f.col.name, agg, label: label ?? f.col.name.trim() });
  const dim = (c: ColumnProfile): FieldRef => ({ table: tid, column: c.name });
  const mk = (v: Omit<Visual, 'id' | 'filters' | 'format' | 'layout'> & { format?: Visual['format'] }): Visual => ({ id: vid(), filters: [], layout: { x: 0, y: 0, w: 6, h: 8 }, ...v, format: { showLegend: true, ...(v.format ?? {}) } });
  const card = (title: string, f: FieldRef) => mk({ type: 'card', title, category: [], values: [f] });

  const balName = nameOf(r.closing, 'Balance');
  const closing = r.closing && sum(r.closing, r.closing.period?.kind === 'closing' ? `Closing ${balName.toLowerCase()}` : balName);
  const opening = r.opening && sum(r.opening, `Opening ${nameOf(r.opening, 'balance').toLowerCase()}`);
  const limit = r.limit && sum(r.limit, nameOf(r.limit, 'Limit'));
  const drawnF = r.closing ?? r.drawn;
  const drawn = drawnF && (drawnF === r.closing ? closing : sum(drawnF, nameOf(drawnF, 'Drawn')));
  const util = limit && drawn ? ref('util', 'Limit used %', `DIVIDE([${nm(drawnF === r.closing ? (r.closing!.period?.kind === 'closing' ? `Closing ${balName.toLowerCase()}` : balName) : nameOf(drawnF, 'Drawn'))}], [${nm(nameOf(r.limit, 'Limit'))}])`, '0.0%') : undefined;
  const undrawn = r.undrawn ? sum(r.undrawn, nameOf(r.undrawn, 'Undrawn')) : undefined;
  const inName = nameOf(r.inflow, 'Money in'), outName = nameOf(r.outflow, 'Money out');
  const inflow = r.inflow && sum(r.inflow, inName);
  const outflow = r.outflow && sum(r.outflow, outName);
  const outNeg = r.outflow && ref(`neg:${r.outflow.col.name}`, `${outName} (out)`, `-SUM(${cref(T, r.outflow.col.name)})`, fmtOf(r.outflow));
  const net = r.inflow && r.outflow ? ref('net', 'Net flow', `SUM(${cref(T, r.inflow.col.name)}) - SUM(${cref(T, r.outflow.col.name)})`, fmtOf(r.inflow)) : undefined;
  const adjust = r.adjust && sum(r.adjust, nameOf(r.adjust, 'Adjustment'));
  const cost = r.cost && sum(r.cost, nameOf(r.cost, 'Interest'));
  const rateFmt = (r.rate?.col.max ?? 2) <= 1.0001 ? '0.00%' : '#,##0.00';
  const weight = r.closing ?? r.drawn ?? r.limit;
  const wrate = r.rate && weight ? ref('wrate', 'Weighted average rate', `DIVIDE(SUMX(${qt(T)}, ${cref(T, r.rate.col.name)} * ${cref(T, weight.col.name)}), SUM(${cref(T, weight.col.name)}))`, rateFmt) : r.rate ? col(r.rate, 'Average rate', 'avg') : undefined;
  const parties = r.who ? ref('who', `Number of ${r.who.name.trim().toLowerCase()}`, `DISTINCTCOUNT(${cref(T, r.who.name)})`, '#,##0') : undefined;
  const maturing = r.maturity && closing ? ref('due12', 'Maturing in 12 months', `CALCULATE(SUM(${cref(T, r.closing!.col.name)}), ${cref(T, r.maturity.name)} >= TODAY(), ${cref(T, r.maturity.name)} < TODAY() + 365)`, fmtOf(r.closing)) : undefined;
  const head = closing ?? drawn ?? inflow ?? outflow;
  const headLabel = closing ? (r.closing!.period?.kind === 'closing' ? `Closing ${balName.toLowerCase()}` : balName) : drawn ? nameOf(drawnF, 'Drawn') : inName;
  const whats = r.whats.slice(0, 4);
  const plans: FlowPlan[] = [];

  // ── 1. Position & exposure ──
  if (head) {
    const vis: Visual[] = [];
    vis.push(card(headLabel, head));
    if (limit) vis.push(card(nameOf(r.limit, 'Limit'), limit));
    if (util) vis.push(card('Limit used', util));
    if (undrawn) vis.push(card(nameOf(r.undrawn, 'Undrawn'), undrawn));
    if (wrate) vis.push(card(r.rate && weight ? 'Weighted average rate' : 'Average rate', wrate));
    if (parties) vis.push(card(`${cap(r.who!.name.trim())} count`, parties));
    if (maturing) vis.push(card('Maturing in 12 months', maturing));
    if (r.who) vis.push(mk({ type: r.who.distinct >= 6 ? 'pareto' : 'bar', title: `${headLabel} by ${r.who.name.trim()} (concentration)`, category: [dim(r.who)], values: [head], sort: { by: 'value', dir: 'desc' }, topN: 15, format: { showLabels: true } }));
    if (whats[0]) vis.push(mk({ type: 'treemap', title: `${headLabel} by ${whats[0].name.trim()}`, category: [dim(whats[0])], values: [head] }));
    const small = [...r.flags, ...whats.slice(1)].find(c => c.distinct <= 6);
    if (small) vis.push(mk({ type: 'donut', title: `${headLabel} by ${small.name.trim()}`, category: [dim(small)], values: [head], format: { showLabels: true } }));
    if (limit && drawn && (whats[0] || r.who)) {
      const by = whats.find(c => c.distinct <= 10) ?? whats[0] ?? r.who!;
      vis.push(mk({ type: 'bar', title: `${nameOf(r.limit, 'Limit')} vs ${headLabel.toLowerCase()} by ${by.name.trim()}`, category: [dim(by)], values: [limit, drawn], sort: { by: 'value', dir: 'desc' }, topN: 12 }));
    }
    if (r.maturity && head) vis.push(mk({ type: 'column', title: `${headLabel} by ${r.maturity.name.trim()} year (maturity profile)`, category: [{ table: tid, column: r.maturity.name, dateLevel: 'year' }], values: [head], sort: { by: 'category', dir: 'asc' }, format: { showLabels: true } }));
    const balGroup = r.groups.find(g => g.role === 'balance' && g.cols.length >= 3 && (!r.closing || g.cols.some(c => c.ccy === r.closing!.ccy))) ?? r.groups.find(g => g.role === 'balance' && g.cols.length >= 3);
    if (balGroup) vis.push(mk({ type: 'line', title: `${nameOf(balGroup.cols[0], 'Balance')} by period`, category: [], values: balGroup.cols.map(c => col(c, c.period!.label)), format: { valuesAxis: true, showLabels: true, showLegend: false } }));
    if (whats[1] && whats[0]) vis.push(mk({ type: 'stackedBar', title: `${whats[0].name.trim()} split by ${whats[1].name.trim()}`, category: [dim(whats[0])], series: dim(whats[1]), values: [head] }));
    if (r.who) {
      const cols = [head, limit, util, wrate, inflow, outflow].filter((x): x is FieldRef => !!x).slice(0, 6);
      vis.push(mk({ type: 'table', title: `${cap(r.who.name.trim())} scorecard`, category: [dim(r.who)], values: cols, sort: { by: 'value', dir: 'desc' }, topN: 20, format: { colorScale: true } }));
    }
    vis.push(mk({ type: 'narrative', title: 'What the numbers say', category: [], values: [head], format: { narrativeTable: tid } }));
    plans.push({
      id: `flow:position:${tid}`, title: `${r.label}: position & exposure`, score: 130,
      summary: `Where the ${headLabel.toLowerCase()} sits: by ${[r.who?.name.trim(), whats[0]?.name.trim()].filter(Boolean).join(' and ') || 'group'}${limit ? ', against its limit' : ''}${r.maturity ? ', and when it matures' : ''}.`,
      why: `${r.label} holds balances${limit ? ' and limits' : ''}${r.rate ? ' and rates' : ''}, so it is read as an exposure: concentration, use of limits${r.rate ? ', weighted cost' : ''}${r.maturity ? ' and the maturity profile' : ''}.`,
      answers: [`How much is ${headLabel.toLowerCase()}?`, r.who ? `Which ${r.who.name.trim()} hold the most, and how concentrated is it?` : '', limit ? 'How much of the limit is used?' : '', r.maturity ? 'When does it fall due?' : ''].filter(Boolean),
      visuals: vis, measures: [],
    });
  }

  // ── 2. Money in & out ──
  if ((inflow && outflow) || (opening && closing && (inflow || outflow))) {
    const vis: Visual[] = [];
    if (opening) vis.push(card(`Opening ${nameOf(r.opening, 'balance').toLowerCase()}`, opening));
    if (inflow) vis.push(card(inName, inflow));
    if (outflow) vis.push(card(outName, outflow));
    if (net) vis.push(card('Net flow', net));
    if (adjust) vis.push(card(nameOf(r.adjust, 'Adjustment'), adjust));
    if (closing && opening) vis.push(card(headLabel, closing));
    // the bridge: opening, plus what came in, less what went out, plus adjustments, to the closing figure
    const steps: FieldRef[] = [];
    if (opening) steps.push({ ...opening, label: 'Opening' });
    if (inflow) steps.push({ ...inflow, label: `+ ${inName}` });
    if (outNeg) steps.push({ ...outNeg, label: `- ${outName}` });
    if (adjust) steps.push({ ...adjust, label: nameOf(r.adjust, 'Adjustment') });
    if (steps.length >= 2) vis.push(mk({ type: 'waterfall', title: opening ? `Bridge: opening to closing ${balName.toLowerCase()}` : `${inName} less ${outName.toLowerCase()}`, category: [], values: steps, format: { valuesAxis: true, showLabels: true, showLegend: false } }));
    // in and out for each period: Q1 … Q4 drawals against repayments
    const gi = r.groups.find(g => g.role === 'inflow'), go = r.groups.find(g => g.role === 'outflow');
    if (gi && go) {
      const both = gi.cols.filter(c => go.cols.some(o => o.period!.order === c.period!.order));
      if (both.length >= 2) {
        const vals: FieldRef[] = [];
        for (const c of both) { vals.push(col(c, `${inName} ${c.period!.label}`)); vals.push(col(go.cols.find(o => o.period!.order === c.period!.order)!, `${outName} ${c.period!.label}`)); }
        vis.push(mk({ type: 'column', title: `${inName} vs ${outName.toLowerCase()} by period`, category: [], values: vals, format: { valuesAxis: true, valueGrid: { periods: both.map(c => c.period!.label), series: [inName, outName] } } }));
      }
    }
    const by = r.who ?? whats[0];
    if (by && inflow && outflow) vis.push(mk({ type: 'bar', title: `${inName} and ${outName.toLowerCase()} by ${by.name.trim()}`, category: [dim(by)], values: [inflow, outflow], sort: { by: 'value', dir: 'desc' }, topN: 12 }));
    if (net && whats[0]) vis.push(mk({ type: 'waterfall', title: `Net flow by ${whats[0].name.trim()}`, category: [dim(whats[0])], values: [net], format: { showLabels: true } }));
    const ga = r.groups.find(g => g.role === 'adjust' && g.cols.length >= 2);
    if (ga) vis.push(mk({ type: 'column', title: `${nameOf(ga.cols[0], 'Adjustment')} by period`, category: [], values: ga.cols.map(c => col(c, c.period!.label)), format: { valuesAxis: true, showLabels: true, showLegend: false } }));
    if (r.who && (inflow || outflow)) vis.push(mk({ type: 'table', title: `Money in and out by ${r.who.name.trim()}`, category: [dim(r.who)], values: [inflow, outflow, net, closing].filter((x): x is FieldRef => !!x), sort: { by: 'value', dir: 'desc' }, topN: 20, format: { colorScale: true } }));
    vis.push(mk({ type: 'narrative', title: 'What moved the money', category: [], values: [inflow ?? outflow!], format: { narrativeTable: tid } }));
    plans.push({
      id: `flow:moves:${tid}`, title: `${r.label}: money in & out`, score: 125,
      summary: `${[inName, outName].join(' against ')}${opening ? `, bridged from the opening to the closing ${balName.toLowerCase()}` : ''}, by period and by ${by?.name.trim() ?? 'group'}.`,
      why: `${r.label} has money coming in (${r.inflow?.col.name.trim() ?? '-'}) and going out (${r.outflow?.col.name.trim() ?? '-'}), so the page shows the net flow and what explains the change in balance.`,
      answers: ['How much came in and went out?', opening ? 'What explains the change from opening to closing?' : 'What is the net flow?', by ? `Which ${by.name.trim()} drove it?` : ''].filter(Boolean),
      visuals: vis, measures: [],
    });
  }

  // ── 3. Rates & cost ──
  if ((r.rate || cost) && (head || cost)) {
    const vis: Visual[] = [];
    if (wrate) vis.push(card(r.rate && weight ? 'Weighted average rate' : 'Average rate', wrate));
    if (cost) vis.push(card(nameOf(r.cost, 'Interest'), cost));
    if (r.rate) {
      vis.push(card('Highest rate', col(r.rate, 'Highest rate', 'max')));
      vis.push(card('Lowest rate', col(r.rate, 'Lowest rate', 'min')));
    }
    for (const c of [r.who, ...whats.slice(0, 2)].filter((x): x is ColumnProfile => !!x).slice(0, 3)) {
      if (wrate) vis.push(mk({ type: 'bar', title: `${r.rate && weight ? 'Weighted rate' : 'Average rate'} by ${c.name.trim()}`, category: [dim(c)], values: [wrate], sort: { by: 'value', dir: 'desc' }, topN: 12, format: { showLabels: true } }));
    }
    if (cost && (r.who ?? whats[0])) vis.push(mk({ type: 'treemap', title: `${nameOf(r.cost, 'Interest')} by ${(r.who ?? whats[0]).name.trim()}`, category: [dim(r.who ?? whats[0])], values: [cost] }));
    if (r.who && r.rate && head) vis.push(mk({ type: 'scatter', title: `${headLabel} against rate, by ${r.who.name.trim()}`, category: [dim(r.who)], values: [head], secondary: [wrate ?? col(r.rate, 'Rate', 'avg')] }));
    const fl = r.flags.find(f => /float|fix|reset|secur|hedg|type/i.test(f.name)) ?? r.flags[0];
    if (fl && head && whats[0] && fl !== whats[0]) vis.push(mk({ type: 'percentColumn', title: `${fl.name.trim()} mix within each ${whats[0].name.trim()}`, category: [dim(whats[0])], series: dim(fl), values: [head] }));
    const rg = r.groups.find(g => g.role === 'rate' && g.cols.length >= 3);
    if (rg) vis.push(mk({ type: 'line', title: `${nameOf(rg.cols[0], 'Rate')} by period`, category: [], values: rg.cols.map(c => col(c, c.period!.label, 'avg')), format: { valuesAxis: true, showLabels: true, showLegend: false } }));
    const cg = r.groups.find(g => g.role === 'cost' && g.cols.length >= 2);
    if (cg) vis.push(mk({ type: 'column', title: `${nameOf(cg.cols[0], 'Interest')} by period`, category: [], values: cg.cols.map(c => col(c, c.period!.label)), format: { valuesAxis: true, showLabels: true, showLegend: false } }));
    vis.push(mk({ type: 'narrative', title: 'Cost of the money', category: [], values: [wrate ?? cost!], format: { narrativeTable: tid } }));
    if (vis.filter(v => v.type !== 'card' && v.type !== 'narrative').length >= 2) plans.push({
      id: `flow:cost:${tid}`, title: `${r.label}: rates & cost`, score: 118,
      summary: `The ${r.rate && weight ? 'balance-weighted ' : ''}rate and ${cost ? 'the interest cost ' : ''}by ${[r.who?.name.trim(), whats[0]?.name.trim()].filter(Boolean).join(' and ') || 'group'}, and where the money costs most.`,
      why: r.rate && weight ? `${r.rate.col.name.trim()} is a rate: it is averaged weighted by ${weight.col.name.trim()}, never added up.` : 'Rates are averaged, amounts of interest are added up.',
      answers: ['What does the money cost on average?', 'Which lenders or instruments cost the most?', fl ? `How much is ${fl.flagValue ?? fl.name.trim()}?` : ''].filter(Boolean),
      visuals: vis, measures: [],
    });
  }

  // ── 4. The schedule over time (a row of month or date headings) ──
  if (r.schedule) {
    const cols = r.schedule.cols.slice(0, 400);
    // the dates in groups: years when there are many, so the axis reads
    const years = new Map<number, FlowColumn[]>();
    for (const c of cols) { const y = Math.floor(c.period!.order / 100); years.set(y, [...(years.get(y) ?? []), c]); }
    const byYear = cols.length > 24 && years.size >= 2 && years.size <= 40 && cols.every(c => c.period!.kind === 'date' || c.period!.kind === 'year');
    const bucketRefs = byYear
      ? [...years.entries()].sort((a, b) => a[0] - b[0]).map(([y, cs]) => ref(`sched:${y}`, `Scheduled ${y}`, cs.map(c => `SUM(${cref(T, c.col.name)})`).join(' + '), fmtOf(cs[0])))
      : cols.map(c => col(c, c.period!.label));
    const total = ref('sched:total', `Total scheduled`, cols.map(c => `SUM(${cref(T, c.col.name)})`).join(' + '), fmtOf(cols[0]));
    const vis: Visual[] = [card('Total scheduled', total), card('Periods', ref('sched:n', 'Scheduled periods', String(cols.length), '#,##0'))];
    if (head) vis.push(card(headLabel, head));
    vis.push(mk({ type: 'column', title: `Schedule by ${byYear ? 'year' : 'period'}`, category: [], values: bucketRefs, format: { valuesAxis: true, showLabels: !byYear || years.size <= 15, showLegend: false } }));
    const by = r.who ?? whats[0];
    if (by) vis.push(mk({ type: 'bar', title: `Total scheduled by ${by.name.trim()}`, category: [dim(by)], values: [total], sort: { by: 'value', dir: 'desc' }, topN: 15, format: { showLabels: true } }));
    if (whats[0] && whats[0] !== by) vis.push(mk({ type: 'donut', title: `Total scheduled by ${whats[0].name.trim()}`, category: [dim(whats[0])], values: [total], format: { showLabels: true } }));
    if (r.maturity) vis.push(mk({ type: 'column', title: `Total scheduled by ${r.maturity.name.trim()} year`, category: [{ table: tid, column: r.maturity.name, dateLevel: 'year' }], values: [total], sort: { by: 'category', dir: 'asc' } }));
    vis.push(mk({ type: 'narrative', title: 'What the schedule says', category: [], values: [total], format: { narrativeTable: tid } }));
    plans.push({
      id: `flow:schedule:${tid}`, title: `${r.label}: schedule over time`, score: 120,
      summary: `${cols.length} periods of ${r.label} added up ${byYear ? 'by year' : 'period by period'}, and who they fall on.`,
      why: `${r.label} has a figure for each of ${cols.length} periods across its columns, so they are read as one schedule over time.`,
      answers: ['When is the money due?', 'Which year carries the most?', by ? `Which ${by.name.trim()} has the most scheduled?` : ''].filter(Boolean),
      visuals: vis, measures: [],
    });
  }

  const ms = [...measures.values()];
  return plans.map(p => {
    const used = new Set(p.visuals.flatMap(v => [...v.values, ...(v.secondary ?? [])]).map(f => f.measure).filter(Boolean));
    // a measure another one refers to ([Closing balance] inside Limit used %) comes along
    const need = ms.filter(m => used.has(NEW + m.key));
    for (let grew = true; grew;) {
      grew = false;
      const text = need.map(m => m.formula).join('\n');
      for (const m of ms) if (!need.includes(m) && text.includes(`[${m.name}]`)) { need.push(m); grew = true; }
    }
    return { ...p, measures: need };
  });
}

const flowCache = new WeakMap<object, Map<string, FlowRead | null>>();
function readFlowsCached(wb: Workbook, model: Model, tid: string): FlowRead | null {
  const ds = model.dataset(tid);
  if (!ds) return null;
  let m = flowCache.get(ds);
  if (!m) { m = new Map(); flowCache.set(ds, m); }
  if (!m.has(tid)) m.set(tid, readFlows(wb, model, tid));
  return m.get(tid)!;
}

// ── across sheets ───────────────────────────────────────────────────────────

/**
 * Sheets that describe the same things (the same lenders, facilities or customers) without a lookup between
 * them: a column of the same name whose values overlap. Each sheet's headline money is shown side by side by
 * that column (the other sheets' figures follow it through TREATAS, like a relationship would).
 */
export function crossTablePlan(wb: Workbook, model: Model, tableIds: string[]): FlowPlan | null {
  const reads = tableIds.map(id => readFlowsCached(wb, model, id)).filter((x): x is FlowRead => !!x && x.story);
  if (reads.length < 2) return null;
  // the headline figure of each sheet
  const headOf = (r: FlowRead): { col: string; name: string } | null => {
    if (r.schedule) return null;
    const f = r.closing ?? r.drawn ?? r.inflow ?? r.outflow ?? r.cost ?? r.limit;
    return f ? { col: f.col.name, name: nameOf(f, 'Amount') } : null;
  };
  // a column every sheet has (same heading), with overlapping values: the shared dimension
  const valuesOf = (tid: string, c: string) => { const ds = model.dataset(tid); const k = ds?.headers.findIndex(h => h.trim().toLowerCase() === c.trim().toLowerCase()) ?? -1; return k >= 0 ? new Set(ds!.cols[k].filter(v => v !== null && v !== '').map(v => String(v).trim().toLowerCase())) : new Set<string>(); };
  const base = reads[0];
  const cands = [base.who, ...base.whats].filter((c): c is ColumnProfile => !!c && c.distinct >= 3 && c.distinct <= 40);
  let shared: ColumnProfile | undefined;
  let members: FlowRead[] = [];
  for (const c of cands) {
    const mine = valuesOf(base.tableId, c.name);
    const others = reads.slice(1).filter(r => { const v = valuesOf(r.tableId, c.name); if (!v.size) return false; let hit = 0; for (const x of v) if (mine.has(x)) hit++; return hit >= v.size * 0.5; });
    if (others.length) { shared = c; members = [base, ...others]; break; }
  }
  const T0 = base.tableName;
  const measures: FlowMeasure[] = [];
  const vis: Visual[] = [];
  const mk = (v: Omit<Visual, 'id' | 'filters' | 'format' | 'layout'> & { format?: Visual['format'] }): Visual => ({ id: vid(), filters: [], layout: { x: 0, y: 0, w: 6, h: 8 }, ...v, format: { showLegend: true, ...(v.format ?? {}) } });
  const refs: FieldRef[] = [];
  const list = shared ? members : reads;
  for (const r of list) {
    let f: { formula: string; name: string; format?: string } | null = null;
    const h = headOf(r);
    const sumOf = h ? `SUM(${cref(r.tableName, h.col)})` : r.schedule ? r.schedule.cols.slice(0, 400).map(c => `SUM(${cref(r.tableName, c.col.name)})`).join(' + ') : '';
    if (!sumOf) continue;
    const label = h ? `${r.label}: ${h.name}` : `${r.label}: total scheduled`;
    if (shared && r !== base) f = { formula: `CALCULATE(${sumOf}, TREATAS(VALUES(${cref(T0, shared.name)}), ${cref(r.tableName, shared.name)}))`, name: `${label} by ${shared.name.trim()}` };
    else f = { formula: sumOf, name: label };
    const key = `flow:x:${r.tableId}`;
    measures.push({ key, name: f.name, formula: f.formula, format: '#,##0' });
    refs.push({ measure: NEW + key, label });
  }
  if (refs.length < 2) return null;
  for (const f of refs.slice(0, 6)) vis.push(mk({ type: 'card', title: f.label!, category: [], values: [f] }));
  if (shared) {
    vis.push(mk({ type: 'bar', title: `Each sheet by ${shared.name.trim()}`, category: [{ table: base.tableId, column: shared.name }], values: refs.slice(0, 4), sort: { by: 'value', dir: 'desc' }, topN: 15 }));
    vis.push(mk({ type: 'table', title: `${cap(shared.name.trim())} across sheets`, category: [{ table: base.tableId, column: shared.name }], values: refs.slice(0, 6), sort: { by: 'value', dir: 'desc' }, format: { colorScale: true } }));
  }
  vis.push(mk({ type: 'column', title: 'Headline figure of each sheet', category: [], values: refs.slice(0, 8), format: { valuesAxis: true, showLabels: true, showLegend: false } }));
  vis.push(mk({ type: 'narrative', title: 'Across the sheets', category: [], values: [refs[0]], format: { narrativeTable: base.tableId } }));
  return {
    id: 'flow:across', title: 'Across the sheets', score: 110,
    summary: shared ? `The headline money of ${list.length} sheets side by side by ${shared.name.trim()}.` : `The headline money of ${list.length} sheets side by side.`,
    why: shared ? `${list.map(r => r.label).join(', ')} all have ${shared.name.trim()} with the same values, so their figures can be compared through it even without a lookup table.` : 'Each sheet tells part of the same story of money.',
    answers: ['How do the sheets compare?', shared ? `Which ${shared.name.trim()} carries the most in each?` : ''].filter(Boolean),
    visuals: vis, measures,
  };
}

// ── findings in words ───────────────────────────────────────────────────────

/** A number the way a finance reader says it: 1.2K, 3.4M, 5.6B (crore and lakh read the same in compact form). */
export function money(n: number): string {
  const a = Math.abs(n);
  const s = a >= 1e9 ? `${(a / 1e9).toFixed(a >= 1e11 ? 0 : 1)}B` : a >= 1e6 ? `${(a / 1e6).toFixed(a >= 1e8 ? 0 : 1)}M` : a >= 1e3 ? `${(a / 1e3).toFixed(a >= 1e5 ? 0 : 1)}K` : a.toFixed(a < 10 && a % 1 ? 2 : 0);
  return (n < 0 ? '-' : '') + s.replace(/\.0(?=[KMB]?$)/, '');
}
/** "Name of Company" → companies, "Banks / Institutions" → banks / institutions, "Lender" → lenders. */
function many(name: string): string {
  const w = name.trim().replace(/\b(names?)\s*(of)?\s*/i, '').replace(/\s+name$/i, '').trim().toLowerCase() || name.trim().toLowerCase();
  if (/s$/.test(w)) return w;
  return /[^aeiou]y$/.test(w) ? w.slice(0, -1) + 'ies' : /(x|ch|sh)$/.test(w) ? w + 'es' : w + 's';
}
const pct = (x: number) => `${(x * 100).toFixed(Math.abs(x) < 0.1 ? 1 : 0)}%`;
const rateText = (x: number) => (Math.abs(x) <= 1.0001 ? `${(x * 100).toFixed(2)}%` : Math.abs(x) <= 100 ? `${x.toFixed(2)}%` : x.toFixed(2));

/** Totals of some columns grouped by one column, following the page's filters (blank groups left out). */
function grouped(model: Model, tid: string, by: string, cols: string[], filters: VisualFilter[]): { label: string; values: number[] }[] {
  const res = runQuery(model, { category: [{ table: tid, column: by }], values: cols.map(c => ({ table: tid, column: c, agg: 'sum' as const })), filters, maxGroups: 5000 });
  return res.rows.filter(r => r.keys[0]?.key !== BLANK_KEY).map(r => ({ label: r.keys[0]?.label ?? '', values: r.values.map(v => (typeof v === 'number' ? v : 0)) }));
}
function totals(model: Model, tid: string, cols: string[], filters: VisualFilter[]): number[] {
  const res = runQuery(model, { category: [], values: cols.map(c => ({ table: tid, column: c, agg: 'sum' as const })), filters });
  return res.totals.map(v => (typeof v === 'number' ? v : 0));
}

/**
 * What a finance analyst would say about the table, most telling first: the headline position, what moved
 * it (and any gap the movements do not explain), concentration, the use of limits, what the money costs and
 * where refinancing would save, maturities, the mix by fixed and floating and how the figures moved by period.
 */
export function flowFindings(wb: Workbook, model: Model, tableId: string, filters: VisualFilter[] = []): string[] {
  const r = readFlowsCached(wb, model, tableId);
  if (!r || !r.story) return [];
  const out: string[] = [];
  const safe = (fn: () => void) => { try { fn(); } catch { /* one finding failing must not hide the others */ } };
  const tid = r.tableId;
  const bal = r.closing ?? r.drawn;
  const balName = bal ? nameOf(bal, 'Balance').toLowerCase() : '';
  const [B, L, I, O, A, Op, C] = totals(model, tid, [bal?.col.name, r.limit?.col.name, r.inflow?.col.name, r.outflow?.col.name, r.adjust?.col.name, r.opening?.col.name, r.cost?.col.name].map(x => x ?? ''), filters).map((x, i) => ([bal, r.limit, r.inflow, r.outflow, r.adjust, r.opening, r.cost][i] ? x : NaN));

  safe(() => {
    if (!bal) return;
    const parties = r.who ? grouped(model, tid, r.who.name, [bal.col.name], filters).filter(g => g.values[0]) : [];
    const used = isFinite(L) && L ? B / L : NaN;
    out.push(`${cap(balName)} stands at ${money(B)}${parties.length ? ` across ${parties.length} ${many(r.who!.name)}` : ''}${isFinite(used) ? `, against ${nameOf(r.limit, 'limits').toLowerCase()} of ${money(L)}: ${pct(used)} of it is used${used > 1 ? `, ${money(B - L)} over the limit` : `, leaving ${money(L - B)} of headroom`}` : ''}.`);
  });
  safe(() => {
    if (!isFinite(Op) || !bal) return;
    const moved = B - Op;
    const parts = [isFinite(I) ? `${nameOf(r.inflow, 'inflows')} +${money(I)}` : '', isFinite(O) ? `${nameOf(r.outflow, 'outflows')} -${money(O)}` : '', isFinite(A) ? `${nameOf(r.adjust, 'adjustments')} ${A >= 0 ? '+' : ''}${money(A)}` : ''].filter(Boolean);
    const explained = (isFinite(I) ? I : 0) - (isFinite(O) ? O : 0) + (isFinite(A) ? A : 0);
    const gap = moved - explained;
    out.push(`${cap(balName)} went from ${money(Op)} to ${money(B)} (${moved >= 0 ? '+' : ''}${Op ? pct(moved / Math.abs(Op)) : money(moved)})${parts.length ? `: ${parts.join(', ')}` : ''}.${parts.length && Math.abs(gap) > Math.max(1, Math.abs(Op) * 0.01) ? ` ${money(Math.abs(gap))} of the change is not explained by these movements: check for missing entries or a different currency basis.` : ''}`);
  });
  safe(() => {
    if (Op === undefined || isFinite(Op) || !isFinite(I) || !isFinite(O)) return;
    out.push(`${nameOf(r.inflow, 'Money in')} ${money(I)} against ${nameOf(r.outflow, 'money out').toLowerCase()} ${money(O)}: a net ${I >= O ? 'inflow' : 'outflow'} of ${money(Math.abs(I - O))}.`);
  });
  safe(() => {
    if (!r.who || !bal) return;
    const g = grouped(model, tid, r.who.name, [bal.col.name], filters).filter(x => x.values[0] > 0).sort((a, b) => b.values[0] - a.values[0]);
    const tot = g.reduce((a, x) => a + x.values[0], 0);
    if (g.length < 3 || !tot) return;
    const top3 = g.slice(0, 3).reduce((a, x) => a + x.values[0], 0) / tot;
    const hhi = g.reduce((a, x) => a + (x.values[0] / tot) ** 2, 0);
    const level = hhi >= 0.25 ? 'highly concentrated' : hhi >= 0.15 ? 'moderately concentrated' : 'well spread';
    out.push(`${g[0].label} is the biggest exposure with ${pct(g[0].values[0] / tot)} of the ${balName}, and the top 3 of ${g.length} hold ${pct(top3)}: ${level} (HHI ${Math.round(hhi * 10000).toLocaleString('en-US')}).`);
  });
  safe(() => {
    if (!r.limit || !bal || !(r.who ?? r.whats[0])) return;
    const by = r.who ?? r.whats[0];
    const g = grouped(model, tid, by.name, [bal.col.name, r.limit.col.name], filters).filter(x => x.values[1] > 0).map(x => ({ ...x, u: x.values[0] / x.values[1] })).sort((a, b) => b.u - a.u);
    if (g.length < 2) return;
    const over = g.filter(x => x.u > 1);
    out.push(`Use of limits ranges from ${pct(g[g.length - 1].u)} (${g[g.length - 1].label}) to ${pct(g[0].u)} (${g[0].label}).${over.length ? ` ${over.length} ${over.length === 1 ? by.name.trim().toLowerCase() : many(by.name)} ${over.length === 1 ? 'is' : 'are'} above the limit: ${over.slice(0, 3).map(x => x.label).join(', ')}.` : ''}`);
  });
  safe(() => {
    if (!r.rate || !bal) return;
    const ds = model.dataset(tid);
    if (!ds || filters.length) return;
    const rc = ds.cols[r.rate.col.index], bc = ds.cols[bal.col.index];
    const who = r.who ?? r.whats[0];
    const wc = who ? ds.cols[who.index] : null;
    let sw = 0, sb = 0;
    const per = new Map<string, { w: number; b: number }>();
    for (let i = 0; i < rc.length; i++) {
      const x = rc[i], b = bc[i];
      if (typeof x !== 'number' || typeof b !== 'number' || b <= 0) continue;
      sw += x * b; sb += b;
      if (wc) { const k = String(wc[i] ?? '').trim(); if (!k) continue; const e = per.get(k) ?? { w: 0, b: 0 }; e.w += x * b; e.b += b; per.set(k, e); }
    }
    if (!sb) return;
    const avg = sw / sb;
    let line = `Weighted by balance, the money costs ${rateText(avg)} on average`;
    const ranked = [...per.entries()].map(([k, e]) => ({ k, r: e.w / e.b, b: e.b })).sort((a, b) => b.r - a.r);
    if (ranked.length >= 2 && ranked[0].r > ranked[ranked.length - 1].r) {
      const hi = ranked[0], lo = ranked[ranked.length - 1];
      line += `: ${hi.k} is the dearest at ${rateText(hi.r)} and ${lo.k} the cheapest at ${rateText(lo.r)}`;
      const unit = Math.abs(hi.r) <= 1.0001 ? 1 : Math.abs(hi.r) <= 100 ? 100 : 0;
      if (unit) line += `. Moving ${hi.k}'s ${money(hi.b)} to the cheapest rate would save about ${money((hi.b * (hi.r - lo.r)) / unit)} a year`;
    }
    out.push(line + '.');
  });
  safe(() => {
    if (!isFinite(C) || !C) return;
    const by = r.who ?? r.whats[0];
    const g = by ? grouped(model, tid, by.name, [r.cost!.col.name], filters).sort((a, b) => b.values[0] - a.values[0]) : [];
    out.push(`${nameOf(r.cost, 'Interest')} adds up to ${money(C)}${g[0] && C ? `; ${g[0].label} accounts for ${pct(g[0].values[0] / C)} of it` : ''}.`);
  });
  safe(() => {
    if (!r.maturity || !bal) return;
    const res = runQuery(model, { category: [{ table: tid, column: r.maturity.name, dateLevel: 'year' }], values: [{ table: tid, column: bal.col.name, agg: 'sum' }], filters, sort: { by: 'category', dir: 'asc' } });
    const rows = res.rows.filter(x => x.keys[0]?.key !== BLANK_KEY && typeof x.values[0] === 'number');
    if (rows.length < 2) return;
    const tot = rows.reduce((a, x) => a + (x.values[0] as number), 0);
    const peak = [...rows].sort((a, b) => (b.values[0] as number) - (a.values[0] as number))[0];
    const thisYear = new Date().getUTCFullYear();
    const soon = rows.filter(x => +x.keys[0].label <= thisYear + 1).reduce((a, x) => a + (x.values[0] as number), 0);
    out.push(`Maturities run from ${rows[0].keys[0].label} to ${rows[rows.length - 1].keys[0].label}; the biggest year is ${peak.keys[0].label} with ${money(peak.values[0] as number)} (${pct((peak.values[0] as number) / tot)})${soon ? `, and ${money(soon)} (${pct(soon / tot)}) falls due by the end of ${thisYear + 1}` : ''}.`);
  });
  safe(() => {
    if (!bal) return;
    const fl = r.flags.find(f => /float|fix|reset/i.test(f.name)) ?? r.flags.find(f => /secur|hedg/i.test(f.name));
    if (!fl) return;
    const g = grouped(model, tid, fl.name, [bal.col.name], filters);
    const tot = g.reduce((a, x) => a + x.values[0], 0);
    const hit = g.find(x => x.label.toLowerCase() === (fl.flagValue ?? '').toLowerCase());
    if (hit && tot) out.push(`${pct(hit.values[0] / tot)} of the ${balName} is ${hit.label} (${fl.name.trim()}).${/float/i.test(hit.label) ? ' That part moves with rate resets.' : ''}`);
  });
  safe(() => {
    if (!r.currency || !bal) return;
    const g = grouped(model, tid, r.currency.name, [bal.col.name], filters).sort((a, b) => b.values[0] - a.values[0]);
    const tot = g.reduce((a, x) => a + x.values[0], 0);
    if (g.length >= 2 && tot) out.push(`The ${balName} is in ${g.length} currencies: ${g.slice(0, 3).map(x => `${x.label} ${pct(x.values[0] / tot)}`).join(', ')}. Figures in original currency are not added across currencies here.`);
  });
  safe(() => {
    const g = r.groups.find(x => (x.role === 'balance' || x.role === 'inflow' || x.role === 'outflow') && x.cols.length >= 3);
    if (!g) return;
    const vals = totals(model, tid, g.cols.map(c => c.col.name), filters);
    const first = vals[0], last = vals[vals.length - 1];
    const peakI = vals.indexOf(Math.max(...vals));
    out.push(`${nameOf(g.cols[0], 'The figure')} by period: ${g.cols[0].period!.label} ${money(first)} to ${g.cols[g.cols.length - 1].period!.label} ${money(last)}${first ? ` (${last >= first ? '+' : ''}${pct((last - first) / Math.abs(first))})` : ''}, highest in ${g.cols[peakI].period!.label}.`);
  });
  safe(() => {
    if (!r.schedule) return;
    const cols = r.schedule.cols.slice(0, 400);
    const vals = totals(model, tid, cols.map(c => c.col.name), filters);
    const tot = vals.reduce((a, b) => a + b, 0);
    if (!tot) return;
    const peak = vals.indexOf(Math.max(...vals));
    const years = new Map<number, number>();
    cols.forEach((c, i) => { if (c.period!.kind !== 'date' && c.period!.kind !== 'year') return; const y = Math.floor(c.period!.order / 100); years.set(y, (years.get(y) ?? 0) + vals[i]); });
    const topYear = [...years.entries()].sort((a, b) => b[1] - a[1])[0];
    out.push(`The schedule adds up to ${money(tot)} over ${cols.length} periods; the largest single period is ${cols[peak].period!.label} (${money(vals[peak])})${years.size > 1 ? ` and the heaviest year ${topYear[0]} with ${money(topYear[1])} (${pct(topYear[1] / tot)})` : ''}.`);
  });
  safe(() => {
    const w = r.whats[0];
    const f = bal ?? r.inflow ?? r.outflow;
    if (!w || !f) return;
    const g = grouped(model, tid, w.name, [f.col.name], filters).sort((a, b) => b.values[0] - a.values[0]);
    const tot = g.reduce((a, x) => a + x.values[0], 0);
    if (g.length >= 2 && tot) out.push(`By ${w.name.trim()}: ${g.slice(0, 3).map(x => `${x.label} ${pct(x.values[0] / tot)}`).join(', ')}${g.length > 3 ? `, and ${g.length - 3} more` : ''}.`);
  });
  // a schedule sheet leads with its schedule
  if (r.schedule) { const i = out.findIndex(x => x.startsWith('The schedule adds up')); if (i > 0) out.unshift(...out.splice(i, 1)); }
  return out;
}

/** Flow plans for a table, cached per data version (the dashboards and Build read them often). */
export function flowPlansFor(wb: Workbook, model: Model, tableId: string): FlowPlan[] {
  try { return flowPlans(wb, model, tableId); } catch { return []; }
}

/** The table's money story in one line for a picker (null when it has none). */
export function flowSummary(wb: Workbook, model: Model, tableId: string): string | null {
  const r = readFlowsCached(wb, model, tableId);
  if (!r || !r.story) return null;
  const parts = [r.closing && 'balances', r.limit && 'limits', r.inflow && 'money in', r.outflow && 'money out', r.rate && 'rates', r.schedule && 'a schedule'].filter(Boolean);
  return parts.length ? `${r.label} has ${parts.join(', ')}` : null;
}

export { readFlowsCached };

/** The figures a table's money pages are built from, with their totals: two sheets with the same signature tell the same story. */
export function flowSignature(wb: Workbook, model: Model, tableId: string): string {
  const r = readFlowsCached(wb, model, tableId);
  if (!r || !r.story) return '';
  return [r.closing, r.opening, r.limit, r.inflow, r.outflow, r.adjust, r.cost, r.rate].filter(Boolean).map(f => `${f!.col.name.trim().toLowerCase()}=${Math.round((f!.col.sum ?? 0) * 100) / 100}`).join('|');
}
