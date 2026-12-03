// Data understanding: reads a table the way an analyst would before building
// anything. Every column gets a role (identifier, date, number to total,
// number to average, yes/no flag, ordered bucket, category, name, free text,
// or something to ignore) and a plain-English note saying why. The table gets
// a subject ("each row is a requisition"), its headline numbers and its best
// ways to slice the data. Dashboards, insights, pivots and auto-format all
// decide from this, so they agree with each other.

import { lookupInflections, lookupLemma } from './dictionary';
import type { Agg, Table, Value } from './types';
import type { ColType, Model } from './model';
import { serialToParts } from './values';
import { readPlaces, coordRole } from './geo';
import { bigTotals, bigColumnTotals, bigTotalsVersion, type BigColumnTotals } from './bigStats';

export type ColumnRole = 'id' | 'measure' | 'date' | 'flag' | 'bucket' | 'category' | 'entity' | 'text' | 'constant' | 'empty';
export type NumberKind = 'money' | 'quantity' | 'duration' | 'rate' | 'percent' | 'score' | 'year' | 'number';
export type DateMeaning = 'event' | 'due' | 'start' | 'end' | 'birth' | 'other';

export interface ColumnProfile {
  name: string;
  index: number;
  type: ColType;
  role: ColumnRole;
  /** how the number is best summarised: added up, or averaged (days, rates, prices…) */
  agg?: 'sum' | 'avg';
  kind?: NumberKind;
  /** a 0/1 column (e.g. Offered): its total is a count and its average a rate */
  binary?: boolean;
  /** the value of a yes/no column worth counting (Yes, Critical, Billable…) */
  flagValue?: string;
  /** bucket labels in their natural order (0-7, 8-15, … > 75) */
  bucketOrder?: string[];
  /** several values in one cell (e.g. Java^SQL^Azure), with the separator */
  multi?: string;
  dateMeaning?: DateMeaning;
  /** dates: every one is 1 January (a column of years), so it is grouped by year, never by month */
  yearly?: boolean;
  distinct: number;
  filled: number;
  fillRate: number;
  /** share of rows taken by the most common value */
  topShare: number;
  top: { label: string; count: number }[];
  min?: number; max?: number; mean?: number; sum?: number;
  /** how useful the column is for slicing the data (higher is better) */
  useful: number;
  /** what MeeBI concluded, in plain English */
  note: string;
  /**
   * a reading taken each period (a price, an exchange rate, an index, a balance): it moves
   * smoothly from one period to the next, so it is averaged or read at its latest value, never added up
   */
  level?: boolean;
  /** a place column (countries or US states) or a coordinate (latitude, longitude) */
  geo?: 'country' | 'state' | 'lat' | 'lon' | 'area' | 'city';
}

export interface TableProfile {
  table: Table;
  rows: number;
  subject: { one: string; many: string };
  columns: ColumnProfile[];
  idCol?: ColumnProfile;
  /** a column filled on every row, for counting rows */
  countCol: ColumnProfile;
  measures: ColumnProfile[];     // most important first
  sums: ColumnProfile[];         // measures that add up
  averages: ColumnProfile[];     // measures that are averaged
  dates: ColumnProfile[];        // best trend date first
  trendDate?: ColumnProfile;
  dueDates: ColumnProfile[];
  flags: ColumnProfile[];
  buckets: ColumnProfile[];
  categories: ColumnProfile[];   // best first
  entities: ColumnProfile[];     // best first
  multis: ColumnProfile[];
  ignored: ColumnProfile[];
  money?: ColumnProfile;
  /** columns naming countries or US states, best first */
  places: ColumnProfile[];
  /** states or provinces of any country, and cities (the maps find them once their place data loads) */
  subPlaces: ColumnProfile[];
  /** latitude and longitude columns, when the table has both */
  coords?: { lat: ColumnProfile; lon: ColumnProfile };
  /** one row per period (a month, a day, a year…): the numbers are series over time */
  timeSeries?: TimeSeriesShape;
  /** what MeeBI could not settle from the values, as questions for the user */
  doubts: string[];
  /** one or two sentences describing the table */
  story: string;
}

export interface TimeSeriesShape {
  date: ColumnProfile;
  grain: 'hour' | 'day' | 'week' | 'month' | 'quarter' | 'year';
  /** the numeric columns, in the order of the sheet */
  series: ColumnProfile[];
  /** each series' values in date order (blanks left as null), and the dates */
  dates: number[];
  values: Map<string, (number | null)[]>;
}

/**
 * How smoothly a series moves: the typical step from one value to the next against the spread of
 * all values. Readings taken over time (prices, rates, balances) step a little each period and
 * wander far (well under 0.35); amounts that start afresh each period (sales, counts) jump about
 * as much as they spread (around 1).
 */
export function smoothness(ys: number[]): number {
  if (ys.length < 3) return 1;
  const mean = ys.reduce((a, b) => a + b, 0) / ys.length;
  const sd = Math.sqrt(ys.reduce((a, b) => a + (b - mean) ** 2, 0) / ys.length);
  if (!sd) return 1;
  let step = 0;
  for (let i = 1; i < ys.length; i++) step += Math.abs(ys[i] - ys[i - 1]);
  return step / (ys.length - 1) / sd;
}

/** A date shown the way its series counts time: "2019", "Mar 2019", "4 Mar 2019", "4 Mar 2019 13:00". */
export function periodLabel(serial: number, grain: TimeSeriesShape['grain']): string {
  const p = serialToParts(serial);
  const M = MONTHS[p.m - 1];
  if (grain === 'year') return String(p.y);
  if (grain === 'month' || grain === 'quarter') return `${M} ${p.y}`;
  return `${p.d} ${M} ${p.y}${grain === 'hour' ? ` ${String(p.H).padStart(2, '0')}:${String(p.M).padStart(2, '0')}` : ''}`;
}

/** Dates that step through time at a steady pace (most gaps near the usual one), not scattered events. */
export function steadyDates(col: Value[]): boolean {
  const ds = col.filter((v): v is number => typeof v === 'number').sort((a, b) => a - b);
  const gaps = ds.slice(1).map((d, i) => d - ds[i]).filter(g => g > 0).sort((a, b) => a - b);
  if (gaps.length < 5) return false;
  const med = gaps[Math.floor(gaps.length / 2)];
  // month lengths (28 to 31 days) and weekends (a 3-day gap in trading days) still count as steady
  return gaps.filter(g => g >= med * 0.5 && g <= med * 3.2).length >= gaps.length * 0.8;
}

/** Correlation of a series with itself `lag` steps later. */
export function lagCorrelation(ys: number[], lag: number): number {
  const n = ys.length - lag;
  if (n < 3) return 0;
  const mean = ys.reduce((a, b) => a + b, 0) / ys.length;
  let num = 0, den = 0;
  for (let i = 0; i < ys.length; i++) den += (ys[i] - mean) ** 2;
  for (let i = 0; i < n; i++) num += (ys[i] - mean) * (ys[i + lag] - mean);
  return den ? num / den : 0;
}

/**
 * A reading taken over time rather than an amount for the period: it steps little from one period
 * to the next, or it carries on from where it was (each value close to the one before) without
 * repeating a seasonal pattern (monthly sales that rise every December are amounts, not readings).
 */
export function isReading(ys: number[], season: number): boolean {
  const sm = smoothness(ys);
  if (sm < 0.35) return true;
  const ac1 = lagCorrelation(ys, 1);
  return sm < 0.6 && ac1 >= 0.8 && (season <= 1 || ys.length < season * 2 || lagCorrelation(ys, season) < ac1 - 0.05);
}

/** The step between periods: day, week, month, quarter or year (from the typical gap between dates). */
export function grainOf(sorted: number[]): TimeSeriesShape['grain'] {
  const gaps = sorted.slice(1).map((d, i) => d - sorted[i]).filter(g => g > 0).sort((a, b) => a - b);
  const g = gaps.length ? gaps[Math.floor(gaps.length / 2)] : 1;
  return g < 0.5 ? 'hour' : g <= 1.5 ? 'day' : g <= 8 ? 'week' : g <= 32 ? 'month' : g <= 95 ? 'quarter' : 'year';
}

// ── name hints ─────────────────────────────────────────────────────────────

const ID_NAME = /(^|[\s_\-./(])(id|ids|code|no|nos|num|number|key|sku|uuid|guid|ref|reference|zip|pin|pincode|postcode|phone|mobile|tel|email|e-?mail|url|link|aadhaar|pan|gstin|ifsc|account\s*no)\.?\)?$|^(id|sr|s\.?no|sl|#)$/i;
const ID_INSIDE = /\b(id|code|uuid|guid|sku|phone|mobile|email)\b|[a-z](ID|Id|No|Code|Number|Num|Key)$/;

/**
 * Product, trade and registry codes named by their short forms or jargon: SKU, UPC, EAN, GTIN, ISBN, ASIN,
 * MPN, HS / HSN / HTS / HSC tariff codes, ECCN, catalog / part / model / serial numbers, barcodes, IMEI, VIN,
 * IBAN, SWIFT, DUNS, NPI, SSN, licence / policy / claim / ticket numbers. A number in such a column is a label.
 */
export const CODE_WORDS = /\b(?:sku|skus|upc|upcs|ean|ean13|ean8|gtin|gtin\d+|isbn|issn|asin|mpn|hsn|hts|hsc|hs\s*code|tariff|eccn|barcode|bar\s*code|qr\s*code|imei|vin|iban|swift|bic|duns|npi|ssn|ein|tin|vat\s*(?:no|number|id)|cas\s*(?:no|number)|nsn|niin|ndc|catalog(?:ue)?\s*(?:#|no|num|number|code|id)?|cat\s*(?:#|no)|part\s*(?:#|no|num|number|code)|model\s*(?:#|no|num|number|code)|serial(?:\s*(?:#|no|num|number))?|style\s*(?:#|no|number|code)|article\s*(?:#|no|number|code)|item\s*(?:#|no|num|number|code)|product\s*(?:#|no|num|number|code)|lot\s*(?:#|no|number)|batch\s*(?:#|no|number)|po\s*(?:#|no|number)|invoice\s*(?:#|no|number)|order\s*(?:#|no|number)|ticket\s*(?:#|no|number)|case\s*(?:#|no|number)|claim\s*(?:#|no|number)|policy\s*(?:#|no|number)|licen[cs]e\s*(?:#|no|number|plate)|registration\s*(?:#|no|number)|plate\s*(?:#|no|number)|account\s*(?:#|no|number)|routing\s*(?:#|no|number)|sort\s*code|postal\s*code|zip\s*code|area\s*code|phone\s*(?:#|no|number)|fax)(?![a-z0-9])/i;
/** "Number of orders", "No. of items", "Total number": a count, not a code. */
const COUNT_PHRASE = /\b(?:number|no\.?|num|count|total|qty|quantity)\s+of\b|\btotal\s+(?:number|count)\b|^(?:number|count)$/i;

/** A heading that names an identifier (Employee Id, Order No, Phone, SKU, UPC-EAN, HSC-Tariff Number…): never something to add up. */
export function isIdName(name: string): boolean {
  const n = name.trim();
  if (COUNT_PHRASE.test(words(n))) return false;
  return ID_NAME.test(n) || ID_INSIDE.test(n) || CODE_WORDS.test(words(n));
}

/**
 * A column whose numbers are labels rather than amounts: an identifier heading (above), or values
 * shaped like codes whatever the heading says: whole numbers of 8 digits or more that nearly all have
 * the same length (barcodes, tariff codes, phone numbers), or digits mixed with letter-suffixed codes
 * ("39748", "39748R"). Adding such numbers up, or averaging them, means nothing.
 */
export function isIdentifierColumn(header: string, values: readonly Value[]): boolean {
  const n = words(header);
  if (COUNT_PHRASE.test(n)) return false;
  // a product, barcode or trade code named outright (UPC, EAN, HS tariff, SKU) is a code whatever else the heading says
  if (CODE_WORDS.test(n) && !/\b(?:price|cost|amount|amt|qty|quantity|count)\b/i.test(n)) return true;
  if (/\b(amount|amt|qty|quantity|count|total|price|cost|sales|revenue|value|weight|width|height|length|depth|size|volume|wattage|watts?|amps?|amperage|voltage|volts?|rpm|speed|torque|capacity|rate|score|age|days|hours)\b/i.test(n)) return false;
  if (isIdName(header)) return true;
  // money words of finance and accounting (sanctioned, outstanding, drawals, repayments, balance…) name amounts:
  // eight-digit rupee figures are not barcodes because they are all about the same size
  if (FINANCE_AMOUNT.test(n) || MONEY_WORDS.test(n)) return false;
  let nums = 0, ints = 0, codes = 0, filled = 0;
  const lens = new Map<number, number>();
  const seen = new Set<string>();
  for (let i = 0; i < values.length && filled < 2000; i++) {
    const v = values[i];
    if (v === null || v === '' || v === undefined) continue;
    filled++;
    if (typeof v === 'number') {
      nums++;
      if (Number.isInteger(v)) { ints++; const l = String(Math.abs(v)).length; lens.set(l, (lens.get(l) ?? 0) + 1); }
      seen.add(String(v));
    } else if (typeof v === 'string' && /^[A-Z]{0,4}-?\d{4,}[A-Z]{0,3}$/i.test(v.trim())) { codes++; seen.add(v.trim()); }
  }
  if (filled < 5) return false;
  // digits with a few letter-suffixed codes among them: catalog style codes
  if (codes > 0 && nums + codes >= filled * 0.95 && codes <= filled * 0.5 && seen.size >= filled * 0.3) return true;
  if (nums < filled * 0.9 || ints < nums) return false;
  const [len, cnt] = [...lens.entries()].sort((a, b) => b[1] - a[1])[0] ?? [0, 0];
  return len >= 8 && cnt >= ints * 0.8 && seen.size >= filled * 0.3;
}
/** "value" on its own is ambiguous (a reading, a score, a measurement): it names money only
 * with a money word before it ("order value", "TradeValue") or a currency after it ("Value (₹)"). */
export const MONEY_VALUE = /(?:order|sales?|trade|deal|contract|invoice|transaction|cart|basket|gross|net|total|market|book|fair|purchase|lifetime|customer|portfolio|loan|policy|claim|asset|stock|inventory|gmv|bid|offer|cheque|check|payment|refund|gift[\s_-]*card)[\s_-]*value|value[\s_-]*\(?\s*(?:₹|\$|€|£|rs\b|inr|usd|eur|gbp)/i;
const MONEY_WORDS = /\b(?:mrr|arr|acv|tcv|aov|ltv|clv|arpu|arpa|cogs|opex|capex|ebitda)\b|revenue|sales|amount|amt|price|cost|profit|income|spend|payable|receivable|balance|salary|fee|fees|budget|gmv|margin|ctc|pay|wage|invoice|billing|bill\b|turnover|expense|tax|discount amount|net|gross|₹|\$|€|£|inr|usd|eur/i;
/**
 * Amounts named the way treasury, lending and accounting sheets name them: sanctioned and disbursed
 * limits, outstanding (O/s) balances, drawals and repayments, inflows and outflows, debits and credits.
 */
export const FINANCE_AMOUNT = /sanction|outstanding|\bo\s*\/\s*s\b|disburs|drawals?\b|drawdowns?|draw\s+downs?|repay|redemption|principal|exposure|borrowing|\bloans?\b|\bdebt\b|\bemi\b|instal+ments?|receipts?|collections?|inflows?|outflows?|deposits?|withdrawals?|\bdebits?\b|\bcredits?\b|proceeds|\bopening\b|\bclosing\b|interest|coupon\s*amount|\bwai\b|exchange\s*gain|exchage|\bfx\b|forex|crores?|lakhs?|\blacs?\b|\b(?:rs|inr)\b\.?/i;
const MONEY = { test: (n: string) => MONEY_WORDS.test(n) || MONEY_VALUE.test(n) || FINANCE_AMOUNT.test(n) };
const DURATION = /aging|ageing|\bage\b|days|day count|duration|tenure|experience|\byrs?\b|\byears\b|\bmonths\b|\bweeks\b|elapsed|remaining|lead\s*time|tat|turn\s*around|delay|overdue|hours|hrs|minutes|mins|time to|cycle time|wait/i;
const RATE = /rate|price|per\b|unit cost|unit price|avg|average|mean|ratio|score|rating|grade point|gpa|points|goals|likes|views|followers|popularity|stars|runtime|percent|pct|%|index|temperature|temp\b|speed|weight|height|size|latitude|longitude|lat\b|lng\b|long\b/i;
const QUANTITY = /qty|quantity|units|count|number of|no\. of|#|orders|items|pieces|pcs|headcount|positions|openings|open\b|offered|offers|joined|hired|sold|visits|clicks|tickets|calls|leads|stock|inventory|seats|episodes|matches|games|tracks|songs|papers|citations/i;
const DUE = /\b(due|expected|target|deadline|committed|planned|eta|fulfil\w*|fulfill\w*|release|expiry|expires?|end|close by|promised|sla|maturity|matures|redemption|tenor)\b/i;
const START = /start|begin|from|open(ed)?\s*date|joining|onboard/i;
const EVENT = /created|approved|order|invoice|transaction|posted|raised|logged|booked|requested|received|submitted|entry|recorded|date$/i;
const BIRTH = /birth|dob/i;
const ENTITY_NAME = /name|customer|client|account|vendor|supplier|partner|employee|recruiter|manager|owner|agent|rep\b|salesperson|seller|buyer|user|member|student|patient|doctor|company|project|product|item|store|branch|brand|title|role|designation|hiring|movie|film|actor|actress|director|artist|singer|band|player|athlete|author|writer|publisher|school|university|college|dish|recipe|restaurant|podcast|crypto|token|coin|incident|case/i;
const KEY_ENTITY = /customer|client|account|vendor|supplier|partner|project|product|company|store|branch|employee|brand|movie|school|university|team|restaurant/i;
const CATEGORY_NAME = /department|dept|region|zone|area|territory|state|country|city|location|branch|practice|segment|category|type|class|group|team|unit|division|bu\b|du\b|channel|source|status|stage|priority|criticality|severity|level|grade|band|tier|gender|bucket|mode|method|plan|family|line|function|vertical|domain|industry|sector|shift|quarter|month|year|allocation|billing type|staffing|genre|league|conference|season|platform|cuisine|violation|diagnosis|condition|medication|offense|award|marital|ethnicity|language/i;
const POSITIVE = /^(yes|y|true|1|active|open|critical|high|urgent|billable|approved|won|pass|passed|completed|complete|done|paid|present|eligible|selected|offered|hired|joined|success|successful|valid|enabled|on|in stock|available|delivered|closed won)$/i;
const NEGATIVE = /^(no|n|false|0|inactive|closed|normal|low|non[\s-]?billable|rejected|lost|fail|failed|pending|incomplete|unpaid|absent|ineligible|not selected|invalid|disabled|off|out of stock|unavailable)$/i;
const BUCKET_VALUE = /(\d+(?:\.\d+)?\s*(?:-|–|to)\s*\d+(?:\.\d+)?)|([<>≤≥]=?\s*\d+)|(\d+\s*\+)|(\b(?:under|below|over|above|less than|more than|upto|up to)\s+\d+)/i;

const SETTING_VALUES = new Set([1, 2, 3, 4, 6, 12, 24, 52, 360, 365, 366]);
const blank = (v: Value) => v === null || v === '' || (typeof v === 'string' && !v.trim());
const words = (s: string) => s.replace(/[_\-./()]+/g, ' ').replace(/\s+/g, ' ').trim();

/** "requisition" → "requisitions", "category" → "categories". */
export function pluralize(w: string): string {
  if (!w) return w;
  if (/[^aeiou]y$/i.test(w)) return w.slice(0, -1) + 'ies';
  if (/(s|x|z|ch|sh)$/i.test(w)) return w + 'es';
  return w + 's';
}
const GENERIC_TABLE = /^(sheet|table|data|export|report|query|book|list|untitled|dataset|output|result|raw|tab)\s*\d*$/i;

/** Sort key for a bucket label: "0-7" → 0, "8-15" → 8, "> 75" → 75.5, "< 5" → 4.5, "30+" → 30.5. */
export function bucketRank(label: string): number | null {
  const s = label.toLowerCase();
  const m = /(-?\d+(?:\.\d+)?)/.exec(s.replace(/,/g, ''));
  if (!m) return null;
  let n = parseFloat(m[1]);
  const before = s.slice(0, m.index);
  const after = s.slice(m.index + m[1].length);
  if (/(>|≥|over|above|more than|greater than|beyond)\s*=?\s*$/.test(before) || /^\s*\+/.test(after) || /^\s*(and|or)\s+(above|more|over)/.test(after)) n += 0.5;
  else if (/(<|≤|under|below|less than|upto|up to|within)\s*=?\s*$/.test(before)) n -= 0.5;
  return n;
}

/** Natural order for text that carries numbers ("Item 2" before "Item 10", "0-7" before "8-15"). */
export function naturalCompare(a: string, b: string): number {
  const ra = bucketRank(a), rb = bucketRank(b);
  if (ra !== null && rb !== null) {
    const pa = a.toLowerCase().replace(/[<>≤≥=+]|\b(under|below|over|above|more than|less than|upto|up to)\b/g, '').replace(/[\d.,\s\-–to]+.*$/, '').trim();
    const pb = b.toLowerCase().replace(/[<>≤≥=+]|\b(under|below|over|above|more than|less than|upto|up to)\b/g, '').replace(/[\d.,\s\-–to]+.*$/, '').trim();
    if (pa === pb && ra !== rb) return ra - rb;
  }
  const la = a.toLowerCase(), lb = b.toLowerCase();
  if (la === lb) return 0;
  // accented letters sort with their base letter, as in Excel (São Paulo before Shanghai)
  // eslint-disable-next-line no-control-regex
  if (/[^\u0000-\u007f]/.test(la) || /[^\u0000-\u007f]/.test(lb)) { const k = ACCENT_COLLATE.compare(la, lb); if (k) return k; }
  return la < lb ? -1 : 1;
}
const ACCENT_COLLATE = new Intl.Collator('en', { sensitivity: 'accent' });

/**
 * Profile one column of values (see ColumnProfile). For a big table `exact` holds the totals of
 * every row (filled, different values, smallest, largest, total, each value's count); the values
 * at hand (the preview) then only say what the values look like (whole numbers, list separators,
 * length).
 */
export function profileColumn(name: string, index: number, type: ColType, col: Value[], rows: number, now: number, exact?: BigColumnTotals, opts: { amounts?: boolean } = {}): ColumnProfile {
  const counts = new Map<string, { label: string; count: number }>();
  let filled = 0, nums = 0, ints = 0, sum = 0, min = Infinity, max = -Infinity, totalLen = 0, multiHits = 0;
  const sepCount: Record<string, number> = { '^': 0, ';': 0, '|': 0 };
  for (const v of col) {
    if (blank(v)) continue;
    filled++;
    const label = typeof v === 'string' ? v.trim() : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v);
    const k = label.toLowerCase();
    const e = counts.get(k);
    if (e) e.count++; else counts.set(k, { label, count: 1 });
    if (typeof v === 'number') { nums++; sum += v; if (Number.isInteger(v)) ints++; if (v < min) min = v; if (v > max) max = v; }
    if (typeof v === 'string') {
      totalLen += label.length;
      for (const sep of Object.keys(sepCount)) if (label.includes(sep)) sepCount[sep]++;
    }
  }
  let distinct = counts.size;
  let top = [...counts.values()].sort((a, b) => b.count - a.count);
  // shapes of the values at hand, which hold for a big table's preview as for the whole table
  const allInts = ints === nums, fewInts = ints < nums * 0.5;
  if (exact && exact.filled > 0) {
    const scale = filled ? exact.filled / filled : 0;
    for (const k of Object.keys(sepCount)) sepCount[k] *= scale;
    totalLen *= scale;
    filled = exact.filled;
    distinct = exact.distinct;
    if (exact.min !== undefined && exact.max !== undefined) { min = exact.min; max = exact.max; sum = exact.sum ?? sum; nums = exact.nums ?? nums; }
    top = exact.values ? exact.values.map(v => ({ ...v })) : top.map(t => ({ ...t, count: Math.max(1, Math.round(t.count * scale)) }));
  } else if (exact) filled = 0;
  const topShare = filled && top.length ? top[0].count / filled : 0;
  const fillRate = rows ? filled / rows : 0;
  const base: ColumnProfile = { name, index, type, role: 'text', distinct, filled, fillRate, topShare, top: top.slice(0, 8), useful: 0, note: '' };
  const n = words(name);
  const say = (role: ColumnRole, note: string, extra: Partial<ColumnProfile> = {}) => ({ ...base, role, note, ...extra });

  if (!filled) return say('empty', 'empty, ignored');
  const isEndOrExitDate = (type === 'date' || /date|time/i.test(name)) && /(exit|leav|terminat|resign|depart|separat|churn|closed?|end)/i.test(name);
  if (fillRate < 0.15 && rows >= 20 && !isEndOrExitDate) return say('empty', `only ${Math.round(fillRate * 100)}% filled, ignored`);
  if (distinct === 1 && rows > 2) {
    const one = say('constant', `always "${top[0].label}", nothing to compare`);
    if (type === 'number') { one.min = min; one.max = max; one.sum = sum; one.mean = sum / Math.max(1, nums); }
    return one;
  }

  // identifiers: by name, or unique text that isn't a name
  const unique = distinct >= filled * 0.95 && filled >= 5;
  const idName = ID_NAME.test(n) || ID_INSIDE.test(name);
  if (idName && (unique || distinct >= filled * 0.5 || type !== 'number' || !/amount|qty|count|total/i.test(n))) {
    if (!(type === 'number' && !unique && distinct < 50 && distinct < filled * 0.8)) return say('id', 'an identifier, used to count but never added up');
    // a code that repeats (Customer ID on each order, Store No): something to group by and count, never to add up
    if (type === 'number' && allInts && !/amount|qty|count|total/i.test(n)) return say(distinct <= 30 ? 'category' : 'entity', `a code with ${distinct} different values, used to group and count, never added up`, { useful: distinct <= 30 ? 20 : 10 });
  }
  // product and trade codes (SKU, UPC/EAN, HS tariff, catalog numbers) or numbers shaped like codes:
  // labels, whatever the heading or the shape of the values; never totalled or averaged
  if (type === 'number' && !opts.amounts && isIdentifierColumn(name, col)) {
    if (unique || distinct > 30) return say('id', 'a code (product, barcode or tariff number), used to count and look up, never added up');
    return say('category', `a code with ${distinct} different values, used to group and count, never added up`, { useful: 15 });
  }

  if (type === 'date') {
    const lo = isFinite(min) ? min : 0, hi = isFinite(max) ? max : 0;
    const meaning: DateMeaning = BIRTH.test(n) ? 'birth' : DUE.test(n) ? 'due' : START.test(n) ? 'start' : /\b(end|closed|completed|resolved|exit|left)\b/i.test(n) ? 'end' : EVENT.test(n) ? 'event' : 'other';
    const future = hi > now + 1;
    let jan1 = 0, dn = 0;
    if (!exact) for (const v of col) if (typeof v === 'number') { dn++; const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000); if (d.getUTCMonth() === 0 && d.getUTCDate() === 1) jan1++; }
    const yearly = dn >= 2 && jan1 === dn && distinct >= 2;
    const range = lo && hi ? `${fmtDate(lo)} to ${fmtDate(hi)}` : '';
    return say('date', `a date${range ? ` (${range})` : ''}${meaning === 'due' ? ', a target date' : ''}${future && meaning !== 'due' ? ', includes future dates' : ''}`, { dateMeaning: meaning, min: lo, max: hi, yearly });
  }

  if (type === 'number') {
    const mean = sum / Math.max(1, nums);
    const extra: Partial<ColumnProfile> = { min, max, mean, sum };
    // years stored as numbers (2019, 2020…) are categories
    if (allInts && min >= 1900 && max <= 2100 && distinct <= 60 && /year|yr|fy|batch|session/i.test(n)) return say('category', 'a year, used to group', { ...extra, kind: 'year', useful: 40 });
    // a step, line, attempt or package number says where a row sits in its group: used to order, never added up
    if (allInts && min >= 0 && /(^|[\s_])(seq|sequence|step|line[\s_]*(no|num|number)|attempt[\s_]*(no|num|number)?|package[\s_]*(no|num|number)|position|sort[\s_]*order|rank|index|idx|serial|sr[\s_]*no)$/i.test(name.trim())) return say('category', 'a place in a sequence (1st, 2nd …), used to order and group, never added up', { ...extra, useful: 5 });
    const binary = allInts && min >= 0 && max <= 1 && distinct === 2;
    // a setting with a handful of whole-number values (a payment frequency of 1, 6 or 12 months, a 360 or 365
    // day-count convention, a quarter number): a way to group the rows, never an amount to add up
    if (allInts && !binary && distinct >= 2 && distinct <= 4 && filled >= 8 && !QUANTITY.test(n) && !/\b(amount|amt|total|sum|value|price|cost|revenue|sales|balance)\b/i.test(n) && top.every(t => SETTING_VALUES.has(Number(t.label))) && top.some(t => Number(t.label) >= 6)) {
      return say('category', `a setting with ${distinct} values (${top.map(t => t.label).sort((a, b) => +a - +b).join(', ')}), used to group, never added up`, { ...extra, useful: 12 });
    }
    // 1, 2, 3 … one per row: a running number that labels the rows, whatever it is called
    if (allInts && unique && nums === filled && filled >= 10 && min >= 0 && min <= 1 && max - min + 1 <= filled * 1.05) return say('id', 'a running number (each row has its own), used to count, never added up', extra);
    if (binary) return say('measure', `a 0/1 marker: the total counts the ${n.toLowerCase()} rows and the average is a rate`, { ...extra, agg: 'sum', kind: 'quantity', binary: true });
    let kind: NumberKind = 'number';
    if (/%|percent|pct|share|ratio|\b(?:ctr|cvr|roi|roas|apr|apy|nps|wair|wacc|irr|ytm|coupon\s*rate)\b|\broi[\s_]/i.test(n) || (max <= 1.0001 && min >= -1 && fewInts && /rate|margin|growth|yield|discount/i.test(n))) kind = 'percent';
    // every value a fraction between 0 and 1 (0.034, 0.12): a ratio, whatever its heading, unless the heading says it is an amount
    else if (max <= 1.0001 && min >= 0 && fewInts && distinct >= 5 && !MONEY.test(n) && !QUANTITY.test(n) && !DURATION.test(n) && !/weight|lat|lon|prob|score/i.test(n)) kind = 'percent';
    else if (DURATION.test(n)) kind = 'duration';
    else if (MONEY.test(n) && !RATE.test(n)) kind = 'money';
    else if (RATE.test(n)) kind = 'rate';
    else if (QUANTITY.test(n)) kind = 'quantity';
    else if (/score|rating|marks|points|nps|csat/i.test(n)) kind = 'score';
    // numbers with very few distinct small integer values are often codes or ratings
    if (kind === 'number' && allInts && distinct <= 11 && max <= 10 && min >= 0) kind = 'score';
    const agg: 'sum' | 'avg' = /\b(?:age|aging|exp|experience|tenure|seniority|rating|score|gpa|cgpa|speed|temp|temperature)\b/i.test(n) ? 'avg' : kind === 'money' || kind === 'quantity' || kind === 'number' ? 'sum' : 'avg';
    const what = { money: 'an amount', quantity: 'a quantity', duration: 'a length of time', rate: 'a rate or price', percent: 'a percentage', score: 'a score', year: 'a year', number: 'a number' }[kind];
    return say('measure', `${what}, ${agg === 'sum' ? 'added up' : 'averaged (adding it up would mean nothing)'}`, { ...extra, agg, kind });
  }

  const avgLen0 = filled ? totalLen / filled : 0;
  const twoWords = distinct === 2 && top.every(t => !POSITIVE.test(t.label) && !NEGATIVE.test(t.label) && !/^(yes|no|y|n|true|false)$/i.test(t.label));
  // two places or groups (Goa / Pune, Male / Female) are a split, not a yes/no
  const plainSplit = twoWords && /city|state|region|country|branch|location|zone|area|department|dept|gender|sex|team|site|office|plant|division|unit|segment|channel/i.test(n);
  if ((type === 'bool' || distinct === 2) && !plainSplit && avgLen0 <= 45) {
    const [a, b] = top;
    const pos = POSITIVE.test(a.label) && !POSITIVE.test(b.label) ? a : POSITIVE.test(b.label) && !POSITIVE.test(a.label) ? b
      : NEGATIVE.test(a.label) && !NEGATIVE.test(b.label) ? b : NEGATIVE.test(b.label) && !NEGATIVE.test(a.label) ? a : b;   // otherwise the less common value
    const yesNo = /^(yes|no|y|n|true|false)$/i.test(pos.label);
    return say('flag', `two values (${a.label} / ${b.label}), shown as the share that ${yesNo ? `say ${pos.label}` : `are ${pos.label}`}`, { flagValue: pos.label, useful: 50 + (CATEGORY_NAME.test(n) ? 10 : 0) + (POSITIVE.test(pos.label) && !yesNo ? 20 : 0) - Math.max(0, topShare - 0.9) * 200 });
  }

  // several values in one cell
  const multiSep = Object.entries(sepCount).sort((x, y) => y[1] - x[1])[0];
  if (multiSep && multiSep[1] >= filled * 0.3 && distinct > 10) multiHits = multiSep[1];
  if (multiHits) return say('text', `a list of several values per row (separated by ${multiSep[0]}), counted value by value`, { multi: multiSep[0] });

  // ordered buckets like "0-7", "8-15", "> 75"
  const bucketish = top.filter(t => BUCKET_VALUE.test(t.label)).length;
  if (distinct >= 3 && distinct <= 20 && bucketish >= distinct * 0.7) {
    const order = top.map(t => t.label).sort(naturalCompare);
    return say('bucket', `ordered groups (${order[0]} … ${order[order.length - 1]})`, { bucketOrder: order, useful: 75 });
  }

  const avgLen = filled ? totalLen / filled : 0;
  if ((avgLen > 60 && distinct > filled * 0.5) || avgLen > 45) return say('text', 'long free text (notes or descriptions)');
  // remarks typed beside the figures ("check and change commission", "reason for lesser LC"): sentences, nearly all different,
  // in a column that is mostly blank, has no heading or is called a remark, are notes to read, not groups to count
  const sentences = top.filter(t => t.label.trim().split(/\s+/).length >= 3).length;
  if (filled >= 3 && top.length && sentences >= top.length * 0.6 && distinct >= filled * 0.6 && (fillRate < 0.6 || /^column\d+$/i.test(name.trim()) || /remark|comment|note|reason|observation|action|explanation|query/i.test(n))) return say('text', 'remarks or notes written beside the data');
  if (unique && distinct > 30) {
    return ENTITY_NAME.test(n) ? say('entity', 'different on almost every row, so it names each row', { useful: 5 }) : say('id', 'different on every row, used as a label');
  }

  // categories and entities
  const nameBoost = (CATEGORY_NAME.test(n) ? 18 : 0) + (ENTITY_NAME.test(n) ? 4 : 0);
  if (distinct <= 30) {
    const sweet = distinct >= 3 && distinct <= 12 ? 30 : distinct <= 20 ? 18 : 8;
    const balance = (1 - Math.max(0, topShare - 0.5) * 1.6) * 25;
    return say('category', `${distinct} groups${topShare > 0.6 ? `, mostly "${top[0].label}" (${Math.round(topShare * 100)}%)` : ''}`, { useful: sweet + balance + nameBoost + fillRate * 15 - (avgLen > 30 ? 15 : 0) - (/^column\d+$/i.test(name.trim()) ? 20 : 0) });
  }
  const entityScore = (ENTITY_NAME.test(n) ? 30 : 10) + (KEY_ENTITY.test(n) ? 20 : 0) + Math.min(10, distinct / 5) + fillRate * 20 - (avgLen > 35 ? 20 : 0) - (distinct > rows * 0.4 ? 15 : 0) - (distinct > rows * 0.8 ? 25 : 0);
  return say('entity', `${distinct} different names`, { useful: entityScore });
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
function fmtDate(serial: number) { const p = serialToParts(Math.floor(serial)); return `${MONTHS[p.m - 1]} ${p.y}`; }

const SUBJECT_ABBR: Record<string, string> = { emp: 'employee', empl: 'employee', cust: 'customer', inv: 'invoice', txn: 'transaction', trans: 'transaction', prod: 'product', req: 'requisition', ord: 'order', acct: 'account', acc: 'account', stu: 'student', pt: 'patient', tkt: 'ticket', po: 'purchase order', so: 'sales order', sup: 'supplier', vend: 'vendor' };

/**
 * A file or table name that can name the rows ("orders", "employee list"): every word a known word
 * and the last one a noun with a plural. Names like "tiny", "text only" or "year as number" are not.
 */
function nounPhrase(w: string): boolean {
  const ws = w.split(' ');
  if (ws.length > 3) return false;
  const known = (x: string) => lookupInflections(x).length > 1 || !!lookupLemma(x) || x in SUBJECT_ABBR;
  const last = ws[ws.length - 1];
  const plural = (x: string) => lookupInflections(lookupLemma(x) ?? x).some(f => f !== x && /s$/.test(f)) || (!!lookupLemma(x) && /s$/.test(x));
  return ws.every(known) && (plural(last) || last in SUBJECT_ABBR) && !ws.some(x => /^(as|of|the|a|an|and|or|only|with|by|for|to|in|on|last|first|next)$/.test(x));
}

function subjectOf(t: Table, cols: ColumnProfile[], sheetName?: string): { one: string; many: string } {
  // "Requisition ID" → requisition; "Order No" → order; "Employee Code" → employee
  // contact details (Email, Phone) and postcodes identify a row but do not say what it is
  const id = cols.find(c => c.role === 'id' && c.distinct >= c.filled * 0.95 && c.fillRate > 0.9 && !/e-?mail|phone|mobile|tel\b|url|link|zip|pin|postcode|aadhaar|pan\b|gstin|ifsc/i.test(c.name));
  if (id) {
    const w = words(id.name.replace(/([a-z])([A-Z])/g, '$1 $2')).replace(/\b(id|ids|code|no|nos|num|number|key|ref|reference|sku|uuid|guid)\b\.?/gi, '').replace(/\s+/g, ' ').trim();
    if (w && w.length <= 24 && /^[a-z ]+$/i.test(w) && !/^(s|sr|sl|serial|row|line|unique|record)$/i.test(w)) {
      const one = w.toLowerCase().split(' ').map(x => SUBJECT_ABBR[x] ?? x).join(' ');
      return { one, many: pluralize(one) };
    }
  }
  for (const name of [t.name, sheetName]) {
    if (!name || GENERIC_TABLE.test(name.trim())) continue;
    const w = words(name).replace(/\b(report|data|table|sheet|list|export|v\d+|\d+|master|details?|register|log)\b/gi, '').replace(/\s+/g, ' ').trim().toLowerCase();
    if (w && w.length <= 24 && /^[a-z ]+$/.test(w) && nounPhrase(w)) {
      if (/s$/.test(w) && !/ss$/.test(w)) return { one: w.replace(/ies$/, 'y').replace(/s$/, ''), many: w };
      return { one: w, many: pluralize(w) };
    }
  }
  // "Company Name" different on every row: each row is a company
  const named = cols.find(c => (c.role === 'entity' || c.role === 'id') && c.distinct >= c.filled * 0.95 && c.fillRate > 0.9 && /(^|[\s_])(name|title)$/i.test(c.name.trim()));
  if (named) {
    const w = words(named.name.replace(/([a-z])([A-Z])/g, '$1 $2')).replace(/\b(name|names|title|full)\b/gi, '').replace(/\s+/g, ' ').trim().toLowerCase();
    if (w && w.length <= 24 && /^[a-z ]+$/.test(w) && !/^(s|sr|row|record|item)$/.test(w)) {
      const one = w.split(' ').map(x => SUBJECT_ABBR[x] ?? x).join(' ');
      return { one, many: pluralize(one) };
    }
  }
  return { one: 'row', many: 'rows' };
}

/** Among amounts, what a business reads first: what comes in (revenue), then what is left (profit), then plain amounts, then what goes out (costs). */
export function amountRank(name: string): number {
  const n = words(name);
  if (/revenue|sales|turnover|income|\b(?:mrr|arr|acv|tcv|gmv|bookings?|billings?)\b/i.test(n)) return 3;
  if (/profit|margin|earnings|ebitda/i.test(n)) return 2;
  if (/cost|expense|spend|tax|fee|discount|freight|shipping|cogs|opex|capex/i.test(n)) return 0;
  return 1;
}

const KIND_RANK: Record<NumberKind, number> = { money: 6, quantity: 4, duration: 5, rate: 3, percent: 3, score: 2, number: 1, year: 0 };

/** Profile one table of the data model. `now` is the date serial used for "overdue" (defaults to today). */
/** One table's profile, kept per dataset (rebuilt when its data changes), so a workbook of many sheets can be profiled one sheet at a time. */
const tableCache = new WeakMap<object, { t: Table; sheetName?: string; big: number; out: TableProfile | null }>();

export function profileTable(model: Model, t: Table, now?: number): TableProfile | null {
  const ds = model.dataset(t.id);
  if (!ds) return null;
  if (now === undefined) {
    const sheetName = model.wb.sheets.find(s => s.id === t.sheetId)?.name, big = bigTotalsVersion();
    const hit = tableCache.get(ds);
    if (hit && hit.t === t && hit.sheetName === sheetName && hit.big === big) return hit.out;
    const out = profileTableNow(model, t, ds);
    tableCache.set(ds, { t, sheetName, big, out });
    return out;
  }
  return profileTableNow(model, t, ds, now);
}

function profileTableNow(model: Model, t: Table, ds: NonNullable<ReturnType<Model['dataset']>>, now?: number): TableProfile | null {
  const today = now ?? Math.floor((Date.now() - Date.UTC(1899, 11, 30)) / 86400000);
  // a big table: every row's totals from DuckDB, once they are known (io/bigStats)
  const exact = bigTotals(t);
  const rows = exact?.rows ?? ds.rowCount;
  const columns = ds.headers.map((h, i) => {
    const p = profileColumn(h, i, ds.types[i], ds.cols[i], rows, today, exact ? bigColumnTotals(t, h) : undefined);
    // a currency or percent number format settles the kind
    const f = ds.formats[i] ?? '';
    if (p.role === 'measure' && !p.binary) {
      if (/%/.test(f)) { p.kind = 'percent'; p.agg = 'avg'; p.note = 'a percentage, averaged'; }
      else if (/[₹$€£¥]|\[\$/.test(f) && p.kind !== 'rate') { p.kind = 'money'; p.agg = 'sum'; p.note = 'an amount, added up'; }
    }
    // read from text (or from a run of years): say so, so the reading can be checked
    const inf = ds.inferred?.[i];
    if (inf && p.role !== 'empty' && p.role !== 'constant') p.note += ` (${inf.note})`;
    return p;
  });
  // three or more columns of big whole numbers that look like codes only by their shape (all eight digits) are
  // a block of amounts (rupee figures, unit counts): a table rarely holds three barcodes side by side
  const shaped = columns.filter(p => p.role === 'id' && p.type === 'number' && !isIdName(p.name) && /^a code \(product/.test(p.note));
  if (shaped.length >= 3) for (const p of shaped) columns[columns.indexOf(p)] = profileColumn(p.name, p.index, p.type, ds.cols[p.index], rows, today, exact ? bigColumnTotals(t, p.name) : undefined, { amounts: true });
  // places and coordinates, read from the values (any language of heading)
  for (const p of columns) {
    if (p.type === 'text' && !p.multi && p.role !== 'empty' && p.role !== 'constant') {
      const g = readPlaces(ds.cols[p.index], p.name);
      if (g) { p.geo = g.kind; p.note += `, ${g.kind === 'country' ? 'countries' : 'US states'} (shown on a map)`; }
      // states, provinces and cities of other countries: known by the heading
      else if (p.distinct >= 3 && /^(state|province|state\s*\/\s*province|prefecture|county)s?$|\b(state|province)\s*(name)?$/i.test(p.name.trim())) { p.geo = 'area'; p.note += ', states or provinces (shown on a map)'; }
      else if (p.distinct >= 3 && /^(city|town|cities)\b|\bcity(\s*name)?$/i.test(p.name.trim())) { p.geo = 'city'; p.note += ', cities (shown on a map)'; }
    } else if (p.type === 'number') {
      const c = coordRole(p.name, ds.cols[p.index]);
      if (c) { p.geo = c; p.agg = 'avg'; p.note = c === 'lat' ? 'a latitude, used to place points on a map' : 'a longitude, used to place points on a map'; }
    }
  }
  const places = columns.filter(c => c.geo === 'country' || c.geo === 'state').sort((a, b) => b.fillRate - a.fillRate || a.distinct - b.distinct);
  const subPlaces = columns.filter(c => c.geo === 'area' || c.geo === 'city');
  const lat = columns.find(c => c.geo === 'lat'), lon = columns.find(c => c.geo === 'lon');
  const sheetName = model.wb.sheets.find(s => s.id === t.sheetId)?.name;
  const subject = subjectOf(t, columns, sheetName);
  const by = (role: ColumnRole) => columns.filter(c => c.role === role);
  const measures = by('measure').filter(c => c.geo !== 'lat' && c.geo !== 'lon').sort((a, b) => (KIND_RANK[b.kind ?? 'number'] - KIND_RANK[a.kind ?? 'number']) || (amountRank(b.name) - amountRank(a.name)) || (b.fillRate - a.fillRate) || Math.abs(b.sum ?? 0) - Math.abs(a.sum ?? 0));
  const isExitOrEndDate = (d: ColumnProfile) => d.dateMeaning === 'end' || /(exit|leav|terminat|resign|depart|separat|churn|closed?|end)/i.test(d.name);
  const dates = by('date').filter(d => d.fillRate >= 0.3 || isExitOrEndDate(d)).sort((a, b) => dateScore(b) - dateScore(a));
  const flags = by('flag').filter(f => f.topShare < 0.97).sort((a, b) => b.useful - a.useful);
  const buckets = by('bucket').sort((a, b) => b.useful - a.useful);
  const categories = by('category').filter(c => c.topShare < 0.97).sort((a, b) => b.useful - a.useful);
  const entities = by('entity').sort((a, b) => b.useful - a.useful);
  const multis = columns.filter(c => c.multi);
  const ignored = columns.filter(c => c.role === 'empty' || c.role === 'constant');
  const idCol = columns.find(c => c.role === 'id' && c.fillRate === 1) ?? columns.find(c => c.role === 'id');
  const countCol = idCol && idCol.fillRate === 1 ? idCol : columns.find(c => c.fillRate === 1) ?? columns.slice().sort((a, b) => b.fillRate - a.fillRate)[0];
  const trendDate = dates.find(d => d.dateMeaning !== 'due' && d.dateMeaning !== 'birth' && (d.max ?? 0) - (d.min ?? 0) >= 28);
  const dueDates = dates.filter(d => d.dateMeaning === 'due');

  // one row per period: the numbers are series over time. Each one is read from its values, not its
  // heading: one that moves smoothly is a reading (an index, a rate, a price) and is averaged; one
  // that jumps from period to period is an amount for that period and still adds up
  let timeSeries: TimeSeriesShape | undefined;
  // a table of series over time: a date that is filled on every row, different on each, steps
  // through time at a steady pace, and no other column names the rows (an employee list dated by
  // joining day is not a series, however different each day is)
  const doubts: string[] = [];
  const namesRows = columns.some(c => (c.role === 'id' || c.role === 'entity') && c.distinct >= c.filled * 0.9 && c.fillRate >= 0.9);
  const tsDate = namesRows || !measures.length ? undefined : dates.find(d => d.fillRate >= 0.9 && d.distinct >= d.filled * 0.9 && d.distinct >= 6 && steadyDates(ds.cols[d.index]));
  if (tsDate) {
    const dcol = ds.cols[tsDate.index];
    const order = dcol.map((v, i) => [v, i] as const).filter((x): x is readonly [number, number] => typeof x[0] === 'number').sort((a, b) => a[0] - b[0]).map(x => x[1]);
    const sortedDates = order.map(i => dcol[i] as number);
    const grain = grainOf(sortedDates);
    const season = { hour: 24, day: 7, week: 52, month: 12, quarter: 4, year: 0 }[grain];
    const series = measures.filter(m => !m.binary && m.kind !== 'year').sort((a, b) => a.index - b.index);
    const values = new Map<string, (number | null)[]>();
    for (const m of series) {
      const ys = order.map(i => { const v = ds.cols[m.index][i]; return typeof v === 'number' && isFinite(v) ? v : null; });
      values.set(m.name, ys);
      const filled = ys.filter((y): y is number => y !== null);
      if (filled.length >= 8 && isReading(filled, season)) {
        m.level = true;
        m.agg = 'avg';
        m.note = 'a reading taken each period (it moves smoothly from one period to the next), so it is averaged or read at its latest value, never added up';
      } else if (m.agg === 'sum' && m.kind !== 'money' && m.kind !== 'quantity' && !filled.every(y => Number.isInteger(y) && y >= 0)) {
        // one row per period: averaging a period's amount costs nothing (each period is one row),
        // while adding up readings (temperatures, rates) gives nonsense, so when the values do not
        // look like counts or amounts the safer reading is the average
        m.agg = 'avg';
        m.note = 'a value per period, averaged (each row is one period; it is not a count or an amount)';
        doubts.push(`${m.name.trim()} is averaged over time. If it is an amount for each ${grain} (sales, units, spend), it should be added up instead.`);
      }
    }
    timeSeries = { date: tsDate, grain, series, dates: sortedDates, values };
    // each row is a period, whatever the sheet or file is called
    subject.one = grain; subject.many = pluralize(grain);
  }
  if (!timeSeries && !dates.length && !buckets.length && !categories.length && !flags.length && !entities.length && measures.length) {
    doubts.push(`No column says when each row happened or what group it belongs to, so the numbers can only be compared with each other. If one column is a date or a group (written as codes or numbers), say which, and the charts will be split by it.`);
  }
  const sums = measures.filter(m => m.agg === 'sum');
  const averages = measures.filter(m => m.agg === 'avg');
  const money = measures.find(m => m.kind === 'money');

  const total = (t.big?.rows ?? rows).toLocaleString();
  const parts: string[] = [subject.one === 'row' ? `${total} row${total === '1' ? '' : 's'}` : `Each row is ${/^([aeiou]|hour)/i.test(subject.one) ? 'an' : 'a'} ${subject.one} (${total} in total)`];
  if (timeSeries) {
    const names = timeSeries.series.map(m => m.name.trim());
    const levels = timeSeries.series.filter(m => m.level).length;
    parts.push(`${names.length} series tracked over time (${names.slice(0, 6).join(', ')}${names.length > 6 ? ', …' : ''})${levels ? `; ${levels === names.length ? 'all are' : `${levels} are`} readings taken each period, so they are averaged rather than added up` : ''}`);
    parts.push(`dated by ${timeSeries.date.name}, one row per ${timeSeries.grain}`);
  } else {
    if (money) parts.push(`the key amount is ${money.name}`);
    else if (averages[0]) parts.push(`${averages[0].name} is averaged`);
    if (trendDate) parts.push(`dated by ${trendDate.name}`);
  }
  const slicers = [...buckets, ...categories].slice(0, 3).map(c => c.name);
  if (slicers.length) parts.push(`best split by ${slicers.join(', ')}`);
  const story = parts.join('; ') + '.' + (ignored.length ? ` ${ignored.length} column${ignored.length > 1 ? 's are' : ' is'} empty or always the same, so ${ignored.length > 1 ? 'they are' : 'it is'} left out.` : '');

  return { table: t, rows, subject, columns, idCol, countCol, measures, sums, averages, dates, trendDate, dueDates, flags, buckets, categories, entities, multis, ignored, money, places, subPlaces, coords: lat && lon ? { lat, lon } : undefined, timeSeries, doubts, story };
}

function dateScore(d: ColumnProfile): number {
  const meaning = { event: 30, start: 18, other: 15, end: 10, due: 4, birth: 0 }[d.dateMeaning ?? 'other'];
  return meaning + d.fillRate * 40 + Math.min(20, d.distinct / 3);
}

/** Profiles of every table, biggest first, cached per calculation generation. */
const cache = new WeakMap<Table[], { gen: number; settings: unknown; sheets: unknown; big: number; out: TableProfile[] }>();
export function profileWorkbook(model: Model, now?: number): TableProfile[] {
  // kept per table list and data version: adding a report page or a measure does not change it
  // (new totals of a big table, worked out after its preview was profiled, start it again)
  const big = bigTotalsVersion();
  const hit = cache.get(model.wb.tables);
  if (hit && hit.gen === model.engine.generation && hit.settings === model.wb.settings && hit.sheets === model.wb.sheets && hit.big === big && now === undefined) return hit.out;
  // tables on hidden sheets are the workbook's own lookups and workings, not data to analyse
  const hidden = new Set(model.wb.sheets.filter(s => s.hidden).map(s => s.id));
  // a report whose figures were laid out plainly (Auto sheet) is analysed through that plain table
  const out = model.wb.tables.filter(t => !hidden.has(t.sheetId) && !(t.readAs && model.wb.tables.some(x => x.id === t.readAs))).map(t => profileTable(model, t, now)).filter((x): x is TableProfile => !!x && x.rows > 0);
  if (now === undefined) cache.set(model.wb.tables, { gen: model.engine.generation, settings: model.wb.settings, sheets: model.wb.sheets, big, out });
  return out;
}

/**
 * Read every table ahead of the first question, one table at a time with a pause between, so a
 * workbook of millions of cells is understood while the person looks at it, the page stays
 * responsive, and Ask answers at once. Stops when the data changes underneath it.
 */
export async function warmUp(model: Model, after?: () => void): Promise<void> {
  const gen = model.engine.generation, tables = model.wb.tables;
  const pause = () => new Promise<void>(r => setTimeout(r, 0));
  for (const t of tables) {
    await pause();
    if (model.engine.generation !== gen || model.wb.tables !== tables) return;
    try { profileTable(model, t); } catch { /* read again when asked */ }
  }
  await pause();
  if (model.engine.generation === gen) after?.();
}

/** The aggregation that makes sense for a column used as a value. */
export function sensibleAgg(p: ColumnProfile | undefined): Agg {
  if (!p) return 'sum';
  if (p.role === 'measure') return p.agg ?? 'sum';
  return 'count';
}

/** A short label for a summarised column: "Average Aging", "Total Revenue", "Requisitions". */
export function valueLabel(p: ColumnProfile): string {
  if (p.binary) return `${p.name} (total)`;
  return p.agg === 'avg' ? `Average ${p.name.trim()}` : `Total ${p.name.trim()}`;
}

/** Split a multi-value cell ("Java^SQL^Azure") into its parts. */
export function splitMulti(v: Value, sep: string): string[] {
  if (typeof v !== 'string') return [];
  return v.split(sep).map(x => x.trim()).filter(Boolean);
}

/**
 * The date a table describes. A report exported a while ago (its latest date is more than a month
 * before `now`) is read as of that latest date, so "overdue" means overdue when it was made.
 */
export function asOfSerial(p: TableProfile, now = Math.floor((Date.now() - Date.UTC(1899, 11, 30)) / 86400000)): number {
  const latest = p.trendDate?.max;
  return latest && now - latest > 30 ? Math.floor(latest) : now;
}
