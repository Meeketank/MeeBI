// Periods said in words: "last quarter", "Q1 2025", "March 2025", "the last 90 days", "FY24", "H1
// 2024", "since April 2025", "between March and June 2024", "YTD".
//
// Relative periods are counted back from the data, not only from today: the anchor is the latest
// date in the column (or today, when that is earlier). "Last quarter" is the latest quarter the data
// covers in full, so a month that has only started is never compared as if it were whole; the
// reading always says which dates it used and why.
//
// Things this module does not do are said, not guessed: business days, time zones and hours are
// left to refusal (see refuse.ts).

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const MONTH = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';
/** a year: four digits, or two after an apostrophe ('24) */
const YEAR = '((?:19|20)\\d\\d|\'\\d\\d)';
/** a fiscal year also takes two bare digits (FY24) */
const FY_YEAR = '((?:19|20)\\d\\d|\'?\\d\\d)';
const NUM_WORDS: Record<string, number> = { one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10, eleven: 11, twelve: 12, eighteen: 18, twenty: 20, thirty: 30, sixty: 60, ninety: 90 };

export type Unit = 'day' | 'week' | 'month' | 'quarter' | 'half' | 'year';
/** A period as said, before it is placed on a date column. */
export type PeriodSaid =
  | { kind: 'last'; unit: Unit; n?: number; said: string }            // last quarter, last 3 months, previous year
  | { kind: 'this'; unit: Unit; toDate?: boolean; said: string }      // this year, YTD, MTD
  | { kind: 'fixed'; from: [number, number]; to: [number, number]; year?: number; endYear?: number; said: string; fiscal?: boolean; op?: 'gte' | 'lt' | 'gt' }; // months as [year|0, month]

export interface Period { op: 'between' | 'gte' | 'lt' | 'gt'; from: number; to: number; note?: string; said: string }

const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
const ymd = (s: number) => { const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(s) * 86400000); return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate() }; };
const monthEnd = (y: number, m: number) => serial(y, m + 1, 1) - 1;
export const showDate = (s: number) => { const { y, m, d } = ymd(s); return `${d} ${MONTHS[m - 1][0].toUpperCase()}${MONTHS[m - 1].slice(1)} ${y}`; };
const monthOf = (w: string) => MONTHS.indexOf(w.slice(0, 3).toLowerCase()) + 1;
const yearOf = (w: string) => { const n = +w.replace("'", ''); return n < 100 ? 2000 + n : n; };
const count = (w: string) => (/^\d+$/.test(w) ? +w : NUM_WORDS[w.toLowerCase()] ?? 0);
const unitOf = (w: string): Unit => (/^d/.test(w) ? 'day' : /^w/.test(w) ? 'week' : /^m/.test(w) ? 'month' : /^q/.test(w) ? 'quarter' : /^h/.test(w) ? 'half' : 'year');

const PATTERNS: [RegExp, (m: RegExpExecArray, fiscalStart: number) => PeriodSaid | null][] = [
  // "between March and June 2024", "from Mar to Jun 2024", "March-June 2024"
  [new RegExp(`\\b(?:between|from)\\s+${MONTH}(?:\\s+${YEAR})?\\s+(?:and|to|till|until|through|-)\\s+${MONTH}\\s+${YEAR}\\b`, 'i'), m => ({ kind: 'fixed', from: [m[2] ? yearOf(m[2]) : 0, monthOf(m[1])], to: [yearOf(m[4]), monthOf(m[3])], said: m[0] })],
  [new RegExp(`\\b${MONTH}\\s*-\\s*${MONTH}\\s+${YEAR}\\b`, 'i'), m => ({ kind: 'fixed', from: [0, monthOf(m[1])], to: [yearOf(m[3]), monthOf(m[2])], said: m[0] })],
  // "FY2025", "FY 25", "fiscal year 2025", "fiscal 2025": named by the year it ends in
  [new RegExp(`\\b(?:in\\s+|for\\s+|during\\s+)?(?:fy\\s*|fiscal\\s+(?:year\\s+)?)${FY_YEAR}\\b`, 'i'), (m, fs) => {
    const end = yearOf(m[1]);
    if (fs <= 1) return { kind: 'fixed', from: [end, 1], to: [end, 12], said: m[0], fiscal: true };
    return { kind: 'fixed', from: [end - 1, fs], to: [end, fs - 1], said: m[0], fiscal: true };
  }],
  // "Q1 2025", "q3 of 2024", "Q2"
  [new RegExp(`\\b(?:in\\s+|for\\s+|during\\s+)?q([1-4])(?:\\s+(?:of\\s+)?${YEAR})?\\b`, 'i'), m => { const q = +m[1]; return { kind: 'fixed', from: [m[2] ? yearOf(m[2]) : 0, q * 3 - 2], to: [m[2] ? yearOf(m[2]) : 0, q * 3], said: m[0] }; }],
  // "H1 2024", "first half of 2024", "second half 2024"
  [new RegExp(`\\b(?:in\\s+|for\\s+|during\\s+)?(?:h([12])|(first|second)\\s+half(?:\\s+of)?)\\s+${YEAR}\\b`, 'i'), m => { const h = m[1] ? +m[1] : m[2].toLowerCase() === 'first' ? 1 : 2; const y = yearOf(m[3]); return { kind: 'fixed', from: [y, h === 1 ? 1 : 7], to: [y, h === 1 ? 6 : 12], said: m[0] }; }],
  // "since April 2025", "from March 2024", "after Jan 2024", "before June 2024"
  [new RegExp(`\\b(since|from|after|before)\\s+${MONTH}\\s+${YEAR}\\b`, 'i'), m => {
    const y = yearOf(m[3]), mo = monthOf(m[2]);
    const op = /^(?:since|from)$/i.test(m[1]) ? 'gte' : /^after$/i.test(m[1]) ? 'gt' : 'lt';
    return { kind: 'fixed', from: [y, mo], to: [y, mo], said: m[0], op };
  }],
  // "March 2025", "in mar 2025"
  [new RegExp(`\\b(?:in\\s+|for\\s+|during\\s+)?${MONTH}\\s+${YEAR}\\b`, 'i'), m => { const y = yearOf(m[2]), mo = monthOf(m[1]); return { kind: 'fixed', from: [y, mo], to: [y, mo], said: m[0] }; }],
  // "YTD", "MTD", "QTD", "year to date", "so far this year"
  [/\b(?:ytd|year[\s-]+to[\s-]+date|so\s+far\s+this\s+year)\b/i, () => ({ kind: 'this', unit: 'year', toDate: true, said: 'year to date' })],
  [/\b(?:qtd|quarter[\s-]+to[\s-]+date)\b/i, () => ({ kind: 'this', unit: 'quarter', toDate: true, said: 'quarter to date' })],
  [/\b(?:mtd|month[\s-]+to[\s-]+date)\b/i, () => ({ kind: 'this', unit: 'month', toDate: true, said: 'month to date' })],
  // "the last 90 days", "past 6 months", "previous 2 quarters", "trailing twelve months"
  [/\b(?:in\s+|for\s+|over\s+|during\s+)?(?:the\s+)?(?:last|past|previous|prior|trailing|rolling)\s+(\d+|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|eighteen|twenty|thirty|sixty|ninety)\s+(days?|weeks?|months?|quarters?|years?)\b/i, m => ({ kind: 'last', unit: unitOf(m[2]), n: count(m[1]), said: m[0] })],
  [/\b(?:in\s+|for\s+|over\s+|during\s+)?(?:the\s+)?ttm\b/i, m => ({ kind: 'last', unit: 'month', n: 12, said: m[0] })],
  // "last quarter", "previous month", "last year"
  [/\b(?:in\s+|for\s+|during\s+)?(?:the\s+)?(?:last|previous|prior)\s+(day|week|month|quarter|year)\b/i, m => ({ kind: 'last', unit: unitOf(m[1]), said: m[0] })],
  // "this year", "current quarter", "this month"
  [/\b(?:in\s+|for\s+|during\s+)?(?:this|the\s+current|current)\s+(week|month|quarter|year)\b/i, m => ({ kind: 'this', unit: unitOf(m[1]), said: m[0] })],
];

/** Periods said in a sentence, and the sentence without them (so their words are not read as columns). */
export function extractPeriods(text: string, fiscalStart = 1): { rest: string; periods: PeriodSaid[] } {
  let rest = text;
  const periods: PeriodSaid[] = [];
  for (let guard = 0; guard < 4; guard++) {
    let hit = false;
    for (const [re, make] of PATTERNS) {
      const m = re.exec(rest);
      if (!m) continue;
      const p = make(m, fiscalStart);
      if (!p) continue;
      periods.push(p);
      rest = (rest.slice(0, m.index) + ' ' + rest.slice(m.index + m[0].length)).replace(/\s+/g, ' ').trim();
      hit = true;
      break;
    }
    if (!hit) break;
  }
  return { rest, periods };
}

/** Facts about a date column the periods are placed on. */
export interface DateFacts { name: string; latest?: number; earliest?: number; /** every date is the 1st of a month (monthly data) */ monthly?: boolean }

const quarterStart = (m: number) => Math.floor((m - 1) / 3) * 3 + 1;
function unitRange(unit: Unit, y: number, m: number, d: number, fiscalStart: number): [number, number] {
  const s = serial(y, m, d);
  switch (unit) {
    case 'day': return [s, s];
    case 'week': { const dow = (new Date(Date.UTC(y, m - 1, d)).getUTCDay() + 6) % 7; return [s - dow, s - dow + 6]; }
    case 'month': return [serial(y, m, 1), monthEnd(y, m)];
    case 'quarter': { const q = quarterStart(m); return [serial(y, q, 1), monthEnd(y, q + 2)]; }
    case 'half': { const h = m <= 6 ? 1 : 7; return [serial(y, h, 1), monthEnd(y, h + 5)]; }
    case 'year': {
      if (fiscalStart > 1) { const sy = m >= fiscalStart ? y : y - 1; return [serial(sy, fiscalStart, 1), monthEnd(sy + 1, fiscalStart - 1)]; }
      return [serial(y, 1, 1), serial(y, 12, 31)];
    }
  }
}

/** Is a period complete in the data? Monthly data covers a month with its one date. */
function complete(end: number, latest: number, monthly: boolean): boolean {
  if (!monthly) return latest >= end;
  const e = ymd(end), l = ymd(latest);
  return l.y > e.y || (l.y === e.y && l.m >= e.m);
}

/** A period placed on a date column, with the plain-words note of what it was read as. */
export function placePeriod(p: PeriodSaid, date: DateFacts, fiscalStart = 1, today = Math.floor((Date.now() - Date.UTC(1899, 11, 30)) / 86400000)): Period | { problem: string } {
  const latest = date.latest !== undefined ? Math.min(Math.floor(date.latest), today) : today;
  const monthly = !!date.monthly;
  const L = ymd(latest);
  const range = (a: number, b: number) => `${showDate(a)} to ${showDate(b)}`;
  const anchorNote = date.latest !== undefined && date.latest <= today ? `the latest date in ${date.name} is ${showDate(latest)}` : `counted back from today, ${showDate(latest)}`;
  if (p.kind === 'fixed') {
    const yr = (y: number) => (y || L.y);
    let fy = yr(p.from[0]), ty = yr(p.to[0]);
    if (!p.from[0] && p.to[0]) fy = p.from[1] > p.to[1] ? ty - 1 : ty;
    // "Q2" with no year: the latest one the data has
    if (!p.from[0] && !p.to[0] && serial(fy, p.from[1], 1) > latest) { fy--; ty--; }
    const from = serial(fy, p.from[1], 1), to = monthEnd(ty, p.to[1]);
    if (to < from) return { problem: `"${p.said}" ends before it starts.` };
    const yearNote = !p.from[0] && !p.to[0] ? `"${p.said.trim()}" has no year, so ${fy} was used (${anchorNote}).` : undefined;
    if (p.op === 'gte') return { op: 'gte', from, to: from, said: p.said, note: yearNote };
    if (p.op === 'gt') return { op: 'gt', from: to + 0.99999, to: to + 0.99999, said: p.said, note: yearNote };
    if (p.op === 'lt') return { op: 'lt', from, to: from, said: p.said, note: yearNote };
    const partial = to > latest && from <= latest && !complete(to, latest, monthly);
    const fiscalNote = p.fiscal && fiscalStart > 1 ? `FY${ty} runs ${range(from, to)} (the fiscal year starts in ${MONTHS[fiscalStart - 1][0].toUpperCase()}${MONTHS[fiscalStart - 1].slice(1)}).` : undefined;
    const note = [yearNote, fiscalNote, partial ? `The data stops on ${showDate(latest)}, so this period is not complete yet.` : undefined].filter(Boolean).join(' ') || undefined;
    return { op: 'between', from, to: to + 0.99999, said: p.said, note };
  }
  if (p.kind === 'this') {
    const [from, to] = unitRange(p.unit, L.y, L.m, L.d, fiscalStart);
    if (p.toDate) return { op: 'between', from, to: latest + 0.99999, said: p.said, note: `${cap(p.said)} is ${range(from, latest)}: ${anchorNote}.` };
    const partial = !complete(to, latest, monthly);
    return { op: 'between', from, to: to + 0.99999, said: p.said, note: `"${p.said.trim()}" is ${range(from, to)}: ${anchorNote}${partial ? ', so it is not complete yet' : ''}.` };
  }
  // last N days / weeks: a rolling window ending on the anchor
  if (p.unit === 'day' && p.n) return { op: 'between', from: latest - p.n + 1, to: latest + 0.99999, said: p.said, note: `"${p.said.trim()}" is ${range(latest - p.n + 1, latest)}: ${anchorNote}.` };
  if (p.unit === 'week' && p.n) return { op: 'between', from: latest - p.n * 7 + 1, to: latest + 0.99999, said: p.said, note: `"${p.said.trim()}" is ${range(latest - p.n * 7 + 1, latest)}: ${anchorNote}.` };
  // last month / quarter / year (or the last N of them): whole periods, the latest one the data covers in full
  const n = p.n ?? 1;
  let [cs, ce] = unitRange(p.unit, L.y, L.m, L.d, fiscalStart);
  const cur = complete(ce, latest, monthly);
  if (!cur) { const prev = ymd(cs - 1); [cs, ce] = unitRange(p.unit, prev.y, prev.m, prev.d, fiscalStart); }
  let from = cs;
  for (let k = 1; k < n; k++) { const prev = ymd(from - 1); from = unitRange(p.unit, prev.y, prev.m, prev.d, fiscalStart)[0]; }
  const why = `${anchorNote}${cur ? '' : `, and the ${p.unit} it falls in is not complete, so it was left out`}`;
  return { op: 'between', from, to: ce + 0.99999, said: p.said, note: `"${p.said.trim()}" is read as ${range(from, ce)}: ${why}.` };
}

const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);

/** Facts for a date column from its values (numbers are date serials). */
export function dateFacts(name: string, values: ArrayLike<unknown>, limit = 200000): DateFacts {
  let latest: number | undefined, earliest: number | undefined, monthly = true, seen = 0;
  for (let i = 0; i < values.length && seen < limit; i++) {
    const v = values[i];
    if (typeof v !== 'number' || !Number.isFinite(v) || v < 1) continue;
    seen++;
    if (latest === undefined || v > latest) latest = v;
    if (earliest === undefined || v < earliest) earliest = v;
    if (monthly && ymd(v).d !== 1) monthly = false;
  }
  return { name, latest, earliest, monthly: seen > 1 && monthly };
}
