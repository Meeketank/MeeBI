// What a blank cell means. A blank is rarely just "missing": a blank leaving date
// means the employee is still working here, a blank bonus usually means no bonus,
// a blank postcode outside one country means the field does not apply there, and a
// blank manager on one row is the person at the top. Each column with blanks gets
// one reading, the evidence for it taken from the rows themselves, how sure MeeBI
// is, and how the blanks are treated in answers. Nothing here depends on a heading
// list for one dataset: names only hint, and every reading is checked against the
// other columns before it is used.

import { quantile, list, fmtNum, fmtPct, type Col, type Frame } from './frame';
import { serialToParts } from '../values';

export type BlankKind =
  | 'ongoing'        // an end date that has not happened yet (still employed, not shipped yet)
  | 'goesWith'       // blank on the same rows as another column whose blanks are explained
  | 'notApplicable'  // only filled for some groups (Postcode only for one territory)
  | 'topLevel'       // a manager or parent left blank for the top of the tree
  | 'tooRecent'      // the newest rows have not been given a value yet
  | 'zero'           // an amount or count that is blank when there is none
  | 'no'             // a marker column: only one value is ever written, blank is the other
  | 'sameAsAbove'    // a report that writes each label once per block
  | 'notGiven'       // an optional detail (middle name, second phone, remarks)
  | 'missing';       // genuinely missing values

export interface BlankMeaning {
  column: string;
  col: Col;
  blanks: number;
  rows: number;
  /** what the rows are, in words (employees, orders, rows) */
  noun: string;
  kind: BlankKind;
  /** the reading in a few words: "still working here", "no bonus (0)", "not applicable" */
  meaning: string;
  /** one or two sentences: what a blank means and why MeeBI reads it that way */
  why: string;
  /** the checks behind the reading */
  evidence: string[];
  confidence: 'high' | 'medium' | 'low';
  /** how the blanks are treated */
  treat: string;
  /** words people use for the blank rows ("still working", "not shipped yet") */
  says: string[];
  /** rows whose blank looks wrong for the reading (a resigned employee with no leaving date) */
  odd?: { count: number; note: string };
}

const isDate = (c: Col) => c.p.type === 'date' || c.p.role === 'date';
const n0 = (x: number) => fmtNum(x, 0);
const pct = (k: number, n: number) => fmtPct(n ? k / n : NaN, 0);
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const dayLabel = (s: number) => { const p = serialToParts(Math.floor(s)); return `${p.d} ${MONTHS[p.m - 1]} ${p.y}`; };

// ── what an end date is the end of ────────────────────────────────────────

interface EndSense { re: RegExp; meaning: string; says: string[]; treat: string; filledWord: string }
const END_SENSES: EndSense[] = [
  { re: /leav|exit|terminat|resign|separat|reliev|last\s*working|\bleft\b|\bdol\b|attrit|quit/i, meaning: 'still working here', says: ['still working', 'still employed', 'currently working', 'current employees', 'current staff', 'active employees', 'active staff', 'not left', 'have not left', 'havent left', 'not yet left', 'still with', 'still here', 'existing employees', 'present employees', 'on the rolls', 'on roll', 'on payroll'], treat: 'counted as current staff, not leavers, in headcount and attrition', filledWord: 'left' },
  { re: /retire/i, meaning: 'not retired yet', says: ['not retired', 'yet to retire'], treat: 'kept blank and read as not retired, not as missing data', filledWord: 'retired' },
  { re: /churn|cancel+ation|unsubscrib|lapsed?|subscription\s*end|contract\s*end|end\s*of\s*contract/i, meaning: 'still active', says: ['still active', 'not churned', 'not cancelled', 'active customers', 'active subscribers', 'still subscribed', 'current customers'], treat: 'kept blank and read as still active, not as missing data', filledWord: 'ended' },
  { re: /\bship|dispatch/i, meaning: 'not shipped yet', says: ['not shipped', 'not yet shipped', 'yet to ship', 'yet to be shipped', 'unshipped', 'pending shipment', 'awaiting shipment', 'not dispatched'], treat: 'kept blank and read as not shipped yet, not as missing data', filledWord: 'shipped' },
  { re: /deliver|arriv|received\s*on|receipt\s*date|grn/i, meaning: 'not delivered yet', says: ['not delivered', 'not yet delivered', 'yet to be delivered', 'undelivered', 'pending delivery', 'in transit', 'not received', 'not arrived'], treat: 'kept blank and read as not delivered yet, not as missing data', filledWord: 'delivered' },
  { re: /paid|payment|settle|clear(ed|ance)|realis|realiz/i, meaning: 'not paid yet', says: ['not paid', 'unpaid', 'not yet paid', 'pending payment', 'outstanding', 'yet to be paid', 'not settled', 'due'], treat: 'kept blank and read as unpaid, not as missing data', filledWord: 'paid' },
  { re: /resol|clos(e|ed|ing|ure)\b|complet|finish|\bdone\b|\bfix(ed)?\b|\bend(ed)?\b|went\s*live|go\s*live|handover/i, meaning: 'still open', says: ['still open', 'open', 'not closed', 'not resolved', 'unresolved', 'not completed', 'incomplete', 'pending', 'in progress', 'ongoing', 'not finished', 'yet to close', 'not done'], treat: 'kept blank and read as open, not as missing data', filledWord: 'closed' },
  { re: /discharg/i, meaning: 'still admitted', says: ['still admitted', 'not discharged', 'in patient', 'inpatient'], treat: 'kept blank and read as still admitted, not as missing data', filledWord: 'discharged' },
  { re: /return/i, meaning: 'not returned', says: ['not returned', 'yet to return', 'outstanding'], treat: 'kept blank and read as not returned, not as missing data', filledWord: 'returned' },
  { re: /expir|valid\s*(till|until|to)|renew/i, meaning: 'open-ended (no end date)', says: ['open ended', 'no expiry', 'never expires', 'not expired'], treat: 'kept blank and read as still valid, not as missing data', filledWord: 'expire' },
  { re: /approv|sign(ed)?\s*(off|on)|accept/i, meaning: 'not approved yet', says: ['not approved', 'pending approval', 'awaiting approval', 'unapproved'], treat: 'kept blank and read as pending approval, not as missing data', filledWord: 'approved' },
];
const START = /start|begin|join|hire|\bdoj\b|onboard|open(ed)?|creat|raised|logged|order|booked|request|admi(t|ssion)|enrol|sign\s*up|signup|subscri|issue|purchase|invoice|received|reported|registered|submitted|posted|date\s*of\s*birth|dob/i;
const PROCESS_FILLED = /resign|left|exit|terminat|separat|inactive|former|ex[\s-]?employee|attrit|closed|resolved|done|completed|complete|shipped|delivered|paid|settled|churn|cancel|discharged|returned|expired|retired|finished|yes|true|1/i;
const PROCESS_OPEN = /active|current|employed|working|open|pending|in\s*progress|ongoing|new|unpaid|due|outstanding|not\s|in\s*transit|processing|awaiting|admitted|no\b|false|0/i;

function endSense(c: Col): EndSense | null {
  if (!isDate(c) && !/date|\bon$|time|year|month|dt\b|\bdol\b/i.test(c.name)) return null;
  if (/birth|dob|due|target|expected|planned|deadline|eta|promised|committed|sla|estimat/i.test(c.name)) return null;
  for (const s of END_SENSES) if (s.re.test(c.name)) return s;
  return null;
}

// ── helpers ───────────────────────────────────────────────────────────────

function blankMask(f: Frame, c: Col): Uint8Array {
  const t = f.txt(c), out = new Uint8Array(f.n);
  for (let i = 0; i < f.n; i++) if (!t[i]) out[i] = 1;
  return out;
}

/** Is this column a group to look across (a status, a department, a yes/no)? */
const groupish = (c: Col) => !c.virtual && (c.p.role === 'category' || c.p.role === 'bucket' || c.p.role === 'flag' || !!c.p.binary || (c.p.role === 'constant' && c.p.distinct === 1)) && c.p.distinct >= 1 && c.p.distinct <= 60;

/** For each value of `g`, how many rows and how many of them are blank in the mask. */
function blanksBy(f: Frame, g: Col, mask: Uint8Array): Map<string, [number, number]> {
  const t = f.txt(g), by = new Map<string, [number, number]>();
  for (let i = 0; i < f.n; i++) { const k = t[i]; let e = by.get(k); if (!e) by.set(k, e = [0, 0]); e[0]++; if (mask[i]) e[1]++; }
  return by;
}

/** A status-like column whose values line up with blank and filled rows (Status = Active where the leaving date is blank). */
function agreeing(f: Frame, c: Col, mask: Uint8Array, blanks: number): { g: Col; blankValue: string; agree: number; filledValue: string; filledAgree: number; odd: [string, number][] } | null {
  let best: ReturnType<typeof agreeing> = null, bestScore = 0;
  const filled = f.n - blanks;
  for (const g of f.sheetCols) {
    if (g === c || !groupish(g) || g.p.distinct > 12) continue;
    const by = blanksBy(f, g, mask);
    // the value most of the blank rows carry, and the value most of the filled rows carry
    const vals = [...by.entries()].filter(([k]) => k);
    if (vals.length < 2) continue;
    const byBlank = vals.slice().sort((a, b) => b[1][1] - a[1][1]);
    const byFilled = vals.slice().sort((a, b) => (b[1][0] - b[1][1]) - (a[1][0] - a[1][1]));
    const [bv, [, bAgree]] = byBlank[0];
    const fv = byFilled[0][0];
    if (bv === fv) continue;
    // the filled rows can carry several values (Resigned, Terminated): count everything except the blank rows' value
    let fAgree = 0; for (const [k, [n, b]] of vals) if (k !== bv) fAgree += n - b;
    const s = (blanks ? bAgree / blanks : 0) + (filled ? fAgree / filled : 0);
    if (s > bestScore && bAgree >= blanks * 0.85 && fAgree >= filled * 0.85) {
      bestScore = s;
      const odd = vals.filter(([k, [, b]]) => k !== bv && b > 0).map(([k, [, b]]) => [k, b] as [string, number]).sort((a, b) => b[1] - a[1]);
      best = { g, blankValue: bv, agree: bAgree, filledValue: fv, filledAgree: fAgree, odd };
    }
  }
  return best;
}

/** The value groups that decide whether the column is filled (Postcode only for North). */
function decidedBy(f: Frame, c: Col, mask: Uint8Array): { g: Col; filled: string[]; blank: string[] } | null {
  let best: { g: Col; filled: string[]; blank: string[] } | null = null;
  for (const g of f.sheetCols) {
    if (g === c || !groupish(g) || g.p.distinct < 2) continue;
    const by = blanksBy(f, g, mask);
    let covered = 0;
    const filled: string[] = [], blank: string[] = [];
    for (const [k, [n, b]] of by) {
      if (b <= n * 0.01) { filled.push(k || '(blank)'); covered += n; }
      else if (b >= n * 0.99) { blank.push(k || '(blank)'); covered += n; }
    }
    if (covered < f.n * 0.99 || !filled.length || !blank.length) continue;
    if (!best || filled.length + blank.length < best.filled.length + best.blank.length) best = { g, filled, blank };
  }
  return best;
}

/** Another date the column follows: filled on the blank rows, and never after the column where both are filled. */
function startFor(f: Frame, c: Col, mask: Uint8Array, blanks: number): Col | null {
  const cv = f.num(c);
  let best: Col | null = null, bestScore = -1;
  for (const s of f.sheetCols) {
    if (s === c || !isDate(s) || /birth|dob/i.test(s.name)) continue;
    const sv = f.num(s);
    let onBlank = 0, both = 0, inOrder = 0;
    for (let i = 0; i < f.n; i++) {
      if (mask[i]) { if (isFinite(sv[i])) onBlank++; continue; }
      if (isFinite(sv[i]) && isFinite(cv[i])) { both++; if (cv[i] >= sv[i]) inOrder++; }
    }
    if (onBlank < blanks * 0.95 || (both && inOrder < both * 0.95)) continue;
    const score = (START.test(s.name) ? 2 : 0) + onBlank / Math.max(1, blanks) + (both ? inOrder / both : 0);
    if (score > bestScore) { bestScore = score; best = s; }
  }
  return best;
}

// ── one column ────────────────────────────────────────────────────────────

const OPTIONAL_AMOUNT = /bonus|commission|incentive|discount|rebate|overtime|\bot\b|returns?\b|refund|penalt|\bfine\b|tips?\b|allowance|claim|reimburs|deduct|arrear|absen|leaves?\s*(taken|days)|late|defect|complaint|cancel|extra|award|referral|loan|advance|overdue|outstanding|backorder|damage|scrap|waste|wastage|reject|dispute|warrant|promo|coupon|cashback|voucher|gift|donation|fees?\s*waived|stock\s*option|esop|dividend|arrears|shortage|excess/i;
const MARKER_YES = /^(yes|y|true|1|x|✓|✔|☑|done|ok|tick|checked|present|p)$/i;
const OPTIONAL_DETAIL = /middle\s*name|second\s*name|maiden|nick\s*name|suffix|prefix|salutation|address\s*(line\s*)?(2|3|ii)|apartment|apt|suite|landmark|alternat|secondary|other\s*(phone|email|contact)|second(ary)?\s*(phone|email|mobile)|fax|website|web\s*site|linkedin|twitter|social|remark|comment|note|description|feedback|reason|explanation|observation|instruction|spouse|emergency|guardian|nominee|referr(ed|al)\s*by|referrer|coupon|promo\s*code|po\s*box|company\s*name|apartment|unit\s*no/i;
const MANAGER = /manager|supervisor|reports?\s*to|reporting|team\s*lead|parent|boss|lead\b|head\b|superior|line\s*manager|mentor/i;

function readColumn(f: Frame, c: Col, today: number): BlankMeaning | null {
  const mask = blankMask(f, c);
  let blanks = 0; for (let i = 0; i < f.n; i++) blanks += mask[i];
  if (!blanks || blanks === f.n) return null;
  const filled = f.n - blanks;
  const rows = f.profile.subject.one !== 'row' ? f.profile.subject.many : 'rows';
  const row = f.profile.subject.one !== 'row' ? f.profile.subject.one : 'row';
  const mk = (kind: BlankKind, meaning: string, why: string, evidence: string[], confidence: BlankMeaning['confidence'], treat: string, says: string[] = []): BlankMeaning =>
    ({ column: c.name, col: c, blanks, rows: f.n, noun: rows, kind, meaning, why, evidence, confidence, treat, says });
  const share = `${n0(blanks)} of ${n0(f.n)} ${rows} (${pct(blanks, f.n)})`;

  // 1. an end date that has not happened yet
  const sense = endSense(c);
  if (sense) {
    const start = startFor(f, c, mask, blanks);
    const ag = agreeing(f, c, mask, blanks);
    const ev: string[] = [];
    if (start) ev.push(`${start.name} is filled on ${blanks === 1 ? 'that row' : `all ${n0(blanks)} of these ${rows}`}, so they did start; ${c.name} never comes before ${start.name} where both are filled.`);
    if (ag) ev.push(`${ag.g.name} agrees: ${n0(ag.agree)} of the ${n0(blanks)} blank ${rows} say "${ag.blankValue}", while ${n0(ag.filledAgree)} of the ${n0(filled)} ${rows} with a date say something else (mostly "${ag.filledValue}").`);
    const nums = f.num(c);
    let latest = -Infinity; for (let i = 0; i < f.n; i++) if (isFinite(nums[i]) && nums[i] > latest) latest = nums[i];
    if (isFinite(latest) && isDate(c)) ev.push(`The filled dates run up to ${dayLabel(latest)}${latest > today ? ' (some are in the future: notices already given)' : ''}; a blank means no such date yet.`);
    const m = mk('ongoing', sense.meaning,
      `${c.name} is blank on ${share}. A blank here means the ${row} is ${sense.meaning}: the event that would fill it has not happened.`,
      ev, start || ag ? 'high' : 'medium', sense.treat, sense.says);
    if (!start && !ag) m.evidence.push(`Read from the heading: ${c.name} records when a ${row} ${sense.filledWord}, so a ${row} that has not ${sense.filledWord} has nothing to put here.`);
    // blank rows whose status says the event did happen are more likely missing dates
    if (ag && ag.odd.length) {
      const oddN = ag.odd.reduce((s, [, k]) => s + k, 0);
      if (oddN) m.odd = { count: oddN, note: `${n0(oddN)} blank ${oddN === 1 ? row : rows} ${oddN === 1 ? 'says' : 'say'} ${list(ag.odd.slice(0, 3).map(([k]) => `"${k}"`), 'or')} in ${ag.g.name}, so ${oddN === 1 ? 'that date is' : 'those dates are'} probably missing rather than not happened yet.` };
    } else if (!ag) {
      // a status column that marks rows as done although the date is blank
      for (const g of f.sheetCols) {
        if (g === c || !groupish(g) || g.p.distinct > 12) continue;
        const t = f.txt(g);
        let odd = 0; const seen = new Map<string, number>();
        for (let i = 0; i < f.n; i++) if (mask[i] && t[i] && PROCESS_FILLED.test(t[i]) && !PROCESS_OPEN.test(t[i]) && !/^(1|yes|y|true)$/i.test(t[i])) { odd++; seen.set(t[i], (seen.get(t[i]) ?? 0) + 1); }
        if (odd && odd < blanks * 0.5) { m.odd = { count: odd, note: `${n0(odd)} blank ${odd === 1 ? row : rows} ${odd === 1 ? 'says' : 'say'} ${list([...seen.keys()].slice(0, 3).map(k => `"${k}"`), 'or')} in ${g.name}, so ${odd === 1 ? 'that date is' : 'those dates are'} probably missing.` }; break; }
      }
    }
    return m;
  }

  // 2. the top of a hierarchy: a manager left blank for the person at the top
  if (MANAGER.test(c.name) && blanks <= Math.max(3, f.n * 0.02) && c.p.role !== 'measure') {
    const names = new Set(f.txt(c).filter(Boolean).map(s => s.toLowerCase()));
    const own = f.sheetCols.find(k => k !== c && (k.p.role === 'id' || k.p.role === 'entity') && !MANAGER.test(k.name) && f.txt(k).filter(Boolean).some(v => names.has(v.toLowerCase())));
    const tops: string[] = [];
    if (own) { const t = f.txt(own); for (let i = 0; i < f.n; i++) if (mask[i] && t[i]) tops.push(t[i]); }
    const managesOthers = own ? tops.filter(v => names.has(v.toLowerCase())) : [];
    return mk('topLevel', 'the top of the hierarchy (reports to no one)',
      `${c.name} is blank on only ${share}. ${blanks === 1 ? 'That row is' : 'Those rows are'} most likely the top of the reporting line${tops.length ? ` (${list(tops.slice(0, 3))})` : ''}, who ${blanks === 1 ? 'has' : 'have'} no one above.`,
      managesOthers.length ? [`${list(managesOthers.slice(0, 3))} ${managesOthers.length === 1 ? 'appears' : 'appear'} as ${c.name} for other ${rows}, so ${managesOthers.length === 1 ? 'they manage' : 'they manage'} people but report to no one.`] : [`Only ${n0(blanks)} blank${blanks === 1 ? '' : 's'}: too few to be a data-entry gap.`],
      managesOthers.length ? 'high' : 'medium', 'kept as the top of the tree, not counted as missing', ['top level', 'reports to no one', 'no manager']);
  }

  // 3a. a report that writes each label once per block
  const above = sameAsAbove(f, c, mask);
  if (above) {
    return mk('sameAsAbove', 'same as the row above',
      `${c.name} is blank on ${share}, and every blank sits under a filled cell in a block: the report writes each ${spokenName(c)} once and leaves the rows below it empty. A blank means "same as above".`,
      [`The first row is filled, and ${pct(above.changes, above.filled)} of the filled cells start a new value, so each filled cell opens a block.`],
      'medium', `means the ${spokenName(c)} written above it; use Fill Down to write it in before grouping`, ['same as above']);
  }

  // 3. only filled for some groups
  const dec = decidedBy(f, c, mask);
  if (dec) {
    const g = dec.g;
    const leftFlag = /attrition|status|left|leav|exit|active|employ/i.test(g.name);
    const fl = dec.filled.length <= dec.blank.length;
    const showF = list(dec.filled.slice(0, 4).map(v => `"${v}"`)) + (dec.filled.length > 4 ? ` and ${dec.filled.length - 4} more` : '');
    const showB = list(dec.blank.slice(0, 4).map(v => `"${v}"`), 'or') + (dec.blank.length > 4 ? ` and ${dec.blank.length - 4} more` : '');
    return mk('notApplicable', dec.blank.length <= 3 ? `not applicable where ${g.name} is ${list(dec.blank, 'or')}` : `not applicable (only recorded for ${g.name} ${list(dec.filled.slice(0, 3), 'or')}${dec.filled.length > 3 ? ' and a few more' : ''})`,
      `${c.name} is blank on ${share}, and only where ${g.name} is ${showB}. ${fl ? `It is filled for ${showF} only` : `Every ${row} with ${g.name} ${showF} has it filled`}, so a blank means the field does not apply to that ${row}${leftFlag ? ' (for example, there is nothing to record for someone who has not left)' : ''}, not that someone forgot it.`,
      [`Every ${row} where ${g.name} is ${showB} is blank, and every ${row} where it is ${showF} is filled.`],
      'high', 'kept blank and left out of averages; not treated as missing data', [`not applicable`]);
  }

  // 4. the newest rows have not been given a value yet
  const recent = tooRecent(f, c, mask, blanks);
  if (recent) {
    const rated = /rating|perform|apprais|review|score|kpi|grade|feedback|evaluat|nps|csat/i.test(c.name);
    const word = rated ? `not rated yet (${rows} too new to have been reviewed)` : 'not recorded yet (the newest rows)';
    return mk('tooRecent', word,
      `${c.name} is blank on ${share}, and ${pct(recent.after, blanks)} of those blanks are on ${rows} dated ${recent.when} or later by ${recent.d.name}, against ${pct(recent.base, f.n)} of all ${rows}. The value simply has not been given yet${rated ? ': they joined too recently to be rated' : ''}.`,
      [`Blank ${rows} have a median ${recent.d.name} of ${recent.blankMid}, against ${recent.filledMid} for filled ${rows}.`],
      recent.after >= blanks * 0.9 ? 'high' : 'medium', 'left out of averages and comparisons until a value is given', rated ? ['not rated', 'not yet rated', 'unrated', 'no rating yet'] : ['not recorded yet']);
  }

  // 5. an amount or count that is blank when there is none
  if (c.p.role === 'measure' || c.p.type === 'number') {
    const v = f.num(c);
    let zeros = 0, negs = 0, lo = Infinity;
    for (let i = 0; i < f.n; i++) if (!mask[i] && isFinite(v[i])) { if (v[i] === 0) zeros++; if (v[i] < 0) negs++; if (v[i] < lo) lo = v[i]; }
    const optional = OPTIONAL_AMOUNT.test(c.name);
    const countLike = optional || (c.p.kind === 'quantity' && !/price|rate|salary|pay|cost|amount|value|age|score|rating/i.test(c.name));
    if (!zeros && !negs && countLike && (optional || blanks >= f.n * 0.1)) {
      const what = c.name.trim();
      return mk('zero', `0 (no ${what.toLowerCase()})`,
        `${c.name} is blank on ${share}. No ${row} has a 0 written in it and the smallest filled value is ${fmtNum(lo)}, so a blank is how "none" was recorded: those ${rows} had no ${what.toLowerCase()}.`,
        [`0 never appears among the ${n0(filled)} filled values${optional ? `, and ${what} is something many ${rows} do not have` : ''}.`],
        optional ? 'high' : 'medium', `totals are the same either way; an average of ${c.name} covers only the ${n0(filled)} ${filled === 1 ? row : rows} that have one, so count blanks as 0 for an average per ${row}`, ['none', 'zero', `no ${what.toLowerCase()}`]);
    }
    if (zeros) {
      const m = missing(f, c, mask, blanks, share, row, rows);
      m.evidence.unshift(`0 is written on ${n0(zeros)} ${zeros === 1 ? row : rows}, so a blank is not a 0: the value is unknown.`);
      return m;
    }
  }

  // 6. a marker column: only one value is ever written
  const vals = new Set(f.txt(c).filter(Boolean).map(s => s.toLowerCase()));
  if (vals.size === 1 && f.n >= 5) {
    const only = f.txt(c).find(Boolean)!;
    const yes = MARKER_YES.test(only);
    return mk('no', yes ? 'No' : `not ${only}`,
      `${c.name} only ever holds "${only}" (${n0(filled)} ${filled === 1 ? row : rows}); the other ${n0(blanks)} are blank. It is a tick-box: a blank means ${yes ? '"No"' : `the ${row} is not ${only}`}.`,
      [`One value is written and nothing else, so the column marks the ${rows} it applies to.`],
      'high', `read as ${yes ? 'No' : `not ${only}`}, so the share of "${only}" is ${n0(filled)} out of all ${n0(f.n)} ${rows}`, yes ? ['no', `not ${spokenName(c)}`] : [`not ${only.toLowerCase()}`]);
  }

  // 8. an optional detail
  if (OPTIONAL_DETAIL.test(c.name)) {
    return mk('notGiven', 'not given (an optional detail)',
      `${c.name} is blank on ${share}. It is an optional detail that is only written when there is something to say, so a blank means none was given.`,
      [`${c.name} is the kind of field forms leave optional.`],
      'medium', 'left blank; it does not affect counts or totals', ['not given', 'none given']);
  }

  return missing(f, c, mask, blanks, share, row, rows);
}

function spokenName(c: Col): string { return c.name.trim().replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase(); }

function missing(f: Frame, c: Col, mask: Uint8Array, blanks: number, share: string, row: string, rows: string): BlankMeaning {
  // are the blanks bunched in one group (a source, an office), or spread evenly?
  let bunch: { g: Col; k: string; inK: number; rate: number } | null = null;
  const overall = blanks / f.n;
  for (const g of f.sheetCols) {
    if (g === c || !groupish(g) || g.p.distinct < 2 || g.p.distinct > 30) continue;
    for (const [k, [n, b]] of blanksBy(f, g, mask)) {
      if (!k || n < 5) continue;
      if (b >= blanks * 0.5 && b / n >= overall * 2.5 && (!bunch || b / n > bunch.rate)) bunch = { g, k, inK: b, rate: b / n };
    }
  }
  const few = blanks <= Math.max(2, f.n * 0.01);
  const why = bunch
    ? `${c.name} is blank on ${share}. Nothing else in the data explains them, but ${pct(bunch.inK, blanks)} of the blanks come from ${bunch.g.name} "${bunch.k}" (${pct(bunch.inK, Math.round(bunch.inK / bunch.rate))} of those ${rows} are blank), so it looks like a recording gap there rather than a meaning.`
    : `${c.name} is blank on ${share}. No other column explains them and they are spread across the data, so they are genuinely missing values${few ? ' (only a handful, likely typing slips)' : ''}.`;
  const treat = c.p.role === 'measure' || c.p.type === 'number'
    ? 'left out of totals and averages (not read as 0); counted as unknown'
    : 'shown as "(blank)" and counted as unknown';
  return { column: c.name, col: c, blanks, rows: f.n, noun: rows, kind: 'missing', meaning: bunch ? `missing (mostly from ${bunch.g.name} ${bunch.k})` : 'missing (not recorded)', why, evidence: bunch ? [`Blank rate in ${bunch.g.name} "${bunch.k}" is ${fmtPct(bunch.rate, 0)}, against ${fmtPct(overall, 0)} overall.`] : [`Blank rate is about the same in every group checked.`], confidence: few || bunch ? 'medium' : 'low', treat, says: ['missing', 'unknown'] };
}

function tooRecent(f: Frame, c: Col, mask: Uint8Array, blanks: number): { d: Col; after: number; base: number; when: string; blankMid: string; filledMid: string } | null {
  if (blanks < 3) return null;
  for (const d of f.sheetCols) {
    if (d === c || !isDate(d) || /birth|dob|due|target|expected|deadline|planned/i.test(d.name) || endSense(d)) continue;
    const v = f.num(d);
    const all: number[] = [], bl: number[] = [], fl: number[] = [];
    for (let i = 0; i < f.n; i++) if (isFinite(v[i])) { all.push(v[i]); (mask[i] ? bl : fl).push(v[i]); }
    if (all.length < f.n * 0.9 || bl.length < blanks * 0.9 || fl.length < 5) continue;
    all.sort((a, b) => a - b); bl.sort((a, b) => a - b); fl.sort((a, b) => a - b);
    const cut = quantile(all, Math.max(0.5, 1 - (blanks / f.n) * 1.5));
    let after = 0; for (const x of bl) if (x >= cut) after++;
    let base = 0; for (const x of all) if (x >= cut) base++;
    let filledAfter = 0; for (const x of fl) if (x >= cut) filledAfter++;
    // most blanks are new rows, and most new rows are blank
    if (after >= bl.length * 0.8 && base <= f.n * 0.5 && filledAfter <= fl.length * 0.15) return { d, after, base, when: dayLabel(cut), blankMid: dayLabel(quantile(bl, 0.5)), filledMid: dayLabel(quantile(fl, 0.5)) };
  }
  return null;
}

function sameAsAbove(f: Frame, c: Col, mask: Uint8Array): { changes: number; filled: number } | null {
  if (isDate(c) || c.p.type === 'number' || c.p.role === 'measure' || c.p.role === 'id' || mask[0]) return null;
  const t = f.txt(c);
  let filled = 0, changes = 0, prev = '';
  for (let i = 0; i < f.n; i++) { if (mask[i]) continue; filled++; if (t[i] !== prev) changes++; prev = t[i]; }
  const blanks = f.n - filled;
  // each filled cell starts a block, the blanks are the rest of the block, and blocks repeat values only rarely
  if (blanks < f.n * 0.3 || changes < filled * 0.95 || filled < 3) return null;
  // the label would repeat if written out: fewer different values than blocks or than rows
  const distinct = new Set(t.filter(Boolean)).size;
  if (distinct > f.n * 0.5) return null;
  return { changes, filled };
}

// ── every column of a table ───────────────────────────────────────────────

const CACHE = new WeakMap<object, BlankMeaning[]>();

/** What the blanks in each column mean, most blanks first. Columns with no blanks are left out. */
export function blankMeanings(f: Frame, today = Math.floor((Date.now() - Date.UTC(1899, 11, 30)) / 86400000)): BlankMeaning[] {
  const hit = CACHE.get(f.profile);
  if (hit && hit.every(m => f.cols.includes(m.col))) return hit;
  const out: BlankMeaning[] = [];
  for (const c of f.sheetCols) { const m = readColumn(f, c, today); if (m) out.push(m); }
  // columns blank on the same rows as an explained column share its reading (Exit Reason with Date of Leaving)
  const masks = new Map(out.map(m => [m, blankMask(f, m.col)]));
  for (const m of out) {
    if (m.kind === 'ongoing' || m.kind === 'topLevel' || m.kind === 'no') continue;
    const mm = masks.get(m)!;
    const lead = out.find(o => o !== m && o.kind === 'ongoing' && sameRows(mm, masks.get(o)!, f.n));
    if (!lead) continue;
    const row = f.profile.subject.one !== 'row' ? f.profile.subject.one : 'row';
    m.kind = 'goesWith';
    m.meaning = `${lead.meaning}, like ${lead.column}`;
    m.why = `${m.column} is blank on exactly the rows where ${lead.column} is blank (${n0(m.blanks)} ${m.blanks === 1 ? row : f.profile.subject.one !== 'row' ? f.profile.subject.many : 'rows'}). It belongs with ${lead.column}: it is blank because the ${row} is ${lead.meaning}.`;
    m.evidence = [`Blank on the same rows as ${lead.column}, and filled wherever ${lead.column} is filled.`, ...lead.evidence.slice(0, 1)];
    m.confidence = lead.confidence;
    m.treat = `not applicable for ${f.profile.subject.one !== 'row' ? f.profile.subject.many : 'rows'} that are ${lead.meaning}; not treated as missing data`;
    m.says = lead.says;
  }
  out.sort((a, b) => b.blanks - a.blanks);
  CACHE.set(f.profile, out);
  return out;
}

function sameRows(a: Uint8Array, b: Uint8Array, n: number): boolean {
  let both = 0, onlyA = 0, onlyB = 0;
  for (let i = 0; i < n; i++) { if (a[i] && b[i]) both++; else if (a[i]) onlyA++; else if (b[i]) onlyB++; }
  return both > 0 && onlyA <= both * 0.02 && onlyB <= both * 0.02;
}

/** The reading for one column, or null when it has no blanks. */
export function blankMeaningOf(f: Frame, c: Col): BlankMeaning | null {
  return blankMeanings(f).find(m => m.col === c || m.column === c.name) ?? null;
}

/** "the employee is still working here", "0 (no bonus)": what a blank means, as words after "a blank means". */
export function blankSays(m: BlankMeaning, row: string): string {
  return m.kind === 'ongoing' || m.kind === 'goesWith' || m.kind === 'tooRecent' || m.kind === 'topLevel' ? `the ${row} is ${m.meaning}` : m.meaning;
}

/** A short line for an answer that used a column with blanks: how its blanks were read. */
export function blankNote(m: BlankMeaning): string {
  const rows = m.rows;
  return `${m.column} is blank on ${n0(m.blanks)} of ${n0(rows)} ${m.noun} (${pct(m.blanks, rows)}). MeeBI reads a blank there as ${m.meaning}: ${m.treat}.`;
}
