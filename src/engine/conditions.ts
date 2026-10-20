// Reading which rows a sentence means, from the sentence's structure and the file's own
// headings and values, not from a list of fixed phrasings.
//
//   where the primary and secondary skills are both 'testing', excluding any records where
//   the primary skill family is 'qe++'
//
// reads as three conditions: Primary Skills is Testing, Secondary Skills is Testing and
// Primary Skills Family is not QE++. The sentence is cut into pieces (headings named loosely,
// values from the data or in quotes, numbers, comparison words, "and", "or", "both", and
// words that turn the next condition around like "except" or "excluding"), and the
// conditions are put together from the order the pieces come in. Macros and Ask both use it.

export type RowOp = 'any' | 'eq' | 'neq' | 'oneOf' | 'noneOf' | 'has' | 'hasNot' | 'gt' | 'gte' | 'lt' | 'lte' | 'between' | 'contains' | 'notContains' | 'begins' | 'ends' | 'blank' | 'notBlank';

export interface RowCond {
  /** the heading, as the data writes it (null when a value is not found in any column) */
  column: string | null;
  op: RowOp;
  /** one value, or several joined with "|" for oneOf / noneOf */
  value: string;
  value2?: string;
  /** the heading was not said but worked out (from a unit, or the only number column) */
  guessed?: boolean;
  /** for op "any": the conditions of which one must hold ("bill rate above 90 or location is Pune") */
  any?: RowCond[];
}

/** items: when cells hold lists ("Testing, Selenium, Java"), the separate items in them */
export interface ColumnInfo { name: string; numeric: boolean; values: string[]; items?: string[] }

/** How list cells are cut into items: commas, semicolons, pipes and line breaks. */
export const ITEM_SPLIT = /\s*[,;|\n]\s*/;

/** The separate items of a column whose cells hold lists, or undefined when its cells are single values. */
export function listItems(cells: Iterable<unknown>, cap = 3000): string[] | undefined {
  let text = 0, listy = 0;
  const items = new Set<string>();
  for (const v of cells) {
    if (typeof v !== 'string' || !v.trim()) continue;
    text++;
    const parts = v.split(ITEM_SPLIT).map(x => x.trim()).filter(Boolean);
    if (parts.length > 1) listy++;
    if (items.size < cap) for (const x of parts) if (x.length <= 60) items.add(x);
  }
  return listy >= 3 && listy >= text * 0.1 ? [...items] : undefined;
}

export interface ReadRows {
  conds: RowCond[];
  /** words that were neither a heading, a value, a comparison nor a filler word */
  leftovers: string[];
  /** headings named without a condition on them ("bill rate" in "who has the highest bill rate") */
  mentioned: string[];
  /** something was said that conditions joined by "and" can't hold ("either A or B is X") */
  unsupported?: string;
  /** a word that fits several headings and nothing settled which ("experience" for two experience columns) */
  unclear?: { word: string; columns: string[] };
}

// ── words ────────────────────────────────────────────────────────────────

const ABBR: Record<string, string[]> = {
  dept: ['department'], qty: ['quantity'], amt: ['amount'], no: ['number'], num: ['number'], nbr: ['number'], desc: ['description'], mgr: ['manager'],
  emp: ['employee'], empl: ['employee'], cust: ['customer'], prod: ['product'], cat: ['category'], addr: ['address'], tel: ['phone'], ph: ['phone'],
  dob: ['birth'], yr: ['year'], yrs: ['year'], mth: ['month'], loc: ['location'], cnt: ['count'], pct: ['percent'], val: ['value'], rev: ['revenue'],
  exp: ['experience', 'expense'], expr: ['experience'], inv: ['invoice'], ref: ['reference'], org: ['organisation', 'organization'], co: ['company'],
  acct: ['account'], acc: ['account'], bal: ['balance'], stat: ['status'], mob: ['mobile'], desig: ['designation'], sal: ['salary'], avg: ['average'],
  doj: ['joining'], tot: ['total'], ttl: ['total'], avail: ['available'], locn: ['location'], fam: ['family'], pri: ['primary'], prim: ['primary'], sk: ['skill'], dt: ['date'], hrs: ['hour'], dur: ['duration'], pos: ['position'], cty: ['city'], ctry: ['country'], br: ['bill', 'rate'], bu: ['business', 'unit'], sr: ['senior'], jr: ['junior'], mgmt: ['management'], tech: ['technology'],
};

const IRREGULAR_STEMS: Record<string, string> = {
  left: 'leave', leaving: 'leave', leaves: 'leave',
  did: 'do', done: 'do', doing: 'do', does: 'do',
  went: 'go', gone: 'go', going: 'go', goes: 'go',
  sold: 'sell', selling: 'sell', sells: 'sell',
  bought: 'buy', buying: 'buy', buys: 'buy',
  paid: 'pay', paying: 'pay', pays: 'pay',
  made: 'make', making: 'make', makes: 'make',
  lost: 'lose', losing: 'lose', loses: 'lose',
  grew: 'grow', grown: 'grow', growing: 'grow',
  took: 'take', taken: 'take', taking: 'take',
  gave: 'give', given: 'give', giving: 'give',
  spent: 'spend', spending: 'spend', spends: 'spend',
  built: 'build', building: 'build', builds: 'build',
  sent: 'send', sending: 'send', sends: 'send',
  held: 'hold', holding: 'hold', holds: 'hold',
  ran: 'run', running: 'run', runs: 'run',
  won: 'win', winning: 'win', wins: 'win',
  met: 'meet', meeting: 'meet', meets: 'meet',
  led: 'lead', leading: 'lead', leads: 'lead',
};

/** A rough word stem, so "skill" meets "Skills", "billing" meets "Bill" and "experienced" meets "Experience". */
export function stemWord(w: string): string {
  let s = w.toLowerCase();
  if (IRREGULAR_STEMS[s]) return IRREGULAR_STEMS[s];
  if (s.length > 4) s = s.replace(/(?:ies)$/, 'y').replace(/(?:ing|ed|es|er|ers)$/, '').replace(/s$/, '');
  if (s.length >= 4) s = s.replace(/e$/, '');
  return s;
}

/** "exp" for experience, "qty" for quantity, "yrs" for years: a known short form, or the first letters of a long word */
export function shortFor(a: string, b: string, prefixOk = true): boolean {
  if (ABBR[a]?.some(x => x === b || stemWord(x) === stemWord(b))) return true;
  return prefixOk && a.length >= 3 && b.length >= a.length + 3 && b.startsWith(a);
}

const words = (s: string) => s.toLowerCase().replace(/[^a-z0-9%+#.]+/g, ' ').replace(/(^|\s)\.+|\.+(\s|$)/g, ' ').trim().split(' ').filter(Boolean);

/** Heading words with short forms spelled out ("Total Exp (Yrs)" → total, experience/expense, year). */
function headingWords(h: string): string[][] {
  const ws = h.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim().split(' ').filter(Boolean);
  return ws.map(w => [w, ...(ABBR[w] ?? [])].map(stemWord));
}

/** Words that carry no meaning about which rows ("the", "records", "data"). */
const FILLER = new Set(('a an the all any every each only just me us my our i we you it its this that these those them they there their ' +
  'show give get find list see display want need would like please kindly can could will should shall must may might let lets ' +
  'row rows record records entry entries data line lines item items one ones lot lots set sets results result output ' +
  'people person persons everyone everybody anyone anybody someone somebody folks staff member members employee employees student students resource resources ' +
  'which who whom whose where wherein with having has have had are is was were be been being do does did of for from in on at by to ' +
  'containing contain contains holding hold holds including include includes filtered filter filtering matching match matches listing listed showing shown ' +
  'need needs needed wanted got get gets give put keep copy make create new sheet tab ' +
  'such so also too then just exactly value values field fields column columns sheet table here what how both either').split(' '));

/** Words between conditions that say the next condition starts ("where", "with", "whose"). */
const BREAK = new Set('where wherein whose with having who which that whom when if'.split(' '));

/** Words that turn the next condition around. */
const NEGATORS: string[][] = [
  ['excluding'], ['exclude'], ['excludes'], ['except'], ['except', 'for'], ['excepting'], ['but', 'not'], ['and', 'not'], ['not'], ['without'], ['other', 'than'],
  ['apart', 'from'], ['leaving', 'out'], ['leave', 'out'], ['ignoring'], ['ignore'], ['minus'], ['omitting'], ['omit'], ['skipping'], ['skip'], ['no'], ['none', 'of'],
  ['but', 'exclude'], ['but', 'excluding'], ['not', 'including'], ['outside'], ['outside', 'of'], ['besides'], ['barring'], ['save', 'for'], ['aside', 'from'], ['neither'], ['nor'], ['remove'], ['removing'], ['drop'], ['dropping'], ['filter', 'out'], ['filtering', 'out'],
];

type OpWord = { w: string[]; op: RowOp; num?: boolean };
const OPS: OpWord[] = [
  ...[['is', 'not', 'equal', 'to'], ['not', 'equal', 'to'], ['does', 'not', 'equal'], ['is', 'not'], ['are', 'not'], ['isnt'], ['arent'], ['was', 'not'], ['!='], ['<>'], ['is', 'other', 'than'], ['are', 'other', 'than']].map(w => ({ w, op: 'neq' as RowOp })),
  ...[['does', 'not', 'contain'], ['do', 'not', 'contain'], ['doesnt', 'contain'], ['dont', 'contain'], ['not', 'containing']].map(w => ({ w, op: 'notContains' as RowOp })),
  ...[['is', 'not', 'empty'], ['is', 'not', 'blank'], ['are', 'not', 'empty'], ['are', 'not', 'blank'], ['not', 'empty'], ['not', 'blank'], ['is', 'filled'], ['are', 'filled'], ['is', 'present'], ['has', 'a', 'value']].map(w => ({ w, op: 'notBlank' as RowOp })),
  ...[['is', 'empty'], ['is', 'blank'], ['is', 'missing'], ['are', 'empty'], ['are', 'blank'], ['are', 'missing'], ['empty'], ['blank'], ['missing']].map(w => ({ w, op: 'blank' as RowOp })),
  ...[['greater', 'than', 'or', 'equal', 'to'], ['more', 'than', 'or', 'equal', 'to'], ['at', 'least'], ['not', 'less', 'than'], ['no', 'less', 'than'], ['minimum', 'of'], ['min', 'of'], ['>='], ['≥'], ['or', 'more']].map(w => ({ w, op: 'gte' as RowOp, num: true })),
  ...[['less', 'than', 'or', 'equal', 'to'], ['at', 'most'], ['not', 'more', 'than'], ['no', 'more', 'than'], ['up', 'to'], ['maximum', 'of'], ['max', 'of'], ['<='], ['≤'], ['or', 'less'], ['or', 'fewer']].map(w => ({ w, op: 'lte' as RowOp, num: true })),
  ...[['greater', 'than'], ['more', 'than'], ['bigger', 'than'], ['higher', 'than'], ['larger', 'than'], ['longer', 'than'], ['older', 'than'], ['later', 'than'], ['above'], ['over'], ['exceeding'], ['exceeds'], ['exceed'], ['after'], ['>'], ['beyond']].map(w => ({ w, op: 'gt' as RowOp, num: true })),
  ...[['less', 'than'], ['fewer', 'than'], ['lower', 'than'], ['smaller', 'than'], ['shorter', 'than'], ['younger', 'than'], ['earlier', 'than'], ['below'], ['under'], ['before'], ['within'], ['<']].map(w => ({ w, op: 'lt' as RowOp, num: true })),
  ...[['between']].map(w => ({ w, op: 'between' as RowOp, num: true })),
  ...[['starts', 'with'], ['start', 'with'], ['starting', 'with'], ['begins', 'with'], ['begin', 'with'], ['beginning', 'with']].map(w => ({ w, op: 'begins' as RowOp })),
  ...[['ends', 'with'], ['end', 'with'], ['ending', 'with']].map(w => ({ w, op: 'ends' as RowOp })),
  ...[['contains'], ['contain'], ['containing'], ['includes'], ['including'], ['mentions'], ['mentioning'], ['like']].map(w => ({ w, op: 'contains' as RowOp })),
  ...[['is', 'equal', 'to'], ['equal', 'to'], ['equals'], ['are', 'both'], ['both', 'are'], ['is', 'both'], ['are', 'all'], ['all', 'are'], ['is', 'set', 'to'], ['set', 'to'], ['marked', 'as'], ['is', 'marked', 'as'], ['are', 'marked', 'as'],
    ['is', 'named'], ['are', 'named'], ['was', 'named'], ['is', 'called'], ['are', 'called'], ['was', 'called'], ['named'], ['called'], ['titled'], ['name', 'is'], ['name', 'as'], ['named', 'as'],
    ['is', 'in'], ['are', 'in'], ['is'], ['are'], ['was'], ['were'], ['='], ['=='], ['of'], ['as'], ['in'], ['at'], ['for'], ['has'], ['have'], ['having'], ['with'], ['equal']].map(w => ({ w, op: 'eq' as RowOp })),
].sort((a, b) => b.w.length - a.w.length);
/** comparison words that only mean "equals" right after a heading ("location in Pune"), never on their own */
const SOFT_EQ = new Set(['of', 'as', 'in', 'at', 'for', 'has', 'have', 'having', 'with', 'equal', 'named', 'called', 'titled']);
const UNITS = /^(?:%|percent|pct|per|cent|days?|weeks?|months?|years?|yrs?|hours?|hrs?|mins?|minutes?|lakhs?|crores?|k|m|mn|million|thousand|rs|inr|usd|dollars?|rupees?)$/;

// ── reading ──────────────────────────────────────────────────────────────

type Piece =
  | { k: 'col'; col: string; n: number }
  | { k: 'val'; text: string; cols: string[]; n: number; quoted?: boolean }
  | { k: 'num'; text: string; n: number }
  | { k: 'op'; op: RowOp; num?: boolean; soft: boolean; n: number; after?: boolean }
  | { k: 'and' | 'or'; n: number }
  | { k: 'neg'; n: number }
  | { k: 'brk'; n: number }
  | { k: 'fill'; n: number; text?: string }
  | { k: 'word'; text: string; n: number };

export interface ReadOptions {
  /** text lifted out of quotes, put back where \u0001N\u0001 marks are */
  quoted?: string[];
  /** more words that only say what the rows are (the sheet's name, "orders", "tickets") */
  nouns?: string[];
}

const Q = '\u0001';

/**
 * The conditions a sentence puts on the rows of a table with these columns. Every heading
 * and every value is matched loosely (plural or singular, short forms, small typos), and
 * values in quotes count as values whatever they are.
 */
export function readRowConditions(text: string, columns: ColumnInfo[], opts: ReadOptions = {}): ReadRows {
  const toks = tokenize(text);
  const hw = columns.map(c => ({ c, ws: headingWords(c.name) }));
  const nouns = new Set((opts.nouns ?? []).flatMap(n => words(n)).map(stemWord));
  // every value in the data, and the columns it is in
  const valueIdx = new Map<string, string[]>();
  let longest = 1;
  // list cells ("Testing, Selenium"): each item is a value of its column too
  const itemSets = new Map<string, Set<string>>();
  const itemsOf = (c: ColumnInfo) => c.items ?? listItems(c.values);
  for (const c of columns) {
    if (c.numeric) continue;
    const its = itemsOf(c);
    if (its) itemSets.set(c.name, new Set(its.map(x => words(x).join(' '))));
    for (const v of [...c.values, ...(its ?? [])]) {
      const k = words(String(v)).join(' ');
      if (!k || k.length > 60) continue;
      const l = valueIdx.get(k) ?? valueIdx.set(k, []).get(k)!;
      if (!l.includes(c.name)) l.push(c.name);
      longest = Math.max(longest, k.split(' ').length);
    }
  }
  const valueOf = (k: string) => {
    for (const c of columns) { if (c.numeric) continue; const v = [...c.values, ...(itemsOf(c) ?? [])].find(x => words(String(x)).join(' ') === k); if (v !== undefined) return String(v).trim(); }
    return k;
  };

  /** the heading these words name, with how fully they name it */
  const headingFor = (ws: string[]): { col: string; score: number; exact?: boolean } | null => {
    const st = ws.map(stemWord);
    if (!st.length || st.every(w => FILLER.has(w) || w.length < 2)) return null;
    let best: { col: string; score: number; extra: number; exact: boolean }[] = [];
    let holders = 0;
    for (const { c, ws: h } of hw) {
      const used = new Set<number>();
      let ok = true, exact = true;
      for (const w of st) {
        const i = h.findIndex((alts, j) => !used.has(j) && alts.some(a => a === w || (w.length >= 3 && a.length >= 5 && a.startsWith(w) && w.length >= a.length - 6) || (w.length >= 5 && a.length >= 5 && editDistance(a, w) <= 1)));
        if (i < 0) { ok = false; break; }
        if (!h[i].includes(w)) exact = false;
        used.add(i);
      }
      if (!ok) continue;
      holders++;
      const score = used.size / h.length;
      const extra = h.length - used.size;
      if (!best.length || score > best[0].score + 1e-9) best = [{ col: c.name, score, extra, exact }];
      else if (Math.abs(score - best[0].score) < 1e-9) best.push({ col: c.name, score, extra, exact });
    }
    if (best.length !== 1) return null;
    // one word that is only part of a heading must be a word that sets it apart (not "total" or "name")
    if (st.length === 1 && best[0].score < 1 && (st[0].length < 3 || (GENERIC.has(st[0]) && (holders > 1 || VAGUE.has(st[0]))))) return null;
    return best[0];
  };

  // a heading typed as one word the way the file writes it ("employeenumber" for EmployeeNumber, "job_role")
  const compact = new Map<string, string>();
  for (const c of columns) { const k = c.name.toLowerCase().replace(/[^a-z0-9]+/g, ''); if (k.length >= 4 && !compact.has(k)) compact.set(k, c.name); }
  // "older than 50", "younger than 30": the age, when the file has one age heading
  const ageCol = (() => { const a = columns.filter(c => c.numeric && /^\s*age\b|\bage\s*(\(|$)/i.test(c.name)); return a.length === 1 ? a[0].name : null; })();
  const pieces: Piece[] = [];
  let stemIdx: Map<string, string[]> | undefined;
  let partIdx: Map<string, string[]> | undefined;
  let unclear: ReadRows['unclear'];
  for (let i = 0; i < toks.length;) {
    const t = toks[i];
    if (t.startsWith(Q)) { const v = opts.quoted?.[+t.slice(1, -1)] ?? ''; const k = words(v).join(' '); pieces.push({ k: 'val', text: valueIdx.has(k) ? valueOf(k) : v, cols: valueIdx.get(k) ?? [], n: 1, quoted: true }); i++; continue; }
    const orOp = (t === 'or' || t === 'and') ? OPS.find(o => o.w.length > 1 && o.w.every((w, j) => toks[i + j] === w)) : undefined;
    if (orOp && (orOp.op === 'gte' || orOp.op === 'lte')) { pieces.push({ k: 'op', op: orOp.op, num: true, soft: false, n: orOp.w.length, after: true }); i += orOp.w.length; continue; }
    if (t === '\u0003' || t === 'or' || t === '/') { pieces.push({ k: 'or', n: 1 }); i++; continue; }
    if (t === 'and' || t === '&' || t === ',' || t === 'plus' || t === 'as well as') {
      // "but not", "and not" turn what follows around
      const neg = matchSeq(toks, i, NEGATORS);
      if (neg) { pieces.push({ k: 'neg', n: neg }); i += neg; continue; }
      pieces.push({ k: 'and', n: 1 }); i++; continue;
    }
    if (/^-?\d[\d,]*(?:\.\d+)?%?\+?$/.test(t) && !valueIdx.has(t)) {
      // "15+" is 15 or more
      if (t.endsWith('+')) { pieces.push({ k: 'num', text: t.slice(0, -1).replace(/,/g, ''), n: 1 }); pieces.push({ k: 'op', op: 'gte', num: true, soft: false, n: 0, after: true }); }
      else pieces.push({ k: 'num', text: t.replace(/,/g, ''), n: 1 });
      i++; continue;
    }
    // "profit is negative", "in the red", "positive balance": a comparison with zero
    const sign = /^(?:negative|loss[\s-]?making)$/.test(t) ? 'lt' : /^positive$/.test(t) ? 'gt' : null;
    if (sign && !valueIdx.has(t)) { pieces.push({ k: 'op', op: sign, num: true, soft: false, n: 1 }); pieces.push({ k: 'num', text: '0', n: 0 }); i++; continue; }
    if (t === 'the' || t === 'a' || t === 'an') { pieces.push({ k: 'fill', n: 1, text: t }); i++; continue; }
    if (compact.has(t) && !valueIdx.has(t)) { pieces.push({ k: 'col', col: compact.get(t)!, n: 1 }); i++; continue; }
    if (ageCol && (t === 'older' || t === 'younger') && toks[i + 1] === 'than' && /^\d/.test(toks[i + 2] ?? '') && !/^(?:days?|weeks?|months?)$/.test(toks[i + 3] ?? '') && pieces[pieces.length - 1]?.k !== 'col') {
      pieces.push({ k: 'col', col: ageCol, n: 0 });
    }
    // "over 500", "above 10": a comparison word right before a number, never a heading that starts like it ("Over18")
    const numOp = /^\d/.test(toks[i + 1] ?? '') ? OPS.find(o => o.num && o.w.length === 1 && o.w[0] === t) : undefined;
    if (numOp) { pieces.push({ k: 'op', op: numOp.op, num: true, soft: false, n: 1 }); i++; continue; }
    // "10 years", "60 days": a unit right after a number says what the number counts, not a heading
    if (UNITS.test(t) && pieces[pieces.length - 1]?.k === 'num') {
      // "10 percent" is "10%"
      const last = pieces[pieces.length - 1] as { k: 'num'; text: string };
      if (/^(?:percent|pct)$/.test(t) && !last.text.endsWith('%')) last.text += '%';
      pieces.push({ k: 'fill', n: 1, text: t }); i++; continue;
    }
    // the longest heading or value starting here; a heading said in full beats a value of the same length
    let col: { col: string; score: number; n: number; exact?: boolean } | null = null;
    for (let n = Math.min(6, toks.length - i); n >= 1 && !col; n--) {
      const span = toks.slice(i, i + n);
      if (span.some(x => x.startsWith(Q) || x === ',' || x === 'and' || x === 'or' || x === '\u0003' || BREAK.has(x))) continue;
      const h = headingFor(span.filter(x => x !== 'the'));
      if (h) col = { ...h, n };
    }
    let val: { key: string; n: number } | null = null;
    for (let n = Math.min(longest, toks.length - i); n >= 1 && !val; n--) {
      const key = toks.slice(i, i + n).join(' ');
      const afterOp = pieces[pieces.length - 1]?.k === 'op';
      if (valueIdx.has(key) && !(n === 1 && (FILLER.has(key) || (PLAIN.has(key) && !afterOp)) && !SHOUTED.test(rawAt(text, key)))) val = { key, n };
    }
    // "primary and secondary skills": two headings that share their last word
    if (!col || col.n === 1) {
      const shared = sharedHead(toks, i, headingFor);
      if (shared) {
        const joiner = toks.slice(i, i + shared[0].n).some(x => x === 'or' || x === '\u0003') ? 'or' : 'and';
        shared.forEach((c, j) => { if (j) pieces.push({ k: joiner, n: 0 }); pieces.push({ k: 'col', col: c.col, n: j ? 0 : c.n }); });
        i += shared[0].n; continue;
      }
    }
    // a value written exactly as the data has it beats a heading only guessed at ("critical" is a value, not "Criticality")
    // a word that is both a heading and one of its values ("deployable ones"): the heading only when something about it follows
    const nextTok = toks[i + (col?.n ?? 1)];
    const opNext = !!nextTok && (OPS.some(o => o.w.every((w, j) => toks[i + (col?.n ?? 1) + j] === w)) || nextTok.startsWith(Q) || /^-?\d/.test(nextTok) || valueIdx.has(nextTok));
    const valueToo = !!col && !!val && col.n === val.n && valueIdx.get(val.key)!.includes(col.col) && !opNext;
    if (col && !valueToo && (!val || col.n > val.n || (col.n === val.n && col.score >= 1 && col.exact !== false))) { pieces.push({ k: 'col', col: col.col, n: col.n }); i += col.n; continue; }
    if (val) { pieces.push({ k: 'val', text: valueOf(val.key), cols: valueIdx.get(val.key)!, n: val.n }); i += val.n; continue; }
    // "testers" for Testing, "managers" for Manager: one value of the data shares the word's stem
    if (!col && t.length >= 5 && !FILLER.has(t) && !PLAIN.has(t)) {
      const st = stemWord(t);
      const keys = st.length >= 4 ? (stemIdx ??= stemIndex(valueIdx)).get(st) : undefined;
      if (keys && keys.length === 1) { pieces.push({ k: 'val', text: valueOf(keys[0]), cols: valueIdx.get(keys[0])!, n: 1 }); i++; continue; }
    }
    // "Pune" for "Pune Office", "Mumbai" for "Mumbai Office": the one value that word picks out
    if (!col && t.length >= 3 && !FILLER.has(t) && !PLAIN.has(t) && !UNITS.test(t) && !/^\d/.test(t)) {
      const keys = (partIdx ??= partIndex(valueIdx)).get(t);
      if (keys && keys.length === 1) { pieces.push({ k: 'val', text: valueOf(keys[0]), cols: valueIdx.get(keys[0])!, n: 1 }); i++; continue; }
    }
    const neg = matchSeq(toks, i, NEGATORS);
    if (neg) { pieces.push({ k: 'neg', n: neg }); i += neg; continue; }
    const op = OPS.find(o => o.w.every((w, j) => toks[i + j] === w));
    if (op) { pieces.push({ k: 'op', op: op.op, num: op.num, soft: op.w.length === 1 && SOFT_EQ.has(op.w[0]), n: op.w.length }); i += op.w.length; continue; }
    if (BREAK.has(t)) { pieces.push({ k: 'brk', n: 1 }); i++; continue; }
    if (FILLER.has(t) || UNITS.test(t)) { pieces.push({ k: 'fill', n: 1, text: t }); i++; continue; }
    // "orders" when there is an Order ID and an Order Date: a word of the data's own headings says what the rows are
    const st = stemWord(t);
    if (st.length >= 3 && (nouns.has(st) || hw.some(x => x.ws.some(alts => alts.includes(st))))) {
      const holders = hw.filter(x => x.ws.some(alts => alts.includes(st))).map(x => x.c.name);
      if (!nouns.has(st) && holders.length > 1 && !GENERIC.has(st) && !VAGUE.has(st)) unclear ??= { word: t, columns: holders };
      pieces.push({ k: 'fill', n: 1, text: t }); i++; continue;
    }
    pieces.push({ k: 'word', text: t, n: 1 }); i++;
  }
  const out = assemble(pieces, columns, itemSets);
  // the word is unclear only if the conditions did not settle on one of its headings
  if (unclear && !out.conds.some(c => unclear!.columns.includes(c.column ?? '') && !c.guessed) && !out.mentioned.some(m => unclear!.columns.includes(m))) out.unclear = unclear;
  return out;
}

const SHOUTED = /^[A-Z]{2,}$/;
/** comparison and "not" words: a value only when quoted or in capitals ("no" in a Yes/No column) */
const PLAIN = new Set([...NEGATORS.filter(w => w.length === 1).map(w => w[0]), ...OPS.filter(o => o.w.length === 1).map(o => o.w[0]), 'and', 'or', 'but', 'than', 'both', 'either']);
const rawAt = (text: string, key: string) => (new RegExp(`\\b${key.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`, 'i').exec(text)?.[0] ?? key);
const VAGUE = new Set(['total', 'overall', 'average', 'sum', 'number', 'no', 'count', 'value', 'per', 'new', 'old', 'other', 'current', 'main'].map(stemWord));
const GENERIC = new Set(['total', 'name', 'id', 'code', 'number', 'no', 'type', 'date', 'value', 'year', 'month', 'amount', 'count', 'key', 'level', 'group', 'status', 'detail', 'info', 'flag', 'primary', 'secondary', 'main', 'other', 'new', 'old', 'current', 'first', 'last', 'overall', 'average', 'sum', 'per', 'rate'].map(stemWord));

/** The number heading a unit points at: days and age for "older than 60 days", years of experience for "10 years". */
function unitColumn(unit: string, columns: ColumnInfo[]): string | null {
  const nums = columns.filter(c => c.numeric).map(c => c.name);
  const by = (re: RegExp) => { const hit = nums.filter(h => re.test(h)); return hit.length === 1 ? hit[0] : null; };
  if (/^days?$|^weeks?$/.test(unit)) return by(/aging|ageing|\bage\b|days|duration|tat|delay|elapsed|pending|open/i);
  if (/^(?:years?|yrs?|months?)$/.test(unit)) return by(/exp|experience|tenure|years|yrs|service|age\b|vintage/i);
  if (/^(?:%|percent|per|cent)$/.test(unit)) return by(/%|percent|pct|rate|ratio|share|margin|discount/i);
  if (/^(?:hours?|hrs?|mins?|minutes?)$/.test(unit)) return by(/hour|hrs|minute|time|duration|effort/i);
  return null;
}

/** one-word values by their stem */
/** words that say how to ask ("average", "total"), never part of a value said loosely */
const ASKING = new Set('average avg mean median total sum count number max maximum min minimum top bottom highest lowest most least overall typical'.split(' '));
function stemIndex(valueIdx: Map<string, string[]>): Map<string, string[]> {
  const out = new Map<string, string[]>();
  for (const k of valueIdx.keys()) { if (k.includes(' ') || ASKING.has(k)) continue; const st = stemWord(k); if (st.length < 4) continue; const l = out.get(st) ?? out.set(st, []).get(st)!; l.push(k); }
  return out;
}

/** each word of a value of several words, and the values it is part of */
function partIndex(valueIdx: Map<string, string[]>): Map<string, string[]> {
  const out = new Map<string, string[]>();
  for (const k of valueIdx.keys()) {
    const ws = k.split(' ');
    if (ws.length < 2 || ws.length > 4) continue;
    for (const w of ws) { if (w.length < 3 || FILLER.has(w) || ASKING.has(w)) continue; const l = out.get(w) ?? out.set(w, []).get(w)!; if (!l.includes(k)) l.push(k); }
  }
  return out;
}

function matchSeq(toks: string[], i: number, list: string[][]): number {
  let best = 0;
  for (const w of list) if (w.length > best && w.every((x, j) => toks[i + j] === x)) best = w.length;
  return best;
}

/** "primary and secondary skills", "primary, secondary or tertiary skill": headings sharing their last words. */
function sharedHead(toks: string[], i: number, headingFor: (ws: string[]) => { col: string; score: number } | null): { col: string; n: number }[] | null {
  const mods: string[][] = [[toks[i]]];
  let j = i + 1;
  while (j < toks.length && (toks[j] === 'and' || toks[j] === ',' || toks[j] === 'or' || toks[j] === '&' || toks[j] === '\u0003')) {
    if (toks[j] === ',' && (toks[j + 1] === 'and' || toks[j + 1] === 'or')) j++;
    const next = toks[j + 1];
    if (!next) break;
    // the last one carries the shared heading words: try 1 to 3 of them
    for (let n = 3; n >= 1; n--) {
      const tail = toks.slice(j + 2, j + 2 + n - 1);
      if (tail.length !== n - 1 || tail.some(x => FILLER.has(x) && x !== 'of')) continue;
      const last = [next, ...tail];
      const h = headingFor(last);
      if (!h || h.score < 1) continue;
      const shared = last.slice(1);
      if (!shared.length) continue;
      const cols = [...mods, ...[] as string[][]].map(m => headingFor([...m, ...shared]));
      if (cols.every(c => c && c.score >= 1)) {
        const all = [...cols.map(c => c!.col), h.col];
        if (new Set(all).size !== all.length) return null;
        return all.map((c, k) => ({ col: c, n: k === 0 ? j + 2 + n - 1 - i : 0 }));
      }
    }
    mods.push([next]);
    j += 2;
  }
  return null;
}

function tokenize(text: string): string[] {
  const out: string[] = [];
  const re = new RegExp(`${Q}\\d+${Q}|\\u0003|[<>!]=|<>|==|[<>=≥≤]|,|&|/|-?\\d[\\d,]*(?:\\.\\d+)?%?\\+?|[A-Za-z0-9À-ɏ][A-Za-z0-9À-ɏ.+#'’\\-]*`, 'g');
  for (const m of text.matchAll(re)) {
    let t = m[0];
    if (t.startsWith(Q) || t === '\u0003') { out.push(t); continue; }
    t = t.toLowerCase().replace(/[’']/g, '').replace(/\.+$/, '');
    if (/^-?\d/.test(t)) { t = t.replace(/,+$/, ''); if (t) out.push(t); continue; }
    // "non-billable" is the words "non billable", as the values are indexed
    for (const part of t.split(/-+/)) if (part) out.push(part);
  }
  return out;
}

function editDistance(a: string, b: string): number {
  if (Math.abs(a.length - b.length) > 1) return 2;
  const prev = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    let diag = prev[0]; prev[0] = i;
    for (let j = 1; j <= b.length; j++) { const tmp = prev[j]; prev[j] = Math.min(prev[j] + 1, prev[j - 1] + 1, diag + (a[i - 1] === b[j - 1] ? 0 : 1)); diag = tmp; }
  }
  return prev[b.length];
}

const NEG: Partial<Record<RowOp, RowOp>> = { has: 'hasNot', hasNot: 'has', eq: 'neq', neq: 'eq', oneOf: 'noneOf', noneOf: 'oneOf', gt: 'lte', gte: 'lt', lt: 'gte', lte: 'gt', contains: 'notContains', notContains: 'contains', blank: 'notBlank', notBlank: 'blank' };

/** Put the pieces together into conditions, in the order they were said. */
function assemble(pieces: Piece[], columns: ColumnInfo[], itemSets: Map<string, Set<string>> = new Map()): ReadRows {
  const conds: RowCond[] = [];
  const leftovers: string[] = [];
  const mentioned: string[] = [];
  let unsupported: string | undefined;
  const isNum = (c: string | null) => !!c && !!columns.find(x => x.name === c)?.numeric;

  let cols: string[] = [];
  let colJoin: 'and' | 'or' | null = null;
  let op: { op: RowOp; soft: boolean; num?: boolean } | null = null;
  let vals: { text: string; cols: string[]; num: boolean; quoted?: boolean; join?: 'and' | 'or' | null }[] = [];
  // a value that is one item of a list column ("Testing" in "Testing, Selenium")
  const isItem = (col: string | null, v: string) => !!col && !!itemSets.get(col)?.has(words(v).join(' '));
  let neg = false;
  let lastJoin: 'and' | 'or' | null = null;
  // a number said before its heading ("more than 10 years experience") waits for the heading
  let waiting: RowCond | null = null;
  // conditions of the last flush, so "or Chennai" right after can add to them
  let lastEmitted: RowCond[] = [];
  // the condition about to be read is an "or" with the one before
  let orPending = false;
  // the unit said after the last number ("days", "years")
  let unit = '';
  let guessedCol = false;
  // the last condition took its heading from its value ("java"), so "as primary skill" right after only names it again
  let fromValue = false;

  const emit = () => {
    // "no discount", "without a manager": the heading is empty (or zero, for a number)
    if (!vals.length && !op && cols.length && neg) {
      const made = cols.map(c => (isNum(c) ? { column: null, op: 'any' as RowOp, value: '', any: [{ column: c, op: 'blank' as RowOp, value: '' }, { column: c, op: 'eq' as RowOp, value: '0' }] } : { column: c, op: 'blank' as RowOp, value: '' }));
      conds.push(...made); lastEmitted = made; cols = []; colJoin = null; neg = false; return;
    }
    if (!vals.length && !(op && (op.op === 'blank' || op.op === 'notBlank') && cols.length)) {
      if (cols.length && !op) mentioned.push(...cols.filter(c => !mentioned.includes(c)));
      // a heading with a comparison but nothing compared: say "blank" when the op was one
      cols = []; op = null; colJoin = null; return;
    }
    let targets: (string | null)[] = cols;
    fromValue = !targets.length;
    if (!targets.length) {
      const first = vals.find(v => !v.num);
      if (first) {
        // the column that holds every value said, else the one holding the first
        const all = first.cols.filter(c => vals.every(v => v.num || v.cols.includes(c)));
        targets = [all[0] ?? first.cols[0] ?? null];
      } else if (waiting === null && op?.num) {
        waiting = { column: null, op: op.op, value: vals[0].text, value2: vals[1]?.text };
        vals = []; op = null; neg = false; return;
      } else targets = [null];
    }
    // "location pune and skill java": a value the said heading doesn't hold is a condition of its own
    if ((!op || op.op === 'eq' || op.op === 'neq') && targets.length === 1 && targets[0] !== null && !isNum(targets[0]) && vals.length > 1) {
      const misfit = (v: typeof vals[number]) => !v.num && !v.quoted && v.cols.length > 0 && !v.cols.includes(targets[0]!);
      const rest = vals.filter(misfit);
      if (rest.length && rest.length < vals.length) {
        const keepOp = op, keepNeg = neg;
        vals = vals.filter(v => !misfit(v));
        emit();
        for (const v of rest) { vals = [v]; op = keepOp; neg = keepNeg; emit(); }
        return;
      }
    }
    // "employees in Pune" read "Emp ID is Pune": a value a heading never holds belongs to the heading that does
    if ((!op || op.op === 'eq' || op.op === 'neq') && targets.length === 1 && targets[0] !== null && !isNum(targets[0]) && vals.every(v => !v.num && v.cols.length && !v.quoted)) {
      const known = columns.find(c => c.name === targets[0]);
      if (known && known.values.length && vals.every(v => !v.cols.includes(targets[0]!))) {
        mentioned.push(targets[0]);
        targets = [vals[0].cols.find(c => vals.every(v => v.cols.includes(c))) ?? vals[0].cols[0]];
      }
    }
    // "bill rate of testers": a word value said next to a number heading is a value of its own column
    if ((!op || op.op === 'eq') && targets.length && targets.every(t => t !== null && isNum(t)) && vals.every(v => !v.num && v.cols.length)) {
      mentioned.push(...(targets as string[]).filter(c => !mentioned.includes(c)));
      targets = [vals[0].cols.find(c => vals.every(v => v.cols.includes(c))) ?? vals[0].cols[0]];
    }
    const o = op?.op ?? 'eq';
    // "requisitions older than 60 days": a number compared with a heading of words means a number heading
    if (op?.num && vals.every(v => v.num) && targets.length && targets.every(t => t !== null && !isNum(t))) {
      const pick = unitColumn(unit, columns) ?? mentioned.find(isNum);
      if (pick) { targets = [pick]; guessedCol = true; }
      else if (waiting === null) { waiting = { column: null, op: o, value: vals[0].text, value2: vals[1]?.text }; cols = []; vals = []; op = null; neg = false; return; }
    }
    let made: RowCond[] = [];
    // a bare number with no heading and no comparison ("top 5") is not a condition
    if (!cols.length && !op && vals.every(v => v.num)) { leftovers.push(...vals.map(v => v.text)); cols = []; vals = []; neg = false; guessedCol = false; return; }
    for (const col of targets) {
      let c: RowCond;
      if (o === 'blank' || o === 'notBlank') c = { column: col, op: o, value: '' };
      else if (o === 'between') c = { column: col, op: 'between', value: vals[0].text, value2: vals[1]?.text ?? vals[0].text };
      else if ((o === 'eq' || o === 'neq') && vals.every(v => !v.num && isItem(col, v.text))) {
        // a list column: "skills include testing and selenium" needs both, "testing or selenium" either
        const vs = [...new Set(vals.map(v => v.text))];
        const both = o === 'eq' && vs.length > 1 && vals.slice(1).every(v => v.join !== 'or');
        if (both) { for (const v of vs.slice(0, -1)) made.push(neg ? { column: col, op: 'hasNot', value: v } : { column: col, op: 'has', value: v }); c = { column: col, op: 'has', value: vs[vs.length - 1] }; }
        else c = { column: col, op: o === 'eq' ? 'has' : 'hasNot', value: vs.join('|') };
      }
      else if (vals.length > 1 && (o === 'eq' || o === 'neq')) c = { column: col, op: o === 'eq' ? 'oneOf' : 'noneOf', value: [...new Set(vals.map(v => v.text))].join('|') };
      else c = { column: col, op: o, value: vals[0].text };
      if (neg) {
        const flipped = NEG[c.op];
        if (flipped) c = { ...c, op: flipped };
        else if (c.op === 'between') { made.push({ column: col, op: 'lt', value: c.value }); c = { column: col, op: 'gt', value: c.value2! }; unsupported = 'not between'; }
      }
      if (guessedCol) c.guessed = true;
      made.push(c);
    }
    guessedCol = false;
    // "either the primary or the secondary skill is testing"
    if (colJoin === 'or' && made.length > 1) made = [{ column: null, op: 'any', value: '', any: made }];
    if (orPending && made.length === 1 && lastEmitted.length === 1 && conds[conds.length - 1] === lastEmitted[0]) {
      const prev = conds.pop()!;
      made = [{ column: null, op: 'any', value: '', any: [...(prev.op === 'any' ? prev.any! : [prev]), ...(made[0].op === 'any' ? made[0].any! : made)] }];
    } else if (orPending) unsupported = 'or';
    orPending = false;
    conds.push(...made);
    lastEmitted = made;
    cols = []; colJoin = null; op = null; vals = []; neg = false;
  };

  for (let i = 0; i < pieces.length; i++) {
    const p = pieces[i];
    switch (p.k) {
      case 'col': {
        if (fromValue && !vals.length && !cols.length && lastEmitted.length === 1 && lastEmitted[0].column === p.col) { fromValue = false; op = null; break; }
        fromValue = false;
        const w = waiting as RowCond | null;
        if (w && isNum(p.col) && !vals.length && !cols.length) { conds.push({ ...w, column: p.col }); lastEmitted = [conds[conds.length - 1]]; waiting = null; break; }
        if (vals.length && !cols.length && (op?.num || vals.some(v => !v.num))) {
          // "Pune location", "more than 10 years experience": the value, then its heading
          cols = [p.col]; emit(); break;
        }
        if (vals.length) emit();
        if (cols.length && lastJoin && !op) { cols.push(p.col); colJoin = lastJoin; }
        else { if (cols.length && !op) mentioned.push(...cols.filter(c => !mentioned.includes(c))); cols = [p.col]; op = null; }
        lastJoin = null;
        break;
      }
      case 'val': case 'num': {
        const num = p.k === 'num';
        const v = { text: p.text, cols: p.k === 'val' ? p.cols : [], num, quoted: p.k === 'val' && !!p.quoted };
        // "and Chennai" after a finished condition on the same column adds to it
        if (!cols.length && !op && !vals.length && lastJoin && lastEmitted.length === 1 && !num && lastEmitted[0].column && v.cols.includes(lastEmitted[0].column) && !neg) {
          const c = lastEmitted[0];
          if (c.op === 'has' && isItem(c.column, v.text)) {
            // "has testing and selenium": both items; "testing or selenium": either
            if (lastJoin === 'and') { const more: RowCond = { column: c.column, op: 'has', value: v.text }; conds.push(more); lastEmitted = [more]; }
            else c.value = [...new Set([...c.value.split('|'), v.text])].join('|');
          }
          else if (c.op === 'hasNot' && isItem(c.column, v.text)) c.value = [...new Set([...c.value.split('|'), v.text])].join('|');
          else if (c.op === 'eq' || c.op === 'oneOf') { c.op = 'oneOf'; c.value = [...new Set([...c.value.split('|'), v.text])].join('|'); }
          else if (c.op === 'neq' || c.op === 'noneOf') { c.op = 'noneOf'; c.value = [...new Set([...c.value.split('|'), v.text])].join('|'); }
          lastJoin = null; break;
        }
        if (op?.soft && !cols.length) op = null;   // "in Pune" is just the value
        if (vals.length && !lastJoin && !op?.num) emit();
        vals.push({ ...v, join: vals.length ? lastJoin : null });
        lastJoin = null;
        // a number with no heading yet, and a heading right after ("10 years experience"), waits for it
        break;
      }
      case 'op': {
        // "10 years or more": the comparison comes after the number
        if (p.after) { if (vals.length) op = { op: p.op, soft: false, num: true }; break; }
        if (vals.length && !(op?.op === 'between' && (p.op === 'eq' || p.op === 'between'))) {
          // "Pune is the location" is rare; a new comparison after values starts a new condition
          emit();
        }
        if (op && p.soft) break;   // "is in", "is for": keep the first
        op = { op: p.op, soft: p.soft && !cols.length, num: p.num };
        lastJoin = null;
        break;
      }
      case 'and': case 'or': {
        fromValue = false;
        if (neg && cols.length && !vals.length && !op && pieces[i + 1]?.k !== 'col' && pieces[i + 1]?.k !== 'op' && pieces[i + 1]?.k !== 'val') emit();
        if (op?.op === 'between' && vals.length === 1) break;   // "between 5 and 10"
        lastJoin = p.k;
        if (!vals.length && !cols.length && !op) { if (p.k === 'or' && conds.length) orPending = true; break; }
        // "testing and Selenium" keep collecting; "location is Pune and bill rate above 50" starts over at the heading
        const next = pieces[i + 1];
        if (vals.length && next && (next.k === 'col' || next.k === 'neg' || next.k === 'brk' || next.k === 'op')) { emit(); lastJoin = p.k; if (p.k === 'or') orPending = true; }
        break;
      }
      case 'neg': {
        fromValue = false;
        if (vals.length) emit();
        else if (cols.length && !op) { /* "excluding QE++ family" keeps the heading said after */ }
        neg = true; lastJoin = null;
        break;
      }
      case 'brk': {
        if (vals.length || (neg && cols.length && !op)) emit();
        lastJoin = null;
        break;
      }
      case 'fill': if (p.text && UNITS.test(p.text)) unit = p.text; break;
      case 'word': {
        if (vals.length || (neg && cols.length && !op)) emit();
        else if (cols.length && !op) { mentioned.push(...cols.filter(c => !mentioned.includes(c))); cols = []; colJoin = null; }
        leftovers.push(p.text);
        lastJoin = null;
        break;
      }
    }
  }
  if (vals.length || (op && cols.length) || (neg && cols.length)) emit();
  // a "not" with nothing after it to turn around: the sentence says more than conditions can hold
  if (neg) unsupported ??= 'not';
  if (cols.length) mentioned.push(...cols.filter(c => !mentioned.includes(c)));
  const held = waiting as RowCond | null;
  if (held) {
    // a number with no heading after it: the only number column, else the one mentioned
    const nums = columns.filter(c => c.numeric).map(c => c.name);
    const pick = mentioned.find(m => nums.includes(m)) ?? unitColumn(unit, columns) ?? (nums.length === 1 ? nums[0] : null);
    if (pick) { conds.push({ ...held, column: pick, guessed: true }); const k = mentioned.indexOf(pick); if (k >= 0) mentioned.splice(k, 1); }
    else unsupported ??= 'number without a column';
  }
  // "skills are testing": a word of the heading the value was found in said that heading, loosely
  const named = new Set(conds.flatMap(c => (c.column ? headingWords(c.column).flat() : [])));
  return { conds, leftovers: leftovers.filter(w => !named.has(stemWord(w))), mentioned, unsupported };
}

/**
 * Other ways people name each heading: short forms spelled out ("Total Exp" → total experience)
 * and the words that set it apart from the other headings ("experience", "bill rate"), so a
 * question need not say a heading in full.
 */
export function looseNames(headers: string[]): Map<string, string[][]> {
  const out = new Map<string, string[][]>();
  const plainWords = (h: string) => h.replace(/\s*\([^)]*\)\s*$/, '').replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim().split(' ').filter(Boolean);
  const all = headers.map(h => ({ h, ws: plainWords(h) }));
  const holders = (seq: string[]) => all.filter(x => x.ws.join(' ').split(' ').some((_, i, arr) => seq.every((w, j) => stemWord(arr[i + j] ?? '') === stemWord(w)))).length;
  for (const { h, ws } of all) {
    const names: string[][] = [];
    const add = (seq: string[]) => { if (seq.length && !names.some(n => n.join(' ') === seq.join(' '))) names.push(seq); };
    // short forms spelled out, one reading per meaning
    if (ws.some(w => ABBR[w])) {
      const maxAlt = Math.max(...ws.map(w => ABBR[w]?.length ?? 1));
      for (let k = 0; k < maxAlt; k++) add(ws.flatMap(w => (ABBR[w] ? (ABBR[w][k] ?? ABBR[w][0]) : w).split(' ')));
    }
    const full = names.length ? [ws, ...names] : [ws];
    for (const seq of full) {
      // single words and pairs that only this heading has
      for (let n = 1; n <= 2; n++) for (let i = 0; i + n <= seq.length; i++) {
        const part = seq.slice(i, i + n);
        if (part.length === seq.length) continue;
        if (part.every(w => GENERIC.has(stemWord(w)) || VAGUE.has(stemWord(w)) || w.length < 3 || /^\d+$/.test(w))) continue;
        if (holders(ws.length === seq.length ? part : part) > 1) continue;
        if (all.filter(x => x.h !== h).some(x => { const ex = x.ws.flatMap(w => (ABBR[w]?.[0] ?? w).split(' ')); return part.every(p => ex.some(e => stemWord(e) === stemWord(p))); })) continue;
        add(part);
      }
    }
    out.set(h, names);
  }
  return out;
}

/** A condition in plain words: Location is "Pune", Bill Rate is more than 50. */
export function sayCond(c: RowCond): string {
  const col = c.column ?? 'any column';
  const q = (v: string) => (/^-?\d+(\.\d+)?$/.test(v) ? v : `"${v}"`);
  const list = (v: string, joiner: string) => { const vs = v.split('|').map(q); return vs.length > 1 ? `${vs.slice(0, -1).join(', ')} ${joiner} ${vs[vs.length - 1]}` : vs[0]; };
  switch (c.op) {
    case 'any': return `(${(c.any ?? []).map(sayCond).join(' or ')})`;
    case 'eq': return `${col} is ${q(c.value)}`;
    case 'has': return `${col} includes ${list(c.value, 'or')}`;
    case 'hasNot': return `${col} doesn't include ${list(c.value, 'or')}`;
    case 'neq': return `${col} is not ${q(c.value)}`;
    case 'oneOf': return `${col} is ${list(c.value, 'or')}`;
    case 'noneOf': return `${col} is not ${list(c.value, 'or')}`;
    case 'gt': return `${col} is more than ${q(c.value)}`;
    case 'gte': return `${col} is at least ${q(c.value)}`;
    case 'lt': return `${col} is less than ${q(c.value)}`;
    case 'lte': return `${col} is at most ${q(c.value)}`;
    case 'between': return `${col} is between ${c.value} and ${c.value2}`;
    case 'contains': return `${col} contains ${q(c.value)}`;
    case 'notContains': return `${col} doesn't contain ${q(c.value)}`;
    case 'begins': return `${col} starts with ${q(c.value)}`;
    case 'ends': return `${col} ends with ${q(c.value)}`;
    case 'blank': return `${col} is empty`;
    case 'notBlank': return `${col} is not empty`;
  }
}

/**
 * Words several headings share that still mean something on their own ("experience" in Xoriant
 * Experience and Total Experience, "skills" in Primary and Secondary Skills), with the headings
 * that hold each. Said alone, such a word could mean any of them, so it is worth asking which.
 */
export function sharedWords(headers: string[]): Map<string, string[]> {
  const out = new Map<string, string[]>();
  const plainWords = (h: string) => h.replace(/\s*\([^)]*\)\s*$/, '').replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim().split(' ').filter(Boolean);
  const exact = new Set(headers.map(h => plainWords(h).join(' ')));
  for (const h of headers) {
    const seen = new Set<string>();
    for (const w0 of plainWords(h)) {
      const w = ABBR[w0]?.length === 1 ? ABBR[w0][0] : w0;
      if (w.includes(' ') || w.length < 3 || /^\d+$/.test(w) || GENERIC.has(stemWord(w)) || VAGUE.has(stemWord(w)) || exact.has(w) || seen.has(w)) continue;
      seen.add(w);
      // keyed by the word as people say it ("experience", not "exp")
      const key = [...out.keys()].find(k => stemWord(k) === stemWord(w)) ?? w;
      const l = out.get(key) ?? out.set(key, []).get(key)!;
      if (!l.includes(h)) l.push(h);
    }
  }
  // "Customer ID" and "Customer Name" are one thing said two ways, not a choice
  const IDISH = new Set(['id', 'code', 'key', 'no', 'number', 'num', 'name', 'ref', 'reference']);
  for (const [k, l] of out) {
    const rest = l.filter(h => !plainWords(h).filter(w => stemWord(w) !== stemWord(k) && stemWord(ABBR[w]?.[0] ?? w) !== stemWord(k)).every(w => IDISH.has(w)));
    if (l.length < 2 || rest.length < 2) out.delete(k);
  }
  return out;
}

/**
 * "discount over 10%": a percent compared with a column that holds fractions (0.1) means 0.1,
 * and with a column that holds whole percents (10) means 10.
 */
export function fixPercents(conds: RowCond[], sample: (column: string) => number[]): RowCond[] {
  const fix = (v: string | undefined, col: string) => {
    if (!v || !/%$/.test(v.trim())) return v;
    const n = Number(v.trim().slice(0, -1));
    if (isNaN(n)) return v;
    const xs = sample(col).filter(x => isFinite(x));
    const fractions = xs.length > 0 && xs.every(x => Math.abs(x) <= 1.5);
    return String(fractions ? Math.round(n * 1e6) / 1e8 : n);
  };
  return conds.map(c => (c.op === 'any' ? { ...c, any: fixPercents(c.any ?? [], sample) } : c.column ? { ...c, value: fix(c.value, c.column) ?? c.value, value2: fix(c.value2, c.column) } : c));
}
