// Short forms in headings, spelled out. Real workbooks are full of them:
// "Base O/s - Rs.", "Int Pmt link", "Ty. Security", "Qty", "YTD", and of
// misspellings like "Exchage" or "Currecy". Each heading is read two ways:
//   1. the usual business short forms (O/s is outstanding, Pmt is payment), and
//   2. what the workbook itself teaches: a short word that starts, or is the
//      skeleton of, a longer word used elsewhere in the same file ("Int" next to
//      "Interest terms"), the first letters of a name used in the file, and the
//      dictionary spelling of a misspelt word.
// Nothing here knows about any one file: every reading comes from these rules
// and from the words of the workbook being read.

import { isEnglishWord, dictionarySpelling, wordRank } from './english';

/** Everyday business and finance short forms, with every common meaning. */
const COMMON: Record<string, string[]> = {
  // amounts and money
  'o/s': ['outstanding'], os: ['outstanding'], outs: ['outstanding'], outstg: ['outstanding'], 'a/c': ['account'], acc: ['account'], acct: ['account'], accts: ['accounts'],
  amt: ['amount'], amts: ['amounts'], bal: ['balance'], bals: ['balances'], rs: ['rupees'], inr: ['rupees'], usd: ['dollars'], cr: ['crore', 'credit'], crs: ['crores'], dr: ['debit'],
  lac: ['lakh'], lacs: ['lakhs'], lkh: ['lakh'], mn: ['million'], mln: ['million'], bn: ['billion'], k: ['thousand'], int: ['interest'], intt: ['interest'],
  pmt: ['payment'], pymt: ['payment'], paymt: ['payment'], pmts: ['payments'], repmt: ['repayment'], repymt: ['repayment'], disb: ['disbursed'], disbd: ['disbursed'],
  sanc: ['sanctioned'], sanct: ['sanctioned'], prin: ['principal'], prncpl: ['principal'], mat: ['maturity'], roi: ['rate of interest', 'return on investment'],
  fx: ['foreign exchange'], forex: ['foreign exchange'], exch: ['exchange'], ccy: ['currency'], cur: ['currency'], curr: ['currency', 'current'],
  pl: ['profit and loss'], 'p&l': ['profit and loss'], pnl: ['profit and loss'], cf: ['cash flow'], bs: ['balance sheet'], capex: ['capital expenditure'], opex: ['operating expenditure'],
  ebitda: ['earnings before interest tax depreciation amortisation'], pat: ['profit after tax'], pbt: ['profit before tax'], cogs: ['cost of goods sold'],
  gm: ['gross margin'], ar: ['accounts receivable'], ap: ['accounts payable'], emi: ['equated monthly instalment'], tl: ['term loan'], wc: ['working capital'],
  lc: ['letter of credit'], bg: ['bank guarantee'], ncd: ['non convertible debenture'], ecb: ['external commercial borrowing'], npa: ['non performing asset'],
  irr: ['internal rate of return'], npv: ['net present value'], nav: ['net asset value'], aum: ['assets under management'], gst: ['goods and services tax'], tds: ['tax deducted at source'],
  tax: ['tax'], exp: ['expense', 'experience'], exps: ['expenses'], rev: ['revenue'], inc: ['income'], prft: ['profit'], prof: ['profit'], mrgn: ['margin'], disc: ['discount'],
  inv: ['invoice', 'inventory'], po: ['purchase order'], gl: ['general ledger', 'gain loss'], cost: ['cost'], prc: ['price'], px: ['price'], val: ['value'], vol: ['volume'],
  // time
  ytd: ['year to date'], mtd: ['month to date'], qtd: ['quarter to date'], fy: ['financial year'], cy: ['current year'], py: ['previous year'], ly: ['last year'],
  mom: ['month on month'], yoy: ['year on year'], qoq: ['quarter on quarter'], qtr: ['quarter'], qtrs: ['quarters'], yr: ['year'], yrs: ['years'], mth: ['month'], mths: ['months'],
  mo: ['month'], mon: ['month'], wk: ['week'], wks: ['weeks'], hr: ['hour'], hrs: ['hours'], dt: ['date'], dte: ['date'], dob: ['date of birth'], doj: ['date of joining'],
  dol: ['date of leaving'], tenor: ['tenor'], dur: ['duration'], prev: ['previous'], cum: ['cumulative'], cumm: ['cumulative'], ann: ['annual'],
  // plans and results
  bud: ['budget'], bgt: ['budget'], fcst: ['forecast'], fc: ['forecast'], tgt: ['target'], act: ['actual'], actl: ['actual'], var: ['variance'], ach: ['achievement'],
  est: ['estimated'], adj: ['adjusted', 'adjustment'], incl: ['including'], excl: ['excluding'], 'w/o': ['without'], avg: ['average'], tot: ['total'], ttl: ['total'],
  pct: ['percent'], perc: ['percent'], cnt: ['count'], no: ['number'], nos: ['numbers'], num: ['number'], nbr: ['number'], qty: ['quantity'], qnty: ['quantity'], pcs: ['pieces'],
  min: ['minimum'], max: ['maximum'], std: ['standard'], wt: ['weight'], ht: ['height'], uom: ['unit of measure'], sku: ['stock keeping unit'],
  // people and places
  emp: ['employee'], empl: ['employee'], emps: ['employees'], mgr: ['manager'], dept: ['department'], div: ['division'], desig: ['designation'], sal: ['salary'],
  ctc: ['cost to company'], fte: ['full time equivalent'], yoe: ['years of experience'], cust: ['customer'], custs: ['customers'], prod: ['product'], prods: ['products'],
  cat: ['category'], catg: ['category'], subcat: ['sub category'], desc: ['description'], descr: ['description'], addr: ['address'], loc: ['location'], locn: ['location'],
  reg: ['region'], rgn: ['region'], terr: ['territory'], dist: ['district', 'distributor'], ctry: ['country'], cty: ['city'], st: ['state'], tel: ['phone'], ph: ['phone'],
  mob: ['mobile'], nm: ['name'], cd: ['code'], ref: ['reference'], org: ['organisation'], co: ['company'], cos: ['companies'], corp: ['corporation'], pvt: ['private'],
  ltd: ['limited'], intl: ['international'], natl: ['national'], dom: ['domestic'], ovs: ['overseas'], subs: ['subsidiaries'], govt: ['government'], mgmt: ['management'],
  // kinds
  ty: ['type'], typ: ['type'], sec: ['security', 'section'], stat: ['status'], sts: ['status'], cls: ['class'], grp: ['group'], src: ['source'], rmk: ['remark'], rmks: ['remarks'],
};

/** Short forms that are also everyday words: only spelled out when written with a full stop or a slash. */
const WORD_LIKE = new Set(['no', 'cat', 'act', 'var', 'min', 'max', 'mat', 'tax', 'cost', 'mon', 'ann', 'dom', 'reg', 'disc', 'prof', 'mob', 'sec', 'est', 'cum', 'dist', 'st', 'ty', 'co', 'inc', 'int', 'cur', 'tenor', 'ref', 'val', 'vol', 'exp']);

/** The words of a heading, keeping short forms written with a slash (O/s, A/c, P&L) whole. */
export function headingTokens(h: string): { word: string; dotted: boolean; caps: boolean }[] {
  const s = h.replace(/([a-z])([A-Z][a-z])/g, '$1 $2').replace(/_/g, ' ');
  const out: { word: string; dotted: boolean; caps: boolean }[] = [];
  for (const m of s.matchAll(/([A-Za-z]\/[A-Za-z]{1,2}|[A-Za-z]&[A-Za-z]|[A-Za-z]+|\d+)(\.)?/g)) out.push({ word: m[1].toLowerCase(), dotted: !!m[2] || m[1].includes('/'), caps: m[1].length > 1 && m[1] === m[1].toUpperCase() });
  return out;
}

export interface ShortFormBook { learned: Map<string, string> }

const plainWords = (s: string) => s.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().split(/[^a-z]+/).filter(Boolean);

/** True when every letter of `short` appears in `long`, in order, starting with the same letter ("pmt" in payment). */
function skeletonOf(short: string, long: string): boolean {
  if (short[0] !== long[0] || long.length < short.length + 2) return false;
  let j = 1;
  for (let i = 1; i < long.length && j < short.length; i++) if (long[i] === short[j]) j++;
  return j === short.length;
}

/**
 * What the workbook's own words say its short forms mean. `texts` are its
 * headings and the names used in its text columns.
 */
export function learnShortForms(texts: Iterable<string>): ShortFormBook {
  const vocab = new Map<string, number>();
  const phrases = new Set<string>();
  const tokens = new Set<string>();
  for (const t of texts) {
    if (!t || t.length > 120) continue;
    const ws = plainWords(t);
    for (const w of ws) vocab.set(w, (vocab.get(w) ?? 0) + 1);
    // a word written in capitals (IFRIC, WAIR) is an acronym, not a misspelling
    for (const tk of headingTokens(t)) if (!tk.caps || tk.word.length < 5) tokens.add(tk.word);
    // names of two to five words, for initials ("Corporate Guarantee" for CG)
    const named = ws.filter(w => !/^(of|the|and|for|in|on|at|to|a|an|by)$/.test(w));
    if (named.length >= 2 && named.length <= 5) phrases.add(named.join(' '));
  }
  const learned = new Map<string, string>();
  const longWords = [...vocab.keys()].filter(w => w.length >= 5 && isEnglishWord(w));
  for (const tk of tokens) {
    if ((COMMON[tk] && !WORD_LIKE.has(tk)) || tk.length < 2 || /\d/.test(tk) || tk.includes('/') || tk.includes('&')) continue;
    if (tk.length >= 5) {
      // a misspelt word, put right by the dictionary ("Exchage" → exchange)
      // (a letter left out, as typos usually are, never a word made shorter)
      const fix = dictionarySpelling(tk);
      if (fix && fix.length > tk.length) learned.set(tk, fix);
      continue;
    }
    if (isEnglishWord(tk) && tk.length > 3) continue;
    // a word of the file that this one starts, or is the skeleton of
    const pre = tk.length >= 3 ? longWords.filter(w => w.startsWith(tk)) : [];
    const skel = pre.length ? [] : tk.length >= 3 && !isEnglishWord(tk) ? longWords.filter(w => skeletonOf(tk, w)) : [];
    const cands = pre.length ? pre : skel;
    if (cands.length === 1 || (cands.length > 1 && cands.length <= 3 && sameStem(cands))) { learned.set(tk, cands.sort((a, b) => a.length - b.length)[0]); continue; }
    // a few candidates: the everyday word among them ("interest" over a rare spelling like "intrest")
    if (cands.length > 1 && cands.length <= 4) {
      const ranked = cands.filter(w => wordRank(w) !== undefined).sort((a, b) => wordRank(a)! - wordRank(b)!);
      if (ranked.length === 1 || (ranked.length > 1 && wordRank(ranked[1])! > wordRank(ranked[0])! * 4)) { learned.set(tk, ranked[0]); continue; }
    }
    // the first letters of a name used in the file
    if (tk.length >= 2 && tk.length <= 5 && !isEnglishWord(tk)) {
      const hits = [...phrases].filter(p => p.split(' ').map(w => w[0]).join('') === tk);
      if (hits.length === 1) learned.set(tk, hits[0]);
    }
  }
  return { learned };
}

const sameStem = (ws: string[]) => { const s = ws.map(w => w.slice(0, Math.min(...ws.map(x => x.length)) - 1)); return new Set(s).size === 1; };

/**
 * A heading in plain words, one reading per meaning of its short forms, or
 * none when it has no short forms ("Base O/s - Rs." → base outstanding rupees).
 */
export function spellOutHeading(h: string, book?: ShortFormBook): string[][] {
  const toks = headingTokens(h);
  let any = false;
  const options = toks.map(({ word, dotted }) => {
    const common = COMMON[word];
    if (common && (dotted || !WORD_LIKE.has(word) || word.length <= 2) && !(common.length === 1 && common[0] === word)) { any = true; return common; }
    const learnt = book?.learned.get(word);
    if (learnt && learnt !== word) { any = true; return [learnt]; }
    return [word];
  });
  if (!any) return [];
  const most = Math.max(...options.map(o => o.length));
  const out: string[][] = [];
  for (let k = 0; k < most; k++) {
    const words = options.flatMap(o => (o[k] ?? o[0]).split(' '));
    if (!out.some(x => x.join(' ') === words.join(' '))) out.push(words);
  }
  return out;
}
