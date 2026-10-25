// The analyst's view of a table: which column plays which business part
// (attrition, salary, sales, ship mode…), the values as plain arrays, and the
// small statistics every answer needs. Nothing here knows about the screen.

import type { Model } from '../model';
import type { Value } from '../types';
import { profileWorkbook, type ColumnProfile, type TableProfile } from '../understand';
import { serialToParts } from '../values';
import { askBig, bigStats } from '../bigStats';
import { BIRD_CONCEPTS, BIRD_SYNONYMS } from '../birdKnowledge';
import { lookupLemma, registerDomainSynonyms } from '../dictionary';

// ── business concepts and the column names that carry them ───────────────

export type ConceptKind = 'num' | 'cat' | 'date' | 'flag' | 'key' | 'any';
export interface Concept { id: string; label: string; kind: ConceptKind; name: RegExp; not?: RegExp; also?: ConceptKind[] }

const C = (id: string, label: string, kind: ConceptKind, name: RegExp, not?: RegExp, also?: ConceptKind[]): Concept => ({ id, label, kind, name, not, also });

/** Every business idea MeeBI looks for in column names. Order matters only for ties. */
export const CONCEPTS: Concept[] = [
  // learned from BIRD text-to-SQL benchmark across 69 domains
  ...BIRD_CONCEPTS.map(bc => C(bc.id, bc.label, bc.kind, new RegExp(bc.name, 'i'))),
  // people
  C('attrition', 'attrition', 'flag', /attrition|turn\s*over|\bleft\b|has\s*left|exit(ed|ing)?\b|\bleav(e|es|ing|er|ers)?\b|resign|terminat|separat|churn|quit|employment\s*status|emp(loyee)?\s*status|still\s*employed|\bactive\b|retained|is\s*active/i, /date|reason|count|rate|interview|month|year/i, ['cat']),
  C('exitDate', 'exit date', 'date', /termination|terminated|exit|leaving|last\s*working|separation|resign|relieving|date\s*of\s*leaving|\bdol\b|(year|date|month)\s*(left|of\s*exit)|left\s*(on|date|year|in)/i),
  C('hireDate', 'hire date', 'date', /hire|joining|\bjoined\b|\bdoj\b|join\s*(date|year)|date\s*of\s*join|start\s*date|onboard/i),
  C('tenure', 'tenure', 'num', /tenure|years?\s*at\s*(the\s*)?company|yearsatcompany|years?\s*of\s*service|service\s*years|length\s*of\s*service|time\s*(in|at)\s*(the\s*)?company|years?\s*in\s*(the\s*)?company|years?\s*with\s*(the\s*)?(company|org|firm)|seniority|experience\s*in\s*company/i, /since|last|role|manager|curr|total|overall/i),
  C('experience', 'experience', 'num', /total\s*working\s*years|working\s*years|experience|\bexp\b|years\s*of\s*exp/i, /since|last|role|manager|curr/i),
  C('overtime', 'overtime', 'flag', /over\s*time|\bot\b|extra\s*hours/i, undefined, ['num', 'cat']),
  C('satisfaction', 'satisfaction', 'num', /satisf|happiness|morale|work\s*life|worklife|\bwlb\b|enps|\bcsat\b/i, undefined, ['cat']),
  C('engagement', 'engagement', 'num', /engag|involvement|commitment|pulse|survey|motivation|wellbeing|well-being/i, undefined, ['cat']),
  C('performance', 'performance', 'num', /perform|appraisal|\bkpi\b|review\s*score|evaluation|\bperf\b|rating|score/i, /satisf|engag|credit|customer|risk|nps/i, ['cat']),
  C('productivity', 'productivity', 'num', /productiv|output|utili[sz]ation|efficiency|billable\s*hours|throughput|tasks?\s*completed|projects?\s*completed|units\s*produced/i),
  C('salary', 'pay', 'num', /salary|income|\bctc\b|compensation|\bpay\b|payrate|pay\s*rate|wage|remuneration|monthly\s*rate|base\s*pay|earnings|stipend/i, /hike|increase|raise|percent|pct|%|grade|level|band|date|method|frequency|type|mode|slab|net\s*earnings/i),
  C('salaryHike', 'pay rise', 'num', /hike|raise|increment|merit|salary\s*increase|percent\s*salary/i),
  C('bonus', 'bonus', 'num', /bonus|incentive|variable\s*pay|stock\s*option|commission/i),
  C('gender', 'gender', 'cat', /gender|\bsex\b/i),
  C('ethnicity', 'ethnicity', 'cat', /ethnic|\brace\b|minority|caste|nationality|diversity/i),
  C('age', 'age', 'num', /^age$|\bage\b|age\s*in\s*years/i, /aging|ageing|group|band|bucket/i, ['cat']),
  C('marital', 'marital status', 'cat', /marital|married/i),
  C('education', 'education', 'cat', /education|qualification|degree/i, undefined, ['num']),
  C('distance', 'commute', 'num', /distance|commute|travel\s*time|km\s*from/i),
  C('travel', 'business travel', 'cat', /business\s*travel|travel\s*freq|travel/i, /time|distance/i),
  C('department', 'department', 'cat', /department|\bdept\b|division|function|business\s*unit|\bbu\b|practice|team/i, /size|count|head/i),
  C('role', 'role', 'cat', /job\s*role|jobrole|\brole\b|designation|position|job\s*title|\btitle\b|occupation|job\s*family/i, /level|grade|band|count/i),
  C('level', 'job level', 'cat', /job\s*level|joblevel|\blevel\b|grade|\bband\b|seniority\s*level|\btier\b|pay\s*grade|career\s*level/i, /education|satisf|involvement|stock|priority|service/i, ['num']),
  C('training', 'training', 'num', /training|trainings|learning|courses?\b|upskill|certific|development\s*hours|l&d/i, /cost|date|type|name|provider/i),
  C('trainingCost', 'training cost', 'num', /training\s*cost|learning\s*cost|course\s*fee|l&d\s*spend/i),
  C('promotion', 'years since promotion', 'num', /promotion|promoted/i, /date/i),
  C('promotionDate', 'last promotion date', 'date', /promotion|promoted/i),
  C('manager', 'manager', 'cat', /manager|supervisor|reports?\s*to|team\s*lead/i, /years|since|with/i),
  C('absence', 'absence', 'num', /absen|sick\s*days|leave\s*days|days\s*off|late/i),
  C('employee', 'employee', 'key', /employee|emp\s*(id|code|no|name)|\bemp\b|staff|worker|associate|person|\bname\b/i),
  // commerce
  C('sales', 'sales', 'num', /sales|revenue|turnover|\bgmv\b|net\s*amount|gross\s*amount|order\s*value|billing|invoice\s*amount|^amount$|selling\s*price|total\s*price/i, /rep|person|man\b|channel|team|target|tax|count|region|manager|executive|id|code|stage|type/i),
  C('margin', 'profit margin', 'num', /margin|profitab/i),
  C('profit', 'profit', 'num', /profit|margin|net\s*income|net\s*earnings|\bearnings\b|ebitda?|operating\s*income|surplus|bottom\s*line|\bp&l\b|\bpnl\b|contribution|gain/i, /ratio|%|percent|pct|center|centre|profit\s*margin|margin\s*(rate|ratio)/i),
  C('discount', 'discount', 'num', /discount|rebate|markdown|\bpromo/i, /code|name|type/i),
  C('returns', 'returns', 'num', /return(s|ed)?\b|refund|\brto\b|send\s*back|sent\s*back/i, /date|reason|on\s*(investment|capital|equity)|\broi\b|\bro[ae]\b|rate\s*of\s*return|policy|id\b|code/i, ['flag', 'cat']),
  C('returnRate', 'return rate', 'num', /return\s*(rate|ratio|%|percent|pct)|refund\s*rate/i),
  C('rating', 'customer rating', 'num', /customer\s*(satisf|rating|score|experience)|\bcsat\b|\bnps\b|net\s*promoter|stars?\b|review\s*(score|rating)|^rating$|feedback\s*score/i, undefined, ['cat']),
  C('channel', 'channel', 'cat', /channel|platform|store\s*type|\boutlet\s*type|online|offline|retail|marketplace|point\s*of\s*sale|\bpos\b|medium|source/i, /count|rate|cost/i),
  C('quantity', 'quantity', 'num', /quantity|\bqty\b|units|volume|pieces|\bpcs\b/i, /price|cost|per/i),
  C('unitPrice', 'unit price', 'num', /unit\s*price|price\s*per|list\s*price|mrp|^price$|rate\s*per/i),
  C('cost', 'cost', 'num', /\bcost\b|cogs|expense|spend/i, /ship|freight|delivery|training|per/i),
  C('shipCost', 'shipping cost', 'num', /ship(ping)?\s*cost|freight|delivery\s*(cost|charge|fee)|logistics\s*cost|postage|courier\s*charge/i),
  C('shipMode', 'ship mode', 'cat', /ship\s*mode|shipping\s*mode|ship\s*method|shipping\s*method|delivery\s*(mode|method|type|class)|shipping\s*class|carrier|service\s*level|shipping\s*type/i),
  C('priority', 'order priority', 'cat', /priority|urgency/i),
  C('orderDate', 'order date', 'date', /order\s*date|date\s*of\s*order|purchase\s*date|transaction\s*date|invoice\s*date|sale\s*date|book(?:ing|ed)\s*(?:on|date)|^date$|txn\s*date|bill\s*date/i),
  C('shipDate', 'ship date', 'date', /ship\s*date|shipping\s*date|shipped|dispatch|delivery\s*date|delivered\s*(on|date)/i),
  C('market', 'market', 'cat', /market/i, /segment|share|cap/i),
  C('region', 'region', 'cat', /region|zone|territory/i),
  C('country', 'country', 'cat', /country|nation\b/i),
  C('state', 'state', 'cat', /\bstate\b|province/i, /status/i),
  C('city', 'city', 'cat', /\bcity\b|town/i),
  C('segment', 'segment', 'cat', /segment|customer\s*type|customer\s*group/i),
  C('category', 'category', 'cat', /^category$|product\s*category|\bcategory\b/i, /sub/i),
  C('subCategory', 'sub-category', 'cat', /sub[\s-]*categor/i),
  C('product', 'product', 'key', /product|\bitem\b|\bsku\b|article|model\s*name/i, /categor|type|line|family|group|id\s*count/i),
  C('company', 'company', 'key', /company|companies|\bfirm\b|organi[sz]ation|enterprise|corporat|employer|business\s*name|brand\s*name/i, /size|type|count|age|year|founded|since/i),
  C('industry', 'industry', 'cat', /industry|industries|sector|vertical|line\s*of\s*business/i),
  C('customer', 'customer', 'key', /customer|client|buyer|shopper|account\s*name|consumer|patron/i, /segment|type|group|since|age|city|country|state|region|rating|satisf/i),
  C('order', 'order', 'key', /order\s*(id|no|number|#|ref|reference|code)|invoice\s*(id|no|number|#|ref|reference|code)|transaction\s*id|bill\s*no|receipt/i),
];
function sumOf(a: ArrayLike<number>): number { let t = 0; for (let i = 0; i < a.length; i++) if (isFinite(a[i])) t += a[i]; return t; }
function correlOf(a: ArrayLike<number>, b: ArrayLike<number>): number {
  let n = 0, sa = 0, sb = 0;
  for (let i = 0; i < a.length; i++) if (isFinite(a[i]) && isFinite(b[i])) { n++; sa += a[i]; sb += b[i]; }
  if (n < 3) return NaN;
  const ma = sa / n, mb = sb / n; let cv = 0, va = 0, vb = 0;
  for (let i = 0; i < a.length; i++) if (isFinite(a[i]) && isFinite(b[i])) { const x = a[i] - ma, y = b[i] - mb; cv += x * y; va += x * x; vb += y * y; }
  return va && vb ? cv / Math.sqrt(va * vb) : NaN;
}
function looksRatio(c: Col): boolean {
  return c.p.kind === 'percent' || c.p.kind === 'rate' || /%|pct|percent|ratio|rate/i.test(c.name) || (c.p.max !== undefined && c.p.min !== undefined && c.p.max <= 1.5 && c.p.min >= -1.5);
}
/** concepts a worked-out column may stand for */
const VIRTUAL_OK = new Set(['margin', 'profit', 'returnRate']);
export const CONCEPT = Object.fromEntries(CONCEPTS.map(c => [c.id, c])) as Record<string, Concept>;

// ── a table as plain arrays ───────────────────────────────────────────────

export interface Col {
  name: string;
  p: ColumnProfile;
  raw: Value[];
  /** worked out by MeeBI from other columns (not on the sheet), e.g. profit margin */
  virtual?: boolean;
  /** a ratio column: its total for a group is sum(num) / sum(den), not an average of rows */
  ratio?: { num: Col; den: Col };
  /** for a worked-out column: the words people use for it ("average order value", "lead time") */
  says?: string[];
  /** a group's value when it is not the sum or average of its rows (a margin, an average order value) */
  combine?: (idx: number[]) => number;
}

const SHARED = new WeakMap<TableProfile, { n: number; cols: Col[]; num: Map<string, Float64Array>; txt: Map<string, string[]>; implied: Map<string, Col>; epoch: number; sample?: { n: number; of: number } }>();

/** Rows of a big table the analyst reads: a uniform random sample (its sheet holds only the first rows). */
export const BIG_SAMPLE_ROWS = 200_000;

export class Frame {
  readonly n: number;
  readonly cols: Col[];
  /** for a big table, the random sample of its rows the frame holds (n of how many) */
  readonly sample?: { n: number; of: number };
  private numCache = new Map<string, Float64Array>();
  private txtCache = new Map<string, string[]>();
  private used = new Map<string, string>();
  constructor(public profile: TableProfile, model: Model) {
    // the columns and worked-out figures are built once per profile (the profile is kept until the data
    // changes), so asking several questions, or one question tried several ways, doesn't redo them
    // (a big table's frame lasts one round of a pass: the next round may have its sample)
    const big = profile.table.big;
    const hit = SHARED.get(profile);
    if (hit && (!big || hit.epoch === bigStats.epoch)) {
      this.n = hit.n; this.cols = hit.cols; this.numCache = hit.num; this.txtCache = hit.txt; this.implied = hit.implied; this.sample = hit.sample;
      return;
    }
    const ds = model.dataset(profile.table.id)!;
    // a big table: a random sample of every row, from DuckDB, when a pass has it (else the preview)
    const s = big ? askBig(model, profile.table, { kind: 'sample', columns: ds.headers, filters: [], rows: BIG_SAMPLE_ROWS }) : undefined;
    this.n = s ? s.n : ds.rowCount;
    this.cols = ds.headers.map((h, i) => ({ name: h, p: profile.columns[i], raw: s ? s.cols[i] : ds.cols[i] }));
    if (s && s.n < s.of) this.sample = { n: s.n, of: s.of };
    this.derive();
    SHARED.set(profile, { n: this.n, cols: this.cols, num: this.numCache, txt: this.txtCache, implied: this.implied, epoch: bigStats.epoch, sample: this.sample });
  }
  /** The real columns, without the ones MeeBI worked out. */
  get sheetCols(): Col[] { return this.cols.filter(c => !c.virtual); }

  /**
   * Numbers the data implies but doesn't hold: profit from sales minus cost, profit margin from
   * profit and sales, return rate from returns and quantity. Found by what columns mean, never by name.
   */
  private derive() {
    const real = (id: string, kinds?: ConceptKind[]) => this.findAll(id, { kinds }).find(c => !c.virtual);
    const sales = real('sales') ?? (this.profile.money && !/profit|margin|cost/i.test(this.profile.money.name) ? this.col(this.profile.money.name) : undefined);
    let profit = real('profit');
    if (profit && sales && profit === sales) profit = undefined;
    const cost = real('cost');
    if (!profit && sales && !cost) {
      // no column is called profit: a money column that is smaller than sales, moves with it and sometimes
      // goes below zero is what is kept from each sale
      const sv = this.num(sales);
      const S = sumOf(sv);
      // forecast bounds, gaps to a forecast and targets also dip below zero, but they are not what is kept
      const guess = this.cols.filter(c => c !== sales && !c.virtual && c.p.role === 'measure' && !c.p.binary && !/fcst|forecast|lower|upper|bound|diff|delta|target|budget|plan|var(iance)?\b|_var|error|residual|\bper\b|[a-z]Per[A-Z]/i.test(c.name)).map(c => {
        const v = this.num(c);
        let neg = 0, n = 0, P = 0; for (let i = 0; i < this.n; i++) if (isFinite(v[i])) { n++; P += v[i]; if (v[i] < 0) neg++; }
        const r = correlOf(v, sv);
        return { c, ok: n >= this.n * 0.5 && neg >= Math.max(1, n * 0.02) && Math.abs(P) < Math.abs(S) && r > 0.2, r };
      }).filter(x => x.ok).sort((a, b) => b.r - a.r)[0];
      if (guess) { profit = guess.c; this.implied.set('profit', guess.c); }
    }
    if (!profit && sales && cost && cost !== sales) {
      const s = this.num(sales), c = this.num(cost);
      profit = this.addVirtual(`Profit (${sales.name} minus ${cost.name})`, Array.from({ length: this.n }, (_, i) => (isFinite(s[i]) && isFinite(c[i]) ? s[i] - c[i] : null)), 'sum');
    }
    if (profit && sales && !real('margin')) {
      const s = this.num(sales), p = this.num(profit);
      const m = this.addVirtual('Profit margin', Array.from({ length: this.n }, (_, i) => (isFinite(s[i]) && isFinite(p[i]) && s[i] !== 0 ? p[i] / s[i] : null)), 'avg', 'percent');
      m.ratio = { num: profit, den: sales };
      m.p.note = `total ${profit.name} divided by total ${sales.name}`;
      m.says = ['profit margin', 'profit margins', 'margin', 'margins', 'margin percent', 'profit margin percent', 'profitability', 'profit percentage', 'profit percent', 'profit ratio', 'return on sales'];
      m.combine = idx => { let a = 0, b = 0; for (const i of idx) if (isFinite(s[i]) && isFinite(p[i])) { a += p[i]; b += s[i]; } return b ? a / b : NaN; };
    }
    this.deriveMore(sales, profit);
    const ret = real('returns', ['num']), qty = real('quantity');
    if (ret && qty && !real('returnRate') && ret !== qty) {
      const r = this.num(ret), q = this.num(qty);
      const rr = this.addVirtual('Return rate', Array.from({ length: this.n }, (_, i) => (isFinite(r[i]) && isFinite(q[i]) && q[i] > 0 ? r[i] / q[i] : null)), 'avg', 'percent');
      rr.ratio = { num: ret, den: qty };
    }
  }
  /**
   * The measures an analyst builds from a flat sales table: cost, profit after shipping, list value
   * and the weighted discount, loss-making lines, days between the order, shipping and delivery dates,
   * and the per-order and per-customer figures (average order value). Each is found by what the
   * columns mean and only made when its parts are there.
   */
  private deriveMore(sales: Col | undefined, profit: Col | undefined) {
    const real = (id: string, kinds?: ConceptKind[]) => this.findAll(id, { kinds }).find(c => !c.virtual);
    const sumIdx = (v: Float64Array, idx: number[]) => { let t = 0; for (const i of idx) if (isFinite(v[i])) t += v[i]; return t; };
    const distinctIdx = (c: Col, idx: number[]) => { const t = this.txt(c); const s = new Set<string>(); for (const i of idx) if (t[i]) s.add(t[i]); return s.size; };
    const rowsOf = (fn: (i: number) => number) => Array.from({ length: this.n }, (_, i) => { const x = fn(i); return isFinite(x) ? x : null; });
    const key = (id: string) => { const all = this.findAll(id, { kinds: ['key'] }).filter(c => !c.virtual); return all.find(c => c.p.role === 'id') ?? all[0]; };
    const order = key('order'), customer = key('customer');
    const ship = real('shipCost'), disc = real('discount'), qty = real('quantity');
    const S = sales ? this.num(sales) : undefined, P = profit ? this.num(profit) : undefined;
    if (sales && profit && !real('cost') && S && P) {
      this.addVirtual(`Cost (${sales.name} minus ${profit.name})`, rowsOf(i => S[i] - P[i]), 'sum', undefined, ['cost', 'costs', 'total cost', 'cost of sales', 'cost of goods', 'cost of goods sold', 'cogs']);
    }
    if (profit && ship && P) {
      const sh = this.num(ship);
      this.addVirtual(`Profit after shipping (${profit.name} minus ${ship.name})`, rowsOf(i => P[i] - sh[i]), 'sum', undefined, ['profit after shipping', 'profit after shipping cost', 'profit after shipping costs', 'profit net of shipping', 'net profit after shipping', 'profit less shipping']);
    }
    if (sales && disc && S) {
      const d = this.num(disc);
      let maxD = 0; for (let i = 0; i < this.n; i++) if (isFinite(d[i]) && d[i] > maxD) maxD = d[i];
      if (maxD > 0 && maxD < 1) {
        const list = this.addVirtual(`List value (${sales.name} before ${disc.name})`, rowsOf(i => (isFinite(d[i]) ? S[i] / (1 - d[i]) : S[i])), 'sum', undefined, ['list value', 'list price value', 'sales before discount', 'gross sales', 'value before discount', 'undiscounted sales']);
        const L = this.num(list);
        const off = this.addVirtual(`Discount given (list value minus ${sales.name})`, rowsOf(i => L[i] - S[i]), 'sum', undefined, ['discount given', 'discount amount', 'discount value', 'money given away in discounts', 'discount cost', 'total discount given']);
        const O = this.num(off);
        const w = this.addVirtual('Weighted average discount', rowsOf(i => d[i]), 'avg', 'percent', ['weighted average discount', 'weighted avg discount', 'weighted discount', 'effective discount', 'discount rate weighted', 'weighted mean discount', 'weighted discount rate']);
        w.p.note = `list value given away as discount divided by list value, where list value is ${sales.name} / (1 - ${disc.name})`;
        w.combine = idx => { const l = sumIdx(L, idx); return l ? sumIdx(O, idx) / l : NaN; };
      }
    }
    if (profit && P) {
      const loss = this.addVirtual('Share of loss-making lines', rowsOf(i => (isFinite(P[i]) ? (P[i] < 0 ? 1 : 0) : NaN)), 'avg', 'percent', ['loss making', 'loss making lines', 'loss making rows', 'loss making orders', 'loss lines', 'losing lines', 'lines that lose money', 'rows that lose money', 'lines losing money', 'unprofitable lines', 'unprofitable rows', 'loss making line', 'share of loss making lines', 'percent loss making']);
      loss.p.note = `share of rows where ${profit.name} is below zero`;
      loss.combine = idx => { let k = 0, n = 0; for (const i of idx) if (isFinite(P[i])) { n++; if (P[i] < 0) k++; } return n ? k / n : NaN; };
    }
    if (sales && ship && S) {
      const sh = this.num(ship);
      const r = this.addVirtual(`${ship.name} as a share of ${sales.name}`, rowsOf(i => (S[i] ? sh[i] / S[i] : NaN)), 'avg', 'percent', ['shipping cost share of sales', 'shipping cost as a share of sales', 'shipping cost percent of sales', 'shipping cost percentage of sales', 'shipping share of sales', 'shipping cost to sales', 'shipping as a share of sales', 'shipping cost of sales', 'shipping cost ratio']);
      r.p.note = `total ${ship.name} divided by total ${sales.name}`;
      r.combine = idx => { const s = sumIdx(S, idx); return s ? sumIdx(sh, idx) / s : NaN; };
      if (qty) {
        const q = this.num(qty);
        const u = this.addVirtual(`${ship.name} per unit`, rowsOf(i => (q[i] ? sh[i] / q[i] : NaN)), 'avg', undefined, ['shipping cost per unit', 'shipping per unit', 'freight per unit', 'delivery cost per unit', 'cost to ship a unit']);
        u.p.note = `total ${ship.name} divided by total ${qty.name}`;
        u.combine = idx => { const t = sumIdx(q, idx); return t ? sumIdx(sh, idx) / t : NaN; };
      }
      if (order) {
        const o = this.addVirtual(`${ship.name} per order`, rowsOf(i => sh[i]), 'avg', undefined, ['shipping cost per order', 'shipping per order', 'freight per order', 'delivery cost per order']);
        o.p.note = `total ${ship.name} divided by the number of different ${order.name}s`;
        o.combine = idx => { const k = distinctIdx(order, idx); return k ? sumIdx(sh, idx) / k : NaN; };
      }
    }
    // days between the order, shipping and delivery dates
    const dateCols = this.cols.filter(c => !c.virtual && c.p.role === 'date');
    const delivery = dateCols.find(c => /deliver|arriv|received|receipt/i.test(c.name));
    const shipped = dateCols.find(c => c !== delivery && /ship|dispatch|sent/i.test(c.name));
    const ordered = dateCols.find(c => c !== delivery && c !== shipped && /order|purchase|book|transaction|invoice|sale/i.test(c.name)) ?? (this.find('orderDate') !== delivery && this.find('orderDate') !== shipped ? this.find('orderDate') : undefined);
    const gap = (a: Col | undefined, b: Col | undefined, name: string, says: string[]) => {
      if (!a || !b || a === b) return;
      const x = this.num(a), y = this.num(b);
      const d = this.addVirtual(name, rowsOf(i => y[i] - x[i]), 'avg', undefined, says);
      d.p.kind = 'duration';
      d.p.note = `the days from ${a.name} to ${b.name}, averaged over rows`;
    };
    gap(ordered, shipped, `Days to ship (${ordered?.name} to ${shipped?.name})`, ['days to ship', 'ship days', 'shipping days', 'time to ship', 'order to ship', 'processing time', 'dispatch time', 'handling time', 'days from order to ship', 'days from order to shipping', 'shipping time', 'how long to ship', 'ship time', 'days to dispatch']);
    gap(shipped, delivery, `Delivery days (${shipped?.name} to ${delivery?.name})`, ['delivery days', 'days to deliver', 'transit time', 'transit days', 'ship to delivery', 'delivery time', 'days in transit', 'time to deliver', 'how long to deliver', 'days from ship to delivery']);
    gap(ordered, delivery, `Lead time (${ordered?.name} to ${delivery?.name})`, ['lead time', 'lead times', 'order to delivery', 'total lead time', 'days to arrive', 'fulfilment time', 'fulfillment time', 'turnaround time', 'turnaround', 'days from order to delivery', 'delivery lead time', 'time to arrive', 'cycle time']);
    if (sales && S && order) {
      const aov = this.addVirtual('Average order value', rowsOf(i => S[i]), 'avg', undefined, ['average order value', 'avg order value', 'aov', 'order value', 'average basket', 'basket size', 'average basket size', 'basket value', 'sales per order', 'revenue per order', 'average sale per order', 'average order size', 'value per order']);
      aov.p.note = `total ${sales.name} divided by the number of different ${order.name}s`;
      aov.combine = idx => { const k = distinctIdx(order, idx); return k ? sumIdx(S, idx) / k : NaN; };
    }
    if (sales && S && customer) {
      const spc = this.addVirtual('Sales per customer', rowsOf(i => S[i]), 'avg', undefined, ['sales per customer', 'revenue per customer', 'spend per customer', 'average spend per customer', 'average customer spend', 'average sales per customer', 'customer value']);
      spc.p.note = `total ${sales.name} divided by the number of different ${customer.name}s`;
      spc.combine = idx => { const k = distinctIdx(customer, idx); return k ? sumIdx(S, idx) / k : NaN; };
      if (order) {
        const opc = this.addVirtual('Orders per customer', rowsOf(() => NaN), 'avg', undefined, ['orders per customer', 'order frequency', 'average orders per customer', 'purchase frequency', 'how often customers order']);
        opc.p.note = `different ${order.name}s divided by different ${customer.name}s`;
        opc.combine = idx => { const k = distinctIdx(customer, idx); return k ? distinctIdx(order, idx) / k : NaN; };
      }
    }
    if (profit && P && order) {
      const ppo = this.addVirtual('Profit per order', rowsOf(i => P[i]), 'avg', undefined, ['profit per order', 'average profit per order']);
      ppo.p.note = `total ${profit.name} divided by the number of different ${order.name}s`;
      ppo.combine = idx => { const k = distinctIdx(order, idx); return k ? sumIdx(P, idx) / k : NaN; };
    }
  }
  private addVirtual(name: string, vals: (number | null)[], agg: 'sum' | 'avg', kind?: 'percent', says?: string[]): Col {
    const nums = vals.filter((v): v is number => v !== null);
    let lo = Infinity, hi = -Infinity; for (const x of nums) { if (x < lo) lo = x; if (x > hi) hi = x; }
    const p: ColumnProfile = {
      name, index: -1, type: 'number', role: 'measure', agg, kind: kind as ColumnProfile['kind'], distinct: new Set(nums).size, filled: nums.length, fillRate: this.n ? nums.length / this.n : 0,
      topShare: 0, top: [], min: nums.length ? lo : undefined, max: nums.length ? hi : undefined, useful: 0, note: (says && /\(([^()]*)\)$/.exec(name)?.[1]) || 'worked out from other columns',
    };
    const c: Col = { name, p, raw: vals, virtual: true, says };
    this.cols.push(c);
    return c;
  }
  get name() { return this.profile.table.name; }
  col(name: string): Col | undefined { return this.cols.find(c => c.name === name); }

  /** numbers, NaN where blank or not a number ("1,200" and "45%" are read) */
  num(c: Col): Float64Array {
    let a = this.numCache.get(c.name);
    if (a) return a;
    a = new Float64Array(this.n);
    for (let i = 0; i < this.n; i++) a[i] = toNum(c.raw[i]);
    this.numCache.set(c.name, a);
    return a;
  }
  /** text labels, '' where blank */
  txt(c: Col): string[] {
    let a = this.txtCache.get(c.name);
    if (a) return a;
    a = c.raw.map(v => (v === null || v === undefined ? '' : typeof v === 'object' ? '' : typeof v === 'boolean' ? (v ? 'Yes' : 'No') : String(v).trim()));
    this.txtCache.set(c.name, a);
    return a;
  }

  /** The column that best carries a concept, or undefined. */
  find(id: string, opts: { exclude?: string[]; kinds?: ConceptKind[] } = {}): Col | undefined {
    const c = this.findAll(id, opts)[0];
    if (c) return c;
    // read from the values when no name says it (a money column that dips below zero is profit)
    const im = this.implied.get(id);
    return im && !opts.exclude?.includes(im.name) ? im : undefined;
  }
  private implied = new Map<string, Col>();
  findAll(id: string, opts: { exclude?: string[]; kinds?: ConceptKind[] } = {}): Col[] {
    const cp = CONCEPT[id];
    if (!cp) return [];
    const kinds = opts.kinds ?? [cp.kind, ...(cp.also ?? [])];
    const scored: { c: Col; s: number }[] = [];
    for (const c of this.cols) {
      if (opts.exclude?.includes(c.name)) continue;
      if (c.virtual && !VIRTUAL_OK.has(id)) continue;
      // a margin is a share of sales; a "Margin" column holding amounts is profit, not this
      if (id === 'margin' && !c.virtual && !looksRatio(c)) continue;
      const nm = c.name.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_\-.]+/g, ' ');
      if (!cp.name.test(nm) && !cp.name.test(c.name)) continue;
      if (cp.not && (cp.not.test(nm) || cp.not.test(c.name))) continue;
      const k = kindOf(c.p);
      const fit = kinds.indexOf(k) >= 0 ? 20 - kinds.indexOf(k) * 4 : k === 'any' ? 2 : -1;
      if (fit < 0) continue;
      if (c.p.role === 'empty' || c.p.role === 'constant') continue;
      // a header that is only the concept word ("Sales", "Profit") beats one that mentions it
      const exact = cp.name.test(nm) && nm.trim().split(/\s+/).length <= 2 ? 6 : 0;
      scored.push({ c, s: fit + exact + c.p.fillRate * 5 });
    }
    return scored.sort((a, b) => b.s - a.s).map(x => x.c);
  }
  /** find a column and remember which concept it answered, for the "columns used" note */
  use(id: string, opts: { exclude?: string[]; kinds?: ConceptKind[] } = {}): Col | undefined {
    const c = this.find(id, opts);
    if (c) this.used.set(CONCEPT[id]?.label ?? id, c.name);
    return c;
  }
  note(label: string, col: string) { this.used.set(label, col); }
  usedColumns(): { concept: string; column: string }[] { return [...this.used.entries()].map(([concept, column]) => ({ concept, column })); }

  /** what concept a column most likely carries (for wording advice) */
  conceptOf(c: Col): string | undefined {
    const nm = c.name.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_\-.]+/g, ' ');
    return CONCEPTS.find(cp => (cp.name.test(nm) || cp.name.test(c.name)) && !(cp.not && (cp.not.test(nm) || cp.not.test(c.name))))?.id;
  }
}

export function kindOf(p: ColumnProfile): ConceptKind {
  switch (p.role) {
    case 'measure': return p.binary ? 'flag' : 'num';
    case 'date': return 'date';
    case 'flag': return 'flag';
    case 'category': case 'bucket': return p.kind === 'year' ? 'cat' : 'cat';
    case 'id': case 'entity': return 'key';
    default: return 'any';
  }
}

export function toNum(v: Value | undefined): number {
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'string') {
    const s = v.replace(/[,\s₹$€£¥]/g, '');
    if (!s) return NaN;
    const pct = /%$/.test(s);
    const n = Number(pct ? s.slice(0, -1) : s);
    return isFinite(n) ? (pct ? n / 100 : n) : NaN;
  }
  return NaN;
}

/** Frames for every table in the workbook, biggest first. */
export function framesOf(model: Model): Frame[] {
  return profileWorkbook(model).filter(p => p.rows >= 3).map(p => new Frame(p, model)).sort((a, b) => b.n - a.n);
}

// ── yes/no reading of a column (Attrition = Yes, Status = Terminated…) ────

const LEFT = /^(yes|y|true|1|left|leaver|exit(ed)?|resigned?|terminated|voluntar|involuntar|churn(ed)?|quit|inactive|separated|attrited|gone|lost|lapsed|ex[\s-]?employee|former|dismissed|fired|laid\s*off|retired)/i;
const STAY = /^(no|n|false|0|active|current|stay(ed)?|retained|employed|working|present|existing)/i;

/** 1 where the row has left (or the flag is on), 0 where not, NaN where unknown. */
export function binaryOf(f: Frame, c: Col, invertIfActive = true): { v: Float64Array; yes: string; no: string } {
  const out = new Float64Array(f.n);
  const t = f.txt(c);
  const activeName = invertIfActive && /\bactive\b|still\s*employed|retained|is\s*active|current/i.test(c.name);
  const labels = new Map<string, number>();
  for (const s of t) if (s) labels.set(s, (labels.get(s) ?? 0) + 1);
  const pos = new Set<string>();
  let yes = 'Yes', no = 'No';
  const entries = [...labels.keys()];
  if (c.p.type === 'number' || c.p.binary) { pos.add('1'); yes = '1'; no = '0'; }
  else if (c.p.flagValue && !STAY.test(c.p.flagValue)) {
    // the profile already knows the value worth counting
    for (const e of entries) if (LEFT.test(e) && !STAY.test(e)) pos.add(e);
    if (!pos.size) pos.add(c.p.flagValue);
  } else {
    for (const e of entries) if (LEFT.test(e) && !STAY.test(e)) pos.add(e);
    // "Active" plus several kinds of leaving: everything but active counts as gone
    if (!pos.size && entries.some(e => STAY.test(e))) for (const e of entries) if (!STAY.test(e)) pos.add(e);
  }
  for (const e of entries) { if (pos.has(e)) { yes = e; break; } }
  for (const e of entries) { if (!pos.has(e)) { no = e; break; } }
  for (let i = 0; i < f.n; i++) {
    const s = t[i];
    if (!s) { out[i] = NaN; continue; }
    let on = pos.has(s) || (c.p.type === 'number' && toNum(s) === 1);
    if (activeName) on = !on;
    out[i] = on ? 1 : 0;
  }
  if (activeName) [yes, no] = [no, yes];
  return { v: out, yes, no };
}

// ── statistics ────────────────────────────────────────────────────────────

export function finite(a: ArrayLike<number>): number[] { const o: number[] = []; for (let i = 0; i < a.length; i++) if (isFinite(a[i])) o.push(a[i]); return o; }
export function mean(a: ArrayLike<number>): number { let s = 0, n = 0; for (let i = 0; i < a.length; i++) if (isFinite(a[i])) { s += a[i]; n++; } return n ? s / n : NaN; }
export function sum(a: ArrayLike<number>): number { let s = 0; for (let i = 0; i < a.length; i++) if (isFinite(a[i])) s += a[i]; return s; }
export function std(a: ArrayLike<number>): number { const m = mean(a); let s = 0, n = 0; for (let i = 0; i < a.length; i++) if (isFinite(a[i])) { s += (a[i] - m) ** 2; n++; } return n > 1 ? Math.sqrt(s / (n - 1)) : 0; }
export function quantile(sorted: number[], q: number): number {
  if (!sorted.length) return NaN;
  const pos = (sorted.length - 1) * q, lo = Math.floor(pos), hi = Math.ceil(pos);
  return sorted[lo] + (sorted[hi] - sorted[lo]) * (pos - lo);
}
export function median(a: ArrayLike<number>): number { return quantile(finite(a).sort((x, y) => x - y), 0.5); }

/** Pearson correlation over rows where both are numbers. */
export function correl(a: ArrayLike<number>, b: ArrayLike<number>, mask?: ArrayLike<number>): { r: number; n: number } {
  let n = 0, sa = 0, sb = 0;
  for (let i = 0; i < a.length; i++) if (isFinite(a[i]) && isFinite(b[i]) && (!mask || mask[i])) { n++; sa += a[i]; sb += b[i]; }
  if (n < 3) return { r: NaN, n };
  const ma = sa / n, mb = sb / n;
  let cov = 0, va = 0, vb = 0;
  for (let i = 0; i < a.length; i++) if (isFinite(a[i]) && isFinite(b[i]) && (!mask || mask[i])) { const x = a[i] - ma, y = b[i] - mb; cov += x * y; va += x * x; vb += y * y; }
  return { r: va && vb ? cov / Math.sqrt(va * vb) : NaN, n };
}

/** Rank of each value as a share 0..1 (ties share a rank), NaN stays NaN. */
export function percentRank(a: ArrayLike<number>, groups?: string[]): Float64Array {
  const out = new Float64Array(a.length).fill(NaN);
  const byGroup = new Map<string, number[]>();
  for (let i = 0; i < a.length; i++) if (isFinite(a[i])) { const g = groups ? groups[i] : ''; let l = byGroup.get(g); if (!l) byGroup.set(g, l = []); l.push(i); }
  for (const idx of byGroup.values()) {
    idx.sort((x, y) => a[x] - a[y]);
    const n = idx.length;
    for (let k = 0; k < n;) {
      let j = k; while (j + 1 < n && a[idx[j + 1]] === a[idx[k]]) j++;
      const r = n > 1 ? ((k + j) / 2) / (n - 1) : 0.5;
      for (let t = k; t <= j; t++) out[idx[t]] = r;
      k = j + 1;
    }
  }
  return out;
}

/** Ordinary least squares: y = b0 + b·x. Returns coefficients (intercept first) or null. */
export function ols(X: number[][], y: number[]): number[] | null {
  const n = y.length, k = (X[0]?.length ?? 0) + 1;
  if (n <= k) return null;
  const A = Array.from({ length: k }, () => new Array(k + 1).fill(0));
  for (let i = 0; i < n; i++) {
    const row = [1, ...X[i]];
    for (let a = 0; a < k; a++) { for (let b = 0; b < k; b++) A[a][b] += row[a] * row[b]; A[a][k] += row[a] * y[i]; }
  }
  for (let a = 0; a < k; a++) A[a][a] += 1e-9;
  for (let c = 0; c < k; c++) {
    let p = c; for (let r = c + 1; r < k; r++) if (Math.abs(A[r][c]) > Math.abs(A[p][c])) p = r;
    if (Math.abs(A[p][c]) < 1e-12) return null;
    [A[c], A[p]] = [A[p], A[c]];
    for (let r = 0; r < k; r++) if (r !== c) { const f = A[r][c] / A[c][c]; for (let j = c; j <= k; j++) A[r][j] -= f * A[c][j]; }
  }
  return A.map((row, i) => row[k] / row[i]);
}

/** Lower bound of the Wilson interval: a rate that small groups can't fake. */
export function wilsonLow(k: number, n: number, z = 1.64): number {
  if (!n) return 0;
  const p = k / n, d = 1 + z * z / n;
  return (p + z * z / (2 * n) - z * Math.sqrt(p * (1 - p) / n + z * z / (4 * n * n))) / d;
}

// ── groups and bins ───────────────────────────────────────────────────────

export interface Group { label: string; idx: number[] }

/** Rows grouped by a column's text, biggest first; blanks dropped. */
export function groupBy(f: Frame, c: Col, mask?: ArrayLike<number>): Group[] {
  const t = f.txt(c);
  const m = new Map<string, Group>();
  for (let i = 0; i < f.n; i++) {
    if (mask && !mask[i]) continue;
    const s = t[i];
    if (!s) continue;
    const k = s.toLowerCase();
    let g = m.get(k);
    if (!g) m.set(k, g = { label: s, idx: [] });
    g.idx.push(i);
  }
  return [...m.values()].sort((a, b) => b.idx.length - a.idx.length);
}

export interface Bin { label: string; test: (x: number) => boolean; lo: number; hi: number; order: number }

/** Low / middle / high thirds of a number column (or its own values when there are only a few). */
export function binsOf(f: Frame, c: Col, parts = 3, show: (x: number) => string = fmtNum): Bin[] {
  const v = finite(f.num(c)).sort((a, b) => a - b);
  if (!v.length) return [];
  const distinct = [...new Set(v)];
  if (distinct.length <= 6) return distinct.map((d, i) => ({ label: show(d), test: (x: number) => x === d, lo: d, hi: d, order: i }));
  const cuts: number[] = [];
  for (let k = 1; k < parts; k++) cuts.push(quantile(v, k / parts));
  const edges = [v[0], ...cuts, v[v.length - 1]];
  const names = parts === 3 ? ['Low', 'Middle', 'High'] : parts === 4 ? ['Bottom quarter', 'Second quarter', 'Third quarter', 'Top quarter'] : edges.slice(1).map((_, i) => `Band ${i + 1}`);
  const out: Bin[] = [];
  for (let k = 0; k < parts; k++) {
    const lo = edges[k], hi = edges[k + 1];
    // a band that starts and ends on the value the band before already took would be empty
    if (k > 0 && hi === lo) continue;
    const last = k === parts - 1;
    out.push({ label: `${names[k]} (${show(lo)} to ${show(hi)})`, lo, hi, order: k, test: k === 0 ? (x: number) => x <= hi : last ? (x: number) => x > lo : (x: number) => x > lo && x <= hi });
  }
  return out;
}

// ── wording numbers ───────────────────────────────────────────────────────

export function fmtNum(n: number, digits?: number): string {
  if (!isFinite(n)) return 'n/a';
  const a = Math.abs(n);
  const d = digits ?? (a >= 100 ? 0 : a >= 10 ? 1 : a >= 1 ? 2 : 3);
  return n.toLocaleString('en-US', { maximumFractionDigits: d, minimumFractionDigits: 0 });
}
export function fmtPct(x: number, digits = 1): string { return isFinite(x) ? `${(x * 100).toFixed(digits)}%` : 'n/a'; }
export function fmtMoney(n: number): string {
  if (!isFinite(n)) return 'n/a';
  const a = Math.abs(n), s = n < 0 ? '-' : '';
  if (a >= 1e9) return `${s}${(a / 1e9).toFixed(2)}B`;
  if (a >= 1e6) return `${s}${(a / 1e6).toFixed(2)}M`;
  if (a >= 1e4) return `${s}${(a / 1e3).toFixed(1)}K`;
  return `${s}${a.toLocaleString('en-US', { maximumFractionDigits: 0 })}`;
}
export function plural(n: number, one: string, many?: string): string { return `${n.toLocaleString('en-US')} ${n === 1 ? one : many ?? (one.endsWith('y') && !/[aeiou]y$/.test(one) ? one.slice(0, -1) + 'ies' : one + 's')}`; }
export function list(xs: string[], and = 'and'): string { return xs.length <= 1 ? xs.join('') : `${xs.slice(0, -1).join(', ')} ${and} ${xs[xs.length - 1]}`; }

export function yearOf(serial: number): number { return serialToParts(serial).y; }
export function monthIndex(serial: number): number { const p = serialToParts(serial); return p.y * 12 + (p.m - 1); }
export const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
export function monthLabel(mi: number): string { return `${MONTH_NAMES[mi % 12]} ${Math.floor(mi / 12)}`; }

// ── everyday words people use for each concept (for matching questions to columns) ──

export const SYNONYMS: Record<string, string[]> = {
  attrition: ['attrition', 'attrited', 'turnover', 'leavers', 'leaver', 'leave', 'leaves', 'leaving', 'exits', 'exit', 'exited', 'exiting', 'resignations', 'resignation', 'resigns', 'resign', 'resigned', 'resigning', 'quits', 'quit', 'quitting', 'churn', 'churned', 'churning', 'left', 'separated', 'separating', 'separation', 'separations', 'terminated', 'terminating', 'termination', 'terminations', 'departed', 'departing', 'departure', 'departures', 'depart', 'departs', 'former', 'walked out'],
  tenure: ['tenure', 'years of service', 'time at company', 'seniority', 'years at company'],
  overtime: ['overtime', 'extra hours', 'ot'],
  satisfaction: ['satisfaction', 'happiness', 'morale'],
  engagement: ['engagement', 'involvement', 'commitment'],
  performance: ['performance', 'rating', 'ratings', 'appraisal'],
  productivity: ['productivity', 'output', 'utilisation', 'utilization', 'efficiency'],
  salary: ['salary', 'salaries', 'pay', 'paid', 'wage', 'wages', 'income', 'compensation', 'ctc', 'earnings', 'remuneration'],
  bonus: ['bonus', 'bonuses', 'incentive', 'incentives', 'commission'],
  gender: ['gender', 'sex'],
  age: ['age', 'ages'],
  department: ['department', 'departments', 'dept', 'division', 'divisions', 'team', 'teams'],
  role: ['role', 'roles', 'designation', 'position', 'job title'],
  level: ['level', 'levels', 'grade', 'grades', 'band', 'bands'],
  training: ['training', 'trainings', 'courses', 'learning'],
  promotion: ['promotion', 'promotions'],
  sales: ['sales', 'revenue', 'revenues', 'turnover', 'takings', 'billing', 'sold', 'gmv'],
  profit: ['profit', 'profits', 'earnings', 'net income', 'bottom line'],
  discount: ['discount', 'discounts', 'markdown', 'markdowns', 'rebate'],
  quantity: ['quantity', 'quantities', 'units', 'volume', 'pieces', 'qty'],
  shipCost: ['shipping cost', 'freight', 'delivery cost', 'postage'],
  shipMode: ['ship mode', 'shipping mode', 'delivery method', 'shipping method'],
  priority: ['priority', 'urgency'],
  orderDate: ['order date', 'purchase date'],
  market: ['market', 'markets'],
  region: ['region', 'regions', 'zone', 'zones', 'territory'],
  country: ['country', 'countries', 'nation', 'nations'],
  state: ['state', 'states', 'province'],
  city: ['city', 'cities', 'town', 'towns'],
  segment: ['segment', 'segments'],
  category: ['category', 'categories'],
  subCategory: ['sub category', 'sub categories', 'subcategory', 'subcategories'],
  product: ['product', 'products', 'item', 'items', 'sku'],
  company: ['company', 'companies', 'firm', 'firms', 'organisation', 'organization', 'organisations', 'organizations', 'enterprise', 'enterprises', 'corporation', 'business', 'businesses'],
  industry: ['industry', 'industries', 'sector', 'sectors', 'vertical', 'verticals', 'line of business'],
  customer: ['customer', 'customers', 'client', 'clients', 'buyer', 'buyers', 'shopper'],
  employee: ['employee', 'employees', 'staff', 'people', 'workers', 'headcount'],
  order: ['order', 'orders'],
  ...BIRD_SYNONYMS,
};

registerDomainSynonyms(Object.values(SYNONYMS));

/** Concepts a column name carries ("MonthlyIncome" carries salary). */
export function conceptsOfName(name: string): string[] {
  const nm = name.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_\-.]+/g, ' ');
  const base = CONCEPTS.filter(cp => (cp.name.test(nm) || cp.name.test(name)) && !(cp.not && (cp.not.test(nm) || cp.not.test(name)))).map(cp => cp.id);
  if (base.length) return base;
  const words = nm.toLowerCase().split(/\s+/).filter(Boolean);
  const lemmatized = words.map(w => lookupLemma(w) ?? w).join(' ');
  if (lemmatized !== nm.toLowerCase()) {
    return CONCEPTS.filter(cp => (cp.name.test(lemmatized)) && !(cp.not && cp.not.test(lemmatized))).map(cp => cp.id);
  }
  return [];
}
