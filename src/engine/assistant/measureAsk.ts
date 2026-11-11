// Reading a business question into measures, splits, row conditions and the kind of reasoning it
// asks for, then answering it with the numbers. This is the layer that lets Ask take the questions
// set in a data visualisation course ("which category and sub-category combinations lose money,
// and in which markets?", "at which discount band does the business start losing money?", "is late
// delivery a market problem or a ship-mode problem?", "recommend three actions to raise margin by
// 2 points") without any of them written down here: each is read from its parts.
//
//   measures  margin, average order value, units per order, % late, loss-making sales %, repeat
//             customer %, profit lost to discounts, any column's total or average, X as % of Y,
//             X per order / customer / unit, with last year, YoY %, running total, YTD, rank, share
//   splits    any column named, years / quarters / months of the main date, bands of a number
//             column ("discount band"), and combinations of them
//   rows      values named ("for Furniture", "in 2025") and conditions ("loss-making lines",
//             "discounted", "late", "discount above 20%")
//   reasoning which is highest or lowest, where a number first turns negative along an ordered
//             split, which of two splits explains more of the spread, what to do with each
//             loss-making item, which levers reach a margin target, what needs attention first

import type { Model } from '../model';
import type { Reply } from './types';
import type { Analysis, ResultTable, Cell } from '../analyst/types';
import type { Visual, VisualType, FieldRef } from '../types';
import { type Col } from '../analyst/frame';
import { serialToParts } from '../values';
import {
  contextOf, type Ctx, type Metric, type Dim, type Cond, type Row, type Fmt,
  total, average, minMax, ratio, margin, orderCount, distinctOf, rowCount, daysBetween, lateShare,
  condLoss, condProfitable, condNumber, condLate, both, where, shareWhere, repeatShare, lostToDiscounts, grossSales, topShare,
  timeOf, rankOf, shareOf, dimOf, dateDim, bandDim, bandFormula, tabulate, say, numberFormatOf, normText, escapeRe, fmtOf,
} from './metrics';

// ── what Ask builds in the report ───────────────────────────────────────

export interface BuildMeasure { name: string; formula: string; format?: string; folder?: string }
export interface BuildColumn { name: string; formula: string }
/** A visual whose values may name measures to be made first ({ measure: '@Name' }). */
export type BuildVisual = Omit<Visual, 'id' | 'layout'> & { layout?: Visual['layout'] };
export interface BuildPage { name: string; visuals: BuildVisual[]; drillThrough?: FieldRef[]; tooltip?: boolean }
export interface Build { tableId: string; measures: BuildMeasure[]; columns: BuildColumn[]; visuals: BuildVisual[]; page?: string; pages?: BuildPage[] }

// ── reading ─────────────────────────────────────────────────────────────

interface Mention { at: number; end: number; col: Col }

const WORDS_FOR: [RegExp, (c: Ctx) => Col | undefined][] = [
  [/\b(sales|revenue|turnover|takings)\b/, c => c.sales],
  [/\b(profits?|earnings|money made)\b/, c => c.profit],
  [/\b(quantity|quantities|units?|qty|items sold|volume)\b/, c => c.qty],
  [/\b(discounts?|discounting|markdowns?)\b/, c => c.discount],
  [/\b(shipping costs?|freight|shipping charges?|delivery costs?)\b/, c => c.shipCost],
];

/** Where each column is named in the text: by its heading, its singular or plural, or an everyday word for it. */
function mentions(c: Ctx, t: string): Mention[] {
  const out: Mention[] = [];
  const add = (re: RegExp, col: Col) => { re.lastIndex = 0; let m: RegExpExecArray | null; while ((m = re.exec(t))) out.push({ at: m.index, end: m.index + m[0].length, col }); };
  for (const col of c.f.sheetCols) {
    const n = normText(col.name);
    if (!n || n.length < 2) continue;
    const forms = new Set([n, n.replace(/y$/, 'ies'), n + 's', n + 'es', n.replace(/ name$/, ''), n.replace(/ name$/, '') + 's', n.replace(/ (id|code)$/, '') === n ? n : '']);
    // "Sub-Category" said as "sub category", "subcategory" or "sub categories"
    if (/ /.test(n)) { forms.add(n.replace(/ /g, '')); forms.add(n.replace(/y$/, 'ies').replace(/ /g, '')); }
    for (const f of forms) if (f) add(new RegExp(`\\b${escapeRe(f)}\\b`, 'g'), col);
  }
  for (const [re, pick] of WORDS_FOR) { const col = pick(c); if (col) add(new RegExp(re.source, 'g'), col); }
  // products and customers by name; ship modes said loosely
  if (c.product) add(/\b(products?|items?|skus?)\b/g, c.product);
  if (c.customer) { const named = c.f.sheetCols.find(x => /customer|client/i.test(x.name) && /name/i.test(x.name)) ?? c.customer; add(/\b(customers?|clients?|buyers?)\b/g, named); }
  if (c.shipMode) add(/\b(ship(ping)? (modes?|methods?|services?|class(es)?)|delivery (modes?|services?|methods?))\b/g, c.shipMode);
  // longest first, no overlaps
  out.sort((a, b) => a.at - b.at || (b.end - b.at) - (a.end - a.at));
  const kept: Mention[] = [];
  for (const m of out) if (!kept.some(k => m.at < k.end && m.end > k.at)) kept.push(m);
  return kept.sort((a, b) => a.at - b.at);
}

export interface Reading {
  metrics: Metric[];
  /** each entry is one table: its splits crossed */
  splits: Dim[][];
  cond?: Cond;
  /** what the rows are kept to, in words */
  scope: string[];
  dir?: 'asc' | 'desc';
  n?: number;
  recipe?: 'threshold' | 'problemOf' | 'itemActions' | 'plan' | 'attention' | 'growthRank' | 'affect' | 'losers';
  target?: number;
  actions?: number;
  chart?: VisualType;
  /** only the groups below zero ("which combinations lose money") */
  negativeOnly?: boolean;
  /** the reading went beyond a plain total by a column (worth answering here) */
  rich: boolean;
  years?: [number, number];
}

/** Charts only this layer makes from a sentence (the plain reader draws bars, lines, pies and heatmaps itself). */
const OWN_CHARTS = new Set<VisualType>(['filledMap', 'map', 'combo', 'comboStacked', 'gauge', 'kpi', 'percentBar', 'stackedArea', 'percentArea', 'goals', 'decomposition', 'keyInfluencers', 'slicer', 'table', 'multiCard', 'card', 'bullet', 'ribbon', 'matrix']);

const isCat = (col: Col) => col.p.type !== 'number' && col.p.role !== 'date';
const isNum = (col: Col) => col.p.type === 'number' && col.p.role !== 'date' && col.p.role !== 'id';

const CHART_WORDS: [RegExp, VisualType][] = [
  [/\bline and stacked column\b|\bstacked columns? (and|with) (a )?line\b/, 'comboStacked' as VisualType],
  [/\bline and (clustered )?column\b|\bcombo\b|columns? and (a )?line|line and columns?|\b(?:composite|combination|combined|dual ?axis|mixed) (?:chart|graph|visual|plot)\b/, 'combo'],
  [/\bgoals?\b|\bscorecard\b|\bmetrics visual\b/, 'goals' as VisualType],
  [/\bfilled map\b|\bchoropleth\b|\bshape map\b/, 'filledMap'], [/\b(bubble|azure|point|dot) map\b|\bmap\b.*\b(latitude|longitude|bubbles?)\b/, 'map'], [/\bmap\b/, 'filledMap'],
  [/\bscatter\b|\bbubble chart\b/, 'scatter'], [/\bheat ?map\b/, 'heatmap'], [/\bmatrix\b|\bpivot\b|\bcross ?tab\b/, 'matrix'],
  [/\btable\b/, 'table'], [/\bpie\b/, 'pie'], [/\bdonut\b|\bdoughnut\b/, 'donut'], [/\btree ?map\b/, 'treemap'],
  [/\bwaterfall\b/, 'waterfall'], [/\bfunnel\b/, 'funnel'], [/\bgauge\b/, 'gauge'], [/\bkpi\b/, 'kpi'],
  [/\b100 ?(percent)? stacked bar\b/, 'percentBar' as VisualType], [/\b100 ?(percent)? stacked column\b/, 'percentColumn'],
  [/\b100 ?(percent)? stacked area\b/, 'percentArea' as VisualType], [/\bstacked area\b/, 'stackedArea' as VisualType],
  [/\bstacked bar\b/, 'stackedBar'], [/\bstacked column\b/, 'stackedColumn'], [/\barea\b/, 'area'], [/\bribbon\b/, 'ribbon'],
  [/\b(clustered )?bar( chart)?\b/, 'bar'], [/\b(clustered )?column( chart)?\b/, 'column'], [/\bline( chart| graph)?\b/, 'line'],
  [/\bmulti ?row card\b/, 'multiCard'], [/\bcards?\b/, 'card'],
  [/\b(?:decompos\w*|decomp(?:\s+tree)?|break\s*down\s+tree|decision\s+tree|chain\s+tree)(?:\s+(?:chart|tree|visual|plot))?\b/, 'decomposition'],
  [/\bkey influencers?\b/, 'keyInfluencers'],
  [/\bslicers?\b/, 'slicer'], [/\bradar\b/, 'radar'], [/\bhistogram\b/, 'histogram'], [/\bbox ?plot\b/, 'boxPlot'], [/\bsankey\b/, 'sankey'], [/\bgantt\b/, 'gantt'], [/\bbullet\b/, 'bullet'],
];

/** A sentence that asks for something to be made in the report. */
export const MAKE_VERB = /^\s*(?:please\s+|can\s+you\s+|could\s+you\s+)?(?:make|create|build|add|insert|draw|plot|generate|design|set\s+up|put)\b/i;

/** The chart a sentence names, if any ("as a filled map", "line and clustered column"). */
export function chartNamed(t: string): VisualType | undefined {
  const n = normText(t);
  if (!/\b(chart|graph|plot|map|visual|matrix|table|pie|donut|doughnut|combo|scatter|heat ?map|tree ?map|waterfall|funnel|gauge|kpi|card|slicer|area|bar|column|line|ribbon|radar|histogram|sankey|gantt|bullet|decomposition|decomp|decompos\w*|chain tree|influencers?|goals?|scorecard)\b/.test(n)) return undefined;
  return CHART_WORDS.find(([re]) => re.test(n))?.[1];
}

/** Read the sentence. Null when there is nothing to work out (no number column, no measure word). */
export function readMeasures(question: string, model: Model, c0?: Ctx): { c: Ctx; r: Reading } | null {
  const c = c0 ?? contextOf(model, question);
  if (!c) return null;
  const raw = question;
  const t = ' ' + normText(raw) + ' ';
  const r: Reading = { metrics: [], splits: [], scope: [], rich: false };
  const ms: Metric[] = [];
  const push = (m: Metric | null | undefined, rich = true) => { if (m && !ms.some(x => x.key === m.key)) { ms.push(m); if (rich) r.rich = true; } };
  let used: [number, number][] = [];
  const take = (re: RegExp): RegExpExecArray | null => { const m = re.exec(t); if (m) used.push([m.index, m.index + m[0].length]); return m; };
  const free = (a: number, b: number) => !used.some(([x, y]) => a < y && b > x);

  // targets the question states for deliveries ("targets 1, 5, 9 and 15 days")
  if (c.shipMode) {
    const said = /late (?:means|is|if)[^.]*?more than (\d+) days?/.exec(t);
    if (said) { c.targets = new Map(); for (const v of new Set(c.f.txt(c.shipMode).filter(Boolean))) c.targets.set(v.toLowerCase(), +said[1]); }
    for (const v of new Set(c.f.txt(c.shipMode).filter(Boolean))) {
      const m = new RegExp(`\\b${escapeRe(normText(v))}\\b\\s*(?:is|=|of|in|within)?\\s*(\\d+)\\s*days?`).exec(t);
      if (m) { c.targets ??= new Map(); c.targets.set(v.toLowerCase(), +m[1]); }
    }
  }

  // ── row conditions ──
  const loss = condLoss(c), gain = condProfitable(c);
  let cond: Cond | undefined;
  const lossWords = /\b(loss ?making|lost money|lose money|loses money|losing money|unprofitable|in the red|negative profit|loss ?makers?|at a loss|lossmaking)\b/;
  if (c.discount) {
    const m = /\b(?:discounts?|discounted)\s*(?:of\s*)?(above|over|more than|greater than|at least|below|under|less than|at most|of)\s*(\d+(?:\.\d+)?)\s*(percent)?/.exec(t)
      ?? /\b(high(?:ly)?|heav(?:y|ily)|deep(?:ly)?|big) discount(?:s|ed)?\b/.exec(t);
    if (m) {
      used.push([m.index, m.index + m[0].length]);
      if (m[2]) {
        const pctCol = fmtOf(c, c.discount) === 'pct';
        const v = +m[2] / (m[3] || pctCol && +m[2] > 1 ? 100 : 1);
        const op = /above|over|more|greater/.test(m[1]) ? '>' : /least/.test(m[1]) ? '>=' : /below|under|less/.test(m[1]) ? '<' : /most/.test(m[1]) ? '<=' : '=';
        cond = condNumber(c, c.discount, op, v);
      } else cond = condNumber(c, c.discount, '>=', fmtOf(c, c.discount) === 'pct' ? 0.3 : 30, 'high-discount');
    } else if (/\b(discounted|with (a )?discounts?|that had (a )?discounts?|given (a )?discount)\b/.test(t) && !/\bnot discounted|without (a )?discount/.test(t)) cond = condNumber(c, c.discount, '>', 0, 'discounted');
    else if (/\b(not discounted|without (a )?discounts?|no discount|undiscounted|full price)\b/.test(t)) cond = condNumber(c, c.discount, '=', 0, 'full-price');
  }
  const lossAsCond = loss && /\b(lines?|rows?|orders?|transactions?|sales|items? sold)\b[^?.]{0,25}\b(that |which )?(lost|lose|loses|losing|were loss|are loss)|\b(loss ?making|unprofitable|losing) (order lines?|lines?|rows?|orders?|transactions?|sales)\b/.test(t);
  if (lossAsCond) cond = cond ? both(cond, loss!) : loss!;
  else if (gain && /\b(profitable|money making) (order lines?|lines?|rows?|orders?|transactions?)\b|\bfrom profitable\b/.test(t)) cond = cond ? both(cond, gain) : gain;
  if (/\b(late|delayed|overdue) (deliveries|orders|lines|shipments)\b|\bdelivered late\b|\barrived late\b/.test(t) && !/percent late|late percent|share of|how many|number of/.test(t)) { const lc = condLate(c); if (lc) cond = cond ? both(cond, lc) : lc; }

  // ── measures named by what they mean ──
  const P = c.profit, S = c.sales;
  if (take(/\b(average order value|avg order value|aov|average basket( size| value)?|basket (size|value)|(sales|revenue) per order|value per order|average sales? per order)\b/) && S && c.order) push(ratio(c, total(c, S), orderCount(c)!, 'Avg Order Value', 'money'));
  for (const m of t.matchAll(/\b(units?|quantity|items?|sales|revenue|profit|orders?|lines?|shipping cost|discount) per (order|customer|product|unit|line|item)\b/g)) {
    const what = m[1], per = m[2];
    // "orders per customer city" splits orders by the City column: not orders divided by customers
    const next = /^\s+([a-z]+)/.exec(t.slice((m.index ?? 0) + m[0].length))?.[1];
    if (next && c.model.wb.tables.some(tb => (c.model.dataset(tb.id)?.headers ?? []).some(h => { const w = h.toLowerCase(); return w === next || w === `${per} ${next}` || w === `${per}${next}`; }))) continue;
    used.push([m.index!, m.index! + m[0].length]);
    const num = /unit|quantity|item/.test(what) && per !== 'unit' ? (c.qty ? total(c, c.qty) : null) : /sales|revenue/.test(what) ? (S ? total(c, S) : null) : /profit/.test(what) ? (P ? total(c, P) : null) : /order/.test(what) ? orderCount(c) : /line/.test(what) ? rowCount(c) : /shipping/.test(what) ? (c.shipCost ? total(c, c.shipCost) : null) : /discount/.test(what) && c.discount ? average(c, c.discount) : null;
    const den = per === 'order' ? orderCount(c) : per === 'customer' && c.customer ? distinctOf(c, c.customer, 'Customer Count') : per === 'product' && c.product ? distinctOf(c, c.product, 'Product Count') : (per === 'unit' || per === 'item') && c.qty ? total(c, c.qty) : per === 'line' ? rowCount(c) : null;
    if (num && den && num !== den) push(ratio(c, num, den, `${cap(what === 'units' || what === 'items' || what === 'quantity' || what === 'unit' ? 'Units' : what.replace(/s$/, '') === 'order' ? 'Orders' : num.label.replace(/^Total |^Avg /, ''))} per ${cap(per)}`, num.fmt === 'money' ? 'money' : 'num'));
  }
  if (take(/\b(profit |gross )?margins?( percent| rate| ratio)?\b|\bprofitability\b|\bprofit percent(age)?\b|\breturn on sales\b/)) push(margin(c));
  if (take(/\b(repeat (customers?|buyers?|purchas\w*)( percent| rate| share)?|returning customers?|customers? (who|that) (ordered|bought) (more than )?(once|twice|again))\b/)) push(repeatShare(c));
  if (take(/\b(profit )?(lost|given up|destroyed) (to|on|through|by|from|due to) discount\w*|discounts? (destroy|cost|eat|erode|wipe|kill)\w*( the)?( most)? profit|loss(es)? (from|due to|on) discount\w*\b/)) push(lostToDiscounts(c));
  if (take(/\b(gross sales|sales before discount|list (price )?value|undiscounted sales|value before discount)\b/)) push(grossSales(c));
  const shipDays = take(/\b(avg |average )?(days to ship|shipping days|ship days|time to ship|days to dispatch|ship(ping)? time|processing time|order to ship)\b/);
  if (shipDays && c.orderDate && c.shipDate) push(daysBetween(c, c.orderDate, c.shipDate, 'Avg Days to Ship'));
  const delivDays = take(/\b(avg |average )?(days to deliver(y)?|delivery days|delivery time|time to deliver|lead time|days to arrive|order to delivery|delivery speed|deliver(y|ed)? (in|within) how many days)\b/);
  if (delivDays && c.orderDate && (c.deliveryDate || c.shipDate)) push(daysBetween(c, c.orderDate, (c.deliveryDate ?? c.shipDate)!, c.deliveryDate ? 'Avg Days to Deliver' : 'Avg Days to Ship'));
  if (/\btransit (time|days)\b/.test(t) && c.shipDate && c.deliveryDate) push(daysBetween(c, c.shipDate, c.deliveryDate, 'Avg Transit Days'));
  if (take(/\b(percent late|late percent|lateness|late deliver(y|ies)( percent| rate| share)?|late (rate|share)|share (of )?(orders |deliveries |lines )?(delivered |that (are|were|arrive|arrived) )?late|on time( delivery)?( percent| rate)?|delayed( deliveries)?|deliver(y|ed) (late|on time)|miss(es|ed)? (the |their )?(delivery )?targets?|how (often|many) .{0,30}late)\b/)) push(lateShare(c));
  if (/\bdeliver\w*\b|\bdelivery\b/.test(t) && /\bcompare\b/.test(t) && c.orderDate && (c.deliveryDate || c.shipDate) && !ms.some(m => m.fmt === 'days')) push(daysBetween(c, c.orderDate, (c.deliveryDate ?? c.shipDate)!, c.deliveryDate ? 'Avg Days to Deliver' : 'Avg Days to Ship'));
  const countOrders = take(/\b(order count|number of orders|how many orders|count of orders|orders count|total orders|no of orders)\b/);
  if (countOrders) push(orderCount(c), c.orderPairs);
  if (take(/\b(customer count|number of customers|how many customers|count of customers|total customers|unique customers)\b/) && c.customer) push(distinctOf(c, c.customer, 'Customer Count'), false);
  const lines = /\b(order lines|line count|number of (order )?lines|how many (order )?lines|number of rows|row count)\b/.exec(t);
  if (lines && !/\b(on|for|from|across|of|in|among)\s+(the\s+)?$/.test(t.slice(0, lines.index)) && !/^\s*(that|which|where|with)\b/.test(t.slice(lines.index + lines[0].length))) { used.push([lines.index, lines.index + lines[0].length]); push(rowCount(c), false); }
  // "how long does Same Day take", "is same day really same day": the days of that ship mode
  if (c.shipMode && c.orderDate && c.shipDate && /\b(really|actually|truly|how long|how fast|how quick(ly)?|take)\b/.test(t) && !ms.some(m => m.fmt === 'days')) {
    const modes = [...new Set(c.f.txt(c.shipMode).filter(Boolean))].filter(v => new RegExp(`\\b${escapeRe(normText(v))}\\b`).test(t));
    if (modes.length) { push(daysBetween(c, c.orderDate, c.shipDate, 'Avg Days to Ship')); if (c.deliveryDate) push(daysBetween(c, c.orderDate, c.deliveryDate, 'Avg Days to Deliver')); }
  }

  // "shipping cost as % of sales", "profit to sales ratio"
  for (const m of t.matchAll(/\b([a-z][a-z ]{1,30}?) (?:as )?(?:a )?(?:percent(?:age)?|share|ratio|proportion|%) of ([a-z][a-z ]{1,25}?)\b(?= by| per| for| in| across| and|\s*$| \?| each| over)/g)) {
    const a = mentions(c, m[1]).filter(x => isNum(x.col)).pop(), b = mentions(c, m[2]).filter(x => isNum(x.col))[0];
    if (a && b && a.col !== b.col) { used.push([m.index!, m.index! + m[0].length]); push(ratio(c, total(c, a.col), total(c, b.col), `${a.col.name} % of ${b.col.name}`)); }
  }

  // ── loss-making shares ("loss-making sales %", "% of orders that lose money") ──
  const shareCue = /\b(percent|share|proportion|ratio|rate|how much of|what part of|fraction)\b/;
  if (cond && shareCue.test(t.replace(/\d+(\.\d+)?\s*percent/g, ' ')) && !ms.length) {
    const what = /\borders?\b/.test(t) && orderCount(c) ? orderCount(c)! : /\b(lines?|rows?)\b/.test(t) ? rowCount(c) : S ? total(c, S) : rowCount(c);
    push(shareWhere(c, what, cond, `${cap(cond.label)} ${what.label.replace(/^Total /, '').replace(/^Order Count$/, 'Orders').replace(/^Order Lines$/, 'Lines')} %`));
    cond = undefined;
  }

  // ── plain columns ("average discount", "total sales and profit") ──
  const men = mentions(c, t);
  const numMen = men.filter(x => isNum(x.col) && free(x.at, x.end));
  for (const m of numMen) {
    const before = t.slice(Math.max(0, m.at - 22), m.at);
    const after = t.slice(m.end, m.end + 14);
    if (/\b(per|of each|band|bands|level|bucket|range|tier)\s*$/.test(before) && /band|level|bucket|range|tier/.test(after + before)) continue;
    if (/^\s*(band|bands|bucket|buckets|range|ranges|tier|tiers|level|levels)\b/.test(after)) continue;
    const avg = /\b(average|avg|mean|typical)\s*(of\s*)?(the\s*)?$/.test(before) || (m.col === c.discount && !/\b(total|sum|amount|given)\b\s*(of\s*)?(the\s*)?$/.test(before));
    const mm = /\b(max(imum)?|highest single|largest single)\s*$/.test(before) ? minMax(c, m.col, 'max') : /\b(min(imum)?|smallest single)\s*$/.test(before) ? minMax(c, m.col, 'min') : avg ? average(c, m.col) : total(c, m.col);
    push(mm, false);
  }

  // ── time, rank and share around the measures ──
  const yoy = /\b(yoy|year on year|year over year|y o y|annual growth|growth rate|growth|grow|grew|growing|increase over last year|vs last year|versus last year)\b/.test(t);
  const ly = /\b(ly|last year|prior year|previous year|same period last year|py)\b/.test(t) && /\b(profit|sales|revenue|\w+) (ly|last year|prior year|previous year)\b|\b(ly|last year|prior year|previous year) (profit|sales|revenue)\b/.test(t);
  const running = /\b(running total|cumulative|cumulatively|to date across|accumulated)\b/.test(t);
  const ytd = /\b(ytd|year to date)\b/.test(t);
  const ranked = /\b(rank|ranking|ranked)\b/.test(t);
  const share = /\b(share of (total|all)|percent of (total|all|grand total|the total)|contribut\w*|share)\b/.test(t) && !ms.some(m => m.share || m.key.startsWith('sharewhere'));
  const base = ms.filter(m => !m.time && !m.rank && !m.share);
  if (!base.length && (yoy || ly || running || ytd || ranked || share) && S) base.push(total(c, S));
  const timeMs: Metric[] = [];
  for (const m of base) {
    if (ly) { const x = timeOf(c, m, 'ly'); if (x) timeMs.push(x); }
    if (yoy && !/\b(grew|grow|growing|growth)\b[^.?]{0,25}\b(fastest|slowest|most|least|quickest)\b|\b(fastest|slowest|quickest)[- ](growing|growth)\b/.test(t)) { const x = timeOf(c, m, 'yoy'); if (x) timeMs.push(x); }
    if (running) { const x = timeOf(c, m, 'running'); if (x) timeMs.push(x); }
    if (ytd) { const x = timeOf(c, m, 'ytd'); if (x) timeMs.push(x); }
  }
  if (timeMs.length) { r.rich = true; for (const x of timeMs) push(x); }

  // ── splits ──
  const splitMen = men.filter(x => isCat(x.col) && x.col !== c.order && free(x.at, x.end));
  const valueHit = valuesNamed(c, raw, t);
  for (const v of valueHit) { c.rows = c.rows.filter(v.test); r.scope.push(v.label); }
  const years = [...t.matchAll(/\b(19|20)\d{2}\b/g)].map(m => +m[0]);
  const span = /\b(from|between)\s+((?:19|20)\d{2})\s+(?:to|and|until|through|till)\s+((?:19|20)\d{2})\b/.exec(t);
  if (span) r.years = [+span[2], +span[3]];
  else if (years.length === 1 && c.orderDate && /\b(in|for|during|of|year)\s+(19|20)\d{2}\b/.test(t)) {
    const y = years[0], d = c.f.num(c.orderDate);
    const keep = c.rows.filter(i => d[i] === d[i] && serialToYear(d[i]) === y);
    if (keep.length) { c.rows = keep; r.scope.push(`in ${y}`); }
  }
  const dims: Dim[] = [];
  const addDim = (d: Dim) => { if (!dims.some(x => x.key === d.key)) dims.push(d); };
  for (const m of splitMen) {
    // a value of the column was named ("for Furniture"): that column is a filter, not a split
    if (valueHit.some(v => v.col === m.col) && !new RegExp(`\\b(by|each|every|per|which|what|across|all) ${escapeRe(t.slice(m.at, m.end).trim())}`).test(t)) continue;
    addDim(dimOf(c, m.col));
  }
  // bands of a number column: "discount band", "by discount level", "how does discount affect"
  for (const m of men.filter(x => isNum(x.col))) {
    const after = t.slice(m.end, m.end + 14), before = t.slice(Math.max(0, m.at - 24), m.at);
    if (/^\s*(band|bands|bucket|buckets|range|ranges|tier|tiers|level|levels|group|groups)\b/.test(after) || (/\bhow (does|do|did)\s*(the\s*)?$/.test(before) && /\b(affect|impact|influence|change|drive|relate)/.test(t))) {
      const d = bandDim(c, m.col); addDim(d); r.rich = true;
      if (/\bhow (does|do|did)\b/.test(before)) r.recipe = 'affect';
    }
  }
  const dateCol = c.orderDate;
  if (dateCol) {
    if (/\b(by|each|every|per|across|over the|over)\s+(the\s+)?(calendar\s+)?years?\b|\byearly\b|\bannual(ly)?\b|\byear (by|on|over) year\b|\byoy\b|\bfrom (19|20)\d{2} to\b|\bgr[eo]w\w*\b/.test(t) || (yoy && !/\bfastest|slowest\b/.test(t)) || running) addDim(dateDim(c, dateCol, 'year'));
    else if (/\b(by|each|every|per)\s+(the\s+)?months?\b|\bmonthly\b|\bmonth (by|on|over) month\b/.test(t)) addDim(dateDim(c, dateCol, 'month'));
    else if (/\b(by|each|every|per)\s+(the\s+)?quarters?\b|\bquarterly\b/.test(t)) addDim(dateDim(c, dateCol, 'quarter'));
  }

  // ── what is asked of them ──
  const topN = /\b(top|bottom|best|worst|highest|lowest|biggest|largest|smallest)\s+(\d+)\b/.exec(t);
  if (topN) { r.n = +topN[2]; r.dir = /bottom|worst|lowest|smallest/.test(topN[1]) ? 'asc' : 'desc'; }
  else if (/\b(most|highest|top|best|biggest|largest|leads?|leading|fastest|greatest|maximum)\b/.test(t)) r.dir = 'desc';
  else if (/\b(least|lowest|bottom|worst|smallest|slowest|weakest|minimum|fewest)\b/.test(t)) r.dir = 'asc';
  const lossy = lossWords.test(t);
  if (lossy && !lossAsCond && dims.length) {
    // "which products are the biggest loss-makers", "which combinations lose money": the groups below zero
    if (!ms.length && P) push(total(c, P), false);
    r.negativeOnly = /\b(lose|loses|losing|lost|loss ?making|unprofitable|loss ?makers?|in the red)\b/.test(t);
    r.dir = 'asc';
    r.recipe = 'losers';
    r.rich = true;
  }
  if (/\b(start|starts|begin|begins|starting)\s+(to\s+)?(los\w+|mak\w+ (a )?loss|go(ing)? negative|be(ing)? unprofitable)|\bbreak ?even\b|\bturns? (negative|unprofitable|to a loss)\b|\bbecomes? (negative|unprofitable|loss)\b|\bat (what|which) (point|level|band)\b/.test(t)) { r.recipe = 'threshold'; r.rich = true; }
  const prob = /\b(?:a|an)\s+([a-z][a-z ]{1,25}?)\s+(?:problem|issue)\s+or\s+(?:a|an)\s+([a-z][a-z ]{1,25}?)\s+(?:problem|issue)\b/.exec(t) ?? /\bdriven by\s+([a-z][a-z ]{1,25}?)\s+or\s+(?:by\s+)?([a-z][a-z ]{1,25}?)\b/.exec(t);
  if (prob) {
    const a = mentions(c, prob[1]).find(x => isCat(x.col)), b = mentions(c, prob[2]).find(x => isCat(x.col));
    if (a && b && a.col !== b.col) {
      dims.length = 0; addDim(dimOf(c, a.col)); addDim(dimOf(c, b.col)); r.recipe = 'problemOf'; r.rich = true;
      const late = /\blate|lateness|delay/.test(t) ? lateShare(c) : null;
      if (late) { ms.length = 0; push(late); } else if (!ms.length && /deliver/.test(t) && c.orderDate && (c.deliveryDate || c.shipDate)) push(daysBetween(c, c.orderDate, (c.deliveryDate ?? c.shipDate)!, 'Avg Days to Deliver'));
    }
  }
  if (/\b(re ?price|repriced|repricing|discount(ed)? less|drop(ped)?|discontinu\w*|delist\w*|stop selling|what should (we|i) do with)\b/.test(t) && P) { r.recipe = 'itemActions'; r.rich = true; }
  const plan = /\b(recommend|suggest|propose|give|list)\b[^.?]{0,40}\b(actions?|steps?|levers?|ways?|ideas?|initiatives?)\b/.exec(t) ?? /\bhow (can|could|do|should) (we|i|the business|the company)\b[^.?]{0,30}\b(raise|improve|increase|lift|grow|boost)\b[^.?]{0,20}\b(margin|profit)/.exec(t);
  if (plan && P && S) {
    r.recipe = 'plan'; r.rich = true;
    const k = /\b(two|three|four|five|2|3|4|5)\b/.exec(t.slice(plan.index!, plan.index! + 60));
    r.actions = k ? ({ two: 2, three: 3, four: 4, five: 5 } as Record<string, number>)[k[1]] ?? +k[1] : 3;
    const pts = /\b(\d+(?:\.\d+)?)\s*(percentage points?|pp|points?|percent(age)?)\b/.exec(t);
    if (pts) r.target = +pts[1] / 100;
  }
  if (/\bneeds? (the most )?attention|\bact on first|\bfix first|\bscorecard\b/.test(t) && !/\bgoals?\b|\btargets?\b/.test(t) && dims.length) { r.recipe = r.recipe ?? 'attention'; r.rich = true; }
  if ((/\b(grew|grow|growing|growth)\b[^.?]{0,25}\b(fastest|slowest|most|least|highest|lowest|best|worst|quickest)\b|\b(fastest|slowest|quickest|highest|lowest|most|least)[- ](growing|growth)\b/.test(t)) && dims.some(d => !d.date) && c.orderDate) { r.recipe = 'growthRank'; r.rich = true; }
  if (/\bcontribut\w*\b/.test(t) && ms.length) { for (const m of [...ms]) if (m.additive) push(shareOf(c, m)); }

  // "rank each sub-category by profit within its category"
  if (ranked && dims.length) {
    const within = /\b(within|inside|in) (its|their|each|the same) ([a-z ]{3,25}?)\b(?=\s*$| and| by|\?|,)/.exec(t);
    let w: Dim | undefined;
    if (within) { const mm = mentions(c, within[3]).find(x => isCat(x.col)); if (mm) { w = dims.find(d => d.col === mm.col) ?? dimOf(c, mm.col); const at = dims.indexOf(w); if (at >= 0) dims.splice(at, 1); dims.unshift(w); } }
    const target = dims.find(d => d !== w && !d.date) ?? dims[0];
    const m0 = ms.find(m => !m.time && !m.rank && !m.share) ?? (P ? total(c, P) : S ? total(c, S) : null);
    if (m0 && target) { if (!ms.includes(m0)) ms.unshift(m0); push(rankOf(c, m0, target, w, /\b(asc|ascending|1 (is|=) (the )?(biggest|largest) loss|biggest loss)\b/.test(t))); }
  }
  // "each segment's share of total sales", "% of category within market"
  if (share && dims.length) {
    const within = /\b(within|inside|of) (its|their|each) ([a-z ]{3,25}?)\b(?=\s*$| and| by|\?|,)/.exec(t);
    let w: Dim | undefined;
    if (within) { const mm = mentions(c, within[3]).find(x => isCat(x.col)); if (mm) { w = dims.find(d => d.col === mm.col) ?? dimOf(c, mm.col); if (!dims.includes(w)) dims.unshift(w); } }
    const m0 = ms.find(m => m.additive && !m.time) ?? (S ? total(c, S) : null);
    if (m0) { if (!ms.includes(m0)) ms.unshift(m0); if (!/\bcontribut/.test(t) || w) push(shareOf(c, m0, dims.find(d => d !== w), w)); }
  }
  // "top 10 products share of sales"
  if (r.n && /\bshare\b/.test(t) && dims.length === 1 && !dims[0].date) {
    const m0 = ms.find(m => m.additive) ?? (S ? total(c, S) : null);
    if (m0) { ms.length = 0; push(topShare(c, m0, dims[0], r.n)); dims.length = 0; r.n = undefined; }
  }

  // splits: crossed when the sentence pairs them, otherwise one table each
  const crossed = /\bcombinations?\b|\bcombined\b|\bpairs?\b|\bwithin\b|\bhierarch\w*|\bmatrix\b|\bheat ?map\b|\bin which\b|\bfor each\b.*\bby\b| x |×|→|->|\bby [a-z ]+ and [a-z ]+\b|\bby [a-z ]+ (,|then) [a-z ]+\b/.test(t)
    || r.recipe === 'problemOf' || ms.some(m => m.rank?.within || m.share?.within);
  const timeDim = dims.find(d => d.date);
  const plainDims = dims.filter(d => !d.date);
  if (r.recipe === 'problemOf') r.splits = [plainDims];
  else if (crossed && plainDims.length > 1) r.splits = [plainDims, ...(timeDim ? [[timeDim]] : [])];
  else if (timeDim && plainDims.length && (ms.some(m => m.time) || r.recipe === 'growthRank')) r.splits = [...plainDims.map(d => [d]), [timeDim]];
  else if (timeDim && plainDims.length) r.splits = plainDims.map(d => [d, timeDim]);
  else r.splits = dims.length ? (timeDim && !plainDims.length ? [[timeDim]] : plainDims.map(d => [d])) : [];
  if (r.splits.some(s => s.length > 1) || r.splits.length > 1) r.rich = true;
  if (ms.length > 1 && dims.length) r.rich = true;
  if (cond) {
    // a condition with a measure: the measure counted on those rows ("average discount on loss-making lines")
    const inner = ms.filter(m => !m.time && !m.rank && !m.share);
    // a plain count of the rows that meet it ("how many orders lost money") is the plain reader's
    const plainCount = inner.length === 1 && inner[0].fmt === 'count' && !dims.length;
    if (inner.length) { for (const m of inner) ms[ms.indexOf(m)] = where(c, m, cond, `${m.label} (${cond.label})`); if (!plainCount) r.rich = true; else r.rich = r.rich && ms.length > 1; }
    else { r.cond = cond; if (dims.length) r.rich = true; }
  }
  // one row per order: per-order figures are plain averages, which the plain reader answers
  const oc = orderCount(c);
  if (oc && ms.length === 1 && ms[0].deps.includes(oc) && !dims.length && oc.calc(c.rows) === c.rows.length) r.rich = false;
  // "sales ytd" on its own is the plain reader's ("so far this year")
  if (ms.length && ms.every(m => m.time === 'ytd' || (!m.time && ms.some(x => x.base === m))) && !dims.length) r.rich = false;
  r.chart = chartNamed(raw);
  if (r.chart && OWN_CHARTS.has(r.chart) && (ms.length || dims.length)) r.rich = true;
  if (r.chart && /\b(make|create|build|add|insert|draw|put|plot|show)\b/.test(t) && (ms.length > 1 || dims.length > 1)) r.rich = true;
  // "make a pie chart of sales by segment": asked to be made, so it is built
  if (r.chart && MAKE_VERB.test(raw) && (ms.length || dims.length)) r.rich = true;
  // "a goals scorecard of sales against a target of 5,000,000": the target as a measure
  const goal = r.chart === 'goals' && ms[0] ? /\b(?:target|goal)\s+(?:of\s+)?(?:is\s+)?\$?([\d][\d,]*(?:\.\d+)?)\s*(k|m|mn|million|thousand|bn|billion|%)?/i.exec(raw) : null;
  if (goal && ms[0]) {
    const unit = (goal[2] ?? '').toLowerCase();
    const n = +goal[1].replace(/,/g, '') * (unit === 'k' || unit === 'thousand' ? 1e3 : unit === 'm' || unit === 'mn' || unit === 'million' ? 1e6 : unit === 'bn' || unit === 'billion' ? 1e9 : unit === '%' ? 0.01 : 1);
    const base = ms[0];
    ms.splice(1, 0, { key: `target:${base.key}:${n}`, label: `${base.label} Target`, fmt: base.fmt, calc: () => n, dax: String(n), deps: [], note: `a fixed target of ${say(base.fmt, n)}` });
  }
  r.metrics = ms;
  return { c, r };
}

function serialToYear(s: number): number { return serialToParts(s).y; }

/** Values of a column the sentence names ("Furniture", "the US market", "Technology sales"). */
function valuesNamed(c: Ctx, raw: string, t: string): { col: Col; label: string; test: (i: number) => boolean }[] {
  const out: { col: Col; label: string; test: (i: number) => boolean }[] = [];
  for (const col of c.f.sheetCols) {
    if (!isCat(col) || col === c.order || col === c.customer || col.p.distinct > 400) continue;
    const vals = [...new Set(c.f.txt(col).filter(Boolean))];
    if (vals.length < 2 || vals.length > 400) continue;
    const colWords = normText(col.name);
    const hits: string[] = [];
    for (const v of vals) {
      const n = normText(v);
      if (n.length < 2 || /^\d+$/.test(n)) continue;
      const re = new RegExp(`\\b${escapeRe(n)}\\b`);
      if (!re.test(t)) continue;
      // a value written as the data writes it (capitals), or said with its column ("high priority"), or after "for/in/only"
      const asWritten = new RegExp(`(^|[^A-Za-z])${escapeRe(v.trim())}([^A-Za-z]|$)`).test(raw) && /[A-Z]/.test(v);
      const withCol = new RegExp(`\\b${escapeRe(n)} ${escapeRe(colWords)}|\\b${escapeRe(colWords)} (is |=|of )?${escapeRe(n)}\\b`).test(t);
      const after = new RegExp(`\\b(for|in|only|within|of|where|from) (the )?${escapeRe(n)}\\b`).test(t);
      // short everyday words ("High", "Central") need more than their spelling
      const common = /^(high|low|medium|central|north|south|east|west|other|all|none|yes|no|consumer|standard)$/i.test(n);
      // a value of several words ("same day", "home office") is distinctive however it is typed
      const phrase = / /.test(n) && n.length >= 6;
      if ((asWritten && !common) || withCol || phrase || (after && n.length > 3)) hits.push(v);
    }
    if (!hits.length || hits.length === vals.length) continue;
    const tx = c.f.txt(col), set = new Set(hits);
    out.push({ col, label: `${hits.join(' and ')}`, test: i => set.has(tx[i]) });
  }
  return out;
}

// ── answering ───────────────────────────────────────────────────────────

const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);
const listOf = (xs: string[]) => (xs.length <= 1 ? xs.join('') : `${xs.slice(0, -1).join(', ')} and ${xs[xs.length - 1]}`);

interface Answer { text: string; points: string[]; tables: ResultTable[]; build: Build; analysisTitle: string }

function tableOf(title: string, dims: Dim[], metrics: Metric[], rows: Row[], chart?: ResultTable['chart'], note?: string): ResultTable {
  return {
    title, headers: [...dims.map(d => d.label), ...metrics.map(m => m.label)],
    rows: rows.map(r => [...r.parts, ...r.values.map(v => (v === v && isFinite(v) ? +v.toFixed(6) : null))] as Cell[]),
    formats: [...dims.map(() => undefined), ...metrics.map(m => numberFormatOf(m.fmt))],
    chart: chart ?? (dims.length === 1 && metrics.length ? { label: 0, value: dims.length, type: dims[0].date ? 'line' : 'bar' } : undefined), note,
  };
}

/** Every measure a set of measures needs, dependencies first, as report measures. */
function measuresFor(ms: Metric[]): BuildMeasure[] {
  const out: BuildMeasure[] = [];
  const seen = new Set<string>();
  const visit = (m: Metric) => {
    if (seen.has(m.label)) return;
    seen.add(m.label);
    for (const d of m.deps) visit(d);
    out.push({ name: m.label, formula: m.dax, format: numberFormatOf(m.fmt), folder: m.time ? 'Time' : m.rank || m.share ? 'Ratios' : m.fmt === 'pct' ? 'Ratios' : 'KPIs' });
  };
  for (const m of ms) visit(m);
  return out;
}

const mref = (m: Metric): FieldRef => ({ measure: `@${m.label}`, label: m.label });

/** A category field for a split; bands become a calculated column made first. */
function catRef(c: Ctx, d: Dim, cols: BuildColumn[]): FieldRef | null {
  if (d.col) return { table: c.tableId, column: d.col.name };
  if (d.date) return { table: c.tableId, column: d.date.col.name, dateLevel: d.date.level === 'month' ? 'yearMonth' : d.date.level };
  if (d.band) { if (!cols.some(x => x.name === d.label)) cols.push({ name: d.label, formula: bandFormula(d) }); return { table: c.tableId, column: d.label }; }
  return null;
}

/** The visual that shows a table best, or the one the sentence asked for. */
export function visualFor(c: Ctx, dims: Dim[], ms: Metric[], cols: BuildColumn[], asked?: VisualType, title?: string, opts: { dir?: 'asc' | 'desc'; n?: number } = {}): BuildVisual | null {
  // a time split goes along the axis ("sales by year and category" is years across, a stack per category)
  if (dims.length > 1 && asked && !['matrix', 'heatmap', 'table', 'scatter', 'decomposition', 'keyInfluencers'].includes(asked)) dims = [...dims.filter(d => d.date), ...dims.filter(d => !d.date)];
  const cats = dims.map(d => catRef(c, d, cols)).filter((x): x is FieldRef => !!x);
  if (cats.length !== dims.length) return null;
  const vals = ms.map(mref);
  const base: BuildVisual = { type: 'column', title, category: [], values: [], filters: [], format: { showLegend: true, showLabels: false } };
  const geo = dims.length === 1 && dims[0].col && /country|nation|state|province|county|district/i.test(dims[0].col.name);
  const pctAndAmount = ms.length >= 2 && ms.some(m => m.fmt === 'pct') && ms.some(m => m.fmt !== 'pct');
  let type: VisualType = asked ?? (
    !dims.length ? (ms.length > 1 ? 'multiCard' : 'card')
      : dims.length >= 2 && !dims.some(d => d.date) ? 'matrix'
      : dims.length >= 2 ? 'line'
      : dims[0].date ? (pctAndAmount ? 'combo' : 'line')
      : pctAndAmount ? 'combo'
      : geo && ms.length === 1 ? 'filledMap'
      : ms.some(m => m.rank) || ms.length > 2 ? 'table'
      : 'bar');
  if (type === 'scatter' && ms.length >= 2) return { ...base, type, category: cats.slice(-1), series: cats.length > 1 ? cats[0] : undefined, values: [vals[0]], secondary: [vals[1]], ...(ms[2] ? { size: vals[2] } as object : {}), format: { ...base.format } };
  if (type === 'comboStacked') {
    const lines = ms.filter(m => m.fmt === 'pct'), cols2 = ms.filter(m => m.fmt !== 'pct');
    const lineMs = lines.length ? lines : ms.length > 1 ? ms.slice(-1) : [];
    const colMs = cols2.filter(m => !lineMs.includes(m));
    return { ...base, type, category: cats.slice(0, 1), series: cats[1], values: (colMs.length ? colMs : ms.slice(0, 1)).map(mref), secondary: lineMs.map(mref), sort: { by: 'category', dir: 'asc' } };
  }
  if (type === 'goals') return { ...base, type, category: cats.slice(0, 1), values: vals.slice(0, 1), secondary: vals.slice(1, 2), format: { ...base.format, lowerIsBetter: ms[0]?.lowerIsBetter } };
  if (type === 'combo') {
    const lines = ms.filter(m => m.fmt === 'pct'), cols2 = ms.filter(m => m.fmt !== 'pct');
    return { ...base, type, category: cats.slice(0, 1), values: (cols2.length ? cols2 : ms.slice(0, 1)).map(mref), secondary: (lines.length ? lines : ms.slice(1)).map(mref), sort: { by: 'category', dir: 'asc' } };
  }
  if (type === 'matrix' || type === 'heatmap') return { ...base, type, category: cats.slice(0, -1).length ? cats.slice(0, -1) : cats, series: cats.length > 1 ? cats[cats.length - 1] : undefined, values: type === 'heatmap' ? vals.slice(0, 1) : vals, format: { ...base.format, colorScale: true, stepped: true } };
  if (type === 'filledMap' && geo) return { ...base, type, category: cats.slice(0, 1), values: vals.slice(0, 1), format: { ...base.format, diverging: ms[0].fmt === 'money' || ms[0].fmt === 'pct' } as Visual['format'] };
  // nothing to explain by named: the columns of a few values each (Category, Segment, Ship Mode)
  if ((type === 'decomposition' || type === 'keyInfluencers') && !cats.length) cats.push(...c.f.sheetCols.filter(x => isCat(x) && x.p.distinct >= 2 && x.p.distinct <= 30).sort((a, b) => a.p.distinct - b.p.distinct).slice(0, 5).map(x => ({ table: c.tableId, column: x.name })));
  if (type === 'decomposition') return { ...base, type, category: cats, values: vals.slice(0, 1) };
  if (type === 'keyInfluencers') { const m0 = ms[0]; const col = m0.key.startsWith('sum:') || m0.key.startsWith('avg:') ? m0.key.slice(4) : undefined; return { ...base, type, category: cats, values: col ? [{ table: c.tableId, column: col }] : vals.slice(0, 1) }; }
  if (type === 'filledMap' && dims.length && !geo) type = 'map';
  if (type === 'map') return { ...base, type, category: cats.slice(0, 1), values: vals.slice(0, 1), series: cats[1] };
  if (type === 'kpi') return { ...base, type, category: cats.filter((_, i) => dims[i].date).slice(0, 1), values: vals.slice(0, 1), secondary: vals.slice(1, 2), sort: { by: 'category', dir: 'asc' } };
  if (type === 'card' || type === 'multiCard' || type === 'gauge') return { ...base, type: ms.length > 1 && type === 'card' ? 'multiCard' : type, values: type === 'gauge' ? vals.slice(0, 1) : vals, ...(type === 'gauge' && vals[1] ? { secondary: vals.slice(1, 2) } : {}) };
  if (type === 'slicer') return { ...base, type, category: cats.slice(0, 1) };
  if (type === 'table') return { ...base, type, category: cats, values: vals, format: { ...base.format, colorScale: ms.some(m => m.fmt === 'pct') } };
  const timeLike = dims.some(d => d.date || d.band);
  return {
    ...base, type, category: cats.slice(0, 1), series: cats.length > 1 ? cats[1] : undefined, values: vals,
    sort: timeLike ? { by: 'category', dir: 'asc' } : { by: 'value', dir: opts.dir ?? 'desc' }, topN: opts.n ?? (timeLike ? undefined : dims[0]?.col && dims[0].col.p.distinct > 25 ? 15 : undefined),
    format: { ...base.format, showLabels: !timeLike && ms.length === 1 },
  };
}

/** The questions inside one sentence: "Which markets lead on sales, and how fast did sales grow?" is two. */
export function splitClauses(q: string): string[] {
  const parts = q.replace(/\s+/g, ' ').split(/\?\s+(?=\S)|;\s+|,\s*and\s+(?=(?:how|what|which|where|why|is|are|was|were|does|do|did|should|can|could|at\s+which|at\s+what)\b)/i).map(x => x.trim().replace(/[?.]+$/, '')).filter(x => x.split(' ').length >= 3);
  return parts.length ? parts : [q];
}

/** Answer a question about measures. Null when it is not one this layer understands better than the plain reader. */
export function answerMeasures(question: string, model: Model): Reply | null {
  // "why is Client Q losing money?" is for the reasons reader
  if (/^\s*(and\s+)?why\b|\bhow come\b/i.test(question)) return null;
  const clauses = splitClauses(question);
  if (clauses.length <= 1) return answerOne(question, model);
  const replies: Reply[] = [];
  let prev = '';
  for (const cl of clauses.slice(0, 5)) {
    // "Should they be repriced?" carries on from the clause before it
    let one = /\b(they|them|those|these|their|its|it)\b/i.test(cl) && prev ? answerOne(`${prev} ${cl}`, model) : null;
    one ??= answerOne(cl, model);
    if (one) replies.push(one);
    prev = cl;
  }
  if (!replies.length) return null;
  if (replies.length === 1) return replies[0];
  const build: Build = { tableId: replies.find(x => x.build)?.build?.tableId ?? '', measures: [], columns: [], visuals: [] };
  for (const x of replies) if (x.build) {
    for (const m of x.build.measures) if (!build.measures.some(y => y.name === m.name)) build.measures.push(m);
    for (const col of x.build.columns) if (!build.columns.some(y => y.name === col.name)) build.columns.push(col);
    for (const v of x.build.visuals) if (!build.visuals.some(y => JSON.stringify(y) === JSON.stringify(v))) build.visuals.push(v);
  }
  return {
    text: replies.map(x => x.text).join(' '),
    points: replies.flatMap(x => x.points.slice(0, 4)),
    confidence: Math.min(...replies.map(x => x.confidence)),
    followUps: replies[replies.length - 1].followUps,
    analyst: { analyses: replies.flatMap(x => x.analyst?.analyses ?? []), lacking: [] },
    build: build.visuals.length || build.measures.length ? build : undefined,
  };
}

/** "add slicers for market and segment": one slicer per field named. */
function slicersAsked(question: string, model: Model): Reply | null {
  if (!MAKE_VERB.test(question) || chartNamed(question) !== 'slicer') return null;
  const c = contextOf(model, question);
  if (!c) return null;
  const t = ` ${normText(question)} `;
  const found = mentions(c, t).sort((a, b) => a.at - b.at).map(m => m.col).filter((col, i, all) => all.indexOf(col) === i && col.p.type !== 'number');
  const dateWord = /\b(year|years|month|months|quarter|date)\b/.exec(t);
  const fields: FieldRef[] = found.filter(col => col.p.role !== 'date').map(col => ({ table: c.tableId, column: col.name }));
  if (dateWord && c.orderDate) fields.unshift({ table: c.tableId, column: c.orderDate.name, ...(/year/.test(dateWord[1]) ? { dateLevel: 'year' as const } : /month/.test(dateWord[1]) ? { dateLevel: 'yearMonth' as const } : /quarter/.test(dateWord[1]) ? { dateLevel: 'quarter' as const } : {}) });
  if (!fields.length) return null;
  const visuals: BuildVisual[] = fields.map(f => ({ type: 'slicer', title: f.dateLevel === 'year' ? 'Year' : f.column, category: [f], values: [], filters: [], format: { slicerStyle: f.dateLevel || f.column === c.orderDate?.name ? 'buttons' : 'dropdown' } }));
  const names = visuals.map(v => v.title!);
  return { text: `A slicer for ${names.join(', ').replace(/, ([^,]*)$/, ' and $1')}: picking a value filters every visual on the page.`, points: [], followUps: [], confidence: 0.9, build: { tableId: c.tableId, measures: [], columns: [], visuals } };
}

function answerOne(question: string, model: Model): Reply | null {
  const sl = slicersAsked(question, model);
  if (sl) return sl;
  // how it should look ("with diverging colours", "conditional formatting on profit margin") is not what to work out
  const looks = /\s*,?\s*\b(?:with|and|using|plus)?\s*(?:conditional formatting|colou?r scales?|data bars|diverging colou?rs?|red for (?:losses|negatives?)[^,.;]*)(?:\s+(?:on|for)\s+([^,.;]+))?/gi;
  const looksAsked = [...question.matchAll(looks)];
  if (looksAsked.length) question = question.replace(looks, ' ').replace(/\s+/g, ' ').trim();
  const read = readMeasures(question, model);
  if (!read) return null;
  const { c, r } = read;
  if (!r.rich || (!r.metrics.length && !r.recipe)) return null;
  if (!c.rows.length) return { text: `No rows match ${listOf(r.scope)}.`, points: [], followUps: [], confidence: 0.6 };
  let a: Answer | null = null;
  try {
    a = r.recipe === 'plan' ? planAnswer(c, r)
      : r.recipe === 'itemActions' ? itemActions(c, r)
      : r.recipe === 'problemOf' ? problemOf(c, r)
      : r.recipe === 'threshold' ? threshold(c, r)
      : r.recipe === 'growthRank' ? growthRank(c, r)
      : r.recipe === 'attention' ? attention(c, r)
      : general(c, r, question);
  } catch (e) { void e; a = null; }
  if (!a) return null;
  for (const m of looksAsked) {
    const what = m[0].toLowerCase();
    const mode = /diverg|red for/.test(what) ? 'diverging' : /data bars/.test(what) ? 'bars' : 'scale';
    const on = m[1] ? readMeasures(m[1], model, { ...c, scope: [], notes: [] })?.r.metrics : undefined;
    const target = on?.length ? a.build.measures.find(x => on.some(o => o.label === x.name))?.name ?? on[on.length - 1].label : undefined;
    for (const v of a.build.visuals) {
      if (target && (v.type === 'table' || v.type === 'matrix')) v.format = { ...v.format, colorScale: false, cfColumns: { ...(v.format.cfColumns ?? {}), [target]: mode } };
      else if (mode === 'diverging') v.format = { ...v.format, diverging: true, ...(v.type === 'matrix' || v.type === 'table' ? { colorScale: true } : {}) };
      else if (mode === 'bars') v.format = { ...v.format, dataBars: true, colorScale: false };
      else v.format = { ...v.format, colorScale: true };
    }
  }
  if (c.orderPairs && a.build.measures.some(m => m.name === 'Order Count') && !a.points.some(p => /Order ID/.test(p))) a.points.push(`${c.order!.name} repeats across customers, so orders are counted as different ${c.order!.name} and ${c.customer!.name} pairs.`);
  if (r.scope.length) a.text = `${cap(listOf(r.scope))}: ${a.text}`;
  const analysis: Analysis = { intent: 'measures', title: a.analysisTitle, question, table: c.f.name, headline: a.text, findings: a.points, actions: [], tables: a.tables, used: [], gaps: [], assumptions: [] };
  const plain = a.build.visuals[0] && !a.build.measures.length && !a.build.columns.length ? a.build.visuals[0] : undefined;
  return {
    text: a.text, points: a.points.slice(0, 8), confidence: 0.85, followUps: followUpsFor(c, r),
    analyst: a.tables.length ? { analyses: [analysis], lacking: [] } : undefined,
    build: a.build.visuals.length || a.build.measures.length ? a.build : undefined,
    ...(plain ? { visual: plain as Omit<Visual, 'id' | 'layout'> } : {}),
  };
}

function followUpsFor(c: Ctx, r: Reading): string[] {
  const out: string[] = [];
  const m = r.metrics[0]?.label.toLowerCase();
  if (m && c.orderDate && !r.splits.some(s => s.some(d => d.date))) out.push(`${m} by year`);
  if (c.discount && c.profit && r.recipe !== 'threshold') out.push('at which discount band do we start losing money?');
  if (c.shipMode && c.orderDate && r.recipe !== 'problemOf') out.push('is late delivery a market problem or a ship mode problem?');
  if (c.profit && c.sales && r.recipe !== 'plan') out.push('recommend three actions to raise profit margin by 2 points');
  return out.slice(0, 3);
}

// ── general: measures by splits ──

function general(c: Ctx, r: Reading, question: string): Answer | null {
  const ms = r.metrics.length ? r.metrics : c.sales ? [total(c, c.sales)] : [];
  if (!ms.length) return null;
  const build: Build = { tableId: c.tableId, measures: measuresFor(ms), columns: [], visuals: [] };
  const tables: ResultTable[] = [];
  const points: string[] = [];
  let text = '';
  const lead = ms.find(m => !m.time && !m.rank && !m.share) ?? ms[0];
  const rows0 = r.cond ? c.rows.filter(r.cond.test) : c.rows;
  if (r.cond) points.push(`Only rows with ${r.cond.words} are counted (${rows0.length.toLocaleString('en-US')} of ${c.rows.length.toLocaleString('en-US')}).`);

  if (!r.splits.length) {
    // single figures
    const parts = ms.map(m => {
      if (m.time === 'yoy' || m.time === 'ly' || m.time === 'yoyChange') {
        const y = latestYears(c, rows0);
        if (!y) return `${m.label} needs a date`;
        const d = c.f.num(c.orderDate!);
        const cur = m.base!.calc(rows0.filter(i => serialToYear(d[i]) === y.last)), prev = m.base!.calc(rows0.filter(i => serialToYear(d[i]) === y.last - 1));
        const v = m.time === 'ly' ? prev : m.time === 'yoy' ? (prev ? (cur - prev) / Math.abs(prev) : NaN) : cur - prev;
        return `${m.label} for ${y.last} is ${say(m.fmt, v)}${m.time === 'yoy' ? ` (${say(m.base!.fmt, cur)} against ${say(m.base!.fmt, prev)} in ${y.last - 1})` : ''}`;
      }
      if (m.time === 'ytd') {
        const y = latestYears(c, rows0); const d = c.f.num(c.orderDate!);
        return `${m.label} (${y?.last}) is ${say(m.fmt, m.base!.calc(rows0.filter(i => serialToYear(d[i]) === y?.last)))}`;
      }
      return `${m.label} is ${say(m.fmt, m.calc(rows0))}`;
    });
    text = `${parts.join('; ')}.`;
    for (const m of ms) if (m.note && !m.time) points.push(`${m.label}: ${m.note}.`);
    const v = visualFor(c, [], ms, build.columns, r.chart && ['card', 'multiCard', 'kpi', 'gauge', 'goals', 'decomposition', 'keyInfluencers'].includes(r.chart) ? r.chart : undefined, question.replace(/\?$/, ''));
    if (v) build.visuals.push(v);
    return { text, points, tables, build, analysisTitle: ms.map(m => m.label).join(', ') };
  }

  const said: string[] = [];
  // "a scatter of sales and profit by sub-category coloured by category": one chart, the second field as its legend
  if (r.chart === 'scatter' && r.splits.length === 2 && r.splits.every(x => x.length === 1)) {
    const lg = /\b(?:colou?r(?:ed|s)?|legend|split|grouped)\s+(?:by\s+)?(?:the\s+)?([a-z][a-z -]{1,30})/i.exec(question)?.[1]?.toLowerCase() ?? '';
    const [a, b] = [r.splits[0][0], r.splits[1][0]];
    const legendFirst = lg && b.label.toLowerCase() && lg.startsWith(b.label.toLowerCase()) ? [b, a] : lg && lg.startsWith(a.label.toLowerCase()) ? [a, b] : [b, a];
    r.splits = [legendFirst];
  }
  for (const dims of r.splits.slice(0, 4)) {
    const useMs = dims.some(d => d.date) ? ms : ms.filter(m => !m.time || m.time === 'running' || r.splits.length === 1);
    let rows = tabulate(c, dims, useMs, rows0);
    const k = useMs.indexOf(useMs.find(m => !m.time && !m.rank && !m.share) ?? useMs[0]);
    if (r.negativeOnly) rows = rows.filter(x => x.values[k] < 0);
    if (r.years && dims.some(d => d.date?.level === 'year')) { const at = dims.findIndex(d => d.date?.level === 'year'); rows = rows.filter(x => +x.parts[at] >= r.years![0] && +x.parts[at] <= r.years![1]); }
    const ordered = dims.length === 1 && dims[0].ordered;
    if (!ordered && !useMs[k].rank) rows.sort((a, b) => (r.dir === 'asc' ? a.values[k] - b.values[k] : b.values[k] - a.values[k]));
    if (useMs[k].rank || useMs.some(m => m.rank)) { const rk = useMs.findIndex(m => m.rank); const w = dims.indexOf(useMs[rk].rank!.within!); rows.sort((a, b) => (w >= 0 ? a.parts[w].localeCompare(b.parts[w]) : 0) || a.values[rk] - b.values[rk]); }
    const shown = r.n ? rows.slice(0, r.n) : rows;
    const title = `${useMs.map(m => m.label).join(', ')} by ${dims.map(d => d.label).join(' and ')}`;
    tables.push(tableOf(title, dims, useMs, shown.slice(0, 200)));
    said.push(describe(c, dims, useMs, shown, k, r));
    const v = visualFor(c, dims, useMs, build.columns, r.chart, title, { dir: r.dir, n: r.n });
    if (v) {
      if (r.negativeOnly && dims.length === 1 && v.category[0]) v.filters = [{ field: v.category[0], topN: { n: Math.max(1, shown.length), by: mref(useMs[k]), bottom: true } }];
      build.visuals.push(v);
    }
  }
  text = said[0];
  points.push(...said.slice(1));
  for (const m of ms) if (m.note && (m.fmt === 'pct' || m.fmt === 'days' || m.key === 'orders') && !m.time) points.push(`${m.label}: ${m.note}.`);
  return { text, points, tables, build, analysisTitle: tables[0]?.title ?? lead.label };
}

function latestYears(c: Ctx, rows: number[]): { first: number; last: number } | null {
  if (!c.orderDate) return null;
  const d = c.f.num(c.orderDate);
  let lo = Infinity, hi = -Infinity;
  for (const i of rows) { const x = d[i]; if (x === x) { const y = serialToYear(x); if (y < lo) lo = y; if (y > hi) hi = y; } }
  return isFinite(hi) ? { first: lo, last: hi } : null;
}

/** One table in a sentence or two: the leader and the tail, growth along years, the items below zero. */
function describe(c: Ctx, dims: Dim[], ms: Metric[], rows: Row[], k: number, r: Reading): string {
  if (!rows.length) return r.negativeOnly ? `No ${dims.map(d => d.label).join(' and ')} is below zero on ${ms[k].label} overall: every one makes money.` : 'There is nothing to show.';
  const m = ms[k];
  const name = (x: Row) => x.parts.join(' / ');
  const val = (x: Row, j = k) => say(ms[j].fmt, x.values[j]);
  const dimWords = dims.length > 1 ? `${dims.map(d => d.label).join(' / ')} combination` : dims[0].label;
  const rankAt = ms.findIndex(x => x.rank);
  if (rankAt >= 0 && ms[rankAt].rank!.within) {
    const w = dims.indexOf(ms[rankAt].rank!.within!);
    const tops = rows.filter(x => x.values[rankAt] === 1).map(x => `${x.parts.filter((_, j) => j !== w).join(' / ')} in ${x.parts[w]} (${say(ms[rankAt].base!.fmt, ms[rankAt].base!.calc(x.idx))})`);
    const lasts = [...new Set(rows.map(x => x.parts[w]))].map(p => { const g = rows.filter(x => x.parts[w] === p); const l = g.reduce((a, b) => (b.values[rankAt] > a.values[rankAt] ? b : a)); return `${l.parts.filter((_, j) => j !== w).join(' / ')} in ${p}`; });
    return `Ranked by ${ms[rankAt].base!.label} within each ${dims[w].label}. Number 1: ${tops.slice(0, 8).join('; ')}. Last: ${lasts.slice(0, 8).join('; ')}.`;
  }
  if (dims.length === 1 && dims[0].ordered) {
    // a year-on-year figure has none for the first year: start from the first one there is
    const known = rows.filter(x => Number.isFinite(x.values[k]));
    const first = known[0] ?? rows[0], last = known[known.length - 1] ?? rows[rows.length - 1];
    const bits = [`${m.label} went from ${val(first)} in ${first.parts[0]} to ${val(last)} in ${last.parts[0]}`];
    for (let j = 0; j < ms.length; j++) {
      if (ms[j].time === 'yoy') bits.push(`${ms[j].label}: ${rows.filter(x => x.values[j] === x.values[j]).map(x => `${x.parts[0]} ${val(x, j)}`).join(', ')}`);
      else if (j !== k && !ms[j].time && !ms[j].rank && !ms[j].share) bits.push(`${ms[j].label} ${val(first, j)} to ${val(last, j)}`);
    }
    const runAt = ms.findIndex(x => x.time === 'running');
    if (runAt >= 0) bits.push(`${ms[runAt].label}: ${rows.map(x => `${x.parts[0]} ${val(x, runAt)}`).join(', ')}`);
    const yoyAt = ms.findIndex(x => x.time === 'yoy');
    if (yoyAt < 0 && rows.length > 2 && m.additive && dims[0].date) {
      const g = rows.slice(1).map((x, j) => ({ y: x.parts[0], v: rows[j].values[k] ? (x.values[k] - rows[j].values[k]) / Math.abs(rows[j].values[k]) : NaN }));
      // the step between the periods shown (a month after a month is month on month, not year on year); no earlier figure, no growth
      const step = /^\d{4}$/.test(rows[0].parts[0]) ? 'year on year' : /^\d{4}-\d{2}$/.test(rows[0].parts[0]) ? 'month on month' : /q\d/i.test(rows[0].parts[0]) ? 'quarter on quarter' : 'period on period';
      bits.push(`growth ${step}: ${g.map(x => `${x.y} ${Number.isFinite(x.v) ? say('pct', x.v) : 'n/a (no earlier figure to compare with)'}`).join(', ')}`);
    }
    return bits.join('. ') + '.';
  }
  if (r.negativeOnly) {
    const tot = rows.reduce((s, x) => s + x.values[k], 0);
    return `${rows.length} ${dimWords}${dims.length > 1 ? 's' : ' values'} ${rows.length === 1 ? 'is' : 'are'} below zero on ${m.label}, ${say(m.fmt, tot)} in all. The worst: ${rows.slice(0, 5).map(x => `${name(x)} (${val(x)})`).join(', ')}.`;
  }
  if (m.rank) {
    const w = m.rank.within ? dims.indexOf(m.rank.within) : -1;
    if (w >= 0) {
      const tops = rows.filter(x => x.values[ms.indexOf(m)] === 1).map(x => `${x.parts.filter((_, j) => j !== w).join(', ')} in ${x.parts[w]}`);
      return `Ranked by ${m.base!.label} within each ${dims[w].label}. Number 1 in each: ${tops.slice(0, 8).join('; ')}.`;
    }
  }
  const metricsSaid = ms.filter(x => !x.rank).slice(0, 4);
  const top = rows[0], bottom = rows[rows.length - 1];
  const share = ms.findIndex(x => x.share);
  let s = `By ${dimWords}, ${r.dir === 'asc' ? 'the lowest' : 'the highest'} ${m.label} is ${name(top)} at ${val(top)}`;
  if (metricsSaid.length > 1) s += ` (${metricsSaid.filter(x => x !== m).map(x => `${x.label} ${val(top, ms.indexOf(x))}`).join(', ')})`;
  if (rows.length > 1) s += `, and ${r.dir === 'asc' ? 'the highest' : 'the lowest'} is ${name(bottom)} at ${val(bottom)}`;
  s += '.';
  if (rows.length > 2 && rows.length <= 8) s += ` In order: ${rows.map(x => `${name(x)} ${val(x)}`).join(', ')}.`;
  if (share >= 0 && rows.length > 1) s += ` ${name(top)} makes up ${val(top, share)} of the total.`;
  const neg = rows.filter(x => x.values[k] < 0);
  if (neg.length && !r.negativeOnly && m.fmt !== 'pct' ? neg.length < rows.length : neg.length && neg.length < rows.length) s += ` Below zero: ${neg.slice(0, 6).map(name).join(', ')}.`;
  return s;
}

// ── threshold: where a measure first turns negative along an ordered split ──

function threshold(c: Ctx, r: Reading): Answer | null {
  const dims = r.splits.find(s => s.length === 1 && s[0].ordered) ?? (c.discount ? [bandDim(c, c.discount)] : null);
  if (!dims || !c.profit || !c.sales) return null;
  const mg = margin(c)!, P = total(c, c.profit), S = total(c, c.sales), lossPct = shareWhere(c, rowCount(c), condLoss(c)!, 'Loss-Making Lines %');
  const ms = [S, P, mg, lossPct];
  const rows = tabulate(c, dims, ms);
  const first = rows.find(x => x.values[2] < 0);
  const prevOk = first ? rows[rows.indexOf(first) - 1] : undefined;
  const d = dims[0];
  const text = first
    ? `The business starts losing money in the ${first.parts[0]} ${d.label.toLowerCase()}: ${mg.label} falls to ${say('pct', first.values[2])}${prevOk ? `, from ${say('pct', prevOk.values[2])} in ${prevOk.parts[0]}` : ''}.`
    : `${mg.label} stays above zero in every ${d.label.toLowerCase()}; the lowest is ${say('pct', Math.min(...rows.map(x => x.values[2])))}.`;
  const points = [
    `${mg.label} by ${d.label}: ${rows.map(x => `${x.parts[0]} ${say('pct', x.values[2])}`).join(', ')}.`,
    `${rows.map(x => `${x.parts[0]} ${say('money', x.values[1])}`).join(', ')} of ${c.profit.name}.`,
  ];
  if (first) {
    const after = rows.slice(rows.indexOf(first));
    const lost = after.reduce((s, x) => s + x.values[1], 0);
    points.push(`Everything from ${first.parts[0]} up made ${say('money', lost)} on ${say('money', after.reduce((s, x) => s + x.values[0], 0))} of ${c.sales.name}${prevOk ? `; capping at the top of ${prevOk.parts[0]} is the natural limit` : ''}.`);
  }
  if (c.discount && d.band?.col === c.discount) {
    const corr = correlation(c, c.discount, c.profit, true);
    if (corr === corr) points.push(`Across rows, a higher ${c.discount.name} goes with a lower margin (correlation ${corr.toFixed(2)}).`);
  }
  const build: Build = { tableId: c.tableId, measures: measuresFor([P, mg]), columns: [], visuals: [] };
  const v = visualFor(c, dims, [P], build.columns, r.chart ?? 'column', `${P.label} by ${d.label}`);
  if (v) build.visuals.push(v);
  const v2 = visualFor(c, dims, [mg], build.columns, 'line', `${mg.label} by ${d.label}`);
  if (v2) build.visuals.push(v2);
  return { text, points, tables: [tableOf(`${mg.label} by ${d.label}`, dims, ms, rows, { label: 0, value: 3, type: 'column' })], build, analysisTitle: `Where ${c.profit.name} turns negative` };
}

function correlation(c: Ctx, a: Col, b: Col, marginOfSales = false): number {
  const x = c.f.num(a), y = c.f.num(b), s = c.sales ? c.f.num(c.sales) : null;
  let n = 0, sx = 0, sy = 0, sxx = 0, syy = 0, sxy = 0;
  for (const i of c.rows) {
    const yy = marginOfSales && s ? (s[i] ? y[i] / s[i] : NaN) : y[i];
    if (x[i] === x[i] && yy === yy && isFinite(yy)) { n++; sx += x[i]; sy += yy; sxx += x[i] * x[i]; syy += yy * yy; sxy += x[i] * yy; }
  }
  const den = Math.sqrt((n * sxx - sx * sx) * (n * syy - sy * sy));
  return n > 2 && den ? (n * sxy - sx * sy) / den : NaN;
}

// ── which of two splits explains a measure ──

function problemOf(c: Ctx, r: Reading): Answer | null {
  const [a, b] = r.splits[0];
  if (!a || !b) return null;
  const m = r.metrics.find(x => !x.time && !x.rank) ?? lateShare(c) ?? margin(c);
  if (!m) return null;
  const ra = tabulate(c, [a], [m]), rb = tabulate(c, [b], [m]), both2 = tabulate(c, [a, b], [m]);
  const spread = (rows: Row[]) => { const v = rows.filter(x => x.idx.length >= 20).map(x => x.values[0]).filter(x => x === x); return v.length ? Math.max(...v) - Math.min(...v) : 0; };
  // the spread left inside each value of one split, once the other is held fixed
  const within = (by: number) => { const groups = new Map<string, Row[]>(); for (const x of both2) { const key = x.parts[by]; let g = groups.get(key); if (!g) groups.set(key, g = []); g.push(x); } const s = [...groups.values()].map(spread); return s.reduce((t, x) => t + x, 0) / Math.max(1, s.length); };
  const sa = spread(ra), sb = spread(rb), wa = within(1), wb = within(0); // wa: spread across a with b fixed
  const fa = (x: Row) => `${x.parts[0]} ${say(m.fmt, x.values[0])}`;
  const sortRows = (rows: Row[]) => [...rows].sort((x, y) => (m.lowerIsBetter ? y.values[0] - x.values[0] : x.values[0] - y.values[0]));
  const winner = sa > sb * 1.5 ? a : sb > sa * 1.5 ? b : null;
  const text = winner
    ? `It is mainly a ${winner.label.toLowerCase()} problem: ${m.label} ranges ${say(m.fmt, winner === a ? sa : sb)} across ${winner.label} values but only ${say(m.fmt, winner === a ? sb : sa)} across ${(winner === a ? b : a).label} values.`
    : `It is both: ${m.label} ranges ${say(m.fmt, sa)} across ${a.label} values and ${say(m.fmt, sb)} across ${b.label} values.`;
  const points = [
    `By ${a.label}: ${sortRows(ra).map(fa).join(', ')}.`,
    `By ${b.label}: ${sortRows(rb).map(fa).join(', ')}.`,
    `Holding ${b.label} fixed, ${a.label} still moves it by ${say(m.fmt, wa)} on average; holding ${a.label} fixed, ${b.label} moves it by ${say(m.fmt, wb)}.`,
  ];
  const worst = sortRows(both2.filter(x => x.idx.length >= 20))[0];
  if (worst) points.push(`The worst pairing is ${worst.parts.join(' with ')} at ${say(m.fmt, worst.values[0])}.`);
  if (m.note) points.push(`${m.label}: ${m.note}.`);
  const extra = [m, ...(m.key === 'late' && c.orderDate && (c.deliveryDate || c.shipDate) ? [daysBetween(c, c.orderDate, (c.deliveryDate ?? c.shipDate)!, c.deliveryDate ? 'Avg Days to Deliver' : 'Avg Days to Ship')] : [])];
  const tabA = tabulate(c, [a], extra), tabB = tabulate(c, [b], extra);
  const build: Build = { tableId: c.tableId, measures: measuresFor(extra), columns: [], visuals: [] };
  const vm = visualFor(c, [a, b], [m], build.columns, 'matrix', `${m.label} by ${a.label} and ${b.label}`);
  if (vm) build.visuals.push(vm);
  for (const d of [a, b]) { const v = visualFor(c, [d], [m], build.columns, 'column', `${m.label} by ${d.label}`); if (v) build.visuals.push(v); }
  return {
    text, points, build, analysisTitle: `${m.label}: ${a.label} or ${b.label}?`,
    tables: [tableOf(`${m.label} by ${a.label}`, [a], extra, tabA), tableOf(`${m.label} by ${b.label}`, [b], extra, tabB), tableOf(`${m.label} by ${a.label} and ${b.label}`, [a, b], [m], both2, { label: 0, value: 2, type: 'bar' })],
  };
}

// ── what to do with each loss-making item ──

function itemActions(c: Ctx, r: Reading): Answer | null {
  const P = c.profit!, S = c.sales;
  const dim = r.splits[0]?.find(d => !d.date) ?? (c.product ? dimOf(c, c.product) : null);
  if (!dim || !S) return null;
  const prof = total(c, P), sales = total(c, S), mg = margin(c)!;
  const gross = grossSales(c), avgD = c.discount ? average(c, c.discount) : null;
  const ms = [sales, prof, mg, ...(avgD ? [avgD] : []), ...(gross ? [gross] : [])];
  const rows = tabulate(c, [dim], ms).filter(x => x.values[1] < 0).sort((a, b) => a.values[1] - b.values[1]);
  const n = r.n ?? 10;
  const shown = rows.slice(0, n);
  const allSales = sales.calc(c.rows);
  const decide = (x: Row) => {
    const s = x.values[0], p = x.values[1], d = avgD ? x.values[3] : 0, g = gross ? x.values[ms.indexOf(gross)] : s;
    const atList = p + (g - s);           // same costs, sold at list price
    const share = allSales ? s / allSales : 0;
    if (avgD && d > 0.05 && atList > 0) return { act: 'Discount less', why: `${say('pct', d)} average discount; at list price it would make ${say('money', atList)}` };
    const rise = s ? -p / s : 0;
    if (share < 0.002 || rise > 0.35) return { act: 'Drop', why: `${say('pct', share)} of sales and it needs prices ${say('pct', rise)} higher just to break even` };
    return { act: 'Reprice', why: `loses money even at list price; prices about ${say('pct', rise)} higher would break even` };
  };
  const acts = shown.map(x => ({ x, ...decide(x) }));
  const count = (k: string) => acts.filter(a => a.act === k).length;
  const text = rows.length
    ? `${rows.length} ${dim.label} values lose money, ${say('money', rows.reduce((t, x) => t + x.values[1], 0))} in all. Of the ${shown.length} biggest losers: ${['Discount less', 'Reprice', 'Drop'].filter(k => count(k)).map(k => `${count(k)} to ${k.toLowerCase()}`).join(', ')}.`
    : `No ${dim.label} loses money overall.`;
  const points = acts.slice(0, 6).map(a => `${a.x.parts[0]}: ${say('money', a.x.values[1])}. ${a.act}: ${a.why}.`);
  points.push('Rule used: an item that would profit at list price is over-discounted (discount less); one that loses even at list price needs a higher price, unless it is tiny or needs a big rise to break even, then drop it.');
  const table: ResultTable = {
    title: `What to do with the biggest loss-making ${dim.label} values`, headers: [dim.label, sales.label, prof.label, mg.label, ...(avgD ? [avgD.label] : []), 'Action', 'Why'],
    rows: acts.map(a => [a.x.parts[0], +a.x.values[0].toFixed(2), +a.x.values[1].toFixed(2), +a.x.values[2].toFixed(4), ...(avgD ? [+a.x.values[3].toFixed(4)] : []), a.act, a.why]),
    formats: [undefined, '#,##0', '#,##0', '0.0%', ...(avgD ? ['0.0%'] : []), undefined, undefined], chart: { label: 0, value: 2, type: 'bar' },
  };
  const build: Build = { tableId: c.tableId, measures: measuresFor([prof, mg, ...(avgD ? [avgD] : [])]), columns: [], visuals: [] };
  const v = visualFor(c, [dim], [prof], build.columns, 'bar', `Bottom ${n} ${dim.label} by ${prof.label}`, { dir: 'asc', n });
  if (v) { v.filters = [{ field: v.category[0], topN: { n, by: mref(prof), bottom: true } }]; v.sort = { by: 'value', dir: 'asc' }; build.visuals.push(v); }
  return { text, points, tables: [table], build, analysisTitle: `Loss-making ${dim.label}: reprice, discount less or drop` };
}

// ── a plan to reach a margin target ──

interface Lever { title: string; detail: string; gainProfit: number; dropSales: number; rows?: Set<number>; kind: string }

function planAnswer(c: Ctx, r: Reading): Answer | null {
  const P = c.f.num(c.profit!), S = c.f.num(c.sales!);
  const rows = c.rows;
  let sumP = 0, sumS = 0; for (const i of rows) { if (P[i] === P[i]) sumP += P[i]; if (S[i] === S[i]) sumS += S[i]; }
  const m0 = sumP / sumS;
  const target = r.target ?? 0.02;
  const levers: Lever[] = [];
  // 1. a discount cap at the last band that still makes money
  if (c.discount) {
    const D = c.f.num(c.discount);
    // the policy the numbers support: cap at the top of the last discount band that still makes money
    const bands = tabulate(c, [bandDim(c, c.discount)], [margin(c)!]);
    const firstLoss = bands.findIndex(x => x.values[0] < 0);
    const band = bandDim(c, c.discount).band!;
    const supported = firstLoss > 0 ? band.cuts[firstLoss - (band.zero ? 1 : 0) - 1]?.hi : undefined;
    const caps = (supported !== undefined && isFinite(supported) ? [supported] : [0.1, 0.15, 0.2, 0.25, 0.3]).filter(x => rows.some(i => D[i] > x));
    let best: Lever | null = null;
    for (const capAt of caps) {
      let gain = 0, sales = 0;
      for (const i of rows) if (D[i] > capAt && D[i] < 1) { const list = S[i] / (1 - D[i]); const ns = list * (1 - capAt); gain += ns - S[i]; sales += ns - S[i]; }
      // keep the cap that lifts margin most
      const m1 = (sumP + gain) / (sumS + sales);
      if (!best || m1 > (sumP + best.gainProfit) / (sumS + best.dropSales)) best = { kind: 'discount', title: `Cap ${c.discount.name} at ${+(capAt * 100).toFixed(1)}%`, detail: `${rows.filter(i => D[i] > capAt).length.toLocaleString('en-US')} lines are discounted above ${say('pct', capAt)}; at the cap and the same volumes they bring ${say('money', gain)} more ${c.profit!.name}`, gainProfit: gain, dropSales: sales };
    }
    if (best) levers.push(best);
  }
  // 2. stop selling the worst loss-making group (sub-category, then product)
  const groupCols = c.f.sheetCols.filter(x => isCat(x) && x !== c.order && x !== c.customer && x.p.distinct >= 3 && x.p.distinct <= 5000 && !/date|id\b|code|postal|zip/i.test(x.name));
  const prof = total(c, c.profit!), sales = total(c, c.sales!);
  const lossGroups: { col: Col; row: Row }[] = [];
  for (const col of groupCols) for (const row of tabulate(c, [dimOf(c, col)], [prof, sales])) if (row.values[0] < 0 && row.idx.length >= 10) lossGroups.push({ col, row });
  lossGroups.sort((a, b) => a.row.values[0] - b.row.values[0]);
  const usedCols = new Set<string>();
  for (const g of lossGroups) {
    if (levers.length >= 6) break;
    if (usedCols.has(g.col.name)) continue;
    const isProduct = g.col === c.product;
    if (isProduct) continue;
    usedCols.add(g.col.name);
    // repricing to break even keeps the customers; dropping loses its sales
    levers.push({ kind: 'fix', title: `Fix or exit ${g.row.parts[0]} (${g.col.name})`, detail: `it loses ${say('money', -g.row.values[0])} on ${say('money', g.row.values[1])} of sales; bringing it to break even (higher prices or lower discounts)`, gainProfit: -g.row.values[0], dropSales: 0, rows: new Set(g.row.idx) });
  }
  // 3. the loss-making products
  if (c.product) {
    const pr = tabulate(c, [dimOf(c, c.product)], [prof, sales]).filter(x => x.values[0] < 0).sort((a, b) => a.values[0] - b.values[0]).slice(0, 10);
    if (pr.length) { const loss = -pr.reduce((t, x) => t + x.values[0], 0), sl = pr.reduce((t, x) => t + x.values[1], 0); levers.push({ kind: 'products', title: `Drop or reprice the ${pr.length} biggest loss-making ${c.product.name} values`, detail: `together they lose ${say('money', loss)} on ${say('money', sl)} of sales (${pr.slice(0, 3).map(x => x.parts[0]).join(', ')}, ...)`, gainProfit: loss, dropSales: -sl, rows: new Set(pr.flatMap(x => x.idx)) }); }
  }
  if (!levers.length) return null;
  // margin effect of each lever alone, then pick distinct ones until the target is met
  const effect = (l: Lever) => (sumP + l.gainProfit) / (sumS + l.dropSales) - m0;
  const ranked = [...levers].sort((a, b) => effect(b) - effect(a));
  const chosen: Lever[] = [];
  const kinds = new Set<string>();
  for (const l of ranked) { if (chosen.length >= (r.actions ?? 3)) break; if (l.kind !== 'fix' && kinds.has(l.kind)) continue; chosen.push(l); kinds.add(l.kind); }
  // the overlap between levers is ignored, so the combined effect is worked out on the rows themselves
  let gP = 0, gS = 0;
  const touched = new Set<number>();
  for (const l of chosen) {
    if (l.kind === 'discount' && c.discount) {
      const D = c.f.num(c.discount); const capAt = +(/at ([\d.]+)%/.exec(l.title)?.[1] ?? 100) / 100;
      for (const i of rows) if (D[i] > capAt && D[i] < 1) { const ns = S[i] / (1 - D[i]) * (1 - capAt); gP += ns - S[i]; gS += ns - S[i]; touched.add(i); }
    } else if (l.rows) {
      let lp = 0; for (const i of l.rows) if (!touched.has(i)) lp += P[i];
      if (lp < 0) gP -= lp;
      if (l.kind === 'products') for (const i of l.rows) if (!touched.has(i)) gS -= S[i];
      for (const i of l.rows) touched.add(i);
    }
  }
  const mAll = (sumP + gP) / (sumS + gS);
  const reached = mAll - m0 >= target;
  const text = `${c.profit!.name} margin is ${say('pct', m0)} now. These ${chosen.length} actions would take it to about ${say('pct', mAll)} (${(mAll - m0 >= 0 ? '+' : '')}${((mAll - m0) * 100).toFixed(1)} points), ${reached ? `which meets the ${(target * 100).toFixed(1).replace(/\.0$/, '')} point goal` : `short of the ${(target * 100).toFixed(1).replace(/\.0$/, '')} point goal`}.`;
  const points = chosen.map((l, j) => `${j + 1}. ${l.title}: ${l.detail}. Alone it moves margin by ${(effect(l) * 100).toFixed(1)} points.`);
  points.push('Assumes the same volumes and the same costs; combined, overlapping rows are counted once.');
  const table: ResultTable = {
    title: 'Actions to raise margin', headers: ['Action', 'Detail', 'Extra profit', 'Margin points'],
    rows: chosen.map(l => [l.title, l.detail, +l.gainProfit.toFixed(0), +(effect(l) * 100).toFixed(2)]), formats: [undefined, undefined, '#,##0', '0.00'], chart: { label: 0, value: 3, type: 'bar' },
  };
  const mg = margin(c)!;
  const build: Build = { tableId: c.tableId, measures: measuresFor([mg, prof]), columns: [], visuals: [] };
  if (c.discount) { const bd = bandDim(c, c.discount); const v = visualFor(c, [bd], [prof], build.columns, 'column', `${prof.label} by ${bd.label}`); if (v) build.visuals.push(v); }
  if (lossGroups[0]) { const v = visualFor(c, [dimOf(c, lossGroups[0].col)], [prof], build.columns, 'bar', `${prof.label} by ${lossGroups[0].col.name}`, { dir: 'asc' }); if (v) build.visuals.push(v); }
  return { text, points, tables: [table], build, analysisTitle: 'Plan to raise margin' };
}

// ── growth ranking ("which market grew fastest in the latest year") ──

function growthRank(c: Ctx, r: Reading): Answer | null {
  const d = r.splits.flat().find(x => !x.date);
  if (!d || !c.orderDate) return null;
  const m = r.metrics.find(x => !x.time && !x.rank && !x.share) ?? (c.sales ? total(c, c.sales) : null);
  if (!m) return null;
  const yrs = latestYears(c, c.rows);
  if (!yrs) return null;
  const to = r.years?.[1] ?? yrs.last, from = r.years?.[0] ?? to - 1;
  const D = c.f.num(c.orderDate);
  const rows = tabulate(c, [d], [m]).map(x => {
    const a = m.calc(x.idx.filter(i => serialToYear(D[i]) === from)), b = m.calc(x.idx.filter(i => serialToYear(D[i]) === to));
    return { name: x.parts[0], a, b, g: a ? (b - a) / Math.abs(a) : NaN };
  }).filter(x => x.g === x.g).sort((x, y) => (r.dir === 'asc' ? x.g - y.g : y.g - x.g));
  if (!rows.length) return null;
  const top = rows[0], last = rows[rows.length - 1];
  const span = to - from === 1 ? `in ${to}` : `from ${from} to ${to}`;
  const text = `${top.name} grew ${r.dir === 'asc' ? 'the least' : 'the fastest'} ${span}: ${m.label} ${say('pct', top.g)} (${say(m.fmt, top.a)} to ${say(m.fmt, top.b)}). ${last.name} ${r.dir === 'asc' ? 'grew the most' : 'grew the least'} at ${say('pct', last.g)}.`;
  const points = [`${m.label} growth ${span} by ${d.label}: ${rows.map(x => `${x.name} ${say('pct', x.g)}`).join(', ')}.`];
  const yoy = timeOf(c, m, 'yoy')!;
  const build: Build = { tableId: c.tableId, measures: measuresFor([m, yoy]), columns: [], visuals: [] };
  const v = visualFor(c, [dateDim(c, c.orderDate, 'year'), d], [yoy], build.columns, 'matrix', `${yoy.label} by ${d.label} and Year`);
  if (v) { v.category = [{ table: c.tableId, column: d.col!.name }]; v.series = { table: c.tableId, column: c.orderDate.name, dateLevel: 'year' }; build.visuals.push(v); }
  return {
    text, points, build, analysisTitle: `${m.label} growth by ${d.label}`,
    tables: [{ title: `${m.label} growth by ${d.label}, ${from} to ${to}`, headers: [d.label, String(from), String(to), 'Growth'], rows: rows.map(x => [x.name, +x.a.toFixed(2), +x.b.toFixed(2), +x.g.toFixed(4)]), formats: [undefined, numberFormatOf(m.fmt), numberFormatOf(m.fmt), '0.0%'], chart: { label: 0, value: 3, type: 'bar' } }],
  };
}

// ── which item needs attention first: a scorecard ──

function attention(c: Ctx, r: Reading): Answer | null {
  const d = r.splits.flat().find(x => !x.date);
  if (!d) return null;
  const ms: Metric[] = [...r.metrics.filter(m => !m.rank)];
  const add = (m: Metric | null) => { if (m && !ms.some(x => x.key === m.key)) ms.push(m); };
  if (c.sales) add(total(c, c.sales));
  add(margin(c));
  if (c.orderDate && c.shipDate) add(daysBetween(c, c.orderDate, c.shipDate, 'Avg Days to Ship'));
  add(lateShare(c));
  if (c.profit) add(rankOf(c, total(c, c.profit), d));
  const rows = tabulate(c, [d], ms);
  // each measure scored by where the item stands among the others (0 best, 1 worst), weighted by size
  const scores = rows.map(x => {
    let s = 0, n = 0;
    ms.forEach((m, j) => {
      if (m.rank || m.additive) return;
      const vals = rows.map(y => y.values[j]).filter(v => v === v);
      const lo = Math.min(...vals), hi = Math.max(...vals);
      if (hi === lo) return;
      const pos = (x.values[j] - lo) / (hi - lo);
      s += m.lowerIsBetter ? pos : 1 - pos; n++;
    });
    return { x, score: n ? s / n : 0 };
  }).sort((a, b) => b.score - a.score);
  const worst = scores[0];
  const why = ms.map((m, j) => (m.rank || m.additive ? '' : `${m.label} ${say(m.fmt, worst.x.values[j])}`)).filter(Boolean);
  const text = `${worst.x.parts[0]} needs attention first: ${listOf(why)}. It is weak on the most measures at once, not just small.`;
  const points = scores.slice(1, 4).map(s => `Next: ${s.x.parts[0]} (${ms.map((m, j) => (m.rank || m.additive ? '' : `${m.label} ${say(m.fmt, s.x.values[j])}`)).filter(Boolean).join(', ')}).`);
  const build: Build = { tableId: c.tableId, measures: measuresFor(ms), columns: [], visuals: [] };
  const v = visualFor(c, [d], ms, build.columns, 'table', `${d.label} scorecard`);
  if (v) build.visuals.push(v);
  return { text, points, tables: [tableOf(`${d.label} scorecard`, [d], ms, scores.map(s => s.x))], build, analysisTitle: `${d.label} scorecard` };
}

export type { Fmt };
