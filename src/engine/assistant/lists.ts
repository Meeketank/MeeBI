// "Name the products", "list the regions", "which customers do we have", "just the names of the
// categories": the answer is the names themselves, with no chart. A follow-up such as "give a
// graphical representation" or "show it as a pie chart" then draws the list's numbers.

import type { FieldRef, VisualFilter } from '../types';
import type { Model } from '../model';
import { runQuery, distinctValues } from '../query';
import { profileWorkbook } from '../understand';
import type { Plan } from './read';
import { readPlan, norm, mainDate, salesLike } from './read';
import { hopsFrom } from '../bridge';
import { solvePlan } from './solve';
import { isRowCount } from './records';
import { labelOf, list, sayScope, friendlyLabel } from './say';
export { friendlyLabel } from './say';
import { askedChart } from './shape';
import type { Reply, Topic } from './types';

/** The question asks for names, not numbers. */
const LIST = /^\s*(?:(?:please|pls|kindly)\s+)?(?:(?:can|could|would)\s+you\s+(?:please\s+)?)?(?:name|list(?:\s+out)?|enumerate|tell\s+me)\s+(?:me\s+)?(?:all\s+|every\s+|each\s+)?(?:of\s+)?(?:the\s+|our\s+|my\s+|your\s+)?(?:different\s+|distinct\s+|unique\s+|various\s+)?\w|\b(?:just|only)\s+(?:the\s+)?names?\b|\bnames?\s+of\s+(?:all\s+)?(?:the\s+|our\s+|my\s+)?\w|\bin\s+(?:a\s+)?list\b|\b(?:give|show)\s+(?:me\s+)?(?:a\s+|the\s+)?list\s+of\b|^\s*(?:what|which)\s+(?:are|were)\s+(?:all\s+)?(?:the\s+|our\s+|my\s+)?(?:different\s+|distinct\s+|unique\s+|various\s+)?\w+(?:\s+\w+)?\s*(?:(?:are\s+)?there|do\s+we\s+have|in\s+(?:the|this|my)\s+(?:data|file|sheet|table))?\s*\??\s*$|^\s*which\s+\w+(?:\s+\w+)?\s+(?:do|did|does|can)\s+(?:we|i|you|they)\s+(?:have|sell|stock|carry|offer|serve|make|buy|use|deal\s+in)\b|^\s*(?:show|give)\s+(?:me\s+)?(?:all\s+)?(?:the\s+)?(?:distinct|unique|different)\s+\w|^\s*(?:what|which)\s+(?:all\s+)?\w+(?:\s+\w+)?\s+(?:are|were|is)\s+there\b/i;

/** It asks for numbers after all ("list the top 5 customers", "name the customer with the most sales"). */
const RANKED = /\b(?:top|bottom|best|worst|highest|lowest|most|least|biggest|largest|smallest|max(?:imum)?|min(?:imum)?|by|per|with|whose|where|more\s+than|less\s+than|above|below|over|under|total|sum|average|count|how\s+many|number\s+of)\b|\d/i;

/** A chart of what was just said: "give graphical representation", "show it as a chart", "graph it". */
const GRAPH = /\b(?:graph(?:ical(?:ly)?)?|chart|plot|visual(?:i[sz]ation|ly|s)?|visuali[sz]e|diagram|picture|pictorial|representation|draw\s+(?:it|this|that|them))\b/i;

/** The words that only frame a question, so what is left names the thing asked about. */
const FRAME = new Set('please pls kindly can could would you me name names list out enumerate tell all every each of the our my your different distinct unique various just only in a an give show what which are were is there do did does we i they have sell stock carry offer serve make buy use deal this data file sheet table and to'.split(' '));

/** Other words for the things people list, for a heading that says it another way. */
const NOUNS: Record<string, string[]> = {
  country: ['country', 'nation', 'county'], county: ['county', 'country'], city: ['city', 'town', 'location'], state: ['state', 'province'],
  product: ['product', 'item', 'sku', 'article', 'good'], customer: ['customer', 'client', 'buyer', 'account'], employee: ['employee', 'staff', 'worker', 'person', 'name'],
  category: ['category', 'type', 'group', 'class', 'kind'], region: ['region', 'area', 'zone', 'territory'], supplier: ['supplier', 'vendor'], department: ['department', 'dept', 'team'],
  segment: ['segment'], brand: ['brand', 'make'], store: ['store', 'shop', 'outlet', 'branch'], channel: ['channel'], manager: ['manager'],
};

const plural = (w: string) => (/[^aeiou]y$/.test(w) ? `${w.slice(0, -1)}ies` : /(s|x|ch|sh)$/.test(w) ? `${w}es` : `${w}s`);
const singular = (w: string) => w.replace(/ies$/, 'y').replace(/(ches|shes|xes|sses)$/, m => m.slice(0, -2)).replace(/([^s])s$/, '$1');

export function asksForList(q: string): boolean {
  // "tell me about the West region" is about one thing, not a request for the names of all regions
  if (/\btell\s+me\s+(?:more\s+)?about\b/i.test(q) && !/\b(?:all|the\s+different|which|what)\b|\b[a-z]+(?:ies|[^s]s)\s*\??\s*$/i.test(q.replace(/^.*?\babout\b/i, ''))) return false;
  return LIST.test(q) && !RANKED.test(q.replace(/\b(?:in\s+(?:a\s+)?list|names?\s+of)\b/gi, ''));
}

/** The question asks for a chart and names no data of its own: it means the last answer. */
export function asksForGraphOf(q: string, model: Model): boolean {
  if (!GRAPH.test(q)) return false;
  const p = readPlan(q, model);
  return !p || (p.assumedValue === true && !p.dim && !p.filters.length);
}

interface Col { ref: FieldRef; label: string; distinct: number }

/** Text columns that can be listed: names of things, a handful to some thousands of values. */
function listable(model: Model): Col[] {
  const out: Col[] = [];
  for (const prof of profileWorkbook(model)) {
    for (const c of prof.columns) {
      if (c.type !== 'text' || c.role === 'empty' || c.distinct < 2) continue;
      if (/(?:^|[\s_])id$|[a-z]ID$|\bcode$|\bnumber$|\bno\.?$/i.test(c.name)) continue;
      if (out.some(o => o.label.toLowerCase() === c.name.toLowerCase())) continue;
      out.push({ ref: { table: prof.table.id, column: c.name }, label: c.name, distinct: c.distinct });
    }
  }
  return out;
}

/** The column the question names, by its heading or another word for it. */
function columnNamed(q: string, model: Model): { col?: Col; said?: string } {
  const words = norm(q).split(' ').filter(w => w && !FRAME.has(w));
  if (!words.length) return {};
  const cols = listable(model);
  const heads = cols.map(c => ({ c, words: norm(c.label).split(' ').map(singular) }));
  const phrase = words.join(' ');
  // the whole heading said ("product category", "sub category")
  const whole = heads.filter(h => h.words.length > 1 && h.words.join(' ') === words.map(singular).join(' '));
  if (whole.length) return { col: whole[0].c, said: phrase };
  for (const w of words) {
    const s = singular(w);
    const exact = heads.find(h => h.words.length === 1 && h.words[0] === s) ?? heads.find(h => h.words.includes(s) && !h.words.includes('id'));
    if (exact) return { col: exact.c, said: w };
    for (const [key, alts] of Object.entries(NOUNS)) {
      if (!alts.includes(s) && key !== s) continue;
      const hit = heads.find(h => h.words.some(x => x === key || alts.includes(x)));
      if (hit) return { col: hit.c, said: w };
    }
  }
  return { said: words.join(' ') };
}

/**
 * The number a list stands for when charted: money that can be split by the listed column (the
 * order lines' value for sellers), the way a person would chart sellers, not a count of the rows,
 * and never a running number such as an event's place in a sequence.
 */
function valueFor(model: Model, p: Plan | null, dim?: FieldRef): FieldRef | undefined {
  const v = p?.values[0];
  const counted = !v || (v.measure && isRowCount(model, v.measure)) || v.agg === 'count' || v.agg === 'countDistinct';
  if (v && !counted) return v;
  const target = dim?.table;
  const cands: { ref: FieldRef; name: string; money: boolean; hops: number; rows: number }[] = [];
  for (const prof of profileWorkbook(model)) {
    const hops = !target ? 0 : prof.table.id === target ? 0 : hopsFrom(model, prof.table.id).get(target);
    if (hops === undefined) continue;
    for (const c of prof.sums) {
      if (c.binary || SEQUENCE.test(c.name)) continue;
      cands.push({ ref: { table: prof.table.id, column: c.name, agg: 'sum' }, name: c.name, money: c.kind === 'money' || prof.money?.name === c.name, hops, rows: prof.rows });
    }
  }
  const money = cands.filter(c => c.money);
  const pool = money.length ? money : cands;
  if (pool.length) {
    // what was sold, where a heading says so; else the closest table's main amount
    const sold = salesLike(pool.map(c => c.name));
    const pick = [...pool].sort((a, b) => Number(b.name === sold) - Number(a.name === sold) || a.hops - b.hops || b.rows - a.rows)[0];
    return pick.ref;
  }
  return v;
}

/** A number that only says where a row sits (an event's step, a line or attempt number). */
const SEQUENCE = /(^|[\s_])(seq|sequence|step|line[\s_]*(no|num|number)|attempt[\s_]*(no|num|number)?|package[\s_]*(no|num|number)|position|sort|rank|index|idx|serial|sr[\s_]*no)$/i;

/** The names asked for, with no chart, and a way to see them drawn. */
export function answerList(q: string, model: Model): Reply | null {
  const p = readPlan(q, model);
  const named = columnNamed(q, model);
  const dim: FieldRef | undefined = named.col?.ref ?? (p?.dim && !p.dim.dateLevel && model.columnType(p.dim) === 'text' ? { table: p.dim.table, column: p.dim.column } : undefined);
  if (!dim) {
    // "the list of testers": rows that match, which the planner answers
    if (p && (p.filters.length || p.records)) return null;
    const cols = listable(model).filter(c => c.distinct <= 500).slice(0, 6);
    if (!named.said || !cols.length) return null;
    const what = named.said;
    return {
      text: `There is no ${singular(what)} column in this data, so I can't list ${what}.`,
      points: [`I can list these instead: ${list(cols.map(c => c.label))}.`],
      followUps: cols.slice(0, 4).map(c => `list the ${plural(c.label.toLowerCase())}`),
      confidence: 0.6,
    };
  }
  // keep the filters the question gives ("customers in the North"), but not ones on the listed column itself
  const filters: VisualFilter[] = (p?.filters ?? []).filter(f => f.field.column !== dim.column);
  const res = runQuery(model, { category: [dim], values: [{ table: dim.table, column: dim.column, agg: 'count' }], filters, sort: { by: 'category', dir: 'asc' }, maxGroups: 100000 });
  const names = res.rows.map(r => r.keys[0]?.label ?? '').filter(x => x && x !== '(Blank)');
  const label = friendlyLabel(model.fieldLabel(dim));
  const many = plural(label.toLowerCase());
  const scope = p?.scope.length ? ` ${sayScope(p.scope).trim().replace(/^for /, 'in ')}` : '';
  if (!names.length) return { text: `No ${many} match that${scope}.`, points: [], followUps: [], confidence: 0.7 };
  const shown = names.slice(0, 60);
  const text = names.length === 1
    ? `There is one ${label.toLowerCase()}${scope}: ${names[0]}.`
    : `There are ${names.length.toLocaleString()} ${many}${scope}: ${list(shown)}${names.length > shown.length ? `, and ${(names.length - shown.length).toLocaleString()} more` : ''}.`;
  const value = valueFor(model, p, dim);
  // the count is checked a second way: the different values left by plain row filters, not the grouped pass
  const again = (() => { try { return distinctValues(model, dim, filters, 100000).filter(k => k.label && k.label !== '(Blank)').length; } catch { return -1; } })();
  const verification = again === names.length
    ? { passed: [`${names.length.toLocaleString()}: counted again from the rows on their own (${again.toLocaleString()} different ${many}).`], failed: [], notChecked: [] }
    : again >= 0 ? { passed: [], failed: [`${names.length.toLocaleString()}: counting the rows again gives ${again.toLocaleString()}.`], notChecked: [] } : undefined;
  const plan: Plan | undefined = value ? { op: 'breakdown', values: [value], dim, filters, scope: p?.scope ?? [], table: value.table ?? p?.table ?? dim.table ?? '', found: 2 } : undefined;
  const topic: Topic = { values: value ? [value] : [], dim, filters, plan };
  const vl = value ? labelOf(model, value) : '';
  const one = label.toLowerCase();
  return {
    text, points: [], confidence: 0.9, topic, ...(verification ? { verification } : {}),
    followUps: value ? ['Give graphical representation', `${vl} by ${one} as a pie chart`, `which ${one} has the highest ${vl}?`, `how many ${many} are there?`] : [`how many ${many} are there?`],
  };
}

/** The last answer drawn as a chart, in the kind asked for when one is named; a single total is drawn month by month. */
export function graphOfLast(q: string, last: Topic, model: Model): Reply | null {
  const base = last.plan;
  const value = last.values[0] ?? base?.values[0];
  if (!value) return null;
  const table = base?.table || value.table || (value.measure ? model.measure(value.measure)?.tableId : undefined) || '';
  const date = !(last.dim ?? base?.dim) && table ? mainDate(model, table) : undefined;
  const dim = last.dim ?? base?.dim ?? (date ? { ...date, dateLevel: 'yearMonth' as const } : undefined);
  const plan: Plan = { ...(base ?? { scope: [], found: 2 }), table, op: dim ? (dim.dateLevel ? 'trend' : 'breakdown') : 'value', values: [value], dim, filters: last.filters, records: undefined } as Plan;
  const s = solvePlan(plan, model);
  if (!s) return null;
  const label = labelOf(model, value);
  const kind = askedChart(q);
  const other = (['pie', 'bar', 'line', 'treemap'] as const).filter(k => k !== kind && (dim?.dateLevel ? k === 'line' || k === 'bar' : k !== 'line')).slice(0, 2);
  return {
    ...s,
    text: `Here is ${label}${dim ? ` by ${dim.dateLevel ? 'month' : model.fieldLabel(dim).toLowerCase()}` : ''} as a ${kind === 'treemap' || kind === 'heatmap' ? kind : kind ? `${kind.replace(/([A-Z])/g, ' $1').toLowerCase()} chart` : 'chart'}. ${s.text}`,
    topic: { ...last, dim, plan },
    followUps: [...new Set([...(dim ? other.map(k => `show it as a ${k === 'treemap' ? 'treemap' : `${k} chart`}`) : []), ...s.followUps])].slice(0, 4),
  };
}
