// Questions Ask puts back to the person instead of guessing, and the requests that change the model
// by name. Each check reads the loaded data first and asks only when the choice would change the
// answer:
//
//   - a number the question names that is not in the data ("support cost" when the columns are
//     Support Tickets, Service Cost and Hosting Expense; "revenue" when there is MRR but no Revenue);
//   - a time question when the table has several dates that mean different things (Signup Date,
//     Invoice Date, Snapshot Date) and nothing in the question or the data settles which one;
//   - "rename the table to SaaS" when there are several tables;
//   - "describe the data": the schema as read, with what was counted kept apart from what was assumed.
//
// Every question offers the real column names as choices; each choice is the same request with the
// name filled in, so answering it carries on with the same task.

import type { Model } from '../model';
import type { Reply } from './types';
import type { Plan } from './read';
import { profileWorkbook, amountRank, type TableProfile } from '../understand';
import { resolveName, wordsOf, sameWord, type NamedObject, type Candidate } from '../resolveNames';
import { inspectSchema } from '../schemaInspect';
import { SYNONYMS } from '../analyst/frame';

const listOf = (xs: string[]) => (xs.length <= 1 ? xs.join('') : `${xs.slice(0, -1).join(', ')} or ${xs[xs.length - 1]}`);
const andList = (xs: string[]) => (xs.length <= 1 ? xs.join('') : `${xs.slice(0, -1).join(', ')} and ${xs[xs.length - 1]}`);
const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

function dataProfiles(model: Model): TableProfile[] {
  try { return profileWorkbook(model).filter(p => !p.table.dateTable && !p.table.calcTable); } catch { return []; }
}

// ── numbers the question names ──────────────────────────────────────────

/** Words that name an amount a business adds up; a phrase ending in one is a number asked for. */
const METRIC_HEAD = /^(revenues?|sales|income|turnover|profits?|margins?|earnings|costs?|expenses?|spend|spending|prices?|fees?|salary|salaries|wages?|pay|payroll|budgets?|balances?|tax(?:es)?|refunds?|bookings|billings?)$/;
/** Words in front of the number that do not narrow what it is ("total revenue", "monthly cost"). */
const NOT_MODIFIER = /^(total|sum|average|avg|mean|median|monthly|yearly|annual|quarterly|weekly|daily|overall|the|our|my|its|their|of|by|per|calculate|compute|show|me|and|what|is|was|are|highest|lowest|top|bottom|max|min|maximum|minimum|much|how|which|a|an|all|in|for|on|with|make|create|give|get|find|list|trend|growth|change|current|latest|last|this|next|chart|graph|plot|biggest|largest|smallest|greatest|most|least|best|worst|main|major|key)$/;
/** In and out: a cost is never revenue, and revenue is never a cost. */
const MONEY_IN = /revenue|sales|income|turnover|earnings|bookings|billing|\bmrr\b|\barr\b|\bgmv\b|profit|margin/i;
const MONEY_OUT = /cost|expense|spend|fee|tax|discount|refund|freight|shipping|payroll|salary|wage/i;

interface MetricPhrase { phrase: string; head: string; at: number }

function metricPhrases(q: string): MetricPhrase[] {
  // a comma or "and" ends a phrase: "total sales, profit margin" is two numbers, not "sales profit"
  const words = q.toLowerCase().replace(/[,;:()/|]+|\s(?:and|or|vs|versus|with|plus)\s/g, ' | ').replace(/[^a-z0-9%|\s-]/g, ' ').split(/\s+/).filter(Boolean);
  const out: MetricPhrase[] = [];
  words.forEach((w, i) => {
    if (!METRIC_HEAD.test(w)) return;
    const prev = words[i - 1] && words[i - 1] !== '|' && !METRIC_HEAD.test(words[i - 1]) ? words[i - 1] : undefined;
    // "which category costs the most": the word is a verb there, and the word before it is what is ranked
    const verb = /^(costs|spends|earns|pays)$/.test(w) && /^(the|most|least|more|less|us|over|under)$/.test(words[i + 1] ?? '');
    const phrase = prev && !verb && !NOT_MODIFIER.test(prev) && !/^\d/.test(prev) ? `${prev} ${w}` : w;
    out.push({ phrase, head: w, at: i });
  });
  return out;
}

const synonymGroup = (w: string) => Object.values(SYNONYMS).filter(g => g.some(x => x === w || x === w.replace(/s$/, '')));
/** The column the reader picked is the named number in other words ("revenue" read as Sales). */
function saysTheSame(head: string, column: string): boolean {
  const cw = wordsOf(column);
  return synonymGroup(head).some(g => g.some(x => cw.some(c => sameWord(c, x)) || column.toLowerCase().includes(x)));
}

function numberObjects(model: Model, prof: TableProfile): NamedObject[] {
  return [
    ...prof.measures.map(m => ({ name: m.name, kind: 'column' as const, table: prof.table.name })),
    ...model.wb.measures.filter(m => m.tableId === prof.table.id).map(m => ({ name: m.name, kind: 'measure' as const, table: prof.table.name })),
  ];
}

/**
 * A number named in the question that the data does not have under that name. Returns a question
 * with the plausible columns as choices, or null when the name resolves (exactly, by its words, or
 * through a word that means the same) or the question names no amount.
 */
export function unknownMetric(asked: string, plan: Plan | null, model: Model): Reply | null {
  const phrases = metricPhrases(asked);
  if (!phrases.length) return null;
  const profs = dataProfiles(model);
  const prof = (plan && profs.find(p => p.table.id === plan.table)) ?? profs[0];
  if (!prof) return null;
  const objects = numberObjects(model, prof);
  // any column name at all (a heading that is text, like "Cost Centre", still settles the words)
  const allNames: NamedObject[] = [...objects, ...prof.columns.filter(c => c.role !== 'measure').map(c => ({ name: c.name, kind: 'column' as const }))];
  // "the Sales department" names a value in the data, not a number to look for
  const ds = model.dataset(prof.table.id);
  const valueSet = new Set<string>();
  if (ds) ds.cols.forEach((col, k) => {
    if (ds.types[k] === 'number') return;
    for (const v of col) { if (typeof v === 'string' && valueSet.size < 20000) valueSet.add(v.trim().toLowerCase()); }
  });
  for (const mp of phrases) {
    const r = resolveName(mp.phrase, allNames);
    if (r.match) continue;
    if (valueSet.has(mp.phrase.trim().toLowerCase()) || valueSet.has(mp.head.trim().toLowerCase())) continue;
    // ask only when the reader had to guess: it found no number named and took the table's main one,
    // or it split one phrase over several columns ("support cost" read as Support Tickets and Service Cost)
    const chosen = plan?.values.map(v => v.column ?? (v.measure ? model.measure(v.measure)?.name : undefined)).filter((x): x is string => !!x) ?? [];
    const pw = wordsOf(mp.phrase);
    const split = pw.length >= 2 && new Set(chosen.filter(c => pw.some(w => wordsOf(c).some(x => sameWord(x, w))))).size >= 2 && !chosen.some(c => pw.every(w => wordsOf(c).some(x => sameWord(x, w))));
    if (!plan?.assumedValue && !split) continue;
    if (plan?.assumedValue && chosen.some(c => saysTheSame(mp.head, c))) continue;
    // a single word that a heading holds whole ("cost" when only Shipping Cost has it) is the reader's to settle
    const holders = objects.filter(o => wordsOf(o.name).some(w => sameWord(w, mp.head)));
    if (mp.phrase === mp.head && holders.length === 1) continue;
    // candidates: names sharing words with the phrase, then amounts that mean the same, then the table's amounts
    const seen = new Set<string>();
    const cands: Candidate[] = [];
    const push = (c: Candidate) => { if (!seen.has(c.name.toLowerCase())) { seen.add(c.name.toLowerCase()); cands.push(c); } };
    for (const c of resolveName(mp.phrase, objects).candidates) push(c);
    for (const c of resolveName(mp.head, objects).candidates) push(c);
    const inward = MONEY_IN.test(mp.head), outward = MONEY_OUT.test(mp.head);
    const fits = (n: string) => !(inward && MONEY_OUT.test(n) && !MONEY_IN.test(n)) && !(outward && MONEY_IN.test(n) && !MONEY_OUT.test(n));
    if (cands.length < 3) {
      for (const m of prof.measures.filter(x => x.kind === 'money' || saysTheSame(mp.head, x.name)).sort((a, b) => (inward ? amountRank(b.name) - amountRank(a.name) : amountRank(a.name) - amountRank(b.name)))) {
        if (fits(m.name)) push({ name: m.name, kind: 'column', table: prof.table.name, tier: 'synonym', score: 0.3, why: inward ? 'an amount coming in' : 'an amount' });
      }
    }
    const options = cands.filter(c => fits(c.name)).slice(0, 3);
    const said = mp.phrase;
    if (!options.length) {
      const nums = prof.measures.slice(0, 6).map(m => m.name);
      return {
        text: `There is no "${said}" in ${prof.table.name}, and no column that clearly means it, so I have not worked anything out.`,
        points: [nums.length ? `The numbers in this data are ${andList(nums)}. Name one of them, or tell me how ${said} is worked out (for example "${said} = ${nums[0]} minus ${nums[1] ?? nums[0]}").` : `${prof.table.name} has no number columns to work it out from.`],
        followUps: [], confidence: 0.4,
      };
    }
    // one plain word for money going out ("costs", "expense") and the one plain amount it could be, which the reader took: nothing to ask
    if (outward && mp.phrase === mp.head && options.length === 1 && !MONEY_IN.test(options[0].name) && chosen.some(c => c.toLowerCase() === options[0].name.toLowerCase())) continue;
    const re = new RegExp(`\\b${esc(said).replace(/\s+/g, '\\s+')}\\b`, 'i');
    const askWith = (name: string) => (re.test(asked) ? asked.replace(re, name) : `${asked} (using ${name})`).replace(/\s+/g, ' ').trim();
    return {
      text: `Which column is "${said}"? ${prof.table.name} has no column called that. ${options.length === 1 ? `The closest is ${options[0].name}` : `The closest are ${listOf(options.map(o => o.name))}`}.`,
      points: [
        ...options.map(o => `${o.name}: ${o.why}${o.kind === 'measure' ? ' (a measure)' : ''}.`),
        'Pick one, or type the column or the definition to use. Nothing has been worked out or changed yet.',
      ],
      followUps: [], confidence: 0.5,
      choices: options.map(o => ({ label: o.name, ask: askWith(o.name) })),
    };
  }
  return null;
}

// ── which date ───────────────────────────────────────────────────────────

const TIME_Q = /\b(trend|trends|over\s+time|monthly|per\s+(?:month|year|quarter|week|day)|by\s+(?:month|year|quarter|week|day)|each\s+(?:month|year|quarter|week)|month\s+(?:on|over|by)\s+month|year\s+(?:on|over|by)\s+year|yoy|mom|qoq|growth|quarterly|yearly|annually|weekly|daily|timeline|history|seasonal\w*|ytd|mtd|year\s+to\s+date|month\s+to\s+date)\b/i;
const DATE_WORD_STOP = new Set(['date', 'on', 'at', 'day', 'time', 'dt', 'of', 'the', 'timestamp', 'month', 'year', 'when']);
/** a date that is plainly the moment of the business event itself */
const PRIMARY_DATE = /^(?:date|day|dates|timestamp|period|txn\s*date|month)$|order|transaction|txn|sale|purchase|booking|posting|trade|visit|event|activity|call|ticket|created|logged/i;

const dateWords = (name: string) => wordsOf(name).filter(w => !DATE_WORD_STOP.has(w));

/** The date column the question names by one of its words ("admissions" for Admitted On), if any. */
export function dateNamed(q: string, dates: string[]): string | undefined {
  const qw = q.toLowerCase().split(/[^a-z0-9]+/).filter(w => w.length >= 3 && !DATE_WORD_STOP.has(w));
  return dates.find(d => dateWords(d).some(w => qw.some(x => sameWord(x, w))));
}

/**
 * A time question on a table with several dates of different meaning, when neither the question nor
 * the data settles which date it is about. Null when one date is named, only one date fits, or one
 * date is plainly the business event (an order date, a transaction date, a column called Date).
 */
export function whichDate(asked: string, plan: Plan | null, model: Model): Reply | null {
  if (!plan) return null;
  const timeQ = TIME_Q.test(asked) || plan.op === 'trend' || !!plan.dim?.dateLevel || !!plan.periods;
  if (!timeQ) return null;
  const prof = dataProfiles(model).find(p => p.table.id === plan.table);
  if (!prof) return null;
  const dates = prof.dates.filter(d => d.fillRate >= 0.5 && d.dateMeaning !== 'birth' && d.dateMeaning !== 'due' && d.dateMeaning !== 'end' && (d.max ?? 0) - (d.min ?? 0) >= 28).map(d => d.name);
  if (dates.length < 2) return null;
  if (dateNamed(asked, dates)) return null;
  const primary = dates.filter(d => PRIMARY_DATE.test(d.trim()));
  if (primary.length === 1) return null;
  const used = plan.dim?.dateLevel ? plan.dim.column : plan.periods?.field.column;
  const options = dates.slice(0, 4);
  const askWith = (d: string) => `${asked.replace(/[?.!]+$/, '')} using ${d}`;
  return {
    text: `Which date should the time periods follow: ${listOf(options)}? ${prof.table.name} has ${options.length} dates and they put the same rows in different months.`,
    points: [
      ...options.map(d => { const c = prof.columns.find(x => x.name === d)!; return `${d}: ${c.note}${d === used ? ' (the one I would have used)' : ''}.`; }),
      'Pick one and I carry on with the same question. Nothing has been worked out yet.',
    ],
    followUps: [], confidence: 0.5,
    choices: options.map(d => ({ label: d, ask: askWith(d) })),
  };
}

// ── renames ──────────────────────────────────────────────────────────────

const RENAME = /^\s*(?:please\s+|can\s+you\s+|could\s+you\s+)?rename\s+(?:the\s+)?(?:(table|query|dataset|column|field|measure)\s+)?(?:(?:called|named)\s+)?["'“]?(.*?)["'”]?\s+(?:to|as|into)\s+["'“]?(.+?)["'”]?\s*[.!?]?\s*$/i;

export interface RenameRequest { kind: 'table' | 'column' | 'measure'; tableId: string; from: string; to: string }

/** "rename the table to SaaS", "rename Subscriptions to SaaS", "rename column MRR to Monthly Revenue". */
export function renameAsk(asked: string, model: Model): Reply | null {
  const m = RENAME.exec(asked);
  if (!m) return null;
  const said = (m[1] ?? '').toLowerCase();
  const what = said === 'query' || said === 'dataset' ? 'table' : said === 'field' ? 'column' : (said as RenameRequest['kind'] | '');
  // "rename the table to X": the word was the kind, not a name
  let from = m[2].trim();
  if (!what && /^(?:table|query|dataset|sheet)$/i.test(from)) from = '';
  const to = m[3].trim();
  if (!to) return null;
  const tables = model.wb.tables.filter(t => !t.calcTable || what === 'table');
  const tObjs: NamedObject[] = tables.map(t => ({ name: t.name, kind: 'table', aliases: t.formerNames }));
  const cObjs: (NamedObject & { tableId: string })[] = model.wb.tables.flatMap(t => (model.dataset(t.id)?.headers ?? []).map(h => ({ name: h, kind: 'column' as const, table: t.name, tableId: t.id })));
  const mObjs: (NamedObject & { tableId: string })[] = model.wb.measures.map(x => ({ name: x.name, kind: 'measure' as const, tableId: x.tableId }));
  const reply = (req: RenameRequest, text: string): Reply => ({ text, points: ['It is done when you press Ask; the model is read again afterwards to check the new name took.'], followUps: [], confidence: 0.9, rename: req });

  if (what === 'table' || (!what && !from)) {
    const dataTables = tables.filter(t => !t.dateTable);
    if (!from) {
      if (dataTables.length === 1) { const t = dataTables[0]; return t.name === to ? sameName(t.name) : reply({ kind: 'table', tableId: t.id, from: t.name, to }, `Renaming the table ${t.name} to ${to}. Measures and formulas that name ${t.name} are changed to the new name too.`); }
      if (!dataTables.length) return { text: 'There is no table to rename yet. Import or create one first.', points: [], followUps: [], confidence: 0.9 };
      return {
        text: `Which table should be renamed to ${to}? I found ${andList(dataTables.map(t => t.name))}.`,
        points: ['Pick one. Nothing has been renamed yet.'],
        followUps: [], confidence: 0.5,
        choices: dataTables.map(t => ({ label: t.name, ask: `rename table ${t.name} to ${to}` })),
      };
    }
    const r = resolveName(from, tObjs);
    if (r.match) { const t = tables.find(x => x.name === r.match!.name)!; return t.name === to ? sameName(t.name) : reply({ kind: 'table', tableId: t.id, from: t.name, to }, `Renaming the table ${t.name}${r.match.tier === 'alias' ? ` (once called ${from})` : ''} to ${to}. Measures and formulas that name it follow.`); }
    return notFound('table', from, to, r.candidates.map(c => c.name), tables.map(t => t.name), 'table');
  }
  if (what === 'measure') {
    const r = resolveName(from, mObjs);
    if (r.match) { const ms = model.wb.measures.find(x => x.name === r.match!.name)!; return reply({ kind: 'measure', tableId: ms.tableId, from: ms.name, to }, `Renaming the measure ${ms.name} to ${to}. Measures that use [${ms.name}] are changed to [${to}] too.`); }
    return notFound('measure', from, to, r.candidates.map(c => c.name), model.wb.measures.map(x => x.name), 'measure');
  }
  // a column, or a name of any kind
  const pool: NamedObject[] = what === 'column' ? cObjs : [...tObjs, ...cObjs, ...mObjs];
  const r = resolveName(from, pool);
  const exactHits = r.candidates.filter(c => c.score >= 0.9);
  if (exactHits.length > 1) {
    return {
      text: `"${from}" is in more than one place: ${andList(exactHits.map(c => (c.kind === 'column' ? `the column ${c.name} of ${c.table}` : `the ${c.kind} ${c.name}`)))}. Which one should be renamed to ${to}?`,
      points: ['Pick one. Nothing has been renamed yet.'], followUps: [], confidence: 0.5,
      choices: exactHits.map(c => ({ label: c.kind === 'column' ? `${c.table}[${c.name}]` : c.name, ask: c.kind === 'column' ? `rename column ${c.name} of ${c.table} to ${to}` : `rename ${c.kind} ${c.name} to ${to}` })),
    };
  }
  if (r.match) {
    const c = r.match as Candidate & { tableId?: string };
    if (c.kind === 'table') { const t = tables.find(x => x.name === c.name)!; return reply({ kind: 'table', tableId: t.id, from: t.name, to }, `Renaming the table ${t.name} to ${to}.`); }
    if (c.kind === 'measure') return reply({ kind: 'measure', tableId: c.tableId!, from: c.name, to }, `Renaming the measure ${c.name} to ${to}.`);
    // "rename column X of Table to Y"
    const ofTable = /\s+of\s+(.+)$/i.exec(from);
    const col = cObjs.find(o => o.name === c.name && (!ofTable || o.table?.toLowerCase() === ofTable[1].toLowerCase())) ?? cObjs.find(o => o.name === c.name)!;
    if ((model.dataset(col.tableId)?.headers ?? []).some(h => h.toLowerCase() === to.toLowerCase() && h.toLowerCase() !== col.name.toLowerCase())) return { text: `${col.table} already has a column called ${to}, so I have not renamed ${col.name}.`, points: ['Pick another name.'], followUps: [], confidence: 0.9 };
    return reply({ kind: 'column', tableId: col.tableId, from: col.name, to }, `Renaming the column ${col.name} of ${col.table} to ${to}. Visuals, measures and formulas that use it follow.`);
  }
  // "rename X of Table to Y": the column within the table
  const ofT = /^(.+?)\s+(?:of|in|from)\s+(?:the\s+)?(?:table\s+)?(.+)$/i.exec(from);
  if (ofT) {
    const t = model.wb.tables.find(x => x.name.toLowerCase() === ofT[2].trim().toLowerCase());
    const col = t ? (model.dataset(t.id)?.headers ?? []).find(h => h.toLowerCase() === ofT[1].trim().toLowerCase()) : undefined;
    if (t && col) return reply({ kind: 'column', tableId: t.id, from: col, to }, `Renaming the column ${col} of ${t.name} to ${to}.`);
  }
  return notFound(what || 'name', from, to, r.candidates.map(c => c.name), [], what === 'column' ? 'column' : 'table, column or measure');

  function sameName(n: string): Reply { return { text: `${n} is already called ${to}; nothing to change.`, points: [], followUps: [], confidence: 0.9 }; }
  function notFound(kind: string, name: string, target: string, near: string[], all: string[], noun: string): Reply {
    const opts = (near.length ? near : all).slice(0, 4);
    return {
      text: `There is no ${noun} called "${name}"${opts.length ? `. Did you mean ${listOf(opts)}?` : '.'}`,
      points: ['Nothing has been renamed.'], followUps: [], confidence: 0.5,
      ...(opts.length ? { choices: opts.map(o => ({ label: o, ask: `rename ${kind === 'name' ? '' : `${kind} `}${o} to ${target}`.replace(/\s+/g, ' ') })) } : {}),
    };
  }
}

// ── the schema, described ────────────────────────────────────────────────

const SCHEMA_Q = /\b(schema|data\s*model|data\s+dictionary|data\s*types?|column\s+types|what\s+(?:columns|fields|tables)|which\s+(?:columns|fields|tables)|list\s+(?:the\s+|all\s+)?(?:columns|fields|tables)|describe\s+(?:the\s+|this\s+|my\s+)?(?:data|dataset|table|tables|model)|(?:primary|candidate)\s+keys?|grain\b|what\s+(?:is|does)\s+(?:a|one|each)\s+row)\b/i;

export function describeSchemaAsk(asked: string, model: Model): Reply | null {
  if (!SCHEMA_Q.test(asked)) return null;
  const s = inspectSchema(model);
  if (!s.ok) return { text: `I could not read the model: ${s.error}. Nothing that depends on it has been worked out.`, points: [], followUps: [], confidence: 0.3 };
  const tables = s.tables.filter(t => t.rows > 0 || t.storage !== 'imported');
  if (!tables.length) return { text: 'There are no tables in this workbook yet.', points: [], followUps: [], confidence: 1 };
  const points: string[] = [];
  for (const t of tables) {
    points.push(`${t.name} (${t.storage}${t.formerNames.length ? `, once called ${t.formerNames.join(', ')}` : ''}): ${t.rows.toLocaleString('en-US')} rows. Columns: ${t.columns.map(c => `${c.name} (${c.identifier && c.type !== 'date' ? 'identifier' : c.kind === 'percent' ? 'ratio' : c.type}${c.blanks ? `, ${c.blanks} blank` : ''})`).join(', ')}.`);
    const key = t.keys.find(k => k.unique);
    points.push(`Checked: ${key ? `${key.columns.join(' + ')} ${key.columns.length > 1 ? 'are' : 'is'} different on every row` : 'no column is different on every row'}${t.measures.length ? `; ${t.measures.length} measure${t.measures.length === 1 ? '' : 's'} (${t.measures.slice(0, 5).map(m => m.name).join(', ')})` : ''}${t.calculatedColumns.length ? `; calculated columns ${t.calculatedColumns.join(', ')}` : ''}${t.dateTable ? `; marked as a date table on ${t.dateTable}` : ''}.`);
    points.push(`Assumed (from names and shapes): ${t.assumptions.slice(0, 3).join(' ')}`);
  }
  if (s.relationships.length) points.push(`Relationships: ${s.relationships.map(r => `${r.from} to ${r.to}${r.active ? '' : ' (inactive)'}${r.problem ? `: ${r.problem}` : ''}`).join('; ')}.`);
  return { text: `This workbook has ${tables.length} table${tables.length === 1 ? '' : 's'}: ${andList(tables.map(t => t.name))}.`, points, followUps: [], confidence: 0.95 };
}
