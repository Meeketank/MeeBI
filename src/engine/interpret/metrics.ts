// Business metrics that one word does not settle: "churn rate", "margin", "retention", "average
// per account", "weighted average". Each is either worked out by its one standard formula (said
// back with the answer), or asked: the meanings that give different numbers are offered side by
// side, and a meaning that the data cannot support is said, not forced.
//
// A metric the workbook has defined (a measure or a column of that name) is never second-guessed:
// these rules only apply when nothing in the data already answers to the words.

import type { Schema, TableEntry, Field } from './schema';
import type { Clarification } from './query';

/** A metric worked out by a formula of its own (a measure made for the answer, or saved by the task). */
export interface DefinedMetric { name: string; dax: string; description: string }

const q = (s: string) => `'${s.replace(/'/g, "''")}'`;
const c = (t: string, col: string) => `${q(t)}[${col}]`;
const list = (xs: string[], last = 'or') => (xs.length <= 1 ? xs.join('') : `${xs.slice(0, -1).join(', ')} ${last} ${xs[xs.length - 1]}`);

export type MetricReading =
  | { clarify: Clarification }
  | { metric: DefinedMetric; rest: string; table: string; note: string }
  | null;

const RATE = '(?:rate|ratio|%|percent(?:age)?|share)';
const CHURN = new RegExp(`\\b(?:churn|attrition|cancellation|turnover|logo\\s+churn)\\s+${RATE}(?:\\s*\\(([^)]+)\\))?`, 'i');
const RETENTION = new RegExp(`\\b(?:retention|net\\s+revenue\\s+retention|nrr|grr|gross\\s+retention)(?:\\s+${RATE})?\\b`, 'i');
const MARGIN = /\b(?:(?:profit|gross|net|operating)\s+)?margins?(?:\s+%|\s+percent(?:age)?)?(?:\s*\(([^)]+)\))?/i;
const AOV = /\b(?:average\s+order\s+(?:value|size)|aov|average\s+basket(?:\s+(?:value|size))?|basket\s+size)\b/i;
const WEIGHTED = /\bweighted\s+(?:average|avg|mean)\s+(?:of\s+)?(.+?)\s+(?:weighted\s+)?(?:by|using|on)\s+(.+?)(?=\s+(?:by|per|for|in|across|where|as)\b|[?.!,]|$)|\b(.+?)\s+weighted\s+by\s+(.+?)(?=\s+(?:by|per|for|in|across|where|as)\b|[?.!,]|$)/i;
const PER_ENTITY = /\b(?:average|avg|mean|typical)\s+(.+?)\s+(?:per|for\s+each|for\s+every|by)\s+([a-z][\w-]*)\b/i;
const UNDEFINED = /\b(arpu|arpa|ltv|clv|cltv|lifetime\s+value|conversion\s+rate|cac|payback|nps\s+score\s+change|activation\s+rate)\b/i;

/** Does anything in the data answer to these words already (a measure or a column of that name)? */
function named(schema: Schema, words: string): boolean {
  return schema.link(words, { min: 0.9 }).some(x => x.field.kind === 'measure' || x.field.isNumber);
}

function only(schema: Schema): TableEntry | undefined {
  const ts = schema.tables.filter(t => t.fields.some(f => f.kind === 'column'));
  return ts.length === 1 ? ts[0] : undefined;
}

function numberCol(schema: Schema, phrase: string, table?: string): Field | undefined {
  const hits = schema.link(phrase, { want: 'number', table, min: 0.72 }).filter(x => x.field.kind === 'column' && x.field.isNumber);
  return hits[0] && (!hits[1] || hits[1].score < hits[0].score - 0.04) ? hits[0].field : undefined;
}

/** A metric named in the request that needs its meaning settled (or worked out by its standard formula). */
export function readBusinessMetric(text: string, schema: Schema): MetricReading {
  // ── weighted averages: "weighted average CSAT by Seats", "CSAT weighted by seats" ──
  const w = WEIGHTED.exec(text);
  if (w) {
    const xs = (w[1] ?? w[3]).replace(/^(?:the|a|an|show|what\s+is|give\s+me)\s+/i, '').trim(), ys = (w[2] ?? w[4]).trim();
    const x = numberCol(schema, xs), y = x ? numberCol(schema, ys, x.table) : undefined;
    if (!x || !y) return { clarify: { question: `Which number should be averaged, and which one weights it? I could not find ${!x ? `"${xs}"` : `"${ys}"`} as a number column.`, choices: [] } };
    const t = x.table;
    const dax = `DIVIDE(SUMX(FILTER(${q(t)}, NOT(ISBLANK(${c(t, x.name)}))), ${c(t, x.name)} * ${c(t, y.name)}), CALCULATE(SUM(${c(t, y.name)}), NOT(ISBLANK(${c(t, x.name)}))))`;
    const name = `Weighted average ${x.name} by ${y.name}`;
    return { metric: { name, dax, description: `the sum of ${x.name} × ${y.name}, divided by the total ${y.name} of the same rows (rows with no ${x.name} are left out of both)` }, rest: text.replace(w[0], ' ').trim(), table: t, note: `${name}: each ${x.name} counts in proportion to its ${y.name}; rows with no ${x.name} are left out of both parts.` };
  }

  // ── average order value: one standard formula ──
  const aov = AOV.exec(text);
  if (aov && !named(schema, aov[0])) {
    const t = only(schema) ?? schema.tables.find(x => x.fields.some(f => /order|invoice|transaction|receipt|basket/i.test(f.name) && f.isId));
    const order = t?.fields.find(f => /order|invoice|transaction|receipt|basket/i.test(f.name) && (f.isId || f.role === 'id')) ?? t?.idField;
    const amount = t?.mainAmount;
    if (!t || !order || !amount) return { clarify: { question: 'Average order value needs an amount and an order number to count orders by. Which columns are they?', choices: [] } };
    const name = 'Average order value';
    return { metric: { name, dax: `DIVIDE(SUM(${c(t.name, amount.name)}), DISTINCTCOUNT(${c(t.name, order.name)}))`, description: `total ${amount.name} divided by the number of different ${order.name}` }, rest: text.replace(aov[0], ' ').trim(), table: t.name, note: `Average order value = total ${amount.name} ÷ number of different ${order.name} (an order with several lines counts once).` };
  }

  // ── churn and attrition rates: three common meanings, three different numbers ──
  const ch = CHURN.exec(text);
  if (ch && !named(schema, ch[0].replace(/\s*\(.*$/, ''))) {
    const t = only(schema);
    const pick = (ch[1] ?? '').toLowerCase();
    const what = /attrition|turnover/i.test(ch[0]) ? 'attrition' : 'churn';
    const ent = t?.idField?.entity?.[0] ?? 'record';
    const flag = t?.fields.find(f => f.isFlag && /churn|attrition|cancel|left|exit/i.test(f.name)) ?? t?.fields.find(f => f.values.some(v => /^(?:cancell?ed|churned|lost|left|inactive|closed)$/i.test(v.label)));
    const gone = flag?.isFlag ? flag.flagYes : flag?.values.find(v => /^(?:cancell?ed|churned|lost|left|inactive|closed)$/i.test(v.label))?.label;
    if (/event|observed/.test(pick)) {
      if (!t || !t.idField || !flag || !gone) return { clarify: { question: `Event ${what} needs an identifier and a column that marks who left. I could not find one${t ? ` in ${t.name}` : ''}. Define ${what} rate in Business definitions instead.`, choices: [] } };
      const id = c(t.name, t.idField.name);
      const name = `${what === 'churn' ? 'Churn' : 'Attrition'} rate (event)`;
      return { metric: { name, dax: `DIVIDE(CALCULATE(DISTINCTCOUNT(${id}), ${c(t.name, flag.name)} = "${gone}"), DISTINCTCOUNT(${id}))`, description: `${t.idField.name} counted once where ${flag.name} is ${gone}, divided by every ${t.idField.name} seen` }, rest: text.replace(ch[0], ' ').trim(), table: t.name, note: `${name} = ${t.idField.name}s with ${flag.name} ${gone} ÷ all ${t.idField.name}s seen in the rows used.` };
    }
    if (/start|base|cohort/.test(pick)) {
      return { clarify: { question: `${/cohort/.test(pick) ? 'Cohort' : 'Starting-base'} ${what} needs a rule for who was ${/cohort/.test(pick) ? 'in each cohort and by when they left' : 'active at the start of each period'}, which I cannot work out safely from the columns alone. Define ${what} rate in Business definitions (numerator, denominator and the date it is counted on) and I will use that every time.`, choices: [] } };
    }
    const base = text.replace(/\s*\([^)]*\)\s*$/, '');
    return { clarify: {
      question: `"${ch[0].trim()}" can mean different things that give different numbers. Event ${what}: ${ent}s that left ÷ every ${ent} seen in the period. Starting-base ${what}: of those active at the start of a period, the share that left during it. Cohort ${what}: the share of each signup group that has left by a given age. Which one do you mean?`,
      choices: [
        { label: `Event ${what} (per observed ${ent})`, ask: `${base} (event)` },
        { label: `Starting-base ${what}`, ask: `${base} (starting base)` },
        { label: `Cohort ${what}`, ask: `${base} (cohort)` },
      ],
    } };
  }

  // ── retention: logos or revenue, gross or net ──
  const rt = RETENTION.exec(text);
  if (rt && !named(schema, rt[0])) {
    return { clarify: { question: `"${rt[0].trim()}" can mean customer (logo) retention, gross revenue retention or net revenue retention, and each gives a different number. Define the one you use in Business definitions (numerator, denominator and the date it is counted on) and I will use it every time.`, choices: [] } };
  }

  // ── margin: a ratio of totals, or the average of each row's margin ──
  const mg = MARGIN.exec(text);
  if (mg && !named(schema, mg[0].replace(/\s*\(.*$/, ''))) {
    const t = only(schema);
    const profit = t?.fields.find(f => f.isNumber && /profit|margin|earning|gross/i.test(f.name) && !/%|percent|rate/i.test(f.name));
    const sales = t?.fields.find(f => f.isNumber && /sales|revenue|turnover|income|amount/i.test(f.name) && f !== profit);
    if (!t || !profit || !sales) return { clarify: { question: `Margin needs a profit column and a sales column to divide it by. Which columns are they?`, choices: [] } };
    const pick = (mg[1] ?? '').toLowerCase();
    const P = c(t.name, profit.name), S = c(t.name, sales.name);
    if (/total/.test(pick)) return { metric: { name: `Margin (${profit.name} / ${sales.name})`, dax: `DIVIDE(SUM(${P}), SUM(${S}))`, description: `total ${profit.name} divided by total ${sales.name}` }, rest: text.replace(mg[0], ' ').trim(), table: t.name, note: `Margin = total ${profit.name} ÷ total ${sales.name} (a ratio of totals: big sales weigh more).` };
    if (/average|row|each/.test(pick)) return { metric: { name: `Average row margin (${profit.name} / ${sales.name})`, dax: `AVERAGEX(FILTER(${q(t.name)}, ${S} <> 0), DIVIDE(${P}, ${S}))`, description: `the average of ${profit.name} ÷ ${sales.name} on each row` }, rest: text.replace(mg[0], ' ').trim(), table: t.name, note: `Margin = the average of each row's ${profit.name} ÷ ${sales.name} (every row weighs the same; rows with no ${sales.name} are left out).` };
    const base = text.replace(/\s*\([^)]*\)\s*$/, '');
    return { clarify: {
      question: `Margin can be worked out two ways that give different numbers: total ${profit.name} ÷ total ${sales.name} (a ratio of totals), or the average of each row's margin (every row weighs the same). Which one?`,
      choices: [
        { label: `Ratio of totals: total ${profit.name} / total ${sales.name}`, ask: `${base} (ratio of totals)` },
        { label: `Average of each row's margin`, ask: `${base} (average of rows)` },
      ],
    } };
  }

  // ── "average Billed per account" when an account has many rows ──
  const pe = PER_ENTITY.exec(text);
  if (pe) {
    const t = only(schema);
    const ent = t?.snapshot ? t.fields.find(f => f.name === t.snapshot!.key) : undefined;
    const x = t ? numberCol(schema, pe[1], t.name) : undefined;
    const said = pe[2].toLowerCase().replace(/s$/, '');
    if (t && ent && x && (ent.entity ?? []).some(e => e === said || said.startsWith(e))) {
      const date = t.snapshot!.date;
      return { clarify: {
        question: `Each ${said} has a row for every ${date}, so "average ${x.name} per ${said}" could mean the average of each ${said}'s total ${x.name}, or the average ${x.name} on one row (one ${said} on one ${date}). Which one?`,
        choices: [
          { label: `Average of each ${said}'s total ${x.name}`, ask: `total ${x.name} by ${ent.name}` },
          { label: `Average ${x.name} per row`, ask: `average ${x.name}` },
        ],
      } };
    }
  }

  // ── metrics with no single meaning, and no definition yet ──
  const ud = UNDEFINED.exec(text);
  if (ud && !named(schema, ud[1])) {
    return { clarify: { question: `"${ud[1]}" has no definition in this workbook, and it is worked out differently in different businesses. Define it in Business definitions (numerator, denominator and the rows it counts) and I will use that every time.`, choices: [] } };
  }
  return null;
}

/** For callers that list what a definition-less metric word could mean. */
export const AMBIGUOUS_METRIC_WORDS = list(['churn rate', 'attrition rate', 'retention', 'margin', 'ARPU', 'LTV', 'conversion rate']);
