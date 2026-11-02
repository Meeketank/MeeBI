// The schema linker: words from a sentence → the table, column, measure or value they mean.
//
// Every column is known by several names: its heading, the heading with short forms spelled out
// ("Emp ID" → employee id), the short forms people type for it ("Gross Profit" → gp), the everyday
// words for its idea ("Monthly Income" → salary, pay, payroll) and, for identifiers, the thing it
// identifies ("Customer ID" → customer). A phrase is scored against every name, allowing typos and
// abbreviations, and the result is a ranked list so the caller can tell a clear winner from a tie
// (a tie is asked back, never guessed).
//
// Nothing here knows any dataset: all names come from the open workbook.

import type { Model } from '../model';
import type { Agg } from '../types';
import { profileWorkbook, profileColumn, type ColumnRole, type NumberKind, type ColumnProfile } from '../understand';
import type { Value } from '../types';
import { distinctValues } from '../query';
import { closeWords } from '../english';
import { spellOutHeading, shortenHeading, headingShortNames, COMMON } from '../shortForms';
import { conceptsOfName, SYNONYMS } from '../analyst/frame';
import type { WorkbookContext } from '../taskPlan/contracts';
import { CONCEPT_WORDS, STOP, VALUE_SYNONYMS, stem, tokenize } from './lexicon';
import { dateFacts } from './time';
import type { BusinessDefinitions, ColumnDefinition, TableDefinition } from '../definitions/types';

export interface Form { words: string[]; weight: number }
export interface ValueEntry { label: string; key: string; words: string[]; compact: string }
export interface Field {
  kind: 'column' | 'measure';
  table: string;
  tableId?: string;
  name: string;
  type: string;
  role: ColumnRole | 'measure';
  numberKind?: NumberKind;
  defaultAgg: Agg;
  isDate: boolean;
  isId: boolean;
  isNumber: boolean;
  isFlag: boolean;
  flagYes?: string;
  /** whole numbers only (a count of things) */
  integers?: boolean;
  /** the thing this column names or identifies ("customer" for Customer ID) */
  entity?: string[];
  forms: Form[];
  values: ValueEntry[];
  concepts: string[];
  /** dates: the earliest and latest date, and whether every date is the 1st of a month */
  earliest?: number;
  latest?: number;
  monthly?: boolean;
  /** numbers: some rows are blank; some rows are 0 */
  hasBlanks?: boolean;
  hasZero?: boolean;
}
export interface TableEntry {
  name: string;
  id?: string;
  rows: number;
  fields: Field[];
  /** what one row is: stems of the table's subject words ("order", "employee") */
  subject: string[];
  idField?: Field;
  primaryDate?: Field;
  mainAmount?: Field;
  /** one row per thing per date (an account each month): the identifier and the date */
  snapshot?: { key: string; date: string };
}
export interface Candidate { field: Field; score: number; form: string }

/** Words of no help in telling columns apart: a measure called "Total Revenue" is the revenue. */
const GENERIC = new Set(['total', 'sum', 'amount', 'amt', 'value', 'count', 'number', 'no', 'num', 'of', 'the', 'avg', 'average', 'mean', 'overall']);
const ID_WORDS = new Set(['id', 'ids', 'key', 'code', 'no', 'number', 'num', 'ref', 'name', 'names', 'title', 'nbr', '#']);
const AVG_KINDS = new Set<NumberKind>(['rate', 'percent', 'score', 'duration', 'year']);
const DATE_NAME = /\b(?:date|day|dt|dob|period|month|time|timestamp|on)\b|date$/i;

export const words = (s: string) => tokenize(s).filter(w => w !== '%');
const stems = (s: string) => words(s).map(stem);

function addForm(forms: Form[], ws: string[], weight: number) {
  const w = ws.map(stem).filter(Boolean);
  if (!w.length) return;
  const key = w.join(' ');
  const have = forms.find(f => f.words.join(' ') === key);
  if (have) have.weight = Math.max(have.weight, weight); else forms.push({ words: w, weight });
}

function formsFor(name: string, concepts: string[], numeric: boolean, kind?: NumberKind): Form[] {
  const forms: Form[] = [];
  addForm(forms, words(name), 1);
  for (const r of spellOutHeading(name)) addForm(forms, r.flatMap(words), 1);
  for (const r of shortenHeading(name, 4)) addForm(forms, r.flatMap(words), 0.95);
  for (const s of headingShortNames(name)) addForm(forms, [s], 0.9);
  const content = words(name).filter(w => !GENERIC.has(w) && !ID_WORDS.has(w));
  if (content.length >= 2 && content.length <= 5) addForm(forms, [content.map(w => w[0]).join('')], 0.85);
  for (const c of concepts) for (const syn of SYNONYMS[c] ?? []) addForm(forms, words(syn), 0.82);
  // everyday words for the idea: only for the kind of column the idea is about
  for (const [, cw] of Object.entries(CONCEPT_WORDS)) {
    if (!cw.names.test(name)) continue;
    if (cw.kinds && !(numeric && (!kind || cw.kinds.includes(kind) || /revenue|sales|income|fee|price|profit|paid/i.test(name)))) continue;
    for (const s of cw.say) addForm(forms, [s], 0.78);
  }
  return forms;
}

/** The thing a column identifies or names: "Customer ID" → customer, "Emp ID" → employee. */
function entityOf(name: string): string[] | undefined {
  const ws = words(name);
  const rest = ws.filter(w => !ID_WORDS.has(w));
  if (!rest.length || rest.length === ws.length) return undefined;
  const spelled = rest.flatMap(w => (COMMON[w]?.length === 1 ? words(COMMON[w][0]) : [w]));
  return spelled.map(stem);
}

function looksLikeDate(name: string, type: string, min?: number, max?: number): boolean {
  if (type === 'date') return true;
  if (type !== 'number' || !DATE_NAME.test(name)) return false;
  return min !== undefined && max !== undefined && min >= 10000 && max <= 2958465;
}

export class Schema {
  readonly tables: TableEntry[];
  readonly fields: Field[];

  /** month the fiscal year starts (1 = January) */
  fiscalStart = 1;
  /** the workbook's business definitions */
  defs: BusinessDefinitions = {};

  private constructor(tables: TableEntry[]) {
    this.tables = tables;
    this.fields = tables.flatMap(t => t.fields);
  }

  /** The definition saved for a table, if any. */
  tableDef(table: string): TableDefinition | undefined {
    const t = this.table(table);
    return t?.id ? this.defs.tables?.[t.id] : undefined;
  }
  /** The definition saved for a column, if any. */
  columnDef(table: string, column: string): ColumnDefinition | undefined {
    const cols = this.tableDef(table)?.columns;
    if (!cols) return undefined;
    const key = Object.keys(cols).find(k => k.toLowerCase() === column.toLowerCase());
    return key ? cols[key] : undefined;
  }

  /** From the open workbook: names, data profiles (what each column holds) and the values of text columns. */
  static fromModel(model: Model, ctx?: WorkbookContext): Schema {
    const tables: TableEntry[] = [];
    const profiles = profileWorkbook(model);
    for (const p of profiles) {
      const t = p.table;
      const entry: TableEntry = { name: t.name, id: t.id, rows: p.rows, fields: [], subject: [...new Set([...stems(p.subject.one), ...stems(p.subject.many), ...stems(t.name)])] };
      const ds = model.dataset(t.id);
      for (const c of p.columns) {
        const f = fieldFrom(t.name, t.id, c, () => distinctValues(model, { table: t.id, column: c.name }, [], 600));
        if (f.isDate) {
          const col = ds?.cols[ds.headers.indexOf(c.name)];
          const facts = col ? dateFacts(c.name, col) : { name: c.name, latest: c.max, earliest: c.min };
          f.latest = facts.latest ?? c.max; f.earliest = facts.earliest ?? c.min; f.monthly = facts.monthly;
        }
        entry.fields.push(f);
      }
      // big tables profile from their preview: keep columns the profile did not see
      for (const bc of t.big?.columns ?? []) if (!entry.fields.some(f => f.name === bc.name)) entry.fields.push(plainField(t.name, t.id, bc.name, bc.type));
      entry.idField = entry.fields.find(f => f.isId && f.entity && f.entity.some(e => entry.subject.includes(e))) ?? (p.idCol ? entry.fields.find(f => f.name === p.idCol!.name) : undefined) ?? entry.fields.find(f => f.isId);
      entry.primaryDate = (p.trendDate && entry.fields.find(f => f.name === p.trendDate!.name)) || entry.fields.find(f => f.isDate);
      const amount = p.money ?? p.sums[0] ?? p.measures[0];
      entry.mainAmount = amount ? entry.fields.find(f => f.name === amount.name) : entry.fields.find(f => f.isNumber);
      if (ds) entry.snapshot = snapshotOf(entry, ds);
      tables.push(entry);
    }
    // a sheet not yet loaded as a table: read from its header row and values, so a brief that
    // starts "Load Sheet1" can be checked before anything runs
    for (const sh of model.wb.sheets) {
      if (model.wb.tables.some(t => t.sheetId === sh.id) || !sh.rows.length) continue;
      const head = (sh.rows[0] ?? []).map(v => (typeof v === 'string' ? v.trim() : ''));
      if (!head.some(Boolean)) continue;
      const body = sh.rows.slice(1);
      const entry: TableEntry = { name: sh.name, rows: body.length, fields: [], subject: [...new Set(stems(sh.name))] };
      head.forEach((h, i) => {
        if (!h) return;
        const col = body.map(r => (r[i] ?? null) as Value);
        const type = col.some(v => typeof v === 'string' && v.trim()) ? 'text' : col.some(v => typeof v === 'number') ? 'number' : col.some(v => typeof v === 'boolean') ? 'bool' : 'text';
        const c = profileColumn(h, i, type as never, col, body.length, Math.floor((Date.now() - Date.UTC(1899, 11, 30)) / 86400000));
        entry.fields.push(fieldFrom(sh.name, undefined, c, () => [...new Set(col.filter((v): v is string => typeof v === 'string' && !!v.trim()).map(v => v.trim()))].slice(0, 600).map(v => ({ key: v.toLowerCase(), label: v }))));
      });
      entry.idField = entry.fields.find(f => f.isId && f.entity?.some(e => entry.subject.includes(e))) ?? entry.fields.find(f => f.isId);
      entry.primaryDate = entry.fields.find(f => f.isDate);
      entry.mainAmount = entry.fields.find(f => f.isNumber && f.numberKind === 'money') ?? entry.fields.find(f => f.isNumber);
      tables.push(entry);
    }
    // tables the profile skipped (empty, calculated) still have names and columns
    for (const t of ctx?.tables ?? []) if (!tables.some(x => x.name === t.name)) tables.push(tableFromContext(t));
    for (const m of model.wb.measures) {
      const home = tables.find(t => t.id === m.tableId) ?? tables[0];
      if (!home) continue;
      const forms = formsFor(m.name, conceptsOfName(m.name), true);
      // the other names a defined metric goes by ("logo churn" for Churn rate)
      const def = model.wb.definitions?.metrics?.find(x => x.name.toLowerCase() === m.name.toLowerCase());
      for (const alias of def?.aliases ?? []) addForm(forms, words(alias), 1);
      home.fields.push({ kind: 'measure', table: home.name, tableId: home.id, name: m.name, type: 'number', role: 'measure', defaultAgg: 'sum', isDate: false, isId: false, isNumber: true, isFlag: false, concepts: conceptsOfName(m.name), forms, values: [] });
    }
    const schema = new Schema(tables);
    schema.fiscalStart = model.wb.settings.fiscalYearStart ?? 1;
    schema.defs = model.wb.definitions ?? {};
    return schema;
  }

  /** From names and types alone (no values): used when only the workbook's outline is at hand. */
  static fromContext(ctx: WorkbookContext): Schema {
    const tables = ctx.tables.map(tableFromContext);
    for (const m of ctx.measures) {
      const home = tables.find(t => t.name === m.table) ?? tables[0];
      if (home) home.fields.push({ kind: 'measure', table: home.name, name: m.name, type: 'number', role: 'measure', defaultAgg: 'sum', isDate: false, isId: false, isNumber: true, isFlag: false, concepts: [], forms: formsFor(m.name, [], true), values: [] });
    }
    return new Schema(tables);
  }

  table(name: string): TableEntry | undefined {
    const n = name.trim().replace(/^'|'$/g, '').toLowerCase();
    return this.tables.find(t => t.name.toLowerCase() === n);
  }

  /** Tables a phrase may name, best first ("the orders table", "subscription", "sales data"). */
  linkTable(phrase: string): { table: TableEntry; score: number }[] {
    const p = stems(phrase).filter(w => !STOP.has(w) && w !== 'table' && w !== 'query');
    if (!p.length) return [];
    return this.tables.map(t => {
      const names = [stems(t.name), t.subject];
      const score = Math.max(...names.map(n => cover(p, n)));
      return { table: t, score };
    }).filter(x => x.score >= 0.6).sort((a, b) => b.score - a.score);
  }

  /**
   * Fields a phrase may mean, best first. `want` prefers a kind of field (a number to add up, a
   * category to split by, a date for time) without ruling the others out.
   */
  link(phrase: string | string[], opts: { want?: 'number' | 'category' | 'date' | 'any'; table?: string; min?: number } = {}): Candidate[] {
    const p = (Array.isArray(phrase) ? phrase : stems(phrase)).filter(w => !STOP.has(w) || ID_WORDS.has(w));
    if (!p.length) return [];
    const out: Candidate[] = [];
    for (const f of this.fields) {
      if (opts.table && f.table !== opts.table) continue;
      let best = 0, form = '';
      for (const fm of f.forms) {
        const s = scoreForm(p, fm);
        if (s > best) { best = s; form = fm.words.join(' '); }
      }
      if (!best) continue;
      // a kind that fits the role it is wanted for is worth a little; one that cannot fit, a lot
      const want = opts.want ?? 'any';
      if (want === 'number') best += f.isNumber ? 0.04 : f.isId || f.isDate ? -0.25 : -0.1;
      if (want === 'category') best += !f.isNumber && !f.isDate ? 0.04 : f.isDate ? -0.1 : -0.2;
      if (want === 'date') best += f.isDate ? 0.08 : -0.3;
      if (f.kind === 'measure') best += 0.02;
      out.push({ field: f, score: Math.min(1.1, best), form });
    }
    return out.filter(c => c.score >= (opts.min ?? 0.6)).sort((a, b) => b.score - a.score || (a.field.kind === 'measure' ? -1 : 1));
  }

  /** Columns whose values include this phrase ("west" → Region = West, "r&d" → Department = R&D). */
  linkValue(phrase: string[], opts: { table?: string } = {}): { field: Field; value: ValueEntry; score: number }[] {
    const p = phrase.map(stem);
    const compact = phrase.join('').replace(/[^a-z0-9]/g, '');
    if (!compact) return [];
    const out: { field: Field; value: ValueEntry; score: number }[] = [];
    for (const f of this.fields) {
      if (opts.table && f.table !== opts.table) continue;
      for (const v of f.values) {
        let s = 0;
        if (v.compact === compact) s = 1;
        else if (v.words.length === p.length && v.words.every((w, i) => w === p[i])) s = 0.97;
        else if (p.length === 1 && compact.length >= 5 && v.words.length === 1 && closeWords(compact, v.compact)) s = 0.8;
        if (s) out.push({ field: f, value: v, score: s });
      }
    }
    // "men" for Male, "women" for Female: only when the data has that value
    if (!out.length && phrase.length === 1 && VALUE_SYNONYMS[phrase[0]]) {
      for (const alt of VALUE_SYNONYMS[phrase[0]]) {
        const hits = this.linkValue([alt], opts).filter(h => h.score >= 0.97);
        if (hits.length) return hits.map(h => ({ ...h, score: 0.95 }));
      }
    }
    return out.sort((a, b) => b.score - a.score);
  }

  /**
   * The columns a group word names: "dates", "amounts", "counts", "percentages", "ids", "text",
   * "all numbers", "the three dates". Null when the phrase is not a group word.
   */
  group(phrase: string, table?: string): Field[] | null {
    const p = phrase.toLowerCase().replace(/^(?:all\s+(?:of\s+)?(?:the\s+)?|the\s+|every\s+)/, '').replace(/\s+(?:columns?|fields?)$/, '').replace(/^(?:\w+\s+)?(?=(?:date|number|numeric|amount|money|currency|count|percent|id|text)s?\b)/, m => (/^(?:one|two|three|four|five|six|seven|eight|nine|ten|\d+)\s+$/.test(m) ? '' : m)).trim();
    const fields = this.fields.filter(f => f.kind === 'column' && (!table || f.table.toLowerCase() === table.toLowerCase()));
    const money = (f: Field) => f.isNumber && !f.isFlag && (f.numberKind === 'money' || /revenue|sales|income|fee|price|cost|profit|amount|amt|paid|spend|expense|salary|wage|budget|value|margin|tax/i.test(f.name)) && !/%|percent|rate|ratio|score|count|qty|quantity/i.test(f.name);
    const percent = (f: Field) => f.isNumber && (/%|percent|pct|ratio|share|rate\b/i.test(f.name) || (f.numberKind === 'percent' && !/score|rating|index|points/i.test(f.name)));
    const count = (f: Field) => f.isNumber && !money(f) && !percent(f) && !!f.integers && f.numberKind !== 'year' && f.numberKind !== 'score' && !/score|rating|age\b|year/i.test(f.name) && !/^(?:avg|average|mean)\b/i.test(f.name);
    const tests: [RegExp, (f: Field) => boolean][] = [
      [/^(?:dates?|date\s+(?:time\s+)?(?:columns?|fields?|values?)|datetimes?|timestamps?)$/, f => f.isDate],
      [/^(?:amounts?|money|monetary(?:\s+values?)?|currency(?:\s+values?)?|currencies|financials?|values?\s+in\s+money|revenues?\s+and\s+costs?)$/, money],
      [/^(?:counts?|quantities|quantity\s+columns?|integers?|whole\s+numbers?|tallies)$/, count],
      [/^(?:percent(?:age)?s?|%s?|rates?|ratios?|shares?)$/, percent],
      [/^(?:ids?|identifiers?|keys?|codes?)$/, f => f.isId],
      [/^(?:numbers?|numeric(?:\s+values?)?|measures?|metrics?)$/, f => f.isNumber],
      [/^(?:texts?|categories|labels|names|strings?)$/, f => !f.isNumber && !f.isDate && !f.isId],
    ];
    for (const [re, test] of tests) if (re.test(p)) return fields.filter(test);
    return null;
  }
}

/** An identifier that repeats, and a date that makes it unique: one row per thing per date. */
function snapshotOf(t: TableEntry, ds: { headers: string[]; cols: Value[][]; rowCount: number }): TableEntry['snapshot'] {
  const id = t.idField;
  if (!id || ds.rowCount < 4 || ds.rowCount > 500000) return undefined;
  const ic = ds.cols[ds.headers.indexOf(id.name)];
  if (!ic || new Set(ic).size >= ds.rowCount * 0.95) return undefined;
  for (const d of t.fields.filter(f => f.isDate && f.kind === 'column')) {
    const dc = ds.cols[ds.headers.indexOf(d.name)];
    if (!dc) continue;
    const seen = new Set<string>();
    let ok = true;
    for (let i = 0; i < ds.rowCount && ok; i++) { const k = `${ic[i]}\u0001${dc[i]}`; if (seen.has(k) || dc[i] === null) ok = false; seen.add(k); }
    // a periodic date (a month-end, a snapshot day) is shared by many rows; an order's own date is not
    const dates = new Set(dc).size;
    if (ok && dates > 1 && dates <= ds.rowCount / 2) return { key: id.name, date: d.name };
  }
  return undefined;
}

/** A field from a column's data profile (what it holds, its role) and, for text, its values. */
function fieldFrom(table: string, tableId: string | undefined, c: ColumnProfile, valuesOf: () => { key: string; label: string }[]): Field {
  const concepts = conceptsOfName(c.name);
  const numeric = c.type === 'number';
  const isDate = looksLikeDate(c.name, c.type, c.min, c.max) || c.role === 'date';
  const isId = c.role === 'id' || ((!numeric || c.note.startsWith('a code')) && (c.role === 'entity' || c.role === 'category') && /\b(?:id|code|key|no)\b/i.test(c.name));
  const flagYes = c.role === 'flag' ? c.flagValue ?? c.top.find(x => /^(yes|y|true|1)$/i.test(x.label))?.label : undefined;
  const integers = numeric && !isDate && c.top.every(x => /^-?\d+$/.test(x.label));
  const f: Field = {
    kind: 'column', table, tableId, name: c.name, type: isDate ? 'date' : c.type, role: isDate ? 'date' : c.role, numberKind: c.kind,
    defaultAgg: 'sum', isDate, isId, isNumber: numeric && !isDate && !isId, isFlag: c.role === 'flag' && !!flagYes && /^(?:yes|y|true|1)$/i.test(flagYes), flagYes, integers, concepts,
    entity: entityOf(c.name) ?? (c.role === 'entity' ? stems(c.name) : undefined),
    forms: formsFor(c.name, concepts, numeric, c.kind), values: [],
  };
  if (f.entity && (isId || !numeric)) addForm(f.forms, f.entity, 0.95);
  if (f.isNumber) { f.hasBlanks = c.fillRate < 1; f.hasZero = c.min !== undefined && c.max !== undefined && c.min <= 0 && c.max >= 0; }
  f.defaultAgg = f.isNumber ? (c.agg === 'avg' || (c.kind && AVG_KINDS.has(c.kind)) || /salary|income|wage|\bctc\b|compensation|stipend/i.test(c.name) || /^(?:avg|average|mean)\b/i.test(c.name) || /%|percent|rate|ratio|score|rating|price|age\b/i.test(c.name) ? 'avg' : 'sum') : isId || !numeric ? 'countDistinct' : 'sum';
  if (!numeric && !isDate && c.distinct <= 2000 && c.role !== 'empty') {
    try {
      for (const v of valuesOf()) {
        const label = v.label;
        if (!label || label === '(Blank)') continue;
        f.values.push({ label, key: v.key, words: words(label).map(stem), compact: label.toLowerCase().replace(/[^a-z0-9]/g, '') });
      }
    } catch { /* a column with no readable values is still a column */ }
  }
  return f;
}

function plainField(table: string, tableId: string | undefined, name: string, type: string): Field {
  const isDate = type === 'date' || (type === 'number' && /\bdate\b/i.test(name));
  const isId = /\b(?:id|code|key)\b|^(?:sr|sl|s\.?no)$/i.test(name);
  const numeric = type === 'number';
  const concepts = conceptsOfName(name);
  const entity = entityOf(name);
  const forms = formsFor(name, concepts, numeric);
  if (entity && (isId || !numeric)) addForm(forms, entity, 0.95);
  return { kind: 'column', table, tableId, name, type: isDate ? 'date' : type, role: isDate ? 'date' : isId ? 'id' : numeric ? 'measure' : 'category', defaultAgg: numeric && !isId ? (/%|rate|avg|average|score|price|age/i.test(name) ? 'avg' : 'sum') : 'countDistinct', isDate, isId, isNumber: numeric && !isDate && !isId, isFlag: false, concepts, entity, forms, values: [] };
}

function tableFromContext(t: WorkbookContext['tables'][number]): TableEntry {
  const fields = t.columns.map(c => plainField(t.name, undefined, c.name, c.type));
  const subject = [...new Set(stems(t.name))];
  return { name: t.name, rows: t.rows, fields, subject, idField: fields.find(f => f.isId), primaryDate: fields.find(f => f.isDate), mainAmount: fields.find(f => f.isNumber) };
}

/** How well one word fits another: the same, a typo of it, or a short form of it. */
function wordFit(p: string, f: string, loose = true): number {
  if (p === f) return 1;
  if (!loose) return 0;
  if (p.length >= 4 && f.length >= 4 && closeWords(p, f)) return 0.85;
  if (p.length >= 3 && f.length >= p.length + 2 && f.startsWith(p)) return 0.7;
  return 0;
}

/** Share of `p` found in `f` (each word counted once). */
function cover(p: string[], f: string[]): number {
  let got = 0;
  const used = new Set<number>();
  for (const w of p) {
    let best = 0, at = -1;
    f.forEach((x, i) => { if (used.has(i)) return; const s = wordFit(w, x); if (s > best) { best = s; at = i; } });
    if (at >= 0) used.add(at);
    got += best;
  }
  return got / p.length;
}

/** A phrase against one name: everything said should be in the name, and most of the name said. */
function scoreForm(p: string[], fm: Form): number {
  const fw = fm.words;
  let got = 0;
  const used = new Set<number>();
  for (const w of p) {
    let best = 0, at = -1;
    // typos and short forms only against a column's own name, never against a synonym of it
    fw.forEach((x, i) => { if (used.has(i)) return; const s = wordFit(w, x, fm.weight >= 0.9); if (s > best) { best = s; at = i; } });
    if (at >= 0 && best > 0) { used.add(at); got += best; }
  }
  if (!got) return 0;
  const phraseCover = got / p.length;
  const meaningful = fw.filter(w => !GENERIC.has(w));
  const said = [...used].filter(i => !GENERIC.has(fw[i])).length;
  const formCover = meaningful.length ? said / meaningful.length : 1;
  if (!said && meaningful.length) return 0;
  return fm.weight * (0.7 * phraseCover + 0.3 * formCover);
}
