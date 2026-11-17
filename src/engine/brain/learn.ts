// What MeeBI has learned: each request it understood, with the plan that carried it out, kept so the
// next request of the same kind is answered without asking Gemini again. Column names in the
// request become slots ({c1}, {c2}) and words the user chose (a new name, a filter value) become
// value slots ({v1}), so "make region chart with respect to industry" also serves "make city chart
// with respect to segment" on other data. Entries come from three places, checked in this order:
// what this device learned, what everyone learned (the shared file, and the open learning pull
// request on GitHub), and the seed examples. Entries never hold data values from the sheet.

import { normalizePlan, columnFinder, planColumns, schemaKey, type BrainPlan, type BrainSchema, type PlanChart, type PlanStep, type SchemaColumn } from './plan';

export interface LearnedEntry {
  /** a stable id for the pattern and its slot types */
  id: string;
  /** the request with column names and chosen words as slots, e.g. "make {c1} chart by {c2}" */
  pattern: string;
  /** the type of the column each {cN} slot stood for */
  slots: SchemaColumn['type'][];
  /** the plan, with "{cN}" and "{vN}" in place of the slot names and words */
  plan: BrainPlan;
  /** columns the plan uses that the request did not name (the planner worked them out); they must exist to reuse it */
  fixed?: { name: string; type: SchemaColumn['type'] }[];
  /** the data it was learned on (a key of its headings) */
  schema: string;
  source: 'gemini' | 'seed' | 'person';
  learnedAt: string;
}

export interface Corpus { version: 1; entries: LearnedEntry[] }

// ── reading a request into a pattern ─────────────────────────────────────────

/** Words that change nothing about what is asked, and everyday variants said one way. */
const DROP = new Set(['a', 'an', 'the', 'please', 'kindly', 'can', 'could', 'would', 'you', 'me', 'i', 'want', 'need', 'some', 'just', 'quickly', 'also', 'for', 'us']);
const SAME: [RegExp, string][] = [
  [/\bwith respect to\b|\bw\.?\s?r\.?\s?t\b\.?|\bin terms of\b|\bacross\b|\bper\b|\bby each\b|\bfor each\b|\bwise\b/g, ' by '],
  [/\bheat\s*-?\s*maps?\b/g, ' heatmap '],
  [/\b(?:graph|plot|visual|visualization|visualisation|diagram)s?\b/g, ' chart '],
  [/\bcharts\b/g, ' chart '],
  [/\b(?:create|build|draw|generate|give|prepare|design|produce|show me|put together|set up)\b/g, ' make '],
  [/\b(?:showcasing|showing|displaying|depicting|that shows|which shows|to show|illustrating)\b/g, ' showing '],
  [/\b(?:report page|dashboards)\b/g, ' dashboard '],
  [/\band then\b|\bafter that\b|\bthen\b|;/g, ' then '],
];

const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

function canon(text: string): string {
  let t = ` ${text.replace(/[‘’]/g, "'").replace(/[“”]/g, '"')} `;
  for (const [re, to] of SAME) t = t.replace(new RegExp(re.source, 'gi'), to);
  t = t.replace(/[,.!?:()"']+/g, ' ');
  return t.split(/\s+/).filter(w => w && !DROP.has(w.toLowerCase())).join(' ').trim();
}

/** The ways a heading may be written in a sentence: "owner_education" as "owner education" or "owner_education". */
function forms(name: string): string[] {
  const spaced = name.replace(/[_\-.]+/g, ' ').replace(/([a-z])([A-Z])/g, '$1 $2').replace(/\s+/g, ' ').trim();
  return [...new Set([name, spaced, spaced.replace(/ /g, '')].filter(f => f.length >= 2))];
}

interface Read { text: string; cols: SchemaColumn[] }

/** The request in its plain form with each column it names replaced by {c1}, {c2}... in the order said. */
export function readRequest(request: string, schema: BrainSchema): Read {
  let t = canon(request);
  const all = schema.tables.flatMap(tb => tb.columns);
  // longest names first, so "Order Date" is found before "Date"
  const cands = all.flatMap(c => forms(c.name).map(f => ({ f, c }))).sort((a, b) => b.f.length - a.f.length);
  const marks: SchemaColumn[] = [];
  for (const { f, c } of cands) {
    const re = new RegExp(`(^|[^\\w{])${esc(f)}(?:s|es)?(?=$|[^\\w}])`, 'gi');
    t = t.replace(re, (_m, pre) => { marks.push(c); return `${pre}\u0001${marks.length - 1}\u0002`; });
  }
  // number the slots in the order they are said
  const cols: SchemaColumn[] = [];
  t = t.replace(/\u0001(\d+)\u0002/g, (_m, i) => {
    const c = marks[Number(i)];
    let k = cols.indexOf(c);
    if (k < 0) { cols.push(c); k = cols.length - 1; }
    return `{c${k + 1}}`;
  });
  return { text: t, cols };
}

// ── turning a plan into an entry and back ────────────────────────────────────

/** Apply f to every name and word in a plan that came from the request. */
function mapPlan(p: BrainPlan, col: (s: string) => string, word: (s: string) => string): BrainPlan {
  const chart = (c: PlanChart): PlanChart => ({
    ...c, ...(c.title ? { title: word(c.title) } : {}), ...(c.table ? { table: c.table } : {}),
    x: c.x.map(col), ...(c.series ? { series: col(c.series) } : {}),
    values: c.values.map(v => ({ ...v, ...(v.column ? { column: col(v.column) } : {}) })),
    ...(c.filters ? { filters: c.filters.map(f => ({ ...f, column: col(f.column), ...(typeof f.value === 'string' ? { value: word(f.value) } : {}), ...(f.values ? { values: f.values.map(word) } : {}) })) } : {}),
  });
  const step = (s: PlanStep): PlanStep => {
    switch (s.kind) {
      case 'chart': return { kind: 'chart', chart: chart(s.chart) };
      case 'dashboard': return { kind: 'dashboard', title: word(s.title), charts: s.charts.map(chart) };
      case 'renameTable': return { kind: 'renameTable', to: word(s.to), ...(s.from ? { from: word(s.from) } : {}) };
      case 'renameColumn': return { kind: 'renameColumn', ...(s.table ? { table: s.table } : {}), from: col(s.from), to: word(s.to) };
      case 'measure': return { ...s, name: word(s.name) };
      case 'ask': return { kind: 'ask', question: word(s.question) };
      case 'answer': return {
        kind: 'answer', text: word(s.text),
        figures: s.figures.map(f => ({
          ...f, value: { ...f.value, ...(f.value.column ? { column: col(f.value.column) } : {}) },
          ...(f.by ? { by: f.by.map(col) } : {}),
          ...(f.filters ? { filters: f.filters.map(x => ({ ...x, column: col(x.column), ...(typeof x.value === 'string' ? { value: word(x.value) } : {}), ...(x.values ? { values: x.values.map(word) } : {}) })) } : {}),
        })),
        ...(s.chart ? { chart: chart(s.chart) } : {}),
      };
      case 'sheet': return { kind: 'sheet', command: word(s.command), ...(s.table ? { table: s.table } : {}) };
    }
  };
  return { ...p, understood: word(p.understood), steps: p.steps.map(step) };
}

function hash(s: string): string {
  let h = 2166136261;
  for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619); }
  return (h >>> 0).toString(36);
}

/** The id of a record: a hash of its pattern, slot types and fixed headings, and nothing else. */
export function entryId(pattern: string, slots: readonly string[], fixed: readonly { name: string }[] = []): string {
  return hash(`${pattern}|${slots.join(',')}|${fixed.map(f => f.name.toLowerCase()).sort().join(',')}`);
}

/** Make a learned entry from a request and the plan that carried it out. */
export function toEntry(request: string, plan: BrainPlan, schema: BrainSchema, source: LearnedEntry['source'] = 'gemini', now = new Date()): LearnedEntry {
  const read = readRequest(request, schema);
  const slotOf = new Map(read.cols.map((c, i) => [c.name.toLowerCase(), `{c${i + 1}}`]));
  let pattern = read.text;
  // words the person chose that the plan uses as they are (a new name, a filter value) become {vN}
  const words: string[] = [];
  const literal = (s: string): string[] => {
    const out: string[] = [];
    const ofChart = (c: PlanChart) => c.filters?.forEach(f => { if (typeof f.value === 'string') out.push(f.value); f.values?.forEach(v => out.push(v)); });
    for (const st of plan.steps) {
      if (st.kind === 'renameTable') { out.push(st.to); if (st.from) out.push(st.from); }
      if (st.kind === 'renameColumn') out.push(st.to);
      if (st.kind === 'chart') ofChart(st.chart);
      if (st.kind === 'dashboard') st.charts.forEach(ofChart);
      if (st.kind === 'sheet') for (const m of st.command.matchAll(/"([^"]+)"/g)) out.push(m[1]);
      if (st.kind === 'answer') st.figures.forEach(f => f.filters?.forEach(x => { if (typeof x.value === 'string') out.push(x.value); x.values?.forEach(v => out.push(v)); }));
    }
    return out.filter(w => w.trim().length >= 1 && !/^\{[cv]\d+\}$/.test(w));
  };
  for (const w of [...new Set(literal(request))].sort((a, b) => b.length - a.length)) {
    // the pattern is the request in its plain form (punctuation taken out), so "jane.doe@example.com"
    // or "O'Brien-Smith, Mary" is looked for as it reads there too, not only as typed
    const re = [w, canon(w)].filter(f => f.trim()).map(f => new RegExp(`(^|[^\\w{])${esc(f)}(?=$|[^\\w}])`, 'i')).find(r => r.test(pattern));
    if (!re) continue;
    words.push(w);
    pattern = pattern.replace(new RegExp(re.source, 'gi'), (_m, pre) => `${pre}{v${words.length}}`);
  }
  // number value slots in the order they are said
  const order = [...pattern.matchAll(/\{v(\d+)\}/g)].map(m => Number(m[1]));
  const renum = new Map<number, number>();
  for (const n of order) if (!renum.has(n)) renum.set(n, renum.size + 1);
  pattern = pattern.replace(/\{v(\d+)\}/g, (_m, n) => `{v${renum.get(Number(n))}}`).toLowerCase();
  const wordSlot = new Map(words.map((w, i) => [w.toLowerCase(), `{v${renum.get(i + 1) ?? i + 1}}`]));
  const swapWords = (s: string) => {
    const whole = wordSlot.get(s.toLowerCase());
    if (whole) return whole;
    let out = s;
    // column names said inside a sentence (a title, a question) are swapped too
    for (const [name, slot] of [...slotOf].sort((a, b) => b[0].length - a[0].length)) out = out.replace(new RegExp(`(^|[^\\w{])${esc(name)}(?=$|[^\\w}])`, 'gi'), (_m, pre) => `${pre}${slot}`);
    for (const [w, slot] of [...wordSlot].sort((a, b) => b[0].length - a[0].length)) out = out.replace(new RegExp(`(^|[^\\w{])${esc(w)}(?=$|[^\\w}])`, 'gi'), (_m, pre) => `${pre}${slot}`);
    return out;
  };
  const templ = mapPlan(plan, c => slotOf.get(c.toLowerCase()) ?? c, swapWords);
  const find = columnFinder(schema);
  const fixed = planColumns(templ).filter(c => !/^\{c\d+\}$/.test(c)).map(c => ({ name: c, type: find(c)?.col.type ?? 'text' }));
  const slots = read.cols.map(c => c.type);
  return {
    id: entryId(pattern, slots, fixed),
    pattern, slots, plan: templ, ...(fixed.length ? { fixed } : {}), schema: schemaKey(schema), source, learnedAt: now.toISOString(),
  };
}

/** A learned plan for this request on this data, with the slots filled in (null when nothing fits). */
export function fillEntry(e: LearnedEntry, request: string, schema: BrainSchema): BrainPlan | null {
  const read = readRequest(request, schema);
  if (read.cols.length !== e.slots.length) return null;
  // slots must stand for columns of the same kind (a count by a text column is not a sum of a number)
  for (let i = 0; i < e.slots.length; i++) if (e.slots[i] !== read.cols[i].type && !(e.slots[i] !== 'number' && read.cols[i].type !== 'number')) return null;
  const find = columnFinder(schema);
  for (const f of e.fixed ?? []) { const c = find(f.name); if (!c || (c.col.type === 'number') !== (f.type === 'number')) return null; }
  // the pattern as a regular expression: {cN} must be the same column slot, {vN} any words
  const parts = e.pattern.split(/(\{[cv]\d+\})/);
  const vOrder: number[] = [];
  const src = parts.map(p => {
    const m = /^\{([cv])(\d+)\}$/.exec(p);
    if (!m) return esc(p);
    if (m[1] === 'c') return esc(p);
    vOrder.push(Number(m[2]));
    return '(.+?)';
  }).join('');
  const hit = new RegExp(`^${src}$`, 'i').exec(read.text);
  if (!hit) return null;
  const words = new Map<string, string>();
  vOrder.forEach((n, i) => { if (!words.has(`{v${n}}`)) words.set(`{v${n}}`, asTyped(hit[i + 1], request)); });
  // a value slot that captured a column slot is a different request
  if ([...words.values()].some(w => /\{c\d+\}/.test(w))) return null;
  const cols = new Map(read.cols.map((c, i) => [`{c${i + 1}}`, c.name]));
  const fill = (s: string) => s.replace(/\{([cv])(\d+)\}/g, (m) => cols.get(m) ?? words.get(m) ?? m);
  const plan = mapPlan(e.plan, fill, fill);
  const checked = normalizePlan(plan, schema);
  return checked.plan && !checked.problems.length ? checked.plan : null;
}

/** A word caught in the plain form of the request, as the person typed it ("jane doe@example com" → "jane.doe@example.com"). */
function asTyped(caught: string, request: string): string {
  const parts = caught.trim().split(/\s+/).filter(Boolean).map(esc);
  if (!parts.length) return caught;
  const m = new RegExp(`(?<![\\w])${parts.join(`[\\s,.!?:()"'‘’“”]+`)}(?![\\w])`, 'i').exec(request);
  return m ? m[0] : caught;
}

/** The first entry that fits the request on this data. Entries learned on this same data win. */
export function lookup(entries: LearnedEntry[], request: string, schema: BrainSchema): { plan: BrainPlan; entry: LearnedEntry } | null {
  const key = schemaKey(schema);
  const ordered = [...entries.filter(e => e.schema === key), ...entries.filter(e => e.schema !== key)];
  for (const e of ordered) {
    try { const plan = fillEntry(e, request, schema); if (plan) return { plan, entry: e }; } catch { /* a damaged entry is skipped */ }
  }
  return null;
}

/** Add entries to a corpus, keeping one per id (the newest), at most max of them. */
export function mergeEntries(base: LearnedEntry[], add: LearnedEntry[], max = 5000): LearnedEntry[] {
  const byId = new Map<string, LearnedEntry>();
  for (const e of [...base, ...add]) if (e && typeof e.id === 'string' && typeof e.pattern === 'string' && e.plan) byId.set(e.id, e);
  return [...byId.values()].slice(-max);
}

/** Is this a usable entry (from a file or a request)? Checked against its own slots so junk can't get in. */
export function validEntry(x: unknown): x is LearnedEntry {
  if (!x || typeof x !== 'object') return false;
  const e = x as LearnedEntry;
  if (typeof e.id !== 'string' || typeof e.pattern !== 'string' || e.pattern.length > 600 || !Array.isArray(e.slots) || e.slots.length > 12) return false;
  if (!e.plan || typeof e.plan !== 'object' || !Array.isArray(e.plan.steps) || e.plan.steps.length > 12) return false;
  if (JSON.stringify(e).length > 12_000) return false;
  // the plan must read cleanly against a made-up outline of its own slot columns
  const cols: SchemaColumn[] = [
    ...e.slots.map((t, i) => ({ name: `{c${i + 1}}`, type: (['number', 'text', 'date', 'bool'] as const).includes(t) ? t : 'text' as const })),
    ...(Array.isArray(e.fixed) ? e.fixed.filter(f => f && typeof f.name === 'string').map(f => ({ name: f.name, type: f.type })) : []),
  ];
  const { plan } = normalizePlan(e.plan, { tables: [{ name: 'T', columns: cols }] });
  return !!plan;
}

/**
 * The learned plans closest to this request, as worked examples for the planner (local model or
 * Gemini). Closeness is the share of the request's words the pattern shares, slots counting as
 * words; only plans that read cleanly are used. Entries hold headings and the request's words, never
 * data values.
 */
export function similarEntries(entries: LearnedEntry[], request: string, schema: BrainSchema, n = 3): [string, string][] {
  const read = readRequest(request, schema);
  const words = (t: string) => new Set(t.toLowerCase().replace(/\{c\d+\}/g, ' {c} ').replace(/\{v\d+\}/g, ' {v} ').split(/[^a-z0-9{}]+/).filter(w => w.length > 1));
  const want = words(read.text);
  if (!want.size) return [];
  const scored = entries.map(e => {
    const have = words(e.pattern);
    let both = 0;
    for (const w of want) if (have.has(w)) both++;
    return { e, score: both / (want.size + have.size - both) };
  }).filter(x => x.score >= 0.25).sort((a, b) => b.score - a.score);
  const out: [string, string][] = [];
  const seen = new Set<string>();
  for (const { e } of scored) {
    if (out.length >= n || seen.has(e.pattern)) continue;
    seen.add(e.pattern);
    const { understood, steps } = e.plan;
    out.push([e.pattern, JSON.stringify({ understood, steps })]);
  }
  return out;
}

// ── what may be shared ───────────────────────────────────────────────────────
//
// Shared learning sends records to MeeBI's server, and the server can hand them to every user. A
// record may hold only approved template fields: the request pattern made of template words and
// {cN}/{vN} slots, slot types, and a plan whose every free word is a template word or a slot. A
// filter value, a name, an email address or an account number the person typed must have become a
// {vN} slot; when one is still there in any form, the record is not shared at all. Display text
// (the "understood" sentence, chart titles) that is not template-only is replaced, not sent.

/** Words a request pattern and a plan may contain besides slots. Nothing here names a person, a place or a value. */
const TEMPLATE_WORDS = new Set(`
a about above across add added after against ago all also among an and any are area as ascending asc at average avg axis
bar be below best between biggest blank blanks bold bottom breakdown bubble by card cards change chart charts clustered
column columns combo compare compared comparison contains count counted counting counts create created cumulative
dashboard data date dates day days decreasing delete desc descending distinct distribution do does donut down
duplicate duplicates each empty equal equals every fewer figure filter filtered first for freeze from funnel gauge
give graduation greater group grouped has have header headers heatmap high higher highest highlight how in increasing
is it its kpi largest last least less line lines list lowest low lower make many map matrix max maximum mean measure
median min minimum month monthly months more most much new no not number of on one only or order orders over overall
owner per percent percentage pie plot quarter quarterly rank ranked rate ratio region remove rename renamed row rows
sales scatter second share show showing shown single smallest sort sorted split stacked step sum table than that the
their them then there these this those to top total totals treemap trend under unique up value values vs was waterfall
week weekday what when where which with within year yearly years yellow country differ differs different
difference differences vary varies versus break see find get look looks spread mix grow growth rise fall changes
`.split(/\s+/).filter(Boolean));

/** Plan fields whose value is a fixed choice (a chart type, an aggregation), checked by the plan reader itself. */
const CHOICE_KEYS = new Set(['kind', 'type', 'agg', 'op', 'dir', 'sort', 'dateLevel', 'id', 'version']);
/** Plan fields that hold a heading (a column or table of the data); a heading is schema, not a value, but must not look like one. */
const HEADING_KEYS = new Set(['column', 'x', 'series', 'by', 'table', 'from']);

/** a run of four or more digits on its own: an account, phone, order or card number, not a template */
const RAW_NUMBER = /^\d{4,}$/;
/** A number a plan may hold as it is (a top 10, a 3-month window): small, with at most two decimals. */
const smallNumber = (v: number) => Number.isFinite(v) && Math.abs(v) < 1000 && Math.abs(v * 100 - Math.round(v * 100)) < 1e-9;

const looksLikeValue = (s: string) => /@|\d{4,}|[^\x20-\x7e]/.test(s) || /\b[a-z]*\d[a-z\d]*-[a-z\d-]+\b/i.test(s);

/** Does every field of `given` (at any depth) also exist in `known`? Extra fields are data the planner never reads. */
function onlyKnownKeys(given: unknown, known: unknown): boolean {
  if (given === undefined || given === null || typeof given !== 'object') return true;
  if (Array.isArray(given)) return Array.isArray(known) && given.length === known.length && given.every((g, i) => onlyKnownKeys(g, known[i]));
  if (!known || typeof known !== 'object' || Array.isArray(known)) return false;
  const k = known as Record<string, unknown>;
  return Object.entries(given as Record<string, unknown>).every(([key, v]) => v === undefined || (key in k && onlyKnownKeys(v, k[key])));
}

/** Is this text made only of template words, slots ({c1}, {v2}, {f1.total}) and small numbers? */
export function templateOnly(text: string): boolean {
  for (const raw of text.match(/\{[^}]*\}|[^\s{}]+/g) ?? []) {
    if (/^\{(?:[cv]\d+|f\d+\.[a-zA-Z]+)\}$/.test(raw)) continue;
    if (raw.startsWith('{')) return false;
    if (/@/.test(raw)) return false;
    const t = raw.replace(/^[\s,.;:!?()"'‘’“”]+|[\s,.;:!?()"'‘’“”]+$/g, '');
    if (!t) continue;
    if (/^\d{1,3}(?:\.\d{1,2})?%?$/.test(t)) continue;
    // a word with punctuation inside (O'Brien-Smith, ACC-0045, jane.doe) is never a template word
    if (!/^[a-z]+$/i.test(t)) return false;
    if (!TEMPLATE_WORDS.has(t.toLowerCase())) return false;
  }
  return true;
}

/**
 * The record as it may be shared, or null when it cannot be: only the approved fields, every free
 * word a template word or a slot. Used before a record leaves the device and again on the server,
 * before it is stored or served.
 */
export function shareableEntry(x: unknown): LearnedEntry | null {
  if (!validEntry(x)) return null;
  const e = x;
  // the id is a short hash of the pattern, nothing else: it must be exactly that hash, so an email,
  // a name or a raw numeric identifier (an account or phone number) sent as the id is refused
  if (typeof e.id !== 'string' || !/^[a-z0-9]{1,7}$/.test(e.id)) return null;
  if (!Array.isArray(e.fixed) && e.fixed !== undefined) return null;
  if (e.id !== entryId(e.pattern, e.slots, (e.fixed ?? []).map(f => ({ name: String(f?.name ?? '') })))) return null;
  // the data key is a short hash of the headings too, never a number someone typed
  if (typeof e.schema !== 'string' || !/^[a-z0-9]{1,7}$/.test(e.schema) || RAW_NUMBER.test(e.schema)) return null;
  const TYPES = ['number', 'text', 'date', 'bool'];
  if (!e.slots.every(t => TYPES.includes(t))) return null;
  if (Array.isArray(e.fixed) && !e.fixed.every(f => f && typeof f.name === 'string' && TYPES.includes(f.type))) return null;
  if (!templateOnly(e.pattern)) return null;
  // the plan is rebuilt by the planner's own reader: a field it does not know is not shared, and
  // is refused rather than quietly copied
  const outline = { tables: [{ name: 'T', columns: [
    ...e.slots.map((t, i) => ({ name: `{c${i + 1}}`, type: t })),
    ...(Array.isArray(e.fixed) ? e.fixed.map(f => ({ name: String(f.name), type: f.type })) : []),
  ] }] };
  const known = normalizePlan(e.plan, outline).plan;
  if (!known || !onlyKnownKeys(e.plan, known)) return null;
  if (e.source !== 'gemini' && e.source !== 'seed' && e.source !== 'person') return null;
  const fixed = Array.isArray(e.fixed) ? e.fixed.map(f => ({ name: String(f.name), type: f.type })) : undefined;
  if (fixed?.some(f => looksLikeValue(f.name) || f.name.length > 60)) return null;
  let ok = true;
  const clean = (v: unknown, key: string): unknown => {
    if (!ok) return undefined;
    if (typeof v === 'boolean' || v == null) return v;
    // a number the person typed (a customer number, a threshold) must have become a {vN} slot
    if (typeof v === 'number') { if (!smallNumber(v)) ok = false; return v; }
    if (Array.isArray(v)) return v.map(x => clean(x, key));
    if (typeof v === 'object') {
      const out: Record<string, unknown> = {};
      for (const [k, val] of Object.entries(v as Record<string, unknown>)) {
        // display text that is not template-only is left out (the app writes its own)
        if ((k === 'title') && typeof val === 'string' && !templateOnly(val)) continue;
        out[k] = clean(val, k);
      }
      return out;
    }
    const s = String(v);
    if (CHOICE_KEYS.has(key)) { if (!/^[A-Za-z0-9]{1,30}$/.test(s) || looksLikeValue(s)) ok = false; return s; }
    if (HEADING_KEYS.has(key)) { if (!/^\{c\d+\}$/.test(s) && (looksLikeValue(s) || s.length > 60)) ok = false; return s; }
    if (key === 'understood') return templateOnly(s) ? s : 'A learned request.';
    if (key === 'formula') { if (!(s.match(/\{[^}]*\}|[A-Za-z_]\w*|\S/g) ?? []).every(t => /^\{c\d+\}$/.test(t) || /^[A-Z][A-Z.]*$/.test(t) || /^[^\w\s]$/.test(t) || /^\d{1,3}$/.test(t))) ok = false; return s; }
    // filter values, measure and table names, answer sentences, questions and sheet commands
    if (!templateOnly(s)) ok = false;
    return s;
  };
  const plan = clean(known, 'plan') as BrainPlan;
  if (!ok) return null;
  const out: LearnedEntry = {
    id: e.id, pattern: e.pattern, slots: [...e.slots], plan, ...(fixed?.length ? { fixed } : {}),
    schema: e.schema, source: e.source,
    // the day only: the time of day says nothing the corpus needs
    learnedAt: /^\d{4}-\d{2}-\d{2}/.test(String(e.learnedAt)) ? `${String(e.learnedAt).slice(0, 10)}T00:00:00.000Z` : '1970-01-01T00:00:00.000Z',
  };
  return validEntry(out) ? out : null;
}

/** Is shared learning switched on for this build? Off unless the build sets VITE_SHARED_LEARNING=on. */
export function sharedLearningOn(env: Record<string, unknown> | undefined): boolean {
  return String(env?.VITE_SHARED_LEARNING ?? '').toLowerCase() === 'on';
}
