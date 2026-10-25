// A field defined in words ("Tenure = Dateofliving - Dateofjoining", "Salary Band = categorize
// MonthlyIncome into slabs", "Attrition Risk Flag = OverTime = Yes, low JobSatisfaction") as the
// calculated column formula MeeBI keeps in the sheet. Used by a pasted brief and by Ask.

import type { Model } from './model';
import type { Table } from './types';
import { colRef, tableRef } from './quickMeasures';
import { daxFromEnglish } from './daxFromEnglish';

export interface DerivedField { name: string; text: string }
const fmtN = (n: number) => n.toLocaleString('en-US');
const squash = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, '');

/** The columns a sentence names, in the order it names them. */
export function columnsNamed(model: Model, t: Table, text: string): { name: string; type: string; at: number }[] {
  const ds = model.dataset(t.id);
  if (!ds) return [];
  const flat = text.toLowerCase();
  const out: { name: string; type: string; at: number }[] = [];
  const taken: [number, number][] = [];
  const hs = ds.headers.map((h, i) => ({ h, i })).sort((a, b) => b.h.length - a.h.length);
  for (const { h, i } of hs) {
    const forms = [h.toLowerCase(), h.toLowerCase().replace(/([a-z])([A-Z])/g, '$1 $2'), h.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase()];
    for (const f of forms) {
      if (f.length < 3) continue;
      const re = new RegExp(`(?<![a-z0-9])${f.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![a-z0-9])`, 'i');
      const m = re.exec(flat);
      if (m && !taken.some(([a, b]) => m.index < b && a < m.index + f.length)) {
        taken.push([m.index, m.index + f.length]);
        out.push({ name: h, type: ds.types[i], at: m.index });
        break;
      }
    }
  }
  return out.sort((a, b) => a.at - b.at);
}

function numbersOf(model: Model, t: Table, col: string): number[] {
  const ds = model.dataset(t.id);
  const i = ds?.headers.indexOf(col) ?? -1;
  return i < 0 ? [] : (ds!.cols[i].filter(v => typeof v === 'number' && isFinite(v)) as number[]);
}
const quantile = (xs: number[], q: number) => { const s = [...xs].sort((a, b) => a - b); return s.length ? s[Math.min(s.length - 1, Math.max(0, Math.floor(q * (s.length - 1))))] : 0; };
/** A round number near x (5,000 rather than 4,873). */
function nice(x: number): number {
  if (!isFinite(x) || x === 0) return 0;
  const p = Math.pow(10, Math.floor(Math.log10(Math.abs(x))) - (Math.abs(x) >= 100 ? 1 : 0));
  return Math.round(x / p) * p;
}

// ── derived fields in words ─────────────────────────────────────────────

export interface Derived { formula: string; how: string; numeric: boolean; measure?: { name: string; dax: string; format: string } }

/** A calculated column for a field the brief defines in words, or why it cannot be made. */
export function derivedFormula(model: Model, t: Table, f: DerivedField): Derived | { error: string } {
  const text = f.text;
  const lower = text.toLowerCase();
  // the columns the definition names, then any the field's own name holds ("Grade Band")
  const named = columnsNamed(model, t, `${text} ${f.name}`).filter(c => squash(c.name) !== squash(f.name))
    // a number column of serial dates ("Dateofjoining" read before its format is set) counts as a date
    .map(c => (c.type === 'number' && /date|joining|leaving|hired?\b|dob\b/i.test(c.name) ? { ...c, type: 'date' } : c));
  const nums = named.filter(c => c.type === 'number');
  const dates = named.filter(c => c.type === 'date');
  const ref = (c: string) => `[@[${c}]]`;
  const T = tableRef(t.name);
  const avgMeasure = (name: string) => ({ name: `Avg ${name}`, dax: `AVERAGE ( ${colRef(t.name, name)} )`, format: '0.00' });
  void T;

  // "low under 60, medium 60 to 80, high above 80": bands with their own labels and limits
  const bands = explicitBands(text);
  // "Hours Band" over study_hours: a number column holding a word of the name
  const bandCol = nums[0]?.name ?? (() => { const ds = model.dataset(t.id); const ws = f.name.toLowerCase().split(/[^a-z0-9]+/).filter(w => w.length >= 4 && !/^(?:band|bands|group|level|tier|bucket|slab|class|range)$/.test(w)); return ds?.headers.find((h, i) => ds.types[i] === 'number' && ws.some(w => h.toLowerCase().includes(w))); })();
  if (bands && bandCol) {
    const c = bandCol;
    let out = bands.top ? `"${bands.top}"` : '""';
    for (let k = bands.steps.length - 1; k >= 0; k--) out = `IF(${ref(c)}${bands.steps[k].op}${bands.steps[k].at},"${bands.steps[k].label}",${out})`;
    return { formula: `=IF(ISBLANK(${ref(c)}),"(Blank)",${out})`, numeric: false, how: `${c} in bands: ${bands.said}` };
  }
  // "Pass when grade is at least 60 else Fail", "if OverTime is Yes and JobSatisfaction is 1 then High else Low"
  const choice = ifThenElse(model, t, text, f.name);
  if (choice) return choice;

  // "Dateofliving - Dateofjoining (leavers) / CurrentDate - Dateofjoining (current staff)": time between two dates
  if (dates.length >= 1 && (/[-−–]|minus|difference|between|until|since|to\s+(?:today|now)/i.test(text) || /tenure|age|duration|days|length/i.test(f.name))) {
    // "from Dateofjoining to Dateofliving" names the start first; "Dateofliving - Dateofjoining" the end first
    const fromTo = dates.length >= 2 && /\bfrom\b[^]*\b(?:to|until|till|and)\b/i.test(text) && !/[-−–]|minus/.test(text);
    const end = dates.length >= 2 ? dates[fromTo ? 1 : 0].name : undefined;
    const start = dates.length >= 2 ? dates[fromTo ? 0 : 1].name : dates[0].name;
    const now = /current\s*date|today|now|active|current/i.test(text) || !end;
    const unit = /month/i.test(`${f.name} ${text}`) ? 'months' : /\bdays?\b/i.test(`${f.name} ${text}`) && !/year/i.test(`${f.name} ${text}`) ? 'days' : 'years';
    const endExpr = end ? (now ? `IF(ISBLANK(${ref(end)}),TODAY(),${ref(end)})` : ref(end)) : 'TODAY()';
    const span = `(${endExpr}-${ref(start)})`;
    // BLANK() rather than "" keeps the column a number column (Power BI refuses a column of mixed types)
    const formula = unit === 'days' ? `=IF(ISBLANK(${ref(start)}),BLANK(),${span})` : `=IF(ISBLANK(${ref(start)}),BLANK(),ROUND(${span}/${unit === 'months' ? '30.4375' : '365.25'},1))`;
    return { formula, numeric: true, how: `${unit} from ${start} to ${end ?? 'today'}${end && now ? ` (today when ${end} is blank, for people still here)` : ''}`, measure: { name: `Avg ${f.name}`, dax: `AVERAGE ( ${colRef(t.name, f.name)} )`, format: '0.0' } };
  }
  // "average of A + B + C + D"
  if (/\b(?:average|mean|avg)\b/.test(lower) && nums.length >= 2) {
    const cols = nums.map(c => c.name);
    // written as (A + B + C) / n: the same on every row in MeeBI and in Power BI's DAX
    return { formula: `=ROUND((${cols.map(ref).join('+')})/${cols.length},2)`, numeric: true, how: `the average of ${cols.join(', ')} on each row`, measure: avgMeasure(f.name) };
  }
  if (/\b(?:sum|total|add(?:ed)?|plus|combined)\b/.test(lower) && nums.length >= 2) {
    const cols = nums.map(c => c.name);
    return { formula: `=${cols.map(ref).join('+')}`, numeric: true, how: `${cols.join(' + ')} on each row`, measure: avgMeasure(f.name) };
  }
  // "categorize MonthlyIncome into slabs": bands at round numbers near the quartiles
  if (/\b(?:band|slab|bucket|bin|tier|categori[sz]e|group|bracket|range)s?\b/.test(`${lower} ${f.name.toLowerCase()}`) && nums.length >= 1) {
    const c = nums[0].name;
    const xs = numbersOf(model, t, c);
    if (!xs.length) return { error: `${c} has no numbers to band` };
    const cuts = [...new Set([0.25, 0.5, 0.75].map(q => nice(quantile(xs, q))))].filter(x => x > Math.min(...xs) && x < Math.max(...xs)).sort((a, b) => a - b);
    if (!cuts.length) return { error: `${c} has too few different values to band` };
    const label = (k: number) => (k === 0 ? `Up to ${fmtN(cuts[0])}` : k === cuts.length ? `Over ${fmtN(cuts[cuts.length - 1])}` : `${fmtN(cuts[k - 1] + (Number.isInteger(cuts[k - 1]) ? 1 : 0))} to ${fmtN(cuts[k])}`);
    let out = `"${label(cuts.length)}"`;
    for (let k = cuts.length - 1; k >= 0; k--) out = `IF(${ref(c)}<=${cuts[k]},"${label(k)}",${out})`;
    return { formula: `=IF(ISBLANK(${ref(c)}),"(Blank)",${out})`, numeric: false, how: `${c} in ${cuts.length + 1} bands: ${Array.from({ length: cuts.length + 1 }, (_, k) => label(k)).join(', ')} (cut at round numbers near the quartiles)` };
  }
  // "a flag based on combinations (e.g., Tenure < 2 years, OverTime = Yes, low JobSatisfaction)"
  if (/\b(?:flag|risk|combination|based\s+on|when|if)\b/.test(`${lower} ${f.name.toLowerCase()}`)) {
    const inner = /\(([^()]*)\)/.exec(text)?.[1] ?? text;
    const parts = inner.replace(/^\s*(?:e\.?\s*g\.?|for\s+example|such\s+as|i\.?\s*e\.?)[,:]?\s*/i, '').split(/\s*(?:,|;|\+|\band\b|\bor\b)\s*/i).map(x => x.trim()).filter(Boolean);
    const conds: { expr: string; said: string }[] = [];
    for (const p of parts) {
      const cmp = /^(.+?)\s*(<=|>=|<>|!=|<|>|=)\s*(.+)$/.exec(p);
      if (cmp) {
        const col = columnsNamed(model, t, cmp[1])[0];
        if (!col) continue;
        const raw = cmp[3].trim().replace(/^["']|["']$/g, '');
        const n = Number(raw.replace(/[,%]|\s*(?:years?|yrs?|months?|days?)\s*$/i, ''));
        const op = cmp[2] === '!=' ? '<>' : cmp[2];
        conds.push({ expr: `${ref(col.name)}${op}${isFinite(n) && col.type === 'number' ? n : `"${raw}"`}`, said: `${col.name} ${op} ${raw}` });
        continue;
      }
      const lvl = /^(low|lower|poor|short|few|little|high|higher|long|many|frequent)\s+(.+)$/i.exec(p);
      if (lvl) {
        const col = columnsNamed(model, t, lvl[2])[0];
        if (!col || col.type !== 'number') continue;
        const xs = numbersOf(model, t, col.name);
        if (!xs.length) continue;
        const lo = Math.min(...xs), hi = Math.max(...xs), distinct = new Set(xs).size;
        const low = /^(low|lower|poor|short|few|little)$/i.test(lvl[1]);
        // a 1 to 4 score: low is the bottom third of the scale; a measure with many values: the bottom quarter
        const cut = distinct <= 10 ? (low ? Math.floor(lo + (hi - lo) / 3) : Math.ceil(hi - (hi - lo) / 3)) : nice(quantile(xs, low ? 0.25 : 0.75));
        conds.push({ expr: `${ref(col.name)}${low ? '<=' : '>='}${cut}`, said: `${col.name} ${low ? '<=' : '>='} ${cut}` });
      }
    }
    if (!conds.length) return { error: `I could not read the conditions in "${inner}"; write them like "Tenure < 2, OverTime = Yes, JobSatisfaction <= 2"` };
    const count = conds.map(c => `IF(${c.expr},1,0)`).join('+');
    const high = conds.length >= 3 ? 2 : conds.length;
    const formula = conds.length === 1 ? `=IF(${conds[0].expr},"High risk","Low risk")` : `=IF(${count}>=${high},"High risk",IF(${count}>=1,"Medium risk","Low risk"))`;
    return { formula, numeric: false, how: conds.length === 1 ? `High risk when ${conds[0].said}` : `High risk when at least ${high} of ${conds.map(c => c.said).join(', ')} hold, Medium risk when one does, Low risk otherwise` };
  }
  // anything else: the plain-English DAX writer
  const draft = daxFromEnglish(model, `new column ${f.name} = ${text}`);
  if (draft?.kind === 'column' && draft.formula) return { formula: draft.formula.startsWith('=') ? draft.formula : `=${draft.formula}`, numeric: true, how: draft.explain };
  return { error: `I could not work out a formula from "${text}" with the columns of ${t.name}` };
}


// ── labels by limits, and one value or another by a condition ──

const NUM = String.raw`(-?\d[\d,]*(?:\.\d+)?)\s*(?:k\b)?%?`;
const toNum = (x: string) => Number(x.replace(/,/g, '')) * (/k\s*$/i.test(x) ? 1000 : 1);

/** "low under 60, medium 60 to 80, high above 80" (in any order): the limits from the bottom up. */
function explicitBands(text: string): { steps: { op: '<' | '<='; at: number; label: string }[]; top?: string; said: string } | null {
  const body = text.replace(/^[^:]*:\s*/, m => (/\d/.test(m) ? m : ''));
  const parts = body.split(/\s*[,;]\s*|\s+\band\b\s+(?=[A-Za-z"'][\w "'-]*\s+(?:under|below|less|over|above|more|greater|from|between|\d))/i).map(x => x.trim()).filter(Boolean);
  if (parts.length < 2) return null;
  type B = { label: string; lo?: number; hi?: number; loIncl?: boolean; hiIncl?: boolean };
  const out: B[] = [];
  const lab = (x: string) => x.replace(/^["'(]|["')]$/g, '').replace(/\s*(?:is|=|:|for|when|if)\s*$/i, '').trim();
  for (const p of parts) {
    let m: RegExpExecArray | null;
    if ((m = new RegExp(`^(.+?)\\s*[:=(]?\\s*(?:under|below|less\\s+than|<)\\s*${NUM}\\)?$`, 'i').exec(p))) out.push({ label: lab(m[1]), hi: toNum(m[2]), hiIncl: false });
    else if ((m = new RegExp(`^(.+?)\\s*[:=(]?\\s*(?:up\\s+to|at\\s+most|<=)\\s*${NUM}\\)?$`, 'i').exec(p))) out.push({ label: lab(m[1]), hi: toNum(m[2]), hiIncl: true });
    else if ((m = new RegExp(`^(.+?)\\s*[:=(]?\\s*(?:above|over|more\\s+than|greater\\s+than|>)\\s*${NUM}\\)?$`, 'i').exec(p))) out.push({ label: lab(m[1]), lo: toNum(m[2]), loIncl: false });
    else if ((m = new RegExp(`^(.+?)\\s*[:=(]?\\s*(?:at\\s+least|>=)\\s*${NUM}\\)?$`, 'i').exec(p)) || (m = new RegExp(`^(.+?)\\s*[:=(]?\\s*${NUM}\\s*\\+\\)?$`, 'i').exec(p))) out.push({ label: lab(m[1]), lo: toNum(m[2]), loIncl: true });
    else if ((m = new RegExp(`^(.+?)\\s*[:=(]?\\s*(?:from\\s+|between\\s+)?${NUM}\\s*(?:to|-|\u2013|and|till|until)\\s*${NUM}\\)?$`, 'i').exec(p))) out.push({ label: lab(m[1]), lo: toNum(m[2]), hi: toNum(m[3]), loIncl: true, hiIncl: true });
    else return null;
  }
  if (out.some(b => !b.label || b.label.split(/\s+/).length > 5)) return null;
  // bottom up: by upper limit, the open-ended top band last
  const sorted = [...out].sort((a, b) => (a.hi ?? Infinity) - (b.hi ?? Infinity) || (a.lo ?? -Infinity) - (b.lo ?? -Infinity));
  const top = sorted[sorted.length - 1].hi === undefined ? sorted.pop()!.label : undefined;
  const steps = sorted.map(b => ({ op: (b.hiIncl ? '<=' : '<') as '<' | '<=', at: b.hi!, label: b.label }));
  const said = out.map(b => `${b.label} ${b.lo !== undefined && b.hi !== undefined ? `${fmtN(b.lo)} to ${fmtN(b.hi)}` : b.hi !== undefined ? `${b.hiIncl ? 'up to' : 'under'} ${fmtN(b.hi)}` : `${b.loIncl ? 'from' : 'above'} ${fmtN(b.lo!)}`}`).join(', ');
  return { steps, top, said };
}

/** One condition in words ("grade is at least 60", "OverTime is Yes") as a formula test. */
function condition(model: Model, t: Table, words: string): { expr: string; said: string } | null {
  const cols = columnsNamed(model, t, words);
  const col = cols[0];
  if (!col) return null;
  const ref = `[@[${col.name}]]`;
  const after = words.slice(words.toLowerCase().indexOf(col.name.toLowerCase()) >= 0 ? words.toLowerCase().indexOf(col.name.toLowerCase()) + col.name.length : 0).trim()
    || words.replace(new RegExp(col.name.replace(/([a-z])([A-Z])/g, '$1 $2'), 'i'), '').trim();
  const ops: [RegExp, string][] = [
    [/^(?:is\s+)?(?:at\s+least|no\s+less\s+than|>=|greater\s+than\s+or\s+equal\s+to)\s*/i, '>='],
    [/^(?:is\s+)?(?:at\s+most|no\s+more\s+than|<=|less\s+than\s+or\s+equal\s+to)\s*/i, '<='],
    [/^(?:is\s+)?(?:more\s+than|greater\s+than|above|over|higher\s+than|>)\s*/i, '>'],
    [/^(?:is\s+)?(?:less\s+than|below|under|lower\s+than|<)\s*/i, '<'],
    [/^(?:is\s+not|isn'?t|not\s+equal\s+to|<>|!=|does\s+not\s+equal)\s*/i, '<>'],
    [/^(?:is|equals?|=|==|of)\s*/i, '='],
  ];
  for (const [re, op] of ops) {
    const m = re.exec(after);
    if (!m) continue;
    const raw = after.slice(m[0].length).trim().replace(/^["']|["']$/g, '');
    if (!raw) return null;
    const n = Number(raw.replace(/,/g, '').replace(/%$/, ''));
    const isN = raw !== '' && Number.isFinite(n) && (col.type === 'number' || /^-?[\d.,]+%?$/.test(raw));
    if (!isN && op !== '=' && op !== '<>') return null;
    // the data's own spelling of a text value ("Yes" for "yes")
    const ds = model.dataset(t.id);
    const ci = ds?.headers.indexOf(col.name) ?? -1;
    const own = !isN && ci >= 0 ? ds!.cols[ci].find(v => typeof v === 'string' && v.trim().toLowerCase() === raw.toLowerCase()) : undefined;
    const val = typeof own === 'string' ? own.trim() : raw;
    return { expr: `${ref}${op}${isN ? n : `"${val.replace(/"/g, '""')}"`}`, said: `${col.name} ${op} ${val}` };
  }
  return null;
}

function ifThenElse(model: Model, t: Table, text: string, name = ''): Derived | null {
  const s = text.replace(/\s+/g, ' ').trim();
  let yes: string | undefined, cond: string | undefined, no: string | undefined;
  let m = /^(?:if|when)\s+(.+?),?\s+(?:then\s+)?["']?([^,"']+?)["']?,?\s+(?:else|otherwise)\s+["']?(.+?)["']?\.?$/i.exec(s);
  if (m) [, cond, yes, no] = m;
  else if ((m = /^(?:(?:(?!\b(?:when|if|where)\b).)*?\b(?:is|=|as|be)\s+)?["']?([^"']+?)["']?\s+(?:when|if|where|for)\s+(.+?),?\s+(?:else|otherwise|and\s+["']?[^"']+["']?\s+otherwise)\s+["']?(.+?)["']?\.?$/i.exec(s))) [, yes, cond, no] = m;
  // "a risk flag where OverTime is Yes and JobSatisfaction is 1": a flag with no labels given
  else if ((m = /^(?:where|when|if|for(?:\s+rows?\s+(?:where|with))?|that\s+(?:is|marks?|flags?)\s+(?:rows?\s+)?(?:where|when|with))\s+(.+?)\.?$/i.exec(s))) {
    cond = m[1];
    [yes, no] = /risk/i.test(name) ? ['High risk', 'Low risk'] : ['Yes', 'No'];
  }
  if (!yes || !cond || !no) return null;
  const join = /\bor\b/i.test(cond) && !/\band\b/i.test(cond) ? 'OR' : 'AND';
  const conds = cond.split(/\s+\b(?:and|or)\b\s+/i).map(c => condition(model, t, c)).filter((c): c is { expr: string; said: string } => !!c);
  if (!conds.length) return null;
  const lit = (x: string) => (/^-?\d+(?:\.\d+)?$/.test(x.trim()) ? x.trim() : `"${x.trim()}"`);
  const test = conds.length === 1 ? conds[0].expr : `${join}(${conds.map(c => c.expr).join(',')})`;
  const numeric = /^-?\d+(?:\.\d+)?$/.test(yes.trim()) && /^-?\d+(?:\.\d+)?$/.test(no.trim());
  return { formula: `=IF(${test},${lit(yes)},${lit(no)})`, numeric, how: `${yes.trim()} when ${conds.map(c => c.said).join(join === 'OR' ? ' or ' : ' and ')}, otherwise ${no.trim()}` };
}
