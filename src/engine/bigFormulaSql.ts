// A row formula of a big table (=[@Units]*[@Price], =IF([Region]="north","N","S"), =TEXT([Date],"mmm yyyy"))
// written as one DuckDB expression, so it is worked out for millions of rows in one statement and
// again for a row when a cell it reads changes. It reads the formula with the sheet's own parser and
// follows Excel's rules where SQL differs: text compares without case, blanks join text as "",
// WEEKDAY counts from Sunday = 1, MOD takes the divisor's sign, LEFT and RIGHT take one letter by default.
// A function or reference it can't write in SQL gives an error; the caller then works the formula out
// with the sheet's engine, one row at a time.

import { parse, type Node } from './formula/parser';

const qi = (s: string) => '"' + s.replace(/"/g, '""') + '"';
const qs = (s: string) => "'" + s.replace(/'/g, "''") + "'";

/** The kind of value an expression gives, when it can be told from the formula alone. */
type Kind = 'num' | 'text' | 'bool' | 'date' | 'any';
interface Sql { s: string; k: Kind; col?: string; blank?: boolean; /** never NULL */ nn?: boolean }

class Unsupported extends Error {}
const no = (why: string): never => { throw new Unsupported(why); };

const num = (s: string): Sql => ({ s, k: 'num' });
const text = (s: string, nn = false): Sql => ({ s, k: 'text', nn });
const bool = (s: string): Sql => ({ s, k: 'bool' });
const date = (s: string): Sql => ({ s, k: 'date' });

/** Excel's PROPER: the first letter of each run of letters in capitals, the rest in lower case. */
export function properSql(x: string): string {
  // (an empty text has no runs, and joining no runs gives NULL, so it is kept as it is)
  return `if(${x} = '', '', array_to_string(list_transform(regexp_extract_all(lower(${x}), '\\p{L}+|\\P{L}+'), s -> upper(left(s, 1)) || substr(s, 2)), ''))`;
}

/** A value as the text Excel joins (blank is "", 3.0 is "3", TRUE is "TRUE"). */
function str(a: Sql): string {
  if (a.k === 'text') return a.nn || /^'([^']|'')*'$/.test(a.s) ? a.s : `coalesce(${a.s}, '')`;
  if (a.k === 'num') return `coalesce(format('{:.15g}', CAST(${a.s} AS DOUBLE)), '')`;
  if (a.k === 'bool') return `coalesce(CASE WHEN ${a.s} THEN 'TRUE' ELSE 'FALSE' END, '')`;
  if (a.k === 'date') return `coalesce(CAST(${a.s} AS VARCHAR), '')`;
  const x = a.s;
  return `coalesce(CASE WHEN typeof(${x}) IN ('DOUBLE', 'FLOAT') OR typeof(${x}) LIKE 'DECIMAL%' THEN format('{:.15g}', CAST(${x} AS DOUBLE)) WHEN typeof(${x}) = 'BOOLEAN' THEN upper(CAST(${x} AS VARCHAR)) ELSE CAST(${x} AS VARCHAR) END, '')`;
}
/** A value as a number (Excel turns TRUE into 1). */
function n(a: Sql): string {
  if (a.k === 'bool') return `CAST(${a.s} AS INTEGER)`;
  if (a.k === 'text') return `TRY_CAST(${a.s} AS DOUBLE)`;
  return a.s;
}
/** A value as a whole number for SQL arguments (counts, positions). */
const whole = (a: Sql) => (/^-?\d+$/.test(a.s) ? a.s : `CAST(trunc(${n(a)}) AS BIGINT)`);
/** A value as a condition (Excel: any number but 0 is TRUE). */
function cond(a: Sql): string {
  if (a.k === 'bool') return a.s;
  // a blank is FALSE
  if (a.k === 'num') return `coalesce(${a.s} <> 0, FALSE)`;
  return `coalesce(TRY_CAST(${a.s} AS BOOLEAN), FALSE)`;
}
// TRY_CAST, so a text that isn't a date is a blank rather than stopping the whole column
const asDate = (a: Sql) => (a.k === 'date' ? a.s : `TRY_CAST(${a.s} AS DATE)`);
const asTs = (a: Sql) => `TRY_CAST(${a.s} AS TIMESTAMP)`;

/** Kinds that agree, for the branches of IF and friends. */
function joinKind(list: Sql[]): Kind {
  const ks = [...new Set(list.filter(x => !x.blank).map(x => x.k))];
  return ks.length === 1 ? ks[0] : 'any';
}
/** Branches of a CASE in one SQL type: when they differ, all of them become text (as DuckDB can't mix them). */
function branches(list: Sql[]): string[] {
  const ks = new Set(list.filter(x => !x.blank).map(x => x.k));
  // a column of unknown type sits with numbers or dates as it is; next to text it is written as text
  const known = [...ks].filter(k => k !== 'any');
  if (known.length <= 1 && !(known[0] === 'text' && ks.has('any')) && !(known[0] === 'bool' && ks.has('any'))) return list.map(x => x.s);
  return list.map(x => (x.blank ? 'NULL' : str(x)));
}

/** Excel number formats TEXT() can write in SQL; others are left to the sheet's engine. */
function textFormat(v: Sql, fmt: string): string {
  const f = fmt.trim();
  const isDate = /[dmyhs]/i.test(f.replace(/"[^"]*"/g, '')) && !/[0#]/.test(f);
  if (isDate) {
    const ampm = /AM\/PM|A\/P/i.test(f);
    const marks: string[] = [];
    const keep = (x: string) => { marks.push(x); return `\u0000${marks.length - 1}\u0000`; };
    const hour = (h: string) => (ampm ? (h.length > 1 ? '%I' : '%-I') : h.length > 1 ? '%H' : '%-H');
    let out = f.replace(/"([^"]*)"/g, (_, t: string) => keep(t.replace(/%/g, '%%')));
    // minutes are the mm next to an hour or seconds; every other m is a month
    out = out.replace(/(h{1,2}):mm/gi, (_, h: string) => keep(`${hour(h)}:%M`)).replace(/mm:ss/gi, () => keep('%M:%S'));
    const map: [RegExp, string][] = [
      [/yyyy/gi, '%Y'], [/yy/gi, '%y'], [/mmmm/gi, '%B'], [/mmm/gi, '%b'], [/mm/gi, '%m'], [/m/gi, '%-m'],
      [/dddd/gi, '%A'], [/ddd/gi, '%a'], [/dd/gi, '%d'], [/d/gi, '%-d'], [/ss/gi, '%S'], [/s/gi, '%-S'], [/AM\/PM|A\/P/gi, '%p'],
    ];
    for (const [re, to] of map) out = out.replace(re, () => keep(to));
    out = out.replace(/hh?/gi, h => keep(hour(h)));
    if (/[a-z]/i.test(out.replace(/\u0000\d+\u0000/g, ''))) no(`TEXT with "${fmt}"`);
    out = out.replace(/\u0000(\d+)\u0000/g, (_, k: string) => marks[Number(k)]);
    return `strftime(${asTs(v)}, ${qs(out)})`;
  }
  const m = /^(#,##)?0(?:\.(0+))?(%)?$/.exec(f);
  if (!m) no(`TEXT with "${fmt}"`);
  const places = m![2]?.length ?? 0, comma = m![1] ? ',' : '', pct = !!m![3];
  const x = pct ? `(${n(v)} * 100)` : n(v);
  return `(format('{:${comma}.${places}f}', round(CAST(${x} AS DOUBLE), ${places})) || '${pct ? '%' : ''}')`;
}

type Fn = (a: Sql[], raw: Node[]) => Sql;

const arity = (name: string, a: Sql[], lo: number, hi = lo) => { if (a.length < lo || a.length > hi) no(`${name} with ${a.length} argument${a.length === 1 ? '' : 's'}`); };
const one = (name: string, f: (x: string) => string): Fn => a => { arity(name, a, 1); return num(f(n(a[0]))); };
const opt = (a: Sql[], i: number, dflt: string) => (a[i] && !a[i].blank ? n(a[i]) : dflt);

const FNS: Record<string, Fn> = {
  // numbers
  ABS: one('ABS', x => `abs(${x})`),
  SIGN: one('SIGN', x => `sign(${x})`),
  SQRT: one('SQRT', x => `sqrt(${x})`),
  EXP: one('EXP', x => `exp(${x})`),
  LN: one('LN', x => `ln(${x})`),
  LOG10: one('LOG10', x => `log10(${x})`),
  LOG: a => { arity('LOG', a, 1, 2); return num(`(ln(${n(a[0])}) / ln(${opt(a, 1, '10')}))`); },
  PI: a => { arity('PI', a, 0); return num('pi()'); },
  POWER: a => { arity('POWER', a, 2); return num(`pow(${n(a[0])}, ${n(a[1])})`); },
  INT: one('INT', x => `floor(${x})`),
  TRUNC: a => { arity('TRUNC', a, 1, 2); const p = `pow(10, ${opt(a, 1, '0')})`; return num(`(trunc(${n(a[0])} * ${p}) / ${p})`); },
  ROUND: a => { arity('ROUND', a, 1, 2); return num(`round(CAST(${n(a[0])} AS DOUBLE), CAST(${whole({ s: opt(a, 1, '0'), k: 'num' })} AS INTEGER))`); },
  ROUNDUP: a => { arity('ROUNDUP', a, 1, 2); const x = n(a[0]), p = `pow(10, ${opt(a, 1, '0')})`; return num(`(sign(${x}) * ceil(round(abs(${x}) * ${p}, 9)) / ${p})`); },
  ROUNDDOWN: a => { arity('ROUNDDOWN', a, 1, 2); const x = n(a[0]), p = `pow(10, ${opt(a, 1, '0')})`; return num(`(sign(${x}) * floor(round(abs(${x}) * ${p}, 9)) / ${p})`); },
  MROUND: a => { arity('MROUND', a, 2); const m = n(a[1]); return num(`(round(${n(a[0])} / NULLIF(${m}, 0)) * ${m})`); },
  CEILING: a => { arity('CEILING', a, 1, 2); const s = opt(a, 1, '1'); return num(`(ceil(${n(a[0])} / NULLIF(${s}, 0)) * ${s})`); },
  'CEILING.MATH': a => { arity('CEILING.MATH', a, 1, 3); const s = `abs(${opt(a, 1, '1')})`; return num(`(ceil(${n(a[0])} / NULLIF(${s}, 0)) * ${s})`); },
  FLOOR: a => { arity('FLOOR', a, 1, 2); const s = opt(a, 1, '1'); return num(`(floor(${n(a[0])} / NULLIF(${s}, 0)) * ${s})`); },
  'FLOOR.MATH': a => { arity('FLOOR.MATH', a, 1, 3); const s = `abs(${opt(a, 1, '1')})`; return num(`(floor(${n(a[0])} / NULLIF(${s}, 0)) * ${s})`); },
  // Excel's MOD has the sign of the divisor
  MOD: a => { arity('MOD', a, 2); const x = n(a[0]), d = n(a[1]); return num(`(${x} - ${d} * floor(${x} / NULLIF(${d}, 0)))`); },
  QUOTIENT: a => { arity('QUOTIENT', a, 2); return num(`trunc(${n(a[0])} / NULLIF(${n(a[1])}, 0))`); },
  SUM: a => { if (!a.length) no('SUM()'); return num(`coalesce(list_sum([${a.map(x => `CAST(${n(x)} AS DOUBLE)`).join(', ')}]), 0)`); },
  PRODUCT: a => { if (!a.length) no('PRODUCT()'); return num(`list_product([${a.map(x => `CAST(${n(x)} AS DOUBLE)`).join(', ')}])`); },
  AVERAGE: a => { if (!a.length) no('AVERAGE()'); return num(`list_avg([${a.map(x => `CAST(${n(x)} AS DOUBLE)`).join(', ')}])`); },
  MIN: a => { if (!a.length) no('MIN()'); return num(`coalesce(least(${a.map(n).join(', ')}), 0)`); },
  MAX: a => { if (!a.length) no('MAX()'); return num(`coalesce(greatest(${a.map(n).join(', ')}), 0)`); },
  COUNTA: a => num(`(${a.map(x => `CAST((${x.s}) IS NOT NULL AND ${str(x)} <> '' AS INTEGER)`).join(' + ') || '0'})`),
  COUNTBLANK: a => num(`(${a.map(x => `CAST(${str(x)} = '' AS INTEGER)`).join(' + ') || '0'})`),
  RAND: a => { arity('RAND', a, 0); return num('random()'); },
  RANDBETWEEN: a => { arity('RANDBETWEEN', a, 2); return num(`(floor(random() * (${n(a[1])} - ${n(a[0])} + 1)) + ${n(a[0])})`); },
  DEGREES: one('DEGREES', x => `degrees(${x})`),
  RADIANS: one('RADIANS', x => `radians(${x})`),
  SIN: one('SIN', x => `sin(${x})`), COS: one('COS', x => `cos(${x})`), TAN: one('TAN', x => `tan(${x})`),
  ASIN: one('ASIN', x => `asin(${x})`), ACOS: one('ACOS', x => `acos(${x})`), ATAN: one('ATAN', x => `atan(${x})`),
  // Excel's ATAN2 takes x first
  ATAN2: a => { arity('ATAN2', a, 2); return num(`atan2(${n(a[1])}, ${n(a[0])})`); },
  EVEN: one('EVEN', x => `(sign(${x}) * ceil(abs(${x}) / 2) * 2)`),
  ODD: one('ODD', x => `(sign(${x}) * (ceil((abs(${x}) + 1) / 2) * 2 - 1))`),

  // logic
  IF: (a) => {
    arity('IF', a, 1, 3);
    const t = a[1] ?? bool('TRUE'), f = a[2] ?? bool('FALSE');
    const [ts, fs] = branches([t, f]);
    return { s: `CASE WHEN ${cond(a[0])} THEN ${ts} ELSE ${fs} END`, k: joinKind([t, f]) };
  },
  IFS: a => {
    if (a.length < 2 || a.length % 2) no('IFS with an odd number of arguments');
    const vals = a.filter((_, i) => i % 2 === 1), bs = branches(vals);
    return { s: `CASE ${vals.map((_, i) => `WHEN ${cond(a[i * 2])} THEN ${bs[i]}`).join(' ')} END`, k: joinKind(vals) };
  },
  SWITCH: a => {
    if (a.length < 3) no('SWITCH with fewer than 3 arguments');
    const pairs = Math.floor((a.length - 1) / 2), dflt = a.length % 2 === 0 ? a[a.length - 1] : null;
    const vals = [...Array.from({ length: pairs }, (_, i) => a[2 + i * 2]), ...(dflt ? [dflt] : [])], bs = branches(vals);
    const body = Array.from({ length: pairs }, (_, i) => `WHEN ${compare(a[0], '=', a[1 + i * 2])} THEN ${bs[i]}`).join(' ');
    return { s: `CASE ${body}${dflt ? ` ELSE ${bs[bs.length - 1]}` : ''} END`, k: joinKind(vals) };
  },
  AND: a => { if (!a.length) no('AND()'); return bool(`(${a.map(cond).join(' AND ')})`); },
  OR: a => { if (!a.length) no('OR()'); return bool(`(${a.map(cond).join(' OR ')})`); },
  XOR: a => { if (!a.length) no('XOR()'); return bool(`((${a.map(x => `CAST(coalesce(${cond(x)}, FALSE) AS INTEGER)`).join(' + ')}) % 2 = 1)`); },
  NOT: a => { arity('NOT', a, 1); return bool(`(NOT ${cond(a[0])})`); },
  TRUE: a => { arity('TRUE', a, 0); return bool('TRUE'); },
  FALSE: a => { arity('FALSE', a, 0); return bool('FALSE'); },
  NA: a => { arity('NA', a, 0); return { s: 'NULL', k: 'any', blank: true }; },
  // a mistake (dividing by 0, a text that isn't a number) is a blank in DuckDB, so IFERROR gives the fallback for it
  IFERROR: a => { arity('IFERROR', a, 2); const bs = branches(a); return { s: `coalesce(${bs.join(', ')})`, k: joinKind(a) }; },
  IFNA: a => { arity('IFNA', a, 2); const bs = branches(a); return { s: `coalesce(${bs.join(', ')})`, k: joinKind(a) }; },
  CHOOSE: a => {
    if (a.length < 2) no('CHOOSE with one argument');
    const vals = a.slice(1), bs = branches(vals);
    return { s: `CASE ${whole(a[0])} ${vals.map((_, i) => `WHEN ${i + 1} THEN ${bs[i]}`).join(' ')} END`, k: joinKind(vals) };
  },

  // what a value is
  ISBLANK: a => { arity('ISBLANK', a, 1); return bool(`(${a[0].s} IS NULL)`); },
  ISNUMBER: a => {
    arity('ISNUMBER', a, 1);
    const x = a[0];
    if (x.k !== 'any') return bool(x.k === 'num' || x.k === 'date' ? `(${x.s} IS NOT NULL)` : 'FALSE');
    return bool(`(${x.s} IS NOT NULL AND typeof(${x.s}) NOT IN ('VARCHAR', 'BOOLEAN'))`);
  },
  ISTEXT: a => { arity('ISTEXT', a, 1); const x = a[0]; return bool(x.k === 'text' ? `(${x.s} IS NOT NULL)` : x.k === 'any' ? `(${x.s} IS NOT NULL AND typeof(${x.s}) = 'VARCHAR')` : 'FALSE'); },
  ISNONTEXT: a => { arity('ISNONTEXT', a, 1); const x = a[0]; return bool(x.k === 'text' ? `(${x.s} IS NULL)` : x.k === 'any' ? `(${x.s} IS NULL OR typeof(${x.s}) <> 'VARCHAR')` : 'TRUE'); },
  ISLOGICAL: a => { arity('ISLOGICAL', a, 1); const x = a[0]; return bool(x.k === 'bool' ? `(${x.s} IS NOT NULL)` : x.k === 'any' ? `(${x.s} IS NOT NULL AND typeof(${x.s}) = 'BOOLEAN')` : 'FALSE'); },
  ISEVEN: a => { arity('ISEVEN', a, 1); return bool(`(CAST(trunc(${n(a[0])}) AS BIGINT) % 2 = 0)`); },
  ISODD: a => { arity('ISODD', a, 1); return bool(`(CAST(trunc(${n(a[0])}) AS BIGINT) % 2 <> 0)`); },
  N: a => { arity('N', a, 1); const x = a[0]; return num(x.k === 'num' || x.k === 'date' ? `coalesce(${n(x)}, 0)` : x.k === 'bool' ? `coalesce(${n(x)}, 0)` : x.k === 'text' ? '0' : `coalesce(TRY_CAST(CASE WHEN typeof(${x.s}) = 'VARCHAR' THEN NULL ELSE ${x.s} END AS DOUBLE), 0)`); },

  // text
  LEN: a => { arity('LEN', a, 1); return num(`length(${str(a[0])})`); },
  LEFT: a => { arity('LEFT', a, 1, 2); return text(`left(${str(a[0])}, ${a[1] ? whole(a[1]) : '1'})`, true); },
  RIGHT: a => { arity('RIGHT', a, 1, 2); return text(`right(${str(a[0])}, ${a[1] ? whole(a[1]) : '1'})`, true); },
  MID: a => { arity('MID', a, 3); return text(`substr(${str(a[0])}, ${whole(a[1])}, ${whole(a[2])})`); },
  UPPER: a => { arity('UPPER', a, 1); return text(`upper(${str(a[0])})`, true); },
  LOWER: a => { arity('LOWER', a, 1); return text(`lower(${str(a[0])})`, true); },
  PROPER: a => { arity('PROPER', a, 1); return text(properSql(str(a[0]))); },
  // Excel's TRIM also turns runs of spaces inside the text into one
  TRIM: a => { arity('TRIM', a, 1); return text(`trim(regexp_replace(${str(a[0])}, ' +', ' ', 'g'))`, true); },
  CLEAN: a => { arity('CLEAN', a, 1); return text(`regexp_replace(${str(a[0])}, '[\\x00-\\x1f]', '', 'g')`); },
  CONCAT: a => text(`(${a.map(str).join(' || ') || "''"})`, true),
  CONCATENATE: a => text(`(${a.map(str).join(' || ') || "''"})`, true),
  TEXTJOIN: (a, raw) => {
    if (a.length < 3) no('TEXTJOIN with fewer than 3 arguments');
    const skip = raw[1]?.k === 'bool' ? raw[1].v : null;
    if (skip === null) no('TEXTJOIN whose second argument is not TRUE or FALSE');
    const parts = a.slice(2).map(x => (skip ? `NULLIF(${str(x)}, '')` : str(x)));
    return text(`coalesce(concat_ws(${str(a[0])}, ${parts.join(', ')}), '')`);
  },
  REPT: a => { arity('REPT', a, 2); return text(`repeat(${str(a[0])}, greatest(${whole(a[1])}, 0))`); },
  SUBSTITUTE: a => { arity('SUBSTITUTE', a, 3); return text(`replace(${str(a[0])}, ${str(a[1])}, ${str(a[2])})`); },
  REPLACE: a => { arity('REPLACE', a, 4); const t = str(a[0]); return text(`(left(${t}, ${whole(a[1])} - 1) || ${str(a[3])} || substr(${t}, ${whole(a[1])} + ${whole(a[2])}))`); },
  // FIND and SEARCH give the position (from 1), or a mistake (blank here) when it isn't there
  FIND: a => { arity('FIND', a, 2, 3); return num(findSql(str(a[1]), str(a[0]), a[2] ? whole(a[2]) : '1')); },
  SEARCH: a => { arity('SEARCH', a, 2, 3); return num(findSql(`lower(${str(a[1])})`, `lower(${str(a[0])})`, a[2] ? whole(a[2]) : '1')); },
  EXACT: a => { arity('EXACT', a, 2); return bool(`(${str(a[0])} = ${str(a[1])})`); },
  TEXTBEFORE: a => { arity('TEXTBEFORE', a, 2); const t = str(a[0]), d = str(a[1]); return text(`CASE WHEN strpos(${t}, ${d}) > 0 THEN left(${t}, strpos(${t}, ${d}) - 1) END`); },
  TEXTAFTER: a => { arity('TEXTAFTER', a, 2); const t = str(a[0]), d = str(a[1]); return text(`CASE WHEN strpos(${t}, ${d}) > 0 THEN substr(${t}, strpos(${t}, ${d}) + length(${d})) END`); },
  CHAR: a => { arity('CHAR', a, 1); return text(`chr(${whole(a[0])})`); },
  UNICHAR: a => { arity('UNICHAR', a, 1); return text(`chr(${whole(a[0])})`); },
  CODE: a => { arity('CODE', a, 1); return num(`unicode(${str(a[0])})`); },
  UNICODE: a => { arity('UNICODE', a, 1); return num(`unicode(${str(a[0])})`); },
  VALUE: a => { arity('VALUE', a, 1); return num(`TRY_CAST(replace(trim(${str(a[0])}), ',', '') AS DOUBLE)`); },
  NUMBERVALUE: a => { arity('NUMBERVALUE', a, 1); return num(`TRY_CAST(replace(trim(${str(a[0])}), ',', '') AS DOUBLE)`); },
  T: a => { arity('T', a, 1); const x = a[0]; return text(x.k === 'text' ? str(x) : x.k === 'any' ? `CASE WHEN typeof(${x.s}) = 'VARCHAR' THEN coalesce(CAST(${x.s} AS VARCHAR), '') ELSE '' END` : "''"); },
  TEXT: (a, raw) => {
    arity('TEXT', a, 1, 2);
    if (a.length === 1) return text(str(a[0]));
    if (raw[1]?.k !== 'str') no('TEXT with a format that is not written in the formula');
    return text(textFormat(a[0], (raw[1] as { v: string }).v));
  },
  REGEXMATCH: a => { arity('REGEXMATCH', a, 2); return bool(`regexp_matches(${str(a[0])}, ${str(a[1])})`); },
  REGEXTEST: a => { arity('REGEXTEST', a, 2); return bool(`regexp_matches(${str(a[0])}, ${str(a[1])})`); },
  REGEXEXTRACT: a => { arity('REGEXEXTRACT', a, 2); return text(`NULLIF(regexp_extract(${str(a[0])}, ${str(a[1])}), '')`); },
  REGEXREPLACE: a => { arity('REGEXREPLACE', a, 3); return text(`regexp_replace(${str(a[0])}, ${str(a[1])}, ${str(a[2])}, 'g')`); },

  // dates
  TODAY: a => { arity('TODAY', a, 0); return date('current_date'); },
  NOW: a => { arity('NOW', a, 0); return { s: 'CAST(current_timestamp AS TIMESTAMP)', k: 'date' }; },
  YEAR: a => { arity('YEAR', a, 1); return num(`year(${asDate(a[0])})`); },
  MONTH: a => { arity('MONTH', a, 1); return num(`month(${asDate(a[0])})`); },
  DAY: a => { arity('DAY', a, 1); return num(`day(${asDate(a[0])})`); },
  HOUR: a => { arity('HOUR', a, 1); return num(`hour(${asTs(a[0])})`); },
  MINUTE: a => { arity('MINUTE', a, 1); return num(`minute(${asTs(a[0])})`); },
  SECOND: a => { arity('SECOND', a, 1); return num(`second(${asTs(a[0])})`); },
  // Excel's WEEKDAY: 1 = Sunday unless told otherwise (2: Monday = 1, 3: Monday = 0)
  WEEKDAY: (a, raw) => {
    arity('WEEKDAY', a, 1, 2);
    const t = !a[1] ? 1 : raw[1]?.k === 'num' ? raw[1].v : no('WEEKDAY with a type that is not a number');
    const d = asDate(a[0]);
    if (t === 1 || t === 17) return num(`(dayofweek(${d}) + 1)`);
    if (t === 2 || t === 11) return num(`isodow(${d})`);
    if (t === 3) return num(`(isodow(${d}) - 1)`);
    return no(`WEEKDAY type ${t}`);
  },
  WEEKNUM: (a, raw) => {
    arity('WEEKNUM', a, 1, 2);
    const t = !a[1] ? 1 : raw[1]?.k === 'num' ? raw[1].v : no('WEEKNUM with a type that is not a number');
    const d = asDate(a[0]);
    if (t === 21) return num(`week(${d})`);
    // the week holding 1 January is week 1; weeks start on Sunday (1) or Monday (2)
    const jan1 = `make_date(year(${d}), 1, 1)`;
    if (t === 1) return num(`CAST(floor((dayofyear(${d}) + dayofweek(${jan1}) - 1) / 7) + 1 AS INTEGER)`);
    if (t === 2) return num(`CAST(floor((dayofyear(${d}) + isodow(${jan1}) - 2) / 7) + 1 AS INTEGER)`);
    return no(`WEEKNUM type ${t}`);
  },
  ISOWEEKNUM: a => { arity('ISOWEEKNUM', a, 1); return num(`week(${asDate(a[0])})`); },
  // months and days past the end roll on, as in Excel: DATE(2024, 13, 1) is 1 January 2025
  DATE: a => { arity('DATE', a, 3); return date(`CAST(make_date(CAST(${whole(a[0])} AS BIGINT), 1, 1) + to_months(CAST(${whole(a[1])} - 1 AS INTEGER)) + to_days(CAST(${whole(a[2])} - 1 AS INTEGER)) AS DATE)`); },
  DATEVALUE: a => { arity('DATEVALUE', a, 1); return date(`TRY_CAST(${str(a[0])} AS DATE)`); },
  EDATE: a => { arity('EDATE', a, 2); return date(`CAST(${asDate(a[0])} + to_months(CAST(${whole(a[1])} AS INTEGER)) AS DATE)`); },
  EOMONTH: a => { arity('EOMONTH', a, 2); return date(`last_day(CAST(${asDate(a[0])} + to_months(CAST(${whole(a[1])} AS INTEGER)) AS DATE))`); },
  DAYS: a => { arity('DAYS', a, 2); return num(`datediff('day', ${asDate(a[1])}, ${asDate(a[0])})`); },
  DATEDIF: (a, raw) => {
    arity('DATEDIF', a, 3);
    const unit = raw[2]?.k === 'str' ? raw[2].v.toUpperCase() : no('DATEDIF with a unit that is not written in the formula');
    const s = asDate(a[0]), e = asDate(a[1]);
    // whole months between the dates, counted as Excel does (not month boundaries)
    const months = `((year(${e}) - year(${s})) * 12 + month(${e}) - month(${s}) - CASE WHEN day(${e}) < day(${s}) THEN 1 ELSE 0 END)`;
    const guard = (x: string) => `CASE WHEN ${e} >= ${s} THEN ${x} END`;
    if (unit === 'D') return num(guard(`datediff('day', ${s}, ${e})`));
    if (unit === 'M') return num(guard(months));
    if (unit === 'Y') return num(guard(`CAST(floor(${months} / 12) AS INTEGER)`));
    if (unit === 'YM') return num(guard(`(${months} % 12)`));
    return no(`DATEDIF with "${unit}"`);
  },
};

function findSql(within: string, what: string, start: string): string {
  const rest = `substr(${within}, ${start})`;
  return `CASE WHEN ${start} >= 1 AND strpos(${rest}, ${what}) > 0 THEN strpos(${rest}, ${what}) + ${start} - 1 END`;
}

const CMP: Record<string, string> = { '=': '=', '<>': '<>', '<': '<', '>': '>', '<=': '<=', '>=': '>=' };
/** A comparison as Excel makes it: text without case, and a blank equal to "" (and to 0). */
function compare(l: Sql, op: string, r: Sql): string {
  const o = CMP[op];
  const emptyText = (x: Sql) => x.k === 'text' && x.s === "''";
  if (emptyText(r) || emptyText(l)) {
    const x = emptyText(r) ? l : r;
    if (o === '=') return `(${str(x)} = '')`;
    if (o === '<>') return `(${str(x)} <> '')`;
  }
  if (l.k === 'text' || r.k === 'text') {
    // a number is never equal to a text in Excel; comparing them as text gives the same answer for = and <>
    return `(lower(${str(l)}) ${o} lower(${str(r)}))`;
  }
  if (l.k === 'bool' && r.k === 'bool') return `(${l.s} ${o} ${r.s})`;
  return `(${n(l)} ${o} ${n(r)})`;
}

function lit(v: number): string {
  if (!Number.isFinite(v)) return 'NULL';
  return Number.isInteger(v) && Math.abs(v) < 2 ** 31 ? String(v) : `CAST(${String(v)} AS DOUBLE)`;
}

function toSql(node: Node, cols: string[], refs: Set<string>, table?: string): Sql {
  switch (node.k) {
    case 'num': return num(lit(node.v));
    case 'str': return text(qs(node.v));
    case 'bool': return bool(node.v ? 'TRUE' : 'FALSE');
    case 'err': return { s: 'NULL', k: 'any', blank: true };
    case 'empty': return { s: 'NULL', k: 'any', blank: true };
    case 'struct': {
      const st = node.st;
      if (!st.cols || st.cols[1] || st.spec !== 'data') return no('a reference to more than one column');
      // [Units] and [@Units] are this row's Units; Sales[Units] is the whole column, which SQL here can't read
      if (st.table && !st.thisRow) return no(`${st.table}[${st.cols[0]}], which reads the whole column`);
      if (st.table && table && st.table.toLowerCase() !== table.toLowerCase()) return no(`a column of ${st.table}`);
      const name = st.cols[0].trim();
      const col = cols.find(c => c.toLowerCase() === name.toLowerCase());
      if (!col) return no(`There is no column called ${name}.`);
      refs.add(col);
      return { s: qi(col), k: 'any', col };
    }
    case 'name': {
      const u = node.v.toUpperCase();
      if (u === 'TRUE' || u === 'FALSE') return bool(u);
      return no(`${node.v} isn't a column. Put column names in square brackets, as in [Units].`);
    }
    case 'ref': return no('a cell reference (use the row\'s own columns, as in [@Units])');
    case 'arr': return no('an array');
    case 'pct': { const e = toSql(node.e, cols, refs, table); return num(`(${n(e)} / 100.0)`); }
    case 'un': {
      const e = toSql(node.e, cols, refs, table);
      if (node.op === '-') return num(`(-${e.col && e.k === 'any' ? `coalesce(${e.s}, 0)` : n(e)})`);
      if (node.op === '+') return e;
      return no(`the ${node.op} sign`);
    }
    case 'bin': {
      const l0 = toSql(node.l, cols, refs, table), r0 = toSql(node.r, cols, refs, table);
      // an empty cell multiplied or divided counts as 0, as in Excel (=[Units]*[Rate]). For + and -
      // a plain column could be a date, which SQL can't mix with 0, so those keep SQL's blank
      const arith = /^[*/^]$/.test(node.op);
      const z = (x: Sql): Sql => (arith && x.col && x.k === 'any' ? { ...x, s: `coalesce(${x.s}, 0)` } : x);
      const l = z(l0), r = z(r0);
      switch (node.op) {
        case '+': case '-': {
          // a date plus or minus days stays a date; two dates take away to days
          const isDate = (x: Sql) => x.k === 'date';
          if (node.op === '-' && isDate(l) && isDate(r)) return num(`datediff('day', ${r.s}, ${l.s})`);
          if (isDate(l) && !isDate(r)) return date(`CAST(${l.s} ${node.op} CAST(${whole(r)} AS INTEGER) AS DATE)`);
          if (node.op === '+' && isDate(r) && !isDate(l)) return date(`CAST(${r.s} + CAST(${whole(l)} AS INTEGER) AS DATE)`);
          return { s: `(${n(l)} ${node.op} ${n(r)})`, k: l.k === 'any' || r.k === 'any' ? 'any' : 'num' };
        }
        case '*': return num(`(${n(l)} * ${n(r)})`);
        // dividing by 0 is a mistake in Excel: a blank here, which IFERROR catches
        case '/': return num(`(CAST(${n(l)} AS DOUBLE) / NULLIF(${n(r)}, 0))`);
        case '^': return num(`pow(${n(l)}, ${n(r)})`);
        case '&': return text(`(${str(l)} || ${str(r)})`, true);
        case '=': case '<>': case '<': case '>': case '<=': case '>=': return bool(compare(l, node.op, r));
        default: return no(`the ${node.op} sign`);
      }
    }
    case 'call': {
      const name = node.name.toUpperCase().replace(/^_XLFN\./, '');
      const fn = FNS[name];
      if (!fn) return no(`${name} isn't worked out on every row of a big table yet`);
      const args = node.args.map(a => toSql(a, cols, refs, table));
      return fn(args, node.args);
    }
  }
}

/** The Excel functions a big table's row formulas work out in DuckDB, for help text and tests. */
export const BIG_ROW_FUNCTIONS = Object.keys(FNS).sort();

/**
 * An Excel-style formula over a row's columns ("=[Units]*[Price]", "=IF([Region]=\"North\",1,0)",
 * "=YEAR([Date])") as a DuckDB expression, with the columns it reads.
 */
export function rowFormulaToSql(formula: string, columns: string[], table?: string): { sql: string; refs: string[] } | { error: string } {
  const src = formula.trim().replace(/^=/, '');
  if (!src) return { error: 'Type a formula, such as =[Units]*[Price].' };
  let node: Node;
  try { node = parse(src); } catch (e) { return { error: `That formula can't be read: ${(e as Error).message}` }; }
  const refs = new Set<string>();
  try {
    const out = toSql(node, columns, refs, table);
    return { sql: out.s, refs: [...refs] };
  } catch (e) {
    if (e instanceof Unsupported) return { error: /[.!?]$/.test(e.message) ? e.message : `${e.message[0].toUpperCase()}${e.message.slice(1)} can't be worked out for every row in DuckDB.` };
    throw e;
  }
}
