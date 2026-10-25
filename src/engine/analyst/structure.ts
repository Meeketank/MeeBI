// Questions about how the data hangs together, answered from the rows themselves:
// "is a customer ordering in two different segments", "does each order have one
// ship mode", "is Order ID unique", "can the same city sit in different countries",
// "which columns have blanks", "is the ship date ever before the order date",
// "any leading spaces", "what is the range of discount", "how did sales grow from
// 2024 to 2025". These are the checks an analyst runs before trusting a model.
// Columns are found by what they mean, so this works on any table.

import type { Model } from '../model';
import { framesOf, fmtNum, fmtPct, list, quantile, yearOf, type Col, type Frame } from './frame';
import { tokensOf, pickFrame, spoken, nounOf, rowsWord, rowWord, base, cap, withUnit, isDim, isNumber, nameFor, keyFor, aggregate, show, pluralize, type Mention, type Measure } from './facts';
import type { Analysis, Cell } from './types';
import { blankMeanings, blankSays, type BlankMeaning } from './blanks';

const YES_NO = /^\s*(is|are|was|were|does|do|did|can|could|has|have|had|will|would|should|any)\b|\b(is|are) there\b/;
const ASK_LIST = /\b(which|what|list|show|name|tell)\b/;
/** Words saying something comes in more than one kind. */
const MANY = /\b(more than (one|1|a single)|multiple|several|various|many different|two or more|2 or more|(two|2|three|3|four|4) (different|separate|distinct|or more)|different|differing|separate|distinct)\b/;
/** Words saying something should come in one kind only. */
const ONE = /\b(only one|just one|a single|single|exactly one|one and only one|one and the same|unique|consistent|same|one)\b/;
const KEY_SIDE = /^(each|every|same|per|any|a|given|one|single)$/;

const pct = (k: number, n: number) => fmtPct(n ? k / n : NaN);
const n0 = (x: number) => fmtNum(x, 0);
const asDate = (c: Col) => c.p.type === 'date' || c.p.role === 'date';
/** A value as people read it: dates as dd-mm-yyyy. */
const label = (c: Col, v: string) => (asDate(c) && isFinite(+v) ? withUnit(c, +v) : v);

/** Answers a question about the shape, keys or quality of the data; null when the question is about something else. */
export function answerStructure(question: string, model: Model): Analysis | null {
  const frames = framesOf(model);
  if (!frames.length) return null;
  const tokens = tokensOf(question);
  if (tokens.length < 2) return null;
  const best = pickFrame(frames, tokens);
  if (!best) return null;
  const f = best.f, ms = best.ms;
  const q = ' ' + tokens.join(' ') + ' ';
  try {
    const r = hygiene(f, q, question, ms.cols)
      ?? years(f, q, question, ms.cols)
      ?? dependency(f, q, question, ms.cols, tokens)
      ?? keys(f, q, question, ms.cols)
      ?? blanks(f, q, question, ms.cols)
      ?? blankStatus(f, q, question)
      ?? dates(f, q, question, ms.cols, tokens)
      ?? ranges(f, q, question, ms.cols);
    if (r) r.intent = 'check';
    return r;
  } catch (e) { if (DEBUG) console.error(e); return null; }
}
const DEBUG = typeof process !== 'undefined' && !!process.env?.MEEBI_DEBUG;

// ── one value per key: "does each customer have one segment" ─────────────

interface Dep { keys: number; rows: number; multi: { key: string; ys: [string, number][]; n: number }[]; multiRows: number }

function depOf(f: Frame, x: Col, y: Col): Dep {
  const tx = f.txt(x), ty = f.txt(y);
  const m = new Map<string, Map<string, number>>();
  let rows = 0;
  for (let i = 0; i < f.n; i++) {
    const a = tx[i], b = ty[i];
    if (!a || !b) continue;
    rows++;
    let ys = m.get(a); if (!ys) m.set(a, ys = new Map());
    ys.set(b, (ys.get(b) ?? 0) + 1);
  }
  const multi: Dep['multi'] = [];
  let multiRows = 0;
  for (const [key, ys] of m) {
    if (ys.size < 2) continue;
    const list0 = [...ys].sort((p, r) => r[1] - p[1]);
    const n = list0.reduce((t, e) => t + e[1], 0);
    multi.push({ key, ys: list0, n });
    multiRows += n;
  }
  multi.sort((p, r) => r.ys.length - p.ys.length || r.n - p.n);
  return { keys: m.size, rows, multi, multiRows };
}

/** "AB-10015 (Aaron Bergman)" when the key has a name column of its own. */
function keyLabel(f: Frame, x: Col, key: string, nameCol: Col | undefined): string {
  if (!nameCol) return label(x, key);
  const tx = f.txt(x), tn = f.txt(nameCol);
  for (let i = 0; i < f.n; i++) if (tx[i] === key) return tn[i] ? `${key} (${tn[i]})` : key;
  return key;
}

function dependency(f: Frame, q: string, question: string, cols: Mention[], tokens: string[]): Analysis | null {
  const many = MANY.exec(q), one = ONE.exec(q);
  const hierarchy = /\bhierarch|\brolls? up\b|\bparents?\b|\bnest(ed|s)?\b|\bdrill path\b/.test(q);
  if (!many && !one && !hierarchy) return null;
  const usable = cols.filter(m => isDim(m.col) || asDate(m.col) || (m.col.p.role === 'category' && !m.col.virtual));
  if (usable.length < 2) return null;
  // "how many different customers are in each segment" counts; it doesn't test anything
  const strong = /\b(more than (one|1|a single)|multiple|several|two or more|2 or more|(two|2|three|3) (different|separate|distinct)|only one|just one|a single|single|exactly one|one and the same|same|consistent|unique (per|for|to|within)|determined by|belongs? to (more|multiple|several|different))\b/.test(q);
  const firstMention = usable[0];
  if (!strong && !hierarchy && many && tokens.indexOf(many[0].split(' ')[0]) < firstMention.start) return null;
  if (/\b(most|least|fewest|highest|lowest|top|bottom|biggest|largest|smallest)\b/.test(q) && !strong) return null;

  if (hierarchy && usable.length >= 2 && !strong) return hierarchyCheck(f, question, usable.map(m => m.col));

  // the key is named after "each", "every", "same"; the thing it should have one of comes after "different", "more than one", "single"
  const before = (m: Mention, k = 4) => tokens.slice(Math.max(0, m.start - k), m.start).join(' ');
  const attrSide = (m: Mention) => MANY.test(before(m)) || /\b(only one|just one|a single|single|exactly one|one|unique)\s*$/.test(before(m, 3));
  const keySide = (m: Mention) => KEY_SIDE.test(tokens[m.start - 1] ?? '') && !attrSide(m);
  let key = usable.find(keySide) ?? usable.find(m => !attrSide(m));
  if (!key) key = usable.slice().sort((a, b) => b.col.p.distinct - a.col.p.distinct)[0];
  let attrs = usable.filter(m => m !== key && m.col !== key!.col);
  if (!attrs.length) return null;
  // "customer" means the customer's ID (names can be shared); "customer name" means the name
  let x = key.col;
  if (key.end - key.start === 1) x = keyFor(f, x);
  // a key with far fewer values than its partner reads the other way round ("is segment in more than one customer" is unusual)
  if (!usable.some(keySide) && !attrs.some(attrSide) && attrs.length === 1 && attrs[0].col.p.distinct > x.p.distinct * 3) { const t = x; x = attrs[0].col; attrs = [{ ...attrs[0], col: t }]; }
  const ys = [...new Set(attrs.map(m => m.col))].filter(c => c !== x);
  if (!ys.length) return null;
  const xNoun = nounOf(f, x), xMany = pluralize(xNoun);
  const nameCol = x.p.role === 'id' ? nameFor(f, x) : undefined;
  const claimMany = !!many && (!one || many.index <= one.index || /\bsame\b/.test(one[0]));
  const yn = YES_NO.test(q) && !/\bhow many\b/.test(q);
  const a = base(f, ys.length === 1 ? `${cap(xMany)} with more than one ${spoken(ys[0])}` : `One value per ${xNoun}?`, question);
  f.note('checked', x.name);

  if (ys.length === 1) {
    const y = ys[0];
    f.note('against', y.name);
    const d = depOf(f, x, y);
    const k = d.multi.length;
    const yWord = spoken(y), yMany = pluralize(yWord);
    const ex = (e: Dep['multi'][number]) => `${keyLabel(f, x, e.key, nameCol)} has ${list(e.ys.slice(0, 4).map(([v, c]) => `${label(y, v)} (${n0(c)} ${c === 1 ? 'row' : 'rows'})`))}${e.ys.length > 4 ? ` and ${e.ys.length - 4} more` : ''}`;
    if (!k) {
      a.headline = `${yn ? (claimMany ? 'No. ' : 'Yes. ') : ''}Every ${xNoun} has exactly one ${yWord}: none of the ${n0(d.keys)} ${x.name} values appears with a second ${y.name}.`;
      a.findings.push(`So ${y.name} can live on a ${xNoun} table keyed by ${x.name}.`);
      // how the keys split across the values, when there are only a few
      const per = new Map<string, number>();
      const tx = f.txt(x), ty = f.txt(y), seenKey = new Set<string>();
      for (let i = 0; i < f.n; i++) if (tx[i] && ty[i] && !seenKey.has(tx[i])) { seenKey.add(tx[i]); per.set(ty[i], (per.get(ty[i]) ?? 0) + 1); }
      if (per.size >= 2 && per.size <= 12) a.findings.push(`${cap(xMany)} by ${yWord}: ${list([...per].sort((p0, r0) => r0[1] - p0[1]).map(([v, c]) => `${label(y, v)} ${n0(c)} (${pct(c, d.keys)})`))}.`);
    } else {
      const listed = ASK_LIST.test(q) && !/\bhow many\b/.test(q) && k <= 15;
      a.headline = `${yn ? (claimMany ? 'Yes. ' : 'No. ') : ''}${n0(k)} of ${n0(d.keys)} ${xMany} (${pct(k, d.keys)}) appear with more than one ${yWord}${listed ? `: ${list(d.multi.map(e => `${keyLabel(f, x, e.key, nameCol)} (${e.ys.map(([v]) => label(y, v)).join(', ')})`))}` : `, on ${n0(d.multiRows)} of ${n0(d.rows)} ${rowsWord(f)}`}.`;
      if (!listed) a.findings.push(`For example, ${list(d.multi.slice(0, 2).map(ex))}.`);
      const most = d.multi[0].ys.length;
      a.findings.push(`The most for one ${xNoun} is ${n0(most)} different ${most === 1 ? yWord : yMany}.`);
      if (x.p.role === 'id' || x.p.distinct > 50) a.findings.push(`So ${y.name} is not a fixed property of a ${xNoun}: it belongs on each row, or the ${xNoun} key has to include ${y.name} as well. A ${xNoun} table keyed by ${x.name} alone would pick one ${yWord} and misstate the rest.`);
      a.tables.push({
        title: `${cap(xMany)} with more than one ${yWord}`,
        headers: [x.name, ...(nameCol ? [nameCol.name] : []), `Number of ${yMany}`, cap(yMany), cap(rowsWord(f))],
        rows: d.multi.slice(0, 500).map(e => [e.key, ...(nameCol ? [keyLabel(f, x, e.key, nameCol).replace(/^.*?\((.*)\)$/, '$1')] : []), e.ys.length, e.ys.map(([v, c]) => `${label(y, v)} (${c})`).join(', '), e.n]),
        formats: [undefined, ...(nameCol ? [undefined] : []), '#,##0', undefined, '#,##0'],
      });
    }
    // "customer" was read as Customer ID; by Customer Name the answer can differ, because names are shared
    const typed = key.col;
    if (typed !== x && typed !== y) {
      const alt = depOf(f, typed, y), share = depOf(f, typed, x);
      if ((alt.multi.length > 0) !== (k > 0) || Math.abs(alt.multi.length / Math.max(1, alt.keys) - k / Math.max(1, d.keys)) > 0.05) {
        a.findings.push(`Counted by ${typed.name} instead, ${n0(alt.multi.length)} of ${n0(alt.keys)} (${pct(alt.multi.length, alt.keys)}) appear with more than one ${yWord}${share.multi.length ? `, because ${n0(share.multi.length)} ${typed.name} values are used by more than one ${x.name} (for example ${share.multi[0].key}, on ${n0(share.multi[0].ys.length)} different ${x.name}s)` : ''}. ${x.name} is the reliable way to tell ${xMany} apart.` );
      }
    }
    // the reverse, when it says something: one name shared by several IDs
    if ((x.p.role === 'id' && y.p.type === 'text' && y.p.role !== 'category') || (y.p.role === 'id' && x.p.type === 'text')) {
      const r = depOf(f, y, x);
      if (r.multi.length) a.findings.push(`The other way round, ${n0(r.multi.length)} ${y.name} values (${pct(r.multi.length, r.keys)}) are used by more than one ${x.name} (for example ${r.multi[0].key}), so ${y.name} alone doesn't identify a ${xNoun}.`);
    }
    a.used = f.usedColumns();
    return a;
  }

  // several things at once: "does each order carry a single order date, ship mode and market"
  const res = ys.map(y => ({ y, d: depOf(f, x, y) }));
  const clean = res.filter(r => !r.d.multi.length), dirty = res.filter(r => r.d.multi.length);
  const lead = yn ? (dirty.length ? (claimMany ? 'Yes. ' : 'No. ') : (claimMany ? 'No. ' : 'Yes. ')) : '';
  a.headline = `${lead}${clean.length ? `Each ${xNoun} has one ${list(clean.map(r => r.y.name))}` : ''}${clean.length && dirty.length ? ', but ' : ''}${dirty.length ? `${list(dirty.map(r => `${n0(r.d.multi.length)} ${r.d.multi.length === 1 ? xNoun : xMany} carry more than one ${r.y.name}`))}` : ''}.`;
  for (const r of dirty) {
    const e = r.d.multi[0];
    a.findings.push(`${r.y.name}: ${n0(r.d.multi.length)} of ${n0(r.d.keys)} (${pct(r.d.multi.length, r.d.keys)}), for example ${keyLabel(f, x, e.key, nameCol)} with ${list(e.ys.slice(0, 3).map(([v]) => label(r.y, v)))}.`);
  }
  a.tables.push({ title: `${x.name}: one value each?`, headers: ['Column', `${cap(xMany)} with more than one value`, `Share of ${xMany}`, 'Rows involved'], rows: res.map(r => [r.y.name, r.d.multi.length, r.d.keys ? r.d.multi.length / r.d.keys : null, r.d.multiRows]), formats: [undefined, '#,##0', '0.0%', '#,##0'] });
  for (const r of res) f.note('against', r.y.name);
  a.used = f.usedColumns();
  return a;
}

/** "Test Market, Region, Country, State, City": can a label sit under more than one parent? */
function hierarchyCheck(f: Frame, question: string, cols0: Col[]): Analysis {
  // broad to narrow by how many values each has
  const cols = [...new Set(cols0)].sort((a, b) => a.p.distinct - b.p.distinct);
  const a = base(f, `${cols.map(c => c.name).join(' > ')}`, question);
  const rows: Cell[][] = [];
  const bad: string[] = [];
  for (let i = 1; i < cols.length; i++) {
    const child = cols[i], parent = cols[i - 1];
    const d = depOf(f, child, parent);
    const k = d.multi.length;
    rows.push([`${child.name} under ${parent.name}`, d.keys, k, d.keys ? k / d.keys : null, d.multi.slice(0, 3).map(e => `${e.key} (${e.ys.map(([v]) => v).join(', ')})`).join('; ')]);
    if (k) bad.push(`${n0(k)} ${child.name} ${k === 1 ? 'value sits' : 'values sit'} under more than one ${parent.name} (for example ${d.multi[0].key} in ${list(d.multi[0].ys.slice(0, 3).map(([v]) => v))})`);
    f.note('level', child.name);
  }
  f.note('level', cols[0].name);
  a.headline = bad.length
    ? `The levels don't nest cleanly: ${list(bad)}. Join on the full path (for example ${cols.slice(0, 3).map(c => c.name).join(' + ')}), not on a single label.`
    : `The levels nest cleanly: every ${cols.slice(1).map(c => c.name).join(', every ')} sits under exactly one parent.`;
  a.tables.push({ title: 'Each level under its parent', headers: ['Level', 'Values', 'Under more than one parent', 'Share', 'Examples'], rows, formats: [undefined, '#,##0', '#,##0', '0.0%', undefined] });
  a.used = f.usedColumns();
  return a;
}

// ── keys and duplicates: "is Order ID unique", "is Row ID a valid key" ──────

function keys(f: Frame, q: string, question: string, cols: Mention[]): Analysis | null {
  const dupRows = /\bduplicat\w*\s+(rows?|records?|lines?|entries|data)\b|\b(rows?|records?|lines?|entries)\s+(that\s+are\s+)?duplicat\w*|\bany\s+duplicates?\b|\bduplicates?\s*\??\s*$/.test(q);
  const keyQ = /\b(unique|uniquely|(reliable|good|proper|safe|valid|right|better|best|real|trustworthy)\s+(primary\s+)?(key|identifier)|use\s+(as\s+)?(a|the)\s+(key|identifier)|duplicat\w*|repeat(s|ed|ing)?|valid\s+(primary\s+)?key|primary\s+key|(a|the)\s+key\b|\bkey\s+(column|field)|identif(y|ies)\s+(each|a|every|one)\s+(row|record|line)|one\s+row\s+(per|for\s+each)|distinct\s+for\s+(each|every))\b/.test(q);
  if (!keyQ && !dupRows) return null;
  if (/\bhow many\s+(unique|distinct|different)\b/.test(q)) return null;
  const dims = cols.filter(m => isDim(m.col) || asDate(m.col));
  if (!dims.length || (dupRows && !/\b(id|key|code|number)\b/.test(q))) return duplicateRows(f, question);
  const x = dims.length === 1 || dims[0].end - dims[0].start > 1 ? dims[0].col : keyFor(f, dims[0].col);
  const t = f.txt(x);
  const counts = new Map<string, number>();
  let blank = 0;
  for (let i = 0; i < f.n; i++) { const v = t[i]; if (!v) { blank++; continue; } counts.set(v, (counts.get(v) ?? 0) + 1); }
  let repeat = 0, repeatRows = 0, most = 0, mostKey = '';
  for (const [k, c] of counts) if (c > 1) { repeat++; repeatRows += c; if (c > most) { most = c; mostKey = k; } }
  const a = base(f, `Is ${x.name} a key?`, question);
  f.note('checked', x.name);
  if (!repeat && !blank) {
    a.headline = `Yes. ${x.name} is a valid key for the rows: each of the ${n0(f.n)} ${rowsWord(f)} has its own ${x.name}, and none is blank.`;
  } else {
    const what = repeat ? `${n0(counts.size)} different values over ${n0(f.n)} ${rowsWord(f)}; ${n0(repeat)} of them repeat (on ${n0(repeatRows)} ${rowsWord(f)}, up to ${n0(most)} times, for example ${label(x, mostKey)})` : `every filled value is different`;
    a.headline = `No. ${x.name} is not unique to a row: ${what}${blank ? `, and ${n0(blank)} ${rowsWord(f)} have it blank` : ''}.`;
    if (repeat && !blank) a.findings.push(`It identifies ${pluralize(nounOf(f, x))}, not rows: it can key a ${nounOf(f, x)} table with one row per ${x.name}, and the row-level data needs its own key.`);
  }
  // the columns that describe the same thing (Product ID and Product Name): one each?
  const own = spoken(x).split(' ').filter(w => !/^(id|code|no|number|key|name)$/.test(w));
  const related = f.sheetCols.filter(c => c !== x && c.p.type === 'text' && c.p.role !== 'empty' && own.some(w => spoken(c).split(' ').includes(w)));
  for (const c of related.slice(0, 3)) {
    const d = depOf(f, x, c), r = depOf(f, c, x);
    if (d.multi.length) {
      const e = d.multi[0];
      a.findings.push(`${n0(d.multi.length)} ${x.name} values (${pct(d.multi.length, d.keys)}) carry more than one ${c.name}, for example ${e.key}: ${list(e.ys.slice(0, 3).map(([v]) => `"${v}"`))}. So ${x.name} alone is not a safe key for ${pluralize(nounOf(f, x))}; build a key from ${x.name} and ${c.name} together, or a new surrogate key.`);
    } else a.findings.push(`Each ${x.name} has exactly one ${c.name}.`);
    if (r.multi.length) a.findings.push(`The other way round, ${n0(r.multi.length)} ${c.name} values are shared by more than one ${x.name} (for example ${r.multi[0].key}).`);
    f.note('compared with', c.name);
  }
  a.tables.push({ title: `${x.name} at a glance`, headers: ['Check', 'Result'], rows: [['Rows', f.n], ['Different values', counts.size], ['Values on more than one row', repeat], ['Rows sharing a value', repeatRows], ['Most rows for one value', most], ['Blank', blank]], formats: [undefined, '#,##0'] });
  a.used = f.usedColumns();
  return a;
}

function duplicateRows(f: Frame, question: string): Analysis {
  // a running number or a unique ID makes every row different; leave those out
  const cols = f.sheetCols.filter(c => c.p.role !== 'empty' && !(c.p.distinct >= f.n * 0.999 && (c.p.role === 'id' || /\b(row|line|record|serial|sr|sl)\b/i.test(c.name))));
  const ts = cols.map(c => f.txt(c));
  const seen = new Map<string, number>();
  let dup = 0;
  const first: number[] = [];
  for (let i = 0; i < f.n; i++) {
    const k = ts.map(t => t[i]).join('\u0001');
    const at = seen.get(k);
    if (at === undefined) seen.set(k, i); else { dup++; if (first.length < 5) first.push(at); }
  }
  const left = f.sheetCols.filter(c => !cols.includes(c));
  const a = base(f, 'Duplicate rows', question);
  a.headline = dup
    ? `${n0(dup)} ${dup === 1 ? 'row repeats' : 'rows repeat'} an earlier row exactly${left.length ? ` (ignoring ${list(left.map(c => c.name))})` : ''}, ${pct(dup, f.n)} of ${n0(f.n)}. The first repeat copies row ${first[0] + 2} of the sheet.`
    : `No duplicate rows: all ${n0(f.n)} ${rowsWord(f)} are different${left.length ? ` even ignoring ${list(left.map(c => c.name))}` : ''}.`;
  a.used = cols.slice(0, 3).map(c => ({ concept: 'compared', column: c.name }));
  return a;
}

// ── blanks: "which columns have blanks", "why is the leaving date blank" ─

function blanks(f: Frame, q: string, question: string, cols: Mention[]): Analysis | null {
  if (!/\b(blanks?|missing|empty|nulls?|nan|n\/a|not\s+filled|unfilled|completeness|incomplete|gaps?\s+in)\b|\bcomplete\b/.test(q) || /\b(leading|trailing)\s+blank/.test(q)) return null;
  const named = cols.map(m => m.col).filter(c => !c.virtual);
  const pool = named.length ? named : f.sheetCols;
  const rows = pool.map(c => { const t = f.txt(c); let b = 0; for (let i = 0; i < f.n; i++) if (!t[i]) b++; return { c, b }; });
  const withBlanks = rows.filter(r => r.b > 0).sort((x, y) => y.b - x.b);
  const a = base(f, 'Blanks', question);
  if (!withBlanks.length) {
    a.headline = named.length === 1 ? `No. ${named[0].name} is filled on all ${n0(f.n)} ${rowsWord(f)}.` : `No blanks: ${named.length ? list(named.map(c => c.name)) : `all ${pool.length} columns`} ${pool.length === 1 ? 'is' : 'are'} filled on every one of the ${n0(f.n)} ${rowsWord(f)}.`;
    a.used = pool.slice(0, 5).map(c => ({ concept: 'checked', column: c.name }));
    return a;
  }
  const all = blankMeanings(f);
  const meanings = withBlanks.map(r => all.find(m => m.col === r.c)).filter((m): m is BlankMeaning => !!m);
  const one = named.length && meanings.length === 1 ? meanings[0] : undefined;
  if (one) {
    a.headline = `${one.column} is blank on ${n0(one.blanks)} of ${n0(f.n)} ${rowsWord(f)} (${pct(one.blanks, f.n)}). A blank there means ${blankSays(one, rowWord(f))}.`;
    const why = one.why.replace(/^.*? is blank on [^.]*\.\s*/, '');
    a.findings.push(...(why ? [why] : []), ...one.evidence);
    if (one.odd) a.findings.push(`Worth checking: ${one.odd.note}`);
    a.assumptions.push(`How MeeBI treats these blanks: ${one.treat}. How sure: ${one.confidence}.`);
  } else {
    a.headline = `${withBlanks.length} of ${pool.length} columns ${withBlanks.length === 1 ? 'has' : 'have'} blanks: ${list(withBlanks.slice(0, 6).map(r => `${r.c.name} (${n0(r.b)}, ${pct(r.b, f.n)})`))}${withBlanks.length > 6 ? ` and ${withBlanks.length - 6} more` : ''}. ${withBlanks.length === pool.length ? 'Here is what each blank means.' : 'The rest are filled on every row. Here is what each blank means.'}`;
    for (const m of meanings.slice(0, 8)) {
      a.findings.push(`${m.column}: ${m.meaning}. ${m.why.replace(/^.*? is blank on [^.]*\.\s*/, '')} ${m.evidence[0] ?? ''}`.trim());
      if (m.odd) a.findings.push(`Worth checking in ${m.column}: ${m.odd.note}`);
    }
    const unsure = meanings.filter(m => m.kind === 'missing');
    if (unsure.length) a.actions.push(`${list(unsure.slice(0, 4).map(m => m.column))} ${unsure.length === 1 ? 'has' : 'have'} blanks that nothing in the data explains: decide whether to fill, flag or leave them out before relying on ${unsure.length === 1 ? 'it' : 'them'}.`);
  }
  a.tables.push({
    title: 'What the blanks mean',
    headers: ['Column', 'Blank rows', 'Share blank', 'A blank means', 'How sure', 'How MeeBI treats it'],
    rows: meanings.map(m => [m.column, m.blanks, m.blanks / f.n, m.meaning, m.confidence, m.treat]),
    formats: [undefined, '#,##0', '0.0%', undefined, undefined, undefined],
    chart: meanings.length > 1 ? { label: 0, value: 1, type: 'bar' } : undefined,
  });
  a.used = withBlanks.slice(0, 5).map(r => ({ concept: 'blanks in', column: r.c.name }));
  return a;
}

// ── rows a blank describes: "how many employees are still working" ───────

function blankStatus(f: Frame, q: string, question: string): Analysis | null {
  const ms = blankMeanings(f).filter(m => m.kind !== 'missing' && m.kind !== 'sameAsAbove' && m.kind !== 'notGiven' && m.says.length);
  const words = (s: string) => ' ' + s.toLowerCase().replace(/['’]/g, '').replace(/[^a-z0-9]+/g, ' ').trim() + ' ';
  const qq = words(q);
  let hit: { m: BlankMeaning; say: string } | null = null;
  for (const m of ms) {
    if (m.kind === 'goesWith') continue;
    for (const say of m.says) if (say.split(' ').length >= 2 && qq.includes(words(say)) && (!hit || say.length > hit.say.length)) hit = { m, say };
  }
  if (!hit) return null;
  const m = hit.m, c = m.col;
  const t = f.txt(c);
  const idx: number[] = []; for (let i = 0; i < f.n; i++) if (!t[i]) idx.push(i);
  const real = m.odd ? m.blanks - m.odd.count : m.blanks;
  const a = base(f, cap(m.meaning), question);
  a.headline = `${n0(real)} of ${n0(f.n)} ${rowsWord(f)} (${pct(real, f.n)}) are ${m.meaning}: their ${c.name} is blank.`;
  a.findings.push(m.why, ...m.evidence);
  if (m.odd) a.findings.push(`Left out of the count: ${m.odd.note}`);
  // split them by the best group
  const g = f.profile.categories.concat(f.profile.flags).map(p => f.col(p.name)).find(x => x && x !== c && x.p.distinct <= 15);
  if (g) {
    const tg = f.txt(g), by = new Map<string, [number, number]>();
    for (let i = 0; i < f.n; i++) { const k = tg[i] || '(blank)'; let e = by.get(k); if (!e) by.set(k, e = [0, 0]); e[0]++; if (!t[i]) e[1]++; }
    const rowsOut = [...by.entries()].sort((x, y) => y[1][1] - x[1][1]).map(([k, [n, b]]) => [k, b, n, n ? b / n : 0] as Cell[]);
    a.tables.push({ title: `${cap(m.meaning)} by ${g.name}`, headers: [g.name, cap(rowsWord(f)), `All ${rowsWord(f)}`, 'Share'], rows: rowsOut, formats: [undefined, '#,##0', '#,##0', '0.0%'], chart: { label: 0, value: 1, type: 'bar' } });
  }
  a.assumptions.push(`Read from blank cells in ${c.name}; how sure: ${m.confidence}.`);
  a.used = [{ concept: m.meaning, column: c.name }];
  return a;
}

// ── dates in order: "is the ship date ever before the order date" ─────────

function dates(f: Frame, q: string, question: string, cols: Mention[], tokens: string[]): Analysis | null {
  const ds = f.sheetCols.filter(c => asDate(c) && c.p.role !== 'empty');
  if (!ds.length) return null;
  const named = cols.filter(m => asDate(m.col) && !m.col.virtual);
  const rel = /\b(before|after|earlier than|later than|prior to|precedes?|ahead of|sooner than|exceeds?|greater than|less than|same day as)\b/.exec(q);
  const logicQ = /\bdate\s+(logic|order|sequence|sanity|checks?|consistency|integrity|problems?|issues?|errors?)\b|\bdates?\s+(are\s+)?(in\s+order|consistent|valid|make sense|sensible|logical)\b|\bcheck\s+(the\s+)?dates\b|\bdays?\s+elapsed\b/.test(q);
  const rangeQ = /\b(date\s+range|range\s+of\s+(the\s+)?dates?|earliest\s+and\s+(the\s+)?latest|first\s+and\s+(the\s+)?last\s+(date|order)|from\s+when\s+to\s+when|what\s+period|time\s+span|which\s+years?|how\s+many\s+years)\b/.test(q);
  if (!(named.length >= 2 && rel) && !logicQ && !rangeQ && !(named.length === 1 && /\brange\b/.test(q))) return null;
  const mid = (c: Col) => quantile(Array.from(f.num(c)).filter(isFinite).sort((x, y) => x - y), 0.5);
  const sorted = ds.map(c => ({ c, m: mid(c) })).sort((a, b) => a.m - b.m).map(x => x.c);
  const rangeOf = (c: Col) => { const v = f.num(c); let lo = Infinity, hi = -Infinity; for (let i = 0; i < f.n; i++) if (isFinite(v[i])) { if (v[i] < lo) lo = v[i]; if (v[i] > hi) hi = v[i]; } return { lo, hi }; };
  const a = base(f, 'Dates', question);
  if (rangeQ || (named.length === 1 && !rel && !logicQ)) {
    const which = named.length ? named.map(m => m.col) : sorted;
    const parts = which.map(c => { const r = rangeOf(c); return `${c.name} from ${withUnit(c, r.lo)} to ${withUnit(c, r.hi)}`; });
    const main = which[0], r0 = rangeOf(main);
    a.headline = `${list(parts)}.`;
    if (isFinite(r0.lo)) a.findings.push(`That covers ${n0(yearOf(r0.hi) - yearOf(r0.lo) + 1)} calendar years (${yearOf(r0.lo)} to ${yearOf(r0.hi)}) of ${main.name}.`);
    a.used = which.map(c => ({ concept: 'dates', column: c.name }));
    return a;
  }
  type Pair = { a: Col; b: Col; n: number; bad: number; same: number; avg: number; min: number; max: number };
  const pairOf = (x: Col, y: Col): Pair => {
    const vx = f.num(x), vy = f.num(y);
    let n = 0, bad = 0, same = 0, s = 0, lo = Infinity, hi = -Infinity;
    for (let i = 0; i < f.n; i++) {
      if (!isFinite(vx[i]) || !isFinite(vy[i])) continue;
      const d = Math.floor(vy[i]) - Math.floor(vx[i]);
      n++; s += d; if (d < lo) lo = d; if (d > hi) hi = d;
      if (d < 0) bad++; if (d === 0) same++;
    }
    return { a: x, b: y, n, bad, same, avg: n ? s / n : NaN, min: lo, max: hi };
  };
  const days = (x: number) => `${fmtNum(x, Math.abs(x) >= 10 || Number.isInteger(x) ? 0 : 1)} ${Math.abs(x) === 1 ? 'day' : 'days'}`;
  if (named.length >= 2 && rel) {
    // "ship date before order date": the first date named, compared with the second
    const [m1, m2] = named.slice().sort((p, r) => p.start - r.start);
    const relAt = tokens.indexOf(rel[0].split(' ')[0]);
    const between = relAt > m1.start && relAt < m2.start + 1;
    const first = between ? m1.col : m2.col, second = between ? m2.col : m1.col;
    const earlierQ = /before|earlier|prior|precede|ahead|sooner|less/.test(rel[0]);
    const sameQ = /same day/.test(rel[0]);
    // the rows where "first is before second" (or after) holds
    const p = pairOf(second, first);   // days from second to first: negative means first is earlier
    const vx = f.num(second), vy = f.num(first);
    let hits = 0;
    for (let i = 0; i < f.n; i++) if (isFinite(vx[i]) && isFinite(vy[i])) { const d = Math.floor(vy[i]) - Math.floor(vx[i]); if (sameQ ? d === 0 : earlierQ ? d < 0 : d > 0) hits++; }
    const say = `${first.name} is ${sameQ ? 'on the same day as' : earlierQ ? 'before' : 'after'} ${second.name}`;
    a.headline = hits
      ? `${YES_NO.test(q) ? 'Yes. ' : ''}${say} on ${n0(hits)} of ${n0(p.n)} ${rowsWord(f)} (${pct(hits, p.n)}).`
      : `${YES_NO.test(q) ? 'No. ' : ''}${say} on none of the ${n0(p.n)} ${rowsWord(f)}.`;
    const o = pairOf(sorted.indexOf(first) < sorted.indexOf(second) ? first : second, sorted.indexOf(first) < sorted.indexOf(second) ? second : first);
    a.findings.push(`From ${o.a.name} to ${o.b.name} takes ${days(o.min)} to ${days(o.max)}, ${days(o.avg)} on average${o.same ? `; ${n0(o.same)} ${rowsWord(f)} (${pct(o.same, o.n)}) are the same day` : ''}.`);
    f.note('compared', first.name); f.note('compared', second.name);
    a.used = f.usedColumns();
    return a;
  }
  // the whole chain, in the order the dates normally happen
  const pairs: Pair[] = [];
  for (let i = 1; i < sorted.length; i++) pairs.push(pairOf(sorted[i - 1], sorted[i]));
  if (sorted.length > 2) pairs.push(pairOf(sorted[0], sorted[sorted.length - 1]));
  const broken = pairs.filter(p => p.bad);
  const chain = sorted.map(c => c.name).join(' on or before ');
  a.headline = broken.length
    ? `The dates are out of order on some rows: ${list(broken.map(p => `${p.b.name} is before ${p.a.name} on ${n0(p.bad)} ${rowsWord(f)} (${pct(p.bad, p.n)})`))}.`
    : `The dates are in order on every row: ${chain}, with no exceptions across ${n0(f.n)} ${rowsWord(f)}.`;
  for (const p of pairs) a.findings.push(`${p.a.name} to ${p.b.name}: ${days(p.min)} to ${days(p.max)}, ${days(p.avg)} on average${p.same ? ` (${pct(p.same, p.n)} the same day)` : ''}.`);
  for (const c of sorted) { const r = rangeOf(c); a.findings.push(`${c.name} runs from ${withUnit(c, r.lo)} to ${withUnit(c, r.hi)}.`); }
  a.tables.push({ title: 'Days between the dates', headers: ['From', 'To', 'Rows', 'Out of order', 'Same day', 'Fewest days', 'Average days', 'Most days'], rows: pairs.map(p => [p.a.name, p.b.name, p.n, p.bad, p.same, p.min, p.avg, p.max]), formats: [undefined, undefined, '#,##0', '#,##0', '#,##0', '#,##0', '#,##0.0', '#,##0'] });
  a.used = sorted.map(c => ({ concept: 'dates', column: c.name }));
  return a;
}

// ── the spread of a number: "what is the range of discount" ───────────────

function ranges(f: Frame, q: string, question: string, cols: Mention[]): Analysis | null {
  const rangeQ = /\b(range|spread|min(imum)?\s+and\s+(the\s+)?max(imum)?|max(imum)?\s+and\s+(the\s+)?min(imum)?|lowest\s+and\s+(the\s+)?highest|highest\s+and\s+(the\s+)?lowest|smallest\s+and\s+(the\s+)?largest|extremes?|extreme\s+values?|outliers?|distribution|sanity|unusual\s+values?|odd\s+values?|negative\s+values?|any\s+negatives?)\b/.test(q);
  if (!rangeQ) return null;
  let nums = cols.map(m => m.col).filter(c => isNumber(c) && c.p.kind !== 'year');
  if (!nums.length && /\b(numbers?|numeric|values|all\s+columns|measures)\b/.test(q)) nums = f.sheetCols.filter(c => isNumber(c) && c.p.kind !== 'year' && c.p.role === 'measure' && !(c.p.distinct >= f.n * 0.999 && /\b(id|row)\b/i.test(c.name)));
  if (!nums.length) return null;
  const fraction = (c: Col, mn: number, mx: number) => mn >= 0 && mx <= 1 && /discount|rate|share|percent|pct|ratio|margin|probab/i.test(c.name);
  const fmt = (c: Col, v: number, frac: boolean) => (frac ? fmtPct(v) : withUnit(c, v));
  const rows: Cell[][] = [];
  const lines: string[] = [];
  for (const c of nums.slice(0, 8)) {
    const v = f.num(c);
    const xs: number[] = []; for (let i = 0; i < f.n; i++) if (isFinite(v[i])) xs.push(v[i]);
    if (!xs.length) continue;
    xs.sort((p, r) => p - r);
    const mn = xs[0], mx = xs[xs.length - 1], med = quantile(xs, 0.5), q1 = quantile(xs, 0.25), q3 = quantile(xs, 0.75);
    let s = 0, neg = 0, zero = 0; for (const x of xs) { s += x; if (x < 0) neg++; if (x === 0) zero++; }
    const avg = s / xs.length, iqr = q3 - q1;
    const far = iqr > 0 ? xs.filter(x => x > q3 + 3 * iqr || x < q1 - 3 * iqr).length : 0;
    const frac = fraction(c, mn, mx);
    let line = `${c.name} runs from ${fmt(c, mn, frac)} to ${fmt(c, mx, frac)}, with a median of ${fmt(c, med, frac)} and an average of ${fmt(c, avg, frac)}`;
    const notes: string[] = [];
    if (zero >= xs.length * 0.05) notes.push(`${n0(zero)} ${rowsWord(f)} (${pct(zero, xs.length)}) are exactly ${frac ? '0%' : '0'}`);
    if (neg) notes.push(`${n0(neg)} (${pct(neg, xs.length)}) are below zero`);
    if (far) notes.push(`${n0(far)} are far outside the usual range (beyond three times the middle half's spread)`);
    if (notes.length) line += `. ${cap(list(notes))}`;
    lines.push(line + '.');
    rows.push([c.name, mn, quantile(xs, 0.01), q1, med, avg, q3, quantile(xs, 0.99), mx, neg, zero, far]);
    f.note('checked', c.name);
  }
  if (!lines.length) return null;
  const a = base(f, nums.length === 1 ? `Range of ${spoken(nums[0])}` : 'Ranges', question);
  a.headline = lines[0];
  a.findings.push(...lines.slice(1));
  a.tables.push({ title: 'Spread of each number', headers: ['Column', 'Lowest', '1st percentile', 'Lower quarter', 'Median', 'Average', 'Upper quarter', '99th percentile', 'Highest', 'Below zero', 'Exactly zero', 'Far outside'], rows, formats: [undefined, '#,##0.###', '#,##0.###', '#,##0.###', '#,##0.###', '#,##0.###', '#,##0.###', '#,##0.###', '#,##0.###', '#,##0', '#,##0', '#,##0'] });
  a.used = f.usedColumns();
  return a;
}

// ── text hygiene: "any leading or trailing spaces", "casing problems" ──────

function hygiene(f: Frame, q: string, question: string, cols: Mention[]): Analysis | null {
  if (!/\b(leading|trailing|extra|double|doubled)\s+(spaces?|blanks?|whitespace)|\bwhite\s*space|\bwhitespace|\binvisible|non\s*printing|hidden\s+characters?|\bspecial\s+characters?|\bcasing\b|\bcapitali[sz]|\b(upper|lower|mixed)\s*case\b|\bcase\s+(issues?|problems?|inconsisten\w*|differences?)|\btext\s+(hygiene|quality|issues?|problems?|cleanliness)|\binconsistent\s+(spelling|names?|labels?|text|values?)|\bspel+(t|ed)\s+differently|\bdirty\s+text|\bstray\s+spaces?|\bspaces?\s+(in|around)\b/.test(q)) return null;
  const named = cols.map(m => m.col).filter(c => !c.virtual && c.p.type === 'text');
  const pool = named.length ? named : f.sheetCols.filter(c => c.p.type === 'text' && c.p.role !== 'empty');
  // control characters, no-break and zero-width spaces, line separators, byte-order marks
  const INVIS: [number, number][] = [[0x00, 0x08], [0x0b, 0x0c], [0x0e, 0x1f], [0x7f, 0xa0], [0x200b, 0x200f], [0x2028, 0x2029], [0x2060, 0x2060], [0xfeff, 0xfeff]];
  const invisible = (v: string) => { for (let k = 0; k < v.length; k++) { const ch = v.charCodeAt(k); for (const [lo, hi] of INVIS) if (ch >= lo && ch <= hi) return true; } return false; };
  const out: { c: Col; lead: number; trail: number; dbl: number; invis: number; nbsp: number; caseGroups: number; ex: string[]; offPattern: number; usual: string; offEx: string[]; sameCode: number; sameEx: string[] }[] = [];
  for (const c of pool) {
    let lead = 0, trail = 0, dbl = 0, invis = 0, nbsp = 0;
    const ex: string[] = [];
    const forms = new Map<string, Set<string>>();
    for (const v of c.raw) {
      if (typeof v !== 'string' || !v) continue;
      if (/^\s/.test(v)) { lead++; if (ex.length < 2) ex.push(`"${v}"`); }
      if (/\s$/.test(v)) { trail++; if (ex.length < 2) ex.push(`"${v}"`); }
      if (/\S {2,}\S/.test(v)) dbl++;
      if (invisible(v)) { invis++; if (v.includes(String.fromCharCode(0xa0))) nbsp++; }
      const t = v.trim().replace(/\s+/g, ' ');
      const k = t.toLowerCase();
      let s = forms.get(k); if (!s) forms.set(k, s = new Set()); if (s.size < 4) s.add(t);
    }
    const caseSets = [...forms.values()].filter(s => s.size > 1);
    // codes that break the usual pattern ("US-2024-123456" against "IT-20251036058")
    // the layout is letters and digits in runs with their separators: "US-2024-123456" is A-9-9
    let offPattern = 0, usual = '', sameCode = 0;
    const offEx: string[] = [], sameEx: string[] = [];
    if (c.p.role === 'id' || /\b(id|code|no|number|key|sku)\b/i.test(c.name.replace(/[_-]+/g, ' '))) {
      const shapeOf = (v: string) => v.trim().replace(/[A-Za-z]+/g, 'A').replace(/[0-9]+/g, '9');
      const shapes = new Map<string, number>();
      const spellings = new Map<string, Set<string>>();
      let filled = 0;
      for (const v of c.raw) {
        if (typeof v !== 'string' || !v.trim()) continue;
        filled++;
        const sh = shapeOf(v); shapes.set(sh, (shapes.get(sh) ?? 0) + 1);
        const bare = v.replace(/[^A-Za-z0-9]/g, '').toUpperCase();
        let sp = spellings.get(bare); if (!sp) spellings.set(bare, sp = new Set()); if (sp.size < 3) sp.add(v.trim());
      }
      const top = [...shapes].sort((p0, r0) => r0[1] - p0[1])[0];
      if (top && filled >= 20 && top[1] >= filled * 0.6 && top[1] < filled) {
        usual = top[0];
        for (const v of c.raw) if (typeof v === 'string' && v.trim() && shapeOf(v) !== usual) { offPattern++; if (offEx.length < 2 && !offEx.includes(v.trim())) offEx.push(v.trim()); }
      }
      // the same code typed two ways ("IT-2025-1036058" and "IT-20251036058")
      for (const sp of spellings.values()) if (sp.size > 1) { sameCode++; if (sameEx.length < 1) sameEx.push([...sp].map(x => `"${x}"`).join(' and ')); }
    }
    if (caseSets.length && ex.length < 3) ex.push(...caseSets.slice(0, 2).map(s => [...s].map(x => `"${x}"`).join(' and ')));
    out.push({ c, lead, trail, dbl, invis, nbsp, caseGroups: caseSets.length, ex, offPattern, usual, offEx, sameCode, sameEx });
  }
  const bad = out.filter(r => r.lead || r.trail || r.dbl || r.invis || r.caseGroups || r.offPattern || r.sameCode);
  const a = base(f, 'Text hygiene', question);
  if (!bad.length) {
    a.headline = `${YES_NO.test(q) ? 'No. ' : ''}The text is clean: none of the ${pool.length} text ${pool.length === 1 ? 'column' : 'columns'}${named.length ? ` (${list(named.map(c => c.name))})` : ''} has leading or trailing spaces, doubled spaces, invisible characters, codes off their usual pattern, or the same value typed in different casing.`;
  } else {
    a.headline = `${YES_NO.test(q) ? 'Yes. ' : ''}${pool.length === 1 ? `${pool[0].name} needs tidying` : `${bad.length} of ${pool.length} text columns ${bad.length === 1 ? 'needs' : 'need'} tidying`}: ${list(bad.slice(0, 5).map(r => `${r.c.name} (${[r.lead && `${n0(r.lead)} leading spaces`, r.trail && `${n0(r.trail)} trailing spaces`, r.dbl && `${n0(r.dbl)} doubled spaces`, r.invis && `${n0(r.invis)} with invisible characters${r.nbsp === r.invis ? ' (no-break spaces, which look like spaces but don\'t match them)' : ''}`, r.caseGroups && `${n0(r.caseGroups)} values in more than one casing`, r.offPattern && `${n0(r.offPattern)} ${r.offPattern === 1 ? 'code' : 'codes'} laid out differently`, r.sameCode && `${n0(r.sameCode)} ${r.sameCode === 1 ? 'code' : 'codes'} typed more than one way`].filter(Boolean).join(', ')})`))}.`;
    const layout = (u: string) => u.replace(/A/g, 'letters').replace(/9/g, 'digits').replace(/([a-z])(?=[^a-z])/g, '$1 ').replace(/(?<=[^a-z ])([a-z])/g, ' $1');
    for (const r of bad) if (r.offPattern) a.findings.push(`${r.c.name}: ${n0(r.offPattern)} values (${pct(r.offPattern, f.n)}) are laid out differently from the usual "${layout(r.usual)}", for example ${list(r.offEx.map(v => `"${v}"`))}. Standardise the separators before splitting or joining on ${r.c.name}.`);
    for (const r of bad) if (r.sameCode) a.findings.push(`${r.c.name}: ${n0(r.sameCode)} ${r.sameCode === 1 ? 'code is' : 'codes are'} typed in more than one way, for example ${r.sameEx[0]}, so one ${spoken(r.c).replace(/\s*\b(id|code|no|number|key)\b/g, '') || 'item'} can count as two.`);
    for (const r of bad.slice(0, 6)) if (r.ex.length) a.findings.push(`${r.c.name}, for example ${list(r.ex.slice(0, 2))}. Trim and standardise it before grouping or joining on it, or the same value will be counted twice.`);
  }
  a.tables.push({ title: 'Text checks', headers: ['Column', 'Leading spaces', 'Trailing spaces', 'Doubled spaces', 'Invisible characters', 'Values in several casings', 'Codes laid out differently', 'Codes typed more than one way'], rows: out.map(r => [r.c.name, r.lead, r.trail, r.dbl, r.invis, r.caseGroups, r.offPattern, r.sameCode]), formats: [undefined, '#,##0', '#,##0', '#,##0', '#,##0', '#,##0', '#,##0', '#,##0'] });
  a.used = pool.slice(0, 6).map(c => ({ concept: 'checked', column: c.name }));
  return a;
}

// ── year on year: "sales growth in 2025 compared to 2024" ──────────────────

function years(f: Frame, q: string, question: string, cols: Mention[]): Analysis | null {
  const named = [...q.matchAll(/\b((?:19|20)\d\d)\b/g)].map(m => +m[1]);
  // "growth investments", "growth strategy" ask for a decision, not a year on year figure
  if (/\bgrowth\s+(investments?|strateg\w*|plans?|opportunit\w*|potential|levers?|markets?|areas?|priorities)\b|\bshould\b/.test(q) && !named.length) return null;
  const growQ = /\b(growth|grow|grew|grown|growing|yoy|year\s+on\s+year|year\s+over\s+year|change|changed|increase[sd]?|decrease[sd]?|decline[sd]?|rose|fell|drop(ped)?|compared?|versus|vs|against|from\s+(?:19|20)\d\d\s+to)\b/.test(q);
  const byYearQ = /\b(by|per|each|every)\s+year\b|\byearly\b|\bannual(ly)?\b|\bover\s+the\s+years\b/.test(q);
  if (!named.length && !(growQ && byYearQ) && !(growQ && /\b(last|this|latest|previous)\s+year\b/.test(q)) && !(/\bwhich\b/.test(q) && /\b(grew|grow|growth|growing)\b/.test(q))) return null;
  if (named.length === 1 && !growQ) return null;
  // the date things happened on: the order date, else the earliest date column
  const firstDate = () => f.sheetCols.filter(c => asDate(c) && c.p.role !== 'empty').map(c => ({ c, m: quantile(Array.from(f.num(c)).filter(isFinite).sort((x, y) => x - y), 0.5) })).sort((p, r) => p.m - r.m)[0]?.c;
  const date = f.find('orderDate') ?? (f.profile.trendDate ? f.col(f.profile.trendDate.name) : undefined) ?? firstDate();
  if (!date || !asDate(date)) return null;
  const numsNamed = cols.map(m => m.col).filter(c => isNumber(c));
  const mcol = numsNamed[0] ?? (f.profile.money ? f.col(f.profile.money.name) : undefined) ?? f.find('sales');
  if (!mcol) return null;
  const m: Measure = { col: mcol, how: mcol.combine ? 'value' : mcol.p.agg === 'avg' ? 'avg' : 'sum', label: spoken(mcol) };
  const dv = f.num(date);
  const yOf = new Int32Array(f.n); for (let i = 0; i < f.n; i++) yOf[i] = isFinite(dv[i]) ? yearOf(dv[i]) : 0;
  const all = [...new Set(yOf)].filter(y => y).sort((p, r) => p - r);
  if (all.length < 2) return null;
  const idxFor = (y: number, sel?: (i: number) => boolean) => { const o: number[] = []; for (let i = 0; i < f.n; i++) if (yOf[i] === y && (!sel || sel(i))) o.push(i); return o; };
  const pick = named.filter(y => all.includes(y));
  const [y1, y2] = pick.length >= 2 ? [Math.min(...pick), Math.max(...pick)] : pick.length === 1 ? [all[all.indexOf(pick[0]) - 1] ?? pick[0], pick[0]] : [all[all.length - 2], all[all.length - 1]];
  if (y1 === y2) return null;
  const word = m.how === 'avg' ? 'average ' : m.how === 'sum' ? 'total ' : '';
  const ch = (a0: number, b0: number) => (a0 ? (b0 - a0) / Math.abs(a0) : NaN);
  const moved = (a0: number, b0: number) => { const c = ch(a0, b0); return !isFinite(c) ? 'changed' : c >= 0 ? `up ${fmtPct(c)}` : `down ${fmtPct(-c)}`; };
  const a = base(f, `${cap(m.label)}: ${y1} to ${y2}`, question);
  // "by market", "which market grew fastest": the change for each group
  const group = cols.map(x => x.col).find(c => isDim(c) && c.p.distinct <= 200 && c !== date);
  const v1 = aggregate(f, m, idxFor(y1)), v2 = aggregate(f, m, idxFor(y2));
  const series = all.map(y => ({ y, v: aggregate(f, m, idxFor(y)) }));
  if (group) {
    const t = f.txt(group);
    const labels = [...new Set(t)].filter(Boolean);
    const rowsG = labels.map(l => { const a0 = aggregate(f, m, idxFor(y1, i => t[i] === l)), b0 = aggregate(f, m, idxFor(y2, i => t[i] === l)); return { l, a0, b0, c: ch(a0, b0) }; }).filter(r => isFinite(r.c)).sort((p, r) => r.c - p.c);
    if (!rowsG.length) return null;
    const top = rowsG[0], low = rowsG[rowsG.length - 1];
    a.title = `${cap(m.label)} growth by ${spoken(group)}, ${y1} to ${y2}`;
    a.headline = `${top.l} grew the most from ${y1} to ${y2}: ${word}${m.label} ${moved(top.a0, top.b0)} (${show(m, top.a0)} to ${show(m, top.b0)}). ${low.l} ${low.c < 0 ? 'fell the most' : 'grew the least'}, ${moved(low.a0, low.b0)}. Overall, ${moved(v1, v2)}.`;
    a.tables.push({ title: a.title, headers: [group.name, String(y1), String(y2), 'Change'], rows: rowsG.map(r => [r.l, r.a0, r.b0, r.c]), formats: [undefined, '#,##0.##', '#,##0.##', '0.0%'], chart: { label: 0, value: 3, type: 'bar' } });
    f.note('split by', group.name);
  } else {
    a.headline = `${cap(word)}${m.label} went from ${show(m, v1)} in ${y1} to ${show(m, v2)} in ${y2}, ${moved(v1, v2)}.`;
    if (series.length > 2) a.findings.push(`Year by year: ${list(series.map((s, i) => `${s.y} ${show(m, s.v)}${i ? ` (${moved(series[i - 1].v, s.v)})` : ''}`))}.`);
    a.findings.push(`${series[0].y} is the first year in the data, so it has no year before it to compare with.`);
    a.tables.push({ title: `${cap(m.label)} by year`, headers: ['Year', cap(`${word}${m.label}`), 'Change on the year before'], rows: series.map((s, i) => [String(s.y), s.v, i ? ch(series[i - 1].v, s.v) : null]), formats: [undefined, '#,##0.##', '0.0%'], chart: { label: 0, value: 1, type: 'bar' } });
  }
  a.assumptions.push(`Years are taken from ${date.name}.`);
  if (mcol.virtual && mcol.p.note) a.assumptions.push(`${cap(spoken(mcol))} is ${mcol.p.note}.`);
  f.note('measured by', mcol.name); f.note('dated by', date.name);
  a.used = f.usedColumns();
  return a;
}
