// What the data looks like at a step, and what a step did to it: column quality (valid, empty,
// error), distinct and unique counts, suggested data types, and a step's effect on rows, columns
// and cells. The query editor shows these so every cleaning step can be checked before it is kept.

import type { Raw } from './types';
import type { ColType, Frame, QueryStep } from './pipeline';
import { isErrorValue, isBlankValue, colIndex } from './pipeline';
import { parseInput } from './values';

export type ColumnKind = 'number' | 'date' | 'text' | 'boolean' | 'mixed' | 'empty';

export interface ColumnProfile {
  name: string;
  kind: ColumnKind;
  /** rows looked at */
  count: number;
  valid: number;
  empty: number;
  errors: number;
  distinct: number;
  /** values that appear exactly once */
  unique: number;
  min?: Raw;
  max?: Raw;
  /** text cells that would read as numbers or dates (a sign the column needs a type) */
  numericText: number;
  /** text cells with spaces at either end, double spaces or hidden characters */
  untidyText: number;
  top: { value: string; count: number }[];
}

const isDateFormat = (fmt: string | undefined) => !!fmt && /(^|[^"])(d{1,4}|m{3,4}|y{2,4})/i.test(fmt) && !/^[#0.,%E+\-"₹$€£¥ ]*$/.test(fmt);
const UNTIDY = /^\s|\s$| {2}|[\u0000-\u001f ​-‍﻿]/;

/** Column quality for each column, over the first `maxRows` rows (all rows when not given). */
export function profileFrame(f: Frame, maxRows = Infinity): ColumnProfile[] {
  const n = Math.min(f.rows.length, maxRows);
  return f.headers.map((name, i) => {
    let valid = 0, empty = 0, errors = 0, nums = 0, texts = 0, bools = 0, numericText = 0, untidyText = 0;
    let min: Raw | undefined, max: Raw | undefined;
    const counts = new Map<string, number>();
    for (let r = 0; r < n; r++) {
      const v = f.rows[r][i] ?? null;
      if (isBlankValue(v)) { empty++; continue; }
      if (isErrorValue(v)) { errors++; continue; }
      valid++;
      if (typeof v === 'number') { nums++; if (min === undefined || v < (min as number)) min = v; if (max === undefined || v > (max as number)) max = v; }
      else if (typeof v === 'boolean') bools++;
      else {
        texts++;
        const s = v as string;
        if (UNTIDY.test(s)) untidyText++;
        if (typeof parseInput(s).value === 'number' && !/^0\d/.test(s.trim())) numericText++;
      }
      const key = typeof v === 'string' ? v : String(v);
      counts.set(key, (counts.get(key) ?? 0) + 1);
    }
    let unique = 0;
    for (const c of counts.values()) if (c === 1) unique++;
    const top = [...counts.entries()].sort((a, b) => b[1] - a[1]).slice(0, 5).map(([value, count]) => ({ value, count }));
    const kind: ColumnKind = !valid ? 'empty' : nums === valid ? (isDateFormat(f.formats?.[i]) ? 'date' : 'number') : texts === valid ? 'text' : bools === valid ? 'boolean' : 'mixed';
    return { name, kind, count: n, valid, empty, errors, distinct: counts.size, unique, min, max, numericText, untidyText, top };
  });
}

export interface TypeSuggestion { column: string; to: ColType; why: string }

/**
 * Columns whose values are text but read as numbers, dates or true/false, as Power Query's
 * "Detect data type" would set them. Codes with leading zeros (zip codes, IDs) stay text.
 */
export function detectTypes(f: Frame, order: 'dmy' | 'mdy' = 'dmy', sample = 1000): TypeSuggestion[] {
  const n = Math.min(f.rows.length, sample);
  const out: TypeSuggestion[] = [];
  f.headers.forEach((column, i) => {
    let seen = 0, textSeen = 0, num = 0, date = 0, bool = 0, lead = 0;
    for (let r = 0; r < n; r++) {
      const v = f.rows[r][i] ?? null;
      if (isBlankValue(v) || isErrorValue(v)) continue;
      seen++;
      if (typeof v === 'number') { num++; continue; }
      if (typeof v === 'boolean') { bool++; continue; }
      textSeen++;
      const s = String(v).trim();
      if (/^(true|false|yes|no)$/i.test(s)) { bool++; continue; }
      const p = parseInput(s, order);
      if (typeof p.value === 'number') { if (isDateFormat(p.format)) date++; else { num++; if (/^0\d/.test(s)) lead++; } }
    }
    if (!textSeen || !seen) return;
    const enough = (k: number) => k / seen >= 0.95;
    if (lead) return;
    if (enough(date) && date >= textSeen * 0.95) out.push({ column, to: 'date', why: `${date.toLocaleString()} of ${seen.toLocaleString()} values read as dates` });
    else if (enough(num)) out.push({ column, to: 'number', why: `${num.toLocaleString()} of ${seen.toLocaleString()} values read as numbers` });
    else if (enough(bool)) out.push({ column, to: 'boolean', why: 'values are true/false or yes/no' });
  });
  return out;
}

/** Text columns (or mixed ones) that have untidy spaces or hidden characters. */
export function untidyColumns(f: Frame, sample = 5000): string[] {
  return profileFrame(f, sample).filter(p => p.untidyText > 0).map(p => p.name);
}

export interface StepImpact {
  rowsBefore: number;
  rowsAfter: number;
  added: string[];
  removed: string[];
  /** cells that changed in columns kept by the step (only when the rows line up one to one) */
  changed: number;
  /** values that were there before and are blank after: usually a type change that could not read them */
  blanked: { column: string; count: number; examples: string[] }[];
  /** true when only the first rows were compared */
  partial: boolean;
}

const ROW_SHAPE: QueryStep['kind'][] = ['filterRows', 'sort', 'keepTop', 'removeTop', 'promoteHeaders', 'removeDuplicates', 'removeBlankRows', 'groupBy', 'pivot', 'unpivot', 'unpivotOthers', 'merge', 'append',
  'removeErrors', 'keepDuplicates', 'keepBottom', 'removeBottom', 'keepRange', 'reverseRows', 'transpose'];

/** What a step did: rows in and out, columns added and removed, and cells changed or blanked. */
export function stepImpact(before: Frame, after: Frame, step?: QueryStep, maxRows = 200_000): StepImpact {
  const lc = (s: string) => s.toLowerCase();
  const beforeNames = new Set(before.headers.map(lc));
  const afterNames = new Set(after.headers.map(lc));
  const added = after.headers.filter(h => !beforeNames.has(lc(h)));
  const removed = before.headers.filter(h => !afterNames.has(lc(h)));
  const res: StepImpact = { rowsBefore: before.rows.length, rowsAfter: after.rows.length, added, removed, changed: 0, blanked: [], partial: false };
  // cell by cell only when row k before is row k after
  if (before.rows.length !== after.rows.length || (step && ROW_SHAPE.includes(step.kind)) || (step?.kind === 'splitColumn' && step.into === 'rows')) return res;
  const n = Math.min(before.rows.length, maxRows);
  res.partial = n < before.rows.length;
  for (const h of after.headers) {
    const bi = colIndex(before, h), ai = colIndex(after, h);
    if (bi < 0 || ai < 0) continue;
    let blank = 0;
    const examples: string[] = [];
    for (let r = 0; r < n; r++) {
      const x = before.rows[r][bi] ?? null, y = after.rows[r][ai] ?? null;
      if (x === y) continue;
      res.changed++;
      if (!isBlankValue(x) && isBlankValue(y)) { blank++; if (examples.length < 3 && !examples.includes(String(x))) examples.push(String(x)); }
    }
    if (blank) res.blanked.push({ column: after.headers[ai], count: blank, examples });
  }
  return res;
}

const plural = (n: number, one: string, many = `${one}s`) => `${n.toLocaleString()} ${n === 1 ? one : many}`;

/** The impact in one short line, e.g. "1,000 → 940 rows (60 removed) · 2 columns added". */
export function describeImpact(i: StepImpact): string {
  const parts: string[] = [];
  if (i.rowsAfter !== i.rowsBefore) parts.push(`${i.rowsBefore.toLocaleString()} → ${i.rowsAfter.toLocaleString()} rows (${i.rowsAfter < i.rowsBefore ? `${(i.rowsBefore - i.rowsAfter).toLocaleString()} removed` : `${(i.rowsAfter - i.rowsBefore).toLocaleString()} added`})`);
  else parts.push(`${plural(i.rowsAfter, 'row')}, none removed`);
  if (i.added.length) parts.push(`${plural(i.added.length, 'column')} added`);
  if (i.removed.length) parts.push(`${plural(i.removed.length, 'column')} removed`);
  if (i.changed) parts.push(`${plural(i.changed, 'cell')} changed${i.partial ? ' in the first rows' : ''}`);
  return parts.join(' · ');
}

/** A warning when a step turned values into blanks, with examples; null when it did not. */
export function blankedWarning(i: StepImpact): string | null {
  if (!i.blanked.length) return null;
  return i.blanked.map(b => `${plural(b.count, 'value')} in ${b.column} became blank${b.examples.length ? ` (for example ${b.examples.map(e => `"${e}"`).join(', ')})` : ''}`).join('; ') + '. Check the type or the step settings.';
}
