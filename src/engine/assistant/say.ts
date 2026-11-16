// Numbers and lists written the way a person would say them in an answer: the column's own
// format (currency, percent), large values with separators, shares as percentages, and lists
// joined with commas and "and". No long dashes anywhere, so answers never read as machine text.

import type { FieldRef, Value } from '../types';
import type { Model } from '../model';
import { formatValue } from '../format';
import { profileWorkbook, type ColumnProfile } from '../understand';

/** The profile of the column behind a value field (for its kind: money, percent, rate). */
export function profileOf(model: Model, f: FieldRef): ColumnProfile | undefined {
  let table = f.table, column = f.column;
  if (f.measure) {
    const simple = model.measure(f.measure) ? model.simpleMeasure(model.measure(f.measure)!) : null;
    table = simple?.table; column = simple?.column;
  }
  if (!table || !column) return undefined;
  return profileWorkbook(model).find(p => p.table.id === table)?.columns.find(c => c.name.toLowerCase() === column!.toLowerCase());
}

const plain = (x: number) => {
  const a = Math.abs(x);
  return x.toLocaleString('en-US', { maximumFractionDigits: a >= 1000 ? 0 : a >= 1 ? 2 : 3 });
};

/** A value of a field, in the field's own format when it has one. */
export function fmt(model: Model, f: FieldRef, v: Value | number): string {
  if (v === null || v === undefined) return 'blank';
  if (typeof v !== 'number') return typeof v === 'object' && 'code' in v ? v.code : String(v);
  if (f.agg === 'count' || f.agg === 'countDistinct') return Math.round(v).toLocaleString('en-US');
  const code = model.fieldFormat(f);
  if (code && code !== 'General') {
    const out = formatValue(v, code).text;
    if (out && !/^#+$/.test(out)) return out.trim();
  }
  const p = profileOf(model, f);
  // a rate or discount stored as 0.14 reads as 14%
  if (p && (p.kind === 'percent' || ((p.kind === 'rate' || /discount|rate|margin|percent|pct|share|ratio|growth/i.test(p.name)) && (p.max ?? 2) <= 1 && (p.min ?? -2) >= -1)) && Math.abs(v) <= 1.5) return pct(v);
  return plain(v);
}

/** 0.1234 → "12.3%" */
export function pct(x: number, digits = 1): string {
  const s = (x * 100).toFixed(Math.abs(x) >= 0.1 || digits === 0 ? digits : digits + 1);
  return `${s.replace(/\.0+$/, '')}%`;
}

/** 12642501 → "12.6 million"; for sentences where an exact figure would get in the way. */
export function roughly(x: number): string {
  const a = Math.abs(x);
  if (a >= 1e9) return `${(x / 1e9).toFixed(1).replace(/\.0$/, '')} billion`;
  if (a >= 1e6) return `${(x / 1e6).toFixed(1).replace(/\.0$/, '')} million`;
  if (a >= 1e4) return `${Math.round(x / 1e3).toLocaleString('en-US')} thousand`;
  return plain(x);
}

/** ["a", "b", "c"] → "a, b and c" */
export function list(items: string[], word = 'and'): string {
  const xs = items.filter(Boolean);
  if (xs.length <= 1) return xs[0] ?? '';
  return `${xs.slice(0, -1).join(', ')} ${word} ${xs[xs.length - 1]}`;
}

/** "up 12.3%" / "down 4%" / "flat" */
export function change(from: number, to: number): string {
  if (!from) return to ? (to > 0 ? 'up from nothing' : 'down from nothing') : 'unchanged';
  const d = (to - from) / Math.abs(from);
  if (Math.abs(d) < 0.0005) return 'flat';
  return `${d > 0 ? 'up' : 'down'} ${pct(Math.abs(d))}`;
}

/** "times" for ratios: 2 → "twice", 3.4 → "3.4 times" */
export function times(r: number): string {
  if (r >= 1.9 && r < 2.1) return 'about twice';
  if (r >= 2.9 && r < 3.1) return 'about three times';
  return `${r >= 10 ? Math.round(r) : r.toFixed(1)} times`;
}

/** Capitalise the first letter. */
export const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);

/** Remove long dashes from any text that reaches the person (house style). */
export function tidy(s: string): string {
  return s.replace(new RegExp(`\\s*[${String.fromCharCode(8211, 8212)}]\\s*`, 'g'), ', ').replace(/\s+([,.])(?![\w#+])/g, '$1').replace(/\.\./g, '.');
}

/** A field's label in a sentence: "Total Sales", "average Discount". */
export function labelOf(model: Model, f: FieldRef): string {
  if (f.label) return f.label;
  if (f.measure) return model.fieldLabel(f);
  const c = (f.column ?? '').trim();
  switch (f.agg) {
    case 'avg': return `average ${c}`;
    case 'count': return `number of ${c.toLowerCase().endsWith('s') ? c : c + ' entries'}`;
    case 'countDistinct': return `number of different ${c}`;
    case 'min': return `lowest ${c}`;
    case 'max': return `highest ${c}`;
    case 'median': return `median ${c}`;
    default: return `total ${c}`;
  }
}

/** What rows an answer covers, as words: "for Pune", "in 2024", "excluding QE++", "where Bill Rate is above 50". */
export function sayScope(scope: string[]): string {
  if (!scope.length) return '';
  // the same condition read twice (as a value and as a sentence condition) is said once
  const parts = [...new Set(scope.map(s => (/^(in|for|with|where) /.test(s) ? s : /^not /.test(s) ? `excluding ${s.slice(4)}` : `for ${s}`)))];
  // "where Skills includes Java and Selenium", not "where Skills includes Java, and Skills includes Selenium"
  const merged: string[] = [];
  for (const x of parts) {
    const prev = merged[merged.length - 1];
    const m = /^where (.+? (?:includes|is)) (.+)$/.exec(x), pm = prev && /^where (.+? (?:includes|is)) (.+)$/.exec(prev);
    if (m && pm && m[1] === pm[1] && / includes$/.test(m[1])) { merged[merged.length - 1] = `${prev} and ${m[2]}`; continue; }
    merged.push(x);
  }
  return ' ' + merged.map((x, i) => (i && /^where /.test(x) && /^where /.test(merged[i - 1]) ? x.replace(/^where /, 'and ') : x)).reduce((a, x, i) => (i === 0 ? x : /^and /.test(x) ? `${a} ${x}` : `${a}, ${x}`), '');
}

/** "Seller_Name" said the way a person would: "seller"; "ProductCategory" as "product category". */
export function friendlyLabel(label: string): string {
  const w = label.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_]+/g, ' ').replace(/\s+/g, ' ').trim();
  const parts = w.split(' ');
  if (parts.length > 1 && /^names?$/i.test(parts[parts.length - 1])) parts.pop();
  const out = parts.join(' ');
  return /[A-Z]{2}/.test(out) ? out : out.charAt(0).toUpperCase() + out.slice(1).toLowerCase();
}

