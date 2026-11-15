// What a reworded question taught: when Ask could not read a question and the helper (Gemini, seeing only
// the sentence and the column names) reworded it into one Ask answered, the pair is kept with each column
// name as a slot. The next question of the same shape, on this data or any other, is reworded from memory
// and answered at once, without asking Gemini again: "whats the gmv by cat" taught on one sheet also
// serves "whats the gmv by region". Nothing from the rows is kept, only the sentences and headings.

import { readRequest } from './learn';
import type { BrainSchema, SchemaColumn } from './plan';

export interface Rephrase {
  /** the question in its plain form, with {c1}, {c2}… for the columns it named */
  pattern: string;
  /** the type of each {cN} column */
  slots: SchemaColumn['type'][];
  /** the reworded question that was answered, with the same slots */
  template: string;
  /** how many times it answered a question */
  uses: number;
  learnedAt: string;
}

const norm = (s: string) => s.toLowerCase().replace(/\s+/g, ' ').trim();

/** Turns a question and its answered rewording into a memory entry, or null when the rewording names nothing new. */
export function toRephrase(asked: string, reworded: string, schema: BrainSchema, now = new Date()): Rephrase | null {
  const a = readRequest(asked, schema);
  const r = readRequest(reworded, schema);
  if (!a.text || !r.text || norm(a.text) === norm(r.text)) return null;
  // the rewording's columns written as the question's slots; a column the question never named stays by name
  let template = r.text;
  r.cols.forEach((c, i) => {
    const k = a.cols.findIndex(x => x.name.toLowerCase() === c.name.toLowerCase());
    template = template.split(`{c${i + 1}}`).join(k >= 0 ? `\u0001${k + 1}\u0002` : c.name);
  });
  template = template.replace(/\u0001(\d+)\u0002/g, '{c$1}');
  return { pattern: norm(a.text), slots: a.cols.map(c => c.type), template, uses: 0, learnedAt: now.toISOString() };
}

/** The remembered rewording for a question, with this data's column names put back, or null. */
export function recallRephrase(asked: string, schema: BrainSchema, memory: readonly Rephrase[]): string | null {
  const a = readRequest(asked, schema);
  const key = norm(a.text);
  const hit = memory.find(m => m.pattern === key && m.slots.length === a.cols.length && m.slots.every((t, i) => t === a.cols[i].type));
  if (!hit) return null;
  const out = hit.template.replace(/\{c(\d+)\}/g, (_m, i) => a.cols[Number(i) - 1]?.name ?? '');
  // a column the rewording named by its own heading must be on this data too
  const names = new Set(schema.tables.flatMap(t => t.columns.map(c => c.name.toLowerCase())));
  const literalCols = readRequest(hit.template, schema).cols;
  if (literalCols.some(c => !names.has(c.name.toLowerCase()))) return null;
  return out.trim() || null;
}

/** Adds or refreshes an entry; the newest and most used are kept first, at most `cap`. */
export function mergeRephrase(memory: readonly Rephrase[], e: Rephrase, cap = 400): Rephrase[] {
  const rest = memory.filter(m => !(m.pattern === e.pattern && m.slots.join() === e.slots.join()));
  return [e, ...rest].slice(0, cap);
}
