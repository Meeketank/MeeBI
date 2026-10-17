// The words of the open workbook: sheet and column names, the values in its
// text columns and the everyday words for what each column means. Questions are
// spell-checked against these first, so "indstry" finds the Industry column and
// "infosis" finds Infosys. Cached per calculation, like the data profiles.

import type { Model } from './model';
import type { Workbook } from './types';
import { profileWorkbook } from './understand';
import { SYNONYMS, conceptsOfName } from './analyst/frame';
import { tidyQuestion, wordsOf, type Tidied } from './english';

const cache = new WeakMap<Workbook, { gen: number; words: Set<string> }>();

/** Every word the open data uses, lower case. */
export function domainWords(model: Model): Set<string> {
  const hit = cache.get(model.wb);
  if (hit && hit.gen === model.engine.generation) return hit.words;
  const words = new Set<string>();
  const add = (s: string) => { for (const w of wordsOf(s)) if (w.length >= 2 && !/^\d+$/.test(w)) words.add(w); };
  for (const sh of model.wb.sheets) add(sh.name);
  for (const m of model.wb.measures) add(m.name);
  for (const p of profileWorkbook(model)) {
    add(p.table.name);
    add(p.subject.one); add(p.subject.many);
    if (p.table.big) for (const c of p.table.big.columns) add(c.name);
    const ds = model.dataset(p.table.id);
    if (!ds) continue;
    p.columns.forEach((c, i) => {
      add(c.name);
      for (const k of conceptsOfName(c.name)) for (const syn of SYNONYMS[k] ?? []) add(syn);
      // names of things (companies, cities, products) are words people type
      if (ds.types[i] !== 'text' || c.role === 'text' || c.role === 'empty') return;
      const seen = new Set<string>();
      for (const v of ds.cols[i]) {
        if (typeof v !== 'string' || seen.has(v)) continue;
        seen.add(v);
        if (seen.size > 400) break;
        add(v);
        // "HR" for Human Resources, "R&D" for Research & Development
        const ini = initialsOf(v);
        if (ini && c.role === 'category') words.add(ini);
      }
    });
  }
  cache.set(model.wb, { gen: model.engine.generation, words });
  return words;
}

/** The initials of a name of two or more words ("Human Resources" → hr, "Research & Development" → rd). */
export function initialsOf(v: string): string | null {
  const w = wordsOf(v).filter(x => !/^(of|the|and|for|in|on|at|to|a|an)$/.test(x) && /^[a-z]/.test(x));
  return w.length >= 2 && w.length <= 5 ? w.map(x => x[0]).join('') : null;
}

/** A question tidied and spell-checked against the open data (see tidyQuestion). */
export function readQuestion(sentence: string, model: Model): Tidied {
  return tidyQuestion(sentence, domainWords(model));
}
