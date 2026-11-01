// Data Doctor: scans every table for common data problems and describes the
// fix for each — extra spaces, numbers or dates stored as text, the same value
// spelled differently, duplicate rows, empty rows and gaps in category columns.

import type { Workbook, RecipeStep } from './types';
import type { Model } from './model';
import { parseInput } from './values';

export interface DoctorIssue {
  id: string;
  tableId: string;
  table: string;
  column?: string;
  kind: 'spaces' | 'numberText' | 'dateText' | 'variants' | 'duplicates' | 'blankRows' | 'gaps';
  title: string;
  detail: string;
  count: number;
  severity: 'high' | 'medium' | 'low';
  fix: RecipeStep;
  fixLabel: string;
}

/** Most common spelling; ties go to the properly capitalised one ("South" over "south"/"SOUTH"). */
export function bestSpelling(g: Map<string, number>): string {
  const nice = (v: string) => (/^[A-Z]/.test(v) ? 2 : 0) + (v !== v.toUpperCase() ? 1 : 0);
  return [...g.entries()].sort((a, b) => b[1] - a[1] || nice(b[0].trim()) - nice(a[0].trim()))[0][0].replace(/\s+/g, ' ').trim();
}

const NUMERIC_TEXT = /^\s*[-+(]?[₹$€£¥]?\s*[\d,]*\.?\d+\s*%?\)?\s*$/;

export function diagnose(wb: Workbook, model: Model): DoctorIssue[] {
  const out: DoctorIssue[] = [];
  let n = 0;
  const id = () => `dr${n++}`;
  for (const t of wb.tables) {
    // a big table's sheet holds only a preview, so its counts and fixes would be wrong; its own
    // column tools in the Data tab run on every row instead
    if (t.big) continue;
    // a report laid out for reading keeps its layout: its blank lines and totals are part of it
    if (t.readAs) continue;
    const ds = model.dataset(t.id);
    if (!ds || !ds.rowCount) continue;
    const rows = ds.rowCount;
    ds.headers.forEach((h, i) => {
      // what the sheet holds: a column analysis reads as numbers or dates may still be text worth converting
      const raw = ds.inferred?.[i]?.raw;
      const col = raw ?? ds.cols[i];
      // each distinct text is checked once and counted by how often it appears (fast on big tables)
      const counts = new Map<string, number>();
      let textCount = 0;
      for (const v of col) if (typeof v === 'string' && v !== '') { counts.set(v, (counts.get(v) ?? 0) + 1); textCount++; }
      const distinct = [...counts.keys()];
      const countWhere = (test: (v: string) => boolean) => { let k = 0; for (const [v, c] of counts) if (test(v)) k += c; return k; };
      // extra spaces
      const spaced = countWhere(v => v !== v.replace(/\s+/g, ' ').trim());
      if (spaced) out.push({ id: id(), tableId: t.id, table: t.name, column: h, kind: 'spaces', count: spaced, severity: spaced / rows > 0.05 ? 'medium' : 'low',
        title: `${spaced.toLocaleString()} values in ${h} have extra spaces`, detail: 'Hidden spaces make "North" and "North " count as different values in filters and totals.', fix: { kind: 'transform', column: h, op: 'trim' }, fixLabel: 'Trim spaces' });
      // numbers stored as text
      const numText = countWhere(v => NUMERIC_TEXT.test(v));
      if (numText && numText >= textCount * 0.8 && numText >= 2) out.push({ id: id(), tableId: t.id, table: t.name, column: h, kind: 'numberText', count: numText, severity: 'high',
        title: `${h} holds numbers stored as text`, detail: `${numText.toLocaleString()} values like "${distinct.find(v => NUMERIC_TEXT.test(v))}" can't be summed or charted until converted.`, fix: { kind: 'transform', column: h, op: 'toNumber' }, fixLabel: 'Convert to numbers' });
      // dates stored as text (a sample of distinct values first, so a column of names is ruled out quickly)
      else if (textCount >= 2 && (raw || ds.types[i] !== 'date')) {
        const looksDate = (v: string) => /\d/.test(v) && /[-/.\s]/.test(v) && typeof parseInput(v, wb.settings.dateOrder).value === 'number' && !NUMERIC_TEXT.test(v);
        const sample = distinct.slice(0, 50);
        if (sample.filter(looksDate).length >= sample.length * 0.5) {
          const dateText = countWhere(looksDate);
          if (dateText >= textCount * 0.8) out.push({ id: id(), tableId: t.id, table: t.name, column: h, kind: 'dateText', count: dateText, severity: 'high',
            title: `${h} holds dates stored as text`, detail: `Values like "${distinct[0]}" are text, so they can't be grouped by month or year.`, fix: { kind: 'transform', column: h, op: 'toDate' }, fixLabel: 'Convert to dates' });
        }
      }
      // the same value spelled differently (case / spacing)
      if (ds.types[i] === 'text' || raw) {
        const groups = new Map<string, Map<string, number>>();
        for (const [v, c] of counts) { const k = v.replace(/\s+/g, ' ').trim().toLowerCase(); const g = groups.get(k) ?? new Map(); g.set(v, (g.get(v) ?? 0) + c); groups.set(k, g); }
        if (groups.size <= 500) {
          const map: Record<string, string> = {};
          let affected = 0, examples: string[] = [];
          for (const g of groups.values()) {
            if (g.size < 2) continue;
            const best = bestSpelling(g);
            for (const [v, c] of g) if (v !== best) { map[v] = best; affected += c; }
            if (examples.length < 3) examples.push([...g.keys()].map(x => `"${x}"`).join(' / '));
          }
          if (affected) out.push({ id: id(), tableId: t.id, table: t.name, column: h, kind: 'variants', count: affected, severity: 'medium',
            title: `${h} has the same values spelled differently`, detail: `${examples.join('; ')}. They are counted separately. Fix uses the most common spelling.`, fix: { kind: 'unify', column: h, map, auto: true }, fixLabel: 'Unify spellings' });
        }
      }
      // gaps in a category column that look like merged/"fill down" blocks
      if (ds.types[i] === 'text') {
        const blanks = col.filter(v => v === null || v === '').length;
        if (blanks >= 3 && blanks < rows * 0.9 && (col[0] !== null && col[0] !== '')) {
          let runs = 0; for (let r = 1; r < rows; r++) if ((col[r] === null || col[r] === '') && col[r - 1] !== null && col[r - 1] !== '') runs++;
          if (runs >= 2 && blanks / runs >= 1) out.push({ id: id(), tableId: t.id, table: t.name, column: h, kind: 'gaps', count: blanks, severity: 'low',
            title: `${blanks.toLocaleString()} blank cells in ${h}`, detail: 'They look like grouped rows where the value is written only once. Fill down copies the value above into each blank.', fix: { kind: 'transform', column: h, op: 'fillDown' }, fixLabel: 'Fill down' });
        }
      }
    });
    // duplicate and blank rows
    const seen = new Set<string>();
    let dups = 0, blankRows = 0;
    for (let r = 0; r < rows; r++) {
      const vals = ds.cols.map(c => c[r]);
      if (vals.every(v => v === null || v === '')) { blankRows++; continue; }
      const k = JSON.stringify(vals.map(v => (typeof v === 'string' ? v.trim().toLowerCase() : v)));
      if (seen.has(k)) dups++; else seen.add(k);
    }
    if (dups) out.push({ id: id(), tableId: t.id, table: t.name, kind: 'duplicates', count: dups, severity: 'high',
      title: `${dups.toLocaleString()} duplicate row${dups > 1 ? 's' : ''} in ${t.name}`, detail: 'Identical rows are counted twice in every total. Removing keeps the first of each.', fix: { kind: 'dedupe' }, fixLabel: 'Remove duplicates' });
    if (blankRows) out.push({ id: id(), tableId: t.id, table: t.name, kind: 'blankRows', count: blankRows, severity: 'low',
      title: `${blankRows} empty row${blankRows > 1 ? 's' : ''} inside ${t.name}`, detail: 'Empty rows show up as "(Blank)" in charts and slicers.', fix: { kind: 'dropBlankRows' }, fixLabel: 'Remove empty rows' });
  }
  const rank = { high: 0, medium: 1, low: 2 };
  return out.sort((a, b) => rank[a.severity] - rank[b.severity] || b.count - a.count);
}

/** The order to apply fixes in: clean text first, then types, spellings, gaps and rows. */
export function fixOrder(issues: DoctorIssue[]): DoctorIssue[] {
  const order: DoctorIssue['kind'][] = ['spaces', 'numberText', 'dateText', 'variants', 'gaps', 'blankRows', 'duplicates'];
  return [...issues].sort((a, b) => order.indexOf(a.kind) - order.indexOf(b.kind));
}
