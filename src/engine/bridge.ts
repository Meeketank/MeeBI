// Reaching a table the usual way cannot: through a table that points at both.
//
// Orders and Products are not linked to each other, but Order_Items points at both (each line
// names its order and its product). A person asked for "captured amount by product category"
// goes through the lines: an order counts under every category it has a line in. That is what
// Power BI does with a filter that flows both ways through the lines table, and what this does
// for any workbook: it finds the table that reaches the numbers' table and every grouping and
// filtering table by many-to-one links, and works the numbers out through it.

import type { Model } from './model';
import type { FieldRef, Relationship, VisualFilter } from './types';

export interface Bridge {
  /** the table that points at the groups (the order lines, the shipments) */
  table: string;
  /** where the bridge and the numbers' table meet: the numbers' table itself, or a table both point at (Orders for Reviews and Shipments) */
  meet: string;
  /** links from the bridge to the meeting table */
  hops: number;
}

/** Many-to-one steps from each table (one-to-one links work both ways), as the model follows them. */
function stepsFrom(model: Model): Map<string, string[]> {
  const out = new Map<string, string[]>();
  const add = (a: string, b: string) => { const l = out.get(a) ?? []; if (!l.includes(b)) l.push(b); out.set(a, l); };
  for (const r of model.wb.relationships as Relationship[]) {
    if (!r.active) continue;
    add(r.fromTable, r.toTable);
    if (r.cardinality === 'oneToOne') add(r.toTable, r.fromTable);
  }
  return out;
}

/** Many-to-one hops from `from` to every table it reaches. */
export function hopsFrom(model: Model, from: string): Map<string, number> {
  const steps = stepsFrom(model);
  const dist = new Map([[from, 0]]);
  const queue = [from];
  while (queue.length) {
    const t = queue.shift()!;
    for (const n of steps.get(t) ?? []) if (!dist.has(n)) { dist.set(n, dist.get(t)! + 1); queue.push(n); }
  }
  return dist;
}

/**
 * The table to go through so that `target` (where the numbers are) and every table in `need`
 * (groups and filters) can be reached, or null when none does. The closest one wins (fewest links
 * in all); a tie goes to the one with more rows, which covers more of the data (the order lines,
 * not the returned lines).
 */
export function findBridge(model: Model, target: string, need: string[]): Bridge | null {
  const want = [...new Set(need.filter(t => t && t !== target))];
  if (!want.length) return null;
  const fromTarget = hopsFrom(model, target);
  let best: { table: string; meet: string; cost: number; rows: number; hops: number } | null = null;
  for (const t of model.wb.tables) {
    if (t.id === target) continue;
    const d = hopsFrom(model, t.id);
    if (want.some(w => !d.has(w))) continue;
    const reach = want.reduce((s, w) => s + d.get(w)!, 0);
    const rows = model.dataset(t.id)?.rowCount ?? 0;
    // the bridge reaches the numbers' table itself, or both reach one table (Reviews and Shipments both name the order)
    for (const [meet, a] of d) {
      const b = fromTarget.get(meet);
      if (b === undefined || want.includes(meet)) continue;
      const cost = a + b * 2 + reach;
      if (!best || cost < best.cost || (cost === best.cost && rows > best.rows)) best = { table: t.id, meet, cost, rows, hops: a };
    }
  }
  return best && { table: best.table, meet: best.meet, hops: best.hops };
}

/** For each row of the bridge, the rows of the numbers' table it stands for (one when the bridge points at it). */
export function bridgeRows(model: Model, value: string, br: Bridge): ((r: number, each: (v: number) => void) => void) | null {
  const toMeet = model.rowMapper(br.table, br.meet);
  if (!toMeet) return null;
  if (br.meet === value) return (r, each) => { const v = toMeet(r); if (v >= 0) each(v); };
  const vToMeet = model.rowMapper(value, br.meet);
  const vds = model.dataset(value), mds = model.dataset(br.meet);
  if (!vToMeet || !vds || !mds) return null;
  // rows of the numbers' table under each meeting row, as one flat list
  const start = new Int32Array(mds.rowCount + 1);
  const at = new Int32Array(vds.rowCount);
  for (let v = 0; v < vds.rowCount; v++) { const m = vToMeet(v); at[v] = m; if (m >= 0) start[m + 1]++; }
  for (let i = 0; i < mds.rowCount; i++) start[i + 1] += start[i];
  const fill = start.slice(0, mds.rowCount), list = new Int32Array(start[mds.rowCount]);
  for (let v = 0; v < vds.rowCount; v++) if (at[v] >= 0) list[fill[at[v]]++] = v;
  return (r, each) => { const m = toMeet(r); if (m < 0) return; for (let i = start[m]; i < start[m + 1]; i++) each(list[i]); };
}

/** Tables a value's table cannot reach on its own but the question uses (groups and filters). */
export function unreachedTables(model: Model, from: string, dims: FieldRef[], filters: VisualFilter[]): string[] {
  const r = model.reachable(from);
  const out = new Set<string>();
  for (const d of dims) if (d.table && !r.has(d.table)) out.add(d.table);
  for (const f of filters) {
    const t = f.field.table;
    if (!t || t.startsWith('\u0000') || f.field.measure || f.field.agg) continue;
    if (!model.table(t)) continue;
    // a filter on a table that points at the numbers' table reaches it already (one side filters many)
    if (!r.has(t) && !model.reachable(t).has(from)) out.add(t);
  }
  return [...out];
}

/** The sentence that says how the numbers were matched. */
export function bridgeNote(model: Model, value: FieldRef, br: Bridge, others: string[]): string {
  const nm = (id: string) => model.table(id)?.name ?? id;
  const tv = nm(value.table ?? ''), tb = nm(br.table);
  if (br.meet !== value.table) {
    return `${model.fieldLabel(value)} is in ${tv} and ${others.map(nm).join(' and ')} is reached through ${tb}; both name the same ${singular(nm(br.meet))}, so each ${singular(tv)} counts under every ${others.length === 1 ? singular(nm(others[0])) : 'group'} of its ${singular(nm(br.meet))} (the groups can add up to more than the total).`;
  }
  const what = model.fieldLabel(value);
  const where = others.map(nm).join(' and ');
  return `${what} is in ${tv} and ${where} ${others.length > 1 ? 'are' : 'is'} reached through ${tb}, so each ${singular(tv)} counts under every ${others.length === 1 ? singular(nm(others[0])) : 'group'} it has ${article(singular(tb))} ${singular(tb)} in (the groups can add up to more than the total).`;
}

/** "a" or "an" for the word that follows. */
export function article(word: string): string {
  const w = word.trim().toLowerCase();
  if (/^(hour|honest|honou?r|heir)/.test(w)) return 'an';
  if (/^(uni|use|usu|uti|ure|eu|one|once)/.test(w)) return 'a';
  return /^[aeiou]/.test(w) ? 'an' : 'a';
}

function singular(name: string): string {
  const w = name.replace(/[_]+/g, ' ').trim().toLowerCase();
  if (/ies$/.test(w)) return w.slice(0, -3) + 'y';
  if (/(ss|us)$/.test(w)) return w;
  if (/s$/.test(w)) return w.slice(0, -1);
  return w;
}
