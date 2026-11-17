// Answering at the level the question needs. "Sales by product category" when the sales figure
// sits on Orders and the category on Products: an analyst would not give up, and would not hand
// every order's whole amount to each category in it either. They would use the order lines, which
// name the product: the lines' own amount when the lines have the same column, and the number of
// different orders on the lines when the question counts orders. Only when the lines have no
// such figure is the order's amount counted under each category it touches (and that is said).

import type { Model } from '../model';
import type { FieldRef } from '../types';
import type { Plan } from './read';
import { findBridge, unreachedTables } from '../bridge';
import { isRowCount } from './records';
import { mainProfile, salesLike } from './read';

const squash = (s: string) => s.toLowerCase().replace(/[^a-z0-9]+/g, '');

export interface Reach { plan: Plan; /** what was changed, said plainly */ note?: string; /** the numbers go through a table that points at both */ bridged?: boolean }

/** The plan, with each number moved to the table that reaches every group and filter, where it can be. */
export function reachPlan(p: Plan, model: Model): Reach {
  const dims = p.dim ? [p.dim] : [];
  let note: string | undefined;
  let bridged = false, overlaps = false;
  const nm = (id?: string) => (id ? model.table(id)?.name ?? id : '');
  const values = p.values.map((v): FieldRef => {
    const m = v.measure ? model.measure(v.measure) : undefined;
    const table = v.table ?? (m && isRowCount(model, v.measure!) ? m.tableId : undefined);
    if (!table) return v;
    const others = unreachedTables(model, table, dims, p.filters);
    if (!others.length) return v;
    const br = findBridge(model, table, [...dims.map(d => d.table ?? ''), ...others]);
    if (!br) return v;
    const link = br.meet === table ? model.wb.relationships.find(r => r.active && r.fromTable === br.table && r.toTable === table) : undefined;
    const prof = mainProfile(model, table);
    // only a count of the rows themselves (a row count, or a count of the key the lines name) moves
    // to the different keys on the lines; a count of another column ("count gift messages") keeps its
    // column and its blank handling, and is worked out through the lines as it is
    const keyCol = !!v.column && (prof?.idCol?.name === v.column || squash(link?.toColumn ?? '') === squash(v.column) || prof?.countCol?.name === v.column);
    const counts = (m && isRowCount(model, v.measure!)) || ((v.agg === 'count' || v.agg === 'countDistinct') && keyCol);
    if (counts && link) {
      note = `${nm(table)} and ${others.map(nm).join(' and ')} are linked through ${nm(br.table)}, so I counted the different ${link.fromColumn} values there (one ${link.fromColumn} can be under more than one group).`;
      overlaps = true;
      return { table: br.table, column: link.fromColumn, agg: 'countDistinct', label: v.label ?? (m ? m.name : model.fieldLabel(v)) };
    }
    if (v.column && v.agg !== 'avg' && v.agg !== 'median' && br.meet === table) {
      const ds = model.dataset(br.table);
      const same = ds?.headers.find((h, i) => squash(h) === squash(v.column!) && ds.types[i] === 'number');
      if (same) {
        note = `${v.column} is on each ${nm(br.table)} row too, and only ${nm(br.table)} reaches ${others.map(nm).join(' and ')}, so I added it up there.`;
        return { ...v, table: br.table, column: same };
      }
    }
    // "best selling" with no sales heading named: the lines' own sales value, when they have one
    if (p.soldGuess && br.meet === table && v.agg !== 'avg') {
      const ds = model.dataset(br.table);
      const nums = ds ? ds.headers.filter((h, i) => ds.types[i] === 'number') : [];
      const sold = salesLike(nums);
      if (sold) {
        note = `"Selling" was read as ${sold} on ${nm(br.table)}, the table that reaches ${others.map(nm).join(' and ')}, so each sale counts once under its own group.`;
        return { table: br.table, column: sold, agg: 'sum' };
      }
    }
    bridged = true;
    return v;
  });
  return { plan: { ...p, values, table: values[0]?.table ?? p.table, ...(overlaps || bridged ? { overlaps: true } : {}) }, note, bridged };
}
