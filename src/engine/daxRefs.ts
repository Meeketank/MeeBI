// What a DAX formula refers to, read from its tokens rather than from loose text matching:
// the tables ('Orders', Orders), the columns (Orders[Sales]) and the measures ([Total Sales]).
// Used to order measures by what they depend on, to find references that do not exist, to find
// circular definitions, and to carry a rename of a table or a column into every formula.

import { daxTokens, type DaxToken } from './dax';

export interface DaxRefs {
  tables: string[];
  columns: { table: string; column: string }[];
  /** [Name] with no table in front: a measure (or, inside a row context, a column of the same table) */
  measures: string[];
}

const unquoteTable = (s: string) => s.replace(/^'|'$/g, '').replace(/''/g, "'");
const unbracket = (s: string) => s.replace(/^\[|\]$/g, '').replace(/\]\]/g, ']');
const meaningful = (t: DaxToken) => t.k !== 'ws' && t.k !== 'comment';

/** The tables, columns and measures a formula names. */
export function daxRefs(src: string): DaxRefs {
  const toks = daxTokens(src).filter(meaningful);
  const tables = new Set<string>();
  const columns: DaxRefs['columns'] = [];
  const measures = new Set<string>();
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i];
    if (t.k === 'table') {
      const name = unquoteTable(t.s);
      tables.add(name);
      const next = toks[i + 1];
      if (next && next.k === 'column') { columns.push({ table: name, column: unbracket(next.s) }); i++; }
    } else if (t.k === 'measure') measures.add(unbracket(t.s));
    else if (t.k === 'text' && toks[i - 1]?.s === '(' && /^[A-Za-z_][\w]*$/.test(t.s)) {
      // COUNTROWS ( Orders ), ALL ( Orders ): a bare table name as an argument
      tables.add(t.s);
    }
  }
  return { tables: [...tables], columns, measures: [...measures] };
}

/** Problems with the shape of a formula: brackets that do not close, quotes left open, nothing to work out. */
export function daxShapeProblems(src: string): string[] {
  const out: string[] = [];
  const body = src.replace(/^\s*=\s*/, '').trim();
  if (!body) return ['the formula is empty'];
  const toks = daxTokens(body);
  if (toks.some(t => t.k === 'paren' && t.bad)) out.push('a bracket ( ) is not closed or not opened');
  if (toks.some(t => t.k === 'string' && (t.s.length < 2 || !t.s.endsWith('"')))) out.push('a text in "quotes" is not closed');
  if (toks.some(t => (t.k === 'measure' || t.k === 'column') && !t.s.endsWith(']'))) out.push('a [name] is not closed with ]');
  if (toks.some(t => t.k === 'table' && t.s.startsWith("'") && !/'$/.test(t.s))) out.push("a 'table name' is not closed with '");
  return out;
}

const needsQuotes = (name: string) => !/^[A-Za-z_][A-Za-z0-9_]*$/.test(name);
const tableText = (name: string) => (needsQuotes(name) ? `'${name.replace(/'/g, "''")}'` : name);

/** A formula with every reference to table `from` pointed at table `to`. */
export function renameTableInDax(src: string, from: string, to: string): string {
  const low = from.toLowerCase();
  const toks = daxTokens(src);
  let changed = false;
  const out = toks.map((t, i) => {
    if (t.k === 'table' && unquoteTable(t.s).toLowerCase() === low) { changed = true; return tableText(to); }
    // COUNTROWS ( Orders ): a bare name right after a bracket
    if (t.k === 'text' && t.s.toLowerCase() === low) {
      const prev = toks.slice(0, i).reverse().find(meaningful);
      if (prev?.s === '(' || prev?.s === ',') { changed = true; return tableText(to); }
    }
    return t.s;
  });
  return changed ? out.join('') : src;
}

/** A formula with Table[from] changed to Table[to] for the one table named. */
export function renameColumnInDax(src: string, table: string, from: string, to: string): string {
  const lowT = table.toLowerCase(), lowC = from.toLowerCase();
  const toks = daxTokens(src);
  let changed = false;
  let lastTable: string | null = null;
  const out = toks.map(t => {
    if (t.k === 'table') { lastTable = unquoteTable(t.s).toLowerCase(); return t.s; }
    if (t.k === 'column') {
      const hit = lastTable === lowT && unbracket(t.s).toLowerCase() === lowC;
      lastTable = null;
      if (hit) { changed = true; return `[${to.replace(/\]/g, ']]')}]`; }
      return t.s;
    }
    if (t.k !== 'ws') lastTable = null;
    return t.s;
  });
  return changed ? out.join('') : src;
}

export interface DepNode { name: string; formula: string }
export interface DepOrder {
  /** names in an order where each comes after everything it uses */
  order: string[];
  /** names caught in a loop of definitions (A uses B, B uses A) */
  cycles: string[][];
  /** for each name, the [measures] it uses that are neither in the set nor already in the model */
  missing: Map<string, string[]>;
  /** for each name, the names of the set it uses */
  uses: Map<string, string[]>;
}

/**
 * Order a set of measure definitions so prerequisites come first. `known` are measures that already
 * exist in the model (they count as available). Columns written as [Name] inside a row context are
 * passed in `columnNames` so they are not taken for missing measures.
 */
export function orderByDependencies(nodes: DepNode[], known: string[], columnNames: string[] = []): DepOrder {
  const byLow = new Map(nodes.map(n => [n.name.toLowerCase(), n]));
  const knownLow = new Set(known.map(k => k.toLowerCase()));
  const colLow = new Set(columnNames.map(c => c.toLowerCase()));
  const uses = new Map<string, string[]>();
  const missing = new Map<string, string[]>();
  for (const n of nodes) {
    const refs = daxRefs(n.formula).measures;
    const inSet = refs.filter(r => byLow.has(r.toLowerCase()) && r.toLowerCase() !== n.name.toLowerCase()).map(r => byLow.get(r.toLowerCase())!.name);
    const self = refs.some(r => r.toLowerCase() === n.name.toLowerCase());
    uses.set(n.name, [...new Set(self ? [...inSet, n.name] : inSet)]);
    const gone = refs.filter(r => !byLow.has(r.toLowerCase()) && !knownLow.has(r.toLowerCase()) && !colLow.has(r.toLowerCase()));
    if (gone.length) missing.set(n.name, [...new Set(gone)]);
  }
  // depth-first, finding loops on the way
  const state = new Map<string, 0 | 1 | 2>();
  const order: string[] = [];
  const cycles: string[][] = [];
  const stack: string[] = [];
  const visit = (name: string) => {
    const s = state.get(name) ?? 0;
    if (s === 2) return;
    if (s === 1) {
      const from = stack.indexOf(name);
      const loop = stack.slice(from);
      if (!cycles.some(c => c.length === loop.length && c.every(x => loop.includes(x)))) cycles.push(loop);
      return;
    }
    state.set(name, 1);
    stack.push(name);
    for (const u of uses.get(name) ?? []) visit(u);
    stack.pop();
    state.set(name, 2);
    order.push(name);
  };
  for (const n of nodes) visit(n.name);
  return { order, cycles, missing, uses };
}
