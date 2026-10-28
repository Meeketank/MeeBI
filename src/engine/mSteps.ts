// M written in the Advanced Editor, read back into MeeBI's own query steps
// where it can be. A step maps when it is, token for token, the M MeeBI
// writes for that step (so the query keeps the same meaning), plus a few
// common hand-written forms with the same meaning. Steps that don't map stay
// M and run through the M interpreter; they still show in Applied Steps.

import { parseM, tokenize, type Node, type Binding } from './mLang';
import { mStep, mSourceSteps, mName, type MContext } from './powerQueryM';
import { describeQueryStep, FILTER_OPS, type QueryStep, type FilterOp, type ColType, type TextOp, type NumberOp, type DatePart, type ExtractMode } from './pipeline';
import type { QuerySource } from './queries';
import type { Agg } from './types';

export interface MStepInfo {
  /** the step name in the let */
  name: string;
  /** what it does, in English */
  english: string;
  /** the M of the step */
  code: string;
}

export interface MappedQuery {
  source: QuerySource;
  steps: QueryStep[];
  /** how many let steps became MeeBI steps */
  mapped: number;
  /** let steps kept as M (the source) */
  kept: number;
}

const sameTokens = (a: string, b: string): boolean => {
  try {
    const x = tokenize(a), y = tokenize(b);
    return x.length === y.length && x.every((t, i) => t.k === y[i].k && t.v === y[i].v);
  } catch { return false; }
};

const calleeName = (n: Node): string | null => (n.t === 'call' && n.f.t === 'id' ? n.f.name : null);
const textLit = (n: Node | undefined): string | null => (n?.t === 'lit' && typeof n.v === 'string' ? n.v : null);
const numLit = (n: Node | undefined): number | null => (n?.t === 'lit' && typeof n.v === 'number' ? n.v : n?.t === 'un' && n.op === '-' && n.e.t === 'lit' && typeof n.e.v === 'number' ? -n.e.v : null);
const textList = (n: Node | undefined): string[] | null => {
  if (!n || n.t !== 'list') return null;
  const out: string[] = [];
  for (const it of n.items) { if ('range' in it) return null; const s = textLit(it); if (s === null) return null; out.push(s); }
  return out;
};
const listItems = (n: Node | undefined): Node[] | null => (n?.t === 'list' && n.items.every(i => !('range' in i)) ? (n.items as Node[]) : null);

function walk(n: Node, f: (n: Node) => void) {
  f(n);
  const kids: (Node | undefined | null)[] = [];
  switch (n.t) {
    case 'let': n.binds.forEach(b => kids.push(b.e)); kids.push(n.body); break;
    case 'if': kids.push(n.c, n.a, n.b); break;
    case 'fn': kids.push(n.body); break;
    case 'try': kids.push(n.e, n.otherwise, n.catchFn); break;
    case 'error': kids.push(n.e); break;
    case 'bin': kids.push(n.a, n.b); break;
    case 'un': kids.push(n.e); break;
    case 'list': n.items.forEach(i => ('range' in i ? kids.push(...i.range) : kids.push(i))); break;
    case 'rec': n.fields.forEach(x => kids.push(x.e)); break;
    case 'field': case 'proj': kids.push(n.e); break;
    case 'item': kids.push(n.e, n.key); break;
    case 'call': kids.push(n.f, ...n.args); break;
    case 'is': case 'as': kids.push(n.e); break;
  }
  for (const k of kids) if (k) walk(k, f);
}
const fieldsIn = (n: Node) => { const s = new Set<string>(); walk(n, x => { if (x.t === 'field') s.add(x.name); }); return [...s]; };
const literalsIn = (n: Node) => { const s: string[] = []; walk(n, x => { if (x.t === 'lit' && (typeof x.v === 'string' || typeof x.v === 'number') && !s.includes(String(x.v))) s.push(String(x.v)); if (x.t === 'un' && x.op === '-' && x.e.t === 'lit' && typeof x.e.v === 'number') s.push(String(-x.e.v)); }); return s; };

/** A custom-column M expression back in MeeBI's custom column syntax ([A] * [B]). */
function toCustomExpr(n: Node): string | null {
  const prec: Record<string, number> = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
  const go = (x: Node, parent: number): string | null => {
    if (x.t === 'field' && !x.e) return `[${x.name}]`;
    if (x.t === 'lit' && typeof x.v === 'number') return String(x.v);
    if (x.t === 'lit' && typeof x.v === 'string') return `"${x.v.replace(/"/g, '""')}"`;
    if (x.t === 'call' && calleeName(x) === 'Text.From' && x.args.length === 1) return go(x.args[0], parent);
    if (x.t === 'un' && x.op === '-') { const e = go(x.e, 6); return e === null ? null : `-${e}`; }
    let op: string, a: Node, b: Node;
    if (x.t === 'bin' && prec[x.op]) { op = x.op; a = x.a; b = x.b; }
    else if (x.t === 'call' && calleeName(x) === 'Number.Power' && x.args.length === 2) { op = '^'; a = x.args[0]; b = x.args[1]; }
    else return null;
    const p = prec[op];
    const l = go(a, p), r = go(b, p + 1);
    if (l === null || r === null) return null;
    const s = `${l} ${op} ${r}`;
    return p < parent ? `(${s})` : s;
  };
  return go(n, 0);
}

const AGGS: Agg[] = ['sum', 'avg', 'count', 'countDistinct', 'min', 'max', 'median', 'first'];
const TYPES: Record<string, ColType> = { 'type number': 'number', 'type text': 'text', 'type date': 'date', 'type logical': 'boolean' };
const TEXT_OPS: TextOp[] = ['trim', 'clean', 'upper', 'lower', 'proper'];

/** Candidate MeeBI steps for one let step, before checking that they write the same M. */
function guesses(e: Node, src: string, tables: string[]): QueryStep[][] {
  const fn = calleeName(e);
  if (!fn || e.t !== 'call') return [];
  const a = e.args;
  const slice = (n: Node) => src.slice(n.s, n.en);
  const one = (s: QueryStep) => [s];
  const out: QueryStep[][] = [];
  const conds = (body: Node): { column: string; op: FilterOp; value?: string }[] => {
    const res: { column: string; op: FilterOp; value?: string }[] = [];
    const cols = fieldsIn(body), lits = literalsIn(body);
    for (const column of cols) for (const { value: op } of FILTER_OPS) {
      for (const v of [...lits, undefined]) res.push({ column, op, value: v });
    }
    return res;
  };
  switch (fn) {
    case 'Table.SelectColumns': { const c = textList(a[1]); if (c && a.length === 2) out.push(one({ kind: 'keepColumns', columns: c })); if (a[1]?.t === 'call') out.push(one({ kind: 'removeEmptyColumns' })); break; }
    case 'Table.RemoveColumns': { const c = textList(a[1]) ?? (textLit(a[1]) !== null ? [textLit(a[1])!] : null); if (c && a.length === 2) out.push(one({ kind: 'removeColumns', columns: c })); break; }
    case 'Table.RenameColumns': {
      const items = listItems(a[1]);
      if (!items || a.length !== 2) break;
      const ps = (items.length && items[0].t === 'list' ? items.map(textList) : [textList(a[1])]);
      if (ps.some(p => !p || p.length !== 2)) break;
      const from = ps.map(p => p![0].toLowerCase());
      // renames happen at once in M and one after another here; only the same when no new name is an old one
      if (ps.length > 1 && ps.some(p => from.includes(p![1].toLowerCase()))) break;
      out.push(ps.map(p => ({ kind: 'renameColumn', from: p![0], to: p![1] })));
      break;
    }
    case 'Table.TransformColumnTypes': {
      const items = listItems(a[1]);
      if (!items || a.length !== 2) break;
      const ps = items.length && items[0].t === 'list' ? items : [a[1]];
      const steps: QueryStep[] = [];
      for (const p of ps) {
        const kv = listItems(p);
        const col = textLit(kv?.[0]);
        const ty = kv?.[1] ? TYPES[slice(kv[1]).replace(/\s+/g, ' ')] : undefined;
        if (!kv || kv.length !== 2 || col === null || !ty) return [];
        steps.push({ kind: 'changeType', column: col, to: ty });
      }
      out.push(steps);
      break;
    }
    case 'Table.SelectRows': {
      const f = a[1];
      if (f?.t !== 'fn' || !f.each) break;
      out.push(one({ kind: 'removeBlankRows' }));
      for (const c of conds(f.body)) out.push(one({ kind: 'filterRows', ...c }));
      break;
    }
    case 'Table.Sort': {
      const items = listItems(a[1]);
      const p = items?.length === 1 ? listItems(items[0]) : null;
      const col = textLit(p?.[0]);
      if (col !== null && p?.length === 2) for (const dir of ['asc', 'desc'] as const) out.push(one({ kind: 'sort', column: col, dir }));
      break;
    }
    case 'Table.FirstN': { const n = numLit(a[1]); if (n !== null) out.push(one({ kind: 'keepTop', n })); break; }
    case 'Table.Skip': { const n = numLit(a[1]); if (n !== null) out.push(one({ kind: 'removeTop', n })); break; }
    case 'Table.PromoteHeaders': out.push(one({ kind: 'promoteHeaders' })); break;
    case 'Table.Distinct': { const c = a.length > 1 ? textList(a[1]) : undefined; if (c !== null) out.push(one({ kind: 'removeDuplicates', ...(c?.length ? { columns: c } : {}) })); break; }
    case 'Table.FillDown': case 'Table.FillUp': { const c = textList(a[1]); if (c) out.push(one({ kind: fn === 'Table.FillDown' ? 'fillDown' : 'fillUp', columns: c })); break; }
    case 'Table.ReplaceValue': {
      const find = a[1] && (textLit(a[1]) ?? (numLit(a[1]) !== null ? String(numLit(a[1])) : null));
      const rep = a[2] && (textLit(a[2]) ?? (numLit(a[2]) !== null ? String(numLit(a[2])) : null));
      const col = textList(a[4]);
      if (find != null && rep != null && col?.length === 1) for (const wholeCell of [true, false]) out.push(one({ kind: 'replaceValues', column: col[0], find, replace: rep, wholeCell }));
      if (rep != null && col?.length && a[0]?.t === 'call' && calleeName(a[0]) === 'Table.ReplaceValue') out.push(one({ kind: 'replaceBlanks', columns: col, value: rep }));
      break;
    }
    case 'Table.TransformColumns': {
      const items = listItems(a[1]);
      const p = items?.length === 1 ? listItems(items[0]) : null;
      const col = textLit(p?.[0]);
      if (col !== null) for (const op of TEXT_OPS) out.push(one({ kind: 'textOp', column: col, op }));
      const cols = (items ?? []).map(i => textLit(listItems(i)?.[0]));
      if (cols.length && cols.every(c => c !== null)) out.push(one({ kind: 'cleanText', columns: cols as string[] }));
      if (col !== null) {
        const nums = literalsIn(a[1]).map(Number).filter(n => isFinite(n));
        for (const op of NUMBER_OPS) for (const value of op === 'abs' ? [undefined] : nums) out.push(one({ kind: 'numberOp', column: col, op, ...(value !== undefined ? { value } : {}) }));
        out.push(...extractGuesses(col, a[1], undefined));
      }
      break;
    }
    case 'Table.LastN': { const n = numLit(a[1]); if (n !== null) out.push(one({ kind: 'keepBottom', n })); break; }
    case 'Table.RemoveLastN': { const n = numLit(a[1]); if (n !== null) out.push(one({ kind: 'removeBottom', n })); break; }
    case 'Table.Range': { const st = numLit(a[1]), n = numLit(a[2]); if (st !== null && n !== null) out.push(one({ kind: 'keepRange', start: st + 1, n })); break; }
    case 'Table.ReverseRows': out.push(one({ kind: 'reverseRows' })); break;
    case 'Table.Transpose': out.push(one({ kind: 'transpose' })); break;
    case 'Table.DuplicateColumn': { const c = textLit(a[1]), n = textLit(a[2]); if (c !== null && n !== null) out.push(one({ kind: 'duplicateColumn', column: c, name: n }), one({ kind: 'duplicateColumn', column: c })); break; }
    case 'Table.RemoveRowsWithErrors': { const c = a.length > 1 ? textList(a[1]) : undefined; if (c !== null) out.push(one({ kind: 'removeErrors', ...(c?.length ? { columns: c } : {}) })); break; }
    case 'Table.ReorderColumns': {
      const inner = a[1]?.t === 'call' ? listItems(a[1].args[0]) : null;
      const c = textList(inner?.[0]);
      if (c) out.push(one({ kind: 'reorderColumns', columns: c }));
      break;
    }
    case 'Table.ExpandListColumn': {
      const col = textLit(a[1]);
      if (col === null) break;
      for (const d of literalsIn(a[0])) {
        out.push(one({ kind: 'splitColumn', column: col, by: 'delimiter', delimiter: d, at: 'each', into: 'rows' }));
        if (/^\d+$/.test(d)) out.push(one({ kind: 'splitColumn', column: col, by: 'length', length: +d, into: 'rows' }));
      }
      break;
    }
    case 'Table.Unpivot': case 'Table.UnpivotOtherColumns': {
      const c = textList(a[1]), at = textLit(a[2]), v = textLit(a[3]);
      if (c && at !== null && v !== null) out.push(one(fn === 'Table.Unpivot' ? { kind: 'unpivot', columns: c, attribute: at, value: v } : { kind: 'unpivotOthers', keep: c, attribute: at, value: v }));
      break;
    }
    case 'Table.Pivot': {
      const col = textLit(a[2]), values = textLit(a[3]);
      const f = a[4] ? slice(a[4]) : '';
      const agg = (({ 'List.Sum': 'sum', 'List.Average': 'avg', 'List.NonNullCount': 'count', 'List.Min': 'min', 'List.Max': 'max', 'List.Median': 'median', 'List.First': 'first' }) as Record<string, Agg>)[f] ?? (/List\.Count\(List\.Distinct/.test(f) ? 'countDistinct' : undefined);
      if (col !== null && values !== null && agg) out.push(one({ kind: 'pivot', column: col, values, agg }), one({ kind: 'pivot', column: col, values, agg: 'none' }));
      break;
    }
    case 'Table.Group': {
      const keys = textList(a[1]);
      const specs = listItems(a[2]);
      if (!keys || !specs) break;
      const aggs: { column: string; agg: Agg; as?: string }[] = [];
      for (const sp of specs) {
        const parts = listItems(sp);
        const name = textLit(parts?.[0]);
        const body = parts?.[1];
        if (!parts || name === null || body?.t !== 'fn') return [];
        const col = fieldsIn(body.body)[0];
        if (col === undefined) return [];
        const agg = AGGS.find(g => sameTokens(mStep({ kind: 'groupBy', keys: [], aggs: [{ column: col, agg: g, as: name }] }, 'P', ctxOf(tables)), `Table.Group(P, {}, {${slice(sp)}})`));
        if (!agg) return [];
        aggs.push({ column: col, agg, as: name });
      }
      out.push(one({ kind: 'groupBy', keys, aggs: aggs.map(x => (x.as === defaultAggName(x.agg, x.column) ? { column: x.column, agg: x.agg } : x)) }));
      break;
    }
    case 'Table.AddIndexColumn': { const n = textLit(a[1]), s = numLit(a[2]); if (n !== null && s !== null) out.push(one({ kind: 'addIndex', name: n, start: s })); break; }
    case 'Table.AddColumn': {
      const name = textLit(a[1]);
      const f = a[2];
      if (name !== null && f?.t === 'fn' && f.each && a.length === 4) {
        const col = fieldsIn(f.body)[0];
        if (col !== undefined) for (const part of DATE_PARTS) out.push(one({ kind: 'datePart', column: col, part, name }), one({ kind: 'datePart', column: col, part }));
        break;
      }
      if (name === null || f?.t !== 'fn' || !f.each || a.length !== 3) break;
      { const col = fieldsIn(f.body)[0]; if (col !== undefined) out.push(...extractGuesses(col, f.body, name)); }
      if (f.body.t === 'if') {
        const thenV = textLit(f.body.a) ?? (numLit(f.body.a) !== null ? String(numLit(f.body.a)) : null);
        const elseV = textLit(f.body.b) ?? (numLit(f.body.b) !== null ? String(numLit(f.body.b)) : null);
        if (thenV !== null && elseV !== null) for (const c of conds(f.body.c)) out.push(one({ kind: 'addConditional', name, ...c, then: thenV, else: elseV }));
      } else {
        const ex = toCustomExpr(f.body);
        if (ex !== null) out.push(one({ kind: 'addCustom', name, expression: ex }));
      }
      break;
    }
    case 'Table.Combine': {
      const items = listItems(a[0]);
      if (!items || items.length < 2 || items.some(i => i.t !== 'id')) break;
      out.push(one({ kind: 'append', tables: items.slice(1).map(i => (i as { name: string }).name) }));
      break;
    }
    case 'Table.SplitColumn': {
      const col = textLit(a[1]);
      const sp = a[2];
      if (col === null || !sp || sp.t !== 'call') break;
      const sn = calleeName(sp);
      if (sn === 'Splitter.SplitTextByRepeatedLengths') { const n = numLit(sp.args[0]); if (n !== null) out.push(one({ kind: 'splitColumn', column: col, by: 'length', length: n })); }
      else if (sn === 'Splitter.SplitTextByDelimiter') { const d = textLit(sp.args[0]); if (d !== null) out.push(one({ kind: 'splitColumn', column: col, by: 'delimiter', delimiter: d, at: 'each' })); }
      else if (sn === 'Splitter.SplitTextByEachDelimiter') { const d = textList(sp.args[0]); if (d?.length === 1) for (const at of ['first', 'last'] as const) out.push(one({ kind: 'splitColumn', column: col, by: 'delimiter', delimiter: d[0], at })); }
      break;
    }
    case 'Table.CombineColumns': {
      const cols = textList(a[1]), name = textLit(a[3]);
      const comb = a[2];
      const sep = comb?.t === 'call' ? textLit(comb.args[0]) : null;
      if (cols && name !== null && sep !== null) out.push(one({ kind: 'mergeColumns', columns: cols, separator: sep, name }));
      break;
    }
  }
  // a merge is a NestedJoin inside ExpandTableColumn (or RemoveColumns for an anti join)
  if ((fn === 'Table.ExpandTableColumn' || fn === 'Table.RemoveColumns') && a[0]?.t === 'call' && calleeName(a[0]) === 'Table.NestedJoin') {
    const j = a[0].args;
    const lk = textList(j[1]), rk = textList(j[3]);
    const other = j[2]?.t === 'id' ? j[2].name : null;
    const kind = j[5] ? slice(j[5]) : '';
    const join = ({ 'JoinKind.LeftOuter': 'left', 'JoinKind.Inner': 'inner', 'JoinKind.RightOuter': 'right', 'JoinKind.FullOuter': 'full', 'JoinKind.LeftAnti': 'anti' } as const)[kind as 'JoinKind.Inner'];
    const cols = fn === 'Table.ExpandTableColumn' ? textList(a[2]) : [];
    if (lk?.length === 1 && rk?.length === 1 && other && join && cols) out.push(one({ kind: 'merge', table: other, leftKey: lk[0], rightKey: rk[0], join, columns: cols }));
  }
  return out;
}

const NUMBER_OPS: NumberOp[] = ['round', 'roundUp', 'roundDown', 'abs', 'multiply', 'divide', 'add', 'subtract'];
const DATE_PARTS: DatePart[] = ['year', 'quarter', 'month', 'monthName', 'day', 'dayOfWeek', 'dayName', 'weekOfYear', 'startOfMonth', 'endOfMonth', 'dateOnly'];
const EXTRACT_MODES: ExtractMode[] = ['first', 'last', 'range', 'before', 'after', 'between', 'length', 'digits'];

/** Extract-text steps that could have written this M (checked afterwards by writing them again). */
function extractGuesses(column: string, body: Node, name: string | undefined): QueryStep[][] {
  const lits = literalsIn(body);
  const nums = lits.map(Number).filter(n => isFinite(n));
  const out: QueryStep[][] = [];
  const base = { kind: 'extractText' as const, column, ...(name ? { name } : {}) };
  for (const mode of EXTRACT_MODES) {
    if (mode === 'length' || mode === 'digits') out.push([{ ...base, mode }]);
    else if (mode === 'first' || mode === 'last') for (const n of nums) out.push([{ ...base, mode, n }]);
    else if (mode === 'range') for (const st of nums) for (const n of nums) out.push([{ ...base, mode, start: st + 1, n }]);
    else if (mode === 'between') for (const d of lits) for (const e of lits) out.push([{ ...base, mode, delimiter: d, end: e }]);
    else for (const d of lits) out.push([{ ...base, mode, delimiter: d }]);
  }
  return out;
}

const defaultAggName = (agg: Agg, col: string) => `${{ sum: 'Sum', avg: 'Average', count: 'Count', countDistinct: 'Distinct count', min: 'Min', max: 'Max', median: 'Median', stdev: 'Standard deviation', var: 'Variance', first: 'First', last: 'Last', none: '' }[agg]} of ${col}`;
const ctxOf = (tables: string[]): MContext => ({ tableRef: n => (tables.length === 0 || tables.some(t => t.toLowerCase() === n.toLowerCase()) ? mName(n) : null) });

/** The MeeBI steps one let step stands for, or null when it has to stay M. */
export function mapBinding(b: Binding, prev: string, src: string, tables: string[] = []): QueryStep[] | null {
  const code = src.slice(b.e.s, b.e.en);
  const ctx = ctxOf(tables);
  const chained = b.e.t === 'call' && b.e.args[0]?.t === 'id' && b.e.args[0].name === prev;
  for (const g of guesses(b.e, src, tables)) {
    // the regenerated M must be the same, chained from the step before
    if (g.length === 1 && sameTokens(mStep(g[0], prev, ctx), code)) return g;
    // several steps from one M step (renames, type changes): its shape was checked when guessing
    if (g.length > 1 && chained) return g;
  }
  // hand-written number filters: each [Amount] > 100 (null never passes, here or in Power Query)
  if (chained && calleeName(b.e) === 'Table.SelectRows' && b.e.t === 'call' && b.e.args.length === 2) {
    const f = b.e.args[1];
    const ops = { '>': 'gt', '>=': 'ge', '<': 'lt', '<=': 'le' } as const;
    if (f.t === 'fn' && f.each && f.body.t === 'bin' && f.body.op in ops && f.body.a.t === 'field' && !f.body.a.e && numLit(f.body.b) !== null) {
      return [{ kind: 'filterRows', column: f.body.a.name, op: ops[f.body.op as '>'], value: String(numLit(f.body.b)) }];
    }
  }
  return null;
}

/** Plain-English words for M functions that don't map to a MeeBI step. */
const FN_WORDS: Record<string, string> = {
  'Excel.CurrentWorkbook': 'Read the tables of this workbook', 'Excel.Workbook': 'Read a workbook', 'Csv.Document': 'Read CSV text', 'Json.Document': 'Read JSON',
  'Web.Contents': 'Call a web address', 'Table.SelectRows': 'Filter rows', 'Table.SelectColumns': 'Choose columns', 'Table.RemoveColumns': 'Remove columns',
  'Table.RenameColumns': 'Rename columns', 'Table.TransformColumnTypes': 'Change column types', 'Table.TransformColumns': 'Transform columns', 'Table.AddColumn': 'Add a column',
  'Table.Group': 'Group rows', 'Table.Sort': 'Sort rows', 'Table.Distinct': 'Remove duplicates', 'Table.FirstN': 'Keep the first rows', 'Table.Skip': 'Skip rows',
  'Table.NestedJoin': 'Merge with another table', 'Table.ExpandTableColumn': 'Expand the merged columns', 'Table.Combine': 'Append tables', 'Table.UnpivotOtherColumns': 'Unpivot other columns',
  'Table.Unpivot': 'Unpivot columns', 'Table.Pivot': 'Pivot a column', 'Table.PromoteHeaders': 'Use first row as headers', 'Table.ReplaceValue': 'Replace values',
  'Table.FillDown': 'Fill down', 'Table.FillUp': 'Fill up', 'Table.Buffer': 'Keep the table in memory', 'Table.RowCount': 'Count the rows', 'Table.AddIndexColumn': 'Add an index column',
  'Table.FromRecords': 'Make a table from records', 'Table.FromRows': 'Make a table from rows', '#table': 'Make a table', 'Table.ExpandRecordColumn': 'Expand record fields',
  'Table.SplitColumn': 'Split a column', 'Table.CombineColumns': 'Merge columns', 'Table.ReorderColumns': 'Reorder columns', 'Table.Join': 'Join with another table',
  'Table.ExpandListColumn': 'Expand a list column', 'Table.Transpose': 'Transpose', 'Table.ReplaceErrorValues': 'Replace errors', 'Table.RemoveRowsWithErrors': 'Remove rows with errors',
};

function englishOf(e: Node, src: string): string {
  const fn = calleeName(e);
  if (fn) {
    const words = FN_WORDS[fn] ?? `Run ${fn}`;
    const firstText = e.t === 'call' ? e.args.map(textLit).find(x => x !== null) : null;
    if (fn === 'Excel.CurrentWorkbook') return words;
    return firstText && /Column|Rows|Group|Sort|Expand|Split|Combine/.test(fn) ? `${words} (${firstText})` : words;
  }
  if (e.t === 'item' || e.t === 'field') {
    const base = e.t === 'field' && e.e?.t === 'item' ? e.e : e;
    const inner = base.t === 'item' ? base.e : null;
    if (inner && calleeName(inner) === 'Excel.CurrentWorkbook' && base.t === 'item' && base.key.t === 'rec') { const n = base.key.fields.find(f => f.name === 'Name'); if (n && textLit(n.e)) return `Start from the table ${textLit(n.e)}`; }
    if (base.t === 'item' && base.key.t === 'rec') { const n = base.key.fields.find(f => f.name === 'Item' || f.name === 'Name'); if (n && textLit(n.e)) return `Take ${textLit(n.e)}`; }
    return 'Pick an item';
  }
  if (e.t === 'id') return `Start from ${e.name}`;
  if (e.t === 'lit') return 'A value';
  if (e.t === 'list') return 'A list';
  if (e.t === 'rec') return 'A record';
  void src;
  return 'Custom M';
}

/** Each step of the M (each let step), in English, for the Applied Steps list. */
export function describeM(code: string, tables: string[] = []): MStepInfo[] {
  const root = parseM(code);
  if (root.t !== 'let') return [{ name: 'Source', english: englishOf(root, code), code: code.trim() }];
  return root.binds.map((b, i) => {
    const prev = i > 0 ? root.binds[i - 1].name : '';
    const mapped = i > 0 ? mapBinding(b, prev, code, tables) : null;
    const src = sourceTable(b.e, tables);
    return { name: b.name, english: mapped ? mapped.map(describeQueryStep).join('; ') : src ? `Start from the table ${src}` : englishOf(b.e, code), code: code.slice(b.e.s, b.e.en) };
  });
}

/** Excel.CurrentWorkbook(){[Name="Sales"]}[Content], or a workbook table named directly: #"Sales". */
function sourceTable(e: Node, tables: string[]): string | null {
  if (e.t === 'id') return tables.find(t => t === e.name) ?? tables.find(t => t.toLowerCase() === e.name.toLowerCase()) ?? null;
  if (e.t === 'field' && e.name === 'Content' && e.e?.t === 'item' && e.e.key.t === 'rec' && e.e.key.fields.length === 1 && e.e.key.fields[0].name === 'Name' && e.e.e.t === 'call' && calleeName(e.e.e) === 'Excel.CurrentWorkbook' && e.e.e.args.length === 0) {
    const n = textLit(e.e.key.fields[0].e);
    return n !== null && tables.includes(n) ? n : null;
  }
  return null;
}

/**
 * Read M into a query: as many of the last steps as possible become MeeBI
 * steps; the rest stays M as the query's source. `current` is the source the
 * query had, kept when its M is unchanged (a web API, a folder …).
 */
export function mToQuery(code: string, opts: { tables?: string[]; current?: QuerySource } = {}): MappedQuery {
  const tables = opts.tables ?? [];
  const root = parseM(code);
  const whole: MappedQuery = { source: { kind: 'm', code: code.trim() }, steps: [], mapped: 0, kept: root.t === 'let' ? root.binds.length : 1 };
  if (root.t !== 'let' || root.body.t !== 'id' || root.body.name !== root.binds[root.binds.length - 1].name) return whole;
  const binds = root.binds;
  // where the data comes from
  let source: QuerySource | null = null, start = 0;
  if (opts.current && opts.current.kind !== 'm') {
    const own = mSourceSteps(opts.current, ctxOf(tables), []).steps;
    if (own.length <= binds.length && own.every((s, i) => s.name === binds[i].name && sameTokens(s.m, code.slice(binds[i].e.s, binds[i].e.en)))) { source = opts.current; start = own.length; }
  }
  if (!source) { const t = sourceTable(binds[0].e, tables); if (t) { source = { kind: 'table', table: t }; start = 1; } }
  // the longest run of steps at the end that map
  const mapped: (QueryStep[] | null)[] = binds.map((b, i) => (i === 0 ? null : mapBinding(b, binds[i - 1].name, code, tables)));
  let from = binds.length;
  while (from - 1 >= Math.max(1, start) && mapped[from - 1]) from--;
  if (source && from === start) {
    const steps = mapped.slice(start).flat() as QueryStep[];
    return { source, steps, mapped: binds.length - start, kept: 0 };
  }
  if (from === binds.length) return whole;
  const keep = binds.slice(0, from);
  const prefix = `let\n${keep.map((b, i) => `    ${code.slice(b.s, b.en).trim()}${i < keep.length - 1 ? ',' : ''}`).join('\n')}\nin\n    ${mName(keep[keep.length - 1].name)}`;
  return { source: { kind: 'm', code: prefix }, steps: mapped.slice(from).flat() as QueryStep[], mapped: binds.length - from, kept: keep.length };
}
