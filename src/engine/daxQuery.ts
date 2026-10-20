// DAX query view, as in Power BI Desktop: DEFINE measures for this query only,
// then one or more EVALUATE statements, each with an optional ORDER BY. Every
// EVALUATE gives a table of results. Nothing in the model changes.

import { Model } from './model';
import { stripDaxComments } from './dax';
import { isError, type Value } from './types';
import { compareValues } from './values';
import type { Measure, Scalar, Workbook } from './types';

const scalarOf = (v: Value): Scalar => (isError(v) ? v.code : v) as Scalar;

export interface DaxQueryResult {
  /** the EVALUATE text, for the result's heading */
  query: string;
  headers: string[];
  rows: Value[][];
  error?: string;
  ms: number;
}

const KEYWORD = /^\s*(DEFINE|EVALUATE|ORDER\s+BY|START\s+AT|MEASURE|VAR|TABLE|COLUMN)\b/i;

/** Split the query text on its keywords, outside strings, brackets and quoted names. */
function sections(text: string): { kw: string; body: string }[] {
  const out: { kw: string; body: string }[] = [];
  let depth = 0, cur = '', kw = '';
  const push = () => { if (kw || cur.trim()) out.push({ kw, body: cur.trim() }); cur = ''; };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"' || ch === "'" || ch === '[') {
      const close = ch === '[' ? ']' : ch;
      let j = i + 1;
      while (j < text.length && !(text[j] === close && text[j + 1] !== close)) j += text[j] === close ? 2 : 1;
      cur += text.slice(i, j + 1);
      i = j;
      continue;
    }
    if (ch === '(' || ch === '{') depth++;
    if (ch === ')' || ch === '}') depth--;
    if (depth === 0 && (i === 0 || /[\s)}\]]/.test(text[i - 1]))) {
      const m = KEYWORD.exec(text.slice(i));
      if (m && /^(DEFINE|EVALUATE|ORDER\s+BY|START\s+AT|MEASURE)$/i.test(m[1])) {
        push();
        kw = m[1].toUpperCase().replace(/\s+/g, ' ');
        i += m[0].length - 1;
        continue;
      }
    }
    cur += ch;
  }
  push();
  return out;
}

/** Top-level comma split (ORDER BY lists). */
function splitTop(s: string): string[] {
  const out: string[] = [];
  let depth = 0, cur = '', q: string | null = null;
  for (const ch of s) {
    if (q) { cur += ch; if (ch === q) q = null; continue; }
    if (ch === '"' || ch === "'") q = ch;
    else if (ch === '[') q = ']';
    if (ch === '(' || ch === '{') depth++;
    if (ch === ')' || ch === '}') depth--;
    if (ch === ',' && depth === 0) { out.push(cur.trim()); cur = ''; continue; }
    cur += ch;
  }
  if (cur.trim()) out.push(cur.trim());
  return out;
}

/** "Sales[Region]", "'Sales'[Region]", "[Total]": the column's name, and its table when given. */
function colName(s: string): { table?: string; column: string } | null {
  const m = /^(?:'([^']+)'|([A-Za-z_][\w ]*))?\s*\[([^\]]+)\]$/.exec(s.trim());
  return m ? { table: m[1] ?? m[2]?.trim(), column: m[3] } : null;
}

/**
 * Run a DAX query. Measures from DEFINE MEASURE Table[Name] = … exist for this query only and may
 * use each other and the model's own measures.
 */
export function runDaxQuery(wb: Workbook, engine: Model['engine'], text: string): DaxQueryResult[] {
  const parts = sections(stripDaxComments(text));
  const defined: Measure[] = [];
  const results: DaxQueryResult[] = [];
  const tableId = (name?: string) => wb.tables.find(t => t.name.toLowerCase() === (name ?? '').toLowerCase())?.id ?? wb.tables[0]?.id ?? '';
  for (const p of parts) {
    if (p.kw !== 'MEASURE') continue;
    const m = /^(?:'([^']+)'|([A-Za-z_][\w ]*))?\s*\[([^\]]+)\]\s*=\s*([\s\S]+)$/.exec(p.body);
    if (!m) { results.push({ query: `MEASURE ${p.body}`, headers: [], rows: [], error: 'A query measure is written MEASURE Table[Name] = expression.', ms: 0 }); continue; }
    defined.push({ id: `q-${defined.length}`, name: m[3].trim(), tableId: tableId(m[1] ?? m[2]?.trim()), formula: m[4].trim() });
  }
  // query measures stand in for model measures of the same name
  const names = new Set(defined.map(d => d.name.toLowerCase()));
  const model = new Model({ ...wb, measures: [...defined, ...wb.measures.filter(x => !names.has(x.name.toLowerCase()))] }, engine);
  for (let k = 0; k < parts.length; k++) {
    if (parts[k].kw !== 'EVALUATE') continue;
    const t0 = performance.now();
    const query = parts[k].body;
    const order = parts[k + 1]?.kw === 'ORDER BY' ? parts[k + 1].body : '';
    const t = model.evalTable(query);
    if (isError(t)) { results.push({ query, headers: [], rows: [], error: t.detail || t.code, ms: performance.now() - t0 }); continue; }
    const headers = t.cols.map(c => {
      const table = c.table ? wb.tables.find(x => x.id === c.table)?.name : undefined;
      return table ? `${table}[${c.column}]` : `[${c.column}]`;
    });
    let rows = t.rows.map(r => [...r]);
    let error: string | undefined;
    if (order) {
      const keys: { j: number; desc: boolean }[] = [];
      for (const item of splitTop(order)) {
        const m = /^(.*?)(?:\s+(ASC|DESC))?$/i.exec(item)!;
        const ref = colName(m[1]);
        const j = ref ? t.find(ref.table ? wb.tables.find(x => x.name.toLowerCase() === ref.table!.toLowerCase())?.id : undefined, ref.column) : -1;
        if (j < 0) { error = `ORDER BY ${m[1].trim()}: that column is not in the result.`; break; }
        keys.push({ j, desc: (m[2] ?? '').toUpperCase() === 'DESC' });
      }
      if (!error) rows = rows.sort((a, b) => { for (const { j, desc } of keys) { const c = compareValues(scalarOf(a[j]), scalarOf(b[j])); if (c) return desc ? -c : c; } return 0; });
    }
    results.push({ query, headers, rows: rows.map(r => r.map(v => (isError(v) ? v.code : v))), ...(error ? { error } : {}), ms: performance.now() - t0 });
  }
  if (!results.length) results.push({ query: '', headers: [], rows: [], error: 'Write EVALUATE and a table, for example EVALUATE SUMMARIZECOLUMNS(Sales[Region], "Total", SUM(Sales[Amount])).', ms: 0 });
  return results;
}
