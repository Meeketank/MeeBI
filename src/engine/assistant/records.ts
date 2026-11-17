// Questions about the rows themselves rather than totals: "who has the highest bill rate",
// "employee with the most experience", "list the testers in Pune with more than 10 years".
// Each row is one record (a person, an order, a requisition), so the answer names the
// record or records from the data, with ties and their other details, instead of adding
// the number up or counting rows.

import type { FieldRef, Value } from '../types';
import type { Model } from '../model';
import type { TableProfile, ColumnProfile } from '../understand';
import type { Plan } from './read';
import type { Reply } from './types';
import { fmt, list, cap, sayScope } from './say';
import { formatValue } from '../format';
import { askBig, realRows } from '../bigStats';

/** The column that names each row: a name-like column with a different value on (nearly) every row, else the ID. */
export function labelColumn(prof: TableProfile): ColumnProfile | undefined {
  const unique = (c: ColumnProfile) => c.filled > 0 && c.distinct >= c.filled * 0.9 && c.fillRate > 0.8;
  const cols = prof.columns.filter(c => c.type === 'text' && unique(c));
  // people's names repeat now and then; with an ID beside them they still name the row ("Priya Rao (E1017)")
  const idOk = !!prof.idCol && unique(prof.idCol);
  const named = prof.columns.find(c => c.type === 'text' && c.role !== 'id' && /(^|[\s_])(full\s*)?name$/i.test(c.name.trim()) && c.fillRate > 0.8 && c.distinct >= c.filled * (idOk ? 0.5 : 0.9));
  if (named) return named;
  return cols.find(c => /(^|[\s_])(full\s*)?name$/i.test(c.name.trim()) && c.role !== 'id')
    ?? cols.find(c => /name/i.test(c.name) && c.role !== 'id')
    ?? cols.find(c => /\b(employee|student|person|user|customer|client|candidate|member|associate|patient|author|actor|worker)\b/i.test(c.name))
    ?? (prof.subject?.one && prof.subject.one !== 'row' ? cols.find(c => new RegExp(`\\b${prof.subject.one}\\b`, 'i').test(c.name)) : undefined)
    ?? cols.find(c => c.role === 'entity')
    ?? cols.find(c => c.role === 'id')
    ?? (prof.idCol && unique(prof.idCol) ? prof.idCol : undefined)
    ?? prof.columns.find(c => c.role === 'id' && unique(c))
    ?? cols[0];
}

/**
 * Whether a measure is just the number of rows of its table (an auto-made "Employees" count).
 * A COUNTA / COUNT / DISTINCTCOUNT over one column counts only when that column is filled on every
 * row; a named count of a column with blanks ("Gift Messages = COUNTA(Orders[Gift_Message])") is its
 * own number and keeps its blank handling.
 */
export function isRowCount(model: Model, id: string): boolean {
  const m = model.measure(id);
  if (!m) return false;
  const f = m.formula;
  if (/^\s*=?\s*COUNTROWS\s*\(\s*'?[^)]*\)\s*$/i.test(f)) return true;
  const c = /^\s*=?\s*(COUNTA?|DISTINCTCOUNT)\s*\(\s*(?:'([^']+)'|([A-Za-z_][\w ]*?))?\s*\[([^\]]+)\]\s*\)\s*$/i.exec(f);
  if (!c) return /^\s*=?\s*(COUNTA?|DISTINCTCOUNT)\s*\(\s*'?[^)]*\]\s*\)\s*$/i.test(f);
  const tname = (c[2] ?? c[3] ?? '').trim();
  const table = (tname ? model.wb.tables.find(t => t.name.toLowerCase() === tname.toLowerCase()) : undefined) ?? model.table(m.tableId);
  const ds = table ? model.dataset(table.id) : undefined;
  const at = ds ? ds.headers.findIndex(h => h.toLowerCase() === c[4].trim().toLowerCase()) : -1;
  if (!ds || at < 0) return true;
  const col = ds.cols[at];
  for (let i = 0; i < ds.rowCount; i++) { const v = col?.[i]; if (v === null || v === undefined || v === '') return false; }
  return true;
}

const PERSONISH = /\b(who|whos|whom|whose|someone|somebody|anyone|anybody|person|people|individual|individuals|which\s+one|name\s+of|named)\b/;

/** The question is about which rows (people, orders), not a total: "who", or the word for what a row is. */
export function asksForRecords(q: string, prof: TableProfile, tableName: string, recordHit: boolean): boolean {
  if (PERSONISH.test(q)) return true;
  if (recordHit) return true;
  const say = (w: string) => w.toLowerCase().replace(/[^a-z ]+/g, ' ').trim();
  const words = new Set([say(prof.subject.one), say(prof.subject.many), say(tableName)].filter(w => w && w !== 'row' && w !== 'rows'));
  return [...words].some(w => new RegExp(`\\b${w.replace(/\s+/g, '\\s+')}s?\\b`).test(q));
}

/** Rows of the plan's table that pass its filters. */
function rowsOf(model: Model, p: Plan): number[] {
  const ds = model.dataset(p.table);
  if (!ds) return [];
  const mask = p.filters.length ? model.masksFor(p.filters).get(p.table) : undefined;
  const out: number[] = [];
  for (let i = 0; i < ds.rowCount; i++) if (!mask || mask[i]) out.push(i);
  return out;
}

const text = (v: Value): string => (v === null || v === undefined ? '' : typeof v === 'object' && 'code' in v ? v.code : String(v).trim());

/** A cell of a row, by column name: the rows in memory, or rows read from a big table. */
type Cell = (column: string, i: number) => Value;
function cellsOf(model: Model, p: Plan): Cell {
  const ds = model.dataset(p.table)!;
  const at = new Map<string, number>();
  return (column, i) => {
    let c = at.get(column);
    if (c === undefined) { c = ds.headers.indexOf(column); at.set(column, c); }
    return ds.cols[c]?.[i] ?? null;
  };
}

/** "Ravi Sharma (E1043)" when the name column has repeats and an ID tells them apart. */
function namer(cell: Cell, prof: TableProfile, label: ColumnProfile): (i: number) => string {
  const id = prof.idCol && prof.idCol.name !== label.name ? prof.idCol.name : null;
  const repeats = label.distinct < label.filled;
  // a bare number ("1248") reads better with its heading ("Row ID 1248")
  const numbery = label.type === 'number' || label.role === 'id' || label.top.every(t => /^[\d\s.-]+$/.test(t.label));
  return i => {
    const raw = text(cell(label.name, i));
    const name = raw ? (numbery ? `${label.name} ${raw}` : raw) : `row ${i + 2}`;
    return repeats && id ? `${name} (${text(cell(id, i))})` : name;
  };
}

/** The columns detailsOf reads. */
function detailColumns(prof: TableProfile, skip: Set<string>): ColumnProfile[] {
  // other names and IDs first (the order a line belongs to, the customer), then categories, dates and numbers
  const names = prof.columns.filter(c => !skip.has(c.name) && c.type === 'text' && (c.role === 'entity' || c.role === 'id') && c.fillRate > 0.5).slice(0, 2);
  const rest = prof.columns.filter(c => !skip.has(c.name) && c.fillRate > 0.3 && (c.role === 'category' || c.role === 'flag' || c.role === 'bucket' || c.role === 'date' || (c.role === 'measure' && c.type === 'number')))
    .sort((a, b) => b.useful - a.useful).slice(0, 5 - names.length);
  return [...names, ...rest];
}

/** A few other things the data says about a row: its categories and dates, not its IDs or long text. */
function detailsOf(model: Model, p: Plan, prof: TableProfile, cell: Cell, i: number, skip: Set<string>): string {
  const parts: string[] = [];
  for (const c of detailColumns(prof, skip)) {
    const v = cell(c.name, i);
    if (v === null || v === '') continue;
    const shown = c.type === 'date' && typeof v === 'number' ? formatValue(v, model.fieldFormat({ table: p.table, column: c.name }) || 'dd-mm-yyyy').text
      : c.type === 'number' ? fmt(model, { table: p.table, column: c.name, agg: 'sum' }, v) : text(v);
    parts.push(`${c.name} ${shown}`);
  }
  return parts.length ? `${list(parts)}` : '';
}

/**
 * Rows of a big table from DuckDB (the sheet holds only a preview): how many pass the plan's filters,
 * the first `limit` of them (sorted by `order`), and their cells. Undefined until a pass has them.
 */
function bigRecords(model: Model, p: Plan, prof: TableProfile, label: ColumnProfile, more: string[], order: { column: string; desc: boolean } | undefined, limit: number) {
  const columns = [...new Set([label.name, ...(prof.idCol ? [prof.idCol.name] : []), ...more])];
  const r = askBig(model, model.table(p.table), { kind: 'records', columns, filters: p.filters, order, limit });
  if (!r) return undefined;
  const cell: Cell = (column, i) => { const c = columns.indexOf(column); return c < 0 ? null : r.rows[i]?.[c] ?? null; };
  return { count: r.count, avg: r.avg, rows: r.rows.map((_, i) => i), cell };
}

/** "who has the highest bill rate", "top 3 employees by experience": the rows themselves, ties included. */
export function solveRecords(p: Plan, model: Model, prof: TableProfile): Reply | null {
  const value = p.values[0];
  const simple = value?.measure && model.measure(value.measure) ? model.simpleMeasure(model.measure(value.measure)!) : null;
  const colName = value?.column ?? simple?.column;
  const valTable = value?.table ?? simple?.table;
  const label = labelColumn(prof);
  const ds = model.dataset(p.table);
  if (!ds || !label || !colName || (valTable && valTable !== p.table)) return null;
  const vi = ds.headers.indexOf(colName);
  if (vi < 0) return null;
  const one = prof.subject.one === 'row' ? 'record' : prof.subject.one;
  const many = prof.subject.many === 'rows' ? 'records' : prof.subject.many;
  const skip = new Set([label.name, colName, prof.idCol?.name ?? '']);
  const desc = p.dir !== 'asc';
  // a big table: the top rows of all of them, sorted in DuckDB
  const big = ds.table.big ? bigRecords(model, p, prof, label, [colName, ...detailColumns(prof, skip).map(c => c.name)], { column: colName, desc }, 200) : undefined;
  const cell = big?.cell ?? cellsOf(model, p);
  const name = namer(cell, prof, label);
  const field: FieldRef = { table: p.table, column: colName, agg: 'sum' };
  // a date ("who joined first") reads as a date, and its ends are the earliest and latest
  const isDate = model.columnType({ table: p.table, column: colName }) === 'date';
  const f = (x: number) => (isDate ? formatValue(x, model.fieldFormat({ table: p.table, column: colName }) || 'dd-mm-yyyy').text : fmt(model, field, x));
  const where = sayScope(p.scope);
  const rows = big ? big.rows : rowsOf(model, p).filter(i => typeof ds.cols[vi][i] === 'number');
  const topic = { values: p.values, dim: { table: p.table, column: label.name }, filters: p.filters, plan: p };
  if (!rows.length) return { text: `No ${many}${where} have a ${colName} to compare.`, points: [], followUps: [], confidence: 0.8, topic };
  const num = big ? (i: number) => cell(colName, i) as number : (i: number) => ds.cols[vi][i] as number;
  if (!big) rows.sort((a, b) => (desc ? num(b) - num(a) : num(a) - num(b)));
  const count = big?.count ?? rows.length;
  const n = Math.max(1, Math.min(p.n ?? 1, 50));
  const most = isDate ? (desc ? 'latest' : 'earliest') : desc ? 'highest' : 'lowest';
  const col = colName.replace(/\s*\([^)]*\)\s*$/, '');
  const avg = big?.avg ?? rows.reduce((t, i) => t + num(i), 0) / rows.length;
  const points: string[] = [];
  if (n === 1) {
    const best = num(rows[0]);
    const tied = rows.filter(i => num(i) === best);
    let text: string;
    if (tied.length === 1) {
      text = `${name(rows[0])} has the ${most} ${col}${where}: ${f(best)}.`;
      const d = detailsOf(model, p, prof, cell, rows[0], skip);
      if (d) points.push(`${one === 'record' ? 'Details' : `${cap(one)} details`}: ${d}.`);
      const next = rows[1];
      if (next !== undefined) points.push(`Next is ${name(next)} at ${f(num(next))}.`);
    } else {
      const shown = tied.slice(0, 8).map(name);
      text = `${tied.length} ${many}${where} share the ${most} ${col}, ${f(best)}: ${list(tied.length > 8 ? [...shown, `${tied.length - 8} more`] : shown)}.`;
      const after = rows.find(i => num(i) !== best);
      if (after !== undefined) points.push(`After them comes ${name(after)} at ${f(num(after))}.`);
    }
    if (!isDate) points.push(`The average across ${count.toLocaleString('en-US')} ${count === 1 ? one : many}${where} is ${f(avg)}.`);
    return { text, points, followUps: isDate ? [`${desc ? 'earliest' : 'latest'} ${col.toLowerCase()} ${one}`] : [`top 5 ${many} by ${col.toLowerCase()}`, `${desc ? 'lowest' : 'highest'} ${col.toLowerCase()} ${one}`], confidence: 0.9, topic: { ...topic, lead: undefined } };
  }
  const top = rows.slice(0, n);
  // a tie at the cut-off brings in everyone on that value
  const edge = num(top[top.length - 1]);
  const extra = rows.slice(n).filter(i => num(i) === edge);
  const text = `The ${n} ${many}${where} with the ${most} ${col} are ${list(top.map(i => `${name(i)} at ${f(num(i))}`))}.`;
  if (extra.length) points.push(`${extra.length} more ${extra.length === 1 ? one : many} also ${extra.length === 1 ? 'has' : 'have'} ${f(edge)}: ${list(extra.slice(0, 6).map(name).concat(extra.length > 6 ? [`${extra.length - 6} others`] : []))}.`);
  if (!isDate) points.push(`The average across ${count.toLocaleString('en-US')} ${many}${where} is ${f(avg)}.`);
  return { text, points, followUps: [`${isDate ? (desc ? 'earliest' : 'latest') : desc ? 'lowest' : 'highest'} ${col.toLowerCase()} ${one}`], confidence: 0.9, topic };
}

/** "list the employees in Pune with more than 10 years experience": how many match, and who. */
export function listRecords(p: Plan, model: Model, prof: TableProfile): Reply | null {
  const label = labelColumn(prof);
  const ds = model.dataset(p.table);
  if (!ds || !label || !p.filters.length) return null;
  const one = prof.subject.one === 'row' ? 'record' : prof.subject.one;
  const many = prof.subject.many === 'rows' ? 'records' : prof.subject.many;
  // a big table: how many of all its rows match, and the first of them, from DuckDB
  const big = ds.table.big ? bigRecords(model, p, prof, label, [], undefined, 12) : undefined;
  const rows = big?.rows ?? rowsOf(model, p);
  const count = big?.count ?? rows.length;
  const name = namer(big?.cell ?? cellsOf(model, p), prof, label);
  const where = sayScope(p.scope);
  const topic = { values: p.values, dim: { table: p.table, column: label.name }, filters: p.filters, plan: p };
  if (!count) return { text: `No ${many} match${where}.`, points: [], followUps: [], confidence: 0.85, topic };
  const shown = rows.slice(0, 12).map(name);
  const text = `${count.toLocaleString('en-US')} ${count === 1 ? one : many} match${count === 1 ? 'es' : ''}${where}: ${list(count > 12 ? [...shown, `${(count - 12).toLocaleString('en-US')} more`] : shown)}.`;
  const points: string[] = [];
  const total = realRows(model, p.table);
  if (total) points.push(`That is ${((count / total) * 100).toFixed(1).replace(/\.0$/, '')}% of all ${total.toLocaleString('en-US')} ${many}.`);
  return { text, points, followUps: [`how many ${many}${where}`], confidence: 0.85, topic };
}
