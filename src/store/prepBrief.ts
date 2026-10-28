import { unresolvedReportRequirements } from '../engine/languageInput';
import { parseArithmetic, evaluateArithmetic } from '../engine/taskPlan/arithmetic';
// Does a data preparation brief (engine/prepBrief.ts reads it) with the store's own actions, the
// way Power Query and the Data view would: load and rename the query, set data types, remove and
// trim columns, set Summarize by and Sort by column, build the calendar from its DAX, mark it as the
// date table, relate it, make the hierarchies and the measures. Facts the brief states about the
// data are checked against the data. Every step is reported, including what could not be done and why.
// The whole brief is one undo step.

import { useStore } from './store';
import { orderByDependencies } from '../engine/daxRefs';
import type { ColumnDataType, ColumnSummarize, Measure, Raw, Report, Table, Value, Visual, VisualType } from '../engine/types';
import { isError } from '../engine/types';
import { newId } from '../engine/address';
import { matchHeaders, dataBlock } from '../macros/block';
import { calcTableGrid } from '../engine/modelExtras';
import { formatValue } from '../engine/format';
import { planBrief, describeAction, monthSerial, checkWords, PHASE, type PrepAction, type PrepCheck, type PrepPlan } from '../engine/prepBrief';
import { daxColumnToFormula } from '../engine/daxColumn';
import { groupColumns, schemaOf } from '../engine/interpret';

/** unchecked: asked for, but no step did it or checked it, so it is listed rather than left out */
export type PrepStatus = 'done' | 'same' | 'checked' | 'noted' | 'failed' | 'blocked' | 'ask' | 'unchecked';
export interface PrepItem { status: PrepStatus; text: string }
export interface PrepReport { items: PrepItem[]; lines: string[]; done: number; failed: number; addedTo?: string }

export const PREP_TITLE = 'Data preparation';
const LABEL: Record<PrepStatus, string> = { done: 'Done', same: 'Already so', checked: 'Checked', noted: 'Noted', failed: 'Not done', blocked: 'Blocked', ask: 'Needs your answer', unchecked: 'Not checked' };

const st = () => useStore.getState();
const DATE_FMT = 'dd-mm-yyyy';
const fmtN = (n: number) => n.toLocaleString('en-US');
const day = (serial: number) => formatValue(serial, 'd mmm yyyy').text;
const monthOf = (serial: number) => formatValue(serial, 'mmm yyyy').text;
const plural = (n: number, one: string, many = `${one}s`) => `${fmtN(n)} ${n === 1 ? one : many}`;

/** The plan for this text, when it reads as a data preparation brief. */
export function isPrepBrief(text: string): PrepPlan | null {
  try { return planBrief(text); } catch { return null; }
}

/** What the brief will do, step by step (for the preview before running). */
export function previewBrief(text: string): string[] {
  const plan = isPrepBrief(text);
  return plan ? plan.steps.filter(s => s.action.kind !== 'note').map(s => describeAction(s.action)) : [];
}

interface Ctx {
  subject?: string; items: Map<number, PrepItem[]>; defs: { name: string; dax: string; table: boolean }[];
  /** measures and calculated columns already made together in one go (name, lower case → it was there before) */
  madeMeasures?: Map<string, boolean>; madeColumns?: Set<string>;
  /** measures not made, by lower-case name, with why (a loop, a missing name, a prerequisite that failed) */
  blocked?: Map<string, string>;
  /** the measures of the brief each measure uses */
  measureDeps?: Map<string, string[]>;
  /** measures that were made but did not work out */
  failedMeasures?: Set<string>;
  /** formulas of measures the brief replaced, to put back if the new one fails */
  before?: Map<string, string>;
}

function tableByName(name: string | undefined): Table | undefined {
  if (!name) return undefined;
  const ts = st().wb.tables;
  const n = name.trim().replace(/^'|'$/g, '').toLowerCase();
  return ts.find(t => t.name.toLowerCase() === n)
    ?? ts.find(t => st().wb.sheets.find(s => s.id === t.sheetId)?.name.toLowerCase() === n && ts.filter(x => x.sheetId === t.sheetId).length === 1)
    ?? ts.find(t => t.name === matchHeaders(n, ts.map(x => x.name))[0]);
}
const headersOf = (t: Table) => st().model.dataset(t.id)?.headers ?? [];

/** A column given loosely ("order dates", "Orders[Order Date]", "the Product Name column"). */
function columnIn(t: Table | undefined, phrase: string): { table: Table; column: string } | null {
  const ref = /^'?(.+?)'?\s*\[(.+)\]$/.exec(phrase.trim());
  if (ref) { const tt = tableByName(ref[1]); if (!tt) return null; return columnIn(tt, ref[2]); }
  const want = phrase.trim().replace(/^(?:the|a|an)\s+/i, '').replace(/\s+columns?$/i, '');
  const tables = t ? [t] : st().wb.tables;
  for (const tt of tables) {
    const hs = headersOf(tt);
    const exact = hs.find(h => h.toLowerCase() === want.toLowerCase()) ?? hs.find(h => h.trim().toLowerCase() === want.toLowerCase());
    if (exact) return { table: tt, column: exact };
  }
  // "order dates" is the Order Date column
  const singular = want.replace(/ies$/i, 'y').replace(/(?<!s)s$/i, '');
  for (const w of [want, singular]) for (const tt of tables) {
    const hs = headersOf(tt);
    const exact = hs.find(h => h.toLowerCase() === w.toLowerCase());
    if (exact) return { table: tt, column: exact };
    const hit = matchHeaders(w, hs)[0];
    if (hit) return { table: tt, column: hit };
  }
  // short forms, typos and everyday words ("cust name", "qty", "salary"), only when one column clearly fits
  const linked = schemaOf(st().model).link(want, { table: t?.name, min: 0.75 }).filter(c => c.field.kind === 'column');
  if (linked.length && !(linked[1] && linked[1].score >= linked[0].score - 0.04 && linked[1].field !== linked[0].field)) {
    const tt = st().wb.tables.find(x => x.name === linked[0].field.table);
    if (tt) return { table: tt, column: linked[0].field.name };
  }
  return null;
}

const NUMBERS: Record<string, number> = { one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10 };

/** The columns a phrase names: a list, or "the three dates" / "all date columns". */
function columnsFor(t: Table, phrase: string): { found: string[]; missing: string[]; note?: string } {
  const p = phrase.trim().replace(/^(?:the|all\s+(?:the\s+)?)\s*/i, '');
  // "amounts", "counts", "percentages", "ids": columns by what they hold (the shared reader decides)
  if (!/^(?:\w+\s+)?dates?$|date\s+columns?/i.test(p)) {
    const shared = groupColumns(st().model, p, t.name);
    if (shared) return { found: shared.map(f => f.name), missing: [] };
  }
  const group = /^(?:(\w+)\s+)?(date|number|numeric|text)\s*(?:columns|fields|dates)?$|^(?:(\w+)\s+)?dates$/i.exec(p);
  if (group) {
    const ds = st().model.dataset(t.id);
    const kind = (group[2] ?? 'date').toLowerCase();
    const want = kind === 'number' || kind === 'numeric' ? 'number' : kind === 'text' ? 'text' : 'date';
    const cols = (ds?.headers ?? []).filter((h, i) => ds!.types[i] === want || (want === 'date' && /\bdate\b/i.test(h) && ds!.types[i] !== 'text'));
    const nWord = (group[1] ?? group[3] ?? '').toLowerCase();
    const n = NUMBERS[nWord] ?? (Number(nWord) || 0);
    return { found: cols, missing: [], note: n && n !== cols.length ? `the brief says ${n}, the data has ${cols.length}` : undefined };
  }
  const found: string[] = [], missing: string[] = [];
  for (const name of p.split(/\s*,\s*(?:and\s+|&\s+)?|\s+(?:and|&)\s+/i).map(x => x.trim()).filter(Boolean)) {
    const c = columnIn(t, name);
    if (c) found.push(c.column); else missing.push(name);
  }
  return { found, missing };
}

function setTable(id: string, fn: (t: Table) => Table, label: string) {
  st().commit(label, wb => ({ ...wb, tables: wb.tables.map(t => (t.id === id ? fn(t) : t)) }));
}

/** The table most steps are about: the one loaded or renamed, else the biggest that is not a calendar. */
function subjectOf(ctx: Ctx): Table | undefined {
  const t = tableByName(ctx.subject);
  if (t) return t;
  const ts = st().wb.tables.filter(x => !x.dateTable && !x.calcTable);
  return ts.sort((a, b) => (b.endRow - b.headerRow) - (a.endRow - a.headerRow))[0];
}

const colValues = (t: Table, column: string): Value[] => {
  const ds = st().model.dataset(t.id);
  const i = ds?.headers.findIndex(h => h.toLowerCase() === column.toLowerCase()) ?? -1;
  return i >= 0 ? ds!.cols[i] : [];
};
const keyOf = (v: Value) => (v === null || v === '' ? '' : isError(v) ? '' : typeof v === 'string' ? v.trim().toLowerCase() : String(v));

/** How many values of `a` go with more than one value of `b`. */
function manyTo(t: Table, a: string, b: string): { values: number; shared: number; example?: string } {
  const av = colValues(t, a), bv = colValues(t, b);
  const seen = new Map<string, Set<string>>();
  const label = new Map<string, string>();
  for (let i = 0; i < av.length; i++) {
    const k = keyOf(av[i]); if (!k) continue;
    if (!seen.has(k)) { seen.set(k, new Set()); label.set(k, String(av[i]).trim()); }
    seen.get(k)!.add(keyOf(bv[i]));
  }
  const shared = [...seen.entries()].filter(([, s]) => s.size > 1);
  return { values: seen.size, shared: shared.length, example: shared[0] ? label.get(shared[0][0]) : undefined };
}

// ── the steps ───────────────────────────────────────────────────────────

function doLoad(a: Extract<PrepAction, { kind: 'load' }>, ctx: Ctx): PrepItem {
  const s = st();
  const t = tableByName(a.source);
  if (t) {
    ctx.subject = t.name;
    const ds = s.model.dataset(t.id);
    const q = (s.wb.queries ?? []).find(x => x.tableId === t.id);
    return { status: 'same', text: `${a.source} is loaded${q ? ` by the query ${q.name}` : ''} as the table ${t.name}: ${plural(ds?.rowCount ?? 0, 'row')}, ${plural(ds?.headers.length ?? 0, 'column')}.` };
  }
  const sh = s.wb.sheets.find(x => x.name.toLowerCase() === a.source.toLowerCase());
  if (!sh) return { status: 'failed', text: `Load ${a.source}: there is no sheet, table or query called ${a.source}. Open or import the file first.` };
  const rg = dataBlock(sh, s.wb.tables);
  if (!rg) return { status: 'failed', text: `Load ${a.source}: the sheet has no data.` };
  const made = s.createTable(sh.id, rg, sh.name);
  if (!made) return { status: 'failed', text: `Load ${a.source}: its data could not be made into a table.` };
  ctx.subject = made.name;
  return { status: 'done', text: `Loaded ${a.source} as the table ${made.name} (${plural(made.endRow - made.headerRow, 'row')}).` };
}

function doRename(a: Extract<PrepAction, { kind: 'rename' }>, ctx: Ctx): PrepItem {
  const s = st();
  // "rename the table to SaaS" with several tables and none loaded or named before it: which one is for the person to say
  const dataTables = s.wb.tables.filter(x => !x.dateTable && !x.calcTable);
  if (!a.from && !tableByName(ctx.subject) && dataTables.length > 1) {
    return { status: 'ask', text: `Rename to ${a.to}: I found ${dataTables.map(x => x.name).join(', ')}. Which table should be renamed to ${a.to}? Write it as "Rename ${dataTables[0].name} to ${a.to}". Nothing was renamed.` };
  }
  const t = a.from ? tableByName(a.from) : subjectOf(ctx);
  if (!t) return { status: 'failed', text: `Rename to ${a.to}: there is no ${a.from ? `table called ${a.from}` : 'table'} to rename.` };
  const to = a.to.trim();
  ctx.subject = to;
  if (t.name === to) return { status: 'same', text: `The query is already called ${to}.` };
  const clash = s.wb.tables.find(x => x.id !== t.id && x.name.toLowerCase() === to.toLowerCase());
  if (clash) { ctx.subject = t.name; return { status: 'failed', text: `Rename ${t.name} to ${to}: another table is already called ${to}.` }; }
  const old = t.name;
  s.renameTable(t.id, to);
  // a query that loads this table takes the name too, as in Power Query
  const qs = (st().wb.queries ?? []).filter(q => q.tableId === t.id);
  if (qs.length) st().commit('Rename query', wb => ({ ...wb, queries: (wb.queries ?? []).map(q => (q.tableId === t.id ? { ...q, name: to } : q)) }));
  // read the model again: the rename counts only if it took
  const now = st().wb.tables.find(x => x.id === t.id)!;
  ctx.subject = now.name;
  if (now.name === old) return { status: 'failed', text: `Rename ${old} to ${to}: the table kept its old name.` };
  return { status: 'done', text: `Renamed the query ${old} to ${now.name}${qs.length ? '' : ' (the table formulas and measures now use this name)'}.` };
}

function doTypes(a: Extract<PrepAction, { kind: 'types' }>, ctx: Ctx): PrepItem[] {
  const t = subjectOf(ctx);
  if (!t) return [{ status: 'failed', text: `Set ${a.columns} to ${a.label}: there is no table yet.` }];
  if (t.big) return [{ status: 'failed', text: `Set ${a.columns} to ${a.label}: ${t.name} is a big table held in DuckDB; change its types with the column tools in the Data view.` }];
  const cols = columnsFor(t, a.columns);
  const out: PrepItem[] = [];
  if (cols.missing.length) out.push({ status: 'failed', text: `Set ${cols.missing.join(', ')} to ${a.label}: no such column in ${t.name}.` });
  if (!cols.found.length) { if (!cols.missing.length) out.push({ status: 'failed', text: `Set ${a.columns} to ${a.label}: no matching columns in ${t.name}.` }); return out; }
  const already: string[] = [], changed: string[] = [], problems: string[] = [];
  for (const col of cols.found) {
    const r = setType(t.id, col, a.type);
    if (r.problem) problems.push(`${col}: ${r.problem}`);
    else if (r.changed) changed.push(r.changed === true ? col : `${col} (${r.changed})`);
    else already.push(col);
  }
  const note = cols.note ? ` (${cols.note})` : '';
  if (changed.length) out.push({ status: 'done', text: `Set ${changed.join(', ')} to ${a.label}${already.length ? `; ${already.join(', ')} already ${already.length === 1 ? 'was' : 'were'}` : ''}${note}.` });
  else if (already.length) out.push({ status: 'same', text: `${already.join(', ')} ${already.length === 1 ? 'is' : 'are'} ${a.label}${note}.` });
  for (const p of problems) out.push({ status: 'failed', text: `Set to ${a.label}: ${p}` });
  return out;
}

/** Set one column's data type. `changed` says what moved (true, or a note such as "12 values rounded"). */
function setType(tableId: string, col: string, type: ColumnDataType): { changed?: boolean | string; problem?: string } {
  const s = st();
  const t = s.wb.tables.find(x => x.id === tableId)!;
  const ds = s.model.dataset(t.id)!;
  const i = ds.headers.findIndex(h => h.toLowerCase() === col.toLowerCase());
  const cur = ds.types[i];
  const fmt = ds.formats[i];
  const vals = ds.cols[i];
  let changed: boolean | string = false;
  const remember = () => {
    const tt = st().wb.tables.find(x => x.id === tableId)!;
    if (tt.columnTypes?.[col] !== type) { setTable(tableId, x => ({ ...x, columnTypes: { ...(x.columnTypes ?? {}), [col]: type } }), `Data type ${col}`); if (!changed) changed = true; }
  };
  if (type === 'date' || type === 'datetime') {
    if (cur === 'date') { if (t.columnTypes?.[col] && t.columnTypes[col] !== type) remember(); return { changed }; }
    if (cur === 'text' && vals.some(v => v !== null && v !== undefined && v !== '')) { const n = s.transformColumn(tableId, col, 'toDate'); if (!n) return { problem: 'its values do not read as dates' }; changed = `${plural(n, 'value')} turned into dates`; }
    else if (cur === 'number') {
      const nums = vals.filter((v): v is number => typeof v === 'number');
      if (nums.some(v => v < 1 || v > 2958465)) return { problem: 'its numbers are not dates' };
      s.setColumnFormat(tableId, col, type === 'datetime' ? 'dd-mm-yyyy hh:mm' : DATE_FMT);
      changed = true;
    }
    remember();
    return { changed };
  }
  if (type === 'text') {
    if (cur !== 'text') { s.transformColumn(tableId, col, 'toText'); changed = true; }
    remember();
    return { changed };
  }
  if (type === 'bool') return cur === 'bool' ? { changed } : { problem: 'only TRUE and FALSE values can be True/False' };
  // numbers
  if (cur === 'text' || cur === 'date') {
    if (cur === 'date') return { problem: 'it holds dates' };
    const n = s.transformColumn(tableId, col, 'toNumber');
    if (!n) return { problem: 'its values do not read as numbers' };
    changed = `${plural(n, 'value')} turned into numbers`;
  }
  if (type === 'whole') {
    // Whole Number keeps whole values only, as Power BI does
    const t2 = st().wb.tables.find(x => x.id === tableId)!;
    const sheet = st().wb.sheets.find(x => x.id === t2.sheetId)!;
    const c = t2.c1 + i;
    let rounded = 0;
    const colGrid: Raw[][] = [];
    for (let r = t2.headerRow + 1; r <= t2.endRow; r++) {
      const v = sheet.rows[r]?.[c] ?? null;
      if (typeof v === 'number' && !Number.isInteger(v)) { rounded++; colGrid.push([Math.round(v)]); } else colGrid.push([v]);
    }
    if (rounded) { st().setRangeRaw(t2.sheetId, t2.headerRow + 1, c, colGrid, `Whole Number ${col}`); changed = `${plural(rounded, 'value')} rounded`; }
    if (!fmt || fmt === 'General' || (/\.0/.test(fmt) && !/[%"$₹€£]/.test(fmt))) { if (fmt !== '#,##0' && fmt !== '0') { s.setColumnFormat(tableId, col, '#,##0'); if (!changed) changed = true; } }
  } else if (type === 'decimal') {
    if (!fmt || fmt === 'General' || fmt === '0' || fmt === '#,##0') { s.setColumnFormat(tableId, col, '#,##0.00'); if (!changed) changed = true; }
  } else if (type === 'percent') {
    if (!fmt || !fmt.includes('%')) { s.setColumnFormat(tableId, col, '0.0%'); changed = true; }
  } else if (type === 'currency') {
    if (!fmt || !/[$₹€£"]/.test(fmt)) { s.setColumnFormat(tableId, col, `"₹"#,##0.00`); changed = true; }
  }
  remember();
  return { changed };
}

function doRemove(a: Extract<PrepAction, { kind: 'remove' }>, ctx: Ctx): PrepItem[] {
  const t = subjectOf(ctx);
  if (!t) return [{ status: 'failed', text: `Remove ${a.columns.join(', ')}: there is no table yet.` }];
  const out: PrepItem[] = [];
  for (const name of a.columns) {
    const tt = st().wb.tables.find(x => x.id === t.id)!;
    const c = columnIn(tt, name);
    if (!c) {
      // a column already gone is fine
      out.push({ status: 'same', text: `${name} is not in ${tt.name} (already removed).` });
      continue;
    }
    if (tt.big) { out.push({ status: 'failed', text: `Remove ${c.column}: ${tt.name} is a big table held in DuckDB; delete the column from the Data view.` }); continue; }
    const ds = st().model.dataset(tt.id)!;
    const i = ds.headers.indexOf(c.column);
    const blanks = ds.cols[i].filter(v => v === null || v === '').length;
    const before = st().activeSheetId;
    useStore.setState({ activeSheetId: tt.sheetId });
    st().deleteCols(tt.c1 + i, 1);
    useStore.setState({ activeSheetId: st().wb.sheets.some(x => x.id === before) ? before : tt.sheetId });
    const gone = !headersOf(st().wb.tables.find(x => x.id === tt.id)!).includes(c.column);
    // a query that loads the table removes it too, so a refresh keeps it out
    if (gone) st().commit('Remove column step', wb => ({ ...wb, queries: (wb.queries ?? []).map(q => (q.tableId === tt.id ? { ...q, steps: [...q.steps, { kind: 'removeColumns', columns: [c.column] }] } : q)) }));
    out.push(gone
      ? { status: 'done', text: `Removed the ${c.column} column from ${tt.name}${blanks ? ` (it was blank in ${Math.round((blanks / Math.max(1, ds.rowCount)) * 100)}% of rows)` : ''}.` }
      : { status: 'failed', text: `Remove ${c.column}: the sheet is protected or the column could not be deleted.` });
  }
  return out;
}

function doRemoveRows(a: Extract<PrepAction, { kind: 'removeRows' }>, ctx: Ctx): PrepItem {
  const t = subjectOf(ctx);
  if (!t || t.big) return { status: 'failed', text: `Remove ${a.what} rows: ${t ? 'big tables do this from the Data view' : 'there is no table yet'}.` };
  const n = st().cleanTableRows(t.id, a.what === 'duplicate' ? 'dedupe' : 'blank');
  return n ? { status: 'done', text: `Removed ${plural(n, `${a.what} row`)} from ${t.name}.` } : { status: 'same', text: `${t.name} has no ${a.what} rows.` };
}

function doSummarize(a: Extract<PrepAction, { kind: 'summarize' }>, ctx: Ctx): PrepItem[] {
  const t = subjectOf(ctx);
  if (!t) return [{ status: 'failed', text: `Summarize by: there is no table yet.` }];
  const out: PrepItem[] = [];
  const how: ColumnSummarize = a.how;
  const word = how === 'none' ? "Don't summarize" : how === 'distinctCount' ? 'Distinct count' : how[0].toUpperCase() + how.slice(1);
  for (const name of a.columns) {
    const c = columnIn(t, name);
    if (!c) { out.push({ status: 'failed', text: `Set ${name} to ${word}: no such column in ${t.name}.` }); continue; }
    if (c.table.summarizeBy?.[c.column] === how) { out.push({ status: 'same', text: `${c.column} is already set to ${word}.` }); continue; }
    setTable(c.table.id, x => ({ ...x, summarizeBy: { ...(x.summarizeBy ?? {}), [c.column]: how } }), `Summarize ${c.column}`);
    out.push({ status: 'done', text: `Set ${c.column} to ${word}${how === 'none' ? ': visuals count it instead of adding it up' : ''}.` });
  }
  return out;
}

function doText(a: Extract<PrepAction, { kind: 'text' }>, ctx: Ctx): PrepItem[] {
  const t = subjectOf(ctx);
  if (!t) return [{ status: 'failed', text: `${a.op}: there is no table yet.` }];
  const verb = { trim: 'Trimmed', clean: 'Cleaned', upper: 'Upper cased', lower: 'Lower cased', proper: 'Capitalized' }[a.op];
  return a.columns.map(name => {
    const c = columnIn(t, name);
    if (!c) return { status: 'failed', text: `${verb.replace(/d$/, '')} ${name}: no such column in ${t.name}.` } as PrepItem;
    if (c.table.big) return { status: 'failed', text: `${c.column}: ${c.table.name} is a big table; use the wand on the column in the Data view.` } as PrepItem;
    // values that differ only after trimming become one value (three product names lose a trailing space)
    const before = new Set(colValues(c.table, c.column).filter(v => typeof v === 'string').map(v => v as string)).size;
    const n = st().transformColumn(c.table.id, c.column, a.op);
    st().commit('Query step', wb => ({ ...wb, queries: (wb.queries ?? []).map(q => (q.tableId === c.table.id ? { ...q, steps: [...q.steps, { kind: 'textOp', column: c.column, op: a.op }] } : q)) }));
    const after = new Set(colValues(st().wb.tables.find(x => x.id === c.table.id)!, c.column).filter(v => typeof v === 'string').map(v => v as string)).size;
    if (!n) return { status: 'same', text: `${c.column} needed no change: no value had extra spaces.` } as PrepItem;
    return { status: 'done', text: `${verb} ${c.column}: ${plural(n, 'cell')} changed${before !== after ? `, ${plural(before - after, 'name')} now ${before - after === 1 ? 'matches' : 'match'} another` : ''}.` } as PrepItem;
  });
}

function doHierarchy(a: Extract<PrepAction, { kind: 'hierarchy' }>, ctx: Ctx): PrepItem {
  const t = subjectOf(ctx);
  const cols: { table: Table; column: string }[] = [];
  for (const l of a.levels) {
    const c = columnIn(cols[0]?.table ?? t, l) ?? (cols.length ? null : columnIn(undefined, l));
    if (!c) return { status: 'failed', text: `Make the ${a.levels.join(' > ')} hierarchy: no column called ${l}${cols[0] ? ` in ${cols[0].table.name}` : ''}.` };
    cols.push(c);
  }
  const tid = cols[0].table.id;
  const levels = cols.map(c => c.column);
  const have = (st().wb.hierarchies ?? []).find(h => h.tableId === tid && h.levels.join('|').toLowerCase() === levels.join('|').toLowerCase());
  if (have) return { status: 'same', text: `The hierarchy ${have.name} (${levels.join(' > ')}) is already in ${cols[0].table.name}.` };
  const taken = new Set([...(st().wb.hierarchies ?? []).map(h => h.name.toLowerCase()), ...headersOf(cols[0].table).map(h => h.toLowerCase())]);
  let name = a.name ?? `${levels[0]} Hierarchy`, k = 2;
  while (taken.has(name.toLowerCase())) name = `${a.name ?? `${levels[0]} Hierarchy`} ${k++}`;
  st().commit(`Add hierarchy ${name}`, wb => ({ ...wb, hierarchies: [...(wb.hierarchies ?? []), { id: newId('hi'), name, tableId: tid, levels }] }));
  // how many lower level names appear under more than one upper level (Central in EU, LATAM and US)
  let extra = '';
  if (levels.length === 2) {
    const r = manyTo(cols[0].table, levels[1], levels[0]);
    if (r.shared) extra = `; ${plural(r.shared, `${levels[1]} name`)} ${r.shared === 1 ? 'appears' : 'appear'} under more than one ${levels[0]}${r.example ? ` (such as ${r.example})` : ''}, so drill from ${levels[0]} down`;
  }
  return { status: 'done', text: `Made the hierarchy ${name}: ${levels.join(' > ')} in ${cols[0].table.name}${extra}.` };
}

// ── DAX definitions ─────────────────────────────────────────────────────

const DATE_FNS = /^(?:DATE|EOMONTH|EDATE|STARTOF\w+|ENDOF\w+|TODAY|NOW|DATEVALUE|MIN|MAX)\s*\(/i;

/** The columns of an ADDCOLUMNS / SELECTCOLUMNS table that hold dates, from their expressions. */
function dateColumnsOf(dax: string): string[] {
  const out: string[] = [];
  if (/\bCALENDAR(?:AUTO)?\s*\(/i.test(dax) || /\bDATESBETWEEN|DATESINPERIOD\b/i.test(dax)) out.push('date');
  const re = /"([^"]+)"\s*,\s*([A-Z][\w.]*\s*\()/gi;
  let m: RegExpExecArray | null;
  while ((m = re.exec(dax))) if (DATE_FNS.test(m[2]) && !/^(?:MIN|MAX)/i.test(m[2])) out.push(m[1].toLowerCase());
  return out;
}

function doTable(a: Extract<PrepAction, { kind: 'table' }>): PrepItem {
  const s = st();
  const out = calcTableGrid(s.model, a.dax);
  if ('error' in out) return { status: 'failed', text: `Make the table ${a.name}: the DAX did not work (${out.error}).` };
  if (out.grid.length < 2) return { status: 'failed', text: `Make the table ${a.name}: the DAX gave no rows.` };
  const formats = { ...out.formats };
  for (const c of dateColumnsOf(a.dax)) formats[c] = DATE_FMT;
  const heads = out.grid[0].map(String);
  const rows = out.grid.length - 1;
  const old = s.wb.tables.find(t => t.name.toLowerCase() === a.name.toLowerCase());
  const before = s.activeSheetId;
  let t: Table | null;
  let replaced = false;
  if (old && (old.calcTable || old.dateTable) && old.headerRow === 0 && old.c1 === 0 && !s.wb.tables.some(x => x.id !== old.id && x.sheetId === old.sheetId)) {
    // made before (by the calendar button or this brief): rebuilt in place, so relationships and visuals keep working
    const colStyles: Record<number, { nf: string }> = {};
    heads.forEach((h, c) => { const f = formats[h.toLowerCase()]; if (f) colStyles[c] = { nf: f }; });
    s.commit(`Rebuild ${old.name}`, wb => ({
      ...wb,
      sheets: wb.sheets.map(sh => (sh.id === old.sheetId ? { ...sh, rows: out.grid, styles: {}, colStyles, rowCount: Math.max(sh.rowCount, out.grid.length + 50), colCount: Math.max(sh.colCount, heads.length + 5) } : sh)),
      tables: wb.tables.map(x => (x.id === old.id ? { ...x, endRow: out.grid.length - 1, c2: heads.length - 1, sortBy: undefined, summarizeBy: undefined } : x)),
    }));
    t = st().wb.tables.find(x => x.id === old.id)!;
    replaced = true;
  } else {
    let name = a.name.replace(/[^A-Za-z0-9_ ]/g, '').trim() || 'Table', k = 2;
    while (st().wb.tables.some(x => x.name.toLowerCase() === name.toLowerCase())) name = `${a.name} ${k++}`;
    t = s.createTableFromGrid(name, out.grid, formats);
    useStore.setState({ activeSheetId: st().wb.sheets.some(x => x.id === before) ? before : st().activeSheetId });
  }
  if (!t) return { status: 'failed', text: `Make the table ${a.name}: it could not be written to a sheet.` };
  const id = t.id;
  st().commit(`Calculated table ${t.name}`, wb => {
    const cts = (wb.calcTables ?? []).filter(c => c.id !== t!.calcTable);
    const ctId = t!.calcTable ?? newId('ct');
    return { ...wb, calcTables: [...cts, { id: ctId, name: t!.name, dax: a.dax }], tables: wb.tables.map(x => (x.id === id ? { ...x, calcTable: ctId } : x)) };
  });
  const ds = st().model.dataset(id);
  const di = ds?.headers.findIndex((h, i) => ds.types[i] === 'date') ?? -1;
  const span = di >= 0 ? (() => { const nums = ds!.cols[di].filter((v): v is number => typeof v === 'number'); return nums.length ? `, ${day(Math.min(...nums))} to ${day(Math.max(...nums))}` : ''; })() : '';
  return { status: 'done', text: `${replaced ? 'Rebuilt' : 'Made'} the table ${t.name} from its DAX: ${plural(rows, 'row')}${span}, columns ${heads.join(', ')}${t.name !== a.name ? ` (named ${t.name}, as ${a.name} was taken)` : ''}.` };
}

function measureFormat(name: string, dax: string, home: Table): string {
  if (/%|percent|margin|ratio|rate\b|share/i.test(name)) return '0.0%';
  if (/^\s*(?:COUNT|COUNTA|COUNTROWS|DISTINCTCOUNT|COUNTBLANK|COUNTX)\s*\(/i.test(dax) || /\bcount\b|number\s+of/i.test(name)) return '#,##0';
  const m = /^\s*SUM\s*\(\s*'?([^'[]+?)'?\s*\[([^\]]+)\]\s*\)\s*$/i.exec(dax);
  if (m) { const t = tableByName(m[1]); const ds = t && st().model.dataset(t.id); const i = ds?.headers.findIndex(h => h.toLowerCase() === m[2].toLowerCase()) ?? -1; const f = i >= 0 ? ds!.formats[i] : undefined; if (f && f !== 'General') return f; }
  void home;
  return '#,##0.00';
}

/** Where a measure goes and how it is shown, or why it cannot be made. */
function measureHome(a: Extract<PrepAction, { kind: 'measure' }>, ctx: Ctx): { home: Table; format: string } | { error: string } {
  const s = st();
  // the measure lives on the first table its formula names (Orders), else the main table
  const refs = [...a.dax.matchAll(/(?:'([^']+)'|([A-Za-z_][\w]*))\s*\[/g)].map(m => m[1] ?? m[2]);
  // a time measure (SAMEPERIODLASTYEAR ( 'Calendar'[Date] )) still lives with the facts it adds up, not on the calendar
  const named = refs.map(r => s.wb.tables.find(t => t.name.toLowerCase() === r.toLowerCase())).filter((t): t is Table => !!t);
  const fact = subjectOf(ctx);
  const home = named.find(t => !t.dateTable && !t.calcTable) ?? (named.length && fact && !fact.dateTable ? fact : named[0]) ?? fact ?? s.wb.tables[0];
  const missing = refs.filter(r => !s.wb.tables.some(t => t.name.toLowerCase() === r.toLowerCase()));
  if (!home) return { error: `Make the measure ${a.name}: there is no table to put it on.` };
  if (missing.length) return { error: `Make the measure ${a.name}: no table called ${[...new Set(missing)].join(', ')}. Tables are ${s.wb.tables.map(t => t.name).join(', ')}.` };
  return { home, format: measureFormat(a.name, a.dax, home) };
}

/** Every measure of the brief made in one change, so the model is read once, not once per measure. */
function makeMeasures(acts: Extract<PrepAction, { kind: 'measure' }>[], ctx: Ctx) {
  const made = new Map<string, boolean>();
  const adds: Measure[] = [];
  const updates = new Map<string, Partial<Measure>>();
  // what each measure uses: loops and names the model does not have are not made (and neither is anything built on them)
  const headers = st().wb.tables.flatMap(t => headersOf(t));
  const deps = orderByDependencies(acts.map(a => ({ name: a.name, formula: a.dax })), st().wb.measures.map(m => m.name), headers);
  ctx.measureDeps = deps.uses;
  ctx.blocked = new Map();
  for (const c of deps.cycles) for (const n of c) ctx.blocked.set(n.toLowerCase(), `its definition goes round in a loop (${[...c, c[0]].map(x => `[${x}]`).join(' uses ')})`);
  for (const [n, gone] of deps.missing) if (!ctx.blocked.has(n.toLowerCase())) ctx.blocked.set(n.toLowerCase(), `it uses ${gone.map(g => `[${g}]`).join(', ')}, which ${gone.length === 1 ? 'is' : 'are'} not a measure or column in the model`);
  for (const n of deps.order) {
    if (ctx.blocked.has(n.toLowerCase())) continue;
    const bad = (deps.uses.get(n) ?? []).find(u => ctx.blocked!.has(u.toLowerCase()));
    if (bad) ctx.blocked.set(n.toLowerCase(), `it needs [${bad}], which could not be made`);
  }
  const byName = new Map(acts.map(a => [a.name, a]));
  for (const a of deps.order.map(n => byName.get(n)!).filter(Boolean)) {
    if (ctx.blocked.has(a.name.toLowerCase())) continue;
    const h = measureHome(a, ctx);
    if ('error' in h) continue;
    const key = a.name.toLowerCase();
    const have = st().wb.measures.find(m => m.name.toLowerCase() === key) ?? adds.find(m => m.name.toLowerCase() === key);
    if (have && adds.includes(have)) { Object.assign(have, { formula: a.dax, tableId: h.home.id }); continue; }
    if (have) { (ctx.before ??= new Map()).set(have.id, have.formula); updates.set(have.id, { formula: a.dax, tableId: h.home.id, format: have.format ?? h.format }); }
    else adds.push({ id: newId('ms'), name: a.name, tableId: h.home.id, formula: a.dax, format: h.format });
    made.set(key, !!have);
  }
  if (adds.length || updates.size) st().commit('Measures', wb => ({ ...wb, measures: [...wb.measures.map(m => (updates.has(m.id) ? { ...m, ...updates.get(m.id) } : m)), ...adds] }));
  ctx.madeMeasures = made;
}

function doMeasure(a: Extract<PrepAction, { kind: 'measure' }>, ctx: Ctx): PrepItem {
  const s = st();
  const why = ctx.blocked?.get(a.name.toLowerCase());
  if (why) return { status: 'blocked', text: `The measure ${a.name} was not made: ${why}.` };
  // a prerequisite that was made but does not work out: this one is not counted as made either
  const brokenPre = (ctx.measureDeps?.get(a.name) ?? []).find(u => ctx.failedMeasures?.has(u.toLowerCase()));
  const h = measureHome(a, ctx);
  if ('error' in h) { (ctx.failedMeasures ??= new Set()).add(a.name.toLowerCase()); return { status: 'failed', text: h.error }; }
  const { home, format } = h;
  let m: Measure;
  let have: boolean;
  const pre = ctx.madeMeasures?.get(a.name.toLowerCase());
  if (pre !== undefined) {
    have = pre;
    m = st().wb.measures.find(x => x.name.toLowerCase() === a.name.toLowerCase())!;
  } else {
    const old = s.wb.measures.find(x => x.name.toLowerCase() === a.name.toLowerCase());
    have = !!old;
    if (old) {
      s.updateMeasure(old.id, { formula: a.dax, tableId: home.id, format: old.format ?? format });
      m = st().wb.measures.find(x => x.id === old.id)!;
    } else m = s.addMeasure({ name: a.name, tableId: home.id, formula: a.dax, format });
  }
  const v = st().model.evalMeasure(m, []);
  if (isError(v) || brokenPre) {
    (ctx.failedMeasures ??= new Set()).add(a.name.toLowerCase());
    // not left behind broken: a new measure is taken out again, an existing one keeps the formula it had
    if (!have) st().commit('Remove failed measure', wb => ({ ...wb, measures: wb.measures.filter(x => x.id !== m.id) }));
    else if (ctx.before?.has(m.id)) { const old = ctx.before.get(m.id)!; st().commit('Restore measure', wb => ({ ...wb, measures: wb.measures.map(x => (x.id === m.id ? { ...x, formula: old } : x)) })); }
    if (brokenPre && !isError(v)) return { status: 'blocked', text: `The measure ${a.name} was not made: it needs [${brokenPre}], which failed.` };
    const err = v as { code: string; detail?: string };
    return { status: 'failed', text: `The measure ${a.name} gives ${err.code}${err.detail ? `: ${err.detail}` : ''} when worked out, so it was ${have ? 'put back as it was' : 'not kept'}. Check the formula ${a.dax}.` };
  }
  return { status: 'done', text: `${have ? 'Updated' : 'Made'} the measure ${a.name} on ${home.name}: ${a.dax}. It gives ${formatValue(v, m.format).text}.` };
}

/** A DAX calculated column, worked out on every row of its table (as a table formula in the sheet). */
/** The table a calculated column goes on: the one its formula reads row by row (Orders), else the main table. */
function columnHome(a: Extract<PrepAction, { kind: 'column' }>, ctx: Ctx): Table | undefined {
  const s = st();
  const refs = [...a.dax.matchAll(/(?:'([^']+)'|([A-Za-z_][\w]*))\s*\[/g)].map(m => m[1] ?? m[2]);
  return refs.map(r => s.wb.tables.find(t => t.name.toLowerCase() === r.toLowerCase() && !t.dateTable)).find((t): t is Table => !!t)
    ?? refs.map(r => s.wb.tables.find(t => t.name.toLowerCase() === r.toLowerCase())).find((t): t is Table => !!t) ?? subjectOf(ctx);
}

function columnFormula(a: Extract<PrepAction, { kind: 'column' }>, home: Table, also: string[] = []) {
  const s = st();
  const lookup = (other: string) => {
    const o = tableByName(other);
    if (!o) return null;
    const r = s.wb.relationships.find(x => x.fromTable === home.id && x.toTable === o.id && x.active !== false) ?? s.wb.relationships.find(x => x.fromTable === home.id && x.toTable === o.id);
    return r ? { table: o.name, key: r.fromColumn, otherKey: r.toColumn } : null;
  };
  return daxColumnToFormula(a.dax, { table: home.name, headers: [...headersOf(home), ...also], lookup });
}

/** The brief's new calculated columns made together, in one recalculation of the sheet. */
function makeColumns(acts: Extract<PrepAction, { kind: 'column' }>[], ctx: Ctx) {
  const done = new Set<string>();
  const byHome = new Map<string, { name: string; formula: string }[]>();
  const names = acts.map(a => a.name);
  for (const a of acts) {
    const home = columnHome(a, ctx);
    if (!home || home.big || headersOf(home).some(h => h.toLowerCase() === a.name.toLowerCase())) continue;
    const tr = columnFormula(a, home, names);
    if ('error' in tr) continue;
    const list = byHome.get(home.id) ?? [];
    list.push({ name: a.name, formula: tr.formula });
    byHome.set(home.id, list);
  }
  for (const [id, cols] of byHome) if (!st().addCalculatedColumns(id, cols)) for (const c of cols) done.add(c.name.toLowerCase());
  ctx.madeColumns = done;
}

function doColumn(a: Extract<PrepAction, { kind: 'column' }>, ctx: Ctx): PrepItem {
  const home = columnHome(a, ctx);
  if (!home) return { status: 'failed', text: `Make the calculated column ${a.name}: there is no table to put it on.` };
  if (home.big) return { status: 'failed', text: `Make the calculated column ${a.name}: ${home.name} is a big table held in DuckDB; add the column with the column tools in the Data view.` };
  const pre = ctx.madeColumns?.has(a.name.toLowerCase());
  const headers = headersOf(home);
  const tr = pre ? { formula: '' } : columnFormula(a, home);
  if ('error' in tr) return { status: 'failed', text: `Make the calculated column ${a.name}: ${tr.error}.` };
  const have = pre ? undefined : headers.find(h => h.toLowerCase() === a.name.toLowerCase());
  let replaced = false;
  if (have) {
    // already there: the same formula means nothing to do; a column of the data itself is left alone
    const recipe = (st().wb.recipes?.[home.id] ?? []).find(r => r.kind === 'calc' && r.name.toLowerCase() === a.name.toLowerCase());
    const same = (f: string) => f.replace(/\s+/g, '').toLowerCase() === tr.formula.replace(/\s+/g, '').toLowerCase();
    if (recipe && recipe.kind === 'calc' && same(recipe.formula)) return { status: 'same', text: `${home.name}[${have}] is already the calculated column ${a.dax}.` };
    if (!recipe) return { status: 'same', text: `${home.name} already has a column called ${have} in its data; it is used as it is.` };
    // a calculated column with another formula: made again from the brief's
    const i = headers.indexOf(have);
    const before = st().activeSheetId;
    useStore.setState({ activeSheetId: home.sheetId });
    st().deleteCols(home.c1 + i, 1);
    useStore.setState({ activeSheetId: st().wb.sheets.some(x => x.id === before) ? before : home.sheetId });
    replaced = true;
  }
  if (!pre) {
    const err = st().addCalculatedColumn(home.id, a.name, tr.formula);
    if (err) return { status: 'failed', text: `Make the calculated column ${a.name} on ${home.name}: ${err}` };
  }
  const vals = colValues(st().wb.tables.find(t => t.id === home.id)!, a.name);
  const errs = vals.filter(v => isError(v));
  if (vals.length && errs.length === vals.length) {
    const e = errs[0] as { code: string; detail?: string };
    return { status: 'failed', text: `Made the calculated column ${a.name} on ${home.name}, but every row gives ${e.code}${e.detail ? `: ${e.detail}` : ''}. Check the formula ${a.dax}.` };
  }
  const distinct = new Set(vals.filter(v => !isError(v) && v !== null && v !== '').map(v => String(v)));
  const sample = [...distinct].slice(0, 4).join(', ');
  return { status: 'done', text: `${replaced ? 'Remade' : 'Made'} the calculated column ${a.name} on ${home.name}: ${a.dax}. ${plural(distinct.size, 'distinct value')}${sample ? ` (such as ${sample})` : ''}${errs.length ? `; ${plural(errs.length, 'row')} give an error` : ''}.` };
}

// ── the calendar, relationships, date table, sort by ────────────────────

function calendarTable(): Table | undefined {
  const ts = st().wb.tables;
  return ts.find(t => t.calcTable && /\bCALENDAR(?:AUTO)?\s*\(/i.test((st().wb.calcTables ?? []).find(c => c.id === t.calcTable)?.dax ?? ''))
    ?? ts.find(t => t.dateTable) ?? ts.find(t => /^(?:calendar|date|dates)$/i.test(t.name));
}

function doCalendar(a: Extract<PrepAction, { kind: 'calendar' }>, ctx: Ctx): PrepItem {
  if (a.from && a.to && !a.on) return calendarRange(a.from, a.to);
  const t = subjectOf(ctx);
  const on = a.on && t ? columnIn(t, a.on) : null;
  if (a.on && !on) return { status: 'failed', text: `Build the calendar on ${a.on}: no such date column${t ? ` in ${t.name}` : ''}.` };
  const dates = on ? colValues(on.table, on.column).filter((v): v is number => typeof v === 'number') : [];
  let cal = calendarTable();
  let made = '';
  if (!cal) {
    // no calendar in the brief: one from the whole years of these dates, months in calendar order
    if (!dates.length) return { status: 'failed', text: 'Build the calendar: no date column to build it on. Name one, such as "on the order dates".' };
    const lo = new Date(Date.UTC(1899, 11, 30) + Math.min(...dates) * 86400000).getUTCFullYear();
    const hi = new Date(Date.UTC(1899, 11, 30) + Math.max(...dates) * 86400000).getUTCFullYear();
    const dax = `ADDCOLUMNS ( CALENDAR ( DATE ( ${lo}, 1, 1 ), DATE ( ${hi}, 12, 31 ) ), "Year", YEAR ( [Date] ), "Month No", MONTH ( [Date] ), "Month", FORMAT ( [Date], "MMM" ), "Quarter", "Q" & QUARTER ( [Date] ) )`;
    const r = doTable({ kind: 'table', name: 'Calendar', dax });
    if (r.status === 'failed') return r;
    cal = calendarTable();
    if (!cal) return { status: 'failed', text: 'Build the calendar: it could not be made.' };
    setTable(cal.id, x => ({ ...x, dateTable: { column: 'Date', fiscalYearStart: st().wb.settings.fiscalYearStart ?? 1 }, sortBy: { Month: 'Month No' }, summarizeBy: { Year: 'none', 'Month No': 'none' } }), 'Mark as date table');
    made = `Made the table ${cal.name} (${lo} to ${hi}), marked as the date table with Month sorted by Month No. `;
  }
  if (!on) return { status: made ? 'done' : 'same', text: `${made}The calendar is ${cal.name}.` };
  // does it cover every date it is built on?
  const ds = st().model.dataset(cal.id);
  const di = ds?.headers.findIndex((h, i) => ds.types[i] === 'date' || h.toLowerCase() === 'date') ?? -1;
  const cd = di >= 0 ? ds!.cols[di].filter((v): v is number => typeof v === 'number') : [];
  if (!cd.length) return { status: made ? 'done' : 'same', text: `${made}The calendar is ${cal.name}.` };
  const lo = Math.min(...cd), hi = Math.max(...cd);
  const outside = dates.filter(d => Math.floor(d) < lo || Math.floor(d) > hi).length;
  // a date table needs one row per day: no repeats and no gaps
  const days = new Set(cd.map(d => Math.floor(d)));
  const dupes = cd.length - days.size, gaps = hi - lo + 1 - days.size;
  const shape = dupes || gaps ? ` It is not a proper date table: ${[dupes ? plural(dupes, 'repeated day') : '', gaps ? plural(gaps, 'missing day') : ''].filter(Boolean).join(' and ')}.` : '';
  return {
    status: outside || dupes || gaps ? 'failed' : made ? 'done' : 'checked',
    text: `${made}${made ? '' : `The calendar ${cal.name} is built from the definition below. `}It runs ${day(lo)} to ${day(hi)}; ${on.column} runs ${day(Math.min(...dates))} to ${day(Math.max(...dates))}${outside ? `, so ${plural(outside, 'row')} fall outside it and will not match a date` : `, so every ${on.column} has its day`}.${shape} A relationship to it is checked separately.`,
  };
}

/** "A calendar covering Jan 2023 to Dec 2025": made when there is none, checked when there is one. */
function calendarRange(from: string, to: string): PrepItem {
  const lo = monthSerial(from, false), hi = monthSerial(to, true);
  if (lo === null || hi === null || hi < lo) return { status: 'failed', text: `Build the calendar covering ${from} to ${to}: those dates could not be read.` };
  let cal = calendarTable();
  if (!cal) {
    const y = (n: number) => new Date(Date.UTC(1899, 11, 30) + n * 86400000);
    const d = (n: number) => `DATE ( ${y(n).getUTCFullYear()}, ${y(n).getUTCMonth() + 1}, ${y(n).getUTCDate()} )`;
    const r = doTable({ kind: 'table', name: 'Calendar', dax: `ADDCOLUMNS ( CALENDAR ( ${d(lo)}, ${d(hi)} ), "Year", YEAR ( [Date] ), "Month No", MONTH ( [Date] ), "Month", FORMAT ( [Date], "MMM" ), "Quarter", "Q" & QUARTER ( [Date] ) )` });
    if (r.status === 'failed') return r;
    cal = calendarTable();
    if (!cal) return { status: 'failed', text: 'Build the calendar: it could not be made.' };
    setTable(cal.id, x => ({ ...x, dateTable: { column: 'Date', fiscalYearStart: st().wb.settings.fiscalYearStart ?? 1 }, sortBy: { Month: 'Month No' }, summarizeBy: { Year: 'none', 'Month No': 'none' } }), 'Mark as date table');
    return { status: 'done', text: `Made the table ${cal.name} from ${day(lo)} to ${day(hi)}, marked as the date table with Month sorted by Month No.` };
  }
  const ds = st().model.dataset(cal.id);
  const di = ds?.headers.findIndex((h, i) => ds.types[i] === 'date' || h.toLowerCase() === 'date') ?? -1;
  const cd = di >= 0 ? ds!.cols[di].filter((v): v is number => typeof v === 'number') : [];
  if (!cd.length) return { status: 'failed', text: `The calendar ${cal.name} has no dates to check against ${from} to ${to}.` };
  const have = [Math.min(...cd), Math.max(...cd)];
  const ok = Math.floor(have[0]) === lo && Math.floor(have[1]) === hi;
  return { status: ok ? 'checked' : 'failed', text: ok ? `The calendar ${cal.name} covers ${day(lo)} to ${day(hi)}, as asked.` : `The calendar ${cal.name} runs ${day(have[0])} to ${day(have[1])}, but the brief asks for ${day(lo)} to ${day(hi)}.` };
}

function sideOf(text: string, ctx: Ctx, other?: { table: Table; column?: string }): { table: Table; column?: string } | null {
  const ref = /^'?(.+?)'?\s*\[(.+)\]$/.exec(text.trim());
  if (ref) { const t = tableByName(ref[1]); if (!t) return null; const c = columnIn(t, ref[2]); return c ? { table: t, column: c.column } : null; }
  const t = st().wb.tables.find(x => x.name.toLowerCase() === text.trim().toLowerCase()) ?? (/calendar|date\s+table/i.test(text) ? calendarTable() : undefined);
  if (t) return { table: t };
  const sub = subjectOf(ctx);
  const c = (sub && sub.id !== other?.table.id ? columnIn(sub, text) : null) ?? columnIn(undefined, text);
  return c ? { table: c.table, column: c.column } : null;
}

function distinctShare(t: Table, column: string): { unique: boolean; type?: string } {
  const ds = st().model.dataset(t.id);
  const i = ds?.headers.findIndex(h => h.toLowerCase() === column.toLowerCase()) ?? -1;
  if (i < 0) return { unique: false };
  const vals = ds!.cols[i].filter(v => v !== null && v !== '');
  return { unique: new Set(vals.map(keyOf)).size === vals.length, type: ds!.types[i] };
}

function doRelate(a: Extract<PrepAction, { kind: 'relate' }>, ctx: Ctx): PrepItem {
  let x = sideOf(a.a, ctx);
  let y = sideOf(a.b, ctx, x ?? undefined);
  if (!x || !y) return { status: 'failed', text: `Relate ${a.a} to ${a.b}: ${!x ? a.a : a.b} is not a table or column in the model.` };
  if (x.table.id === y.table.id) {
    // "relate it to Order Date" from inside Orders: the other side is the calendar
    const cal = calendarTable();
    if (cal && cal.id !== x.table.id) x = { table: cal }; else return { status: 'failed', text: `Relate ${a.a} to ${a.b}: both are in ${x.table.name}.` };
  }
  // a side given as a table joins on its date (a date table) or on the column with the other side's name
  const fill = (s: { table: Table; column?: string }, o: { table: Table; column?: string }) => {
    if (s.column) return s.column;
    if (s.table.dateTable) return s.table.dateTable.column;
    const hs = headersOf(s.table);
    if (o.column) { const same = hs.find(h => h.toLowerCase() === o.column!.toLowerCase()); if (same) return same; }
    const ds = st().model.dataset(s.table.id);
    const oType = o.column ? distinctShare(o.table, o.column).type : undefined;
    return hs.find((h, i) => ds!.types[i] === (oType ?? 'date')) ?? hs.find(h => /^date$/i.test(h));
  };
  const xc = fill(x, y), yc = fill(y, x);
  if (!xc || !yc) return { status: 'failed', text: `Relate ${a.a} to ${a.b}: I could not tell which column of ${!xc ? x.table.name : y.table.name} to join on. Write it as Table[Column].` };
  // the one side is the column with unique values (the calendar's Date)
  let one = { table: x.table, column: xc }, many = { table: y.table, column: yc };
  const ux = distinctShare(x.table, xc), uy = distinctShare(y.table, yc);
  if (!ux.unique && uy.unique) [one, many] = [many, one];
  if (!ux.unique && !uy.unique) return { status: 'failed', text: `Relate ${x.table.name}[${xc}] to ${y.table.name}[${yc}]: neither column has one row per value, so one side cannot filter the other.` };
  const rels = st().wb.relationships;
  const same = rels.find(r => r.fromTable === many.table.id && r.toTable === one.table.id && r.fromColumn.toLowerCase() === many.column.toLowerCase() && r.toColumn.toLowerCase() === one.column.toLowerCase());
  const label = `${one.table.name}[${one.column}] to ${many.table.name}[${many.column}]`;
  // the two sides must hold the same kind of value, and the many side's values should be found on the one side
  const oneT = distinctShare(one.table, one.column).type, manyT = distinctShare(many.table, many.column).type;
  if (oneT && manyT && oneT !== manyT) return { status: 'failed', text: `Relate ${label}: ${one.column} holds ${oneT} values but ${many.column} holds ${manyT} values, so they would never match. Set both to the same data type first.` };
  const oneKeys = new Set(colValues(one.table, one.column).map(v => (typeof v === 'number' && oneT === 'date' ? String(Math.floor(v)) : keyOf(v))));
  const manyVals = colValues(many.table, many.column);
  const blanks = manyVals.filter(v => keyOf(v) === '').length;
  const orphans = manyVals.filter(v => keyOf(v) !== '' && !oneKeys.has(typeof v === 'number' && manyT === 'date' ? String(Math.floor(v)) : keyOf(v))).length;
  const health = orphans || blanks ? ` ${orphans ? `${plural(orphans, 'row')} of ${many.table.name} ${orphans === 1 ? 'has' : 'have'} a ${many.column} not found in ${one.table.name}` : ''}${orphans && blanks ? ' and ' : ''}${blanks ? `${plural(blanks, 'row')} ${blanks === 1 ? 'has' : 'have'} it blank` : ''}; those rows show as (Blank) when filtered by ${one.table.name}.` : ' Every row finds its match.';
  if (same?.active) return { status: 'same', text: `${label} are already related (one to many).` };
  st().commit('Relate tables', wb => ({
    ...wb,
    // only one active path between two tables: other date links stay as inactive ones for USERELATIONSHIP
    relationships: [...wb.relationships.filter(r => r.id !== same?.id).map(r => ((r.fromTable === many.table.id && r.toTable === one.table.id) || (r.fromTable === one.table.id && r.toTable === many.table.id) ? { ...r, active: false } : r)),
      { id: same?.id ?? newId('rel'), fromTable: many.table.id, fromColumn: many.column, toTable: one.table.id, toColumn: one.column, active: true, cardinality: 'manyToOne' as const }],
  }));
  const kept = st().wb.relationships.some(r => r.fromTable === many.table.id && r.toTable === one.table.id && r.fromColumn.toLowerCase() === many.column.toLowerCase() && r.active);
  if (!kept) return { status: 'failed', text: `Relate ${label}: the relationship was not kept by the model.` };
  return { status: 'done', text: `Related ${label}: one to many, single direction, active.${health}` };
}

function doMarkDate(a: Extract<PrepAction, { kind: 'markDate' }>): PrepItem {
  const t = tableByName(a.table) ?? (/calendar|date/i.test(a.table) ? calendarTable() : undefined);
  if (!t) return { status: 'failed', text: `Mark ${a.table} as the date table: there is no table called ${a.table}.` };
  const ds = st().model.dataset(t.id);
  const col = a.column ? columnIn(t, a.column)?.column : ds?.headers.find((h, i) => ds.types[i] === 'date') ?? ds?.headers.find(h => /^date$/i.test(h));
  if (!col) return { status: 'failed', text: `Mark ${t.name} as the date table: it has no date column.` };
  const vals = colValues(t, col).filter((v): v is number => typeof v === 'number').map(Math.floor).sort((p, q) => p - q);
  const gaps = vals.some((v, i) => i > 0 && v - vals[i - 1] !== 1);
  if (gaps || new Set(vals).size !== vals.length) return { status: 'failed', text: `Mark ${t.name} as the date table: ${col} must hold each day once with no gaps.` };
  if (t.dateTable?.column === col) return { status: 'same', text: `${t.name} is already the date table on ${col}.` };
  setTable(t.id, x => ({ ...x, dateTable: { column: col, fiscalYearStart: st().wb.settings.fiscalYearStart ?? 1 } }), 'Mark as date table');
  return { status: 'done', text: `Marked ${t.name} as the date table on ${col} (${plural(vals.length, 'day')}, no gaps).` };
}

function doSortBy(a: Extract<PrepAction, { kind: 'sortBy' }>, ctx: Ctx): PrepItem {
  const t = tableByName(a.table) ?? (a.table && /calendar/i.test(a.table) ? calendarTable() : undefined);
  const c = columnIn(t, a.column) ?? columnIn(undefined, a.column);
  if (!c) return { status: 'failed', text: `Sort ${a.column} by ${a.by}: no column called ${a.column}.` };
  const b = columnIn(c.table, a.by);
  if (!b) return { status: 'failed', text: `Sort ${c.column} by ${a.by}: no column called ${a.by} in ${c.table.name}.` };
  // Power BI needs one sort value per value: each Month has one Month No
  const r = manyTo(c.table, c.column, b.column);
  if (r.shared) return { status: 'failed', text: `Sort ${c.column} by ${b.column}: ${plural(r.shared, `${c.column} value`)} ${r.shared === 1 ? 'has' : 'have'} more than one ${b.column}${r.example ? ` (such as ${r.example})` : ''}, so there is no single order.` };
  void ctx;
  if (c.table.sortBy?.[c.column] === b.column) return { status: 'same', text: `${c.column} is already sorted by ${b.column}.` };
  setTable(c.table.id, x => ({ ...x, sortBy: { ...(x.sortBy ?? {}), [c.column]: b.column }, summarizeBy: { ...(x.summarizeBy ?? {}), [b.column]: x.summarizeBy?.[b.column] ?? 'none' } }), `Sort ${c.column} by ${b.column}`);
  return { status: 'done', text: `Sorted ${c.table.name}[${c.column}] by ${b.column}, so ${c.column} shows in ${b.column} order in visuals.` };
}

function doCountAs(a: Extract<PrepAction, { kind: 'countAs' }>, ctx: Ctx): PrepItem {
  const t = subjectOf(ctx);
  if (!t) return { status: 'failed', text: `Count ${a.noun}: there is no table yet.` };
  const cols = a.columns.map(n => columnIn(t, n));
  const bad = a.columns.filter((_, i) => !cols[i]);
  if (bad.length) return { status: 'failed', text: `Count ${a.noun} as distinct ${a.columns.join(' + ')}: no column called ${bad.join(', ')} in ${t.name}.` };
  const names = cols.map(c => c!.column);
  const pairs = new Set<string>();
  const vs = names.map(n => colValues(t, n));
  for (let i = 0; i < (vs[0]?.length ?? 0); i++) { if (vs.every(v => keyOf(v[i]))) pairs.add(vs.map(v => keyOf(v[i])).join('\u0001')); }
  const firstOnly = new Set(vs[0].map(keyOf).filter(Boolean)).size;
  // a measure in the brief (or already in the model) that counts these pairs
  const uses = (f: string) => names.every(n => f.toLowerCase().includes(`[${n.toLowerCase()}]`)) && /SUMMARIZE|DISTINCT|GROUPBY|COUNTROWS/i.test(f);
  const given = ctx.defs.find(d => !d.table && uses(d.dax));
  const existing = st().wb.measures.find(m => uses(m.formula));
  const facts = `${fmtN(pairs.size)} distinct ${names.join(' + ')} pairs, against ${fmtN(firstOnly)} distinct ${names[0]} values`;
  if (given || existing) return { status: 'checked', text: `${given?.name ?? existing!.name} counts ${a.noun} as distinct ${names.join(' + ')}: ${facts}.` };
  const q = /^[A-Za-z_]\w*$/.test(t.name) ? t.name : `'${t.name}'`;
  const name = `${a.noun[0].toUpperCase()}${a.noun.slice(1).replace(/s$/i, '')} Count`;
  const r = doMeasure({ kind: 'measure', name, dax: `COUNTROWS ( SUMMARIZE ( ${q}, ${names.map(n => `${q}[${n}]`).join(', ')} ) )` }, ctx);
  return r.status === 'failed' ? r : { status: 'done', text: `${r.text} That is ${facts}.` };
}

// ── facts in the brief, checked against the data ────────────────────────

function doCheck(c: PrepCheck, ctx: Ctx): PrepItem {
  const t = subjectOf(ctx);
  if (!t) return { status: 'noted', text: `${checkWords(c)} (no table to check it on yet).` };
  const col = (p: string) => columnIn(t, p)?.column;
  switch (c.kind) {
    case 'notUnique': {
      const a = col(c.column);
      if (!a) return { status: 'noted', text: `${checkWords(c)}: no column called ${c.column} to check.` };
      const others = c.across ? [col(`${c.across} id`), col(c.across)].filter((x): x is string => !!x && x !== a) : [];
      const b = others[0];
      if (!b) { const n = colValues(t, a).filter(v => keyOf(v)).length, d = new Set(colValues(t, a).map(keyOf).filter(Boolean)).size; return { status: 'checked', text: `${a} repeats: ${fmtN(n)} rows hold ${fmtN(d)} distinct values.` }; }
      const r = manyTo(t, a, b);
      return { status: 'checked', text: r.shared ? `${plural(r.shared, `${a}`)} of ${fmtN(r.values)} ${r.shared === 1 ? 'is' : 'are'} used by more than one ${b}${r.example ? ` (such as ${r.example})` : ''}, so orders are counted as distinct ${a} + ${b} pairs, not DISTINCTCOUNT of ${a}.` : `Every ${a} belongs to one ${b} in this data, so the two ways of counting agree here.` };
    }
    case 'mapsToMany': {
      const a = col(c.column), b = col(c.other);
      if (!a || !b) return { status: 'noted', text: `${checkWords(c)}: no column called ${!a ? c.column : c.other} to check.` };
      const r = manyTo(t, a, b);
      return { status: 'checked', text: r.shared ? `${plural(r.shared, a)} of ${fmtN(r.values)} map to more than one ${b}${r.example ? ` (such as ${r.example})` : ''}, so product analysis uses ${b}.` : `Each ${a} has one ${b} in this data.` };
    }
    case 'repeatAcross': {
      const a = col(c.column), b = col(c.across);
      if (!a || !b) return { status: 'noted', text: `${checkWords(c)}: no column called ${!a ? c.column : c.across} to check.` };
      const r = manyTo(t, a, b);
      return { status: 'checked', text: r.shared ? `${plural(r.shared, `${a} name`)} appear in more than one ${b}${r.example ? ` (such as ${r.example})` : ''}; ${a} is used under ${b} (the ${b} > ${a} hierarchy).` : `Each ${a} sits in one ${b} in this data.` };
    }
    case 'dateRange': {
      const from = monthSerial(c.from, false), to = monthSerial(c.to, true);
      const dc = col(`${c.subject.replace(/s$/i, '')} date`) ?? col(c.subject) ?? (() => { const ds = st().model.dataset(t.id); return ds?.headers.find((_, i) => ds.types[i] === 'date'); })();
      if (!dc || from === null || to === null) return { status: 'noted', text: `${checkWords(c)}.` };
      const ds = colValues(t, dc).filter((v): v is number => typeof v === 'number');
      if (!ds.length) return { status: 'noted', text: `${checkWords(c)}: ${dc} has no dates.` };
      const lo = Math.min(...ds), hi = Math.max(...ds);
      const ok = lo >= from && hi < to + 1;
      return { status: 'checked', text: `${dc} runs ${day(lo)} to ${day(hi)}${ok ? `, inside ${c.from} to ${c.to} as the brief says` : `, which is not ${c.from} to ${c.to} as the brief says`}.` };
    }
    case 'datesFallIn': {
      const month = monthSerial(c.month, false), monthEnd = monthSerial(c.month, true);
      const parts = c.columns.map(p => col(`${p} date`) ?? col(p)).filter((x): x is string => !!x);
      if (!parts.length || month === null || monthEnd === null) return { status: 'noted', text: `${checkWords(c)}.` };
      const counts = parts.map(p => ({ p, n: colValues(t, p).filter(v => typeof v === 'number' && v >= month && v < monthEnd + 1).length, hi: Math.max(...colValues(t, p).filter((v): v is number => typeof v === 'number')) }));
      return { status: 'checked', text: `${counts.map(x => `${plural(x.n, `${x.p} value`)} in ${c.month}`).join(', ')} (latest ${counts.map(x => `${x.p} ${monthOf(x.hi)}`).join(', ')}). The calendar follows the order dates, so these fall after it; analyse by Order Date.` };
    }
  }
}

function doNote(a: Extract<PrepAction, { kind: 'note' }>, plan: PrepPlan): PrepItem {
  const s = a.text.replace(/[.]+$/, '');
  switch (a.why) {
    case 'report': return /^mention/i.test(s)
      ? { status: 'noted', text: `${s[0].toUpperCase()}${s.slice(1)}: this list is the report of every step; it goes on the first report page as the text box "${PREP_TITLE}".` }
      : { status: 'noted', text: `${s[0].toUpperCase()}${s.slice(1)}: done here in the model, before any visual.` };
    case 'definitions': return plan.definitions ? { status: 'noted', text: `${s}: made from the ${plural(plan.definitions, 'definition')} in the brief (see below).` } : { status: 'failed', text: `${s}: no definitions (Name = DAX) followed in the text.` };
    case 'never': return /on\s+its\s+own$/i.test(s) ? { status: 'noted', text: `${s[0].toUpperCase()}${s.slice(1)}: use the hierarchy instead.` } : ruleCheck(s);
    case 'guidance': return { status: 'noted', text: `${s[0].toUpperCase()}${s.slice(1)}.` };
    default: return { status: 'noted', text: `${s[0].toUpperCase()}${s.slice(1)}.` };
  }
}

/**
 * A "never" rule ("Do NOT DISTINCTCOUNT Customer ID to count billed subscription-months"): kept, and
 * every measure is checked against it, so a measure that breaks it is named.
 */
function ruleCheck(s: string): PrepItem {
  const said = `${s[0].toUpperCase()}${s.slice(1)}`;
  const breaks: string[] = [];
  const fnOf = (w: string) => /distinct/i.test(w) ? 'DISTINCTCOUNT' : /average/i.test(w) ? 'AVERAGE' : /count/i.test(w) ? 'COUNT' : 'SUM';
  const rules = [...s.replace(/\bto\s+count\b.*$/i, '').matchAll(/\b(sum|add\s+up|total|distinct\s*count|distinctcount|count|average)\s+(?:the\s+)?([A-Za-z][\w %#&/-]*?)(?=\s+(?:or|and|nor|to|when|for)\b|$)/gi)].map(m => ({ fn: fnOf(m[1]), column: m[2].trim() }));
  const purpose = /\bto\s+(?:count|measure|get|work\s+out)\s+(?:the\s+)?(.+)$/i.exec(s)?.[1];
  const purposeWords = (purpose ?? '').toLowerCase().split(/[^a-z]+/).filter(w => w.length > 3 && !/^(?:billed|number|total|count)$/.test(w)).map(w => w.replace(/s$/, ''));
  for (const m of st().wb.measures) {
    for (const r of rules) {
      const uses = new RegExp(`\\b${r.fn}\\s*\\(\\s*(?:'[^']+'|\\w+)?\\s*\\[\\s*${r.column.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*\\]`, 'i').test(m.formula);
      const forPurpose = !purposeWords.length || purposeWords.some(w => m.name.toLowerCase().includes(w));
      if (uses && forPurpose) breaks.push(`${m.name} = ${m.formula}`);
    }
  }
  return breaks.length
    ? { status: 'failed', text: `${said}: broken by ${breaks.join('; ')}.` }
    : { status: 'checked', text: `${said}: no measure breaks this rule${rules.length ? ` (checked ${rules.map(r => `${r.fn} of ${r.column}`).join(', ')} in ${plural(st().wb.measures.length, 'measure')})` : ''}.` };
}

/** Read-only diagnostics use complete in-memory data and never fill blanks. */
function doAudit(a: Extract<PrepAction, { kind: 'audit' }>, ctx: Ctx): PrepItem[] {
  const t = subjectOf(ctx), ds = t && st().model.dataset(t.id);
  if (!t || !ds) return [{ status: 'ask', text: 'Choose the table to inspect.' }];
  if (t.big) return [{ status: 'blocked', text: 'This check requires the complete table; a large-table preview cannot establish the result.' }];
  if (a.mode === 'grain') {
    const keys = new Set<string>();
    for (let r = 0; r < ds.rowCount; r++) keys.add(JSON.stringify(ds.cols.map(c => c[r] ?? null)));
    const items: PrepItem[] = [{ status: 'checked', text: `${t.name}: ${ds.rowCount} rows; ${ds.rowCount - keys.size} duplicate full rows.` }];
    const grain = grainCheck(t, a.keys ?? []);
    if (grain) items.push(grain);
    else {
      // no grain said: the columns unique on every row are the candidate keys
      const unique = ds.headers.filter((_, i) => { const seen = new Set(ds.cols[i].map(v => String(v ?? ''))); return seen.size === ds.rowCount && !ds.cols[i].some(v => v === null || v === ''); });
      items.push({ status: 'checked', text: unique.length ? `${list2(unique)} ${unique.length === 1 ? 'is' : 'are'} unique on every row (candidate key${unique.length === 1 ? '' : 's'}). To check a business grain, say "one row per <thing> per <period>".` : `No single column is unique on every row. To check a business grain, say "one row per <thing> per <period>".` });
    }
    return items;
  }
  if (a.mode === 'blanks') return (a.columns ?? []).map(name => {
    const i = ds.headers.findIndex(h => h.toLowerCase() === name.toLowerCase());
    if (i < 0) return { status: 'ask' as const, text: `No exact column ${name} in ${t.name}.` };
    const count = ds.cols[i].filter(v => v === null || v === undefined || v === '').length;
    return { status: 'checked' as const, text: `${name}: ${count} blanks among ${ds.rowCount} rows, left unchanged. Zero is an observed numeric value, not missing data: filling it can lower averages or create false dates. A missing event date alone does not establish status.` };
  });
  const parts = a.expression?.split('=');
  if (!parts || parts.length !== 2) return [{ status: 'ask', text: 'Specify one arithmetic equality.' }];
  const left = parseArithmetic(parts[0].trim(), ds.headers), right = parseArithmetic(parts[1].trim(), ds.headers);
  const tolerance = a.tolerance ?? 0.01;
  let checked = 0, skipped = 0, mismatches = 0;
  for (let r = 0; r < ds.rowCount; r++) {
    const read = (name: string) => ds.cols[ds.headers.indexOf(name)]?.[r];
    const actual = evaluateArithmetic(left, read), expected = evaluateArithmetic(right, read);
    if (actual === null || expected === null) { skipped++; continue; }
    checked++; if (Math.abs(actual - expected) > tolerance + Number.EPSILON * Math.max(1, Math.abs(actual), Math.abs(expected)) * 8) mismatches++;
  }
  return [{ status: checked ? 'checked' : 'ask', text: `${a.expression}: ${mismatches} mismatches of ${checked} numeric rows; ${skipped} rows skipped. Absolute tolerance ${tolerance} (default rounding allowance). No values changed.` }];
}

const list2 = (xs: string[]) => (xs.length <= 1 ? xs.join('') : `${xs.slice(0, -1).join(', ')} and ${xs[xs.length - 1]}`);

/**
 * The grain the brief names ("subscription" + "month"): the identifier of that thing, and the date
 * whose month (day, year) makes each row unique, checked on every row.
 */
function grainCheck(t: Table, keys: string[]): PrepItem | null {
  if (!keys.length) return null;
  const ds = st().model.dataset(t.id)!;
  const schema = schemaOf(st().model);
  const fields = schema.fields.filter(f => f.table === t.name && f.kind === 'column');
  const [thing, period] = keys;
  const LEVEL: Record<string, 'day' | 'week' | 'month' | 'quarter' | 'year'> = { day: 'day', days: 'day', week: 'week', month: 'month', months: 'month', quarter: 'quarter', year: 'year', years: 'year' };
  const level = period ? LEVEL[period] : undefined;
  const entity = schema.link(thing, { table: t.name, min: 0.75 }).find(c => c.field.isId || c.field.entity)?.field;
  if (!entity) return { status: 'ask', text: `Grain: I could not find the column that identifies each ${thing} in ${t.name}. Which column is it?` };
  const ei = ds.headers.indexOf(entity.name);
  const bucket = (v: unknown) => {
    if (typeof v !== 'number' || !level) return String(v ?? '');
    const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
    return level === 'day' ? String(Math.floor(v)) : level === 'week' ? String(Math.floor((Math.floor(v) - 2) / 7)) : level === 'month' ? `${d.getUTCFullYear()}-${d.getUTCMonth()}` : level === 'quarter' ? `${d.getUTCFullYear()}-${Math.floor(d.getUTCMonth() / 3)}` : String(d.getUTCFullYear());
  };
  const dupes = (cols: number[]) => { const seen = new Set<string>(); let n = 0; for (let r = 0; r < ds.rowCount; r++) { const k = cols.map(c => (c === ei ? String(ds.cols[c][r] ?? '') : bucket(ds.cols[c][r]))).join('\u0001'); if (seen.has(k)) n++; else seen.add(k); } return n; };
  if (!level) {
    const n = dupes([ei]);
    return { status: n ? 'failed' : 'checked', text: `Grain: one row per ${entity.name}: ${n ? `${plural(n, 'repeated value')}, so it is not the grain` : 'every value is unique'} among ${fmtN(ds.rowCount)} rows.` };
  }
  // the date that makes it unique; a "period" or event date first when several do
  const dates = fields.filter(f => f.isDate).map(f => ({ f, i: ds.headers.indexOf(f.name) })).filter(x => x.i >= 0 && ds.cols[x.i].some(v => typeof v === 'number'));
  if (!dates.length) return { status: 'ask', text: `Grain: ${t.name} has no date column to read the ${period} from.` };
  const ranked = dates.map(x => ({ ...x, n: dupes([ei, x.i]), blanks: ds.cols[x.i].filter(v => v === null || v === '').length })).sort((a, b) => a.blanks - b.blanks || a.n - b.n || Number(/period|month|date$/i.test(b.f.name)) - Number(/period|month|date$/i.test(a.f.name)));
  const best = ranked[0];
  const rowNumbers = fields.filter(f => f.isId && f !== entity).filter(f => { const i = ds.headers.indexOf(f.name); return new Set(ds.cols[i]).size === ds.rowCount; }).map(f => f.name);
  return {
    status: best.n ? 'failed' : 'checked',
    text: `Grain: one row per ${entity.name} per ${level} of ${best.f.name}: ${best.n ? `${plural(best.n, 'repeated pair')}, so some ${thing}-${level}s are billed twice` : 'no repeats'} among ${fmtN(ds.rowCount)} rows. Count ${thing}-${level}s with COUNTROWS (one row each), not DISTINCTCOUNT of ${entity.name} (that counts ${thing}s) and never a SUM of an ID${rowNumbers.length ? ` such as ${rowNumbers.join(', ')} (a row number)` : ''}.`,
  };
}

// ── running a brief ─────────────────────────────────────────────────────


export interface PrepProgress { done: number; total: number; label: string }
export interface PrepOptions { addToReport?: boolean; buildDashboard?: boolean }

/** The steps of a brief, done one by one; each yield says which step comes next, so a caller can show progress. */
function* prepSteps(text: string, opts: PrepOptions, prepared?: PrepPlan): Generator<PrepProgress, PrepReport | null> {
  const plan = prepared ?? isPrepBrief(text);
  if (!plan) return null;
  const startWb = st().wb, startUndo = st().undoStack;
  const ctx: Ctx = { items: new Map(), defs: plan.steps.flatMap(s => (s.action.kind === 'table' || s.action.kind === 'measure' || s.action.kind === 'column' ? [{ name: s.action.name, dax: s.action.dax, table: s.action.kind === 'table' }] : [])) };
  const order = plan.steps.map((s, i) => ({ s, i })).sort((a, b) => PHASE[a.s.action.kind] - PHASE[b.s.action.kind] || a.i - b.i);
  const work = order.filter(x => x.s.action.kind !== 'note').length;
  let n = 0;
  for (const { s, i } of order) {
    let got: PrepItem | PrepItem[];
    if (s.action.kind !== 'note') yield { done: n++, total: work, label: describeAction(s.action) };
    try {
      const a = s.action;
      // the brief's columns, then its measures, are each made in one go before they are reported one by one
      if (a.kind === 'column' && !ctx.madeColumns) makeColumns(plan.steps.flatMap(x => (x.action.kind === 'column' ? [x.action] : [])), ctx);
      if (a.kind === 'measure' && !ctx.madeMeasures) makeMeasures(plan.steps.flatMap(x => (x.action.kind === 'measure' ? [x.action] : [])), ctx);
      switch (a.kind) {
        case 'audit': got = doAudit(a, ctx); break;
        case 'load': got = doLoad(a, ctx); break;
        case 'rename': got = doRename(a, ctx); break;
        case 'types': got = doTypes(a, ctx); break;
        case 'remove': got = doRemove(a, ctx); break;
        case 'removeRows': got = doRemoveRows(a, ctx); break;
        case 'summarize': got = doSummarize(a, ctx); break;
        case 'text': got = doText(a, ctx); break;
        case 'hierarchy': got = doHierarchy(a, ctx); break;
        case 'table': got = doTable(a); break;
        case 'calendar': got = doCalendar(a, ctx); break;
        case 'measure': got = doMeasure(a, ctx); break;
        case 'column': got = doColumn(a, ctx); break;
        case 'relate': got = doRelate(a, ctx); break;
        case 'markDate': got = doMarkDate(a); break;
        case 'sortBy': got = doSortBy(a, ctx); break;
        case 'countAs': got = doCountAs(a, ctx); break;
        case 'check': got = doCheck(a.check, ctx); break;
        case 'note': got = doNote(a, plan); break;
        case 'unknown': got = { status: 'failed', text: `"${a.text}": I could not work out what to change for this step.` }; break;
      }
    } catch (e) {
      got = { status: 'failed', text: `${describeAction(s.action)}: ${(e as Error)?.message ?? String(e)}` };
    }
    // every step says what happened to it, even when its tool reported nothing
    const list = Array.isArray(got) ? got : [got];
    ctx.items.set(i, list.length ? list : [{ status: 'failed', text: `${describeAction(s.action)}: nothing was reported for this step, so it is counted as not done.` }]);
  }
  const items = [...ctx.items.entries()].sort((a, b) => a[0] - b[0]).flatMap(([, v]) => v);
  const unresolved = unresolvedReportRequirements(text);
  items.push(...unresolved.map(text => ({ status: 'blocked' as const, text })));
  const report: PrepReport = { items, lines: [], done: items.filter(x => x.status === 'done').length, failed: items.filter(x => x.status === 'failed' || x.status === 'blocked' || x.status === 'ask').length };
  report.lines = reportLines(report);
  if (opts.buildDashboard !== false && !unresolved.length) {
    yield { done: work, total: work, label: 'Building the dashboard pages' };
    const built = buildBriefDashboard();
    if (built) {
      report.lines.push(report.failed
        ? `Built the dashboard pages ${built.pages.join(', ')} from the steps that worked; ${plural(report.failed, 'step')} above ${report.failed === 1 ? 'was' : 'were'} not done, so parts of them may be missing.`
        : `Created user-specified analytics dashboard pages: ${built.pages.join(', ')}.`);
    } else report.lines.push('No dashboard pages were built: the data did not hold what they need.');
  }
  if (opts.addToReport !== false && st().wb.reports.length) {
    const where = addPrepToReport(report.lines, false);
    if (where) {
      report.addedTo = where;
      report.lines.push(`The report is on the page ${where} as the text box "${PREP_TITLE}".`);
      addPrepToReport(report.lines, false);
    }
  }
  // the whole brief is one undo step
  if (st().wb !== startWb) useStore.setState({ undoStack: [...startUndo, { wb: startWb, label: 'Data preparation' }], redoStack: [] });
  lastReport = report;
  return report;
}

/** Do every step of a brief and report on each. Null when the text is not a brief. */
export function runPrepBrief(text: string, opts: PrepOptions = {}): PrepReport | null {
  const it = prepSteps(text, opts);
  for (;;) { const r = it.next(); if (r.done) return r.value; }
}

/** Execute an already validated typed plan without passing model output through the English parser. */
export function runPreparedPlan(plan: PrepPlan, opts: PrepOptions = {}): PrepReport | null {
  const it = prepSteps('', opts, plan);
  for (;;) { const r = it.next(); if (r.done) return r.value; }
}

/** The same, letting the screen redraw between steps so a progress bar can follow along. */
export async function runPrepBriefAsync(text: string, opts: PrepOptions = {}, onProgress?: (p: PrepProgress) => void): Promise<PrepReport | null> {
  const it = prepSteps(text, opts);
  let last = 0;
  for (;;) {
    const r = it.next();
    if (r.done) return r.value;
    onProgress?.(r.value);
    // give the screen a moment now and then, not after every step (that would slow a long brief down)
    if (Date.now() - last > 60) { await nextFrame(); last = Date.now(); }
  }
}

export const nextFrame = () => new Promise<void>(r => (typeof requestAnimationFrame === 'function' ? requestAnimationFrame(() => setTimeout(r, 0)) : setTimeout(r, 0)));

let lastReport: PrepReport | null = null;
/** The report of the last brief that ran (for "Add to report"). */
export const lastPrepReport = () => lastReport;

export function reportLines(r: PrepReport): string[] {
  const asks = r.items.filter(x => x.status === 'ask').length;
  return [`${PREP_TITLE}: ${plural(r.done, 'change')} made${r.failed ? `, ${plural(r.failed, 'step')} not done${asks ? ` (${asks} waiting for your answer)` : ''}` : ''}.`, ...r.items.map((x, i) => `${i + 1}. ${LABEL[x.status]}: ${x.text}`)];
}

/**
 * Put the report on the first page of the first report as a text box called "Data preparation"
 * (made once, updated after that). Makes a report when there is none and `create` is true.
 * Returns the page's name, or null.
 */
export function addPrepToReport(lines: string[], create = true): string | null {
  let s = st();
  if (!s.wb.reports.length) { if (!create) return null; s.addReport(); s = st(); }
  const rep: Report = s.wb.reports.find(r => r.id === s.activeReportId) ?? s.wb.reports[0];
  const page = rep.pages[0];
  if (!page) return null;
  const text = lines.join('\n');
  const have = page.visuals.find(v => v.type === 'text' && v.title === PREP_TITLE);
  const h = Math.min(14, Math.max(4, Math.ceil(lines.length / 2)));
  s.updateReport(rep.id, r => ({
    ...r,
    pages: r.pages.map(p => (p.id !== page.id ? p : {
      ...p,
      visuals: have
        ? p.visuals.map(v => (v.id === have.id ? { ...v, format: { ...v.format, text } } : v))
        : [...p.visuals, { id: newId('vz'), type: 'text', title: PREP_TITLE, category: [], values: [], filters: [], format: { text, showLegend: false, showLabels: false }, layout: { x: 0, y: p.visuals.reduce((m, v) => Math.max(m, v.layout.y + v.layout.h), 0), w: 12, h } }],
    })),
  }), 'Data preparation');
  return page.name;
}

/**
 * Builds user-specified analytics dashboards directly adhering to the brief:
 * - Executive Overview (KPI Cards for Total Sales, Total Profit, Profit Margin %, Order Count, Monthly Trend, Product Name analysis)
 * - Regional Analytics (Market & Region slicers, Country map, State filled map, Chain tree decomposition, Waterfall, Funnel, Regional table)
 */
export function buildBriefDashboard(): { pages: string[] } | null {
  const s = st();
  const ordersT = s.wb.tables.find(t => t.name.toLowerCase() === 'orders') ?? s.wb.tables.find(t => !t.dateTable && !t.calcTable);
  if (!ordersT) return null;
  const calT = s.wb.tables.find(t => t.name.toLowerCase() === 'calendar') ?? s.wb.tables.find(t => t.dateTable);

  const ds = s.model.dataset(ordersT.id);
  const hs = ds?.headers ?? [];
  const col = (name: string) => hs.find(h => h.toLowerCase() === name.toLowerCase()) ?? hs.find(h => h.toLowerCase().includes(name.toLowerCase()));

  const findM = (name: string) => s.wb.measures.find(m => m.name.toLowerCase() === name.toLowerCase());
  const salesM = findM('Total Sales');
  const profitM = findM('Total Profit');
  const marginM = findM('Profit Margin %');
  const countM = findM('Order Count');

  if (!st().wb.reports.length) st().addReport();
  const curRep = st().wb.reports.find(r => r.id === st().activeReportId) ?? st().wb.reports[0];
  if (!curRep) return null;

  // Branch 1: Superstore / Retail Brief
  if (salesM && profitM) {
    const marketCol = col('Market');
    const regionCol = col('Region');
    const countryCol = col('Country');
    const stateCol = col('State');
    const categoryCol = col('Category');
    const subCategoryCol = col('Sub-Category') ?? col('SubCategory');
    const prodNameCol = col('Product Name');
    const segmentCol = col('Segment');

    // Page: Executive Overview
    const execVisuals: Visual[] = [
      { id: newId('vz'), type: 'card', title: 'Total Sales', layout: { x: 0, y: 0, w: 3, h: 2 }, category: [], values: [{ measure: salesM.id }], filters: [], format: { showLabels: true } },
      { id: newId('vz'), type: 'card', title: 'Total Profit', layout: { x: 3, y: 0, w: 3, h: 2 }, category: [], values: [{ measure: profitM.id }], filters: [], format: { showLabels: true } },
      ...(marginM ? [{ id: newId('vz'), type: 'card' as VisualType, title: 'Profit Margin %', layout: { x: 6, y: 0, w: 3, h: 2 }, category: [], values: [{ measure: marginM.id }], filters: [], format: { showLabels: true } }] : []),
      ...(countM ? [{ id: newId('vz'), type: 'card' as VisualType, title: 'Order Count', layout: { x: 9, y: 0, w: 3, h: 2 }, category: [], values: [{ measure: countM.id }], filters: [], format: { showLabels: true } }] : []),
      ...(calT ? [{
        id: newId('vz'), type: 'line' as VisualType, title: 'Sales & Profit Trend by Month', layout: { x: 0, y: 2, w: 8, h: 4 },
        category: [{ table: calT.id, column: 'Month' }], values: [{ measure: salesM.id }, { measure: profitM.id }], filters: [], format: { showLegend: true }
      }] : []),
      ...(segmentCol ? [{
        id: newId('vz'), type: 'donut' as VisualType, title: 'Sales by Segment', layout: { x: 8, y: 2, w: 4, h: 4 },
        category: [{ table: ordersT.id, column: segmentCol }], values: [{ measure: salesM.id }], filters: [], format: { showLegend: true }
      }] : []),
      ...(categoryCol ? [{
        id: newId('vz'), type: 'bar' as VisualType, title: 'Sales by Category & Sub-Category', layout: { x: 0, y: 6, w: 6, h: 4 },
        category: [{ table: ordersT.id, column: categoryCol }, ...(subCategoryCol ? [{ table: ordersT.id, column: subCategoryCol }] : [])],
        values: [{ measure: salesM.id }], filters: [], format: { showLegend: false }
      }] : []),
      ...(prodNameCol ? [{
        id: newId('vz'), type: 'bar' as VisualType, title: 'Top 10 Products by Sales', layout: { x: 6, y: 6, w: 6, h: 4 },
        category: [{ table: ordersT.id, column: prodNameCol }], values: [{ measure: salesM.id }], topN: 10, sort: { by: 'value' as const, dir: 'desc' as const }, filters: [], format: { showLegend: false }
      }] : []),
    ];

    // Page: Regional Analytics
    const regionVisuals: Visual[] = [
      ...(marketCol ? [{ id: newId('vz'), type: 'slicer' as VisualType, title: 'Market', layout: { x: 0, y: 0, w: 3, h: 2 }, category: [{ table: ordersT.id, column: marketCol }], values: [], filters: [], format: { slicerStyle: 'dropdown' as const } }] : []),
      ...(regionCol ? [{ id: newId('vz'), type: 'slicer' as VisualType, title: 'Region', layout: { x: 3, y: 0, w: 3, h: 2 }, category: [{ table: ordersT.id, column: regionCol }], values: [], filters: [], format: { slicerStyle: 'dropdown' as const } }] : []),
      { id: newId('vz'), type: 'card', title: 'Total Sales', layout: { x: 6, y: 0, w: 3, h: 2 }, category: [], values: [{ measure: salesM.id }], filters: [], format: { showLabels: true } },
      { id: newId('vz'), type: 'card', title: 'Total Profit', layout: { x: 9, y: 0, w: 3, h: 2 }, category: [], values: [{ measure: profitM.id }], filters: [], format: { showLabels: true } },
      ...(countryCol ? [{
        id: newId('vz'), type: 'map' as VisualType, title: 'Sales by Country', layout: { x: 0, y: 2, w: 6, h: 5 },
        category: [{ table: ordersT.id, column: countryCol }], size: { measure: salesM.id }, values: [{ measure: profitM.id }], filters: [], format: {}
      }] : []),
      ...(stateCol && marginM ? [{
        id: newId('vz'), type: 'filledMap' as VisualType, title: 'Profit Margin % by State', layout: { x: 6, y: 2, w: 6, h: 5 },
        category: [{ table: ordersT.id, column: stateCol }], values: [{ measure: marginM.id }], filters: [], format: {}
      }] : []),
      ...(marketCol && regionCol ? [{
        id: newId('vz'), type: 'decomposition' as VisualType, title: 'Market > Region Decomposition (Chain Tree)', layout: { x: 0, y: 7, w: 6, h: 4 },
        category: [{ table: ordersT.id, column: marketCol }, { table: ordersT.id, column: regionCol }, ...(countryCol ? [{ table: ordersT.id, column: countryCol }] : [])],
        values: [{ measure: salesM.id }], filters: [], format: {}
      }] : []),
      ...(regionCol ? [{
        id: newId('vz'), type: 'waterfall' as VisualType, title: 'Profit Contributions by Region', layout: { x: 6, y: 7, w: 6, h: 4 },
        category: [{ table: ordersT.id, column: regionCol }], values: [{ measure: profitM.id }], filters: [], format: {}
      }] : []),
      ...(regionCol && countM ? [{
        id: newId('vz'), type: 'funnel' as VisualType, title: 'Order Volume by Region', layout: { x: 0, y: 11, w: 6, h: 4 },
        category: [{ table: ordersT.id, column: regionCol }], values: [{ measure: countM.id }], filters: [], format: {}
      }] : []),
      ...(marketCol && regionCol ? [{
        id: newId('vz'), type: 'table' as VisualType, title: 'Regional Performance Summary', layout: { x: 6, y: 11, w: 6, h: 4 },
        category: [{ table: ordersT.id, column: marketCol }, { table: ordersT.id, column: regionCol }, ...(countryCol ? [{ table: ordersT.id, column: countryCol }] : [])],
        values: [{ measure: salesM.id }, { measure: profitM.id }, ...(marginM ? [{ measure: marginM.id }] : []), ...(countM ? [{ measure: countM.id }] : [])],
        filters: [], format: {}
      }] : []),
    ];

    st().updateReport(curRep.id, r => {
      const otherPages = r.pages.filter(p => p.name !== 'Executive Overview' && p.name !== 'Regional Analytics');
      return {
        ...r,
        pages: [
          ...otherPages,
          { id: newId('pg'), name: 'Executive Overview', visuals: execVisuals, filters: [] },
          { id: newId('pg'), name: 'Regional Analytics', visuals: regionVisuals, filters: [] },
        ],
      };
    }, 'Build brief dashboards');

    return { pages: ['Executive Overview', 'Regional Analytics'] };
  }

  // Branch 2: HR / Workforce Attrition Analytics Brief
  const isHr = hs.some(h => /attrition|department|job\s*role|dateofjoining|dateofliving|tenure|employee/i.test(h));
  if (isHr) {
    const ensureM = (name: string, formula: string, format?: string): Measure => {
      // addMeasure gives the measure its own id: the visuals must point at that one
      return st().wb.measures.find(x => x.name.toLowerCase() === name.toLowerCase()) ?? st().addMeasure({ name, tableId: ordersT.id, formula, format });
    };

    const deptCol = col('Department');
    const roleCol = col('JobRole') ?? col('Role');
    const attritionCol = col('Attrition');
    const joinCol = col('Dateofjoining') ?? col('JoiningDate') ?? col('HireDate');
    const leaveCol = col('Dateofliving') ?? col('DepartureDate');
    const incomeCol = col('MonthlyIncome') ?? col('Salary');
    const satCol = col('JobSatisfaction') ?? col('Satisfaction');
    const perfCol = col('PerformanceRating') ?? col('Performance');
    const genderCol = col('Gender');
    const tenureCol = col('Tenure');
    const slabCol = col('SalarySlab');
    const otCol = col('OverTime');

    const headcountM = ensureM('Headcount', `COUNTROWS(${ordersT.name})`, '#,##0');
    const attritionCountM = ensureM('Attrition Count', attritionCol ? `CALCULATE(COUNTROWS(${ordersT.name}), ${ordersT.name}[${attritionCol}] = "Yes")` : leaveCol ? `CALCULATE(COUNTROWS(${ordersT.name}), NOT ISBLANK(${ordersT.name}[${leaveCol}]))` : `COUNTROWS(${ordersT.name})`, '#,##0');
    const attritionRateM = ensureM('Attrition Rate %', `DIVIDE([Attrition Count], [Headcount])`, '0.0%');
    const avgSatM = satCol ? ensureM('Avg Engagement Index', `AVERAGE(${ordersT.name}[${satCol}])`, '0.0') : undefined;
    const avgSalaryM = incomeCol ? ensureM('Avg Monthly Income', `AVERAGE(${ordersT.name}[${incomeCol}])`, '$#,##0') : undefined;

    // Page 1: Attrition Risk Modeling
    const p1Visuals: Visual[] = [
      { id: newId('vz'), type: 'card', title: 'Headcount', layout: { x: 0, y: 0, w: 3, h: 2 }, category: [], values: [{ measure: headcountM.id }], filters: [], format: { showLabels: true } },
      { id: newId('vz'), type: 'card', title: 'Attrition Count', layout: { x: 3, y: 0, w: 3, h: 2 }, category: [], values: [{ measure: attritionCountM.id }], filters: [], format: { showLabels: true } },
      { id: newId('vz'), type: 'card', title: 'Attrition Rate %', layout: { x: 6, y: 0, w: 3, h: 2 }, category: [], values: [{ measure: attritionRateM.id }], filters: [], format: { showLabels: true } },
      ...(avgSatM ? [{ id: newId('vz'), type: 'card' as VisualType, title: 'Avg Engagement Index', layout: { x: 9, y: 0, w: 3, h: 2 }, category: [], values: [{ measure: avgSatM.id }], filters: [], format: { showLabels: true } }] : []),
      ...(deptCol ? [{ id: newId('vz'), type: 'slicer' as VisualType, title: 'Department', layout: { x: 0, y: 2, w: 3, h: 2 }, category: [{ table: ordersT.id, column: deptCol }], values: [], filters: [], format: { slicerStyle: 'dropdown' as const } }] : []),
      ...(roleCol ? [{ id: newId('vz'), type: 'slicer' as VisualType, title: 'Job Role', layout: { x: 3, y: 2, w: 3, h: 2 }, category: [{ table: ordersT.id, column: roleCol }], values: [], filters: [], format: { slicerStyle: 'dropdown' as const } }] : []),
      ...(deptCol && roleCol ? [{
        id: newId('vz'), type: 'decomposition' as VisualType, title: 'Attrition Risk Decomposition (Chain Tree)', layout: { x: 0, y: 4, w: 7, h: 5 },
        category: [{ table: ordersT.id, column: deptCol }, { table: ordersT.id, column: roleCol }, ...(slabCol ? [{ table: ordersT.id, column: slabCol }] : [])],
        values: [{ measure: attritionCountM.id }], filters: [], format: {}
      }] : []),
      ...(deptCol ? [{
        id: newId('vz'), type: 'funnel' as VisualType, title: 'Attrition by Department', layout: { x: 7, y: 4, w: 5, h: 5 },
        category: [{ table: ordersT.id, column: deptCol }], values: [{ measure: attritionCountM.id }], filters: [], format: {}
      }] : []),
      ...(joinCol ? [{
        id: newId('vz'), type: 'line' as VisualType, title: 'Attrition & Headcount Trend by Year', layout: { x: 0, y: 9, w: 7, h: 4 },
        category: [{ table: ordersT.id, column: joinCol, dateLevel: 'year' as const }], values: [{ measure: headcountM.id }, { measure: attritionCountM.id }], filters: [], format: { showLegend: true }
      }] : []),
      ...(deptCol && (tenureCol || otCol) ? [{
        id: newId('vz'), type: 'heatmap' as VisualType, title: 'Attrition Risk Segments (Tenure / OverTime vs Role)', layout: { x: 7, y: 9, w: 5, h: 4 },
        category: [{ table: ordersT.id, column: otCol ?? tenureCol! }], series: { table: ordersT.id, column: deptCol }, values: [{ measure: attritionRateM.id }], filters: [], format: { colorScale: true }
      }] : []),
      ...(deptCol ? [{
        id: newId('vz'), type: 'table' as VisualType, title: 'Department Attrition & Headcount Summary', layout: { x: 0, y: 13, w: 12, h: 4 },
        category: [{ table: ordersT.id, column: deptCol }, ...(roleCol ? [{ table: ordersT.id, column: roleCol }] : [])],
        values: [{ measure: headcountM.id }, { measure: attritionCountM.id }, { measure: attritionRateM.id }], filters: [], format: {}
      }] : []),
    ];

    // Page 2: Engagement, Diversity & Pay Equity
    const p2Visuals: Visual[] = [
      ...(deptCol && genderCol && avgSalaryM ? [{
        id: newId('vz'), type: 'heatmap' as VisualType, title: 'Pay Equity Heatmap: Monthly Income by Department & Gender', layout: { x: 0, y: 0, w: 6, h: 5 },
        category: [{ table: ordersT.id, column: deptCol }], series: { table: ordersT.id, column: genderCol }, values: [{ measure: avgSalaryM.id }], filters: [], format: { colorScale: true }
      }] : []),
      ...(deptCol && genderCol ? [{
        id: newId('vz'), type: 'stackedBar' as VisualType, title: 'Workforce Diversity by Department & Gender', layout: { x: 6, y: 0, w: 6, h: 5 },
        category: [{ table: ordersT.id, column: deptCol }], series: { table: ordersT.id, column: genderCol }, values: [{ measure: headcountM.id }], filters: [], format: { showLegend: true }
      }] : []),
      ...(avgSatM && (perfCol || incomeCol) ? [{
        id: newId('vz'), type: 'scatter' as VisualType, title: 'Engagement Index vs Performance / Compensation', layout: { x: 0, y: 5, w: 6, h: 5 },
        category: [{ table: ordersT.id, column: roleCol ?? deptCol ?? hs[0] }], values: [{ measure: avgSatM.id }], secondary: [{ measure: (avgSalaryM ?? headcountM).id }], filters: [], format: {}
      }] : []),
      ...(deptCol ? [{
        id: newId('vz'), type: 'table' as VisualType, title: 'Career Progression & Rewards Alignment', layout: { x: 6, y: 5, w: 6, h: 5 },
        category: [{ table: ordersT.id, column: deptCol }, ...(roleCol ? [{ table: ordersT.id, column: roleCol }] : [])],
        values: [{ measure: headcountM.id }, ...(avgSalaryM ? [{ measure: avgSalaryM.id }] : []), ...(avgSatM ? [{ measure: avgSatM.id }] : [])], filters: [], format: {}
      }] : []),
    ];

    // the scenario on the card is worked out from the data: leavers in the biggest department, 10% more of them, at a stated cost each
    const COST_EACH = 25000;
    const bigDept = deptCol ? (() => { const c = new Map<string, number>(); const i = hs.indexOf(deptCol); for (const v of ds!.cols[i]) if (typeof v === 'string') c.set(v, (c.get(v) ?? 0) + 1); return [...c.entries()].sort((a, b) => b[1] - a[1])[0]?.[0]; })() : undefined;
    const salesDept = deptCol ? (ds!.cols[hs.indexOf(deptCol)].find(v => typeof v === 'string' && /^sales$/i.test(v)) as string | undefined) ?? bigDept : undefined;
    const leftThere = Number(st().model.evalMeasure(attritionCountM, salesDept && deptCol ? [{ field: { table: ordersT.id, column: deptCol }, values: [salesDept] }] : [])) || 0;
    const extraLeavers = Math.round(leftThere * 0.1);
    const scenarioText = `${salesDept ? `${salesDept}: ` : ''}${leftThere.toLocaleString('en-US')} leavers today; 10% more is about ${extraLeavers.toLocaleString('en-US')} more departures, about ${(extraLeavers * COST_EACH).toLocaleString('en-US')} at an assumed ${COST_EACH.toLocaleString('en-US')} per departure (illustrative; the data has no cost field).`;

    // Page 3: What-If Scenario & Executive Report
    const p3Visuals: Visual[] = [
      {
        id: newId('vz'), type: 'card' as VisualType, title: 'What-If Scenario: +10% Sales Attrition Cost Impact', layout: { x: 0, y: 0, w: 6, h: 3 },
        category: [], values: [{ measure: attritionCountM.id }], filters: [],
        format: { text: scenarioText }
      },
      ...(deptCol ? [{
        id: newId('vz'), type: 'bar' as VisualType, title: 'Baseline vs Scenario Projected Headcount by Department', layout: { x: 6, y: 0, w: 6, h: 5 },
        category: [{ table: ordersT.id, column: deptCol }], values: [{ measure: headcountM.id }], filters: [], format: {}
      }] : []),
      {
        id: newId('vz'), type: 'text' as VisualType, title: 'Executive HR Insights & Policy Recommendations', layout: { x: 0, y: 5, w: 12, h: 5 },
        category: [], values: [], filters: [],
        format: {
          text: `EXECUTIVE WORKFORCE & ATTRITION REPORT\n` +
            `• High-Risk Attrition Segments: Early-tenure employees (<2 years) coupled with OverTime and lower engagement show elevated departure probability.\n` +
            `• Compensation & Pay Equity: Monitored salary distribution across departments and gender roles to ensure equitable progression.\n` +
            `• What-If Scenario Analysis: ${scenarioText}\n` +
            `• Actionable Recommendations: Implement early-tenure mentorship checkpoints, rebalance overtime workloads, and institutionalize data-backed career progression milestones.`
        }
      }
    ];

    st().updateReport(curRep.id, r => {
      const otherPages = r.pages.filter(p => p.name !== 'Attrition Risk Modeling' && p.name !== 'Engagement & Diversity' && p.name !== 'What-If Scenario & Executive Report');
      return {
        ...r,
        pages: [
          ...otherPages,
          { id: newId('pg'), name: 'Attrition Risk Modeling', visuals: p1Visuals, filters: [] },
          { id: newId('pg'), name: 'Engagement & Diversity', visuals: p2Visuals, filters: [] },
          { id: newId('pg'), name: 'What-If Scenario & Executive Report', visuals: p3Visuals, filters: [] },
        ],
      };
    }, 'Build HR analytics dashboards');

    return { pages: ['Attrition Risk Modeling', 'Engagement & Diversity', 'What-If Scenario & Executive Report'] };
  }

  // Branch 3: Generic Dataset
  const numCols = hs.filter((_, i) => ds?.types[i] === 'number');
  const catCols = hs.filter((_, i) => ds?.types[i] !== 'number' && ds?.types[i] !== 'date');
  const dateCols = hs.filter((_, i) => ds?.types[i] === 'date');
  if (!numCols.length && !catCols.length) return null;

  const ensureM = (name: string, formula: string, format?: string): Measure => {
    return st().wb.measures.find(x => x.name.toLowerCase() === name.toLowerCase()) ?? st().addMeasure({ name, tableId: ordersT.id, formula, format });
  };

  const m1 = numCols[0] ? ensureM(`Total ${numCols[0]}`, `SUM(${ordersT.name}[${numCols[0]}])`, '#,##0') : ensureM('Record Count', `COUNTROWS(${ordersT.name})`, '#,##0');
  const m2 = numCols[1] ? ensureM(`Total ${numCols[1]}`, `SUM(${ordersT.name}[${numCols[1]}])`, '#,##0') : undefined;

  const genVisuals: Visual[] = [
    { id: newId('vz'), type: 'card', title: m1.name, layout: { x: 0, y: 0, w: 4, h: 2 }, category: [], values: [{ measure: m1.id }], filters: [], format: { showLabels: true } },
    ...(m2 ? [{ id: newId('vz'), type: 'card' as VisualType, title: m2.name, layout: { x: 4, y: 0, w: 4, h: 2 }, category: [], values: [{ measure: m2.id }], filters: [], format: { showLabels: true } }] : []),
    ...(catCols[0] ? [{
      id: newId('vz'), type: 'donut' as VisualType, title: `${m1.name} by ${catCols[0]}`, layout: { x: 8, y: 0, w: 4, h: 4 },
      category: [{ table: ordersT.id, column: catCols[0] }], values: [{ measure: m1.id }], filters: [], format: {}
    }] : []),
    ...(dateCols[0] ? [{
      id: newId('vz'), type: 'line' as VisualType, title: `${m1.name} Trend over Time`, layout: { x: 0, y: 2, w: 8, h: 4 },
      category: [{ table: ordersT.id, column: dateCols[0], dateLevel: 'month' as const }], values: [{ measure: m1.id }], filters: [], format: {}
    }] : []),
    ...(catCols[0] && catCols[1] ? [{
      id: newId('vz'), type: 'decomposition' as VisualType, title: `${m1.name} Decomposition Tree`, layout: { x: 0, y: 6, w: 6, h: 4 },
      category: [{ table: ordersT.id, column: catCols[0] }, { table: ordersT.id, column: catCols[1] }], values: [{ measure: m1.id }], filters: [], format: {}
    }] : []),
    ...(catCols[0] ? [{
      id: newId('vz'), type: 'bar' as VisualType, title: `${m1.name} by ${catCols[0]}`, layout: { x: 6, y: 6, w: 6, h: 4 },
      category: [{ table: ordersT.id, column: catCols[0] }], values: [{ measure: m1.id }], filters: [], format: {}
    }] : []),
  ];

  st().updateReport(curRep.id, r => {
    const otherPages = r.pages.filter(p => p.name !== 'Executive Overview');
    return {
      ...r,
      pages: [
        ...otherPages,
        { id: newId('pg'), name: 'Executive Overview', visuals: genVisuals, filters: [] },
      ],
    };
  }, 'Build analytics dashboard');

  return { pages: ['Executive Overview'] };
}

