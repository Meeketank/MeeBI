// Runs code from the Code studio against the open workbook: DAX in MeeBI's DAX
// engine, Power Query M in its M engine, SQL in DuckDB (the workbook tables it
// names are copied in first, dates as dates) and Python in the background
// Pyodide worker. Every run comes back in one shape: tables, printed output and
// an error, if any.

import { useStore } from '../../store/store';
import { runDaxQuery } from '../../engine/daxQuery';
import { stripDaxComments } from '../../engine/dax';
import { serialToParts } from '../../engine/values';
import { splitSqlStatements, stripSqlComments, type CodeLang } from '../../engine/code/common';
import { frameFromDataset } from '../../io/sources';
import type { Frame } from '../../engine/pipeline';
import type { Raw, Value } from '../../engine/types';
import { runContext } from '../data/queryRuntime';

export interface RunTable { title: string; headers: string[]; rows: Value[][]; total?: number; dateCols?: Set<number>; /** SQL that gives every row, for a result cut to the first 1,000 on screen */ fullSql?: string }
export interface RunResult { tables: RunTable[]; output: string[]; error?: string; ms: number }

const TABLE_FNS = /^(SUMMARIZECOLUMNS|SUMMARIZE|FILTER|TOPN|VALUES|DISTINCT|ADDCOLUMNS|SELECTCOLUMNS|CALCULATETABLE|DATATABLE|ROW|CROSSJOIN|UNION|GENERATE|GROUPBY|TREATAS|ALL|ALLEXCEPT|ALLSELECTED|SAMPLE|EXCEPT|INTERSECT|NATURALINNERJOIN|NATURALLEFTOUTERJOIN|TOPNSKIP|DATESBETWEEN|CALENDAR|CALENDARAUTO|GENERATESERIES)\s*\(/i;

/** A measure or expression written on its own becomes a query that shows its value. */
export function daxAsQuery(code: string): string {
  const text = stripDaxComments(code).trim();
  if (!text || /\bEVALUATE\b/i.test(text)) return code;
  const s = useStore.getState();
  const tables = s.wb.tables.map(t => t.name);
  // "Total Sales = SUM(Sales[Sales])" or "Sales[Total] = …": a measure
  const m = /^(?:('[^']+'|[A-Za-z_][\w ]*?)?\s*\[([^\]]+)\]|([A-Za-z_][\w %]*?))\s*:?=\s*([\s\S]+)$/.exec(text);
  if (m && !/^(?:VAR|RETURN)\b/i.test(text)) {
    const name = (m[2] ?? m[3]).trim();
    const home = m[1] ?? (tables[0] ? (/^[A-Za-z_]\w*$/.test(tables[0]) ? tables[0] : `'${tables[0]}'`) : 'Model');
    return `DEFINE\n  MEASURE ${home}[${name}] = ${m[4].trim()}\nEVALUATE\nROW("${name.replace(/"/g, '""')}", [${name}])`;
  }
  if (TABLE_FNS.test(text) || tables.some(t => text === t || text === `'${t}'`)) return `EVALUATE\n${text}`;
  return `EVALUATE\nROW("Value", ${text})`;
}

function runDax(code: string): RunResult {
  const t0 = performance.now();
  const s = useStore.getState();
  const results = runDaxQuery(s.wb, s.engine, daxAsQuery(code));
  const errs = results.filter(r => r.error);
  // a column that is a date column of a table shows as a date
  const dateCols = (headers: string[]) => {
    const real = new Set<number>(), guessed = new Set<number>();
    headers.forEach((h, i) => {
      const m = /^(?:(.+))?\[([^\]]+)\]$/.exec(h);
      const t = m?.[1] ? s.wb.tables.find(x => x.name === m[1]) : undefined;
      const ds = t ? s.model.dataset(t.id) : null;
      if (ds && ds.types[ds.headers.indexOf(m![2])] === 'date') real.add(i);
      // a renamed date column ("Order Date"): the heading ends in date or day and says no count or total
      else if (/\b(?:date|day)\]?$/i.test(h.trim()) && !/count|total|sum|number|qty|quantity|amount|avg|average|days|holiday/i.test(h)) guessed.add(i);
    });
    return { real, guessed };
  };
  const tables = results.filter(r => !r.error).map((r, i) => {
    const headers = r.headers.map(h => h.replace(/^\[|\]$/g, ''));
    const { real, guessed } = dateCols(r.headers);
    // a guessed column shows as dates only when every value is a whole number between 1950 and 2100
    for (const j of [...guessed]) if (!r.rows.every(row => row[j] === null || (typeof row[j] === 'number' && Number.isInteger(row[j]) && (row[j] as number) >= 18264 && (row[j] as number) <= 73051))) guessed.delete(j);
    const dc = new Set([...real, ...guessed]);
    return { title: results.length > 1 ? `Result ${i + 1}` : 'Result', headers: headers.map(h => h.replace(/^.*\[([^\]]+)\]$/, '$1')), rows: r.rows, dateCols: dc };
  });
  return { tables, output: [], error: errs.length ? errs.map(e => e.error).join('\n') : undefined, ms: performance.now() - t0 };
}

async function runM(code: string): Promise<RunResult> {
  const t0 = performance.now();
  const { readMSource } = await import('../../io/sources');
  try {
    const f = await readMSource(code, runContext());
    return { tables: [{ title: 'Result', headers: f.headers, rows: f.rows as Value[][], dateCols: dateColsOf(f) }], output: [], ms: performance.now() - t0 };
  } catch (e) {
    return { tables: [], output: [], error: (e as Error).message, ms: performance.now() - t0 };
  }
}

function dateColsOf(f: Frame): Set<number> {
  const out = new Set<number>();
  f.formats?.forEach((fmt, i) => { if (fmt && /d|y/i.test(fmt) && !/[#0]/.test(fmt)) out.add(i); });
  return out;
}

const iso = (serial: number) => { const p = serialToParts(serial); return `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`; };

/** Copy the workbook tables the SQL names into DuckDB, with dates as real dates. */
async function syncTables(sql: string): Promise<void> {
  const s = useStore.getState();
  const { loadFrameIntoEngine, bigSources } = await import('../../io/duck');
  const files = new Set(bigSources().map(b => b.name.toLowerCase()));
  const esc = (x: string) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  for (const t of s.wb.tables) {
    if (files.has(t.name.toLowerCase())) continue;
    if (!new RegExp(`(^|[^A-Za-z0-9_])"?${esc(t.name)}"?([^A-Za-z0-9_]|$)`, 'i').test(sql)) continue;
    const ds = s.model.dataset(t.id);
    if (!ds) continue;
    const f = frameFromDataset(ds);
    const dates = ds.types.map((ty, i) => (ty === 'date' ? i : -1)).filter(i => i >= 0);
    const rows: Raw[][] = dates.length ? f.rows.map(r => { const x = [...r]; for (const i of dates) if (typeof x[i] === 'number') x[i] = iso(x[i] as number); return x; }) : f.rows;
    await loadFrameIntoEngine(t.name, { ...f, rows });
  }
}

/** The in-browser DuckDB has no clock, so CURRENT_DATE and NOW() are read as today's date and time before it runs. */
export function withToday(sql: string, now = new Date()): { sql: string; changed: boolean } {
  const pad = (n: number) => String(n).padStart(2, '0');
  const day = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
  const ts = `${day} ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`;
  let changed = false;
  // only outside quoted text: 'due CURRENT_DATE' in a string stays as written
  const out = sql.split(/('(?:[^']|'')*'|"(?:[^"]|"")*")/).map((part, i) => (i % 2 ? part : part
    .replace(/\b(CURRENT_DATE|today\(\))(?!\w)/gi, () => { changed = true; return `DATE '${day}'`; })
    .replace(/\b(CURRENT_TIMESTAMP|now\(\)|get_current_timestamp\(\)|localtimestamp)(?!\w)/gi, () => { changed = true; return `TIMESTAMP '${ts}'`; }))).join('');
  return { sql: out, changed };
}

/** Statements that change or remove data, rather than read it. */
export const CHANGES_DATA = /^\s*(?:DELETE|UPDATE|DROP|TRUNCATE|ALTER|INSERT|MERGE|CREATE\s+OR\s+REPLACE|REPLACE)\b/i;

/** The big tables (held in the query engine itself, not copied) a statement names. */
export function bigTablesNamed(sql: string, names: string[]): string[] {
  const esc = (x: string) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return names.filter(n => new RegExp(`(^|[^A-Za-z0-9_])"?${esc(n)}"?([^A-Za-z0-9_]|$)`, 'i').test(sql));
}

async function runSql(code: string): Promise<RunResult> {
  const t0 = performance.now();
  const d = await import('../../io/duck');
  const out: RunResult = { tables: [], output: [], ms: 0 };
  let clock = false;
  try {
    await syncTables(stripSqlComments(code));
    const stmts = splitSqlStatements(code);
    // a big table lives in the query engine itself: a statement that changes it changes the real data, with no undo
    const bigNames = d.bigSources().map(b => b.name);
    const risky = stmts.map(st => stripSqlComments(st).trim()).filter(st => CHANGES_DATA.test(st) && bigTablesNamed(st, bigNames).length);
    if (risky.length) {
      const { askConfirm } = await import('../ask');
      const names = [...new Set(risky.flatMap(st => bigTablesNamed(st, bigNames)))];
      const ok = await askConfirm('Change the big table?', `This SQL changes ${names.join(', ')} itself (${risky.map(st => st.split(/\s+/)[0].toUpperCase()).join(', ')}). It cannot be undone. Run it?`, { danger: true, okLabel: 'Run it' });
      if (!ok) return { tables: [], output: ['Nothing was run.'], ms: performance.now() - t0 };
    }
    for (let i = 0; i < stmts.length; i++) {
      const st = stmts[i];
      const dated = withToday(stripSqlComments(st).trim());
      const body = dated.sql;
      clock ||= dated.changed;
      const r = await d.runBigSql(body, 1000);
      const reads = /^(SELECT|WITH|FROM|VALUES|TABLE|DESCRIBE|SHOW|SUMMARIZE|PIVOT|UNPIVOT)\b/i.test(body);
      if (reads) {
        const title = /^--\s*(.+)$/m.exec(st)?.[1]?.trim() ?? (stmts.length > 1 ? `Statement ${i + 1}` : 'Result');
        out.tables.push({ title, headers: r.frame.headers, rows: r.frame.rows as Value[][], total: r.truncated ? r.total : undefined, dateCols: dateColsOf(r.frame), ...(r.truncated ? { fullSql: body } : {}) });
      } else {
        const touched = bigTablesNamed(body, bigNames);
        // a workbook table is copied into the engine for each run: a change to the copy leaves the sheet as it is
        const copyOnly = CHANGES_DATA.test(body) && !touched.length;
        out.output.push(`${body.split(/\s+/).slice(0, 3).join(' ')}… done${r.frame.rows[0]?.[0] !== undefined && /^(INSERT|UPDATE|DELETE)/i.test(body) ? ` (${r.frame.rows[0][0]} rows)` : ''}.${copyOnly ? ' This changed a copy of the table for this run only: the workbook is unchanged. To change it, add the result of a SELECT to a sheet.' : ''}`);
      }
    }
  } catch (e) {
    out.error = (e as Error).message.replace(/^.*?Error:\s*/, '');
  }
  if (clock) out.output.unshift(`CURRENT_DATE was read as today, ${withToday('CURRENT_DATE').sql.slice(6, 16)}.`);
  out.ms = performance.now() - t0;
  return out;
}

async function runPy(code: string, name: string): Promise<RunResult> {
  const t0 = performance.now();
  // a workbook from a file asks before its Python runs
  const { confirmWorkbookCode } = await import('../../macros/runtime');
  if (!(await confirmWorkbookCode('Python'))) return { tables: [], output: [], error: 'Python stays off until you trust this workbook.', ms: 0 };
  const { runPython } = await import('../../python/run');
  const r = await runPython({ name, code });
  const output = [...(r.output ?? [])];
  return { tables: [], output, error: r.ok ? undefined : r.error, ms: performance.now() - t0 };
}

/** Run code in its language. */
export async function runCode(lang: CodeLang, code: string, name = 'Code studio'): Promise<RunResult> {
  if (!code.trim()) return { tables: [], output: [], error: 'There is no code to run yet.', ms: 0 };
  switch (lang) {
    case 'dax': return runDax(code);
    case 'm': return runM(code);
    case 'sql': return runSql(code);
    case 'python': return runPy(code, name);
  }
}

/** Every row of a SQL result that was cut to 1,000 on screen (up to a sheet's 1,048,575 rows). */
export async function fullResult(t: RunTable): Promise<RunTable> {
  if (!t.fullSql) return t;
  const d = await import('../../io/duck');
  const r = await d.runBigSql(t.fullSql, 1_048_575);
  return { ...t, rows: r.frame.rows as Value[][], total: r.truncated ? r.total : undefined };
}

/** A result as a grid for a new sheet (dates as dates). */
export function resultGrid(t: RunTable): Raw[][] {
  return [t.headers, ...t.rows.map(r => r.map(v => (v === undefined ? null : (v as Raw))))];
}
