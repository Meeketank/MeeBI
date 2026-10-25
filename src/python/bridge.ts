// The page side of Python scripts: what the script can read (a snapshot of the
// tables and sheets it names) and applying what it changed.

import type { Raw, Value, Workbook, Sheet } from '../engine/types';
import { isError } from '../engine/types';
import type { Model } from '../engine/model';
import type { CalcEngine } from '../engine/calc';
import { usedExtent } from '../engine/workbook';
import { parseA1, colToLetters } from '../engine/address';
import type { PyCell, PyOp, PySnapshot } from './core';

const MAX_SHEET_CELLS = 2_000_000;

/** Every quoted string in the script ("Sales", 'Summary'…), lower-cased. */
export function stringLiterals(code: string): Set<string> {
  const out = new Set<string>();
  for (const m of code.matchAll(/(["'])((?:\\.|(?!\1)[^\\\n])*)\1/g)) out.add(m[2].replace(/\\(.)/g, '$1').trim().toLowerCase());
  return out;
}

const cellOf = (v: Value): PyCell => (isError(v) ? { $error: v.code } : (v as PyCell));

function sheetSnapshot(sh: Sheet, engine: CalcEngine) {
  const ext = usedExtent(sh);
  const rows = Math.min(ext.rows, Math.max(1, Math.floor(MAX_SHEET_CELLS / Math.max(1, ext.cols))));
  const values: PyCell[][] = [];
  const formulas: Record<string, string> = {};
  for (let r = 0; r < rows; r++) {
    const src = sh.rows[r];
    const row: PyCell[] = [];
    for (let c = 0; c < ext.cols; c++) {
      const raw = src?.[c];
      if (typeof raw === 'string' && raw.startsWith('=')) { formulas[`${r}:${c}`] = raw; row.push(cellOf(engine.getValue(sh.id, r, c))); }
      else row.push(raw === undefined ? null : (raw as PyCell));
    }
    while (row.length && row[row.length - 1] === null) row.pop();
    values.push(row);
  }
  return { name: sh.name, values, formulas };
}

/**
 * What a script gets to read: the tables and sheets whose names it mentions in
 * quotes, plus the active sheet. A script that picks names at run time
 * (meebi.table(name), a loop over meebi.tables()) gets every table.
 */
export function buildSnapshot(wb: Workbook, model: Model, engine: CalcEngine, activeSheetId: string, code: string): PySnapshot {
  const lits = stringLiterals(code);
  const allTables = /meebi\.table\s*\(\s*[^'"\s)]/.test(code) || /meebi\.tables\s*\(/.test(code);
  const allSheets = /meebi\.sheet\s*\(\s*[^'"\s)]/.test(code) || /meebi\.sheets\s*\(/.test(code);
  const tables = wb.tables.filter(t => allTables || lits.has(t.name.toLowerCase())).flatMap(t => {
    const ds = model.dataset(t.id);
    if (!ds) return [];
    return [{ name: t.name, headers: ds.headers, types: ds.types as string[], cols: ds.cols.map(col => col.map(cellOf)) }];
  });
  const active = wb.sheets.find(s => s.id === activeSheetId) ?? wb.sheets[0];
  const sheets = wb.sheets.filter(s => s.id === active.id || allSheets || lits.has(s.name.toLowerCase())).map(s => sheetSnapshot(s, engine));
  return { tables, sheets, active: active.name, sheetNames: wb.sheets.map(s => s.name), tableNames: wb.tables.map(t => t.name) };
}

const DATE_FORMAT = 'dd-mm-yyyy';
const isDate = (v: unknown): v is { $date: number } => !!v && typeof v === 'object' && '$date' in (v as object);

/** Cells from Python as cell values, and which columns held dates. */
export function toGrid(rows: PyCell[][]): { grid: Raw[][]; dateCols: Set<number> } {
  const dateCols = new Set<number>();
  const grid = rows.map(row => row.map((v, c) => {
    if (isDate(v)) { dateCols.add(c); return Number.isInteger(v.$date) ? v.$date : Math.round(v.$date * 86400) / 86400; }
    if (v && typeof v === 'object' && '$error' in v) return '=' + v.$error;
    return v as Raw;
  }));
  return { grid, dateCols };
}

/** The pieces of the page a script's changes go through (the macro API and the store). */
export interface OpTarget {
  sheet(name: string): Record<string, (...a: unknown[]) => unknown>;
  addSheet(name: string): void;
  setTable(name: string, grid: Raw[][], formats: Record<string, string>): void;
  alert(msg: string): void;
}

/** Apply a script's changes in order. */
export function applyOps(ops: PyOp[], target: OpTarget) {
  for (const op of ops) {
    if (op.t === 'alert') { target.alert(op.message); continue; }
    if (op.t === 'wb') { if (op.fn === 'addSheet') target.addSheet(String(op.args[0])); continue; }
    if (op.t === 'setTable') {
      const { grid, dateCols } = toGrid(op.rows);
      const formats: Record<string, string> = {};
      for (const c of dateCols) formats[String(grid[0][c]).toLowerCase()] = DATE_FORMAT;
      target.setTable(op.name, grid, formats);
      continue;
    }
    const sh = target.sheet(op.sheet);
    const fn = sh[op.fn];
    if (typeof fn !== 'function') throw new Error(`Unknown sheet action ${op.fn}`);
    if (op.fn === 'setValues') {
      const [a1, rows] = op.args as [string, PyCell[][]];
      const { grid, dateCols } = toGrid(rows);
      fn.call(sh, a1, grid);
      if (dateCols.size) {
        const a = parseA1(a1)!;
        for (const j of dateCols) {
          const hit = rows.map((row, i) => (isDate(row[j]) ? i : -1)).filter(i => i >= 0);
          const top = a.r + hit[0] + 1, bottom = a.r + hit[hit.length - 1] + 1, col = colToLetters(a.c + j);
          sh.format.call(sh, `${col}${top}:${col}${bottom}`, { numberFormat: DATE_FORMAT });
        }
      }
      continue;
    }
    fn.apply(sh, op.args);
  }
}
