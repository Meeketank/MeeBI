// Changing a big table from the grid: each change becomes a step in the workbook (so undo, redo
// and autosave work as on any sheet), then runs on DuckDB's copy of the rows, and the preview
// rows in the table's sheet catch up so formulas and the model see the change.

import { useStore, renameFieldRefs, type ColumnTransform } from '../../store/store';
import { useUi } from '../../store/ui';
import { askConfirm } from '../ask';
import type { BigEdit, Raw, Table, Workbook } from '../../engine/types';
import { newId } from '../../engine/address';
import { withBigEdit, nextRid, fitsType, typeKind, stepCountSql, formulaToSql, crossRowFormulaCells, baseColumns } from '../../engine/bigEdits';
import { BIG_PREVIEW_ROWS, formulaType, readyBig } from '../../io/bigTables';

type Step = { [K in BigEdit['op']]: Omit<Extract<BigEdit, { op: K }>, 'id'> }[BigEdit['op']];

const tableOf = (id: string) => useStore.getState().wb.tables.find(t => t.id === id);

/** Why a big table read from the file per query can't be edited, and what to do. */
export const NOT_EDITABLE = (fileName: string) =>
  `${fileName} is read from the file on each query, so it can't be edited in this tab. That happens when this browser has no storage for the app's database (or the app is already open in another tab) and the file is too big for memory. Close the other tab and reload, or filter or summarise it into a smaller table to edit that.`;

/** Why a value can't go in a column, or null when it fits. */
export function misfit(v: Raw, col: { name: string; type: string }): string | null {
  if (fitsType(v, col.type)) return null;
  const kind = typeKind(col.type);
  return `${col.name} holds ${kind === 'number' ? 'numbers' : kind === 'date' ? 'dates' : 'TRUE or FALSE'}, so "${String(v)}" can't go there.`;
}

/** The preview sheet with its header row changed to follow a column step. */
function followColumns(wb: Workbook, t: Table, e: Step): Workbook {
  if (e.op !== 'addColumn' && e.op !== 'renameColumn' && e.op !== 'dropColumn') return wb;
  const at = (name: string) => t.big!.columns.findIndex(c => c.name === name);
  let c2 = t.c2;
  const sheets = wb.sheets.map(sh => {
    if (sh.id !== t.sheetId) return sh;
    const rows = sh.rows.map(r => (r ? r.slice() : r));
    const head = (rows[t.headerRow] ??= []);
    if (e.op === 'addColumn') { c2 = t.c1 + t.big!.columns.length; head[c2] = e.name; }
    else if (e.op === 'renameColumn') head[t.c1 + at(e.from)] = e.to;
    else {
      const j = t.c1 + at(e.name);
      for (const r of rows) if (r && r.length > j) r.splice(j, 1);
      c2 = Math.max(t.c1, t.c2 - 1);
    }
    return { ...sh, rows, colCount: Math.max(sh.colCount, c2 + 1) };
  });
  return { ...wb, sheets, tables: wb.tables.map(x => (x.id === t.id ? { ...x, c2 } : x)) };
}

/**
 * Make a change: a step in the workbook, then on DuckDB's rows. If DuckDB turns it down the step is
 * taken back. Returns false when it didn't happen.
 */
export async function changeBig(tableId: string, step: Step, label: string, also?: (wb: Workbook) => Workbook): Promise<boolean> {
  const t = tableOf(tableId);
  if (!t?.big) return false;
  const s = useStore.getState();
  if (!t.big.inMemory) {
    s.toast(NOT_EDITABLE(t.big.fileName), 'error');
    return false;
  }
  const e = { ...step, id: newId('be') } as BigEdit;
  s.commit(label, wb => {
    const w = followColumns(also ? also(wb) : wb, t, step);
    return { ...w, tables: w.tables.map(x => (x.id === t.id ? { ...x, big: withBigEdit(x.big!, e) } : x)) };
  });
  try {
    const now = tableOf(tableId)!;
    await readyBig(now);
    void refreshPreview(tableId);
    // formulas in single cells that read other rows are not worked out again by DuckDB: say so
    // rather than leave answers that may be out of date looking current
    const stale = crossRowFormulaCells(now.big!.edits ?? [], baseColumns(now.big!)).filter(f => !(e.op === 'set' && f.rid === e.rid && f.col === e.col));
    if (stale.length && e.op !== 'addColumn' && e.op !== 'renameColumn') useStore.getState().toast(`${stale.length.toLocaleString()} formula${stale.length === 1 ? '' : 's'} in single cells read${stale.length === 1 ? 's' : ''} other rows (such as ${stale[0].formula}) and kept ${stale.length === 1 ? 'its' : 'their'} earlier answer${stale.length === 1 ? '' : 's'}. Type ${stale.length === 1 ? 'it' : 'them'} again to update, or use a whole-column formula that reads only its own row.`, 'info');
    return true;
  } catch (err) {
    const last = useStore.getState().wb.tables.find(x => x.id === tableId)?.big?.edits?.at(-1);
    if (last?.id === e.id) useStore.getState().undo();
    useStore.getState().toast(`That change couldn't be made: ${(err as Error).message}`, 'error');
    return false;
  }
}

/** The next row id, for a row being added. */
export const newRowId = (t: Table) => nextRid(t.big!);

/** Bring the preview rows in the table's sheet in line with DuckDB's (not an undo step of its own). */
export async function refreshPreview(tableId: string): Promise<void> {
  const t = tableOf(tableId);
  if (!t?.big) return;
  const { bigPage } = await import('../../io/bigTables');
  const f = await bigPage(t, 0, BIG_PREVIEW_ROWS);
  const cur = tableOf(tableId);
  if (!cur || cur.big?.edits?.at(-1)?.id !== t.big.edits?.at(-1)?.id) return; // another change came in meanwhile
  useStore.getState().commitQuiet('Preview', wb => ({
    ...wb,
    sheets: wb.sheets.map(sh => {
      if (sh.id !== t.sheetId) return sh;
      const rows = sh.rows.slice(0, t.headerRow + 1);
      rows[t.headerRow] = t.big!.columns.map(c => c.name);
      f.rows.forEach((r, i) => { rows[t.headerRow + 1 + i] = r.slice(); });
      // a column converted to dates shows as dates (its values come back as date serials)
      const colStyles = { ...sh.colStyles };
      f.formats?.forEach((nf, i) => { const c = t.c1 + i; if (nf && !colStyles[c]?.nf) colStyles[c] = { ...(colStyles[c] ?? {}), nf }; });
      return { ...sh, rows, colStyles, rowCount: Math.max(sh.rowCount, rows.length + 20) };
    }),
    tables: wb.tables.map(x => (x.id === t.id ? { ...x, endRow: t.headerRow + Math.max(1, f.rows.length), c2: t.c1 + Math.max(0, t.big!.columns.length - 1) } : x)),
  }));
}

/** A heading not used yet ("Column 9", "Notes 2"). */
export function freeName(t: Table, base: string): string {
  const taken = new Set(t.big!.columns.map(c => c.name.toLowerCase()));
  if (!taken.has(base.toLowerCase())) return base;
  for (let i = 2; ; i++) if (!taken.has(`${base} ${i}`.toLowerCase())) return `${base} ${i}`;
}

// ── the Data tab's clean-ups on a big table: each runs on every row in DuckDB, as one step ──

/** Ready to change: open and held in DuckDB's store. Says why not when it isn't. */
async function readyToChange(t: Table): Promise<boolean> {
  const s = useStore.getState();
  if (!t.big!.inMemory) { s.toast(NOT_EDITABLE(t.big!.fileName), 'error'); return false; }
  if (!(await readyBig(t))) { s.toast(`Open ${t.big!.fileName} again from the ${t.name} sheet first. A browser can only read a file you pick.`, 'error'); return false; }
  return true;
}

/** The answer to a step's count query (see stepCountSql), before the step is made. */
async function countFor(t: Table, step: Step): Promise<Raw[]> {
  const { queryFrame, ridExpr } = await import('../../io/duck');
  const sql = stepCountSql(t.big!.view, { ...step, id: '' } as BigEdit, t.big!.columns.map(c => c.name), ridExpr(t.big!.view));
  return sql ? (await queryFrame(sql)).rows[0] ?? [0] : [0];
}

/** Run a long change with the loading screen up, since it goes through every row. */
async function busy<T>(t: Table, title: string, run: () => Promise<T>): Promise<T> {
  const ui = useUi.getState();
  ui.setLoading({ title, done: 0.3, stage: `${t.big!.rows.toLocaleString()} rows in DuckDB` });
  try { return await run(); } finally { ui.setLoading(null); }
}

const plural = (n: number, one: string) => `${n.toLocaleString()} ${one}${n === 1 ? '' : 's'}`;

/** A column clean-up from the Data tab (trim, case, fill down, replace, convert) on every row. */
export async function transformBig(tableId: string, column: string, op: ColumnTransform, arg?: { find?: string; replace?: string }): Promise<void> {
  const t = tableOf(tableId);
  const col = t?.big?.columns.find(c => c.name.toLowerCase() === column.toLowerCase());
  if (!t || !col) return;
  const s = useStore.getState();
  const kind = typeKind(col.type);
  const holds = kind === 'number' ? 'numbers' : kind === 'date' ? 'dates' : kind === 'bool' ? 'TRUE or FALSE' : 'text';
  let step: Step;
  switch (op) {
    case 'trim': case 'clean': case 'upper': case 'lower': case 'proper':
      if (kind !== 'text') { s.toast(`${col.name} holds ${holds}, so there is no text to change.`, 'info'); return; }
      step = { op: 'transform', col: col.name, type: col.type, fn: op };
      break;
    case 'fillDown': step = { op: 'transform', col: col.name, type: col.type, fn: 'fillDown' }; break;
    case 'replace':
      if (!arg?.find) return;
      step = { op: 'replace', col: col.name, type: col.type, find: arg.find, to: arg.replace ?? '' };
      break;
    case 'toNumber':
      if (kind === 'number') { s.toast(`${col.name} already holds numbers.`, 'info'); return; }
      if (kind === 'date') { s.toast(`${col.name} holds dates. Use YEAR or MONTH in a calculated column to get numbers from them.`, 'info'); return; }
      step = { op: 'retype', col: col.name, from: col.type, to: 'DOUBLE' };
      break;
    case 'toDate':
      if (kind === 'date') { s.toast(`${col.name} already holds dates.`, 'info'); return; }
      if (kind !== 'text') { s.toast(`${col.name} holds ${holds}. Convert to dates reads dates written as text.`, 'info'); return; }
      step = { op: 'retype', col: col.name, from: col.type, to: 'DATE', order: s.wb.settings.dateOrder };
      break;
    case 'toText':
      if (kind === 'text') { s.toast(`${col.name} already holds text.`, 'info'); return; }
      step = { op: 'retype', col: col.name, from: col.type, to: 'VARCHAR' };
      break;
  }
  if (!(await readyToChange(t))) return;
  const label = op === 'replace' ? `Replace in ${col.name}` : step.op === 'retype' ? `Convert ${col.name}` : `Clean up ${col.name}`;
  try {
    const counted = await busy(t, `Checking ${col.name}`, () => countFor(t, step));
    const n = Number(counted[0] ?? 0);
    if (step.op === 'retype') {
      const lost = Number(counted[1] ?? 0);
      const to = step.to === 'DOUBLE' ? 'numbers' : step.to === 'DATE' ? 'dates' : 'text';
      if (!n && lost) { s.toast(`None of the values in ${col.name} read as ${to} (for example "${String(counted[2] ?? '')}"), so it was left as it is.`, 'error'); return; }
      if (!n) { s.toast('Nothing to change.', 'info'); return; }
      // a column of a big table holds one type, so a value that doesn't convert can't stay as text
      if (lost && !(await askConfirm(`Convert ${col.name} to ${to}?`, `${plural(lost, 'value')} (such as "${String(counted[2] ?? '')}") can't be read as ${to} and will become blank. ${plural(n, 'value')} convert. You can undo this with Ctrl+Z.`))) return;
      if (await busy(t, `Converting ${col.name}`, () => changeBig(tableId, step, label))) s.toast(`Converted ${plural(n, 'value')} to ${to}.`, 'success');
      return;
    }
    if (!n) { s.toast('Nothing to change.', 'info'); return; }
    if (await busy(t, `Changing ${col.name}`, () => changeBig(tableId, step, label))) s.toast(op === 'replace' ? `Replaced in ${plural(n, 'cell')}.` : `Updated ${plural(n, 'value')}.`, 'success');
  } catch (e) { s.toast(`That change couldn't be made: ${(e as Error).message}`, 'error'); }
}

/** Remove duplicate or blank rows from every row of a big table. */
export async function removeRowsBig(tableId: string, which: 'dedupe' | 'dropBlankRows'): Promise<void> {
  const t = tableOf(tableId);
  if (!t?.big || !(await readyToChange(t))) return;
  const s = useStore.getState();
  const what = which === 'dedupe' ? 'duplicate row' : 'blank row';
  try {
    const n = Number((await busy(t, `Looking for ${what}s`, () => countFor(t, { op: which, count: 0 })))[0] ?? 0);
    if (!n) { s.toast(`No ${what}s in ${t.big.rows.toLocaleString()} rows.`, 'info'); return; }
    const how = which === 'dedupe' ? 'Rows that repeat an earlier row in every column go; the first of each stays.' : 'Rows with every column empty go.';
    if (!(await askConfirm(`Remove ${plural(n, what)}?`, `${how} You can undo this with Ctrl+Z.`))) return;
    if (await busy(t, `Removing ${what}s`, () => changeBig(tableId, { op: which, count: n }, which === 'dedupe' ? 'Remove duplicate rows' : 'Remove blank rows'))) s.toast(`Removed ${plural(n, what)}.`, 'success');
  } catch (e) { s.toast(`That change couldn't be made: ${(e as Error).message}`, 'error'); }
}

/** A calculated column ([@Units]*[@Price]) worked out by DuckDB for every row. Returns why not, or null. */
export async function addFormulaColumnBig(tableId: string, name: string, formula: string): Promise<string | null> {
  const t = tableOf(tableId);
  if (!t?.big) return 'Table not found';
  const heading = name.trim() || freeName(t, 'Calculated');
  if (t.big.columns.some(c => c.name.toLowerCase() === heading.toLowerCase())) return `There is already a column called ${heading}.`;
  // [@Units] and [@[Unit Price]] are the same row's columns, which is what a big table's formulas read
  const f = '=' + formula.trim().replace(/^=/, '').replace(/\[@\[([^\]]*)\]\]/g, '[$1]').replace(/\[@/g, '[');
  const sql = formulaToSql(f, t.big.columns.map(c => c.name));
  if ('error' in sql) return sql.error;
  if (!(await readyToChange(t))) return '';
  const ty = await formulaType(t, sql.sql);
  if ('error' in ty) return `That formula doesn't work out: ${ty.error}`;
  return (await busy(t, `Working out ${heading}`, () => changeBig(tableId, { op: 'addColumn', name: heading, type: ty.type, formula: f }, `Add formula column ${heading}`))) ? null : '';
}

/** Rename a big table's column, in DuckDB too, with the pivots and visuals that use it following. */
export async function renameColumnBig(tableId: string, from: string, to: string): Promise<void> {
  const t = tableOf(tableId);
  const name = to.trim();
  if (!t?.big || !name || name === from) return;
  if (t.big.columns.some(c => c.name.toLowerCase() === name.toLowerCase() && c.name !== from)) { useStore.getState().toast(`There is already a column called ${name}.`, 'error'); return; }
  await changeBig(tableId, { op: 'renameColumn', from, to: name }, `Rename ${from}`, wb => renameFieldRefs(wb, tableId, from, name));
}
