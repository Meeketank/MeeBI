// Finance actions shared by the Finance tab, its dialogs and plain-English commands.

import { useStore } from '../../store/store';
import { setCells, setStyles, uniqueName, sanitizeSheetName, getStyle, getRaw, createSheet, createWorkbook } from '../../engine/workbook';
import { newId, colToLetters } from '../../engine/address';
import type { CellStyle, Range, Raw, Scenario, Sheet, Workbook } from '../../engine/types';
import { buildTemplate, TEMPLATES, NUM2, type TemplateKind, type TemplateOptions } from '../../engine/finance/templates';
import { scaleFormat, negativeFormat, accountingFormat, scaleOf, type NegativeStyle, type ScaleUnit } from '../../engine/finance/formats';
import { runGoalSeek, runSolver, buildDataTable, scenarioSummary, captureScenario, resolveCells, cellLabel, type SolverSpec, type DataTableSpec, type SolverOutcome } from '../../engine/finance/whatif';
import { isDateFormat } from '../../engine/format';
import { isFormula } from '../../engine/formula/parser';
import { addonBuilder, addonForGroup } from '../../engine/finance/addonRegistry';
import { useAddons } from '../../store/addons';
import { useUi } from '../../store/ui';

const st = () => useStore.getState();
const active = () => { const s = st(); return s.wb.sheets.find(x => x.id === s.activeSheetId) ?? s.wb.sheets[0]; };
const mapSheet = (wb: Workbook, sid: string, fn: (s: Sheet) => Sheet): Workbook => ({ ...wb, sheets: wb.sheets.map(s => (s.id === sid ? fn(s) : s)) });

/** The selection, or every used cell when only one cell is selected and `wholeSheet` is set. */
function target(wholeSheet: boolean): Range {
  const rg = st().selectedRange();
  if (!wholeSheet || rg.r1 !== rg.r2 || rg.c1 !== rg.c2) return rg;
  const sh = active();
  let cols = 0; for (const row of sh.rows) if (row && row.length > cols) cols = row.length;
  return { r1: 0, c1: 0, r2: Math.max(0, sh.rows.length - 1), c2: Math.max(0, cols - 1) };
}

/** Change the number format of numeric cells only (dates, text and blanks keep theirs). */
function restyleNumbers(label: string, wholeSheet: boolean, fn: (nf: string | undefined) => string): number {
  const s = st(), sh = active(), rg = target(wholeSheet);
  const r2 = Math.min(rg.r2, rg.r1 + 100_000), c2 = Math.min(rg.c2, rg.c1 + 1000);
  let n = 0;
  const styles = { ...sh.styles };
  for (let r = rg.r1; r <= r2; r++) for (let c = rg.c1; c <= c2; c++) {
    const raw = sh.rows[r]?.[c];
    const empty = raw === null || raw === undefined || raw === '';
    // empty cells in a picked range get the format too (numbers typed there later show the same way)
    if (empty ? wholeSheet : typeof s.engine.getValue(sh.id, r, c) !== 'number') continue;
    const cur = getStyle(sh, r, c);
    if (isDateFormat(cur?.nf) || cur?.nf?.includes('%')) continue;
    const k = `${r}:${c}`;
    styles[k] = { ...(styles[k] ?? sh.colStyles[c] ?? {}), nf: fn(cur?.nf) };
    n++;
  }
  if (n) s.commit(label, wb => mapSheet(wb, sh.id, x => ({ ...x, styles })));
  return n;
}

/** Show the selected numbers in thousands, millions, lakhs, crores… without changing them. */
export function applyScale(unit: ScaleUnit, wholeSheet = false): number {
  const n = restyleNumbers(unit === 'units' ? 'Show in units' : `Show in ${unit}`, wholeSheet, nf => scaleFormat(nf, unit));
  if (!n) st().toast('Select the numbers to rescale first.', 'info');
  return n;
}

export function applyNegatives(style: NegativeStyle, zeroDash = false, wholeSheet = false): number {
  const n = restyleNumbers('Negative numbers', wholeSheet, nf => negativeFormat(nf, style, zeroDash));
  if (!n) st().toast('Select the numbers first.', 'info');
  return n;
}

export function applyAccounting(decimals = 2, wholeSheet = false): number {
  const n = restyleNumbers('Accounting format', wholeSheet, nf => { const unit = scaleOf(nf); return unit === 'units' ? accountingFormat(decimals) : scaleFormat(accountingFormat(decimals), unit); });
  if (!n) st().toast('Select the numbers first.', 'info');
  return n;
}

/** The scale the active cell is shown in. */
export const currentScale = (): ScaleUnit => { const sh = active(); const a = st().selectedRange(); return scaleOf(getStyle(sh, a.r1, a.c1)?.nf); };

/** Financial statement lines: single line above, double line below, or both (a total). */
export function statementLine(kind: 'top' | 'double' | 'total' | 'none', rg: Range = st().selectedRange()) {
  const s = st(), sh = active();
  const color = '#0f172a';
  let next = sh;
  if (kind === 'none') next = setStyles(next, rg, p => { if (!p) return p; const { bd, bds, ...rest } = p; const b2 = { ...bd }; const s2 = { ...bds }; delete b2.t; delete b2.b; delete s2.t; delete s2.b; return { ...rest, ...(Object.keys(b2).length ? { bd: b2 } : {}), ...(Object.keys(s2).length ? { bds: s2 } : {}) }; });
  if (kind === 'top' || kind === 'total') next = setStyles(next, { ...rg, r2: rg.r1 }, p => ({ ...p, bd: { ...p?.bd, t: color }, bds: { ...p?.bds, t: 'thin' } }));
  if (kind === 'double' || kind === 'total') next = setStyles(next, { ...rg, r1: rg.r2 }, p => ({ ...p, bd: { ...p?.bd, b: color }, bds: { ...p?.bds, b: 'double' } }));
  if (kind === 'total') next = setStyles(next, rg, p => ({ ...p, b: true }));
  s.commit(kind === 'total' ? 'Total line' : kind === 'top' ? 'Single top border' : kind === 'double' ? 'Double bottom border' : 'Remove statement lines', wb => mapSheet(wb, sh.id, () => next));
}

/** Single or double accounting underline on the text of the selection. */
export function accountingUnderline(double: boolean) {
  st().styleSelection(p => ({ u: double ? undefined : !(p?.u) || undefined, u2: double ? !(p?.u2) || undefined : undefined }));
}

// ── templates ───────────────────────────────────────────────────────────

/** Add a ready-made model as a new sheet (existing sheets are never touched) and open it. */
/**
 * An add-on's sheet needs that add-on installed (and its code loaded). If it is not, offer it in the Add-ons
 * dialog and stop with a plain message, which a macro or an English command shows as its answer.
 */
function needAddon(kind: TemplateKind) {
  const def = TEMPLATES.find(t => t.kind === kind)!;
  const addon = addonForGroup(def.group);
  if (!addon || addonBuilder(kind)) return;
  if (useAddons.getState().installed.includes(addon.id)) throw new Error(`The ${addon.name} add-on is still loading. Try again in a moment.`);
  useUi.getState().open('plugins', { focus: addon.id });
  throw new Error(`${def.title} comes with ${addon.plugin}, which is not installed. Install it from Plug-ins (MeeLabs tab), then try again.`);
}

export function insertTemplate(kind: TemplateKind, o: TemplateOptions = {}): string {
  const s = st();
  needAddon(kind);
  const def = TEMPLATES.find(t => t.kind === kind)!;
  const name = uniqueName(sanitizeSheetName(def.name), s.wb.sheets.map(x => x.name));
  const sheet = buildTemplate(kind, o, name);
  s.commit(`Insert ${def.title}`, wb => ({ ...wb, sheets: [...wb.sheets, sheet] }));
  useStore.setState({ activeSheetId: sheet.id, view: 'sheet' });
  s.toast(`${def.title} added on the sheet "${name}". Fill in the blue cells.`, 'success');
  return name;
}

/** Start a new workbook that holds just this ready-made sheet (from the start screen). */
export function startFromTemplate(kind: TemplateKind, o: TemplateOptions = {}): string {
  needAddon(kind);
  const def = TEMPLATES.find(t => t.kind === kind)!;
  const name = sanitizeSheetName(def.name);
  const sheet = buildTemplate(kind, o, name);
  const wb = createWorkbook(def.title);
  st().openWorkbook({ ...wb, sheets: [sheet] }, `${def.title} is ready. Fill in the blue cells; every other number is a live formula.`);
  useStore.setState({ activeSheetId: sheet.id, view: 'sheet' });
  return name;
}

// ── settings ────────────────────────────────────────────────────────────

export function setIterative(on: boolean, maxIterations = 100, maxChange = 0.001) {
  const s = st();
  s.setSettings({ calc: { iterate: on, maxIterations: Math.max(1, Math.min(32767, Math.round(maxIterations))), maxChange: Math.max(0, maxChange) } });
  const it = s.engine.lastIterations;
  s.toast(on ? `Iterative calculation is on (up to ${maxIterations} iterations, max change ${maxChange}).${it > 1 ? ` The last calculation took ${it} iterations.` : ''}` : 'Iterative calculation is off. Circular references show #CIRC!.', 'success');
}

export const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

export function setFiscalYear(startMonth: number) {
  const m = Math.max(1, Math.min(12, Math.round(startMonth)));
  st().setSettings({ fiscalYearStart: m });
  const end = MONTHS[(m + 10) % 12];
  st().toast(m === 1 ? 'Fiscal year set to the calendar year (January to December).' : `Fiscal year set to ${MONTHS[m - 1]} to ${end}. FISCALYEAR() names a year by the year it ends in.`, 'success');
}

// ── Goal Seek and Solver ────────────────────────────────────────────────

export function goalSeekAndKeep(setCell: string, target: number, byChanging: string): { ok: boolean; message: string } {
  const s = st(), sh = active();
  const r = runGoalSeek(s.engine, s.wb, sh.id, setCell, target, byChanging);
  if (typeof r === 'string') return { ok: false, message: r };
  if (!r.ok) return { ok: false, message: r.message };
  s.setRangeRaw(r.changing.sid, r.changing.r, r.changing.c, [[r.value]], 'Goal seek');
  return { ok: true, message: r.message };
}

export function solve(spec: SolverSpec): SolverOutcome | string {
  const s = st(), sh = active();
  return runSolver(s.engine, s.wb, sh.id, spec);
}

/** Write a Solver answer into the variable cells (one undo step). */
export function keepSolution(values: SolverOutcome['values']) {
  st().commit('Solver', wb => {
    let next = wb;
    const bySheet = new Map<string, { r: number; c: number; v: Raw }[]>();
    for (const x of values) (bySheet.get(x.sid) ?? bySheet.set(x.sid, []).get(x.sid)!).push({ r: x.r, c: x.c, v: x.v });
    for (const [sid, ups] of bySheet) next = mapSheet(next, sid, sh => setCells(sh, ups));
    return next;
  });
}

// ── data tables ─────────────────────────────────────────────────────────

/**
 * Build a live data table. `where` "new" puts it on a new sheet (the model sheet is not changed);
 * "here" puts its top-left corner at the active cell, which must have room.
 */
export function createDataTable(spec: DataTableSpec, where: 'new' | 'here' = 'new'): string | null {
  const s = st(), home = active();
  const at = where === 'here' ? { r: s.selectedRange().r1, c: s.selectedRange().c1 } : { r: 2, c: 1 };
  const cells = buildDataTable(s.wb, home.id, at, spec);
  if (typeof cells === 'string') return cells;
  const h = Math.max(...cells.map(x => x.r)) - at.r, w = Math.max(...cells.map(x => x.c)) - at.c;
  const rowsN = (spec.colInput ? spec.colValues!.length : spec.outputs.length), colsN = (spec.rowInput ? spec.rowValues!.length : spec.outputs.length);
  const area: Range = { r1: at.r, c1: at.c, r2: at.r + Math.max(h, rowsN), c2: at.c + Math.max(w, colsN) };
  if (where === 'here') {
    for (let r = area.r1; r <= area.r2; r++) for (let c = area.c1; c <= area.c2; c++) if (getRaw(home, r, c) !== null) return `The table needs ${area.r2 - area.r1 + 1} rows by ${area.c2 - area.c1 + 1} columns of empty cells from ${colToLetters(at.c)}${at.r + 1}. Pick an empty spot or put it on a new sheet.`;
  }
  // inputs in blue, the corner and edge formulas in grey, results in the output cell's number format
  const outRef = resolveCells(s.wb, spec.outputs[0], home.id)?.[0];
  const outNf = outRef ? getStyle(s.wb.sheets.find(x => x.id === outRef.sid)!, outRef.r, outRef.c)?.nf : undefined;
  const inRef = (t?: string) => (t ? resolveCells(s.wb, t, home.id)?.[0] : undefined);
  const nfOf = (t?: string) => { const x = inRef(t); return x ? getStyle(s.wb.sheets.find(q => q.id === x.sid)!, x.r, x.c)?.nf : undefined; };
  const rowNf = nfOf(spec.rowInput), colNf = nfOf(spec.colInput);
  const decorate = (sh: Sheet): Sheet => {
    let x = setCells(sh, cells.map(c => ({ r: c.r, c: c.c, v: c.v })));
    const put = (rg: Range, patch: CellStyle) => { x = setStyles(x, rg, p => ({ ...p, ...patch })); };
    put({ r1: area.r1 + 1, c1: area.c1 + 1, r2: area.r2, c2: area.c2 }, { nf: outNf ?? NUM2 });
    if (spec.rowInput && spec.colInput) {
      put({ r1: area.r1, c1: area.c1, r2: area.r1, c2: area.c1 }, { fc: '#94a3b8', nf: outNf ?? NUM2 });
      put({ r1: area.r1, c1: area.c1 + 1, r2: area.r1, c2: area.c2 }, { b: true, fc: '#1d4ed8', bg: '#fef9c3', ...(rowNf ? { nf: rowNf } : {}) });
      put({ r1: area.r1 + 1, c1: area.c1, r2: area.r2, c2: area.c1 }, { b: true, fc: '#1d4ed8', bg: '#fef9c3', ...(colNf ? { nf: colNf } : {}) });
    } else if (spec.colInput) {
      put({ r1: area.r1, c1: area.c1 + 1, r2: area.r1, c2: area.c2 }, { fc: '#94a3b8', nf: outNf ?? NUM2 });
      put({ r1: area.r1 + 1, c1: area.c1, r2: area.r2, c2: area.c1 }, { b: true, fc: '#1d4ed8', bg: '#fef9c3', ...(colNf ? { nf: colNf } : {}) });
    } else {
      put({ r1: area.r1 + 1, c1: area.c1, r2: area.r2, c2: area.c1 }, { fc: '#94a3b8', nf: outNf ?? NUM2 });
      put({ r1: area.r1, c1: area.c1 + 1, r2: area.r1, c2: area.c2 }, { b: true, fc: '#1d4ed8', bg: '#fef9c3', ...(rowNf ? { nf: rowNf } : {}) });
    }
    return x;
  };
  if (where === 'here') { s.commit('Data table', wb => mapSheet(wb, home.id, decorate)); return null; }
  const name = uniqueName('Sensitivity', s.wb.sheets.map(x => x.name));
  const describe = [spec.rowInput && `${spec.rowInput} across`, spec.colInput && `${spec.colInput} down`].filter(Boolean).join(', ');
  s.commit('Data table', wb => {
    let sh = decorate({ ...createSheet(name), colWidths: { 0: 24, 1: 110 } });
    sh = setCells(sh, [{ r: 0, c: 1, v: `Data table for ${spec.outputs.join(', ')}${describe ? ` (${describe})` : ''}` }]);
    sh = setStyles(sh, { r1: 0, c1: 1, r2: 0, c2: 1 }, p => ({ ...p, b: true, fs: 14 }));
    return { ...wb, sheets: [...wb.sheets, sh] };
  });
  const added = st().wb.sheets[st().wb.sheets.length - 1];
  useStore.setState({ activeSheetId: added.id, view: 'sheet' });
  return null;
}

// ── scenarios ───────────────────────────────────────────────────────────

export const scenariosOf = (sid?: string) => (st().wb.scenarios ?? []).filter(x => !sid || x.sheetId === sid);

/** Save a scenario: the cells' values now, or the values given. */
export function saveScenario(name: string, cellsText: string, values?: Raw[], comment?: string, id?: string): string | null {
  const s = st(), sh = active();
  if (!name.trim()) return 'Give the scenario a name.';
  let cells = captureScenario(s.wb, sh.id, cellsText);
  if (typeof cells === 'string') return cells;
  if (values) {
    if (values.length !== cells.length) return `Give ${cells.length} value${cells.length === 1 ? '' : 's'}, one for each cell (${values.length} given).`;
    cells = cells.map((c, i) => ({ ...c, v: values[i] as Scenario['cells'][number]['v'] }));
  }
  const list = s.wb.scenarios ?? [];
  const same = list.find(x => x.id === id) ?? list.find(x => x.sheetId === sh.id && x.name.toLowerCase() === name.trim().toLowerCase());
  const sc: Scenario = { id: same?.id ?? newId('sc'), name: name.trim(), sheetId: sh.id, cells, comment };
  s.commit(same ? 'Edit scenario' : 'Add scenario', wb => ({ ...wb, scenarios: same ? (wb.scenarios ?? []).map(x => (x.id === same.id ? sc : x)) : [...(wb.scenarios ?? []), sc] }));
  return null;
}

export function deleteScenario(id: string) {
  st().commit('Delete scenario', wb => ({ ...wb, scenarios: (wb.scenarios ?? []).filter(x => x.id !== id) }));
}

/** Put a scenario's values into its cells (one undo step brings the old values back). */
export function showScenario(idOrName: string): boolean {
  const s = st();
  const sc = (s.wb.scenarios ?? []).find(x => x.id === idOrName) ?? (s.wb.scenarios ?? []).find(x => x.name.toLowerCase() === idOrName.trim().toLowerCase() && x.sheetId === s.activeSheetId) ?? (s.wb.scenarios ?? []).find(x => x.name.toLowerCase() === idOrName.trim().toLowerCase());
  if (!sc) { s.toast(`There is no scenario called "${idOrName}".`, 'error'); return false; }
  s.commit(`Show scenario ${sc.name}`, wb => mapSheet(wb, sc.sheetId, sh => setCells(sh, sc.cells.map(c => ({ r: c.r, c: c.c, v: c.v })))));
  if (s.activeSheetId !== sc.sheetId) useStore.setState({ activeSheetId: sc.sheetId });
  s.toast(`Showing the ${sc.name} scenario. Undo puts the previous values back.`, 'success');
  return true;
}

/** Scenario summary on a new sheet: result cells under the current values and under each scenario. */
export function scenarioSummarySheet(resultCells: string, ids?: string[]): string | null {
  const s = st(), sh = active();
  const scs = (s.wb.scenarios ?? []).filter(x => (ids ? ids.includes(x.id) : x.sheetId === sh.id));
  if (!scs.length) return 'Add a scenario first.';
  const results = resolveCells(s.wb, resultCells, sh.id);
  if (!results) return 'Pick the result cells to compare, e.g. B20 or B20:B22.';
  const sum = scenarioSummary(s.engine, s.wb, scs, results);
  const name = uniqueName('Scenario Summary', s.wb.sheets.map(x => x.name));
  const rows: Raw[][] = [['Scenario summary'], [], sum.headers.map(h => h || null)];
  for (const r of sum.rows) rows.push(r.map(v => (v instanceof Object ? (v as { code: string }).code : v) as Raw));
  rows.push([], [`Values worked out ${new Date().toLocaleDateString('en-GB').replace(/\//g, '-')}. The summary does not update by itself; build it again after changing the model.`]);
  s.commit('Scenario summary', wb => {
    const base = wb.sheets.find(x => x.id === sh.id)!;
    let x: Sheet = { ...createSheet(name), colWidths: { 0: 240, 1: 130 } };
    x = setCells(x, rows.flatMap((row, r) => row.map((v, c) => ({ r, c, v }))));
    x = setStyles(x, { r1: 0, c1: 0, r2: 0, c2: 0 }, () => ({ b: true, fs: 16 }));
    x = setStyles(x, { r1: 2, c1: 0, r2: 2, c2: sum.headers.length - 1 }, () => ({ b: true, bg: '#1e3a8a', fc: '#ffffff', ha: 'right' }));
    rows.forEach((row, r) => { if (typeof row[0] === 'string' && /:$/.test(row[0])) x = setStyles(x, { r1: r, c1: 0, r2: r, c2: sum.headers.length - 1 }, () => ({ b: true, bg: '#e2e8f0' })); });
    // number formats from the source cells
    const changing = rows.slice(3);
    changing.forEach((row, i) => {
      const m = /\(([A-Z]+)(\d+)\)$/.exec(String(row[0] ?? ''));
      if (!m) return;
      const c = m[1].split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1, r = +m[2] - 1;
      const nf = getStyle(base, r, c)?.nf;
      if (nf) x = setStyles(x, { r1: 3 + i, c1: 1, r2: 3 + i, c2: sum.headers.length - 1 }, p => ({ ...p, nf }));
    });
    x = setStyles(x, { r1: rows.length - 1, c1: 0, r2: rows.length - 1, c2: 0 }, () => ({ i: true, fc: '#64748b' }));
    for (let c = 2; c < sum.headers.length; c++) x = { ...x, colWidths: { ...x.colWidths, [c]: 130 } };
    return { ...wb, sheets: [...wb.sheets, x] };
  });
  const added = st().wb.sheets[st().wb.sheets.length - 1];
  useStore.setState({ activeSheetId: added.id, view: 'sheet' });
  return null;
}

/** Cells that look like inputs (values a formula reads) near the selection, as a starting suggestion. */
export function suggestInputs(): string {
  const s = st(), sh = active(), a = s.selectedRange();
  if (a.r1 !== a.r2 || a.c1 !== a.c2) return `${colToLetters(a.c1)}${a.r1 + 1}:${colToLetters(a.c2)}${a.r2 + 1}`;
  return isFormula(getRaw(sh, a.r1, a.c1)) ? '' : `${colToLetters(a.c1)}${a.r1 + 1}`;
}

export { cellLabel };
