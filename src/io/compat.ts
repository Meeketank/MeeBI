// What an imported file kept. Every import builds a compatibility report: for
// each area of a workbook (formulas, formatting, PivotTables, charts,
// relationships and the rest) a line for what came in as it was, what came
// in changed, what MeeBI can't do, and what was left out. The counts come
// from comparing the parts of the file with what the import made of them, and
// formulas are checked by working each one out and comparing the result with
// the value Excel saved for it.

import type { Raw, Value, Workbook } from '../engine/types';
import { isError } from '../engine/types';
import type { CalcEngine } from '../engine/calc';
import { colToLetters, newId } from '../engine/address';

export type CompatStatus = 'preserved' | 'changed' | 'unsupported' | 'skipped';
export type CompatArea =
  | 'formulas' | 'formatting' | 'pivots' | 'charts' | 'relationships' | 'tables' | 'names'
  | 'validation' | 'notes' | 'objects' | 'macros' | 'sources' | 'layout' | 'protection' | 'data';

export interface CompatItem {
  area: CompatArea;
  status: CompatStatus;
  /** what this line is about, in a few words ("Formula cells", "3D charts") */
  label: string;
  count?: number;
  /** a sentence on what happened and why */
  detail?: string;
  /** where it is: sheet names, cells or object names (a few) */
  where?: string[];
}

/** Formulas worked out by MeeBI and compared with the value Excel last saved for them. */
export interface FormulaCheck {
  /** formulas with a saved value that were checked */
  checked: number;
  matched: number;
  /** formulas in the file with a saved value that were not checked (over the limit) */
  unchecked: number;
  /** the first few that gave something else */
  differ: { where: string; excel: string; meebi: string }[];
  differCount: number;
}

export interface CompatReport {
  id: string;
  file: string;
  /** the kind of file: xlsx, xlsm, xls, ods, csv */
  format: string;
  /** when it was imported (ISO time) */
  at: string;
  sheets: number;
  items: CompatItem[];
  formulaCheck?: FormulaCheck;
}

export const AREA_LABEL: Record<CompatArea, string> = {
  data: 'Cells and values', formulas: 'Formulas', formatting: 'Formatting', pivots: 'PivotTables', charts: 'Charts',
  relationships: 'Relationships and data model', tables: 'Tables', names: 'Named ranges', validation: 'Data validation',
  notes: 'Notes, comments and links', objects: 'Pictures, shapes and controls', macros: 'Macros', sources: 'Queries, connections and links to other files',
  layout: 'Sheets and layout', protection: 'Protection',
};
/** The order areas are shown in (the five with their own checks first). */
export const AREA_ORDER: CompatArea[] = ['formulas', 'formatting', 'pivots', 'charts', 'relationships', 'data', 'tables', 'names', 'validation', 'notes', 'objects', 'macros', 'sources', 'layout', 'protection'];
export const STATUS_LABEL: Record<CompatStatus, string> = { preserved: 'Kept', changed: 'Changed', unsupported: 'Not supported', skipped: 'Left out' };
const STATUS_ORDER: CompatStatus[] = ['preserved', 'changed', 'unsupported', 'skipped'];

/** Collects report lines; lines with a zero count are dropped, the same line twice is merged. */
export class ReportBuilder {
  items: CompatItem[] = [];
  add(area: CompatArea, status: CompatStatus, label: string, opts: { count?: number; detail?: string; where?: string[] } = {}): this {
    if (opts.count !== undefined && opts.count <= 0) return this;
    const same = this.items.find(i => i.area === area && i.status === status && i.label === label && i.detail === opts.detail);
    if (same) {
      if (opts.count !== undefined) same.count = (same.count ?? 0) + opts.count;
      if (opts.where?.length) same.where = [...new Set([...(same.where ?? []), ...opts.where])];
      return this;
    }
    const item: CompatItem = { area, status, label };
    if (opts.count !== undefined) item.count = opts.count;
    if (opts.detail) item.detail = opts.detail;
    if (opts.where?.length) item.where = [...new Set(opts.where)];
    this.items.push(item);
    return this;
  }
  build(file: string, format: string, sheets: number): CompatReport {
    return { id: newId('imp'), file, format, at: new Date().toISOString(), sheets, items: this.items };
  }
}

export interface AreaSummary { area: CompatArea; label: string; counts: Record<CompatStatus, number>; verdict: 'kept' | 'changed' | 'partial'; items: CompatItem[] }

/** One summary per area that has lines, in display order. Counts are lines (or their counts when they have one). */
export function summarize(report: CompatReport): AreaSummary[] {
  const out: AreaSummary[] = [];
  for (const area of AREA_ORDER) {
    const items = report.items.filter(i => i.area === area).sort((a, b) => STATUS_ORDER.indexOf(a.status) - STATUS_ORDER.indexOf(b.status));
    if (!items.length) continue;
    const counts: Record<CompatStatus, number> = { preserved: 0, changed: 0, unsupported: 0, skipped: 0 };
    for (const i of items) counts[i.status] += i.count ?? 1;
    const verdict = counts.unsupported || counts.skipped ? 'partial' : counts.changed ? 'changed' : 'kept';
    out.push({ area, label: AREA_LABEL[area], counts, verdict, items });
  }
  return out;
}

/** Lines that need a look (changed, not supported or left out). */
export function attention(report: CompatReport): CompatItem[] {
  return report.items.filter(i => i.status !== 'preserved');
}

/** One sentence for the message shown after opening the file. */
export function headline(report: CompatReport): string {
  const s = summarize(report);
  const n = (st: CompatStatus) => report.items.filter(i => i.status === st).length;
  const changed = n('changed'), lost = n('unsupported') + n('skipped');
  const fc = report.formulaCheck;
  const formulas = fc && fc.checked ? ` ${fc.matched === fc.checked ? 'All' : `${fc.matched.toLocaleString()} of`} ${fc.checked.toLocaleString()} formula${fc.checked === 1 ? '' : 's'} give${fc.checked === 1 && fc.matched === fc.checked ? 's' : ''} Excel's result.` : '';
  if (!changed && !lost) return `Everything in ${report.file} came in as it was (${s.map(a => a.label.toLowerCase()).slice(0, 3).join(', ')}${s.length > 3 ? ' and more' : ''}).${formulas}`;
  const parts = [changed ? `${changed} thing${changed === 1 ? '' : 's'} changed` : '', lost ? `${lost} not kept` : ''].filter(Boolean).join(', ');
  return `${report.file} is open: ${parts}.${formulas}`;
}

const show = (v: Value | Raw | undefined): string => {
  if (v === null || v === undefined || v === '') return '(blank)';
  if (isError(v as Value)) return (v as { code?: string }).code ?? String(v);
  if (typeof v === 'number') return Number.isInteger(v) ? String(v) : String(+v.toPrecision(10));
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
};

/** Same result: numbers to 9 significant digits (Excel saves 15-17), text ignoring case, an error by its code. */
export function sameResult(excel: Raw, meebi: Value): boolean {
  const ev = excel === undefined ? null : excel;
  if (typeof ev === 'string' && ev.startsWith('=#')) return isError(meebi) && (meebi as { code?: string }).code === ev.slice(1);
  if (isError(meebi)) return false;
  if ((ev === null || ev === '') && (meebi === null || meebi === '' || meebi === 0)) return true;
  if (typeof ev === 'number') {
    const m = typeof meebi === 'boolean' ? +meebi : meebi;
    if (typeof m !== 'number') return false;
    if (ev === m) return true;
    const scale = Math.max(Math.abs(ev), Math.abs(m));
    return Math.abs(ev - m) <= scale * 1e-9 || Math.abs(ev - m) < 1e-9;
  }
  if (typeof ev === 'boolean') return meebi === ev;
  if (typeof ev === 'string') return typeof meebi === 'string' ? ev.toLowerCase() === meebi.toLowerCase() : String(meebi) === ev;
  return false;
}

/** A formula cell and the value Excel saved for it (a `=#N/A` style string for an error). */
export interface SavedResult { sheet: string; r: number; c: number; excel: Raw }

/** The most formulas worth checking on open (more than this takes a noticeable moment). */
export const FORMULA_CHECK_LIMIT = 50_000;

/**
 * Work out each saved formula and compare it with Excel's value. Volatile results (NOW, TODAY,
 * RAND...) and cells whose formula changed since are not compared.
 */
export function checkFormulas(wb: Workbook, engine: CalcEngine, saved: SavedResult[], totalWithValues = saved.length): FormulaCheck {
  const byName = new Map(wb.sheets.map(s => [s.name, s]));
  let checked = 0, matched = 0, differCount = 0;
  const differ: FormulaCheck['differ'] = [];
  for (const x of saved.slice(0, FORMULA_CHECK_LIMIT)) {
    const sheet = byName.get(x.sheet);
    const raw = sheet?.rows[x.r]?.[x.c];
    if (!sheet || typeof raw !== 'string' || !raw.startsWith('=')) continue;
    if (VOLATILE.test(raw)) continue;
    checked++;
    let v: Value;
    try { v = engine.getValue(sheet.id, x.r, x.c); } catch { v = null; }
    if (sameResult(x.excel, v)) { matched++; continue; }
    differCount++;
    if (differ.length < 25) differ.push({ where: `${sheet.name}!${colToLetters(x.c)}${x.r + 1}`, excel: show(x.excel), meebi: show(v) });
  }
  return { checked, matched, unchecked: Math.max(0, totalWithValues - Math.min(saved.length, FORMULA_CHECK_LIMIT)), differ, differCount };
}
const VOLATILE = /\b(NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|INFO|CELL|OFFSET|INDIRECT)\s*\(/i;

/** Add the formula check to the report as lines of its own. */
export function withFormulaCheck(report: CompatReport, fc: FormulaCheck): CompatReport {
  const items = report.items.filter(i => !(i.area === 'formulas' && /^(Results match Excel|Results differ from Excel|Results not checked)$/.test(i.label)));
  if (fc.matched) items.push({ area: 'formulas', status: 'preserved', label: 'Results match Excel', count: fc.matched, detail: `MeeBI worked out ${fc.checked.toLocaleString()} formula${fc.checked === 1 ? '' : 's'} and ${fc.matched === fc.checked ? 'every one' : `${fc.matched.toLocaleString()}`} gave the value Excel saved in the file.` });
  if (fc.differCount) items.push({ area: 'formulas', status: 'changed', label: 'Results differ from Excel', count: fc.differCount, detail: 'These formulas give a different value here than Excel saved. Check them before relying on the figures.', where: fc.differ.map(d => `${d.where}: Excel ${d.excel}, MeeBI ${d.meebi}`) });
  if (fc.unchecked) items.push({ area: 'formulas', status: 'skipped', label: 'Results not checked', count: fc.unchecked, detail: `Only the first ${FORMULA_CHECK_LIMIT.toLocaleString()} formulas are compared with Excel when the file opens.` });
  return { ...report, items, formulaCheck: fc };
}

/** The report as Markdown, to copy or save next to the file. */
export function reportToMarkdown(report: CompatReport): string {
  const lines = [`# Import report: ${report.file}`, '', `${report.format.toUpperCase()} file, ${report.sheets} sheet${report.sheets === 1 ? '' : 's'}, opened ${new Date(report.at).toLocaleString()}.`, ''];
  for (const a of summarize(report)) {
    const c = a.counts;
    lines.push(`## ${a.label}`, '', `Kept ${c.preserved} · Changed ${c.changed} · Not supported ${c.unsupported} · Left out ${c.skipped}`, '');
    for (const i of a.items) {
      lines.push(`- **${STATUS_LABEL[i.status]}**: ${i.label}${i.count !== undefined ? ` (${i.count.toLocaleString()})` : ''}${i.detail ? `. ${i.detail}` : ''}`);
      for (const w of (i.where ?? []).slice(0, 25)) lines.push(`  - ${w}`);
    }
    lines.push('');
  }
  return lines.join('\n');
}

/** Keep the newest reports on the workbook (a few, so the file stays small). */
export function addReport(wb: Workbook, report: CompatReport): Workbook {
  return { ...wb, importReports: [...(wb.importReports ?? []), report].slice(-8) };
}

/** "Sheet1!B4" for a cell of a sheet. */
export const cellName = (sheet: string, r: number, c: number) => `${sheet}!${colToLetters(c)}${r + 1}`;
