// What an export can't carry. Before a workbook is written as .xlsx, a Power BI file, .ods or CSV,
// MeeBI lists what the other program won't get, so nobody finds out later by opening the file:
// formulas that use functions Excel lacks, dashboards, measures and relationships an Excel file
// has no place for, macros written in JavaScript or Python, and so on. The list is shown with the
// export (and the export still goes ahead): it is information, not a question.

import type { Workbook } from '../engine/types';
import { eachIndex } from '../engine/workbook';
import { isFormula, tokenize } from '../engine/formula/parser';
import { colToLetters } from '../engine/address';
import { NOT_IN_EXCEL } from './xlsxFormulas';

export type ExportTarget = 'xlsx' | 'ods' | 'csv' | 'pbit';
export interface ExportNote {
  /** 'changed': it arrives in another form (a value instead of a live formula); 'lost': it isn't in the file */
  level: 'changed' | 'lost';
  label: string;
  count: number;
  detail: string;
  where?: string[];
}

const plural = (n: number, one: string, many = `${one}s`) => `${n.toLocaleString('en-US')} ${n === 1 ? one : many}`;

/** Formula cells that call a function the target program doesn't have, by function. */
function nonExcelFormulas(wb: Workbook, custom: Set<string>): Map<string, string[]> {
  const out = new Map<string, string[]>();
  for (const s of wb.sheets) {
    eachIndex(s.rows, (row, r) => {
      eachIndex(row, (v, c) => {
        if (!isFormula(v)) return;
        let toks;
        try { toks = tokenize((v as string).slice(1)); } catch { return; }
        for (const t of toks) {
          if (t.t !== 'func') continue;
          const fn = t.v.toUpperCase();
          if (!NOT_IN_EXCEL.has(fn) && !custom.has(fn)) continue;
          const list = out.get(fn) ?? [];
          if (list.length < 2000) list.push(`${s.name}!${colToLetters(c)}${r + 1}`);
          out.set(fn, list);
        }
      });
    });
  }
  return out;
}

/** What `target` won't hold of this workbook. Empty when everything goes across. */
export function exportNotes(wb: Workbook, target: ExportTarget): ExportNote[] {
  const notes: ExportNote[] = [];
  const pages = wb.reports.reduce((n, r) => n + r.pages.length, 0);
  const custom = new Set((wb.customFormulas ?? []).map(f => f.name.toUpperCase()));
  if (target === 'xlsx' || target === 'ods') {
    const fns = nonExcelFormulas(wb, custom);
    for (const [fn, where] of fns) {
      notes.push({
        level: 'changed', label: `Function ${fn}`, count: where.length, where: where.slice(0, 5),
        detail: custom.has(fn)
          ? `${fn} is a formula you made in MeeBI. ${target === 'xlsx' ? 'Excel' : 'LibreOffice'} doesn't have it, so it can't work ${where.length === 1 ? 'this cell' : 'these cells'} out.`
          : target === 'xlsx'
            ? `Excel has no ${fn}: ${where.length === 1 ? 'the cell keeps' : 'these cells keep'} the value MeeBI worked out, and the live formula comes back when the file is opened in MeeBI again. Excel won't recalculate ${where.length === 1 ? 'it' : 'them'}.`
            : `LibreOffice has no ${fn}, so it can't work ${where.length === 1 ? 'this cell' : 'these cells'} out.`,
      });
    }
    if (pages) notes.push({ level: 'lost', label: 'Dashboards', count: pages, detail: `${plural(pages, 'report page')} (cards, charts and slicers on the report canvas) ${pages === 1 ? "isn't" : "aren't"} part of a spreadsheet file. Charts placed on sheets are exported. Export to Power BI, or save as .meebi, to keep the dashboards.` });
    if (wb.measures.length) notes.push({ level: 'lost', label: 'Measures', count: wb.measures.length, detail: `${plural(wb.measures.length, 'measure')} (DAX) ${wb.measures.length === 1 ? 'needs' : 'need'} a data model, which a spreadsheet file doesn't carry. Export to Power BI, or save as .meebi, to keep ${wb.measures.length === 1 ? 'it' : 'them'}.` });
    if (wb.relationships.length) notes.push({ level: 'lost', label: 'Relationships', count: wb.relationships.length, detail: 'Links between tables are part of the data model; the tables themselves are exported.' });
    const scripts = (wb.macros ?? []).length;
    if (scripts && !(target === 'xlsx' && wb.vbaProject)) notes.push({ level: 'lost', label: 'Macros', count: scripts, detail: `${plural(scripts, 'macro')} written in JavaScript or Python can't run in ${target === 'xlsx' ? 'Excel' : 'LibreOffice'}. Save as .meebi to keep ${scripts === 1 ? 'it' : 'them'}.` });
    if ((wb.queries ?? []).length) notes.push({ level: 'changed', label: 'Get data queries', count: wb.queries!.length, detail: 'The loaded rows are exported; the query steps (where the data comes from and how it was shaped) are not, so the file won\'t refresh.' });
    if ((wb.automations ?? []).length) notes.push({ level: 'lost', label: 'Automations', count: wb.automations!.length, detail: 'Scheduled and triggered automations are MeeBI features.' });
  }
  if (target === 'csv') {
    const sheets = wb.sheets.length;
    if (sheets > 1) notes.push({ level: 'lost', label: 'Other sheets', count: sheets - 1, detail: 'A CSV file holds one sheet: only the open sheet is exported.' });
    notes.push({ level: 'changed', label: 'Formulas and formatting', count: 0, detail: 'A CSV file holds values only: formulas become their results, and formats, charts and dashboards are left out.' });
  }
  if (target === 'pbit') {
    const fns = nonExcelFormulas(wb, custom);
    const cells = [...fns.values()].reduce((n, w) => n + w.length, 0);
    if (wb.sheets.some(s => s.rows.length) && wb.tables.length === 0) notes.push({ level: 'lost', label: 'Sheets without tables', count: wb.sheets.length, detail: 'Power BI reads tables: make the ranges tables first (Insert > Table).' });
    if (cells) notes.push({ level: 'changed', label: 'Sheet formulas', count: cells, detail: 'Power BI loads the values the formulas worked out; spreadsheet formulas don\'t exist in Power BI.' });
    if ((wb.macros ?? []).length) notes.push({ level: 'lost', label: 'Macros', count: wb.macros!.length, detail: 'Power BI files have no macros.' });
  }
  return notes;
}

/** One sentence for a toast, with the most important items first. */
export function exportNotesSummary(notes: ExportNote[], target: ExportTarget): string {
  if (!notes.length) return '';
  const app = target === 'xlsx' ? 'Excel' : target === 'ods' ? 'LibreOffice' : target === 'pbit' ? 'Power BI' : 'the CSV file';
  const lost = notes.filter(n => n.level === 'lost'), changed = notes.filter(n => n.level === 'changed');
  const part = (xs: ExportNote[]) => xs.slice(0, 4).map(n => (n.count ? `${n.label.toLowerCase()} (${n.count.toLocaleString('en-US')})` : n.label.toLowerCase())).join(', ') + (xs.length > 4 ? ` and ${xs.length - 4} more` : '');
  return [
    lost.length ? `Not in the ${app} file: ${part(lost)}.` : '',
    changed.length ? `Arrives as values only: ${part(changed)}.` : '',
    'Save as .meebi to keep everything.',
  ].filter(Boolean).join(' ');
}
