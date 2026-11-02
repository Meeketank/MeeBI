// Workbook documentation: every formula, measure, calculated column, query
// step, relationship, column type, report visual and automation in the
// workbook, each with a plain English reading. Built once as sections of rows,
// then written out as an Excel workbook (one filterable tab per section), a
// PDF or Markdown by io/workbookDocExport.

import type { Workbook, Visual, FieldRef, Value, Sheet } from './types';
import { isError } from './types';
import type { Model } from './model';
import type { CalcEngine } from './calc';
import { isFormula, shiftFormula } from './formula/parser';
import { formulaEnglish, daxEnglish, list } from './explainEnglish';
import { toDax, type DaxWriteContext } from './daxWrite';
import { queryToM, mName } from './powerQueryM';
import { describeSource } from './queries';
import { formatValue, describeFormat } from './format';
import { getStyle } from './workbook';
import { colToLetters } from './address';

export type DocCell = string | number;
export interface DocSection {
  id: string;
  title: string;
  /** one or two sentences saying what the section lists */
  intro: string;
  columns: string[];
  rows: DocCell[][];
}
export interface WorkbookDoc { title: string; generated: string; summary: string[]; sections: DocSection[] }

export interface DocOptions {
  /** the name of a visual type as people see it ("Column chart") */
  visualLabel?: (type: Visual['type']) => string;
  now?: Date;
}

const two = (n: number) => String(n).padStart(2, '0');
const stamp = (d: Date) => `${two(d.getDate())}-${two(d.getMonth() + 1)}-${d.getFullYear()} ${two(d.getHours())}:${two(d.getMinutes())}`;
const plural = (n: number, one: string, many = `${one}s`) => `${n.toLocaleString('en-US')} ${n === 1 ? one : many}`;
const camelWords = (s: string) => s.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().replace(/^./, c => c.toUpperCase());

/** A cell value as shown, with its number format. */
function shown(v: Value, nf?: string): string {
  if (v === null || v === undefined) return '';
  if (isError(v)) return v.code;
  return formatValue(v, nf).text;
}

/** Table[Column] and [Measure] names a formula reads. */
export function formulaDependencies(formula: string, home?: string): string[] {
  const out: string[] = [];
  const text = formula.replace(/"(?:[^"]|"")*"/g, '""');
  for (const m of text.matchAll(/('(?:[^']|'')+'|[A-Za-z_][\w.]*)?\[([^\]]+)\]/g)) {
    const t = m[1] ? m[1].replace(/^'|'$/g, '').replace(/''/g, "'") : '';
    const name = m[2].replace(/^@/, '');
    const table = t || (home && m[2].startsWith('@') ? home : '');
    out.push(table ? `${table}[${name}]` : `[${name}]`);
  }
  return [...new Set(out)];
}

/** A short reading of what a macro does: its English source, its description, or the actions its code calls. */
export function macroEnglish(code: string, lang: 'js' | 'python' = 'js'): string {
  const SAY: Record<string, (arg: string) => string> = {
    setValue: a => `put a value in ${a || 'a cell'}`, setValues: a => `fill ${a || 'a range'} with values`, format: a => `format ${a || 'cells'}`,
    clear: a => `clear ${a || 'cells'}`, sort: a => `sort ${a || 'a range'}`, sortBy: a => `sort by ${a || 'a column'}`, sortByMany: () => 'sort by several columns',
    insertRows: () => 'insert rows', deleteRows: () => 'delete rows', insertColumns: () => 'insert columns', deleteColumns: () => 'delete columns',
    deleteColumn: a => `delete the column ${a}`.trim(), filter: a => `filter on ${a || 'a column'}`, clearFilter: () => 'clear the filter',
    rename: a => `rename the sheet to ${a}`.trim(), freeze: () => 'freeze panes', autoFilter: () => 'turn on filter buttons', formatColumn: a => `format the column ${a}`.trim(),
    boldHeader: () => 'make the header bold', boldColumn: a => `make the column ${a} bold`.trim(), renameColumn: a => `rename the column ${a}`.trim(),
    fillBlanks: () => 'fill empty cells', deleteRow: () => 'delete a row', addSheet: a => `add the sheet ${a}`.trim(), deleteSheet: a => `delete the sheet ${a}`.trim(),
    sheet: a => `use the sheet ${a}`.trim(), hideSheet: a => `hide the sheet ${a}`.trim(), unhideSheet: a => `show the sheet ${a}`.trim(), sheetOrNew: a => `use the sheet ${a}`.trim(),
    recalculate: () => 'recalculate the workbook', alert: () => 'show a message', prompt: () => 'ask for a value', confirm: () => 'ask for a yes or no',
    deleteCharts: () => 'delete the charts', select: a => `select ${a}`.trim(), useTable: a => `work on the table ${a}`.trim(),
  };
  const steps: string[] = [];
  for (const m of code.matchAll(/\.([A-Za-z]+)\(\s*(?:(['"`])([^'"`]*)\2)?/g)) {
    const say = SAY[m[1]];
    if (!say) continue;
    const step = say(m[3] ?? '');
    if (steps[steps.length - 1] !== step) steps.push(step);
  }
  const comments = [...code.matchAll(lang === 'python' ? /^\s*#\s*(.+)$/gm : /^\s*\/\/\s*(.+)$/gm)].map(m => m[1].trim()).filter(Boolean);
  if (steps.length) {
    const head = steps.slice(0, 8);
    return `${head[0][0].toUpperCase()}${list(head).slice(1)}${steps.length > 8 ? `, and ${steps.length - 8} more steps` : ''}.`;
  }
  if (comments.length) return comments.slice(0, 4).join('. ').replace(/\.?$/, '.');
  const lines = code.split('\n').filter(l => l.trim()).length;
  return `Runs ${plural(lines, 'line')} of ${lang === 'python' ? 'Python' : 'JavaScript'}.`;
}

/** Everything in the workbook, documented. */
export function buildWorkbookDoc(wb: Workbook, model: Model, engine: CalcEngine, opts: DocOptions = {}): WorkbookDoc {
  const visualLabel = opts.visualLabel ?? camelWords;
  const sections: DocSection[] = [];
  const measureByName = new Map(wb.measures.map(m => [m.name.toLowerCase(), m.name]));
  const isMeasure = (n: string) => measureByName.has(n.trim().toLowerCase());
  const daxCtx = (home?: string): DaxWriteContext => ({
    table: n => wb.tables.find(t => t.name.toLowerCase() === n.trim().toLowerCase())?.name ?? (wb.calcGroups ?? []).find(g => g.name.toLowerCase() === n.trim().toLowerCase())?.name ?? null,
    measure: n => measureByName.get(n.trim().toLowerCase()),
    column: (_t, c) => c,
    columns: t => { const tt = wb.tables.find(x => x.name === t); return tt ? model.dataset(tt.id)?.headers ?? [] : []; },
    home,
  });
  const dax = (formula: string, home?: string) => { const r = toDax(formula, daxCtx(home)); return { text: r.dax, note: r.problems.join('; ') }; };

  // ── sheet formulas, a filled-down run written once ──
  const formulas: DocCell[][] = [];
  for (const sheet of wb.sheets) {
    const runs: { c: number; r0: number; r1: number; first: string }[] = [];
    const open = new Map<number, { c: number; r0: number; r1: number; first: string }>();
    sheet.rows.forEach((row, r) => {
      row?.forEach((raw, c) => {
        if (!isFormula(raw)) return;
        const f = raw as string;
        const run = open.get(c);
        if (run && run.r1 === r - 1 && shiftFormula(run.first, r - run.r0, 0) === f) { run.r1 = r; return; }
        const next = { c, r0: r, r1: r, first: f };
        runs.push(next);
        open.set(c, next);
      });
    });
    runs.sort((a, b) => a.r0 - b.r0 || a.c - b.c);
    for (const run of runs) {
      const a1 = `${colToLetters(run.c)}${run.r0 + 1}`;
      const cells = run.r1 > run.r0 ? `${a1}:${colToLetters(run.c)}${run.r1 + 1}` : a1;
      const value = shown(engine.getValue(sheet.id, run.r0, run.c), getStyle(sheet, run.r0, run.c)?.nf);
      formulas.push([sheet.name, cells, run.first, value, formulaEnglish(run.first) ?? '', run.r1 - run.r0 + 1]);
    }
  }
  sections.push({
    id: 'formulas', title: 'Sheet formulas',
    intro: 'Every formula on every sheet. A formula filled down a column is listed once with the cells it covers; the value is the one in its first cell.',
    columns: ['Sheet', 'Cells', 'Formula', 'Value', 'In plain English', 'Number of cells'], rows: formulas,
  });

  // ── measures ──
  sections.push({
    id: 'measures', title: 'Measures',
    intro: 'Reusable calculations of the data model, as written in MeeBI and as DAX for Power BI.',
    columns: ['Measure', 'Table', 'Formula', 'DAX', 'In plain English', 'Format', 'Folder', 'Uses', 'Value (no filters)', 'Description', 'Needs a look in Power BI'],
    rows: wb.measures.map(m => {
      const d = dax(m.formula);
      const v = model.evalMeasure(m, []);
      return [
        m.name, wb.tables.find(t => t.id === m.tableId)?.name ?? '', m.formula, d.text, daxEnglish(m.formula, { isMeasure }) ?? '',
        m.format ? `${m.format} (${describeFormat(m.format)})` : '', (m.folder ?? '').split(/[\\/]/).map(x => x.trim()).filter(Boolean).join(' / '),
        formulaDependencies(m.formula).join(', '), shown(v, m.format), m.description ?? '', d.note,
      ];
    }),
  });

  // ── calculated columns and calculation items ──
  const calcRows: DocCell[][] = [];
  for (const t of wb.tables) {
    const sheet = wb.sheets.find(s => s.id === t.sheetId);
    const ds = model.dataset(t.id);
    if (!sheet || !ds) continue;
    ds.headers.forEach((h, i) => {
      const f = columnFormula(sheet, t.c1 + i, t.headerRow + 1, t.endRow);
      if (!f) return;
      const d = dax(f, t.name);
      const nf = getStyle(sheet, t.headerRow + 1, t.c1 + i)?.nf ?? ds.formats[i];
      calcRows.push(['Calculated column', t.name, h, f, d.text, formulaEnglish(f) ?? '', typeName(ds.types[i]), nf ? describeFormat(nf) : '', formulaDependencies(f, t.name).join(', ')]);
    });
  }
  for (const g of wb.calcGroups ?? []) for (const it of g.items) {
    calcRows.push(['Calculation item', g.name, it.name, it.formula, dax(it.formula).text, daxEnglish(it.formula, { isMeasure }) ?? '', '', it.format ? describeFormat(it.format) : '', formulaDependencies(it.formula).join(', ')]);
  }
  sections.push({
    id: 'calculated', title: 'Calculated columns and items',
    intro: 'Table columns worked out by the same formula on every row, and the items of each calculation group.',
    columns: ['Kind', 'Table or group', 'Name', 'Formula', 'DAX', 'In plain English', 'Data type', 'Format', 'Uses'], rows: calcRows,
  });

  // ── queries ──
  const queryRows: DocCell[][] = [];
  for (const q of wb.queries ?? []) {
    const mq = queryToM(q, { tableRef: n => (wb.tables.some(t => t.name.toLowerCase() === n.toLowerCase()) ? mName(n) : null) });
    const into = q.tableId ? wb.tables.find(t => t.id === q.tableId)?.name ?? '' : '';
    mq.steps.forEach((s, i) => queryRows.push([q.name, i + 1, s.name, s.english ?? (i === 0 ? describeSource(q.source) : ''), s.m, i === 0 ? into : '']));
  }
  sections.push({
    id: 'queries', title: 'Query steps',
    intro: 'Each saved query, step by step, with the Power Query M that does the same step in Power BI or Excel.',
    columns: ['Query', 'Step number', 'Step', 'In plain English', 'Power Query M', 'Loads into table'], rows: queryRows,
  });

  // ── relationships ──
  const tname = (id: string) => wb.tables.find(t => t.id === id)?.name ?? '(deleted table)';
  sections.push({
    id: 'relationships', title: 'Relationships',
    intro: 'How the tables of the data model connect.',
    columns: ['From table', 'From column', 'To table', 'To column', 'Cardinality', 'Filter direction', 'Active', 'In plain English'],
    rows: wb.relationships.map(r => {
      const card = r.cardinality ?? 'manyToOne';
      const say = card === 'oneToOne' ? `Each row of ${tname(r.fromTable)} matches one row of ${tname(r.toTable)}`
        : card === 'manyToMany' ? `Rows of ${tname(r.fromTable)} and ${tname(r.toTable)} match on`
        : `Many rows of ${tname(r.fromTable)} point to one row of ${tname(r.toTable)}`;
      const cols = r.fromColumn.toLowerCase() === r.toColumn.toLowerCase() ? r.fromColumn : `${r.fromColumn} and ${r.toColumn}`;
      const how = card === 'manyToMany' ? ` ${cols}` : ` through ${cols}`;
      return [
        tname(r.fromTable), r.fromColumn, tname(r.toTable), r.toColumn,
        card === 'oneToOne' ? 'One to one' : card === 'manyToMany' ? 'Many to many' : 'Many to one',
        r.crossFilter === 'both' ? 'Both ways' : 'One way', r.active ? 'Yes' : 'No',
        `${say}${how}.${r.active ? '' : ' It is used only when a measure asks for it with USERELATIONSHIP.'}${r.crossFilter === 'both' ? ' Filters flow both ways.' : ''}`,
      ];
    }),
  });

  // ── column types ──
  const typeRows: DocCell[][] = [];
  for (const t of wb.tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    ds.headers.forEach((h, i) => {
      const vals = ds.cols[i];
      const blanks = vals.filter(v => v === null || v === '').length;
      const distinct = new Set(vals.filter(v => v !== null && v !== '').map(v => (isError(v) ? v.code : String(v)))).size;
      const example = vals.find(v => v !== null && v !== '' && !isError(v));
      typeRows.push([t.name, h, typeName(ds.types[i]), ds.formats[i] ? describeFormat(ds.formats[i]) : '', ds.rowCount, blanks, distinct, example === undefined ? '' : shown(example as Value, ds.types[i] === 'date' ? 'dd-mm-yyyy' : ds.formats[i]), t.dateTable?.column.toLowerCase() === h.toLowerCase() ? 'Date table key' : '']);
    });
  }
  sections.push({
    id: 'types', title: 'Data types',
    intro: 'Every column of every table with its type, number format and how full it is.',
    columns: ['Table', 'Column', 'Data type', 'Number format', 'Rows', 'Blank cells', 'Distinct values', 'Example', 'Note'], rows: typeRows,
  });

  // ── report pages and visuals ──
  const visualRows: DocCell[][] = [];
  for (const rep of wb.reports) for (const page of rep.pages) {
    const pageNote = [page.tooltip ? 'tooltip page' : '', page.hidden ? 'hidden' : '', page.drillThrough?.length ? `drill through on ${page.drillThrough.map(f => model.fieldLabel(f)).join(', ')}` : ''].filter(Boolean).join(', ');
    if (!page.visuals.length) visualRows.push([rep.name, page.name, '', '', 'An empty page.', describeFilters(model, page.filters ?? []), pageNote]);
    for (const v of page.visuals) visualRows.push([rep.name, page.name, v.title ?? '', visualLabel(v.type), visualEnglish(model, v, visualLabel), describeFilters(model, [...(page.filters ?? []), ...(v.filters ?? [])]), pageNote]);
  }
  sections.push({
    id: 'visuals', title: 'Report pages and visuals',
    intro: 'Every dashboard page and what each visual on it shows.',
    columns: ['Report', 'Page', 'Visual', 'Type', 'What it shows', 'Filters', 'Page note'], rows: visualRows,
  });

  // ── automations ──
  const autoRows: DocCell[][] = [];
  for (const m of wb.macros ?? []) {
    autoRows.push(['Macro', m.name, m.english?.trim() || m.description?.trim() || macroEnglish(m.code, m.lang), m.shortcut ?? '', m.english?.trim() ? m.english.trim() : m.code]);
  }
  for (const a of wb.alerts ?? []) {
    const op = { gt: 'goes above', lt: 'goes below', gte: 'reaches', lte: 'falls to', changeUp: 'rises by more than', changeDown: 'falls by more than' }[a.op];
    const pct = a.op === 'changeUp' || a.op === 'changeDown' ? '%' : '';
    autoRows.push(['Data alert', a.name, `Tell me when ${model.fieldLabel(a.field)} ${op} ${a.value.toLocaleString('en-US')}${pct}.${a.enabled ? '' : ' (switched off)'}`, '', '']);
  }
  for (const [tid, steps] of Object.entries(wb.recipes ?? {})) {
    const t = tname(tid);
    steps.forEach((s, i) => autoRows.push(['Clean-up step', `${t} step ${i + 1}`, recipeEnglish(s), '', s.kind === 'calc' ? s.formula : '']));
  }
  for (const n of wb.names ?? []) autoRows.push(['Named range', n.name, `${n.name} stands for ${formulaEnglish('=' + n.ref)?.replace(/\.$/, '') ?? n.ref}.${n.comment ? ` ${n.comment}` : ''}`, '', n.ref]);
  for (const s of wb.scenarios ?? []) autoRows.push(['Scenario', s.name, `Sets ${plural(s.cells.length, 'input cell')} on ${wb.sheets.find(x => x.id === s.sheetId)?.name ?? 'a sheet'}.${s.comment ? ` ${s.comment}` : ''}`, '', s.cells.map(c => `${colToLetters(c.c)}${c.r + 1} = ${String(c.v)}`).join(', ')]);
  sections.push({
    id: 'automations', title: 'Automations',
    intro: 'Macros, data alerts, recorded clean-up steps, named ranges and scenarios, each in plain English.',
    columns: ['Kind', 'Name', 'In plain English', 'Shortcut', 'Code or detail'], rows: autoRows,
  });

  const count = (id: string) => sections.find(s => s.id === id)!.rows.length;
  const pages = wb.reports.reduce((n, r) => n + r.pages.length, 0);
  return {
    title: `${wb.name}: workbook documentation`,
    generated: stamp(opts.now ?? new Date()),
    summary: [
      `${plural(wb.sheets.length, 'sheet')}, ${plural(wb.tables.length, 'table')} and ${plural(wb.relationships.length, 'relationship')}.`,
      `${plural(count('formulas'), 'sheet formula')}, ${plural(wb.measures.length, 'measure')} and ${plural(count('calculated'), 'calculated column or item', 'calculated columns and items')}.`,
      `${plural((wb.queries ?? []).length, 'query', 'queries')} with ${plural(count('queries'), 'step')}.`,
      `${plural(wb.reports.length, 'report')} with ${plural(pages, 'page')} and ${plural(count('visuals'), 'visual')}.`,
      `${plural(count('automations'), 'automation')}.`,
    ],
    sections,
  };
}

function typeName(t: string | undefined): string {
  return t === 'number' ? 'Number' : t === 'date' ? 'Date' : t === 'bool' ? 'True or false' : 'Text';
}

/** The formula a table column holds on every data row, when it is the same one throughout. */
function columnFormula(sheet: Sheet, c: number, r1: number, r2: number): string | null {
  let first: string | null = null;
  for (let r = r1; r <= r2; r++) {
    const raw = sheet.rows[r]?.[c] ?? null;
    if (!isFormula(raw)) return null;
    if (first === null) first = raw as string;
    else if (raw !== first && shiftFormula(first, r - r1, 0) !== raw) return null;
  }
  return first;
}

function recipeEnglish(s: NonNullable<Workbook['recipes']>[string][number]): string {
  switch (s.kind) {
    case 'transform': {
      const what: Record<string, string> = { trim: 'remove extra spaces from', upper: 'make upper case', lower: 'make lower case', proper: 'capitalise each word in', toNumber: 'turn into numbers', toDate: 'turn into dates', toText: 'turn into text', fillDown: 'fill blanks from above in', replace: 'replace text in', clean: 'remove hidden characters from' };
      const extra = s.op === 'replace' && s.arg ? ` ("${s.arg.find ?? ''}" with "${s.arg.replace ?? ''}")` : '';
      return `${what[s.op] ?? s.op} ${s.column}${extra}`.replace(/^./, c => c.toUpperCase()) + '.';
    }
    case 'unify': return `Use one spelling for ${Object.keys(s.map).length} values of ${s.column}${s.auto ? ', and for new variants too' : ''}.`;
    case 'calc': return `Add the column ${s.name}: ${(formulaEnglish(s.formula) ?? s.formula).replace(/^./, c => c.toLowerCase())}`;
    case 'dedupe': return 'Remove duplicate rows.';
    case 'dropBlankRows': return 'Remove blank rows.';
  }
}

function describeFilters(model: Model, filters: Visual['filters']): string {
  const OPS: Record<string, string> = { eq: 'is', neq: 'is not', gt: 'is more than', gte: 'is at least', lt: 'is less than', lte: 'is at most', contains: 'contains', notContains: 'does not contain', has: 'contains', hasNot: 'does not contain', begins: 'starts with', ends: 'ends with', blank: 'is blank', notBlank: 'is not blank', between: 'is between' };
  return filters.filter(f => !f.group).map(f => {
    const name = model.fieldLabel(f.field);
    if (f.values?.length) {
      const labels = model.fieldCodes({ table: f.field.table, column: f.field.column, dateLevel: f.field.dateLevel })?.keys;
      const shownVals = f.values.slice(0, 6).map(k => labels?.find(x => x.key === k)?.label ?? k.replace(/^s/, ''));
      return `${name} is ${list(shownVals, 'or')}${f.values.length > 6 ? ` (and ${f.values.length - 6} more)` : ''}`;
    }
    if (!f.op) return '';
    if (f.op === 'between') return `${name} is between ${f.value ?? ''} and ${f.value2 ?? ''}`;
    return `${name} ${OPS[f.op] ?? f.op}${f.value !== undefined && f.op !== 'blank' && f.op !== 'notBlank' ? ` ${f.value}` : ''}`;
  }).filter(Boolean).join('; ');
}

/** What a visual shows, in a sentence: "Total Revenue by Category, highest first, top 10." */
export function visualEnglish(model: Model, v: Visual, visualLabel: (t: Visual['type']) => string = camelWords): string {
  const lab = (f: FieldRef) => model.fieldLabel(f);
  const values = v.values.map(lab);
  const cats = v.category.map(lab);
  let s: string;
  switch (v.type) {
    case 'text': return v.format.text ? `Text: ${v.format.text.replace(/\s+/g, ' ').slice(0, 200)}` : 'A text box.';
    case 'narrative': return 'A written summary of the data on the page.';
    case 'qa': return v.format.question ? `Answers the question "${v.format.question}".` : 'Answers a question typed in plain English.';
    case 'slicer': s = `Lets you pick ${cats[0] ?? 'values'} to filter the page${v.format.allPages || v.format.syncGroup ? ' (and other pages)' : ''}`; break;
    case 'card': case 'multiCard': case 'kpi': case 'gauge':
      s = `${list(values) || 'A number'}${v.secondary?.length ? ` against ${list(v.secondary.map(lab))}` : ''}${cats.length && v.type === 'kpi' ? ` with its trend by ${cats[0]}` : ''}`; break;
    case 'table': s = `A table of ${list([...cats, ...(v.series ? [lab(v.series)] : []), ...values])}`; break;
    case 'matrix': case 'heatmap': s = `${list(values)} by ${list(cats)}${v.series ? ` across ${lab(v.series)}` : ''}`; break;
    case 'scatter': s = `${values[0] ?? 'one value'} against ${v.secondary?.[0] ? lab(v.secondary[0]) : values[1] ?? 'another'} for each ${cats[0] ?? 'row'}`; break;
    default: s = `${list(values) || 'Values'}${cats.length ? ` by ${list(cats)}` : ''}${v.series ? `, split by ${lab(v.series)}` : ''}${v.multiples ? `, one small chart per ${lab(v.multiples)}` : ''}`;
  }
  if (v.sort) s += v.sort.by === 'value' ? (v.sort.dir === 'asc' ? ', lowest first' : ', highest first') : (v.sort.dir === 'asc' ? `, in ${cats[0] ?? 'label'} order` : `, in reverse ${cats[0] ?? 'label'} order`);
  if (v.topN) s += `, top ${v.topN}`;
  return `${s} (${visualLabel(v.type).toLowerCase()}).`;
}

/**
 * A sentence asking for the workbook documentation ("document this workbook",
 * "download all formulas as PDF"), with the format it names. Null otherwise.
 */
export function docRequest(text: string): { format?: 'xlsx' | 'pdf' | 'md' } | null {
  const t = text.toLowerCase().replace(/[^a-z0-9 ]+/g, ' ').replace(/\s+/g, ' ').trim();
  const asks = /\bdocument (this|the|my) (workbook|file|spreadsheet|model)\b/.test(t)
    || /\b(workbook|file|model) documentation\b/.test(t)
    || /\b(download|export|list|give me|get|save) (all|every|each) (the |of the )?(formulas?|measures?)\b/.test(t)
    || /\b(document|documentation for) (all|every) (the )?formulas?\b/.test(t);
  if (!asks) return null;
  const format = /\bpdf\b/.test(t) ? 'pdf' : /\b(markdown|md)\b/.test(t) ? 'md' : /\b(excel|xlsx)\b/.test(t) ? 'xlsx' : undefined;
  return format ? { format } : {};
}
