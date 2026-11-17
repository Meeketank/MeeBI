// The semantic model half of the Power BI export: every table with typed
// columns and its data as a Power Query partition, calculated columns,
// measures written as DAX, the calendar marked as the date table with a date
// hierarchy, relationships, calculation groups and security roles. Written as
// TMDL files (definition/database.tmdl, model.tmdl, tables/*.tmdl and so on),
// the format Power BI Desktop saves projects in.

import { deflateSync } from 'fflate';
import type { Workbook, FieldRef, Agg, DateLevel } from '../engine/types';
import { isError } from '../engine/types';
import type { Model, ColType } from '../engine/model';
import { serialToParts } from '../engine/values';
import { isIdName } from '../engine/understand';
import { isFormula } from '../engine/formula/parser';
import { toDax, daxTable, daxColumn } from '../engine/daxWrite';
import { queryToM, mText, mName, letExpression, type MStep } from '../engine/powerQueryM';
import { TmdlWriter, tmdlName, tmdlColumnRef } from './tmdl';
import type { ZipEntry } from './zip';

/** Tables bigger than this (cells) load from their CSV file instead of travelling inside the model. */
/** Tables up to this many cells ride inside the model, compressed the way Power BI's own "Enter data" stores them. */
export const EMBED_LIMIT = 5_000_000;
/** and up to this much compressed text; anything bigger loads from the CSV files beside the project */
const EMBED_BYTES = 40_000_000;
export const FOLDER_PARAM = 'MeeBI data folder';

let uid = 0;
export function guid(): string {
  const c = (globalThis as { crypto?: { randomUUID?: () => string } }).crypto;
  if (c?.randomUUID) return c.randomUUID();
  uid++;
  const h = (n: number, len: number) => Math.floor(n).toString(16).padStart(len, '0').slice(-len);
  return `${h(Date.now(), 8)}-${h(uid, 4)}-4${h(Math.random() * 0xfff, 3)}-a${h(Math.random() * 0xfff, 3)}-${h(Math.random() * 0xffffffffffff, 12)}`;
}
export const hex20 = () => guid().replace(/-/g, '').slice(0, 20);

/** A name Power BI accepts: trimmed, no brackets, dots or control characters, unique within `taken`. */
export function cleanName(raw: string, fallback: string, taken: Set<string>): string {
  let base = raw.replace(/[\u0000-\u001f]/g, ' ').replace(/\[/g, '(').replace(/\]/g, ')').replace(/\s+/g, ' ').trim() || fallback;
  if (base.length > 100) base = base.slice(0, 100).trim();
  let name = base, i = 2;
  while (taken.has(name.toLowerCase())) name = `${base} ${i++}`;
  taken.add(name.toLowerCase());
  return name;
}

/** Excel number format to a Power BI format string (plain numbers, percentages and currency; dates use dd-mm-yyyy). */
export function pbiFormat(nf: string | undefined, type: ColType): string | undefined {
  if (type === 'date') return 'dd-mm-yyyy';
  if (!nf || nf === 'General') return undefined;
  let f = nf.split(';')[0].replace(/\[[^\]]*\]/g, '').replace(/_./g, '').replace(/\*./g, '');
  f = f.replace(/"([^"]*)"/g, (_, lit: string) => lit.split('').map(ch => '\\' + ch).join(''));
  f = f.replace(/#,##0/g, '#,0').replace(/#,#0/g, '#,0').trim();
  return /[0#]/.test(f) ? f : undefined;
}

/** A MeeBI folder path ("Financials / Margins" or "Financials\\Margins") as a Power BI display folder. */
export const displayFolder = (f: string) => f.split(/[\\/]/).map(x => x.trim()).filter(Boolean).join('\\');

export interface ColOut { name: string; src: string; type: ColType; dataType: string; int: boolean; timed: boolean; format?: string; idx: number; dataCategory?: string; isKey?: boolean; hidden?: boolean; sortBy?: string; summarizeBy: string }
export interface CalcColOut { name: string; expression: string; dataType: string; format?: string; hidden?: boolean; sortBy?: string; formula?: string; problems?: string[] }
export interface MeasureOut { name: string; expression: string; format?: string; folder?: string; description?: string; formula?: string; problems: string[]; made?: boolean }
export interface HierOut { name: string; levels: { name: string; column: string }[] }
export interface TableOut {
  id: string; name: string; source: string; cols: ColOut[]; calc: CalcColOut[]; measures: MeasureOut[]; hierarchies: HierOut[];
  rows: (string | number | boolean | null)[][]; load: 'embedded' | 'csv' | 'query'; m?: string; mSteps?: MStep[]; isDate: boolean;
}
export interface CalcGroupOut { id: string; name: string; column: string; precedence: number; items: { id: string; name: string; expression: string; format?: string; problems: string[] }[] }
export interface RelOut { from: string; fromCol: string; to: string; toCol: string; active: boolean; card: 'manyToOne' | 'oneToOne' | 'manyToMany'; both: boolean; dates: boolean }
export interface RoleOut { name: string; filters: { table: string; expression: string }[] }

export interface ModelBuild {
  name: string;
  tables: TableOut[];
  byId: Map<string, TableOut>;
  calcGroups: CalcGroupOut[];
  relationships: RelOut[];
  roles: RoleOut[];
  /** measure id to its exported name */
  measureName: Map<string, string>;
  problems: string[];
  skipped: string[];
  /** a field used as a category: a column, or a Year / Month column made for a date level */
  categoryField(f: FieldRef): { table: string; column: string } | null;
  /** a field used as a value: a measure, or a measure made for "Sum of Revenue" and the like */
  valueField(f: FieldRef): { table: string; measure: string } | null;
  /** the column a category field points at, for filter literals */
  columnInfo(table: string, column: string): { type: ColType | 'calc'; int: boolean; dataType: string } | null;
  /** fills every table's rows and the Power Query of the tables that carry them (already run unless built with data: false) */
  dataJob(): DataJob;
}

const DATE_LEVELS: Record<Exclude<DateLevel, 'day'>, { suffix: string; expr: (c: string) => string; dataType: string; sort?: { suffix: string; expr: (c: string) => string } }> = {
  year: { suffix: 'Year', expr: c => `YEAR(${c})`, dataType: 'int64' },
  quarter: { suffix: 'Quarter', expr: c => `YEAR(${c}) & " Q" & QUARTER(${c})`, dataType: 'string' },
  month: { suffix: 'Month', expr: c => `FORMAT(${c}, "mmm")`, dataType: 'string', sort: { suffix: 'Month Number', expr: c => `MONTH(${c})` } },
  yearMonth: { suffix: 'Year-Month', expr: c => `FORMAT(${c}, "mmm yyyy")`, dataType: 'string', sort: { suffix: 'Year-Month Number', expr: c => `YEAR(${c}) * 100 + MONTH(${c})` } },
  weekday: { suffix: 'Weekday', expr: c => `FORMAT(${c}, "ddd")`, dataType: 'string', sort: { suffix: 'Weekday Number', expr: c => `WEEKDAY(${c}, 2)` } },
};

const AGG_DAX: Record<Exclude<Agg, 'none'>, { label: string; fn: (c: string) => string }> = {
  sum: { label: 'Sum', fn: c => `SUM(${c})` },
  avg: { label: 'Average', fn: c => `AVERAGE(${c})` },
  count: { label: 'Count', fn: c => `COUNTA(${c})` },
  countDistinct: { label: 'Distinct count', fn: c => `DISTINCTCOUNT(${c})` },
  min: { label: 'Min', fn: c => `MIN(${c})` },
  max: { label: 'Max', fn: c => `MAX(${c})` },
  median: { label: 'Median', fn: c => `MEDIAN(${c})` },
  stdev: { label: 'Standard deviation', fn: c => `STDEV.S(${c})` },
  var: { label: 'Variance', fn: c => `VAR.S(${c})` },
  first: { label: 'First', fn: c => `FIRSTNONBLANK(${c}, 1)` },
  last: { label: 'Last', fn: c => `LASTNONBLANK(${c}, 1)` },
};

/** Map visuals read place names from these columns. */
function geoCategory(name: string): string | undefined {
  const n = name.trim().toLowerCase().replace(/[_-]+/g, ' ');
  if (/^(country|country name|nation)$/.test(n)) return 'Country';
  if (/^(state|province|state or province|state province)$/.test(n)) return 'StateOrProvince';
  if (/^(city|town|city name)$/.test(n)) return 'City';
  if (/^(postcode|post code|postal code|zip|zip code|pincode|pin code)$/.test(n)) return 'PostalCode';
  if (/^(county|district)$/.test(n)) return 'County';
  if (/^continent$/.test(n)) return 'Continent';
  if (/^(latitude|lat)$/.test(n)) return 'Latitude';
  if (/^(longitude|lon|lng|long)$/.test(n)) return 'Longitude';
  if (/^(address|location|place)$/.test(n)) return 'Place';
  return undefined;
}

function isoDate(serial: number, withTime: boolean): string {
  const p = serialToParts(serial);
  const d = `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`;
  if (!withTime) return d;
  const secs = Math.round((serial - Math.floor(serial)) * 86400);
  const hh = Math.floor(secs / 3600), mm = Math.floor((secs % 3600) / 60), ss = secs % 60;
  return `${d}T${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}:${String(ss).padStart(2, '0')}`;
}

/** One slice of a long export: a pause for the page, or bytes to deflate (raw deflate, as Compression.Deflate reads). */
export type DataStep = { pause: true; done?: number } | { deflate: Uint8Array };
export type DataJob = Generator<DataStep, void, Uint8Array | undefined>;

/** Run an export job in one go (tests, the project folder written by code). */
export function runSync(job: DataJob): void {
  let r = job.next();
  while (!r.done) r = job.next('deflate' in r.value ? deflateSync(r.value.deflate, { level: 6 }) : undefined);
}

/**
 * Packed rows go in blocks of about this much JSON. Power BI reads each block on its own (and holds
 * it in memory with Binary.Buffer), so no single piece is so big that its reader gives up halfway,
 * the "Can not access a closed Stream" a 100 MB block gets.
 */
export const BLOCK_JSON = 4_000_000;
const ROWS_PER_PAUSE = 20_000;

const typedStep = (t: TableOut, prev: string) => `Table.TransformColumnTypes(${mName(prev)}, {${t.cols.map(c => `{${mText(c.name)}, ${mType(c)}}`).join(', ')}}, "en-US")`;

/** The M that reads one block of packed rows. */
const blockM = (b64: string, cols: string) => `Table.FromRows(Json.Document(Binary.Buffer(Binary.Decompress(Binary.FromText(${b64}, BinaryEncoding.Base64), Compression.Deflate))), ${cols})`;

/** Every table's rows (for the CSV files) and, for the tables that carry them, the rows packed as M. */
function* tableData(tables: TableOut[], pending: TableOut[], model: Model): DataJob {
  // how far along, for the loading screen: reading the rows is the first half, packing them the second
  const total = Math.max(1, tables.reduce((n, t) => n + (model.dataset(t.id)?.rowCount ?? 0), 0));
  const packTotal = Math.max(1, pending.reduce((n, t) => n + (model.dataset(t.id)?.rowCount ?? 0), 0));
  let read = 0, packedRows = 0;
  for (const t of tables) {
    const ds = model.dataset(t.id)!;
    t.rows = [];
    for (let r = 0; r < ds.rowCount; r++) {
      t.rows.push(t.cols.map(c => {
        const v = ds.cols[c.idx][r];
        if (v === null || v === '' || isError(v)) return null;
        if (c.type === 'number') return typeof v === 'number' && Number.isFinite(v) ? v : null;
        if (c.type === 'date') return typeof v === 'number' ? isoDate(v, c.timed) : null;
        if (c.type === 'bool') return typeof v === 'boolean' ? v : null;
        return String(v);
      }));
      if (r % ROWS_PER_PAUSE === ROWS_PER_PAUSE - 1) yield { pause: true, done: (read + r) / total / 2 };
    }
    read += ds.rowCount;
  }
  const enc = new TextEncoder();
  for (const t of pending) {
    const fits = t.rows.length * Math.max(1, t.cols.length) <= EMBED_LIMIT;
    const blocks: string[] = [];
    let size = 0;
    if (fits) {
      let i = 0;
      do {
        // grow the block until it holds about BLOCK_JSON of JSON
        const parts: string[] = [];
        let j = i, len = 2;
        while (j < t.rows.length && (j === i || len < BLOCK_JSON)) { const row = JSON.stringify(t.rows[j]); parts.push(row); len += row.length + 1; j++; }
        const json = `[${parts.join(',')}]`;
        const packed = yield { deflate: enc.encode(json) };
        const b64 = base64Bytes(packed!);
        blocks.push(b64);
        size += b64.length;
        packedRows += j - i;
        i = j;
        yield { pause: true, done: 0.5 + Math.min(1, packedRows / packTotal) / 2 };
        if (size > EMBED_BYTES) break;
      } while (i < t.rows.length);
    }
    const cols = `{${t.cols.map(c => mText(c.name)).join(', ')}}`;
    t.load = fits && size <= EMBED_BYTES ? 'embedded' : 'csv';
    let steps: { name: string; m: string }[];
    if (t.load === 'csv') {
      steps = [{ name: 'Source', m: `Table.PromoteHeaders(Csv.Document(File.Contents(${mName(FOLDER_PARAM)} & ${mText('\\' + csvName(t.name))}), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]), [PromoteAllScalars = true])` }];
    } else if (blocks.length === 1) {
      steps = [{ name: 'Source', m: blockM(mBase64(blocks[0]), cols) }];
    } else {
      steps = [
        { name: 'Blocks', m: `{\n${blocks.map(mBase64).join(',\n')}\n}` },
        { name: 'Source', m: `Table.Combine(List.Transform(Blocks, each ${blockM('_', cols)}))` },
      ];
    }
    t.m = letExpression([...steps, { name: 'Typed', m: typedStep(t, 'Source') }]);
  }
}

/** Base64 text as an M expression: one string, or Text.Combine of pieces so no line is huge. */
function mBase64(b64: string): string {
  if (b64.length <= 32_000) return `"${b64}"`;
  const parts: string[] = [];
  for (let i = 0; i < b64.length; i += 32_000) parts.push(`"${b64.slice(i, i + 32_000)}"`);
  return `Text.Combine({\n${parts.join(',\n')}\n})`;
}

function base64Bytes(bytes: Uint8Array): string {
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

export const csvName = (table: string) => `${table.replace(/[\\/:*?"<>|]/g, '_')}.csv`;
const mType = (c: ColOut) => (c.type === 'number' ? (c.int ? 'Int64.Type' : 'type number') : c.type === 'date' ? (c.timed ? 'type datetime' : 'type date') : c.type === 'bool' ? 'type logical' : 'type text');

/** A column whose every data row holds the same formula (=[@Units]*[@Price]) can become a DAX calculated column. */
function formulaColumn(wb: Workbook, t: Workbook['tables'][number], idx: number): string | null {
  const sheet = wb.sheets.find(s => s.id === t.sheetId);
  if (!sheet || t.endRow <= t.headerRow) return null;
  const c = t.c1 + idx;
  let first: string | null = null;
  for (let r = t.headerRow + 1; r <= t.endRow; r++) {
    const raw = sheet.rows[r]?.[c] ?? null;
    if (raw === null || raw === '') continue;
    if (!isFormula(raw)) return null;
    if (first === null) first = raw as string;
    else if (raw !== first) return null;
  }
  return first && /\[@|\[#This Row\]/i.test(first) && !/(^|[^A-Za-z_\]'])\$?[A-Z]{1,3}\$?\d+/.test(first.replace(/"[^"]*"/g, '')) ? first : null;
}

/** Everything the model needs, worked out once; the report then adds measures for its visuals. */
export function buildModel(wb: Workbook, model: Model, projName: string, opts: { data?: boolean } = {}): ModelBuild {
  const tableNames = new Set<string>();
  const measureNames = new Set<string>();
  const tables: TableOut[] = [];
  const byId = new Map<string, TableOut>();
  const problems: string[] = [];
  const skipped: string[] = [];
  const formulaCols = new Map<string, { idx: number; formula: string }[]>();

  // ── tables and their data ──
  for (const t of wb.tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    const name = cleanName(t.name, 'Table', tableNames);
    const colNames = new Set<string>();
    const fcols: { idx: number; formula: string }[] = [];
    const cols: ColOut[] = [];
    ds.headers.forEach((h, i) => {
      const f = formulaColumn(wb, t, i);
      if (f) { fcols.push({ idx: i, formula: f }); }
      const type = ds.types[i];
      const vals = ds.cols[i];
      const int = type === 'number' && vals.every(v => typeof v !== 'number' || Number.isInteger(v));
      const timed = type === 'date' && vals.some(v => typeof v === 'number' && !Number.isInteger(v));
      const dataType = type === 'number' ? (int ? 'int64' : 'double') : type === 'date' ? 'dateTime' : type === 'bool' ? 'boolean' : 'string';
      cols.push({
        name: cleanName(h, `Column ${i + 1}`, colNames), src: h, type, dataType, int, timed, idx: i,
        format: timed ? 'dd-mm-yyyy hh:nn' : pbiFormat(ds.formats[i], type),
        summarizeBy: type === 'number' && !isIdName(h) && !geoCategory(h) && !/^(year|month|quarter|week|day)/i.test(h) ? 'sum' : 'none',
        dataCategory: type !== 'date' ? geoCategory(h) : undefined,
      });
    });
    // the calendar's key is a date even when its cells carry no date format
    const key = t.dateTable ? cols.find(c => c.src.toLowerCase() === t.dateTable!.column.toLowerCase() && c.type === 'number') : undefined;
    if (key) Object.assign(key, { type: 'date', dataType: 'dateTime', int: false, format: 'dd-mm-yyyy', summarizeBy: 'none' });
    // data types picked in the Data view (Decimal Number, Whole Number, Fixed decimal)
    for (const [colName, dt] of Object.entries(t.columnTypes ?? {})) {
      const c = cols.find(x => x.src.toLowerCase() === colName.toLowerCase());
      if (!c || c.type !== 'number') continue;
      if (dt === 'whole' && c.int) c.dataType = 'int64';
      else if (dt === 'decimal' || dt === 'percent') Object.assign(c, { int: false, dataType: 'double' });
      else if (dt === 'currency') Object.assign(c, { int: false, dataType: 'decimal' });
    }
    formulaCols.set(t.id, fcols);
    const out: TableOut = { id: t.id, name, source: t.name, cols, calc: [], measures: [], hierarchies: [], rows: [], load: 'embedded', isDate: !!t.dateTable };
    tables.push(out);
    byId.set(t.id, out);
  }
  for (const t of tables) for (const c of t.cols) measureNames.add(c.name.toLowerCase());

  // ── names DAX can refer to ──
  const tableByName = (name: string) => { const t = wb.tables.find(x => x.name.toLowerCase() === name.trim().toLowerCase()); return t ? byId.get(t.id) : undefined; };
  const calcGroupNames = new Map<string, string>();
  const calcGroupsIn = (wb.calcGroups ?? []).filter(g => g.items.length);
  for (const g of calcGroupsIn) calcGroupNames.set(g.name.toLowerCase(), cleanName(g.name, 'Calculation group', tableNames));
  const measureName = new Map<string, string>();
  for (const m of wb.measures) measureName.set(m.id, cleanName(m.name, 'Measure', measureNames));
  const measureByName = new Map(wb.measures.map(m => [m.name.toLowerCase(), measureName.get(m.id)!]));
  const daxCtx = (home?: string) => ({
    table: (n: string) => tableByName(n)?.name ?? calcGroupNames.get(n.trim().toLowerCase()) ?? null,
    measure: (n: string) => measureByName.get(n.trim().toLowerCase()),
    column: (t: string, c: string) => { const tt = tables.find(x => x.name === t); const hit = tt?.cols.find(x => x.src.toLowerCase() === c.trim().toLowerCase()) ?? tt?.calc.find(x => x.name.toLowerCase() === c.trim().toLowerCase()); return hit?.name ?? c; },
    columns: (t: string) => tables.find(x => x.name === t)?.cols.map(c => c.name) ?? [],
    home,
  });

  // ── formula columns become DAX calculated columns when every row has the same formula ──
  for (const t of tables) {
    for (const fc of formulaCols.get(t.id) ?? []) {
      const col = t.cols.find(c => c.idx === fc.idx)!;
      const r = toDax(fc.formula, daxCtx(t.source));
      if (r.problems.length) continue;    // kept as plain values
      t.calc.push({ name: col.name, expression: r.dax, dataType: col.dataType === 'int64' ? 'double' : col.dataType, format: col.format, formula: fc.formula });
    }
    const calcNames = new Set(t.calc.map(c => c.name));
    t.cols = t.cols.filter(c => !calcNames.has(c.name));
  }

  // ── data: the Power Query that loads each table. A MeeBI query keeps its steps; the rest carry
  // their rows (packed below by dataJob, so a big export can run in slices and keep the page alive) ──
  const pending: TableOut[] = [];
  for (const t of tables) {
    const q = (wb.queries ?? []).find(x => x.tableId === t.id && !(x.source.kind === 'table' && tableByName(x.source.table) === t));
    if (q) {
      const mq = queryToM(q, { tableRef: n => { const x = tableByName(n); return x && x !== t ? mName(x.name) : null; }, dataFolder: mName(FOLDER_PARAM) });
      if (mq.refreshable) {
        const steps = [...mq.steps];
        const last = steps[steps.length - 1].name;
        steps.push({ name: 'Kept Model Columns', english: 'Keep the columns the model uses', m: `Table.SelectColumns(${mName(last)}, {${t.cols.map(c => mText(c.src)).join(', ')}}, MissingField.UseNull)` });
        const renamed = t.cols.filter(c => c.src !== c.name);
        if (renamed.length) steps.push({ name: 'Model Names', english: 'Use the column names of the model', m: `Table.RenameColumns(#"Kept Model Columns", {${renamed.map(c => `{${mText(c.src)}, ${mText(c.name)}}`).join(', ')}})` });
        steps.push({ name: 'Typed', english: 'Set each column type', m: typedStep(t, steps[steps.length - 1].name) });
        t.load = 'query';
        t.m = letExpression(steps);
        t.mSteps = steps;
        for (const p of mq.problems) problems.push(`${t.name}: ${p}`);
        continue;
      }
    }
    pending.push(t);
  }
  const dataJob = () => tableData(tables, pending, model);
  if (opts.data !== false) runSync(dataJob());

  // ── the calendar: marked as the date table, months in calendar order, a Year > Quarter > Month > Date hierarchy ──
  for (const t of tables) {
    const wt = wb.tables.find(x => x.id === t.id)!;
    if (!wt.dateTable) continue;
    const key = t.cols.find(c => c.src.toLowerCase() === wt.dateTable!.column.toLowerCase() && c.type === 'date');
    if (!key) { t.isDate = false; continue; }
    key.isKey = true;
    const col = (n: string) => t.cols.find(c => c.src.toLowerCase() === n.toLowerCase());
    for (const [label, num] of [['MonthName', 'MonthNumber'], ['WeekdayName', 'DayOfWeek']]) {
      const a = col(label), b = col(num);
      if (a && b && a.type === 'text') { a.sortBy = b.name; b.summarizeBy = 'none'; }
    }
    for (const c of t.cols) if (c.type === 'number') c.summarizeBy = 'none';
    const levels = ['Year', 'Quarter', 'MonthName', key.src].map(col).filter((c): c is ColOut => !!c);
    if (levels.length >= 2) t.hierarchies.push({ name: 'Calendar', levels: levels.map(c => ({ name: c.src === 'MonthName' ? 'Month' : c.name, column: c.name })) });
  }

  // ── column properties set in the Data view: Summarize by, Sort by column, and the model's hierarchies ──
  const SUMMARIZE: Record<string, string> = { none: 'none', sum: 'sum', average: 'average', count: 'count', distinctCount: 'distinctCount', min: 'min', max: 'max' };
  for (const t of tables) {
    const wt = wb.tables.find(x => x.id === t.id)!;
    const col = (n: string) => t.cols.find(c => c.src.toLowerCase() === n.toLowerCase());
    for (const [n, how] of Object.entries(wt.summarizeBy ?? {})) { const c = col(n); if (c && SUMMARIZE[how]) c.summarizeBy = SUMMARIZE[how]; }
    for (const [n, by] of Object.entries(wt.sortBy ?? {})) { const c = col(n), b = col(by); if (c && b && c !== b) c.sortBy = b.name; }
    for (const h of (wb.hierarchies ?? []).filter(x => x.tableId === t.id)) {
      const lv = h.levels.map(col).filter((c): c is ColOut => !!c);
      if (lv.length >= 2 && !t.hierarchies.some(x => x.name.toLowerCase() === h.name.toLowerCase()) && !col(h.name) && !t.measures.some(m => m.name.toLowerCase() === h.name.toLowerCase())) t.hierarchies.push({ name: h.name, levels: lv.map(c => ({ name: c.name, column: c.name })) });
    }
  }

  // ── measures, written as DAX ──
  const dateTable = tables.find(t => t.isDate);
  const dateKey = dateTable?.cols.find(c => c.isKey || c.type === 'date')?.name;
  for (const m of wb.measures) {
    const home = byId.get(m.tableId) ?? tables[0];
    if (!home) continue;
    const r = toDax(m.formula, daxCtx());
    for (const p of r.problems) problems.push(`measure ${m.name}: ${p}`);
    let daxExpr = r.dax;
    // Power BI VertiPaq requires SAMEPERIODLASTYEAR to be called on a marked date table.
    // If a date table exists, map to DateTable[DateKey].
    // If no date table exists, translate to safe Power BI VAR calculation so visual evaluation never errors.
    if (/\bSAMEPERIODLASTYEAR\s*\(/i.test(daxExpr)) {
      if (dateTable && dateKey) {
        daxExpr = daxExpr.replace(/\bSAMEPERIODLASTYEAR\s*\(\s*(?:'?[^'\]]+'?\[)?([^'\]]+)\]?\s*\)/gi, `SAMEPERIODLASTYEAR('${dateTable.name}'[${dateKey}])`);
      } else {
        const smMatch = /\bCALCULATE\s*\(\s*(\[[^\]]+\])\s*,\s*SAMEPERIODLASTYEAR\s*\(\s*(?:'?[^'\]]+'?\[)?([^'\]]+)\]?\s*\)\s*\)/i.exec(daxExpr);
        if (smMatch) {
          const baseMeasure = smMatch[1];
          const colName = smMatch[2];
          const hostT = tables.find(t => t.cols.some(c => c.name.toLowerCase() === colName.toLowerCase()));
          const fullCol = hostT ? `'${hostT.name}'[${colName}]` : `[${colName}]`;
          daxExpr = daxExpr.replace(smMatch[0], `VAR _minD = MIN(${fullCol}) VAR _maxD = MAX(${fullCol}) RETURN IF(NOT ISBLANK(_maxD), CALCULATE(${baseMeasure}, REMOVEFILTERS(${fullCol}), ${fullCol} >= EDATE(_minD, -12), ${fullCol} <= EDATE(_maxD, -12)))`);
        }
      }
    }
    home.measures.push({ name: measureName.get(m.id)!, expression: daxExpr, format: m.format ? pbiFormat(m.format, 'number') : undefined, folder: m.folder?.trim() ? displayFolder(m.folder) : undefined, description: m.description?.trim() || undefined, formula: m.formula, problems: r.problems });
  }

  // ── calculation groups: a table each, with one calculation item per row ──
  const calcGroups: CalcGroupOut[] = calcGroupsIn.map(g => {
    const itemNames = new Set<string>();
    return {
      id: g.id, name: calcGroupNames.get(g.name.toLowerCase())!, column: cleanName((g.column ?? 'Name').trim() || 'Name', 'Name', new Set(['ordinal'])), precedence: g.precedence ?? 0,
      items: g.items.map((it, ordinal) => {
        const r = toDax(it.formula, daxCtx());
        for (const p of r.problems) problems.push(`calculation item ${g.name} ${it.name}: ${p}`);
        return { id: it.id, name: cleanName(it.name, `Item ${ordinal + 1}`, itemNames), expression: r.dax, format: it.format ? pbiFormat(it.format, 'number') ?? it.format : undefined, problems: r.problems };
      }),
    };
  });

  // ── relationships ──
  const relationships: RelOut[] = [];
  for (const r of wb.relationships) {
    const from = byId.get(r.fromTable), to = byId.get(r.toTable);
    const colOf = (t: TableOut | undefined, n: string) => t?.cols.find(c => c.src.toLowerCase() === n.toLowerCase()) ?? t?.calc.find(c => c.name.toLowerCase() === n.toLowerCase());
    const fc = colOf(from, r.fromColumn), tc = colOf(to, r.toColumn);
    if (!from || !to || !fc || !tc) { skipped.push(`relationship ${r.fromColumn} to ${r.toColumn}`); continue; }
    relationships.push({ from: from.name, fromCol: fc.name, to: to.name, toCol: tc.name, active: r.active, card: r.cardinality ?? 'manyToOne', both: r.crossFilter === 'both', dates: fc.dataType === 'dateTime' && tc.dataType === 'dateTime' });
  }

  // ── security roles (row-level security), when the workbook has them ──
  const roles: RoleOut[] = [];
  const rawRoles = (wb as unknown as { roles?: unknown }).roles;
  if (Array.isArray(rawRoles)) {
    const roleNames = new Set<string>();
    for (const raw of rawRoles as Record<string, unknown>[]) {
      const name = typeof raw?.name === 'string' ? cleanName(raw.name, 'Role', roleNames) : '';
      if (!name) continue;
      const filters: RoleOut['filters'] = [];
      const add = (tableRef: unknown, expr: unknown) => {
        if (typeof tableRef !== 'string' || typeof expr !== 'string' || !expr.trim()) return;
        const t = byId.get(tableRef) ?? tableByName(tableRef);
        if (!t) { skipped.push(`a filter of role ${name}`); return; }
        const r = toDax(expr, daxCtx(t.source));
        for (const p of r.problems) problems.push(`role ${name}: ${p}`);
        filters.push({ table: t.name, expression: r.dax });
      };
      const list = (raw.filters ?? raw.rules ?? raw.tables) as unknown;
      if (Array.isArray(list)) for (const f of list as Record<string, unknown>[]) add(f.tableId ?? f.table, f.formula ?? f.expression ?? f.dax ?? f.filter);
      else if (list && typeof list === 'object') for (const [k, v] of Object.entries(list as Record<string, unknown>)) add(k, v);
      roles.push({ name, filters });
    }
  }

  // ── fields asked for by the visuals ──
  const aggMeasures = new Map<string, { table: string; name: string }>();
  const colOf = (f: FieldRef) => { const t = f.table ? byId.get(f.table) : undefined; const want = (f.column ?? '').toLowerCase(); const c = t?.cols.find(x => x.src.toLowerCase() === want || x.name.toLowerCase() === want) ?? t?.calc.find(x => x.name.toLowerCase() === want); return t && c ? { t, c } : null; };
  const valueField = (f: FieldRef): { table: string; measure: string } | null => {
    if (f.measure) {
      const m = wb.measures.find(x => x.id === f.measure);
      const home = m ? byId.get(m.tableId) ?? tables[0] : undefined;
      const name = measureName.get(f.measure);
      if (!home || !name) return null;
      const g = f.calcItem ? calcGroups.find(x => x.items.some(i => i.id === f.calcItem)) : undefined;
      if (!g) return { table: home.name, measure: name };
      // a measure seen through a calculation item becomes its own measure, so the visual needs no extra filter
      const it = g.items.find(i => i.id === f.calcItem)!;
      const key = `${f.measure}|${it.id}`;
      let got = aggMeasures.get(key);
      if (!got) {
        const mn = cleanName(`${name} (${it.name})`, 'Value', measureNames);
        home.measures.push({ name: mn, expression: `CALCULATE([${name.replace(/\]/g, ']]')}], ${daxColumn(g.name, g.column)} = "${it.name.replace(/"/g, '""')}")`, format: it.format ?? home.measures.find(x => x.name === name)?.format, problems: [], made: true });
        got = { table: home.name, name: mn };
        aggMeasures.set(key, got);
      }
      return { table: got.table, measure: got.name };
    }
    const hit = colOf(f);
    if (!hit) return null;
    const isNum = 'type' in hit.c ? hit.c.type === 'number' : hit.c.dataType === 'int64' || hit.c.dataType === 'double';
    const agg: Exclude<Agg, 'none'> = f.agg && f.agg !== 'none' ? f.agg : isNum ? 'sum' : 'count';
    const key = `${hit.t.id}|${hit.c.name}|${agg}`;
    let got = aggMeasures.get(key);
    if (!got) {
      const name = cleanName(f.label || `${AGG_DAX[agg].label} of ${hit.c.name}`, 'Value', measureNames);
      hit.t.measures.push({ name, expression: AGG_DAX[agg].fn(daxColumn(hit.t.name, hit.c.name)), format: agg === 'count' || agg === 'countDistinct' ? '#,0' : hit.c.format, problems: [], made: true });
      got = { table: hit.t.name, name };
      aggMeasures.set(key, got);
    }
    return { table: got.table, measure: got.name };
  };
  const categoryField = (f: FieldRef): { table: string; column: string } | null => {
    if (f.measure) return null;
    const hit = colOf(f);
    if (!hit) return null;
    const c = hit.c as ColOut;
    if (f.dateLevel && f.dateLevel !== 'day' && 'type' in c && c.type === 'date') {
      const t = hit.t;
      const add = (lv: Exclude<DateLevel, 'day'>) => {
        const spec = DATE_LEVELS[lv];
        const name = `${c.name} ${spec.suffix}`;
        if (t.calc.some(x => x.name === name) || t.cols.some(x => x.name === name)) return name;
        let sortBy: string | undefined;
        if (spec.sort) {
          sortBy = `${c.name} ${spec.sort.suffix}`;
          if (!t.calc.some(x => x.name === sortBy)) t.calc.push({ name: sortBy, expression: spec.sort.expr(daxColumn(t.name, c.name)), dataType: 'int64', hidden: true });
        }
        t.calc.push({ name, expression: spec.expr(daxColumn(t.name, c.name)), dataType: spec.dataType, sortBy });
        return name;
      };
      const name = add(f.dateLevel);
      // a date used by level gets the usual Year > Quarter > Month hierarchy
      if (!t.isDate && !t.hierarchies.some(h => h.name === `${c.name} Hierarchy`)) {
        const levels = (['year', 'quarter', 'month'] as const).map(lv => ({ name: DATE_LEVELS[lv].suffix, column: add(lv) }));
        t.hierarchies.push({ name: `${c.name} Hierarchy`, levels: [...levels, { name: 'Date', column: c.name }] });
      }
      return { table: t.name, column: name };
    }
    return { table: hit.t.name, column: hit.c.name };
  };
  const columnInfo = (table: string, column: string) => {
    const t = tables.find(x => x.name === table);
    const c = t?.cols.find(x => x.name === column);
    if (c) return { type: c.type, int: c.int, dataType: c.dataType };
    const k = t?.calc.find(x => x.name === column);
    return k ? { type: 'calc' as const, int: k.dataType === 'int64', dataType: k.dataType } : null;
  };

  return { name: projName, tables, byId, calcGroups, relationships, roles, measureName, problems, skipped, categoryField, valueField, columnInfo, dataJob };
}

// ── TMDL files ────────────────────────────────────────────────────────────

/** The definition folder of the semantic model, as TMDL. */
/** The model's shared expressions: the data folder parameter (when a table reads a CSV file) and saved Power Query scripts. */
export function modelExpressions(b: ModelBuild, queries: { name: string; m: string }[] = []) {
  // saved Power Query scripts become connection-only queries; a name a table already has gets "(query)"
  const taken = new Set([...b.tables.map(t => t.name.toLowerCase()), ...b.calcGroups.map(g => g.name.toLowerCase()), FOLDER_PARAM.toLowerCase()]);
  const extra = queries.map(q => { let n = q.name.trim() || 'Query', k = 2; const base = taken.has(n.toLowerCase()) ? `${n} (query)` : n; n = base; while (taken.has(n.toLowerCase())) n = `${base} ${k++}`; taken.add(n.toLowerCase()); return { name: n, m: q.m }; });
  const usesFolder = b.tables.some(t => t.load === 'csv' || (t.m ?? '').includes(mName(FOLDER_PARAM)) || extra.some(q => q.m.includes(mName(FOLDER_PARAM))));
  const hasDate = b.tables.some(t => t.isDate);
  const folderM = `"C:\\MeeBI\\Data" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]`;
  const queryOrder = [...(usesFolder ? [FOLDER_PARAM] : []), ...b.tables.map(t => t.name), ...extra.map(q => q.name)];
  // Power BI's hidden calendar per date column: not with a date table of its own, nor for a big model, where
  // it costs minutes and memory on every load (MeeBI's report doesn't use those hidden calendars)
  const rows = b.tables.reduce((n, t) => n + t.rows.length, 0);
  const timeIntelligence = hasDate || rows > 100_000 ? '0' : '1';
  return { extra, usesFolder, hasDate, folderM, queryOrder, timeIntelligence };
}

export function modelFiles(b: ModelBuild, dir: string, queries: { name: string; m: string }[] = []): ZipEntry[] {
  const out: ZipEntry[] = [];
  const { extra, usesFolder } = modelExpressions(b, queries);

  out.push({ path: `${dir}/database.tmdl`, data: new TmdlWriter().object(0, 'database').prop(1, 'compatibilityLevel', 1600).toString() });

  const m = new TmdlWriter().object(0, 'model Model')
    .prop(1, 'culture', 'en-US')
    .prop(1, 'defaultPowerBIDataSourceVersion', 'powerBI_V3')
    .prop(1, 'discourageImplicitMeasures', b.calcGroups.length > 0)
    .prop(1, 'sourceQueryCulture', 'en-US')
    .object(1, 'dataAccessOptions').prop(2, 'legacyRedirects', true).prop(2, 'returnErrorValuesAsNull', true)
    .blank()
    .annotation(0, 'PBI_QueryOrder', JSON.stringify(modelExpressions(b, queries).queryOrder))
    .blank()
    .annotation(0, '__PBI_TimeIntelligenceEnabled', modelExpressions(b, queries).timeIntelligence)
    .blank();
  for (const t of b.tables) m.raw(`ref table ${tmdlName(t.name)}`);
  for (const g of b.calcGroups) m.raw(`ref table ${tmdlName(g.name)}`);
  for (const r of b.roles) m.raw(`ref role ${tmdlName(r.name)}`);
  out.push({ path: `${dir}/model.tmdl`, data: m.toString() });

  if (usesFolder || extra.length) {
    const e = new TmdlWriter();
    if (usesFolder) e.object(0, `expression ${tmdlName(FOLDER_PARAM)}`, modelExpressions(b, queries).folderM)
      .prop(1, 'lineageTag', guid()).blank().annotation(1, 'PBI_ResultType', 'Text');
    for (const q of extra) {
      if (usesFolder || q !== extra[0]) e.blank();
      e.object(0, `expression ${tmdlName(q.name)}`, q.m).prop(1, 'lineageTag', guid()).blank().annotation(1, 'PBI_ResultType', 'Table');
    }
    out.push({ path: `${dir}/expressions.tmdl`, data: e.toString() });
  }

  for (const t of b.tables) {
    const w = new TmdlWriter().object(0, `table ${tmdlName(t.name)}`).prop(1, 'lineageTag', guid()).prop(1, 'dataCategory', t.isDate ? 'Time' : undefined);
    for (const ms of t.measures) {
      w.blank().description(1, ms.description).object(1, `measure ${tmdlName(ms.name)}`, ms.expression)
        .prop(2, 'formatString', ms.format).prop(2, 'displayFolder', ms.folder).prop(2, 'lineageTag', guid());
    }
    for (const c of t.cols) {
      w.blank().object(1, `column ${tmdlName(c.name)}`)
        .prop(2, 'dataType', c.dataType).prop(2, 'isHidden', !!c.hidden).prop(2, 'isKey', !!c.isKey).prop(2, 'formatString', c.format)
        .prop(2, 'dataCategory', c.dataCategory).prop(2, 'lineageTag', guid()).prop(2, 'summarizeBy', c.summarizeBy).prop(2, 'sourceColumn', c.name)
        .prop(2, 'sortByColumn', c.sortBy ? tmdlName(c.sortBy) : undefined)
        .blank().annotation(2, 'SummarizationSetBy', 'Automatic');
    }
    for (const c of t.calc) {
      w.blank().object(1, `column ${tmdlName(c.name)}`, c.expression)
        .prop(2, 'dataType', c.dataType).prop(2, 'isHidden', !!c.hidden).prop(2, 'isDataTypeInferred', true).prop(2, 'formatString', c.format).prop(2, 'lineageTag', guid())
        .prop(2, 'summarizeBy', c.formula && (c.dataType === 'double' || c.dataType === 'int64') && !isIdName(c.name) && !/^(year|month|quarter|week|day)/i.test(c.name) ? 'sum' : 'none').prop(2, 'sortByColumn', c.sortBy ? tmdlName(c.sortBy) : undefined)
        .blank().annotation(2, 'SummarizationSetBy', 'Automatic');
    }
    for (const h of t.hierarchies) {
      w.blank().object(1, `hierarchy ${tmdlName(h.name)}`).prop(2, 'lineageTag', guid());
      for (const l of h.levels) w.blank().object(2, `level ${tmdlName(l.name)}`).prop(3, 'lineageTag', guid()).prop(3, 'column', tmdlName(l.column));
    }
    w.blank().object(1, `partition ${tmdlName(t.name)} = m`).prop(2, 'mode', 'import').object(2, 'source', t.m!)
      .blank().annotation(1, 'PBI_ResultType', 'Table');
    out.push({ path: `${dir}/tables/${fileSafe(t.name)}.tmdl`, data: w.toString() });
  }

  for (const g of b.calcGroups) {
    const w = new TmdlWriter().object(0, `table ${tmdlName(g.name)}`).prop(1, 'lineageTag', guid())
      .blank().object(1, 'calculationGroup').prop(2, 'precedence', g.precedence || undefined);
    for (const it of g.items) {
      w.blank().object(2, `calculationItem ${tmdlName(it.name)}`, it.expression);
      if (it.format) w.blank().object(3, 'formatStringDefinition', `"${it.format.replace(/"/g, '""')}"`);
    }
    w.blank().object(1, `column ${tmdlName(g.column)}`).prop(2, 'dataType', 'string').prop(2, 'lineageTag', guid()).prop(2, 'summarizeBy', 'none')
      .prop(2, 'sourceColumn', 'Name').prop(2, 'sortByColumn', 'Ordinal').blank().annotation(2, 'SummarizationSetBy', 'Automatic')
      .blank().object(1, 'column Ordinal').prop(2, 'dataType', 'int64').prop(2, 'isHidden', true).prop(2, 'lineageTag', guid()).prop(2, 'summarizeBy', 'sum')
      .prop(2, 'sourceColumn', 'Ordinal').blank().annotation(2, 'SummarizationSetBy', 'Automatic');
    out.push({ path: `${dir}/tables/${fileSafe(g.name)}.tmdl`, data: w.toString() });
  }

  if (b.relationships.length) {
    const w = new TmdlWriter();
    for (const r of b.relationships) {
      w.blank().object(0, `relationship ${guid()}`)
        .prop(1, 'isActive', r.active ? undefined : 'false')
        .prop(1, 'crossFilteringBehavior', r.both || r.card === 'oneToOne' ? 'bothDirections' : undefined)
        .prop(1, 'fromCardinality', r.card === 'oneToOne' ? 'one' : undefined)
        .prop(1, 'toCardinality', r.card === 'manyToMany' ? 'many' : undefined)
        .prop(1, 'joinOnDateBehavior', r.dates ? 'datePartOnly' : undefined)
        .prop(1, 'fromColumn', tmdlColumnRef(r.from, r.fromCol))
        .prop(1, 'toColumn', tmdlColumnRef(r.to, r.toCol));
    }
    out.push({ path: `${dir}/relationships.tmdl`, data: w.toString() });
  }

  for (const r of b.roles) {
    const w = new TmdlWriter().object(0, `role ${tmdlName(r.name)}`).prop(1, 'modelPermission', 'read');
    for (const f of r.filters) w.blank().object(1, `tablePermission ${tmdlName(f.table)}`, f.expression);
    out.push({ path: `${dir}/roles/${fileSafe(r.name)}.tmdl`, data: w.toString() });
  }
  return out;
}

export const fileSafe = (n: string) => n.replace(/[\\/:*?"<>|]/g, '_');
export { daxTable, daxColumn };
