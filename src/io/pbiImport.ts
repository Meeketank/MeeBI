// Open Power BI files: a template (.pbit), a report (.pbix), a project (.pbip folder, or that folder
// zipped), or a bare model (model.bim). What comes across:
//
//  - every table with its columns, types and number formats, and its rows wherever the file carries
//    them: data typed into Power BI ("Enter data") or packed into the queries (as MeeBI's own export
//    does), #table literals, and CSV or Excel files that travel inside the package or project folder;
//  - measures (DAX) with their formats and folders, calculated columns MeeBI can work out row by row,
//    relationships (direction, cardinality, active or not), Sort by column, Summarize by, the date table;
//  - every report page with its visuals: type, position, title, the real fields on each axis (columns,
//    measures, Sum / Average / Count of a column, date levels), sort order, Top N and text boxes.
//
// A .pbix keeps its data in a compressed store only Power BI can read (VertiPaq), and many models load
// their rows from a database or a file on someone's computer. Those tables come across with their
// columns and no rows, and the import report says where each one loads from.

import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { inflateSync } from 'fflate';
import { checkArchive } from '../security/limits';
import { loadPbixXpress } from './pbixXpress';
import { readPbixModel, type PbixTable, type PbixValue } from './pbixData';
import { createWorkbook, addSheet, createTable, uniqueName, sanitizeTableName } from '../engine/workbook';
import { newId } from '../engine/address';
import { dateToSerial } from '../engine/values';
import { parseCsvText } from './csv';
import { tmdlToTmsl } from './tmdlRead';
import { ReportBuilder, type CompatReport } from './compat';
import type { Workbook, Table, Measure, Relationship, Report, ReportPage, Visual, VisualType, FieldRef, Raw, Agg, DateLevel, ColumnDataType, ColumnSummarize } from '../engine/types';

/** The files of a Power BI package or project folder, by path (forward slashes). */
export type PbiFiles = Map<string, () => Promise<Uint8Array>>;
type Progress = (done: number, stage: string) => void;

export interface PbiImport { wb: Workbook; report: CompatReport; rows: number; tablesWithoutRows: string[] }

// ─────────────────────────────────────────────────────────────────────────────
// Reading the package
// ─────────────────────────────────────────────────────────────────────────────

/** Text of a Power BI part: UTF-16 (with or without a byte order mark) or UTF-8. */
export function decodePbiText(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return new TextDecoder('utf-8').decode(bytes.subarray(3));
  let zeroes = 0;
  const n = Math.min(bytes.length, 200);
  for (let i = 1; i < n; i += 2) if (bytes[i] === 0) zeroes++;
  if (n > 4 && zeroes > n / 4 * 0.8) return new TextDecoder('utf-16le').decode(bytes);
  return new TextDecoder('utf-8').decode(bytes);
}

/** The files of a zip archive (a .pbix, .pbit or a zipped .pbip folder). */
export async function filesFromZip(buf: ArrayBuffer | Uint8Array): Promise<PbiFiles> {
  checkArchive(buf);
  const zip = await JSZip.loadAsync(buf);
  const out: PbiFiles = new Map();
  zip.forEach((path, f) => { if (!f.dir) out.set(path.replace(/\\/g, '/'), () => f.async('uint8array')); });
  return out;
}

/** The files a person picked as a folder (input webkitdirectory, or dropped). */
export function filesFromList(files: { path: string; file: Blob }[]): PbiFiles {
  const out: PbiFiles = new Map();
  for (const f of files) out.set(f.path.replace(/\\/g, '/').replace(/^\/+/, ''), async () => new Uint8Array(await f.file.arrayBuffer()));
  return out;
}

/** Does this set of files hold a Power BI model or report? */
export function looksLikePowerBi(paths: Iterable<string>): boolean {
  for (const p of paths) if (/(^|\/)(DataModelSchema|DataModel|Report\/Layout|model\.bim|[^/]+\.tmdl|report\.json|visual\.json|[^/]+\.pbip)$/i.test(p)) return true;
  return false;
}

const base = (p: string) => p.split('/').pop() ?? p;

// ─────────────────────────────────────────────────────────────────────────────
// The model (TMSL: DataModelSchema, model.bim, or TMDL read into the same shape)
// ─────────────────────────────────────────────────────────────────────────────

interface TmslColumn { name: string; dataType?: string; type?: string; sourceColumn?: string; expression?: string | string[]; formatString?: string; summarizeBy?: string; isHidden?: boolean; isKey?: boolean; sortByColumn?: string; displayFolder?: string }
interface TmslMeasure { name: string; expression?: string | string[]; formatString?: string; displayFolder?: string; description?: string }
interface TmslTable { name: string; dataCategory?: string; isHidden?: boolean; isPrivate?: boolean; columns?: TmslColumn[]; measures?: TmslMeasure[]; partitions?: { source?: { type?: string; expression?: string | string[] } }[]; hierarchies?: { name: string; levels?: { name: string; column: string }[] }[]; calculationGroup?: unknown }
interface TmslRel { fromTable: string; fromColumn: string; toTable: string; toColumn: string; isActive?: boolean; crossFilteringBehavior?: string; fromCardinality?: string; toCardinality?: string }
interface TmslModel { tables: TmslTable[]; relationships: TmslRel[]; expressions: { name: string; expression?: string | string[] }[] }

const joinExpr = (e: string | string[] | undefined) => (Array.isArray(e) ? e.join('\n') : e ?? '');

async function readModel(files: PbiFiles): Promise<{ model: TmslModel; from: string; decoded?: Map<string, PbixTable>; notes?: string[] } | null> {
  const get = async (p: string) => decodePbiText(await files.get(p)!());
  const paths = [...files.keys()];
  const asModel = (j: { model?: Partial<TmslModel> } & Partial<TmslModel>): TmslModel => {
    const m = j.model ?? j;
    return { tables: m.tables ?? [], relationships: m.relationships ?? [], expressions: m.expressions ?? [] };
  };
  const schema = paths.find(p => /(^|\/)DataModelSchema$/i.test(p));
  if (schema) return { model: asModel(JSON.parse((await get(schema)).replace(/^﻿/, ''))), from: 'DataModelSchema' };
  const bim = paths.find(p => /(^|\/)model\.bim$/i.test(p));
  if (bim) return { model: asModel(JSON.parse((await get(bim)).replace(/^﻿/, ''))), from: 'model.bim' };
  const tmdl = paths.filter(p => /\.tmdl$/i.test(p) && !/\/cultures\//i.test(p));
  if (tmdl.length) return { model: asModel(tmdlToTmsl(await Promise.all(tmdl.map(get))) as never), from: 'TMDL' };
  // a .pbix keeps its model and its data in the compressed DataModel: unpack it and read the values themselves
  const dm = paths.find(p => /(^|\/)DataModel$/.test(p));
  if (dm) {
    try {
      if (await loadPbixXpress()) {
        const got = readPbixModel(await files.get(dm)!());
        const decoded = new Map<string, PbixTable>();
        const tables: TmslTable[] = [];
        for (const t of got.tables) {
          if (/^[HRU]\$/.test(t.name) || (!t.columns.length && !t.measures.length)) continue;
          decoded.set(t.name, t);
          tables.push({
            name: t.name, dataCategory: t.dataCategory, isHidden: t.hidden,
            columns: t.columns.filter(c => c.dataType !== 'binary').map(c => ({ name: c.name, dataType: c.dataType, formatString: c.formatString, isHidden: c.hidden, isKey: c.isKey, displayFolder: c.displayFolder })),
            measures: t.measures,
            partitions: [{ source: { type: 'pbix' } }],
          });
        }
        if (tables.length) {
          const model: TmslModel = { tables, expressions: [], relationships: got.relationships };
          return { model, from: 'DataModel', decoded, notes: got.notes };
        }
      }
    } catch (e) { console.warn('Power BI import: the data model could not be read', e); }
  }
  return null;
}

// ─────────────────────────────────────────────────────────────────────────────
// Rows from Power Query (M)
// ─────────────────────────────────────────────────────────────────────────────

/** A small reader of M literals: text, numbers, null, true/false, lists, #date and friends. */
class MReader {
  i = 0;
  constructor(readonly s: string) {}
  ws() { for (;;) { while (this.i < this.s.length && /\s/.test(this.s[this.i])) this.i++; if (this.s.startsWith('//', this.i)) { const e = this.s.indexOf('\n', this.i); this.i = e < 0 ? this.s.length : e; continue; } if (this.s.startsWith('/*', this.i)) { const e = this.s.indexOf('*/', this.i + 2); this.i = e < 0 ? this.s.length : e + 2; continue; } break; } }
  peek() { this.ws(); return this.s[this.i]; }
  value(): unknown {
    this.ws();
    const c = this.s[this.i];
    if (c === '"') { let out = ''; this.i++; while (this.i < this.s.length) { if (this.s[this.i] === '"') { if (this.s[this.i + 1] === '"') { out += '"'; this.i += 2; continue; } this.i++; break; } out += this.s[this.i++]; } return out; }
    if (c === '{') {
      this.i++; const out: unknown[] = [];
      if (this.peek() === '}') { this.i++; return out; }
      for (;;) { out.push(this.value()); const p = this.peek(); if (p === ',') { this.i++; continue; } if (p === '}') { this.i++; break; } throw new Error('list'); }
      return out;
    }
    const num = /^-?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?/i.exec(this.s.slice(this.i, this.i + 40));
    if (num) { this.i += num[0].length; return Number(num[0]); }
    const word = /^#?[A-Za-z_][A-Za-z0-9_.]*/.exec(this.s.slice(this.i, this.i + 40));
    if (word) {
      this.i += word[0].length;
      const w = word[0];
      if (w === 'null') return null;
      if (w === 'true') return true;
      if (w === 'false') return false;
      if (/^#(date|datetime|datetimezone|time|duration)$/.test(w) && this.peek() === '(') {
        this.i++; const args: number[] = [];
        while (this.peek() !== ')') { args.push(Number(this.value())); if (this.peek() === ',') this.i++; }
        this.i++;
        const [y, m, d, H = 0, M = 0, S = 0] = args;
        if (w === '#time') return (y * 3600 + m * 60 + d) / 86400;
        if (w === '#duration') return y + (m * 3600 + d * 60 + H) / 86400;
        return dateToSerial(y, m, d) + (w === '#date' ? 0 : (H * 3600 + M * 60 + S) / 86400);
      }
    }
    throw new Error('value');
  }
}

/** The string literals in an expression, joined: the base64 of packed rows is split into pieces. */
function base64In(expr: string): string | null {
  const at = expr.search(/Binary\.FromText\s*\(/);
  if (at < 0) return null;
  // the literal(s) up to the closing of Binary.FromText's first argument
  let i = expr.indexOf('(', at) + 1, depth = 0, out = '';
  for (; i < expr.length; i++) {
    const ch = expr[i];
    if (ch === '"') { const end = expr.indexOf('"', i + 1); out += expr.slice(i + 1, end); i = end; continue; }
    if (ch === '(' || ch === '{') depth++;
    else if (ch === ')' || ch === '}') { if (depth === 0) break; depth--; }
    else if (ch === ',' && depth === 0) break;
  }
  return out.replace(/\s+/g, '') || null;
}

/** MeeBI's packed blocks: `Blocks = {"..", Text.Combine({"..", ".."}), ...}`, each block's literals joined. */
function blocksIn(expr: string): string[] | null {
  const m = /(?:^|[\s,])Blocks\s*=\s*\{/.exec(expr);
  if (!m || !/List\.Transform\s*\(\s*Blocks/.test(expr)) return null;
  const out: string[] = [];
  let cur = '', depth = 0;
  for (let i = m.index + m[0].length; i < expr.length; i++) {
    const ch = expr[i];
    if (ch === '"') { const end = expr.indexOf('"', i + 1); cur += expr.slice(i + 1, end); i = end; continue; }
    if (ch === '(' || ch === '{') depth++;
    else if (ch === ')' || ch === '}') { if (depth === 0) { if (cur) out.push(cur); break; } depth--; }
    else if (ch === ',' && depth === 0) { out.push(cur); cur = ''; }
  }
  return out.length ? out.map(b => b.replace(/\s+/g, '')) : null;
}

function decodeBase64(b64: string): Uint8Array {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

/** Column names written after the packed rows: `{"a", "b"}` or `type table [a = _t, #"b c" = _t]`. */
function namesAfter(expr: string, from: number): string[] | null {
  const rest = expr.slice(from);
  const tt = /type\s+table\s*\[/.exec(rest);
  const list = /\{\s*"/.exec(rest);
  if (tt && (!list || tt.index < list.index)) {
    const body = rest.slice(tt.index + tt[0].length, rest.indexOf(']', tt.index));
    const names: string[] = [];
    const re = /(?:#"((?:[^"]|"")*)"|([A-Za-z_][A-Za-z0-9_ .]*?))\s*=/g;
    let m: RegExpExecArray | null;
    while ((m = re.exec(body))) names.push(m[1] !== undefined ? m[1].replace(/""/g, '"') : m[2].trim());
    return names.length ? names : null;
  }
  if (list) {
    try { const r = new MReader(rest); r.i = list.index; const v = r.value(); if (Array.isArray(v) && v.every(x => typeof x === 'string')) return v as string[]; } catch { /* not a list of names */ }
  }
  return null;
}

/** Renames in the later steps: Table.RenameColumns(x, {{"old", "new"}, ...}). */
function renamesIn(expr: string): Map<string, string> {
  const out = new Map<string, string>();
  const re = /Table\.RenameColumns\s*\(/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(expr))) {
    const open = expr.indexOf('{', m.index);
    if (open < 0) continue;
    try {
      const r = new MReader(expr); r.i = open;
      const v = r.value() as unknown[];
      const pairs = (Array.isArray(v[0]) ? v : [v]) as unknown[][];
      for (const p of pairs) if (typeof p[0] === 'string' && typeof p[1] === 'string') out.set(p[0], p[1]);
    } catch { /* not a literal list */ }
  }
  return out;
}

interface Rows { headers: string[]; rows: unknown[][]; how: string }

/** The rows a table's query carries or points at inside the package, when it can be read here. */
async function rowsFromM(expr: string, files: PbiFiles, params: Map<string, string>): Promise<Rows | { source: string } | null> {
  // 1. rows packed into the query (Power BI's Enter data, MeeBI's export); a big table in blocks
  const blocks = blocksIn(expr);
  if (blocks && /Json\.Document/.test(expr)) {
    const rows: unknown[][] = [];
    for (const b of blocks) {
      const data = JSON.parse(new TextDecoder().decode(inflateSync(decodeBase64(b)))) as unknown[][];
      for (const r of data) rows.push(r);
    }
    const renames = renamesIn(expr);
    const names = namesAfter(expr, expr.search(/Binary\.FromText\s*\(\s*_/)) ?? [];
    return { headers: names.map(n => renames.get(n) ?? n), rows, how: 'packed into the query' };
  }
  const b64 = base64In(expr);
  if (b64 && /Binary\.Decompress|Json\.Document|Csv\.Document/.test(expr)) {
    let bytes = decodeBase64(b64);
    if (/Compression\.Deflate/.test(expr)) bytes = inflateSync(bytes);
    else if (/Compression\.GZip/.test(expr)) { const { gunzipSync } = await import('fflate'); bytes = gunzipSync(bytes); }
    const text = new TextDecoder().decode(bytes);
    const after = expr.indexOf(b64.slice(-20)) + 20;
    const renames = renamesIn(expr);
    if (/Json\.Document/.test(expr)) {
      const data = JSON.parse(text) as unknown[];
      const rows = data.map(r => (Array.isArray(r) ? r : r && typeof r === 'object' ? Object.values(r) : [r]));
      const keys = data.length && data[0] && typeof data[0] === 'object' && !Array.isArray(data[0]) ? Object.keys(data[0] as object) : null;
      const names = keys ?? namesAfter(expr, after) ?? [];
      return { headers: names.map(n => renames.get(n) ?? n), rows, how: 'packed into the query' };
    }
    const grid = parseCsvText(text);
    const promote = /PromoteHeaders/.test(expr);
    const names = promote ? grid[0] ?? [] : namesAfter(expr, after) ?? (grid[0] ?? []).map((_, i) => `Column${i + 1}`);
    return { headers: names.map(n => renames.get(n) ?? n), rows: promote ? grid.slice(1) : grid, how: 'packed into the query' };
  }
  // 2. a #table literal
  const lit = /#table\s*\(/.exec(expr);
  if (lit) {
    try {
      const r = new MReader(expr); r.i = lit.index + lit[0].length;
      let headers: string[];
      if (r.peek() === '{') headers = r.value() as string[];
      else { // type table [a = text, b = number]
        const close = expr.indexOf(']', r.i);
        headers = [...expr.slice(r.i, close).matchAll(/(?:#"((?:[^"]|"")*)"|([A-Za-z_][A-Za-z0-9_]*))\s*=/g)].map(m => (m[1] ?? m[2]).replace(/""/g, '"'));
        r.i = close + 1;
      }
      if (r.peek() === ',') r.i++;
      const rows = r.value() as unknown[][];
      const renames = renamesIn(expr);
      return { headers: headers.map(n => renames.get(n) ?? n), rows, how: 'written into the query' };
    } catch { /* not a literal: fall through */ }
  }
  // 3. a CSV or Excel file: read it when the package or folder has a file of that name
  const fileRef = /File\.Contents\s*\(([^)]*)\)/.exec(expr);
  if (fileRef) {
    let ref = fileRef[1];
    for (const [k, v] of params) ref = ref.split(k).join(`"${v}"`);
    const lits = [...ref.matchAll(/"((?:[^"]|"")*)"/g)].map(m => m[1].replace(/""/g, '"')).join('');
    const want = base(lits.replace(/\\/g, '/')).toLowerCase();
    const hit = [...files.keys()].find(p => base(p).toLowerCase() === want);
    if (!hit) return { source: lits || 'a file' };
    const bytes = await files.get(hit)!();
    const renames = renamesIn(expr);
    if (/Csv\.Document/.test(expr) || /\.(csv|txt|tsv)$/i.test(want)) {
      const delim = /Delimiter\s*=\s*"((?:[^"]|"")*)"/.exec(expr)?.[1] ?? (/\.tsv$/i.test(want) ? '\t' : undefined);
      const grid = parseCsvText(new TextDecoder().decode(bytes), delim === '#(tab)' ? '\t' : delim);
      const promote = /PromoteHeaders/.test(expr);
      const headers = promote ? grid[0] ?? [] : (grid[0] ?? []).map((_, i) => `Column${i + 1}`);
      return { headers: headers.map(h => renames.get(h) ?? h), rows: promote ? grid.slice(1) : grid, how: `read from ${base(hit)}` };
    }
    if (/Excel\.Workbook/.test(expr)) {
      const book = XLSX.read(bytes, { type: 'array', cellDates: false });
      const item = /Item\s*=\s*"((?:[^"]|"")*)"/.exec(expr)?.[1];
      const sheetName = (item && book.SheetNames.find(n => n.toLowerCase() === item.toLowerCase())) ?? book.SheetNames[0];
      const grid = XLSX.utils.sheet_to_json<unknown[]>(book.Sheets[sheetName], { header: 1, raw: true, defval: null });
      const headers = (grid[0] ?? []).map((h, i) => (h === null || h === undefined || h === '' ? `Column${i + 1}` : String(h)));
      return { headers: headers.map(h => renames.get(h) ?? h), rows: grid.slice(1), how: `read from ${base(hit)}` };
    }
    return { source: lits };
  }
  // 4. somewhere else: a database, a web page, a SharePoint list...
  const src = /\b(Sql\.Databases?|Web\.Contents|SharePoint\.\w+|Odbc\.\w+|OData\.Feed|AnalysisServices\.\w+|Oracle\.Database|PostgreSQL\.Database|MySQL\.Database|Snowflake\.\w+|GoogleBigQuery\.\w+|Salesforce\.\w+|Dataverse\.\w+|CommonDataService\.\w+|AzureStorage\.\w+|Excel\.CurrentWorkbook|Folder\.Files)\s*\(\s*("(?:[^"]|"")*")?/.exec(expr);
  if (src) return { source: `${src[1]}${src[2] ? ` ${src[2].replace(/""/g, '"')}` : ''}` };
  return null;
}

// ─────────────────────────────────────────────────────────────────────────────
// Values
// ─────────────────────────────────────────────────────────────────────────────

const ISO = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?(?:Z|[+-]\d{2}:?\d{2})?$/;

function toDate(v: unknown): number | null {
  if (typeof v === 'number') return v;
  if (typeof v !== 'string' || !v.trim()) return null;
  const m = ISO.exec(v.trim());
  if (m) return dateToSerial(+m[1], +m[2], +m[3]) + ((+(m[4] ?? 0)) * 3600 + (+(m[5] ?? 0)) * 60 + (+(m[6] ?? 0))) / 86400;
  const t = Date.parse(v);
  if (Number.isNaN(t)) return null;
  const d = new Date(t);
  return dateToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate()) + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400;
}

type Kind = 'number' | 'date' | 'bool' | 'text';
const kindOf = (dataType: string | undefined): Kind => {
  const d = (dataType ?? '').toLowerCase();
  if (/int|double|decimal|number|currency/.test(d)) return 'number';
  if (/date|time/.test(d)) return 'date';
  if (/bool/.test(d)) return 'bool';
  return 'text';
};

function coerce(v: unknown, kind: Kind): Raw {
  if (v === null || v === undefined || v === '') return null;
  switch (kind) {
    case 'number': {
      if (typeof v === 'number') return Number.isFinite(v) ? v : null;
      if (typeof v === 'boolean') return v ? 1 : 0;
      const n = Number(String(v).replace(/,/g, ''));
      return Number.isFinite(n) ? n : String(v);
    }
    case 'date': { const d = toDate(v); return d === null ? String(v) : d; }
    case 'bool': return typeof v === 'boolean' ? v : /^(true|1|yes)$/i.test(String(v)) ? true : /^(false|0|no)$/i.test(String(v)) ? false : String(v);
    default: return typeof v === 'string' ? v : typeof v === 'number' || typeof v === 'boolean' ? String(v) : JSON.stringify(v);
  }
}

/** A Power BI format string as an Excel number format ("nn" is minutes there). */
function excelFormat(fmt: string | undefined, kind: Kind, hasTime: boolean): string | undefined {
  if (fmt) {
    if (/^General Date$/i.test(fmt)) return 'dd-mm-yyyy hh:mm';
    if (/^Short Date$/i.test(fmt)) return 'dd-mm-yyyy';
    if (/^Long Date$/i.test(fmt)) return 'dddd, d mmmm yyyy';
    if (/^(Short|Long) Time$/i.test(fmt)) return 'hh:mm';
    if (/^Percent$/i.test(fmt)) return '0.00%';
    if (/^(Currency)$/i.test(fmt)) return '#,##0.00';
    return fmt.replace(/nn/g, 'mm').replace(/#,0(?=[.;"]|$)/g, '#,##0');
  }
  if (kind === 'date') return hasTime ? 'yyyy-mm-dd hh:mm' : 'yyyy-mm-dd';
  return undefined;
}

const columnType = (dataType: string | undefined, hasTime: boolean): ColumnDataType | undefined => {
  const d = (dataType ?? '').toLowerCase();
  if (d === 'int64') return 'whole';
  if (d === 'double') return 'decimal';
  if (d === 'decimal') return 'currency';
  if (d === 'datetime') return hasTime ? 'datetime' : 'date';
  if (d === 'boolean') return 'bool';
  if (d === 'string') return 'text';
  return undefined;
};

// ─────────────────────────────────────────────────────────────────────────────
// Calculated columns
// ─────────────────────────────────────────────────────────────────────────────

/** The date-level columns MeeBI's export (and many hand-made models) add: YEAR([Date]) and the like. */
function dateLevelOf(expr: string, table: string): { column: string; level: DateLevel } | null {
  const e = expr.replace(/\s+/g, ' ').trim();
  const col = `(?:'?${table.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}'?)?\\[([^\\]]+)\\]`;
  const tests: [RegExp, DateLevel][] = [
    [new RegExp(`^YEAR\\(${col}\\)$`, 'i'), 'year'],
    [new RegExp(`^YEAR\\(${col}\\) & " Q" & QUARTER\\(${col}\\)$`, 'i'), 'quarter'],
    [new RegExp(`^"Q" & QUARTER\\(${col}\\)$`, 'i'), 'quarter'],
    [new RegExp(`^FORMAT\\(${col}, "mmm"\\)$`, 'i'), 'month'],
    [new RegExp(`^FORMAT\\(${col}, "mmmm"\\)$`, 'i'), 'month'],
    [new RegExp(`^FORMAT\\(${col}, "mmm yyyy"\\)$`, 'i'), 'yearMonth'],
    [new RegExp(`^FORMAT\\(${col}, "ddd"\\)$`, 'i'), 'weekday'],
  ];
  for (const [re, level] of tests) { const m = re.exec(e); if (m) return { column: m[1], level }; }
  return null;
}

/** Sort helpers of the date levels (MONTH([Date]), YEAR*100+MONTH): not needed in MeeBI, which sorts levels itself. */
const isDateSortHelper = (expr: string) => /^(MONTH|WEEKDAY)\([^)]*\)(, ?2\))?$|^YEAR\([^)]*\) \* 100 \+ MONTH\([^)]*\)$|^WEEKDAY\([^)]*, 2\)$/i.test(expr.replace(/\s+/g, ' ').trim());

const DAX_ONLY = /\b(RELATEDTABLE|CALCULATE|CALCULATETABLE|FILTER|ALL|ALLEXCEPT|ALLSELECTED|VALUES|SUMX|AVERAGEX|COUNTX|COUNTROWS|MINX|MAXX|EARLIER|EARLIEST|USERELATIONSHIP|SELECTEDVALUE|DISTINCTCOUNT|RANKX|TOPN|SUMMARIZE|ADDCOLUMNS|PATH\w*|USERPRINCIPALNAME|BLANK|ISBLANK|DIVIDE|SWITCH|VAR|RETURN|CONTAINSSTRING|FORMAT|DATEDIFF)\b|&&|\|\|/i;

/** The arguments of the call that opens at `open` (the index of its "("), and where it ends. */
function callArgs(s: string, open: number): { args: string[]; end: number } | null {
  const args: string[] = [];
  let depth = 0, start = open + 1, inStr: string | null = null;
  for (let i = open; i < s.length; i++) {
    const ch = s[i];
    if (inStr) { if (ch === inStr) inStr = null; continue; }
    if (ch === '"' || ch === "'") { inStr = ch; continue; }
    if (ch === '(') depth++;
    else if (ch === ')') { depth--; if (depth === 0) { args.push(s.slice(start, i).trim()); return { args, end: i + 1 }; } }
    else if (ch === ',' && depth === 1) { args.push(s.slice(start, i).trim()); start = i + 1; }
  }
  return null;
}

/** 'Order Items'[Amount] or Sales[Amount] → [table, column]. */
function colRef(s: string): [string, string] | null {
  const m = /^(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_]*))?\s*\[([^\]]+)\]$/.exec(s.trim());
  return m ? [(m[1]?.replace(/''/g, "'") ?? m[2] ?? ''), m[3]] : null;
}

interface CalcContext {
  table: string;
  columns: Set<string>;
  /** a Power BI table name → its name in MeeBI */
  meebiName: (t: string) => string | undefined;
  /** the relationship from this table to another: this table's column and the other's */
  related: (to: string) => { from: string; to: string } | undefined;
}

/**
 * A row-by-row DAX column as an Excel table formula: [@Price]*[@Units], with RELATED and LOOKUPVALUE
 * written as XLOOKUP. Null when it needs DAX that has no row-by-row equal.
 */
function daxColumnToFormula(expr: string, cx: CalcContext): string | null {
  let e = expr.trim();
  if (!e) return null;
  // lookups first, kept aside so the row references below leave their table references alone
  const kept: string[] = [];
  for (let guard = 0; guard < 20; guard++) {
    const m = /\b(RELATED|LOOKUPVALUE)\s*\(/i.exec(e);
    if (!m) break;
    const call = callArgs(e, m.index + m[0].length - 1);
    if (!call) return null;
    let out: string | null = null;
    if (/^related$/i.test(m[1]) && call.args.length === 1) {
      const r = colRef(call.args[0]);
      const rel = r && cx.related(r[0]);
      const t = r && cx.meebiName(r[0]);
      if (r && rel && t) out = `XLOOKUP([@${rel.from}],${t}[${rel.to}],${t}[${r[1]}],"")`;
    } else if (/^lookupvalue$/i.test(m[1]) && call.args.length === 3) {
      const res = colRef(call.args[0]), key = colRef(call.args[1]), mine = colRef(call.args[2]);
      const t = res && cx.meebiName(res[0]);
      const same = mine && (!mine[0] || mine[0].toLowerCase() === cx.table.toLowerCase()) && cx.columns.has(mine[1].toLowerCase());
      if (res && key && t && same && key[0].toLowerCase() === res[0].toLowerCase()) out = `XLOOKUP([@${mine![1]}],${t}[${key[1]}],${t}[${res[1]}],"")`;
    }
    if (!out) return null;
    kept.push(out);
    e = e.slice(0, m.index) + `\u0001${kept.length - 1}\u0001` + e.slice(call.end);
  }
  if (DAX_ONLY.test(e)) return null;
  let ok = true;
  e = e.replace(/(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_]*))?\[([^\]]+)\]/g, (all, qt: string | undefined, bt: string | undefined, col: string) => {
    const t = qt?.replace(/''/g, "'") ?? bt;
    if ((t && t.toLowerCase() !== cx.table.toLowerCase()) || !cx.columns.has(col.toLowerCase())) { ok = false; return all; }
    return `[@${col}]`;
  });
  if (!ok) return null;
  return '=' + e.replace(/\u0001(\d+)\u0001/g, (_m, i: string) => kept[Number(i)]).replace(/\s*([*/+\-&])\s*/g, '$1');
}

// ─────────────────────────────────────────────────────────────────────────────
// The report (legacy Report/Layout, report.json, or PBIR folders)
// ─────────────────────────────────────────────────────────────────────────────

const PBI_TO_MEEBI: Record<string, VisualType> = {
  card: 'card', cardVisual: 'card', multiRowCard: 'multiCard', clusteredBarChart: 'bar', clusteredColumnChart: 'column', barChart: 'stackedBar',
  columnChart: 'stackedColumn', hundredPercentStackedColumnChart: 'percentColumn', hundredPercentStackedBarChart: 'percentBar', lineChart: 'line',
  areaChart: 'area', stackedAreaChart: 'stackedArea', hundredPercentStackedAreaChart: 'percentArea', lineClusteredColumnComboChart: 'combo',
  lineStackedColumnComboChart: 'comboStacked', scorecard: 'goals', pieChart: 'pie', donutChart: 'donut', scatterChart: 'scatter', waterfallChart: 'waterfall',
  funnel: 'funnel', gauge: 'gauge', tableEx: 'table', table: 'table', pivotTable: 'matrix', matrix: 'matrix', slicer: 'slicer', advancedSlicerVisual: 'slicer', listSlicer: 'slicer', textSlicer: 'slicer',
  textbox: 'text', treemap: 'treemap', kpi: 'kpi', decompositionTreeVisual: 'decomposition', keyDriversVisual: 'keyInfluencers', ribbonChart: 'ribbon',
  map: 'map', filledMap: 'filledMap', shapeMap: 'filledMap', azureMap: 'map', image: 'image', basicShape: 'shape', shape: 'shape', qnaVisual: 'qa',
  pythonVisual: 'python', scriptVisual: 'rScript',
};

/** What a field in a visual points at. */
interface PField { kind: 'column' | 'measure' | 'agg' | 'level'; entity: string; prop: string; fn?: number; level?: string; hierarchy?: string; label?: string }

/* eslint-disable @typescript-eslint/no-explicit-any */
function resolveField(e: any, alias: Record<string, string>): PField | null {
  if (!e || typeof e !== 'object') return null;
  const entityOf = (x: any): string => x?.SourceRef?.Entity ?? alias[x?.SourceRef?.Source] ?? x?.SourceRef?.Source ?? '';
  if (e.Column) return { kind: 'column', entity: entityOf(e.Column.Expression), prop: e.Column.Property };
  if (e.Measure) return { kind: 'measure', entity: entityOf(e.Measure.Expression), prop: e.Measure.Property };
  if (e.Aggregation) { const inner = resolveField(e.Aggregation.Expression, alias); return inner ? { ...inner, kind: 'agg', fn: Number(e.Aggregation.Function ?? 0) } : null; }
  if (e.HierarchyLevel) {
    const h = e.HierarchyLevel.Expression?.Hierarchy;
    const level = String(e.HierarchyLevel.Level ?? '');
    const pv = h?.Expression?.PropertyVariationSource;
    if (pv) return { kind: 'level', entity: entityOf(pv.Expression), prop: pv.Property, level, hierarchy: h.Hierarchy };
    return { kind: 'level', entity: entityOf(h?.Expression), prop: '', level, hierarchy: h?.Hierarchy };
  }
  return null;
}

const literal = (v: unknown): string | undefined => {
  const s = (v as any)?.expr?.Literal?.Value;
  if (typeof s !== 'string') return undefined;
  return s.startsWith("'") && s.endsWith("'") ? s.slice(1, -1).replace(/''/g, "'") : s;
};

/** One visual as read from either report format. */
interface PVisual { type: string; x: number; y: number; width: number; height: number; z: number; title?: string; roles: Record<string, PField[]>; text?: string; topN?: number; sort?: { field: PField; dir: 'asc' | 'desc' }; hidden?: boolean }
interface PPage { name: string; width: number; height: number; visuals: PVisual[]; hidden?: boolean; ordinal: number }

function legacyVisual(vc: any): PVisual | null {
  let cfg: any = {};
  try { cfg = typeof vc.config === 'string' ? JSON.parse(vc.config) : vc.config ?? {}; } catch { return null; }
  const sv = cfg.singleVisual;
  if (!sv) return null; // a group of visuals, or something without a visual
  const q = sv.prototypeQuery ?? {};
  const alias: Record<string, string> = {};
  for (const f of q.From ?? []) alias[f.Name] = f.Entity;
  const byName = new Map<string, PField>();
  for (const s of q.Select ?? []) { const f = resolveField(s, alias); if (f) byName.set(s.Name, f); }
  const roles: Record<string, PField[]> = {};
  for (const [role, items] of Object.entries(sv.projections ?? {})) {
    roles[role] = (items as any[]).map(it => { const f = byName.get(it.queryRef); const label = sv.columnProperties?.[it.queryRef]?.displayName; return f ? { ...f, ...(label ? { label } : {}) } : null; }).filter((x): x is PField => !!x);
  }
  const pos = cfg.layouts?.[0]?.position ?? {};
  let sort: PVisual['sort'];
  const ob = q.OrderBy?.[0];
  if (ob) { const f = resolveField(ob.Expression, alias); if (f) sort = { field: f, dir: ob.Direction === 1 ? 'asc' : 'desc' }; }
  const filters = typeof vc.filters === 'string' ? vc.filters : JSON.stringify(vc.filters ?? cfg.filters ?? []);
  return {
    type: sv.visualType ?? '', x: vc.x ?? pos.x ?? 0, y: vc.y ?? pos.y ?? 0, width: vc.width ?? pos.width ?? 300, height: vc.height ?? pos.height ?? 200, z: vc.z ?? pos.z ?? 0,
    title: literal(sv.vcObjects?.title?.[0]?.properties?.text), roles, text: paragraphsText(sv.objects?.general?.[0]?.properties?.paragraphs),
    topN: /"type"\s*:\s*"TopN"|\\"type\\":\\"TopN\\"/.test(filters) ? Number(/"Top\\?"\s*:\s*(\d+)/.exec(filters)?.[1] ?? 0) || undefined : undefined,
    sort, hidden: cfg.singleVisual?.display?.mode === 'hidden' || undefined,
  };
}

function pbirVisual(j: any): PVisual | null {
  const v = j.visual;
  if (!v) return null;
  const roles: Record<string, PField[]> = {};
  for (const [role, st] of Object.entries(v.query?.queryState ?? {})) {
    roles[role] = ((st as any).projections ?? []).map((p: any) => { const f = resolveField(p.field, {}); return f ? { ...f, ...(p.displayName ? { label: p.displayName } : {}) } : null; }).filter((x: PField | null): x is PField => !!x);
  }
  let sort: PVisual['sort'];
  const ob = v.query?.sortDefinition?.sort?.[0];
  if (ob) { const f = resolveField(ob.field, {}); if (f) sort = { field: f, dir: /asc/i.test(ob.direction ?? '') ? 'asc' : 'desc' }; }
  const filters = JSON.stringify(j.filterConfig?.filters ?? []);
  const p = j.position ?? {};
  return {
    type: v.visualType ?? '', x: p.x ?? 0, y: p.y ?? 0, width: p.width ?? 300, height: p.height ?? 200, z: p.z ?? 0,
    title: literal(v.visualContainerObjects?.title?.[0]?.properties?.text) ?? literal(v.vcObjects?.title?.[0]?.properties?.text),
    roles, text: paragraphsText(v.objects?.general?.[0]?.properties?.paragraphs),
    topN: /"type":"TopN"/.test(filters) ? Number(/"Top":(\d+)/.exec(filters)?.[1] ?? 0) || undefined : undefined,
    sort, hidden: j.isHidden || undefined,
  };
}

function paragraphsText(paragraphs: any): string | undefined {
  if (!Array.isArray(paragraphs)) return undefined;
  const text = paragraphs.map((p: any) => (p.textRuns ?? []).map((r: any) => r.value ?? '').join('')).join('\n').trim();
  return text || undefined;
}

async function readReport(files: PbiFiles): Promise<PPage[] | null> {
  const paths = [...files.keys()];
  const json = async (p: string) => JSON.parse(decodePbiText(await files.get(p)!()).replace(/^﻿/, ''));
  // PBIR: definition/pages/<page>/page.json and visuals/<visual>/visual.json
  const pageFiles = paths.filter(p => /\/definition\/pages\/[^/]+\/page\.json$/i.test(p));
  if (pageFiles.length) {
    const orderFile = paths.find(p => /\/definition\/pages\/pages\.json$/i.test(p));
    const order: string[] = orderFile ? (await json(orderFile)).pageOrder ?? [] : [];
    const pages: PPage[] = [];
    for (const pf of pageFiles) {
      const pj = await json(pf);
      const dir = pf.slice(0, -'page.json'.length);
      const visuals: PVisual[] = [];
      for (const vf of paths.filter(p => p.startsWith(dir + 'visuals/') && /\/visual\.json$/i.test(p))) {
        try { const v = pbirVisual(await json(vf)); if (v) visuals.push(v); } catch { /* a damaged visual is left out */ }
      }
      const key = pj.name ?? dir.split('/').slice(-2, -1)[0];
      pages.push({ name: pj.displayName ?? key, width: pj.width ?? 1280, height: pj.height ?? 720, visuals, hidden: pj.visibility === 'HiddenInViewMode' || undefined, ordinal: order.indexOf(key) < 0 ? 1000 + pages.length : order.indexOf(key) });
    }
    return pages.sort((a, b) => a.ordinal - b.ordinal);
  }
  // legacy: Report/Layout in a .pbix/.pbit, report.json in a project
  const layout = paths.find(p => /(^|\/)Report\/Layout$/i.test(p)) ?? paths.find(p => /(^|\/)report\.json$/i.test(p) && !/\/definition\//i.test(p));
  if (!layout) return null;
  const lj = await json(layout);
  return (lj.sections ?? []).map((s: any, i: number) => {
    let cfg: any = {};
    try { cfg = typeof s.config === 'string' ? JSON.parse(s.config) : s.config ?? {}; } catch { /* no page settings */ }
    return {
      name: s.displayName ?? `Page ${i + 1}`, width: s.width ?? 1280, height: s.height ?? 720, ordinal: s.ordinal ?? i,
      hidden: cfg.visibility === 1 || undefined,
      visuals: (s.visualContainers ?? []).map(legacyVisual).filter((v: PVisual | null): v is PVisual => !!v),
    };
  }).sort((a: PPage, b: PPage) => a.ordinal - b.ordinal);
}
/* eslint-enable @typescript-eslint/no-explicit-any */

// ─────────────────────────────────────────────────────────────────────────────
// Putting the workbook together
// ─────────────────────────────────────────────────────────────────────────────

const AGG_FN: Record<number, Agg> = { 0: 'sum', 1: 'avg', 2: 'countDistinct', 3: 'min', 4: 'max', 5: 'count', 6: 'median', 7: 'stdev', 8: 'var' };
const LEVELS: Record<string, DateLevel> = { year: 'year', quarter: 'quarter', month: 'month', day: 'day' };
const SUMMARIZE: Record<string, ColumnSummarize> = { none: 'none', sum: 'sum', average: 'average', count: 'count', distinctcount: 'distinctCount', min: 'min', max: 'max' };
const PAGE_ROW = 48; // the 36 px row and 12 px gap MeeBI's own export uses

export async function importPowerBi(files: PbiFiles, name: string, onProgress?: Progress): Promise<PbiImport> {
  const rb = new ReportBuilder();
  onProgress?.(0.35, 'Reading the data model');
  const read = await readModel(files);
  onProgress?.(0.45, 'Reading the report pages');
  const pages = await readReport(files);
  if (!read && !pages) throw new Error('No Power BI data model or report was found in this file. Choose a .pbix, .pbit, a .pbip project folder (or the folder zipped), or a model.bim file.');

  let model: TmslModel = read?.model ?? { tables: [], relationships: [], expressions: [] };
  const isPbix = [...files.keys()].some(p => /(^|\/)DataModel$/.test(p)) && !read;
  if (!read && pages) {
    // a .pbix without a readable model: the tables and columns the report uses
    const tables = new Map<string, Set<string>>();
    for (const pg of pages) for (const v of pg.visuals) for (const fs of Object.values(v.roles)) for (const f of fs) {
      if (!f.entity) continue;
      const cols = tables.get(f.entity) ?? new Set<string>();
      if (f.kind !== 'measure' && f.prop) cols.add(f.prop);
      tables.set(f.entity, cols);
    }
    model = { tables: [...tables].map(([t, cols]) => ({ name: t, columns: [...cols].map(c => ({ name: c, dataType: 'string' })) })), relationships: [], expressions: [] };
  }

  // parameters (a folder path and the like) used inside the queries
  const params = new Map<string, string>();
  for (const e of model.expressions) {
    const m = /^\s*"((?:[^"]|"")*)"\s*meta\s*\[/.exec(joinExpr(e.expression));
    if (m) { params.set(`#"${e.name}"`, m[1]); if (/^[A-Za-z_]\w*$/.test(e.name)) params.set(e.name, m[1]); }
  }

  let wb: Workbook = { ...createWorkbook(name), sheets: [], tables: [], measures: [], relationships: [], reports: [] };
  const tableId = new Map<string, Table>();
  /** date-level calculated columns: "orders|order_date year" → the date column and level */
  const levelCols = new Map<string, { column: string; level: DateLevel }>();
  const measureIds = new Map<string, string>();
  const withoutRows: { table: string; source?: string }[] = [];
  const calcSkipped: string[] = [];
  let totalRows = 0, calcKept = 0;

  const skipTable = (t: TmslTable) => /^(LocalDateTable_|DateTableTemplate_)/.test(t.name) || !!t.calculationGroup;
  const tables = model.tables.filter(t => !skipTable(t) && (t.columns ?? []).some(c => c.type !== 'rowNumber'));
  const calcGroups = model.tables.filter(t => t.calculationGroup);
  // the names the tables get in MeeBI (plain identifiers), worked out as createTable does, so
  // calculated columns can name other tables before those are made
  const meebiNames = new Map<string, string>();
  { const taken: string[] = []; for (const t of tables) { const n = uniqueName(sanitizeTableName(t.name), taken); taken.push(n); meebiNames.set(t.name.toLowerCase(), n); } }
  const relatedOf = (from: string) => (to: string) => {
    const r = model.relationships.find(x => x.isActive !== false && x.fromTable.toLowerCase() === from.toLowerCase() && x.toTable.toLowerCase() === to.toLowerCase())
      ?? model.relationships.find(x => x.isActive !== false && x.toTable.toLowerCase() === from.toLowerCase() && x.fromTable.toLowerCase() === to.toLowerCase() && x.fromCardinality === 'one');
    if (!r) return undefined;
    return r.fromTable.toLowerCase() === from.toLowerCase() ? { from: r.fromColumn, to: r.toColumn } : { from: r.toColumn, to: r.fromColumn };
  };
  for (let ti = 0; ti < tables.length; ti++) {
    const t = tables[ti];
    onProgress?.(0.5 + 0.35 * (ti / Math.max(1, tables.length)), `Loading ${t.name} (${ti + 1} of ${tables.length})`);
    await new Promise(r => setTimeout(r, 0));
    const allCols = (t.columns ?? []).filter(c => c.type !== 'rowNumber' && !/^RowNumber-/.test(c.name));
    const dataCols = allCols.filter(c => c.type !== 'calculated' && c.type !== 'calculatedTableColumn');
    const calcCols = allCols.filter(c => c.type === 'calculated');
    // date levels and their sort helpers are worked out by MeeBI from the date column itself
    const formulaCols: { name: string; formula: string }[] = [];
    const known = new Set(dataCols.map(c => c.name.toLowerCase()));
    for (const c of calcCols) {
      const expr = joinExpr(c.expression);
      const lv = dateLevelOf(expr, t.name);
      if (lv && known.has(lv.column.toLowerCase())) { levelCols.set(`${t.name}|${c.name}`.toLowerCase(), lv); continue; }
      if (isDateSortHelper(expr)) continue;
      const f = daxColumnToFormula(expr, { table: t.name, columns: known, meebiName: n => meebiNames.get(n.toLowerCase()), related: relatedOf(t.name) });
      if (f) { formulaCols.push({ name: c.name, formula: f }); known.add(c.name.toLowerCase()); calcKept++; }
      else calcSkipped.push(`${t.name}[${c.name}]`);
    }

    // rows
    const partition = t.partitions?.[0]?.source;
    const kinds = dataCols.map(c => kindOf(c.dataType));
    let rows: Raw[][] = [];
    let source: string | undefined;
    const decodedTable = read?.decoded?.get(t.name);
    if (decodedTable) {
      // values read straight from the file
      const at = dataCols.map(c => decodedTable.columns.findIndex(x => x.name === c.name));
      rows = decodedTable.rows.map(src => dataCols.map((c, i) => (at[i] < 0 ? null : (src[at[i]] as PbixValue) ?? null)));
      source = decodedTable.truncated ? 'the first rows only (the table is very large)' : undefined;
    } else if (partition && (partition.type ?? 'm') === 'm') {
      try {
        const got = await rowsFromM(joinExpr(partition.expression), files, params);
        if (got && 'rows' in got) {
          const idx = dataCols.map((c, i) => {
            const want = (c.sourceColumn ?? c.name).toLowerCase();
            const at = got.headers.findIndex(h => h.toLowerCase() === want);
            if (at >= 0) return at;
            const byName = got.headers.findIndex(h => h.toLowerCase() === c.name.toLowerCase());
            return byName >= 0 ? byName : got.headers.length === dataCols.length ? i : -1;
          });
          rows = new Array(got.rows.length);
          for (let r = 0; r < got.rows.length; r++) {
            const src = got.rows[r] as unknown[];
            const row: Raw[] = new Array(dataCols.length);
            for (let c = 0; c < dataCols.length; c++) row[c] = idx[c] < 0 ? null : coerce(src[idx[c]], kinds[c]);
            rows[r] = row;
          }
        } else if (got && 'source' in got) source = got.source;
      } catch (e) {
        console.warn(`Power BI import: rows of ${t.name} could not be read`, e);
        source = 'a query MeeBI could not read';
      }
    } else if (partition?.type === 'calculated') source = `a DAX calculated table (${joinExpr(partition.expression).slice(0, 60)})`;
    if (!rows.length) withoutRows.push({ table: t.name, source });
    totalRows += rows.length;

    // the sheet and its table
    const headers = [...dataCols.map(c => c.name), ...formulaCols.map(c => c.name)];
    if (!headers.length) continue;
    const grid: Raw[][] = [headers];
    for (const r of rows) grid.push(formulaCols.length ? [...r, ...formulaCols.map(f => f.formula)] : r);
    const added = addSheet(wb, t.name.slice(0, 31), grid);
    wb = added.wb;
    const sheet = added.sheet;
    // number formats, one per column, and widths that fit the heading
    dataCols.forEach((c, ci) => {
      const hasTime = kinds[ci] === 'date' && rows.some((r, i) => i < 500 && typeof r[ci] === 'number' && (r[ci] as number) % 1 !== 0);
      const nf = excelFormat(c.formatString, kinds[ci], hasTime);
      if (nf) sheet.colStyles[ci] = { ...(sheet.colStyles[ci] ?? {}), nf };
      sheet.colWidths[ci] = Math.min(260, Math.max(80, c.name.length * 8 + 24));
    });
    sheet.freeze = { rows: 1, cols: 0 };
    const made = createTable(wb, sheet.id, { r1: 0, c1: 0, r2: Math.max(1, rows.length), c2: headers.length - 1 }, t.name);
    wb = made.wb;
    const table = made.table;
    const summarizeBy: Record<string, ColumnSummarize> = {};
    const sortBy: Record<string, string> = {};
    const columnTypes: Record<string, ColumnDataType> = {};
    const columnFolders: Record<string, string> = {};
    dataCols.forEach((c, ci) => {
      // only where it differs from what MeeBI does anyway (numbers add up, text is not summarized)
      const s = SUMMARIZE[(c.summarizeBy ?? '').toLowerCase()];
      if (s && s !== (kinds[ci] === 'number' ? 'sum' : 'none')) summarizeBy[c.name] = s;
      if (c.sortByColumn && known.has(c.sortByColumn.toLowerCase())) sortBy[c.name] = c.sortByColumn;
      const hasTime = kinds[ci] === 'date' && (sheet.colStyles[ci]?.nf ?? '').includes('h');
      const ct = columnType(c.dataType, hasTime);
      if (ct) columnTypes[c.name] = ct;
      if (c.displayFolder) columnFolders[c.name] = c.displayFolder;
    });
    const dateKey = t.dataCategory === 'Time' ? (dataCols.find(c => c.isKey) ?? dataCols.find(c => kindOf(c.dataType) === 'date')) : undefined;
    const patched: Table = {
      ...table,
      ...(Object.keys(summarizeBy).length ? { summarizeBy } : {}),
      ...(Object.keys(sortBy).length ? { sortBy } : {}),
      ...(Object.keys(columnTypes).length ? { columnTypes } : {}),
      ...(Object.keys(columnFolders).length ? { columnFolders } : {}),
      ...(dateKey ? { dateTable: { column: dateKey.name, fiscalYearStart: 1 } } : {}),
    };
    wb = { ...wb, tables: wb.tables.map(x => (x.id === table.id ? patched : x)) };
    tableId.set(t.name.toLowerCase(), patched);

    for (const m of t.measures ?? []) {
      const ms: Measure = { id: newId('ms'), name: m.name, tableId: patched.id, formula: joinExpr(m.expression).trim() || '0' };
      if (m.formatString) ms.format = excelFormat(m.formatString, 'number', false);
      if (m.displayFolder) ms.folder = m.displayFolder;
      if (m.description) ms.description = m.description;
      wb = { ...wb, measures: [...wb.measures, ms] };
      measureIds.set(`${t.name}|${m.name}`.toLowerCase(), ms.id);
      if (!measureIds.has(m.name.toLowerCase())) measureIds.set(m.name.toLowerCase(), ms.id);
    }
  }

  // MeeBI table names are plain identifiers ('Order Items' becomes Order_Items): DAX that names a table
  // the Power BI way is rewritten to the name it has here
  const renamed = [...tableId].filter(([orig, t]) => t.name.toLowerCase() !== orig);
  if (renamed.length) {
    const names = new Map(tables.map(t => [t.name.toLowerCase(), tableId.get(t.name.toLowerCase())?.name]));
    const fix = (dax: string) => dax.replace(/'((?:[^']|'')+)'|\b([A-Za-z_][A-Za-z0-9_]*)(?=\s*\[)/g, (m, quoted: string | undefined, bare: string | undefined) => {
      const n = names.get((quoted?.replace(/''/g, "'") ?? bare ?? '').toLowerCase());
      return n ?? m;
    });
    wb = { ...wb, measures: wb.measures.map(m => ({ ...m, formula: fix(m.formula) })) };
    wb = { ...wb, tables: wb.tables.map(t => { const orig = tables.find(x => tableId.get(x.name.toLowerCase())?.id === t.id)?.name; return orig && orig !== t.name ? { ...t, formerNames: [orig] } : t; }) };
    for (const [orig, t] of tableId) tableId.set(orig, wb.tables.find(x => x.id === t.id) ?? t);
  }

  // relationships
  let relKept = 0;
  const relSkipped: string[] = [];
  for (const r of model.relationships) {
    const from = tableId.get((r.fromTable ?? '').toLowerCase()), to = tableId.get((r.toTable ?? '').toLowerCase());
    if (!from || !to) { relSkipped.push(`${r.fromTable}[${r.fromColumn}] to ${r.toTable}[${r.toColumn}]`); continue; }
    // the many side is "from" in MeeBI; Power BI can write a one-to-many either way round
    const flip = r.fromCardinality === 'one' && r.toCardinality === 'many';
    const rel: Relationship = {
      id: newId('rel'),
      fromTable: flip ? to.id : from.id, fromColumn: flip ? r.toColumn : r.fromColumn,
      toTable: flip ? from.id : to.id, toColumn: flip ? r.fromColumn : r.toColumn,
      active: r.isActive !== false,
      crossFilter: r.crossFilteringBehavior === 'bothDirections' ? 'both' : 'single',
      cardinality: r.fromCardinality === 'one' && r.toCardinality === 'one' ? 'oneToOne' : r.fromCardinality === 'many' && r.toCardinality === 'many' ? 'manyToMany' : 'manyToOne',
    };
    wb = { ...wb, relationships: [...wb.relationships, rel] };
    relKept++;
  }

  // report pages
  onProgress?.(0.9, 'Rebuilding the report pages');
  let visualsKept = 0;
  const visualsSkipped: string[] = [];
  const fieldsSkipped = new Set<string>();
  const firstTable = wb.tables[0];
  const toRef = (f: PField): FieldRef | null => {
    const t = tableId.get(f.entity.toLowerCase());
    if (f.kind === 'measure') {
      const id = measureIds.get(`${f.entity}|${f.prop}`.toLowerCase()) ?? measureIds.get(f.prop.toLowerCase());
      if (id) return { measure: id, ...(f.label ? { label: f.label } : {}) };
      fieldsSkipped.add(`${f.entity}[${f.prop}]`);
      return null;
    }
    if (!t) { fieldsSkipped.add(`${f.entity}[${f.prop}]`); return null; }
    const label = f.label ? { label: f.label } : {};
    if (f.kind === 'level') {
      const lv = LEVELS[(f.level ?? '').toLowerCase()];
      if (f.prop && lv) return { table: t.id, column: f.prop, dateLevel: lv, ...label };
      // a level of a hierarchy of the model: its column
      const h = model.tables.find(x => x.name.toLowerCase() === f.entity.toLowerCase())?.hierarchies?.find(x => x.name === f.hierarchy);
      const col = h?.levels?.find(l => l.name === f.level)?.column ?? f.level ?? '';
      return col ? { table: t.id, column: col, ...label } : null;
    }
    const lv = levelCols.get(`${f.entity}|${f.prop}`.toLowerCase());
    const column = lv?.column ?? f.prop;
    const base: FieldRef = { table: t.id, column, ...(lv ? { dateLevel: lv.level } : {}), ...label };
    if (f.kind === 'agg') return { ...base, agg: AGG_FN[f.fn ?? 0] ?? 'sum' };
    return base;
  };
  const isValue = (r: FieldRef) => !!r.measure || (!!r.agg && r.agg !== 'none');

  const reportPages: ReportPage[] = [];
  for (const pg of pages ?? []) {
    const W = pg.width || 1280;
    const visuals: Visual[] = [];
    for (const pv of [...pg.visuals].sort((a, b) => a.y - b.y || a.x - b.x)) {
      const type = PBI_TO_MEEBI[pv.type] ?? null;
      const refs = (role: string) => (pv.roles[role] ?? []).map(toRef).filter((x): x is FieldRef => !!x);
      const first = (...roles: string[]) => { for (const r of roles) { const x = refs(r); if (x.length) return x; } return [] as FieldRef[]; };
      const all = Object.keys(pv.roles).flatMap(refs);
      const layout = {
        x: Math.max(0, Math.min(11, Math.round((pv.x / W) * 12))),
        y: Math.max(0, Math.round(pv.y / PAGE_ROW)),
        w: Math.max(1, Math.round(((pv.width + 12) / W) * 12)),
        h: Math.max(1, Math.round((pv.height + 12) / PAGE_ROW)),
      };
      layout.w = Math.min(layout.w, 12 - layout.x);
      const v: Visual = { id: newId('vz'), type: type ?? 'table', title: pv.title, layout, category: [], values: [], filters: [], format: { showLabels: true, showLegend: true } };
      if (pv.hidden) v.hidden = true;
      if (!type && !all.length) { visualsSkipped.push(`${pv.title ?? pv.type} (${pv.type || 'a custom visual'})`); continue; }
      if (!type) visualsSkipped.push(`${pv.title ?? pv.type} (the custom visual ${pv.type} opens as a table of its fields)`);
      switch (v.type) {
        case 'text': v.format.text = pv.text ?? pv.title ?? ''; break;
        case 'image': case 'shape': break;
        case 'card': case 'multiCard': v.values = first('Values', 'Fields', 'Data'); if (v.type === 'card' && v.values.length > 1) v.type = 'multiCard'; break;
        case 'slicer': v.category = first('Values', 'Field', 'Category').slice(0, 1); break;
        case 'table': { const fs = all.length ? first('Values', 'Rows') : []; v.category = fs.filter(r => !isValue(r)); v.values = fs.filter(isValue); break; }
        case 'matrix': v.category = first('Rows'); v.series = first('Columns')[0]; v.values = first('Values'); break;
        case 'scatter': v.category = [...refs('Category'), ...refs('Details')].slice(0, 1); v.values = first('X').slice(0, 1); v.secondary = first('Y').slice(0, 1); v.size = refs('Size')[0]; v.series = first('Series', 'Legend')[0]; v.play = refs('Play')[0]; break;
        case 'gauge': v.values = first('Y', 'Value', 'Values').slice(0, 1); v.secondary = first('TargetValue', 'MaxValue'); break;
        case 'kpi': v.values = first('Indicator'); v.category = first('TrendLine'); v.secondary = first('Goal'); break;
        case 'combo': case 'comboStacked': v.category = first('Category'); v.values = first('Y'); v.secondary = first('Y2'); v.series = first('Series')[0]; break;
        case 'decomposition': case 'keyInfluencers': v.values = first('Analyze', 'Target').slice(0, 1); v.category = first('ExplainBy'); break;
        case 'map': case 'filledMap': v.category = first('Location', 'Category').slice(0, 1); v.values = first('Size', 'Y', 'Values').slice(0, 1); v.series = first('Series', 'Legend')[0]; if (refs('Latitude').length && refs('Longitude').length) v.secondary = [refs('Latitude')[0], refs('Longitude')[0]]; break;
        case 'treemap': v.category = first('Group', 'Category'); v.values = first('Values', 'Y'); v.series = first('Details')[0]; break;
        case 'python': case 'rScript': v.category = all.filter(r => !isValue(r)); v.values = all.filter(isValue); break;
        default: {
          if (!type) { v.category = all.filter(r => !isValue(r)); v.values = all.filter(isValue); break; }
          v.category = first('Category', 'Axis', 'Rows');
          v.values = first('Y', 'Values');
          v.series = first('Series', 'Legend', 'Breakdown')[0];
          const tips = refs('Tooltips');
          if (tips.length) v.tooltips = tips;
          const mult = refs('SmallMultiples')[0];
          if (mult) v.multiples = mult;
        }
      }
      if (pv.topN) v.topN = pv.topN;
      if (pv.sort) { const s = toRef(pv.sort.field); if (s) v.sort = { by: isValue(s) ? 'value' : 'category', dir: pv.sort.dir }; }
      if (!v.title && v.type !== 'text') {
        const label = (r: FieldRef | undefined) => (r?.measure ? wb.measures.find(m => m.id === r.measure)?.name : r?.column) ?? '';
        v.title = v.values.length && v.category.length ? `${label(v.values[0])} by ${label(v.category[0])}` : label(v.values[0] ?? v.category[0]) || undefined;
      }
      const needsFields = !['text', 'image', 'shape'].includes(v.type);
      if (needsFields && !v.values.length && !v.category.length) { visualsSkipped.push(`${pv.title ?? pv.type} (its fields are not in the model)`); continue; }
      visuals.push(v);
      visualsKept++;
    }
    reportPages.push({ id: newId('pg'), name: pg.name, visuals, filters: [], ...(pg.hidden ? { hidden: true } : {}) });
  }
  if (!reportPages.length && firstTable) {
    // no report in the file (a model.bim, say): one overview page of the first table
    reportPages.push({ id: newId('pg'), name: 'Overview', visuals: [], filters: [] });
  }
  if (reportPages.length) {
    const rep: Report = { id: newId('rp'), name: 'Report', pages: reportPages };
    wb = { ...wb, reports: [rep] };
  }

  // the import report
  const dataTables = wb.tables.length;
  rb.add('tables', 'preserved', 'Tables and columns', { count: dataTables, detail: `${totalRows.toLocaleString()} rows in all.` });
  const withRows = wb.tables.filter(t => !withoutRows.some(w => w.table.toLowerCase() === t.name.toLowerCase()));
  if (withRows.length) rb.add('data', 'preserved', 'Rows of data', { count: totalRows, where: withRows.map(t => t.name) });
  if (read?.notes?.length) rb.add('sources', 'unsupported', 'Some columns could not be read from the file', { detail: read.notes.slice(0, 8).join('; '), where: read.notes.slice(0, 8) });
  for (const w of withoutRows) {
    rb.add('sources', 'unsupported', isPbix ? 'Data stored in the Power BI file' : 'Data that loads from outside the file', {
      detail: isPbix
        ? 'The data in this file could not be unpacked here. In Power BI Desktop use File > Export > Power BI template, or export each table to CSV (in Data view, right-click the table > Copy table) and open that in MeeBI. The report pages and fields are kept.'
        : w.source ? `Loads from ${w.source}. Connect to it with Get data and load it into this table, or open the data file in MeeBI.` : 'This table has no rows in the file.',
      where: [w.table],
    });
  }
  rb.add('relationships', 'preserved', 'Relationships', { count: relKept });
  if (relSkipped.length) rb.add('relationships', 'skipped', 'Relationships to tables that are not in the file', { count: relSkipped.length, where: relSkipped });
  rb.add('formulas', 'preserved', 'Measures (DAX)', { count: wb.measures.length });
  if (levelCols.size) rb.add('formulas', 'changed', 'Year, quarter and month columns', { count: levelCols.size, detail: 'Charts use MeeBI\'s own date levels of the date column instead.' });
  if (calcKept) rb.add('formulas', 'changed', 'Calculated columns', { count: calcKept, detail: 'Written as table formulas, worked out row by row.' });
  if (calcSkipped.length) rb.add('formulas', 'unsupported', 'Calculated columns that need DAX', { count: calcSkipped.length, where: calcSkipped, detail: 'Add them again in MeeBI with New column (Modeling tab).' });
  if (calcGroups.length) rb.add('formulas', 'skipped', 'Calculation groups', { count: calcGroups.length, where: calcGroups.map(c => c.name) });
  rb.add('charts', 'preserved', 'Report pages', { count: reportPages.length });
  rb.add('charts', 'preserved', 'Visuals with their fields, positions and titles', { count: visualsKept });
  if (visualsSkipped.length) rb.add('charts', 'changed', 'Visuals MeeBI has no match for', { count: visualsSkipped.length, where: visualsSkipped });
  if (fieldsSkipped.size) rb.add('charts', 'skipped', 'Fields that are not in the model', { count: fieldsSkipped.size, where: [...fieldsSkipped] });
  rb.add('charts', 'skipped', 'Report filters, bookmarks and themes', { detail: 'Add filters again in the Filters pane.' });
  const format = [...files.keys()].some(p => /\.pbip$/i.test(p) || /\.tmdl$/i.test(p) || /definition\/pages\//.test(p)) ? 'pbip' : isPbix ? 'pbix' : 'pbit';
  const report = rb.build(name, format, wb.sheets.length);
  wb = { ...wb, importReports: [report] };
  onProgress?.(1, 'Ready');
  return { wb, report, rows: totalRows, tablesWithoutRows: withoutRows.map(w => w.table) };
}
