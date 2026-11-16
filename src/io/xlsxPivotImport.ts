// Excel PivotTables read from an .xlsx into placed MeeBI pivots.
//
// Each pivotTable part of a sheet is read with its pivot cache definition: the source range (or
// table / defined name), the cache fields, and the pivot's rows, columns, values (with their
// function and Show Values As), report filters and hidden items, its layout form, subtotals and
// grand totals. When the workbook is put together (placeImportedPivots) the source range becomes
// a table if it is not one already, the same way Insert > PivotTable does, and the pivot is placed
// where it sat in Excel, so it is drawn again from its source. A pivot whose source cannot be
// found (another workbook, an OLAP connection, a missing sheet) is not made into a pivot: the
// cells Excel saved for it stay on the sheet as plain values.

import type { Agg, DateLevel, FieldRef, PivotDef, PivotShowAs, Range, ShowAsKind, VisualFilter, Workbook } from '../engine/types';
import { parseRange, newId, rangesIntersect } from '../engine/address';
import { createTable, getRaw } from '../engine/workbook';
import { dateToSerial } from '../engine/values';
import { BLANK_KEY } from '../engine/model';

/** A row, column or filter field of an imported pivot, by its source column name. */
export interface ImportedPivotField { column: string; dateLevel?: DateLevel }

export interface ImportedPivot {
  name: string;
  /** the sheet it sits on (its imported name) */
  sheetName: string;
  /** the table area (Excel's location ref, without the report filters above it) */
  location: Range;
  /** rows above the location taken by report filters and the blank row under them */
  pageRows: number;
  /** where its data comes from; undefined when the source cannot be read from this file */
  source?: { sheetName: string; range: Range } | { name: string };
  /** why the source could not be used */
  why?: string;
  rows: ImportedPivotField[];
  cols: ImportedPivotField[];
  values: { column: string; agg: Agg; label?: string; showAs?: PivotShowAs; formula?: string }[];
  /** report filters first (in Excel's order), then hidden items of row and column fields */
  filters: { field: ImportedPivotField; values?: string[]; page: boolean }[];
  layout: 'compact' | 'outline' | 'tabular';
  showSubtotals: boolean;
  showRowTotals: boolean;
  showColTotals: boolean;
  /** things that could not be carried over exactly */
  notes: string[];
}

const attr = (tag: string, name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];
const unxml = (t: string) => t.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&#(\d+);/g, (_, d) => String.fromCharCode(+d)).replace(/&amp;/g, '&');
const on = (tag: string, name: string, dflt: boolean) => { const v = attr(tag, name); return v === undefined ? dflt : v === '1' || v === 'true'; };
/** The body of the first `<tag>…</tag>` (empty when it is missing or self-closing). */
const section = (xml: string, tag: string) => new RegExp(`<${tag}\\b[^>]*>([\\s\\S]*?)</${tag}>`).exec(xml)?.[1] ?? '';
/** Each `<tag …/>` or `<tag …>…</tag>` element directly in `xml`, as its opening tag and body. */
function elements(xml: string, tag: string): { head: string; body: string }[] {
  const out: { head: string; body: string }[] = [];
  const re = new RegExp(`<${tag}\\b([^>]*?)(/>|>([\\s\\S]*?)</${tag}>)`, 'g');
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml))) out.push({ head: `<${tag}${m[1]}>`, body: m[3] ?? '' });
  return out;
}

const AGG_IN: Record<string, Agg> = { sum: 'sum', count: 'count', countNums: 'count', average: 'avg', max: 'max', min: 'min' };
const SHOW_IN: Record<string, ShowAsKind> = {
  percentOfTotal: 'pctGrand', percentOfRow: 'pctRow', percentOfCol: 'pctCol', percentOfParentRow: 'pctParentRow', percentOfParentCol: 'pctParentCol',
  percentOfParent: 'pctParent', difference: 'difference', percentDiff: 'pctDifference', runTotal: 'runningTotal', rankDescending: 'rank',
};
const AGG_WORD: Record<string, string> = { sum: 'Sum', avg: 'Average', count: 'Count', min: 'Min', max: 'Max' };
const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

/** An xsd:dateTime ("2024-01-05T00:00:00") as a date serial. */
function isoSerial(s: string): number | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2}))?/.exec(s);
  if (!m) return null;
  return dateToSerial(+m[1], +m[2], +m[3]) + ((+(m[4] ?? 0)) * 3600 + (+(m[5] ?? 0)) * 60 + (+(m[6] ?? 0))) / 86400;
}

interface CacheField {
  name: string;
  /** item keys (MeeBI category keys) of its shared items, in order */
  shared: (string | null)[];
  /** a date grouping: the field it groups (itself for a real column) and by what */
  group?: { base: number; by: string; items: string[] };
  /** a calculated field's formula (it has no column behind it) */
  formula?: string;
  database: boolean;
}

/** The MeeBI key of a shared item, as keyOf would give for the same value with no date level. */
function sharedKey(kind: string, head: string): string | null {
  const v = attr(head, 'v');
  switch (kind) {
    case 'm': return BLANK_KEY;
    case 's': { const s = unxml(v ?? '').trim(); return s ? 's' + s.toLowerCase() : BLANK_KEY; }
    case 'n': return v === undefined ? null : 'n' + Number(v);
    case 'b': return 'b' + (v === '1' || v === 'true');
    case 'e': return 'e:' + unxml(v ?? '#N/A');
    case 'd': { const n = v ? isoSerial(v) : null; return n === null ? null : 'n' + n; }
    default: return null;
  }
}

function parseCache(xml: string): { fields: CacheField[]; source?: { name: string } | { sheetName: string; ref: string }; why?: string } {
  const src = /<cacheSource\b[^>]*>/.exec(xml)?.[0] ?? '';
  const ws = /<worksheetSource\b[^>]*>/.exec(xml)?.[0];
  let source: { sheetName: string; ref: string } | { name: string } | undefined;
  let why: string | undefined;
  const type = attr(src, 'type') ?? 'worksheet';
  if (type !== 'worksheet') why = type === 'external' ? 'it reads from a data connection' : type === 'consolidation' ? 'it consolidates several ranges' : `its source is of type ${type}`;
  else if (!ws) why = 'its source range is missing';
  else if (attr(ws, 'r:id')) why = 'its source is in another workbook';
  else if (attr(ws, 'name')) source = { name: unxml(attr(ws, 'name')!) };
  else if (attr(ws, 'ref') && attr(ws, 'sheet')) source = { sheetName: unxml(attr(ws, 'sheet')!), ref: attr(ws, 'ref')! };
  else why = 'its source range is missing';
  const fields: CacheField[] = elements(section(xml, 'cacheFields'), 'cacheField').map(({ head, body }) => {
    const shared: (string | null)[] = [];
    const sh = /<sharedItems\b[^>]*>([\s\S]*?)<\/sharedItems>/.exec(body)?.[1] ?? '';
    for (const m of sh.matchAll(/<(s|n|d|b|e|m)\b([^>]*?)(?:\/>|>[\s\S]*?<\/\1>)/g)) shared.push(sharedKey(m[1], m[0]));
    const fg = /<fieldGroup\b[^>]*>/.exec(body)?.[0];
    const rp = /<rangePr\b[^>]*>/.exec(body)?.[0];
    const gi = /<groupItems\b[^>]*>([\s\S]*?)<\/groupItems>/.exec(body)?.[1] ?? '';
    const items = [...gi.matchAll(/<s\b[^>]*\bv="([^"]*)"/g)].map(m => unxml(m[1]));
    const database = attr(head, 'databaseField') !== '0';
    return {
      name: unxml(attr(head, 'name') ?? ''),
      shared,
      database,
      formula: attr(head, 'formula') !== undefined ? unxml(attr(head, 'formula')!) : undefined,
      group: fg && rp ? { base: +(attr(fg, 'base') ?? -1), by: attr(rp, 'groupBy') ?? 'range', items } : undefined,
    };
  });
  // a grouping field with no base of its own groups itself
  fields.forEach((f, i) => { if (f.group && f.group.base < 0) f.group.base = i; });
  return { fields, source, why };
}

const LEVEL_OF: Record<string, DateLevel> = { years: 'year', quarters: 'quarter', months: 'month', days: 'day' };

/** Read the PivotTables on one sheet. `text` reads a part of the package; `sheetName` maps a sheet name in the file to its imported name. */
export function readSheetPivots(
  text: (path: string) => string | null,
  sheetPath: string,
  sheetXml: string,
  sheetRels: Record<string, string>,
  hostSheet: string,
  sheetName: (orig: string) => string | undefined,
  resolve: (base: string, target: string) => string,
): ImportedPivot[] {
  const out: ImportedPivot[] = [];
  const relsOf = (path: string) => {
    const xml = text(path.replace(/([^/]+)$/, '_rels/$1.rels'));
    const m: Record<string, string> = {};
    for (const r of xml?.match(/<Relationship\b[^>]*>/g) ?? []) { const id = attr(r, 'Id'), t = attr(r, 'Target'), ty = attr(r, 'Type'); if (id && t) m[id] = t; if (ty && t) m['type:' + ty.split('/').pop()] = t; }
    return m;
  };
  // pivot tables are linked from the sheet's rels (the sheet XML itself does not list them)
  const ptTargets = Object.entries(sheetRels).filter(([, t]) => /pivotTable\d*\.xml$/i.test(t)).map(([, t]) => t);
  void sheetXml;
  for (const target of ptTargets) {
    const ptPath = resolve(sheetPath, target);
    const pt = text(ptPath);
    if (!pt) continue;
    const head = /<pivotTableDefinition\b[^>]*>/.exec(pt)?.[0] ?? '';
    const loc = /<location\b[^>]*>/.exec(pt)?.[0];
    const location = loc ? parseRange(attr(loc, 'ref') ?? '') : null;
    if (!location) continue;
    const cacheTarget = relsOf(ptPath)['type:pivotCacheDefinition'];
    const cacheXml = cacheTarget ? text(resolve(ptPath, cacheTarget)) : null;
    const notes: string[] = [];
    const cache = cacheXml ? parseCache(cacheXml) : { fields: [] as CacheField[], why: 'its pivot cache is missing' };
    const fields = cache.fields;
    const pf = elements(section(pt, 'pivotFields'), 'pivotField');
    const fieldList = (tag: string) => [...section(pt, tag).matchAll(/<field\b[^>]*\bx="(-?\d+)"/g)].map(m => +m[1]);
    const rowIdx = fieldList('rowFields').filter(x => x >= 0), colIdx = fieldList('colFields').filter(x => x >= 0);
    const pages = elements(section(pt, 'pageFields'), 'pageField').map(p => ({ fld: +(attr(p.head, 'fld') ?? -1), item: attr(p.head, 'item') }));

    // a cache field as a column name and date level
    const asField = (i: number): ImportedPivotField | null => {
      const cf = fields[i];
      if (!cf) return null;
      if (cf.formula) return null;
      if (cf.group) {
        const base = fields[cf.group.base];
        const level = LEVEL_OF[cf.group.by];
        if (!base) return null;
        if (!level) notes.push(`${cf.name} is grouped by ${cf.group.by}, which MeeBI shows ungrouped`);
        return { column: base.name, ...(level ? { dateLevel: level } : {}) };
      }
      return cf.database ? { column: cf.name } : null;
    };
    // Excel lists a year-and-month grouping as two fields (Years, then the months); MeeBI has one level for it
    const axis = (idx: number[]): { f: ImportedPivotField; src: number[] }[] | null => {
      const list: { f: ImportedPivotField; src: number[] }[] = [];
      for (const i of idx) {
        const f = asField(i);
        if (!f) return null;
        const prev = list[list.length - 1];
        if (prev && prev.f.column === f.column && prev.f.dateLevel === 'year' && (f.dateLevel === 'month' || f.dateLevel === 'quarter')) {
          prev.f = { column: f.column, dateLevel: f.dateLevel === 'month' ? 'yearMonth' : 'quarter' };
          prev.src.push(i);
          continue;
        }
        list.push({ f, src: [i] });
      }
      return list;
    };
    const rows = axis(rowIdx), cols = axis(colIdx);
    const name = unxml(attr(head, 'name') ?? 'PivotTable');
    const pageRows = pages.length ? +(attr(loc!, 'rowPageCount') ?? pages.length) + 1 : 0;
    const base: ImportedPivot = {
      name, sheetName: hostSheet, location, pageRows, rows: [], cols: [], values: [], filters: [], notes,
      layout: 'compact', showSubtotals: true, showRowTotals: on(head, 'rowGrandTotals', true), showColTotals: on(head, 'colGrandTotals', true),
    };
    if (cache.why) { out.push({ ...base, why: cache.why }); continue; }
    if (!rows || !cols) { out.push({ ...base, why: 'it uses a calculated field on its rows or columns' }); continue; }
    base.rows = rows.map(x => x.f);
    base.cols = cols.map(x => x.f);

    // the source (a sheet range is resolved to the imported sheet's name now; a name later, with the tables)
    const s = cache.source!;
    if ('name' in s) base.source = s;
    else {
      const sn = sheetName(s.sheetName), rg = parseRange(s.ref.replace(/\$/g, ''));
      if (!sn || !rg) { out.push({ ...base, why: `its source sheet ${s.sheetName} is not in this file` }); continue; }
      base.source = { sheetName: sn, range: rg };
    }

    // layout form, from the first row field (Excel keeps it per field), else the pivot itself
    const firstRow = rowIdx.length ? pf[rowIdx[0]]?.head : undefined;
    const compact = firstRow ? on(firstRow, 'compact', true) && on(head, 'compact', true) : on(head, 'compact', true);
    const outline = firstRow ? on(firstRow, 'outline', true) : on(head, 'outline', false);
    base.layout = compact && outline ? 'compact' : outline ? 'outline' : 'tabular';
    // subtotals: on when any row field above the last one keeps its automatic subtotal
    const outer = rowIdx.slice(0, -1).map(i => pf[i]?.head ?? '');
    if (outer.length) base.showSubtotals = outer.some(h => on(h, 'defaultSubtotal', true));
    else if (rowIdx.length) base.showSubtotals = on(pf[rowIdx[0]]?.head ?? '', 'defaultSubtotal', true);

    // item keys of a pivot field's items (x indexes into the cache field's shared or group items)
    const itemKeys = (fi: number, f: ImportedPivotField): { keys: (string | null | undefined)[]; hidden: Set<number> } | null => {
      const p = pf[fi];
      const cf = fields[fi];
      if (!p || !cf) return null;
      const items = elements(section(p.body, 'items') || p.body, 'item').filter(it => !attr(it.head, 't') || attr(it.head, 't') === 'data');
      const hidden = new Set<number>();
      const keys: (string | null | undefined)[] = [];
      items.forEach((it, k) => {
        const x = +(attr(it.head, 'x') ?? k);
        if (on(it.head, 'h', false)) hidden.add(keys.length);
        if (cf.group) {
          const label = cf.group.items[x] ?? '';
          if (/^[<>]/.test(label)) keys.push(null);
          else if (f.dateLevel === 'year' && /^\d{4}$/.test(label)) keys.push('y' + label);
          else if (f.dateLevel === 'month' && MONTHS.includes(label.slice(0, 3).toLowerCase())) keys.push('m' + (MONTHS.indexOf(label.slice(0, 3).toLowerCase()) + 1));
          else keys.push(undefined);
        } else {
          let key = cf.shared[x] ?? null;
          if (key && f.dateLevel === 'day' && key[0] === 'n') key = 'd' + Math.floor(+key.slice(1));
          keys.push(key);
        }
      });
      return { keys, hidden };
    };
    const kept = (fi: number, f: ImportedPivotField): string[] | undefined | 'unknown' => {
      const ik = itemKeys(fi, f);
      if (!ik || !ik.hidden.size) return undefined;
      const keep: string[] = [];
      for (let k = 0; k < ik.keys.length; k++) {
        const key = ik.keys[k];
        if (key === undefined) return 'unknown';
        if (!ik.hidden.has(k) && key !== null) keep.push(key);
      }
      return keep;
    };

    // report filters
    for (const pg of pages) {
      const f = asField(pg.fld);
      if (!f) { notes.push('a report filter on a calculated field was left out'); continue; }
      let values: string[] | undefined;
      if (pg.item !== undefined) {
        const ik = itemKeys(pg.fld, f);
        const key = ik?.keys[+pg.item];
        if (key) values = [key];
        else notes.push(`the item picked in the ${f.column} filter could not be read`);
      } else {
        const k = kept(pg.fld, f);
        if (k === 'unknown') notes.push(`the items picked in the ${f.column} filter could not be read`);
        else values = k;
      }
      base.filters.push({ field: f, values, page: true });
    }
    // hidden items of row and column fields
    for (const { f, src } of [...rows, ...cols]) {
      if (f.dateLevel === 'yearMonth' || f.dateLevel === 'quarter') continue;
      const k = kept(src[src.length - 1], f);
      if (k === 'unknown') { notes.push(`the items hidden in ${f.column} could not be read`); continue; }
      if (k) base.filters.push({ field: f, values: k, page: false });
    }

    // values
    for (const df of elements(section(pt, 'dataFields'), 'dataField')) {
      const fld = +(attr(df.head, 'fld') ?? -1);
      const cf = fields[fld];
      if (cf?.formula) {
        // a calculated field: its formula works on the sums of other fields, so it becomes a measure
        const label = unxml(attr(df.head, 'name') ?? '').trimEnd() || cf.name;
        base.values.push({ column: cf.name, agg: 'sum', label, formula: cf.formula.replace(/^=/, '') });
        continue;
      }
      if (!cf || !cf.database) { notes.push(`${unxml(attr(df.head, 'name') ?? 'a value')} is a calculated field, which was left out`); continue; }
      const sub = attr(df.head, 'subtotal') ?? 'sum';
      const agg = AGG_IN[sub];
      if (!agg) notes.push(`${cf.name} uses ${sub}, shown as a sum`);
      const label = unxml(attr(df.head, 'name') ?? '').trimEnd();
      const a = agg ?? 'sum';
      const v: ImportedPivot['values'][number] = { column: cf.name, agg: a };
      if (label && label !== `${AGG_WORD[a]} of ${cf.name}`) v.label = label;
      // Show Values As: Excel 2010 kinds sit in an extension on the data field
      const show = /\bpivotShowAs="([^"]+)"/.exec(df.body)?.[1] ?? attr(df.head, 'showDataAs');
      if (show && show !== 'normal') {
        const kind = SHOW_IN[show];
        if (!kind) notes.push(`${label || cf.name} is shown as ${show}, which MeeBI shows as plain numbers`);
        else {
          const sa: PivotShowAs = { kind };
          const bf = attr(df.head, 'baseField');
          if (bf !== undefined && ['pctParent', 'difference', 'pctDifference', 'runningTotal', 'rank'].includes(kind)) {
            const hit = [...rows, ...cols].find(x => x.src.includes(+bf));
            if (hit) sa.base = `${hit.f.column}|${hit.f.dateLevel ?? ''}`;
            const bi = attr(df.head, 'baseItem');
            if (kind === 'difference' || kind === 'pctDifference') {
              if (bi === '1048828') sa.item = '(previous)';
              else if (bi === '1048829') sa.item = '(next)';
              else if (bi !== undefined && hit) { const key = itemKeys(+bf, hit.f)?.keys[+bi]; if (key) sa.item = key; }
            }
          }
          v.showAs = sa;
        }
      }
      base.values.push(v);
    }
    out.push(base);
  }
  return out;
}

/** Areas the imported pivots fill (with their report filters), so table detection leaves them alone. */
export function pivotAreas(pivots: ImportedPivot[], sheetName: string): Range[] {
  return pivots.filter(p => p.sheetName === sheetName).map(p => ({ ...p.location, r1: Math.max(0, p.location.r1 - p.pageRows) }));
}

/**
 * Turn the imported pivots into placed pivots of `wb` (after its sheets and tables are in).
 * `sheetName` maps an imported sheet name to the name it got in the workbook. Returns the workbook
 * and a line for each pivot that kept its saved values only, or lost something on the way.
 */
export interface PivotOutcome { name: string; sheet: string; live: boolean; why?: string; notes: string[] }

export function placeImportedPivots(wb: Workbook, pivots: ImportedPivot[], sheetName: (n: string) => string = n => n): { wb: Workbook; warnings: string[]; outcomes: PivotOutcome[] } {
  const warnings: string[] = [];
  const outcomes: PivotOutcome[] = [];
  for (const ip of pivots) {
    const host = wb.sheets.find(s => s.name === sheetName(ip.sheetName));
    if (!host) continue;
    const keep = (why: string) => { warnings.push(`PivotTable ${ip.name} on ${host.name} keeps its saved values only: ${why}.`); outcomes.push({ name: ip.name, sheet: host.name, live: false, why, notes: [] }); };
    if (ip.why || !ip.source) { keep(ip.why ?? 'its source could not be found'); continue; }
    // the source as a sheet and range
    let src: { sheetId: string; range: Range } | undefined;
    let tableId: string | undefined;
    if ('name' in ip.source) {
      const nm = ip.source.name.toLowerCase();
      const t = wb.tables.find(x => x.name.toLowerCase() === nm);
      if (t) tableId = t.id;
      else {
        const dn = wb.names?.find(n => n.name.toLowerCase() === nm);
        const m = dn && /^'?(.+?)'?!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/i.exec(dn.ref.trim());
        const sh = m && wb.sheets.find(s => s.name.toLowerCase() === m[1].replace(/''/g, "'").toLowerCase());
        const rg = m && parseRange(m[2].replace(/\$/g, ''));
        if (sh && rg) src = { sheetId: sh.id, range: rg };
        else { keep(`its source ${ip.source.name} is not a table or range in this file`); continue; }
      }
    } else {
      const sh = wb.sheets.find(s => s.name === sheetName((ip.source as { sheetName: string }).sheetName));
      if (!sh) { keep('its source sheet is not in this file'); continue; }
      src = { sheetId: sh.id, range: ip.source.range };
    }
    if (!tableId && src) {
      const { sheetId, range } = src;
      if (range.r2 <= range.r1) { keep('its source range has no data rows'); continue; }
      const hit = wb.tables.find(t => t.sheetId === sheetId && t.headerRow === range.r1 && rangesIntersect({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, range))
        ?? wb.tables.find(t => t.sheetId === sheetId && rangesIntersect({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, range));
      if (hit) tableId = hit.id;
      else { const made = createTable(wb, sheetId, range); wb = made.wb; tableId = made.table.id; }
    }
    const table = wb.tables.find(t => t.id === tableId)!;
    const tsheet = wb.sheets.find(s => s.id === table.sheetId)!;
    const headers = new Map<string, string>();
    for (let c = table.c1; c <= table.c2; c++) { const h = getRaw(tsheet, table.headerRow, c); if (h !== null && h !== '') headers.set(String(h).trim().toLowerCase(), String(h).trim()); }
    const missing = [...ip.rows, ...ip.cols, ...ip.filters.map(f => f.field), ...ip.values.filter(v => !v.formula)].map(f => f.column).find(c => !headers.has(c.trim().toLowerCase()));
    if (missing) { keep(`its field ${missing} is not a column of ${table.name}`); continue; }
    const col = (c: string) => headers.get(c.trim().toLowerCase())!;
    const ref = (f: ImportedPivotField): FieldRef => ({ table: table.id, column: col(f.column), ...(f.dateLevel ? { dateLevel: f.dateLevel } : {}) });
    const filters: VisualFilter[] = ip.filters.map(f => ({ field: ref(f.field), ...(f.values ? { values: f.values } : {}), ...(f.page ? {} : { axis: true }) }));
    let name = ip.name;
    for (let i = 2; wb.pivots.some(p => p.name.toLowerCase() === name.toLowerCase()); i++) name = `${ip.name} (${i})`;
    const place = { sheetId: host.id, r: Math.max(0, ip.location.r1 - ip.pageRows), c: ip.location.c1 };
    const def: PivotDef = {
      id: newId('pv'), name, tableId: table.id,
      rows: ip.rows.map(ref), cols: ip.cols.map(ref),
      values: ip.values.map(v => {
        if (v.formula) {
          const formula = calcFieldToDax(v.formula, table.name, headers);
          let m = wb.measures.find(x => x.tableId === table.id && x.formula === formula);
          if (!m) {
            let mname = v.column;
            for (let i = 2; wb.measures.some(x => x.name.toLowerCase() === mname.toLowerCase()) || headers.has(mname.toLowerCase()); i++) mname = `${v.column} (${i})`;
            m = { id: newId('m'), name: mname, tableId: table.id, formula, description: `Calculated field from Excel: =${v.formula}` };
            wb = { ...wb, measures: [...wb.measures, m] };
          }
          return { measure: m.id, ...(v.label ? { label: v.label } : {}), ...(v.showAs ? { showAs: v.showAs } : {}) };
        }
        return { table: table.id, column: col(v.column), agg: v.agg, ...(v.label ? { label: v.label } : {}), ...(v.showAs ? { showAs: v.showAs } : {}) };
      }),
      filters, showRowTotals: ip.showRowTotals, showColTotals: ip.showColTotals, showSubtotals: ip.showSubtotals, valueDisplay: 'raw', layout: ip.layout,
      place,
      // the cells Excel saved for it are cleared when it is drawn again
      out: { r1: place.r, c1: place.c, r2: ip.location.r2, c2: Math.max(ip.location.c2, ip.pageRows ? place.c + 1 : place.c) },
    };
    wb = { ...wb, pivots: [...wb.pivots, def] };
    if (ip.notes.length) warnings.push(`PivotTable ${name}: ${[...new Set(ip.notes)].join('; ')}.`);
    outcomes.push({ name, sheet: host.name, live: true, notes: [...new Set(ip.notes)] });
  }
  return { wb, warnings, outcomes };
}

/**
 * An Excel calculated field as a DAX measure. Excel works the formula out on the sums of the fields
 * it names (='Unit Price'*Units is SUM of Unit Price times SUM of Units in each cell), so each
 * field becomes SUM(Table[Field]); numbers, operators and functions stay as they are.
 */
export function calcFieldToDax(formula: string, tableName: string, headers: Map<string, string>): string {
  const t = /^[A-Za-z_][\w]*$/.test(tableName) ? tableName : `'${tableName.replace(/'/g, "''")}'`;
  const field = (name: string) => { const h = headers.get(name.trim().toLowerCase()); return h ? `SUM(${t}[${h.replace(/]/g, ']]')}])` : undefined; };
  let out = '';
  for (let i = 0; i < formula.length;) {
    const ch = formula[i];
    if (ch === '"') { const j = formula.indexOf('"', i + 1); const end = j < 0 ? formula.length : j + 1; out += formula.slice(i, end); i = end; continue; }
    if (ch === "'") {
      let j = i + 1, name = '';
      while (j < formula.length) { if (formula[j] === "'" && formula[j + 1] === "'") { name += "'"; j += 2; continue; } if (formula[j] === "'") break; name += formula[j++]; }
      out += field(name) ?? `'${name}'`; i = j + 1; continue;
    }
    const m = /^[A-Za-z_\u00c0-\uffff][\w.\u00c0-\uffff]*/.exec(formula.slice(i));
    if (m) {
      let k = i + m[0].length; while (formula[k] === ' ') k++;
      const fx = formula[k] === '(';
      out += fx ? m[0] : field(m[0]) ?? m[0];
      i += m[0].length; continue;
    }
    out += ch; i++;
  }
  return out;
}
