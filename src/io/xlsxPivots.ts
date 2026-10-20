// Pivot tables as real Excel PivotTables.
//
// Each MeeBI pivot goes into the .xlsx as its own sheet holding the numbers
// MeeBI worked out, plus a pivot cache (definition and records) over the
// source table's cells and a pivotTable part with the same rows, columns,
// values and filters, so Excel shows it as a PivotTable that can be
// refreshed, pivoted and filtered. Excel rebuilds the layout when the file
// opens. A pivot Excel cannot rebuild the same way (a measure, a distinct
// count, a field from another table, a weekday grouping) keeps its numbers
// only, with a line saying why.

import type { FieldRef, PivotDef, Raw, Value, Workbook } from '../engine/types';
import { isError } from '../engine/types';
import type { Model, ColType } from '../engine/model';
import { keyOf } from '../engine/model';
import { runPivot, type PivotHeader } from '../engine/query';
import { colToLetters } from '../engine/address';
import { sanitizeSheetName } from '../engine/workbook';
import { serialToParts } from '../engine/values';
import { addRel, addOverride } from './xlsxCharts';
import { layoutPivot } from '../engine/pivotLayout';
import { baseFieldKey } from '../engine/pivotCalc';

type Zip = import('jszip');
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

export interface PivotSheetPlan {
  def: PivotDef;
  sheetName: string;
  /** rows to write on the pivot's sheet (page fields, a blank row, then the table) */
  rows: Raw[][];
  /** number format per column of the table area */
  formats: (string | undefined)[];
  /** first row of the table (0-based) and its size */
  top: number; height: number; width: number;
  /** the Excel pivot parts, or why there are none */
  native?: NativePivot;
  why?: string;
  /** a PivotTable placed on a sheet of the workbook: its numbers are already in the cells there */
  onSheet?: string;
  /** where its table (below the report filters) starts on that sheet */
  at?: { r: number; c: number };
}

interface CacheField { name: string; type: ColType; values: Value[]; shared?: Value[]; group?: 'years' | 'quarters' | 'months'; par?: number; extra?: { base: number; group: 'years' } }
interface NativePivot { sourceSheet: string; ref: string; fields: CacheField[]; rowCount: number; xml: (cacheId: number, name: string, loc: string) => string }

const AGG_OUT: Record<string, string> = { sum: 'sum', avg: 'average', count: 'count', min: 'min', max: 'max' };
const AGG_WORD: Record<string, string> = { sum: 'Sum', avg: 'Average', count: 'Count', min: 'Min', max: 'Max' };
const SHOW_AS: Record<string, string> = {
  pctGrand: 'percentOfTotal', pctRow: 'percentOfRow', pctCol: 'percentOfCol', pctParentRow: 'percentOfParentRow', pctParentCol: 'percentOfParentCol',
  pctParent: 'percentOfParent', difference: 'difference', pctDifference: 'percentDiff', runningTotal: 'runTotal',
};
const PERCENT_SHOW = new Set(['pctGrand', 'pctRow', 'pctCol', 'pctParentRow', 'pctParentCol', 'pctParent', 'pctDifference']);
const showKind = (def: PivotDef, v: FieldRef) => v.showAs?.kind ?? (def.valueDisplay && def.valueDisplay !== 'raw' ? def.valueDisplay : undefined);

/** Plain cache value: booleans and errors become text, which Excel groups the same way. */
const plain = (v: Value): string | number | null => (v === null || v === '' ? null : typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : isError(v) ? v.code : String(v).slice(0, 255));
const iso = (serial: number) => {
  const p = serialToParts(serial);
  const secs = Math.round((serial - Math.floor(serial)) * 86400);
  const hh = String(Math.floor(secs / 3600)).padStart(2, '0'), mm = String(Math.floor((secs % 3600) / 60)).padStart(2, '0'), ss = String(secs % 60).padStart(2, '0');
  return `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}T${hh}:${mm}:${ss}`;
};
const ddmmyyyy = (serial: number) => { const p = serialToParts(serial); return `${String(p.d).padStart(2, '0')}-${String(p.m).padStart(2, '0')}-${p.y}`; };

/** Unique sheet name for a pivot. */
function pivotSheetName(name: string, taken: Set<string>): string {
  const base = sanitizeSheetName(`Pivot ${name}`).slice(0, 31);
  let n = base;
  for (let i = 2; taken.has(n.toLowerCase()); i++) n = `${base.slice(0, 31 - String(i).length - 1)} ${i}`;
  taken.add(n.toLowerCase());
  return n;
}

/** Why Excel cannot rebuild this pivot by itself (undefined when it can). */
function unsupported(model: Model, def: PivotDef): string | undefined {
  const own = (f: FieldRef) => !f.measure && !!f.column && (!f.table || f.table === def.tableId) && !!model.column(def.tableId, f.column);
  for (const f of [...def.rows, ...def.cols]) {
    if (!own(f)) return f.measure ? 'it groups by a measure' : `${f.column ?? 'a field'} comes from another table`;
    if (f.dateLevel === 'weekday') return 'Excel cannot group dates by weekday';
    if (f.dateLevel && f.dateLevel !== 'day') {
      const c = model.column(def.tableId, f.column!)!;
      if (c.ds.cols[c.idx].some(v => v !== null && v !== '' && typeof v !== 'number')) return `${f.column} has values that are not dates, so Excel cannot group it by period`;
    }
  }
  for (const v of def.values) {
    if (v.measure) return `${model.fieldLabel(v)} is a measure, which Excel PivotTables over cells cannot hold`;
    if (!own(v)) return `${v.column ?? 'a value'} comes from another table`;
    if (!AGG_OUT[v.agg ?? 'sum']) return `Excel PivotTables over cells have no ${v.agg === 'countDistinct' ? 'distinct count' : v.agg}`;
    const k = showKind(def, v);
    if (k && !SHOW_AS[k]) return `${model.fieldLabel(v)} is shown as a rank, which this export cannot write`;
    if (v.showAs?.item && v.showAs.item !== '(previous)' && v.showAs.item !== '(next)') return `${model.fieldLabel(v)} is shown as a difference from one named item`;
  }
  for (const f of def.filters) {
    if (!own(f.field)) return 'a filter uses a field from another table or a measure';
    if (f.op || !f.values) return 'a filter uses a condition rather than a list of values';
    if (f.field.dateLevel) return 'a filter picks dates by period';
  }
  // one date grouping per column
  const levels = new Map<string, string | undefined>();
  for (const f of [...def.rows, ...def.cols]) {
    const k = f.column!.toLowerCase(), lv = f.dateLevel === 'day' ? undefined : f.dateLevel;
    if (levels.has(k) && levels.get(k) !== lv) return `${f.column} is grouped two different ways`;
    levels.set(k, lv);
  }
  return undefined;
}

/** Plan each pivot: its rendered numbers and, where Excel can rebuild it, its pivot parts. */
export function planPivots(wb: Workbook, model: Model, takenNames: string[]): PivotSheetPlan[] {
  const taken = new Set(takenNames.map(n => n.toLowerCase()));
  return wb.pivots.map(def => {
    const placedOn = def.place && wb.sheets.find(s => s.id === def.place!.sheetId);
    if (placedOn) {
      // drawn on a sheet already: only the Excel parts are added, over the cells it fills there
      const block = layoutPivot(model, def);
      const plan: PivotSheetPlan = { def, sheetName: placedOn.name, rows: [], formats: [], top: 0, height: block.height - block.tableTop, width: block.width, onSheet: placedOn.id, at: { r: def.place!.r + block.tableTop, c: def.place!.c } };
      if (block.result.error) { plan.why = block.result.error; return plan; }
      const why = unsupported(model, def);
      if (why || (!def.rows.length && !def.cols.length && !def.values.length)) { plan.why = why ?? 'it has no fields yet'; return plan; }
      const pages = def.filters.filter(f => !def.rows.concat(def.cols).some(r => r.column?.toLowerCase() === f.field.column?.toLowerCase()));
      plan.native = nativePivot(model, def, pages);
      return plan;
    }
    const sheetName = pivotSheetName(def.name, taken);
    const res = runPivot(model, def);
    const plan: PivotSheetPlan = { def, sheetName, rows: [], formats: [], top: 0, height: 0, width: 0 };
    if (res.error) { plan.rows = [[def.name], [res.error]]; plan.why = res.error; return plan; }
    const why = unsupported(model, def);
    // page fields on top (what Excel shows above a PivotTable)
    const pages = def.filters.filter(f => !def.rows.concat(def.cols).some(r => r.column?.toLowerCase() === f.field.column?.toLowerCase()));
    for (const f of pages) {
      const vals = f.values ?? [];
      plan.rows.push([model.fieldLabel(f.field), vals.length === 1 ? labelOfKey(model, def, f.field, vals[0]) : vals.length ? '(Multiple Items)' : '(All)']);
    }
    if (pages.length) plan.rows.push([]);
    plan.top = plan.rows.length;
    const nv = Math.max(1, def.values.length);
    const colLabel = (h: PivotHeader) => (h.kind === 'grand' ? (def.cols.length ? 'Grand Total' : '') : h.keys.map(k => k.label).join(' / ') + (h.kind === 'subtotal' ? ' Total' : ''));
    const header: Raw[] = [def.rows.map(r => model.fieldLabel(r)).join(' / ') || 'Row Labels'];
    for (const ch of res.cols) for (let vi = 0; vi < nv; vi++) header.push([colLabel(ch), def.values[vi] ? model.fieldLabel(def.values[vi]) : ''].filter(Boolean).join(', ') || 'Value');
    plan.rows.push(header);
    plan.formats = [undefined, ...res.cols.flatMap(() => def.values.map(v => { const k = showKind(def, v); return k && PERCENT_SHOW.has(k) ? '0.0%' : model.fieldFormat(v); }))];
    res.rows.forEach((rh, i) => {
      const row: Raw[] = [rh.kind === 'grand' ? 'Grand Total' : '  '.repeat(rh.level) + (rh.keys[rh.keys.length - 1]?.label ?? '')];
      res.cols.forEach((_, j) => { for (let vi = 0; vi < nv; vi++) { const v = res.cells[i][j][vi]; row.push(isError(v) ? v.code : (v as Raw)); } });
      plan.rows.push(row);
    });
    plan.height = res.rows.length + 1;
    plan.width = header.length;
    if (why) { plan.why = why; plan.rows.push([], [`Saved as values: Excel cannot rebuild this pivot because ${why}.`]); return plan; }
    plan.native = nativePivot(model, def, pages);
    return plan;
  });
}

function labelOfKey(model: Model, def: PivotDef, f: FieldRef, key: string): string {
  const c = f.column ? model.column(def.tableId, f.column) : null;
  if (!c) return key;
  for (const v of c.ds.cols[c.idx]) { const k = keyOf(v, c.ds.types[c.idx], f.dateLevel); if (k.key === key) return k.label; }
  return key;
}

function nativePivot(model: Model, def: PivotDef, pages: PivotDef['filters']): NativePivot {
  const ds = model.dataset(def.tableId)!;
  const t = ds.table;
  const sheet = model.wb.sheets.find(s => s.id === t.sheetId)!;
  const idxOf = (f: FieldRef) => model.column(def.tableId, f.column!)!.idx;
  const fields: CacheField[] = ds.headers.map((name, i) => ({ name, type: ds.types[i], values: ds.cols[i] }));
  // date groupings; quarters and year-months also need a Years field above them
  const axisOf = (f: FieldRef): number[] => {
    const i = idxOf(f);
    const lv = f.dateLevel;
    if (!lv || lv === 'day' || ds.types[i] !== 'date') return [i];
    const cf = fields[i];
    cf.group = lv === 'year' ? 'years' : lv === 'quarter' ? 'quarters' : 'months';
    if (lv === 'quarter' || lv === 'yearMonth') {
      if (cf.par === undefined) {
        const names = new Set(fields.map(x => x.name.toLowerCase()));
        let n = 'Years'; for (let k = 2; names.has(n.toLowerCase()); k++) n = `Years${k}`;
        fields.push({ name: n, type: 'date', values: [], extra: { base: i, group: 'years' } });
        cf.par = fields.length - 1;
      }
      return [cf.par, i];
    }
    return [i];
  };
  const fieldIdx = new Map<FieldRef, number>();
  const axisIdx = (f: FieldRef) => { const xs = axisOf(f); fieldIdx.set(f, xs[xs.length - 1]); return xs; };
  const rowIdx = def.rows.flatMap(axisIdx), colIdx = def.cols.flatMap(axisIdx);
  const layout = def.layout ?? 'compact';
  const pageIdx = pages.map(f => idxOf(f.field));
  // shared items for every field on an axis or a page (dates by value; grouped dates use group items)
  const enumerated = new Set([...rowIdx, ...colIdx, ...pageIdx].filter(i => !fields[i].group && !fields[i].extra));
  for (const i of enumerated) {
    const seen = new Map<string, Value>();
    for (const v of fields[i].values) { const p = plain(v); const k = p === null ? '\u0000' : typeof p + ':' + p; if (!seen.has(k)) seen.set(k, p); }
    fields[i].shared = [...seen.values()];
  }
  const minMax = (vals: Value[]) => { let lo = Infinity, hi = -Infinity; for (const v of vals) if (typeof v === 'number') { lo = Math.min(lo, v); hi = Math.max(hi, v); } return [lo, hi] as const; };

  // group items for a date grouping, in the order Excel lists them
  const groupItems = (base: number, by: 'years' | 'quarters' | 'months'): string[] => {
    const [lo, hi] = minMax(fields[base].values);
    const mid = by === 'months' ? MONTHS : by === 'quarters' ? ['Qtr1', 'Qtr2', 'Qtr3', 'Qtr4'] : (() => { const a: string[] = []; for (let y = serialToParts(lo).y; y <= serialToParts(hi).y; y++) a.push(String(y)); return a; })();
    return [`<${ddmmyyyy(lo)}`, ...mid, `>${ddmmyyyy(hi + 1)}`];
  };
  // pivot fields: items per axis/page field, hidden items for filters
  const filterOf = (i: number) => def.filters.find(f => f.values && idxOf(f.field) === i);
  const dataIdx = def.values.map(idxOf);
  const pivotFieldXml = (cf: CacheField, i: number): string => {
    const axis = rowIdx.includes(i) ? 'axisRow' : colIdx.includes(i) ? 'axisCol' : pageIdx.includes(i) ? 'axisPage' : '';
    const isData = dataIdx.includes(i);
    const subtotal = def.showSubtotals === false && axis !== 'axisPage' ? ' defaultSubtotal="0"' : '';
    let items = '';
    let multi = '';
    if (axis) {
      let xs: { x: number; hidden: boolean }[];
      if (cf.group || cf.extra) {
        const base = cf.extra ? cf.extra.base : i;
        xs = groupItems(base, (cf.extra?.group ?? cf.group)!).map((_, x) => ({ x, hidden: false }));
      } else {
        const flt = filterOf(i);
        const keep = flt?.values ? new Set(flt.values) : null;
        xs = (cf.shared ?? []).map((v, x) => ({ x, hidden: !!keep && !keep.has(keyOf(v === null ? null : cf.type === 'bool' ? v === 'TRUE' : v, cf.type).key) }));
        if (keep && axis === 'axisPage' && keep.size > 1) multi = ' multipleItemSelectionAllowed="1"';
      }
      items = `<items count="${xs.length + (subtotal ? 0 : 1)}">${xs.map(o => `<item${o.hidden && !(axis === 'axisPage' && !multi) ? ' h="1"' : ''} x="${o.x}"/>`).join('')}${subtotal ? '' : '<item t="default"/>'}</items>`;
    }
    const form = layout === 'compact' ? '' : layout === 'outline' ? ' compact="0"' : ' compact="0" outline="0"';
    return `<pivotField${axis ? ` axis="${axis}"` : ''}${isData ? ' dataField="1"' : ''}${form}${multi} showAll="0"${subtotal}>${items}</pivotField>`;
  };
  const pageFieldXml = (i: number) => {
    const flt = filterOf(i);
    const cf = fields[i];
    if (flt?.values?.length === 1) {
      const x = (cf.shared ?? []).findIndex(v => keyOf(v === null ? null : cf.type === 'bool' ? v === 'TRUE' : v, cf.type).key === flt.values![0]);
      if (x >= 0) return `<pageField fld="${i}" item="${x}" hier="-1"/>`;
    }
    return `<pageField fld="${i}" hier="-1"/>`;
  };
  const names = new Set(fields.map(f => f.name.toLowerCase()));
  const dataFieldXml = (v: FieldRef, k: number) => {
    const agg = v.agg ?? 'sum';
    let name = v.label ?? `${AGG_WORD[agg]} of ${v.column}`;
    while (names.has(name.toLowerCase())) name += ' ';
    names.add(name.toLowerCase());
    const kind = showKind(def, v);
    const show = kind && SHOW_AS[kind] ? ` showDataAs="${SHOW_AS[kind]}"${PERCENT_SHOW.has(kind) ? ' numFmtId="10"' : ''}` : '';
    const baseRef = v.showAs?.base ? [...def.rows, ...def.cols].find(f => baseFieldKey(f) === v.showAs!.base) : undefined;
    const baseField = baseRef ? fieldIdx.get(baseRef) ?? 0 : rowIdx[0] ?? colIdx[0] ?? 0;
    const baseItem = v.showAs?.item === '(next)' ? 1048829 : kind === 'difference' || kind === 'pctDifference' ? 1048828 : 0;
    return `<dataField name="${esc(name)}" fld="${dataIdx[k]}" subtotal="${AGG_OUT[agg]}"${show} baseField="${baseField}" baseItem="${baseItem}"/>`;
  };

  const ref = `${colToLetters(t.c1)}${t.headerRow + 1}:${colToLetters(t.c2)}${t.endRow + 1}`;
  return {
    sourceSheet: sheet.name, ref, fields, rowCount: ds.rowCount,
    xml: (cacheId, name, loc) => {
      const colFields = [...colIdx, ...(def.values.length > 1 ? [-2] : [])];
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        + `<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="${esc(name)}" cacheId="${cacheId}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" rowGrandTotals="${def.showRowTotals === false ? 0 : 1}" colGrandTotals="${def.showColTotals === false ? 0 : 1}" itemPrintTitles="1" createdVersion="6" indent="0"${layout === 'compact' ? '' : ' compact="0" compactData="0"'}${layout === 'tabular' ? ' outline="0" outlineData="0"' : ' outline="1" outlineData="1"'} multipleFieldFilters="0">`
        + `<location ref="${loc}" firstHeaderRow="1" firstDataRow="${colIdx.length ? 2 : 1}" firstDataCol="1"${pageIdx.length ? ` rowPageCount="${pageIdx.length}" colPageCount="1"` : ''}/>`
        + `<pivotFields count="${fields.length}">${fields.map(pivotFieldXml).join('')}</pivotFields>`
        + (rowIdx.length ? `<rowFields count="${rowIdx.length}">${rowIdx.map(x => `<field x="${x}"/>`).join('')}</rowFields>` : '')
        + (colFields.length ? `<colFields count="${colFields.length}">${colFields.map(x => `<field x="${x}"/>`).join('')}</colFields>` : '')
        + (pageIdx.length ? `<pageFields count="${pageIdx.length}">${pageIdx.map(pageFieldXml).join('')}</pageFields>` : '')
        + (def.values.length ? `<dataFields count="${def.values.length}">${def.values.map(dataFieldXml).join('')}</dataFields>` : '')
        + '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
        + '</pivotTableDefinition>';
    },
  };
}

/** Cache definition and records for one native pivot. */
export function cacheXml(n: NativePivot): { definition: string; records: string } {
  const fields = n.fields;
  const sharedIndex = fields.map(cf => {
    if (!cf.shared) return null;
    const m = new Map<string, number>();
    cf.shared.forEach((v, i) => m.set(v === null ? '\u0000' : typeof v + ':' + v, i));
    return m;
  });
  const minMax = (vals: Value[]) => { let lo = Infinity, hi = -Infinity; for (const v of vals) if (typeof v === 'number') { lo = Math.min(lo, v); hi = Math.max(hi, v); } return [lo, hi] as const; };
  const sharedXml = (cf: CacheField): string => {
    if (cf.extra) return '';
    const vals = cf.values.map(plain);
    const list = cf.shared ?? vals;
    const strs = list.some(v => typeof v === 'string'), nums = list.filter((v): v is number => typeof v === 'number'), blank = list.some(v => v === null);
    const dates = cf.type === 'date' && nums.length > 0;
    const attrs: string[] = [];
    if (!strs && !blank) attrs.push('containsSemiMixedTypes="0"');
    if (dates && !strs) attrs.push('containsNonDate="0"');
    if (dates) attrs.push('containsDate="1"');
    if (!strs) attrs.push('containsString="0"');
    if (strs && nums.length) attrs.push('containsMixedTypes="1"');
    if (blank) attrs.push('containsBlank="1"');
    if (nums.length && !dates) {
      attrs.push('containsNumber="1"');
      if (nums.every(Number.isInteger)) attrs.push('containsInteger="1"');
      const [lo, hi] = minMax(nums);
      attrs.push(`minValue="${lo}" maxValue="${hi}"`);
    }
    if (dates) { const [lo, hi] = minMax(nums); attrs.push(`minDate="${iso(lo)}" maxDate="${iso(hi)}"`); }
    const a = attrs.length ? ' ' + attrs.join(' ') : '';
    if (!cf.shared) return `<sharedItems${a}/>`;
    const items = cf.shared.map(v => (v === null ? '<m/>' : typeof v === 'number' ? (cf.type === 'date' ? `<d v="${iso(v)}"/>` : `<n v="${v}"/>`) : `<s v="${esc(String(v))}"/>`)).join('');
    return `<sharedItems${a} count="${cf.shared.length}">${items}</sharedItems>`;
  };
  const groupXml = (cf: CacheField, i: number): string => {
    const by = cf.extra?.group ?? cf.group;
    if (!by) return '';
    const base = cf.extra ? cf.extra.base : i;
    const [lo, hi] = minMax(fields[base].values);
    if (!isFinite(lo)) return '';
    const mid = by === 'months' ? MONTHS : by === 'quarters' ? ['Qtr1', 'Qtr2', 'Qtr3', 'Qtr4'] : (() => { const out: string[] = []; for (let y = serialToParts(lo).y; y <= serialToParts(hi).y; y++) out.push(String(y)); return out; })();
    const items = [`<${ddmmyyyy(lo)}`, ...mid, `>${ddmmyyyy(Math.floor(hi) + 1)}`];
    return `<fieldGroup${cf.par !== undefined ? ` par="${cf.par}"` : ''} base="${base}"><rangePr groupBy="${by}" startDate="${iso(Math.floor(lo))}" endDate="${iso(Math.floor(hi) + 1)}"/><groupItems count="${items.length}">${items.map(s => `<s v="${esc(s)}"/>`).join('')}</groupItems></fieldGroup>`;
  };
  const cacheFields = fields.map((cf, i) => `<cacheField name="${esc(cf.name)}" numFmtId="${cf.type === 'date' && !cf.extra ? 14 : 0}"${cf.extra ? ' databaseField="0"' : ''}>${sharedXml(cf)}${groupXml(cf, i)}</cacheField>`).join('');
  const definition = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    + `<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1" refreshOnLoad="1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${n.rowCount}">`
    + `<cacheSource type="worksheet"><worksheetSource ref="${n.ref}" sheet="${esc(n.sourceSheet)}"/></cacheSource>`
    + `<cacheFields count="${fields.length}">${cacheFields}</cacheFields></pivotCacheDefinition>`;
  const db = fields.map((cf, i) => ({ cf, i })).filter(x => !x.cf.extra);
  let recs = '';
  for (let r = 0; r < n.rowCount; r++) {
    recs += '<r>';
    for (const { cf, i } of db) {
      const p = plain(cf.values[r]);
      const si = sharedIndex[i];
      if (si) recs += `<x v="${si.get(p === null ? '\u0000' : typeof p + ':' + p) ?? 0}"/>`;
      else if (p === null) recs += '<m/>';
      else if (typeof p === 'number') recs += cf.type === 'date' ? `<d v="${iso(p)}"/>` : `<n v="${p}"/>`;
      else recs += `<s v="${esc(p)}"/>`;
    }
    recs += '</r>';
  }
  const records = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    + `<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" count="${n.rowCount}">${recs}</pivotCacheRecords>`;
  return { definition, records };
}

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';

/** Write the pivot parts of the planned pivots into a finished .xlsx; `sheetIndex` gives each plan's sheet position. */
export async function addNativePivots(zip: Zip, plans: { plan: PivotSheetPlan; sheetIndex: number }[]) {
  const natives = plans.filter(p => p.plan.native);
  if (!natives.length) return;
  let wbXml = await zip.file('xl/workbook.xml')!.async('string');
  let caches = '';
  let k = 1;
  for (const { plan, sheetIndex } of natives) {
    const n = plan.native!;
    while (zip.file(`xl/pivotCache/pivotCacheDefinition${k}.xml`) || zip.file(`xl/pivotTables/pivotTable${k}.xml`)) k++;
    const { definition, records } = cacheXml(n);
    const defPath = `xl/pivotCache/pivotCacheDefinition${k}.xml`;
    zip.file(defPath, definition);
    zip.file(`xl/pivotCache/pivotCacheRecords${k}.xml`, records);
    zip.file(`xl/pivotCache/_rels/pivotCacheDefinition${k}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}pivotCacheRecords" Target="pivotCacheRecords${k}.xml"/></Relationships>`);
    await addOverride(zip, `/${defPath}`, CT + 'pivotCacheDefinition+xml');
    await addOverride(zip, `/xl/pivotCache/pivotCacheRecords${k}.xml`, CT + 'pivotCacheRecords+xml');
    const wbRid = await addRel(zip, 'xl/_rels/workbook.xml.rels', REL + 'pivotCacheDefinition', `pivotCache/pivotCacheDefinition${k}.xml`, 'rIdPvc');
    const cacheId = 100 + k;
    caches += `<pivotCache cacheId="${cacheId}" r:id="${wbRid}"/>`;
    const r0 = plan.at ? plan.at.r : plan.top, c0 = plan.at ? plan.at.c : 0;
    const loc = `${colToLetters(c0)}${r0 + 1}:${colToLetters(c0 + Math.max(0, plan.width - 1))}${r0 + plan.height}`;
    zip.file(`xl/pivotTables/pivotTable${k}.xml`, n.xml(cacheId, `PivotTable${k}`, loc));
    zip.file(`xl/pivotTables/_rels/pivotTable${k}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition${k}.xml"/></Relationships>`);
    await addOverride(zip, `/xl/pivotTables/pivotTable${k}.xml`, CT + 'pivotTable+xml');
    await addRel(zip, `xl/worksheets/_rels/sheet${sheetIndex + 1}.xml.rels`, REL + 'pivotTable', `../pivotTables/pivotTable${k}.xml`, 'rIdPvt');
    k++;
  }
  // <pivotCaches> sits after calcPr and before the extension elements
  let at = -1;
  for (const tag of ['<smartTagPr', '<smartTagTypes', '<webPublishing', '<fileRecoveryPr', '<webPublishObjects', '<extLst']) { const i = wbXml.indexOf(tag); if (i >= 0 && (at < 0 || i < at)) at = i; }
  if (at < 0) at = wbXml.lastIndexOf('</workbook>');
  wbXml = wbXml.slice(0, at) + `<pivotCaches>${caches}</pivotCaches>` + wbXml.slice(at);
  if (!/xmlns:r=/.test(wbXml.slice(0, wbXml.indexOf('>', wbXml.indexOf('<workbook'))))) wbXml = wbXml.replace('<workbook', '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"');
  zip.file('xl/workbook.xml', wbXml);
}
