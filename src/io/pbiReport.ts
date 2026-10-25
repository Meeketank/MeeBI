// The report half of the Power BI export, in Power BI's enhanced report
// format (PBIR): definition/report.json, one folder per page with page.json,
// and one folder per visual with visual.json. Every MeeBI visual becomes the
// matching Power BI visual with its fields, sort, filters, title, labels,
// legend and colours. The JSON follows Microsoft's published schemas.

import type { Visual, FieldRef, VisualFilter, Report, ReportPage, Workbook } from '../engine/types';
import type { Model } from '../engine/model';
import { BLANK_KEY } from '../engine/model';
import { relativeRange, todaySerial } from '../engine/relativeDates';
import type { ModelBuild } from './pbiModel';
import { hex20 } from './pbiModel';
import type { ZipEntry } from './zip';
import { narrative } from '../engine/insights';

const SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report';
export const PBIR_SCHEMAS = {
  pbir: `${SCHEMA}/definitionProperties/2.0.0/schema.json`,
  version: `${SCHEMA}/definition/versionMetadata/1.0.0/schema.json`,
  report: `${SCHEMA}/definition/report/3.0.0/schema.json`,
  pages: `${SCHEMA}/definition/pagesMetadata/1.0.0/schema.json`,
  page: `${SCHEMA}/definition/page/2.0.0/schema.json`,
  visual: `${SCHEMA}/definition/visualContainer/2.4.0/schema.json`,
};

/** Power BI visual for each MeeBI visual. Types added later fall back to the nearest built-in visual. */
export const PBI_VISUAL: Record<string, string> = {
  card: 'card', multiCard: 'multiRowCard', bar: 'clusteredBarChart', column: 'clusteredColumnChart', stackedBar: 'barChart',
  stackedColumn: 'columnChart', percentColumn: 'hundredPercentStackedColumnChart', percentBar: 'hundredPercentStackedBarChart', line: 'lineChart', area: 'areaChart',
  stackedArea: 'stackedAreaChart', percentArea: 'hundredPercentStackedAreaChart', combo: 'lineClusteredColumnComboChart', comboStacked: 'lineStackedColumnComboChart', goals: 'scorecard', pie: 'pieChart', donut: 'donutChart', scatter: 'scatterChart', bubble: 'scatterChart', waterfall: 'waterfallChart',
  funnel: 'funnel', gauge: 'gauge', table: 'tableEx', matrix: 'pivotTable', slicer: 'slicer', text: 'textbox', treemap: 'treemap', narrative: 'textbox',
  kpi: 'kpi', decomposition: 'decompositionTreeVisual', ribbon: 'ribbonChart', map: 'map', filledMap: 'filledMap', bubbleMap: 'map', choropleth: 'filledMap',
  shapeMap: 'shapeMap', azureMap: 'azureMap', image: 'image', shape: 'basicShape', button: 'actionButton',
  // the nearest built-in Power BI visual where Power BI has none of its own (noted in the read-me)
  sankey: 'tableEx', gantt: 'tableEx', boxPlot: 'tableEx', histogram: 'clusteredColumnChart', heatmap: 'pivotTable', bullet: 'clusteredBarChart',
  radar: 'lineChart', keyInfluencers: 'decompositionTreeVisual', qa: 'textbox',
  // script visuals are Power BI's own
  python: 'pythonVisual', rScript: 'scriptVisual',
};

const PAGE_W = 1280, COLS = 12, ROW_H = 36, GAP = 12;

/** The Power BI visual type of a MeeBI visual, and whether it is a stand-in. */
export function pbiVisualType(v: Pick<Visual, 'type' | 'category' | 'values'>): { type: string; standIn: boolean } {
  const t = PBI_VISUAL[v.type];
  if (t) return { type: t, standIn: false };
  if (/map/i.test(v.type)) return { type: 'map', standIn: true };
  if (v.category.length && v.values.length) return { type: 'clusteredColumnChart', standIn: true };
  if (v.values.length) return { type: 'card', standIn: true };
  return { type: 'tableEx', standIn: true };
}

const lit = (v: string) => ({ expr: { Literal: { Value: v } } });
const bool = (b: boolean) => lit(b ? 'true' : 'false');
const str = (s: string) => lit(`'${s.replace(/'/g, "''")}'`);
const color = (hex: string) => ({ solid: { color: str(hex) } });

type Field = { Column: unknown } | { Measure: unknown };
const colField = (entity: string, prop: string) => ({ Column: { Expression: { SourceRef: { Entity: entity } }, Property: prop } });
const measureField = (entity: string, prop: string) => ({ Measure: { Expression: { SourceRef: { Entity: entity } }, Property: prop } });

export interface LayoutSection {
  id: number;
  name: string;
  displayName: string;
  filters: string;
  ordinal: number;
  visualContainers: Record<string, unknown>[];
  config: string;
  displayOption: number;
  width: number;
  height: number;
}

export interface ReportBuild { entries: ZipEntry[]; pages: number; visuals: number; layoutSections: LayoutSection[] }

/** Every file of the .Report/definition folder (plus the theme), under `dir`. */
export function reportFiles(wb: Workbook, model: Model, report: Report, b: ModelBuild, palette: string[], dir: string): ReportBuild {
  const json = (o: unknown) => JSON.stringify(o, null, 2);
  const entries: ZipEntry[] = [];
  const skipped = b.skipped;
  let visualCount = 0;

  // ── field helpers ──
  const literalFor = (f: FieldRef, key: string, table: string, column: string): string | null => {
    if (key === BLANK_KEY) return 'null';
    const info = b.columnInfo(table, column);
    if (f.dateLevel && f.dateLevel !== 'day') {
      const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
      const DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
      let m: RegExpExecArray | null;
      if ((m = /^y(\d+)$/.exec(key))) return `${m[1]}L`;
      if ((m = /^q(\d+)-(\d)$/.exec(key))) return `'${m[1]} Q${m[2]}'`;
      if ((m = /^m(\d+)$/.exec(key))) return `'${MONTHS[+m[1] - 1]}'`;
      if ((m = /^ym(\d+)-(\d+)$/.exec(key))) return `'${MONTHS[+m[2] - 1]} ${m[1]}'`;
      if ((m = /^wd(\d)$/.exec(key))) return `'${DAYS[+m[1]]}'`;
      return null;
    }
    if (key.startsWith('n')) { const n = Number(key.slice(1)); return Number.isFinite(n) ? (info?.int ? `${n}L` : `${n}D`) : null; }
    if (key.startsWith('b')) return key === 'btrue' ? 'true' : 'false';
    if (key.startsWith('d')) { const d = Number(key.slice(1)); return Number.isFinite(d) ? `datetime'${serialIso(d)}'` : null; }
    if (key.startsWith('s')) {
      const label = model.fieldCodes({ table: f.table, column: f.column })?.keys.find(k => k.key === key)?.label ?? key.slice(1);
      return `'${label.replace(/'/g, "''")}'`;
    }
    return null;
  };
  const valueLiteral = (raw: string | undefined, table: string | null, column: string | null): string => {
    const v = (raw ?? '').trim();
    const info = table && column ? b.columnInfo(table, column) : null;
    if (/^-?\d+(\.\d+)?$/.test(v)) {
      if (info?.type === 'date') return `datetime'${serialIso(Number(v))}'`;
      return info?.int && Number.isInteger(Number(v)) ? `${v}L` : `${v}D`;
    }
    if (/^\d{4}-\d{2}-\d{2}$/.test(v)) return `datetime'${v}T00:00:00'`;
    if (/^(true|false)$/i.test(v)) return v.toLowerCase();
    return `'${v.replace(/'/g, "''")}'`;
  };

  /** A MeeBI filter as a PBIR filter (Categorical for picked values, Advanced for conditions). */
  const filterOf = (vf: VisualFilter, howCreated?: string): Record<string, unknown> | null => {
    if (vf.group) return null;
    // a measure or a summed value (Sum of Sales) filters the visual's items by their value
    const cat = vf.field.measure || vf.field.agg ? null : b.categoryField(vf.field);
    const val = cat ? null : b.valueField(vf.field);
    if (!cat && !val) return null;
    const entity = cat?.table ?? val!.table, prop = cat?.column ?? val!.measure;
    const alias = entity.replace(/[^A-Za-z]/g, '').slice(0, 1).toLowerCase() || 't';
    const field = cat ? colField(entity, prop) : measureField(entity, prop);
    const target = cat ? { Column: { Expression: { SourceRef: { Source: alias } }, Property: prop } } : { Measure: { Expression: { SourceRef: { Source: alias } }, Property: prop } };
    const From = [{ Name: alias, Entity: entity, Type: 0 }];
    let condition: Record<string, unknown> | null = null;
    let type = 'Advanced';
    if (vf.topN && !vf.values && cat) {
      // a Top N filter: the field kept to the top (or bottom) items of a ranking value
      const by = b.valueField(vf.topN.by);
      if (!by) { skipped.push(`the Top N filter on ${prop}`); return null; }
      const sub = {
        Version: 2, From: [{ Name: 'c', Entity: entity, Type: 0 }, ...(by.table !== entity ? [{ Name: 'm', Entity: by.table, Type: 0 }] : [])],
        Select: [{ Column: { Expression: { SourceRef: { Source: 'c' } }, Property: prop }, Name: 'field' }],
        OrderBy: [{ Direction: vf.topN.bottom ? 1 : 2, Expression: { Measure: { Expression: { SourceRef: { Source: by.table !== entity ? 'm' : 'c' } }, Property: by.measure } } }],
        Top: Math.round(vf.topN.n),
      };
      return {
        name: hex20(), field, type: 'TopN',
        filter: { Version: 2, From: [{ Name: 'subquery', Expression: { Subquery: { Query: sub } }, Type: 2 }, { Name: alias, Entity: entity, Type: 0 }], Where: [{ Condition: { In: { Expressions: [target], Table: { SourceRef: { Source: 'subquery' } } } } }] },
        ...(howCreated ? { howCreated } : {}),
      };
    }
    if (vf.rel && !vf.values && !vf.op && cat) {
      const r = vf.rel;
      if (r.anchor === 'data') {
        // counted from the latest date in the data: written as the same fixed range
        const ds = model.dataset(vf.field.table ?? '');
        const idx = ds ? ds.headers.findIndex(h => h.toLowerCase() === (vf.field.column ?? '').toLowerCase()) : -1;
        let hi = -Infinity;
        if (ds && idx >= 0) for (const x of ds.cols[idx]) if (typeof x === 'number' && x > hi) hi = x;
        const { lo, hi: top } = relativeRange(r, hi > -Infinity ? Math.floor(hi) : todaySerial());
        return filterOf({ field: vf.field, op: 'between', value: String(lo), value2: String(top) }, howCreated);
      }
      // Power BI's relative date filter: Now shifted by whole days, weeks, months or years
      const unit = { day: 0, week: 1, month: 2, year: 3 }[r.unit];
      const now = { Now: {} };
      const add = (e: unknown, n: number, u: number) => ({ DateAdd: { Expression: e, Amount: n, TimeUnit: u } });
      const span = (e: unknown, u: number) => ({ DateSpan: { Expression: e, TimeUnit: u } });
      const n = Math.max(1, Math.round(r.n || 1));
      const [lower, upper] = r.when === 'this' ? [span(now, unit), span(now, unit)]
        : r.when === 'last' ? [span(add(add(now, 1, 0), -n, unit), 0), span(now, 0)]
        : [span(now, 0), span(add(add(now, -1, 0), n, unit), 0)];
      return { name: hex20(), field, type: 'RelativeDate', filter: { Version: 2, From, Where: [{ Condition: { Between: { Expression: target, LowerBound: lower, UpperBound: upper } } }] }, ...(howCreated ? { howCreated } : {}) };
    }
    if (vf.values?.length && cat) {
      const values = vf.values.map(k => literalFor(vf.field, k, entity, prop)).filter((x): x is string => x !== null);
      if (!values.length) return null;
      condition = { In: { Expressions: [target], Values: values.map(v => [{ Literal: { Value: v } }]) } };
      type = 'Categorical';
    } else if (vf.op) {
      const cmp = (kind: number, v: string | undefined) => ({ Comparison: { ComparisonKind: kind, Left: target, Right: { Literal: { Value: valueLiteral(v, cat?.table ?? null, cat?.column ?? null) } } } });
      const right = { Literal: { Value: valueLiteral(vf.value, null, null) } };
      switch (vf.op) {
        case 'eq': condition = cmp(0, vf.value); break;
        case 'neq': condition = { Not: { Expression: cmp(0, vf.value) } }; break;
        case 'gt': condition = cmp(1, vf.value); break;
        case 'gte': condition = cmp(2, vf.value); break;
        case 'lt': condition = cmp(3, vf.value); break;
        case 'lte': condition = cmp(4, vf.value); break;
        case 'between': condition = { And: { Left: cmp(2, vf.value), Right: cmp(4, vf.value2) } }; break;
        case 'contains': case 'has': condition = { Contains: { Left: target, Right: right } }; break;
        case 'notContains': case 'hasNot': condition = { Not: { Expression: { Contains: { Left: target, Right: right } } } }; break;
        case 'begins': condition = { StartsWith: { Left: target, Right: right } }; break;
        case 'blank': condition = { Comparison: { ComparisonKind: 0, Left: target, Right: { Literal: { Value: 'null' } } } }; break;
        case 'notBlank': condition = { Not: { Expression: { Comparison: { ComparisonKind: 0, Left: target, Right: { Literal: { Value: 'null' } } } } } }; break;
        default: skipped.push(`a "${vf.op}" filter on ${prop} (set it again in Power BI)`); return null;
      }
      // a second condition, joined with And or Or
      if (vf.and) {
        const second = filterOf({ field: vf.field, op: vf.and.op, value: vf.and.value, value2: vf.and.value2 });
        const c2 = (second?.filter as { Where?: { Condition: unknown }[] } | undefined)?.Where?.[0]?.Condition;
        if (c2) condition = { [vf.and.or ? 'Or' : 'And']: { Left: condition, Right: c2 } };
      }
    }
    if (!condition) return null;
    return { name: hex20(), field, type, filter: { Version: 2, From, Where: [{ Condition: condition }] }, ...(howCreated ? { howCreated } : {}) };
  };

  // ── pages ──
  // bookmarks hold MeeBI's own view state, which a .pbip report cannot carry
  if (report.bookmarks?.length) skipped.push(`${report.bookmarks.length === 1 ? 'the bookmark' : `${report.bookmarks.length} bookmarks`} (make ${report.bookmarks.length === 1 ? 'it' : 'them'} again in Power BI's Bookmarks pane)`);
  const pageNames = report.pages.map(() => hex20());
  const syncNames = new Map<string, string>();
  const layoutSections: LayoutSection[] = [];

  report.pages.forEach((page, pi) => {
    const pageName = pageNames[pi];
    const vnames = page.visuals.map(() => hex20());
    let bottom = 0;
    const interactions: { source: string; target: string; type: string }[] = [];
    const visualContainers: Record<string, unknown>[] = [];

    page.visuals.forEach((v, vi) => {
      const x = Math.round((v.layout.x * PAGE_W) / COLS), y = v.layout.y * (ROW_H + GAP);
      const width = Math.max(40, Math.round((v.layout.w * PAGE_W) / COLS) - GAP), height = Math.max(40, v.layout.h * (ROW_H + GAP) - GAP);
      bottom = Math.max(bottom, y + height);
      const res = visualJson(v, vnames[vi], { x, y, z: vi * 1000, width, height, tabOrder: vi * 1000 });
      if (!res) return;
      visualCount++;
      if (v.format.interactions === 'none') vnames.forEach((other, oi) => { if (oi !== vi) interactions.push({ source: other, target: vnames[vi], type: 'NoFilter' }); });
      entries.push({ path: `${dir}/definition/pages/${pageName}/visuals/${vnames[vi]}/visual.json`, data: json(res.pbir) });
      visualContainers.push(res.layout);
    });
    const written = new Set(entries.map(e => e.path.split('/visuals/')[1]?.split('/')[0]).filter(Boolean));
    const kept = interactions.filter(i => written.has(i.source) && written.has(i.target));
    entries.push({ path: `${dir}/definition/pages/${pageName}/page.json`, data: json(pageJson(page, pageName, Math.max(720, bottom + 24), kept)) });

    layoutSections.push({
      id: pi,
      name: `Section_${pi + 1}`,
      displayName: page.name || `Page ${pi + 1}`,
      filters: '[]',
      ordinal: pi,
      visualContainers,
      config: '{}',
      displayOption: 1,
      width: page.tooltip ? 320 : PAGE_W,
      height: page.tooltip ? 240 : Math.max(720, bottom + 24),
    });
  });

  function pageJson(page: ReportPage, name: string, height: number, interactions: { source: string; target: string; type: string }[]) {
    const filters = (page.filters ?? []).map(f => filterOf(f, 'User')).filter((f): f is Record<string, unknown> => !!f);
    let binding: Record<string, unknown> | undefined;
    if (page.drillThrough?.length) {
      const params: Record<string, unknown>[] = [];
      for (const f of page.drillThrough) {
        const c = b.categoryField(f);
        if (!c) continue;
        const fname = hex20();
        filters.push({ name: fname, field: colField(c.table, c.column), type: 'Categorical', howCreated: 'Drillthrough' });
        params.push({ name: hex20(), boundFilter: fname, fieldExpr: colField(c.table, c.column) });
      }
      if (params.length) binding = { name: hex20(), type: 'Drillthrough', parameters: params };
    }
    return {
      $schema: PBIR_SCHEMAS.page,
      name,
      displayName: page.name || 'Page',
      displayOption: 'FitToPage',
      height: page.tooltip ? 240 : height,
      width: page.tooltip ? 320 : PAGE_W,
      ...(filters.length ? { filterConfig: { filters } } : {}),
      ...(binding ? { pageBinding: binding, type: 'Drillthrough' } : page.tooltip ? { type: 'Tooltip' } : {}),
      ...(page.hidden || page.tooltip || binding ? { visibility: 'HiddenInViewMode' } : {}),
      ...(interactions.length ? { visualInteractions: interactions } : {}),
    };
  }

  function visualJson(v: Visual, name: string, position: { x: number; y: number; z: number; width: number; height: number; tabOrder: number }): { pbir: Record<string, unknown>; layout: Record<string, unknown> } | null {
    const { type: visualType, standIn } = pbiVisualType(v);
    // a visual hidden in the selection pane stays hidden in Power BI
    const base = { $schema: PBIR_SCHEMAS.visual, name, position, ...(v.hidden ? { isHidden: true } : {}) };
    const title = v.title ? { title: [{ properties: { show: bool(true), text: str(v.title) } }] } : undefined;
    if (v.type === 'button') {
      skipped.push(`the ${v.format.navigator ? 'page navigator' : `button "${v.title ?? v.format.text ?? 'Button'}"`} (add it again in Power BI under Insert > Buttons)`);
      return null;
    }
    if (v.type === 'shape') {
      const kind = v.format.shape ?? 'rect';
      const pbiShape = ({ rect: 'rectangle', roundRect: 'rectangleRounded', ellipse: 'oval', triangle: 'triangle', line: 'line', arrowRight: 'arrow', arrowLeft: 'arrow', arrowUp: 'arrow', arrowDown: 'arrow', pentagon: 'pentagon', hexagon: 'hexagon', heart: 'heart', diamond: 'diamond' } as Record<string, string>)[kind] ?? 'rectangle';
      const objects = { general: [{ properties: { shapeType: str(pbiShape) } }], fill: [{ properties: { fillColor: color(v.format.fill ?? '#3b82f6') } }], line: [{ properties: { lineColor: color(v.format.lineColor ?? '#334155'), weight: lit(`${v.format.lineWidth ?? 0}D`) } }] };
      const pbir = { ...base, visual: { visualType: 'basicShape', objects } };
      const singleVisual = { visualType: 'basicShape', drillFilterOtherVisuals: true, objects };
      const layout = { x: position.x, y: position.y, z: position.z, width: position.width, height: position.height, config: JSON.stringify({ name, layouts: [{ id: 0, position }], singleVisual }), filters: '[]' };
      return { pbir, layout };
    }
    if (v.type === 'image') {
      const url = v.format.imageUrl ?? '';
      if (!/^https?:/i.test(url)) { skipped.push(`the image "${v.title ?? 'Image'}" (an uploaded picture; add it again in Power BI under Insert > Image)`); return null; }
      const objects = { general: [{ properties: { imageUrl: str(url) } }] };
      const pbir = { ...base, visual: { visualType: 'image', objects } };
      const singleVisual = { visualType: 'image', drillFilterOtherVisuals: true, objects };
      const layout = { x: position.x, y: position.y, z: position.z, width: position.width, height: position.height, config: JSON.stringify({ name, layouts: [{ id: 0, position }], singleVisual }), filters: '[]' };
      return { pbir, layout };
    }
    if (v.type === 'text' || v.type === 'narrative' || v.type === 'qa') {
      let text = '';
      if (v.type === 'text') {
        text = v.format.text ?? v.title ?? '';
      } else if (v.type === 'narrative') {
        const lines = narrative(wb, model, v.filters ?? []);
        text = lines.length ? lines.join('\n') : (v.title ?? 'Executive Summary');
      } else {
        text = `${v.title ?? 'Q&A'}${v.format.question ? `\n${v.format.question}` : ''}`;
        skipped.push(`the Q&A visual "${v.title ?? 'Q&A'}" (it opens as a text box with the question; add a Q&A visual in Power BI)`);
      }
      const rawLines = text ? text.split('\n') : [' '];
      const paragraphs = rawLines.map(line => {
        const cleanLine = line.replace(/^#{1,3}\s+/, '').replace(/\*\*/g, '').trim();
        return {
          textRuns: [{
            value: cleanLine || ' ',
          }],
        };
      });
      const objects = { general: [{ properties: { paragraphs } }] };
      const pbir = { ...base, visual: { visualType: 'textbox', objects }, drillFilterOtherVisuals: true };
      const singleVisual = { visualType: 'textbox', drillFilterOtherVisuals: true, objects, ...(title ? { vcObjects: title } : {}) };
      const layout = { x: position.x, y: position.y, z: position.z, width: position.width, height: position.height, config: JSON.stringify({ name, layouts: [{ id: 0, position }], singleVisual }), filters: '[]' };
      return { pbir, layout };
    }
    if (standIn) skipped.push(`"${v.title ?? v.type}" is shown as a ${visualType} (Power BI has no ${v.type} visual)`);
    interface ProjItem {
      field: Field;
      queryRef: string;
      nativeQueryRef: string;
      displayName?: string;
      active?: boolean;
    }
    const queryState: Record<string, { projections: ProjItem[] }> = {};
    const exprOf = new Map<string, Field>();
    const addCat = (f: FieldRef | undefined): string | null => {
      if (!f) return null;
      const c = b.categoryField(f);
      if (!c) { if (f.measure) return addVal(f); skipped.push(`a field in "${v.title ?? visualType}"`); return null; }
      const ref = `${c.table}.${c.column}`;
      if (!exprOf.has(ref)) exprOf.set(ref, colField(c.table, c.column));
      return ref;
    };
    const addVal = (f: FieldRef | undefined): string | null => {
      if (!f) return null;
      const m = b.valueField(f);
      if (!m) { skipped.push(`a value in "${v.title ?? visualType}"`); return null; }
      const ref = `${m.table}.${m.measure}`;
      if (!exprOf.has(ref)) exprOf.set(ref, measureField(m.table, m.measure));
      return ref;
    };
    const put = (role: string, refs: (string | null)[], labels?: (string | undefined)[]) => {
      const projections = refs.map((r, i) => ({ r, label: labels?.[i] })).filter((x): x is { r: string; label: string | undefined } => !!x.r).map((x, i) => ({
        field: exprOf.get(x.r)!, queryRef: x.r, nativeQueryRef: x.r.slice(x.r.indexOf('.') + 1),
        ...(x.label ? { displayName: x.label } : {}),
        ...(['Category', 'Location', 'Rows', 'Columns', 'Series', 'Legend', 'Group', 'Details', 'TrendLine', 'ExplainBy', 'Breakdown'].includes(role) && i === 0 && 'Column' in (exprOf.get(x.r) as object) && visualType !== 'tableEx' ? { active: true } : {}),
      }));
      if (projections.length) queryState[role] = { projections: (queryState[role]?.projections ?? []).concat(projections) };
    };
    const vals = () => v.values.map(addVal);
    const charty0 = !['card', 'multiCard', 'slicer', 'table', 'matrix', 'kpi', 'gauge', 'python', 'rScript', 'text', 'image', 'shape', 'button', 'narrative', 'qa', 'decomposition', 'keyInfluencers'].includes(v.type);
    const labels = (fs: FieldRef[]) => fs.map(f => f.label);
    switch (v.type) {
      case 'card': put('Values', [addVal(v.values[0])], labels(v.values)); break;
      case 'multiCard': put('Values', vals(), labels(v.values)); break;
      case 'pie': case 'donut': case 'funnel': put('Category', [addCat(v.category[0])]); put('Y', [addVal(v.values[0])], labels(v.values)); break;
      case 'treemap': put('Group', [addCat(v.category[0])]); put('Values', [addVal(v.values[0])], labels(v.values)); if (v.series) put('Details', [addCat(v.series)]); break;
      case 'waterfall': put('Category', [addCat(v.category[0])]); put('Y', [addVal(v.values[0])], labels(v.values)); if (v.series) put('Breakdown', [addCat(v.series)]); break;
      case 'gauge': put('Y', [addVal(v.values[0])], labels(v.values)); if (v.secondary?.[0]) put('TargetValue', [addVal(v.secondary[0])]); break;
      case 'scatter': put('Category', [addCat(v.category[0])]); put('X', [addVal(v.values[0])]); put('Y', [addVal(v.secondary?.[0] ?? v.values[1])]); if (v.size ?? v.values[2]) put('Size', [addVal((v.size ?? v.values[2])!)]); if (v.series) put('Series', [addCat(v.series)]); if (v.play) put('Play', [addCat(v.play)]); break;
      case 'combo': put('Category', v.category.map(addCat)); put('Y', vals(), labels(v.values)); put('Y2', (v.secondary ?? []).map(addVal)); break;
      case 'table': {
        const tableRefs: (string | null)[] = [];
        const tableLabels: (string | undefined)[] = [];
        for (const c of v.category) {
          tableRefs.push(addCat(c));
          tableLabels.push(c.label);
        }
        if (v.series) {
          tableRefs.push(addCat(v.series));
          tableLabels.push(v.series.label);
        }
        for (const val of v.values) {
          if (val.measure || (val.agg && val.agg !== 'none')) {
            tableRefs.push(addVal(val));
          } else {
            tableRefs.push(addCat(val));
          }
          tableLabels.push(val.label);
        }
        put('Values', tableRefs, tableLabels);
        break;
      }
      case 'matrix': put('Rows', v.category.map(addCat)); if (v.series) put('Columns', [addCat(v.series)]); put('Values', vals(), labels(v.values)); break;
      case 'slicer': put('Values', [addCat(v.category[0])]); break;
      case 'kpi': put('Indicator', [addVal(v.values[0])]); put('TrendLine', [addCat(v.category[0])]); if (v.secondary?.[0]) put('Goal', [addVal(v.secondary[0])]); break;
      case 'decomposition': put('Analyze', [addVal(v.values[0])]); put('ExplainBy', v.category.map(addCat)); break;
      case 'filledMap': case 'map': {
        if (v.secondary?.[0]?.column && v.secondary[1]?.column) {
          put('Latitude', [addVal({ ...v.secondary[0], agg: 'avg' })]);
          put('Longitude', [addVal({ ...v.secondary[1], agg: 'avg' })]);
          put('Y', [addVal({ ...v.secondary[0], agg: 'avg' })]);
          put('X', [addVal({ ...v.secondary[1], agg: 'avg' })]);
        }
        if (v.category[0]) {
          put('Location', [addCat(v.category[0])]);
          put('Category', [addCat(v.category[0])]);
        }
        if (v.series) {
          put('Legend', [addCat(v.series)]);
          put('Series', [addCat(v.series)]);
        }
        if (v.values[0]) {
          put('Size', [addVal(v.values[0])], labels(v.values));
        }
        break;
      }
      case 'sankey': case 'gantt': case 'boxPlot':
        put('Values', [...v.category.map(addCat), ...(v.series ? [addCat(v.series)] : []), ...vals(), ...(v.secondary ?? []).map(addVal)]);
        skipped.push(`the ${v.type === 'sankey' ? 'Sankey diagram' : v.type === 'gantt' ? 'Gantt chart' : 'box plot'} "${v.title ?? visualType}" (Power BI has no built-in one, so it opens as a table of its fields)`);
        break;
      case 'histogram':
        put('Category', [addCat(v.values[0] && { ...v.values[0], measure: undefined })]); put('Y', [addVal(v.values[0] && { ...v.values[0], agg: 'count', label: undefined })]);
        skipped.push(`the bins of "${v.title ?? 'Histogram'}" (in Power BI, right-click the field and choose New group > Bins)`);
        break;
      case 'heatmap':
        put('Rows', v.category.map(addCat)); if (v.series) put('Columns', [addCat(v.series)]); put('Values', vals(), labels(v.values));
        skipped.push(`the colours of "${v.title ?? 'Highlight table'}" (it opens as a matrix; add a background colour scale under Cell elements)`);
        break;
      case 'bullet':
        put('Category', v.category.map(addCat)); put('Y', [...vals(), ...(v.secondary ?? []).map(addVal)]);
        skipped.push(`"${v.title ?? 'Bullet chart'}" opens as a bar chart of the actual and target values`);
        break;
      case 'radar':
        put('Category', v.category.map(addCat)); put('Y', vals(), labels(v.values)); if (v.series) put('Series', [addCat(v.series)]);
        skipped.push(`"${v.title ?? 'Radar chart'}" opens as a line chart (Power BI has no built-in radar)`);
        break;
      case 'keyInfluencers':
        put('Analyze', [addVal(v.values[0] && { ...v.values[0], agg: v.values[0].agg ?? 'avg' })]); put('ExplainBy', v.category.map(addCat));
        skipped.push(`"${v.title ?? 'Key influencers'}" opens as a decomposition tree with the same fields (Power BI's own Key influencers visual can take them too)`);
        break;
      case 'python': case 'rScript':
        // Power BI hands every field to the script as one `dataset`
        put('Values', [...v.category.map(addCat), ...vals()]);
        break;
      default:
        if (visualType === 'map' || visualType === 'azureMap' || visualType === 'filledMap' || visualType === 'shapeMap') {
          if (v.category[0]) {
            put('Location', [addCat(v.category[0])]);
            put('Category', [addCat(v.category[0])]);
          }
          if (v.secondary?.[0]?.column && v.secondary[1]?.column) {
            put('Latitude', [addVal({ ...v.secondary[0], agg: 'avg' })]);
            put('Longitude', [addVal({ ...v.secondary[1], agg: 'avg' })]);
          }
          if (v.series) {
            put('Legend', [addCat(v.series)]);
            put('Series', [addCat(v.series)]);
          }
          if (v.values[0]) put('Size', [addVal(v.values[0])], labels(v.values));
          break;
        }
        if (visualType === 'card' || visualType === 'tableEx') { put('Values', [...v.category.map(addCat), ...vals()]); break; }
        put('Category', v.category.map(addCat)); put('Y', vals(), labels(v.values)); if (v.series) put('Series', [addCat(v.series)]);
        if (v.multiples) put('SmallMultiples', [addCat(v.multiples)]);
    }
    // extra values shown when hovering
    if (v.tooltips?.length && charty0) put('Tooltips', v.tooltips.map(addVal));
    if (!Object.keys(queryState).length) return null;

    // sort: by the axis or by the first value
    let sortDefinition: { sort: Array<{ field: Field; direction: string }>; isDefaultSort: boolean } | undefined;
    if (v.sort) {
      const role = v.sort.by === 'category' ? queryState.Category ?? queryState.Group ?? queryState.Rows ?? queryState.Values : queryState.Y ?? queryState.Values ?? queryState.Size;
      const proj = v.sort.by === 'value' && v.type === 'table' ? queryState.Values?.projections.find(p => 'Measure' in (p.field as object)) : role?.projections[0];
      if (proj) sortDefinition = { sort: [{ field: proj.field, direction: v.sort.dir === 'asc' ? 'Ascending' : 'Descending' }], isDefaultSort: false };
    } else if (v.category[0]?.dateLevel || (v.category[0] && model.columnType(v.category[0]) === 'date')) {
      // months, quarters and years read in time order; Power BI would otherwise sort a bar or column chart by its value
      const proj = (queryState.Category ?? queryState.Rows ?? queryState.Group)?.projections[0];
      if (proj) sortDefinition = { sort: [{ field: proj.field, direction: 'Ascending' }], isDefaultSort: false };
    }

    // visual-level filters, the Top N limit and a slicer's picked values
    const filters: Record<string, unknown>[] = [];
    let slicerPick: Record<string, unknown> | undefined;
    for (const f of v.filters ?? []) {
      const pf = filterOf(f);
      if (!pf) continue;
      if (v.type === 'slicer' && f.values?.length) slicerPick = pf.filter as Record<string, unknown>;
      else filters.push(pf);
    }
    if (v.topN && v.topN > 0) {
      const catRef = (queryState.Category ?? queryState.Rows ?? queryState.Values)?.projections.find(p => 'Column' in (p.field as object));
      const valRef = (queryState.Y ?? queryState.Values)?.projections.find(p => 'Measure' in (p.field as object));
      if (catRef && valRef) {
        // written the way Power BI Desktop saves a Top N filter: a subquery of the top items, and the column kept to them
        const cf = catRef.field as { Column: { Expression: { SourceRef: { Entity: string } }; Property: string } };
        const mf = valRef.field as { Measure: { Expression: { SourceRef: { Entity: string } }; Property: string } };
        const entity = cf.Column.Expression.SourceRef.Entity, mEntity = mf.Measure.Expression.SourceRef.Entity;
        const col = (src: string) => ({ Column: { Expression: { SourceRef: { Source: src } }, Property: cf.Column.Property } });
        const from = [{ Name: 'c', Entity: entity, Type: 0 }, ...(mEntity !== entity ? [{ Name: 'm', Entity: mEntity, Type: 0 }] : [])];
        const sub = {
          Version: 2, From: from,
          Select: [{ ...col('c'), Name: 'field' }],
          OrderBy: [{ Direction: v.sort?.dir === 'asc' ? 1 : 2, Expression: { Measure: { Expression: { SourceRef: { Source: mEntity !== entity ? 'm' : 'c' } }, Property: mf.Measure.Property } } }],
          Top: Math.round(v.topN),
        };
        filters.push({
          name: hex20(), field: cf, type: 'TopN',
          filter: {
            Version: 2,
            From: [{ Name: 'subquery', Expression: { Subquery: { Query: sub } }, Type: 2 }, { Name: 'c', Entity: entity, Type: 0 }],
            Where: [{ Condition: { In: { Expressions: [col('c')], Table: { SourceRef: { Source: 'subquery' } } } } }],
          },
        });
      }
    }

    // formatting
    const objects: Record<string, unknown[]> = {};
    const charty = !['card', 'multiCard', 'slicer', 'table', 'matrix', 'kpi', 'gauge', 'python', 'rScript'].includes(v.type);
    if ((v.type === 'python' || v.type === 'rScript') && v.format.script) objects.script = [{ properties: { source: str(v.format.script), provider: str(v.type === 'python' ? 'Python' : 'R') } }];
    if (v.format.showLabels !== undefined && charty) objects.labels = [{ properties: { show: bool(!!v.format.showLabels) } }];
    if (v.format.showLegend !== undefined && charty) objects.legend = [{ properties: { show: bool(!!v.format.showLegend) } }];
    if (v.format.color && charty) objects.dataPoint = [{ properties: { fill: color(v.format.color) } }];
    if (v.type === 'gauge' && v.format.target) objects.axis = [{ properties: { max: lit(`${v.format.target}D`) } }];
    if (v.type === 'slicer') {
      const mode = v.format.slicerStyle === 'dropdown' ? 'Dropdown' : v.format.slicerStyle === 'between' ? 'Between' : 'Basic';
      objects.data = [{ properties: { mode: str(mode) } }];
      if (v.format.singleSelect) objects.selection = [{ properties: { singleSelect: bool(true) } }];
      // buttons and horizontal slicers are the tile layout, laid out left to right
      const horizontal = v.format.slicerStyle === 'buttons' || v.format.slicerStyle === 'horizontal';
      if (slicerPick || horizontal) objects.general = [{ properties: { ...(horizontal ? { orientation: lit('1D') } : {}), ...(slicerPick ? { filter: { filter: slicerPick } } : {}) } }];
    }
    if ((v.type === 'table' || v.type === 'matrix') && v.format.subtotals === false) objects.subTotals = [{ properties: { rowSubtotals: bool(false), columnSubtotals: bool(false) } }];
    // the Analytics pane: trend line, ratio line, symmetry shading and log scales
    const trendable = ['line', 'area', 'scatter', 'column', 'combo'].includes(v.type);
    if (v.format.trend && trendable) objects.trend = [{ properties: { show: bool(true) } }];
    else if (v.format.trend) skipped.push(`the trend line in "${v.title ?? visualType}" (add it in the Analytics pane)`);
    if (v.format.forecast) skipped.push(`the forecast in "${v.title ?? visualType}" (add it in the Analytics pane of a line chart)`);
    if (v.type === 'scatter') {
      if (v.format.ratioLine) objects.ratioLine = [{ properties: { show: bool(true) } }];
      if (v.format.symmetry) objects.symmetryShading = [{ properties: { show: bool(true) } }];
      if (v.format.logX) objects.categoryAxis = [{ properties: { axisScale: str('log') } }];
      if (v.format.logY) objects.valueAxis = [{ properties: { axisScale: str('log') } }];
    }
    if (v.format.errorBars) skipped.push(`the error bars in "${v.title ?? visualType}" (add them under Error bars in the Analytics pane)`);
    if (v.format.sparkline) skipped.push(`the sparklines in "${v.title ?? visualType}" (in Power BI, open the value's menu in the table and choose Add a sparkline)`);
    let syncGroup: Record<string, unknown> | undefined;
    if (v.type === 'slicer' && (v.format.syncGroup || v.format.allPages)) {
      const key = String(v.format.syncGroup ?? queryState.Values?.projections[0]?.queryRef ?? name);
      if (!syncNames.has(key)) syncNames.set(key, `${String(key).replace(/[^A-Za-z0-9]/g, '').slice(0, 40) || 'Slicer'}${syncNames.size + 1}`);
      syncGroup = { groupName: syncNames.get(key), fieldChanges: true, filterChanges: true };
    }

    // Build singleVisual.projections
    const projections: Record<string, { queryRef: string; active?: boolean }[]> = {};
    for (const [role, data] of Object.entries(queryState)) {
      projections[role] = data.projections.map(p => ({
        queryRef: p.queryRef,
        ...(p.active && visualType !== 'tableEx' ? { active: true } : {}),
      }));
    }

    // Assign short single-letter aliases for each table used in this visual
    const tablesUsed = new Set<string>();
    for (const data of Object.values(queryState)) {
      for (const p of data.projections) {
        const f = p.field as { Column?: { Expression: { SourceRef: { Entity: string } } }; Measure?: { Expression: { SourceRef: { Entity: string } } } };
        const entity = f.Column?.Expression?.SourceRef?.Entity ?? f.Measure?.Expression?.SourceRef?.Entity;
        if (entity) tablesUsed.add(entity);
      }
    }
    const tableToAlias = new Map<string, string>();
    let aliasChar = 'a'.charCodeAt(0);
    for (const t of tablesUsed) {
      tableToAlias.set(t, String.fromCharCode(aliasChar++));
    }

    const fromClause = Array.from(tableToAlias.entries()).map(([entity, alias]) => ({
      Name: alias,
      Entity: entity,
      Type: 0,
    }));

    // Build prototypeQuery.Select
    const selectClause: Record<string, unknown>[] = [];
    const queryRefToIndex = new Map<string, number>();

    for (const data of Object.values(queryState)) {
      for (const p of data.projections) {
        if (!queryRefToIndex.has(p.queryRef)) {
          const idx = selectClause.length;
          queryRefToIndex.set(p.queryRef, idx);
          const f = p.field as { Column?: { Expression: { SourceRef: { Entity: string } }; Property: string }; Measure?: { Expression: { SourceRef: { Entity: string } }; Property: string } };
          const isCol = !!f.Column;
          const entity = isCol ? f.Column!.Expression.SourceRef.Entity : f.Measure!.Expression.SourceRef.Entity;
          const prop = isCol ? f.Column!.Property : f.Measure!.Property;
          const alias = tableToAlias.get(entity) || 'a';
          if (isCol) {
            selectClause.push({
              Column: {
                Expression: { SourceRef: { Source: alias } },
                Property: prop,
              },
              Name: p.queryRef,
              NativeReferenceName: prop,
            });
          } else {
            selectClause.push({
              Measure: {
                Expression: { SourceRef: { Source: alias } },
                Property: prop,
              },
              Name: p.queryRef,
              NativeReferenceName: prop,
            });
          }
        }
      }
    }

    // Build OrderBy
    let orderByClause: Record<string, unknown>[] | undefined;
    if (sortDefinition?.sort?.[0]) {
      const s = sortDefinition.sort[0] as { field: Field; direction: string };
      const isCol = 'Column' in (s.field as object);
      const sf = s.field as { Column?: { Expression: { SourceRef: { Entity: string } }; Property: string }; Measure?: { Expression: { SourceRef: { Entity: string } }; Property: string } };
      const entity = isCol ? sf.Column!.Expression.SourceRef.Entity : sf.Measure!.Expression.SourceRef.Entity;
      const prop = isCol ? sf.Column!.Property : sf.Measure!.Property;
      const alias = tableToAlias.get(entity) || 'a';
      const expr = isCol
        ? { Column: { Expression: { SourceRef: { Source: alias } }, Property: prop } }
        : { Measure: { Expression: { SourceRef: { Source: alias } }, Property: prop } };
      orderByClause = [{
        Direction: s.direction === 'Ascending' ? 1 : 2,
        Expression: expr,
      }];
    }

    const prototypeQuery = {
      Version: 2,
      From: fromClause,
      Select: selectClause,
      ...(orderByClause ? { OrderBy: orderByClause } : {}),
    };

    // Build dataTransforms
    const projectionOrdering: Record<string, number[]> = {};
    const projectionActiveItems: Record<string, { queryRef: string; suppressConcat: boolean }[]> = {};
    const dataRoles: Array<{ Name: string; Projection: number; isActive: boolean }> = [];

    for (const [role, data] of Object.entries(queryState)) {
      projectionOrdering[role] = [];
      const activeItems: { queryRef: string; suppressConcat: boolean }[] = [];
      for (const p of data.projections) {
        const idx = queryRefToIndex.get(p.queryRef)!;
        projectionOrdering[role].push(idx);
        dataRoles.push({
          Name: role,
          Projection: idx,
          isActive: visualType === 'tableEx' ? false : !!p.active,
        });
        if (p.active && visualType !== 'tableEx') {
          activeItems.push({ queryRef: p.queryRef, suppressConcat: false });
        }
      }
      if (activeItems.length && visualType !== 'tableEx') {
        projectionActiveItems[role] = activeItems;
      }
    }

    const queryMetadataSelect = selectClause.map(sel => {
      const isCol = 'Column' in sel;
      const colOrMeasure = (sel.Column ?? sel.Measure) as { Property: string };
      return {
        Restatement: colOrMeasure.Property,
        Name: sel.Name as string,
        Type: isCol ? 2048 : 1,
      };
    });

    const allProjections = Object.values(queryState).flatMap(r => r.projections);
    const selects = selectClause.map((sel, idx) => {
      const isCol = 'Column' in sel;
      const colOrMeasure = (sel.Column ?? sel.Measure) as { Property: string };
      const name = sel.Name as string;
      const roles: Record<string, boolean> = {};
      for (const [role, indices] of Object.entries(projectionOrdering)) {
        if (indices.includes(idx)) roles[role] = true;
      }
      const orig = allProjections.find(p => p.queryRef === name);
      return {
        displayName: orig?.displayName || colOrMeasure.Property,
        queryName: name,
        roles,
        type: { category: null, underlyingType: isCol ? 1 : 259 },
        expr: orig?.field,
      };
    });

    const isTable = visualType === 'tableEx' || visualType === 'pivotTable';
    const query = {
      Commands: [
        {
          SemanticQueryDataShapeCommand: {
            Query: prototypeQuery,
            Binding: {
              Primary: {
                Groupings: [
                  {
                    Projections: selectClause.map((_, i) => i),
                    ...(isTable ? { Subtotal: 1 } : {}),
                  },
                ],
              },
              DataReduction: isTable
                ? { DataVolume: 3, Primary: { Window: { Count: 500 } } }
                : { DataVolume: 4, Primary: { Window: { Count: 1000 } } },
              Version: 1,
            },
            ExecutionMetricsKind: 1,
          },
        },
      ],
    };

    const dataTransforms = {
      ...(Object.keys(objects).length ? { objects } : {}),
      projectionOrdering,
      ...(Object.keys(projectionActiveItems).length ? { projectionActiveItems } : {}),
      queryMetadata: { Select: queryMetadataSelect },
      visualElements: [{ DataRoles: dataRoles }],
      selects,
    };

    const singleVisual: Record<string, unknown> = {
      visualType,
      projections,
      prototypeQuery,
      drillFilterOtherVisuals: true,
      hasDefaultSort: true,
      ...(Object.keys(objects).length ? { objects } : {}),
      ...(title ? { vcObjects: title } : {}),
    };

    const layout = {
      x: position.x,
      y: position.y,
      z: position.z,
      width: position.width,
      height: position.height,
      config: JSON.stringify({
        name,
        layouts: [
          {
            id: 0,
            position,
          },
        ],
        singleVisual,
      }),
      filters: JSON.stringify(filters || []),
      query: JSON.stringify(query),
      dataTransforms: JSON.stringify(dataTransforms),
    };

    const pbir = {
      ...base,
      visual: {
        visualType,
        query: { queryState, ...(sortDefinition ? { sortDefinition } : {}) },
        ...(Object.keys(objects).length ? { objects } : {}),
        ...(title ? { visualContainerObjects: title } : {}),
        ...(syncGroup ? { syncGroup } : {}),
        drillFilterOtherVisuals: true,
      },
      ...(filters.length ? { filterConfig: { filters } } : {}),
    };

    return { pbir, layout };
  }

  // ── report, page order, version and theme ──
  const rt = report.theme;
  const themeName = `MeeBI_${(rt?.name ?? 'Theme').replace(/[^A-Za-z0-9]+/g, '_')}.json`;
  const theme = {
    name: rt ? `MeeBI ${rt.name}` : 'MeeBI',
    dataColors: palette,
    background: rt?.card ?? '#FFFFFF',
    foreground: rt?.foreground ?? '#0F172A',
    tableAccent: rt?.accent ?? palette[0] ?? '#2A78D6',
    ...(rt ? { good: rt.good, bad: rt.bad, neutral: rt.muted } : {}),
    visualStyles: {
      '*': { '*': { background: [{ color: { solid: { color: rt?.card ?? '#FFFFFF' } } }], border: [{ color: { solid: { color: rt?.border ?? '#E2E8F0' } } }] } },
      page: { '*': { background: [{ color: { solid: { color: rt?.background ?? '#F8FAFC' } }, transparency: 0 }] } },
    },
  };
  const reportJson = {
    $schema: PBIR_SCHEMAS.report,
    themeCollection: { customTheme: { name: themeName, reportVersionAtImport: { visual: '2.4.0', report: '3.0.0', page: '2.0.0' }, type: 'RegisteredResources' } },
    resourcePackages: [{ name: 'RegisteredResources', type: 'RegisteredResources', items: [{ name: themeName, path: themeName, type: 'CustomTheme' }] }],
    settings: { useStylableVisualContainerHeader: true, exportDataMode: 'AllowSummarized', defaultDrillFilterOtherVisuals: true, allowChangeFilterTypes: true, useEnhancedTooltips: true, useDefaultAggregateDisplayName: true },
  };
  entries.push(
    { path: `${dir}/definition/version.json`, data: json({ $schema: PBIR_SCHEMAS.version, version: '2.0.0' }) },
    { path: `${dir}/definition/report.json`, data: json(reportJson) },
    { path: `${dir}/definition/pages/pages.json`, data: json({ $schema: PBIR_SCHEMAS.pages, pageOrder: pageNames, ...(pageNames.length ? { activePageName: pageNames[0] } : {}) }) },
    { path: `${dir}/StaticResources/RegisteredResources/${themeName}`, data: json(theme) },
  );
  return { entries, pages: report.pages.length, visuals: visualCount, layoutSections };
}

function serialIso(serial: number): string {
  const ms = Math.round((serial - 25569) * 86400000);
  return new Date(ms).toISOString().slice(0, 19);
}

export type { Workbook };
