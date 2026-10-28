import { normalizeLanguage, unresolvedReportRequirements } from '../languageInput';
// A report page described in words, one visual a line, the way a brief or an assignment sets it:
//
//   Page 1 - Executive Performance Overview
//   - KPI Cards: Total Sales, Total Profit, Profit Margin %, Order Count, Sales YoY %
//   - Filled Map: Total Profit by Country (diverging colours: red = loss, green = profit)
//   - Line and Clustered Column: Total Sales (columns) and Profit Margin % (line) by Calendar Year
//   - Slicers: Calendar Year, Market, Segment, Category
//
// Each line is read for its chart (the words before the colon) and its measures and fields (the
// words after), with the roles a line can give: (X), (Y), Size =, Legend =, Details =, (columns),
// (line), Top N, conditional formatting, diverging colours, drill-through and tooltip pages. Nothing
// here knows any particular brief: it is the same reader as Ask, applied line by line.

import type { Model } from '../model';
import type { Reply } from './types';
import type { FieldRef, VisualType, Visual } from '../types';
import { readMeasures, visualFor, chartNamed, type Build, type BuildVisual, type BuildMeasure, type BuildPage } from './measureAsk';
import { contextOf, calendarOf, dateDim, dimOf, numberFormatOf, type Ctx, type Metric, type Dim } from './metrics';

const LINE = /^\s*(?:[-*•]|\d+[.)])?\s*([A-Za-z0-9][A-Za-z0-9 &/%+()-]{1,48}?)\s*(?::|\s[-\u2013\u2014=]\s|\s?[\u2013\u2014]\s?)\s*(.+)$/;
/** "Page name: Sales Overview", "Title - Sales Overview" */
const NAMED = /^\s*[-*•]?\s*(?:page\s*(?:name|title)?|title|dashboard\s*(?:name|title)?)\s*(?::|\s[-\u2013\u2014=]\s)\s*(.+?)\s*$/i;
/** "on a new page called Sales Overview" */
const CALLED = /\b(?:on|in|to)\s+(?:a\s+)?(?:new|fresh|separate|another)\s+(?:report\s+)?page\s+(?:called|named|titled)\s+["'\u201c]?([^"'\u201d\n.,;:]+?)["'\u201d]?\s*(?:[.,;:]|$)/im;
const PAGE = /^\s*(?:page\s*\d+\s*(?:[-:\u2013\u2014]\s*)?)(.*)$/i;

export interface SpecLine { kind: string; body: string }

/** Lines of a page spec ("Kind: what it shows"); null when the text is not one. */
export function specLines(text: string): { page?: string; lines: SpecLine[]; pages: { page?: string; lines: SpecLine[] }[] } | null {
  text = normalizeLanguage(text);
  const pages: { page?: string; lines: SpecLine[] }[] = [];
  let cur: { page?: string; lines: SpecLine[] } = { lines: [] };
  for (const raw of text.split(/\r?\n|(?<=\.)\s+(?=-\s)/)) {
    const ln = raw.trim();
    if (!ln) continue;
    const nm = NAMED.exec(ln);
    if (nm && !/^\s*page\s*\d/i.test(ln)) { if (!cur.page) cur.page = nm[1].replace(/^["'\u201c]|["'\u201d]$/g, ''); continue; }
    const pg = PAGE.exec(ln);
    if (pg && /^\s*page\s*\d/i.test(ln)) { if (cur.lines.length || cur.page) pages.push(cur); cur = { page: pg[1].trim() || undefined, lines: [] }; continue; }
    const m = LINE.exec(ln);
    const prev = cur.lines[cur.lines.length - 1];
    // a line wrapped by the editor it came from carries on the one before
    if (prev && !/^\s*(?:[-*•]|\d+[.)])\s/.test(raw) && !(m && kindOf(m[1])) && /^\s/.test(raw)) { prev.body = `${prev.body} ${ln}`; continue; }
    if (m && kindOf(m[1])) cur.lines.push({ kind: m[1].trim(), body: m[2].trim() });
    else if (/^\s*[-*•]?\s*drill ?through page\b/i.test(ln) || /^\s*[-*•]?\s*(add\s+)?(a\s+)?tooltip (report )?page\b/i.test(ln)) cur.lines.push({ kind: /tooltip/i.test(ln) ? 'tooltip page' : 'drillthrough page', body: ln.replace(/^\s*[-*•]\s*/, '') });
  }
  if (cur.lines.length || cur.page) pages.push(cur);
  // "put them on a new page called Overview"
  const called = CALLED.exec(text);
  if (called?.[1] && pages[0] && !pages[0].page) pages[0].page = called[1].trim();
  const all = pages.flatMap(p => p.lines);
  // one line is a spec only when written as "Bar: Bottom 10 products by Total Profit"
  const oneChart = all.length === 1 && text.trim().split(/\r?\n/).length === 1 && /^\s*[-*•]?\s*[A-Za-z][A-Za-z0-9 &/%+-]{1,48}?\s*:/.test(text);
  if (!all.length || (all.length < 2 && !oneChart && !pages.some(p => p.page))) return null;
  return { page: pages[0]?.page, lines: pages[0]?.lines ?? [], pages };
}

export function kindOf(label: string): VisualType | 'cards' | 'slicers' | 'drill' | 'tooltip' | null {
  const l = label.toLowerCase();
  if (/\bkpi\s*(cards?|tiles?)\b|\bkpis\b|\bcards?\b|\b(kpi|summary|headline)\s+(numbers|figures|tiles)\b/.test(l) && !/multi ?row/.test(l)) return 'cards';
  if (/\bslicers?\b|^\s*filters?\s*$/.test(l)) return 'slicers';
  if (/drill ?through/.test(l)) return 'drill';
  if (/tooltip/.test(l)) return 'tooltip';
  if (/matrix|heat ?map/.test(l)) return 'matrix';
  return chartNamed(`${l} chart`) ?? null;
}

/** Fields named in a list ("Calendar Year, Market, Segment"): columns, or years of the main date. */
function fieldsIn(c: Ctx, body: string): FieldRef[] {
  const out: FieldRef[] = [];
  for (const part of body.split(/,|\band\b/i).map(x => x.trim()).filter(Boolean)) {
    const p = part.toLowerCase().replace(/[^a-z0-9 -]/g, '').trim();
    const lvl = /\byear\b/.test(p) ? 'year' : /\bmonth\b/.test(p) ? 'month' : /\bquarter\b/.test(p) ? 'quarter' : undefined;
    if (lvl && c.orderDate) { out.push(datePart(c, { table: c.tableId, column: c.orderDate.name, dateLevel: lvl })); continue; }
    const col = c.f.sheetCols.find(x => x.name.toLowerCase() === p) ?? c.f.sheetCols.find(x => x.name.toLowerCase().replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ') === p.replace(/-/g, ' ')) ?? c.f.sheetCols.find(x => p.includes(x.name.toLowerCase()));
    if (col) out.push({ table: c.tableId, column: col.name });
  }
  return out;
}

/** A year or quarter of the order date, as the marked Calendar table's column when the order date is related to one. */
function datePart(c: Ctx, f: FieldRef): FieldRef {
  if (!c.calendar || !f.dateLevel || f.table !== c.tableId || f.column !== c.orderDate?.name) return f;
  const want = f.dateLevel === 'year' ? /^(calendar\s*)?year$/i : f.dateLevel === 'quarter' ? /^(calendar\s*)?(quarter|qtr)$/i : null;
  const col = want && c.calendar.headers.find(h => want.test(String(h).trim()));
  return col ? { table: c.calendar.tableId, column: col } : f;
}

/** A measure already in the model ("Pass Rate %", made from the brief), used as it is. */
function modelMetric(m: { id: string; name: string; formula: string; format?: string }): Metric {
  return { key: `measure:${m.id}`, label: m.name, fmt: /%/.test(`${m.format ?? ''} ${m.name}`) ? 'pct' : 'num', calc: () => NaN, dax: m.formula, deps: [] };
}
const norm = (x: string) => x.toLowerCase().replace(/\s+/g, ' ').trim();
/** The model's measures named in the words, longest name first, without one inside another. */
function modelMetricsIn(model: Model, body: string): Metric[] {
  const text = ` ${norm(body)} `;
  const hits: { at: number; end: number; m: Metric }[] = [];
  for (const m of [...model.wb.measures].sort((a, b) => b.name.length - a.name.length)) {
    const n = norm(m.name);
    if (n.length < 3) continue;
    const at = text.indexOf(n);
    if (at < 0 || /[a-z0-9]/.test(text[at - 1]) || /[a-z0-9]/.test(text[at + n.length])) continue;
    if (hits.some(h => at < h.end && at + n.length > h.at)) continue;
    hits.push({ at, end: at + n.length, m: modelMetric(m) });
  }
  return hits.sort((a, b) => a.at - b.at).map(h => h.m);
}

/** One measure per item of a list ("Total Sales, Profit Margin %, Sales YoY %"), each read on its own so one item's words never change another. */
function eachMetric(c: Ctx, model: Model, body: string): Metric[] {
  const out: Metric[] = [];
  for (const part of body.split(/,|;|\band\b/i).map(x => x.trim()).filter(Boolean)) {
    const read = readMeasures(part, model, { ...c, scope: [], notes: [] });
    const ms = read?.r.metrics ?? [];
    const top = ms.filter(m => !ms.some(o => o.key !== m.key && o.deps.some(d => d.key === m.key)));
    let pick = top[top.length - 1] ?? ms[ms.length - 1];
    // the item is the name of a measure in the model that the reader took for something else
    const own = model.wb.measures.find(m => norm(m.name) === norm(part));
    if (own && (!pick || norm(pick.label) !== norm(own.name))) pick = modelMetric(own);
    if (pick && !out.some(m => m.key === pick!.key)) out.push(pick);
  }
  return out;
}

/** The parts of a list that are columns of the data, and the rest. */
function splitList(c: Ctx, body: string): { cols: FieldRef[]; rest: string } {
  const cols: FieldRef[] = [], rest: string[] = [];
  for (const part of body.split(/,/).map(x => x.trim()).filter(Boolean)) {
    const p = part.toLowerCase().replace(/\s+/g, ' ');
    const col = c.f.sheetCols.find(x => x.name.toLowerCase() === p && !(x.p.type === 'number' && x.p.role !== 'id'));
    if (col) cols.push({ table: c.tableId, column: col.name }); else rest.push(part);
  }
  return { cols, rest: rest.join(', ') };
}

const vtypeNeedsMeasures = (k: string | null | undefined) => !!k && k !== 'slicers' && k !== 'scatter';
const mref = (m: Metric): FieldRef => ({ measure: `@${m.label}`, label: m.label });
const fieldName = (f: FieldRef) => (f.dateLevel ? f.dateLevel.charAt(0).toUpperCase() + f.dateLevel.slice(1) : f.column ?? '');
function addMeasures(into: BuildMeasure[], ms: Metric[]) {
  const visit = (m: Metric) => { if (into.some(x => x.name === m.label)) return; for (const d of m.deps) visit(d); into.push({ name: m.label, formula: m.dax, format: numberFormatOf(m.fmt), folder: m.time ? 'Time' : m.fmt === 'pct' ? 'Ratios' : 'KPIs' }); };
  for (const m of ms) visit(m);
}

/** One line of a spec as visuals. */
function lineVisuals(c: Ctx, model: Model, ln: SpecLine, build: Build, words: string[]): BuildVisual[] {
  const kind = kindOf(ln.kind);
  const body = ln.body;
  const title = `${body.replace(/\s*\([^)]*\)\s*/g, ' ').replace(/\s+/g, ' ').trim()}`;
  if (kind === 'slicers') {
    const fs = fieldsIn(c, body);
    if (fs.length) words.push(`${fs.length} slicer${fs.length === 1 ? '' : 's'}: ${fs.map(fieldName).join(', ')}`);
    return fs.map(f => ({ type: 'slicer', title: fieldName(f), category: [f], values: [], filters: [], format: { slicerStyle: 'dropdown' } } as BuildVisual));
  }
  if (kind === 'cards') {
    const ms = eachMetric(c, model, body);
    addMeasures(build.measures, ms);
    if (ms.length) words.push(`${ms.length} card${ms.length === 1 ? '' : 's'}: ${ms.map(m => m.label).join(', ')}`);
    return ms.map(m => ({ type: 'card', title: m.label, category: [], values: [mref(m)], filters: [], format: { showLegend: false } } as BuildVisual));
  }
  // "Market, Ship Mode, Avg Days to Deliver, % Late Deliveries (conditional formatting on % Late Deliveries)"
  if (kind === 'table') {
    const { cols, rest } = splitList(c, body.replace(/\([^)]*\)/g, ' '));
    const ms = eachMetric(c, model, rest);
    if (cols.length && ms.length) {
      addMeasures(build.measures, ms);
      const v = { type: 'table', title, category: cols, values: ms.map(mref), filters: [], format: {} } as BuildVisual;
      const cf = /conditional formatting on ([^)]+)/i.exec(body);
      if (cf) { const t = eachMetric(c, model, cf[1])[0]; if (t) { addMeasures(build.measures, [t]); v.format = { ...v.format, cfColumns: { [t.label]: /diverg/i.test(body) ? 'diverging' : /bars?\b/i.test(cf[1]) ? 'bars' : 'scale' } }; } }
      words.push(`table of ${[...cols.map(f => f.column), ...ms.map(m => m.label)].join(', ')}`);
      return [v];
    }
  }
  // "Market → Region (rows) × Category (columns) showing Profit Margin %"
  if (kind === 'matrix' && /\(\s*rows?\s*\)/i.test(body)) {
    const rowsW = /^(.*?)\(\s*rows?\s*\)/i.exec(body)![1];
    const colsW = /(?:×|\bx\b|\bby\b|,)?\s*([^×()]*?)\s*\(\s*columns?\s*\)/i.exec(body)?.[1];
    const valW = /\b(?:showing|with|values?\s*=?)\s+(.+)$/i.exec(body)?.[1] ?? body;
    const rows = fieldsIn(c, rowsW.replace(/→|->|>|\bthen\b/g, ','));
    const across = colsW ? fieldsIn(c, colsW)[0] : undefined;
    const ms = eachMetric(c, model, valW.replace(/\([^)]*\)/g, ' '));
    if (rows.length && ms.length) {
      addMeasures(build.measures, ms);
      const heat = /heat ?map|conditional|colou?r/i.test(`${ln.kind} ${body}`);
      words.push(`matrix of ${ms.map(m => m.label).join(', ')} with ${rows.map(f => f.dateLevel ? 'Year' : f.column).join(' then ')} down the rows${across ? ` and ${across.dateLevel ? 'Year' : across.column} across` : ''}${heat ? ', coloured as a heatmap' : ''}`);
      return [{ type: 'matrix', title: `${ms.map(m => m.label).join(', ')} by ${[...rows, ...(across ? [across] : [])].map(f => f.dateLevel ? 'Year' : f.column).join(' and ')}`, category: rows, ...(across ? { series: across } : {}), values: ms.map(mref), filters: [], format: { stepped: true, ...(heat ? { colorScale: true } : {}), ...(/diverg/i.test(body) ? { diverging: true } : {}) } } as BuildVisual];
    }
  }
  const read = readMeasures(body.replace(/\((?:columns?|bars?|line|y|x)\)/gi, ' '), model, { ...c, rows: c.rows, scope: [], notes: [] });
  if (!read) return [];
  const { r } = read;
  // measures of the model named on the line ("Pass Rate % by Result") that the reader did not take as they are
  const named = vtypeNeedsMeasures(kind) ? modelMetricsIn(model, body.split(/\s+(?:by|per|across|over)\s+/i)[0]) : [];
  if (named.length && !named.every(n => r.metrics.some(m => norm(m.label) === norm(n.label)))) r.metrics = named;
  addMeasures(build.measures, r.metrics);
  const dims: Dim[] = r.splits[0] ?? [];
  const vtype = (kind as VisualType) ?? undefined;
  if (vtype === 'scatter') {
    // roles: "A (Y) vs B (X), Size = C, Legend = D, Details = E"
    const role = (re: RegExp) => { const m = re.exec(body); return m ? m[1].trim() : undefined; };
    const yWords = role(/([^,;]+?)\s*\(\s*y\s*\)/i), xWords = role(/(?:vs\.?|versus|against)?\s*([^,;(]+?)\s*\(\s*x\s*\)/i);
    const sizeW = role(/size\s*=\s*([^,;)]+)/i), legendW = role(/legend\s*=\s*([^,;)]+)/i), detailW = role(/details?\s*=\s*([^,;)]+)/i);
    const one = (w?: string) => (w ? readMeasures(w, model, { ...c, scope: [], notes: [] })?.r.metrics[0] : undefined);
    const y = one(yWords) ?? r.metrics[0], x = one(xWords) ?? r.metrics[1], size = one(sizeW);
    const legend = legendW ? fieldsIn(c, legendW)[0] : undefined, detail = detailW ? fieldsIn(c, detailW)[0] : dims[0]?.col ? { table: c.tableId, column: dims[0].col.name } : undefined;
    if (!x || !y || !detail) return [];
    addMeasures(build.measures, [x, y, ...(size ? [size] : [])]);
    words.push(`scatter of ${y.label} against ${x.label}${size ? ` sized by ${size.label}` : ''}${legend ? ` coloured by ${legend.column}` : ''}, one dot per ${detail.column}`);
    return [{ type: 'scatter', title: `${y.label} vs ${x.label}`, category: [detail], values: [mref(x)], secondary: [mref(y)], ...(size ? { size: mref(size) } : {}), ...(legend ? { series: legend } : {}), filters: [], format: { showLegend: !!legend } } as BuildVisual];
  }
  if (!r.metrics.length) return [];
  let ms = r.metrics;
  // "Total Sales (columns) and Profit Margin % (line)"
  if (vtype === 'combo' || vtype === 'comboStacked') {
    const lineWords = /([^,]+?)\s*\(\s*line\s*\)/i.exec(body)?.[1];
    if (lineWords) { const lm = readMeasures(lineWords, model, { ...c, scope: [], notes: [] })?.r.metrics[0]; if (lm) ms = [...ms.filter(m => m.key !== lm.key), lm]; }
  }
  const cols = build.columns;
  const v = visualFor(c, dims, ms, cols, vtype, title, { dir: r.dir, n: r.n });
  if (!v) return [];
  if (vtype === 'combo' && ms.length >= 2 && !ms.some(m => m.fmt === 'pct')) { v.values = ms.slice(0, -1).map(mref); v.secondary = [mref(ms[ms.length - 1])]; }
  if (/diverg|red\s*=|green\s*=/i.test(body)) v.format = { ...v.format, diverging: true };
  if (/heat ?map/i.test(ln.kind) || /heat ?map|conditional/i.test(body)) v.format = { ...v.format, colorScale: true };
  const cf = /conditional formatting on ([^)]+)/i.exec(body);
  if (cf) { const target = readMeasures(cf[1], model, { ...c, scope: [], notes: [] })?.r.metrics[0]; if (target) v.format = { ...v.format, cfColumns: { [target.label]: 'scale' } }; }
  v.category = v.category.map(f => datePart(c, f));
  if (v.series) v.series = datePart(c, v.series);
  if (r.n && v.category[0] && ms[0]) { v.filters = [{ field: v.category[0], topN: { n: r.n, by: mref(ms[0]), bottom: r.dir === 'asc' } }]; v.sort = { by: 'value', dir: r.dir === 'asc' ? 'asc' : 'desc' }; }
  words.push(`${(VISUAL_WORDS[v.type] ?? v.type)} of ${ms.map(m => m.label).join(', ')}${dims.length ? ` by ${dims.map(d => d.label).join(' and ')}` : ''}${r.n && v.filters[0]?.topN ? `, with a Top N filter keeping the ${r.dir === 'asc' ? 'bottom' : 'top'} ${r.n} by ${ms[0].label}` : ''}`);
  return [v];
}

const VISUAL_WORDS: Partial<Record<VisualType, string>> = { combo: 'line and clustered column', filledMap: 'filled map', matrix: 'matrix', table: 'table', bar: 'bar chart', column: 'column chart', line: 'line chart', card: 'card', slicer: 'slicer', scatter: 'scatter chart' };

/** A whole page (or several) built from a spec. Null when the text is not a spec. */
export { eachMetric };
export function answerSpec(text: string, model: Model): Reply | null {
  const spec = specLines(text);
  if (!spec) return null;
  const unresolved = unresolvedReportRequirements(text);
  if (unresolved.length) return { text: 'This report brief has unresolved analytical requirements. No dashboard has been built.', points: unresolved, followUps: [], confidence: 1 };
  const c = contextOf(model, text);
  if (!c) return null;
  // a marked date table on the order date: years and time measures come from it, as in a prepared model
  c.calendar = calendarOf(c);
  const build: Build = { tableId: c.tableId, measures: [], columns: [], visuals: [], pages: [] };
  const said: string[] = [];
  spec.pages.forEach((pg, n) => {
    const visuals: BuildVisual[] = [];
    const words: string[] = [];
    const extra: BuildPage[] = [];
    for (const ln of pg.lines) {
      const kind = kindOf(ln.kind);
      if (kind === 'drill' || kind === 'tooltip') {
        // "Drillthrough page on Country showing its sales, profit, discount and delivery KPIs"
        const on = /\bon\s+([A-Za-z][A-Za-z -]{1,30}?)\s+(?:showing|with|that|for)\b/i.exec(ln.body)?.[1] ?? /\b(?:on|for)\s+([A-Za-z][A-Za-z -]{1,30})/i.exec(ln.body)?.[1];
        const field = on ? fieldsIn(c, on)[0] : undefined;
        const what = /\b(?:showing|with)\s+(.+)$/i.exec(ln.body)?.[1] ?? 'sales, profit, profit margin, average discount and % late deliveries';
        const ms = eachMetric(c, model, what.replace(/\b(?:its|their|the)\b/gi, ' ').replace(/\bkpis?\b|\bmeasures?\b/gi, ' ').replace(/\bdelivery\b/gi, 'avg days to deliver, % late deliveries').replace(/\bdiscounts?\b/gi, 'average discount'));
        addMeasures(build.measures, ms);
        const cards = ms.map((m, k) => ({ type: 'card', title: m.label, category: [], values: [mref(m)], filters: [], format: {}, layout: { x: (k % 4) * 3, y: Math.floor(k / 4) * 3, w: 3, h: 3 } } as BuildVisual));
        extra.push({ name: kind === 'tooltip' ? `${field?.column ?? 'Details'} tooltip` : `${field?.column ?? 'Details'} details`, visuals: cards, ...(field ? (kind === 'tooltip' ? { tooltip: true } : { drillThrough: [field] }) : {}) });
        said.push(`a ${kind === 'tooltip' ? 'tooltip' : 'drill-through'} page${field ? ` on ${field.column}` : ''} with ${ms.map(m => m.label).join(', ')}`);
        continue;
      }
      visuals.push(...lineVisuals(c, model, ln, build, words));
    }
    // one chart goes on the page in view; a page of them gets a page of its own
    if (n === 0) { build.visuals = visuals; build.page = pg.page ?? (visuals.length > 1 || spec.pages.length > 1 ? 'Dashboard' : undefined); }
    else if (visuals.length) build.pages!.push({ name: pg.page ?? `Page ${n + 1}`, visuals });
    build.pages!.push(...extra);
    if (words.length) said.push(`${pg.page ? `"${pg.page}": ` : ''}${words.join('; ')}`);
  });
  layoutSpec(build.visuals);
  for (const p of build.pages!) if (!p.visuals.some(v => v.layout)) layoutSpec(p.visuals);
  if (!build.visuals.length && !build.pages!.length) return null;
  const nV = build.visuals.length + build.pages!.reduce((t, p) => t + p.visuals.length, 0);
  // measures the model already has are used as they are, not made again
  const have = build.measures.filter(m => model.measureByName(m.name));
  const fresh = build.measures.length - have.length;
  const nPages = build.pages!.length + (build.visuals.length ? 1 : 0);
  if (have.length) said.push(`Uses the measures already in the model: ${have.map(m => m.name).join(', ')}`);
  if (fresh) said.push(`Makes ${fresh} new measure${fresh === 1 ? '' : 's'}: ${build.measures.filter(m => !have.includes(m)).map(m => `${m.name} = ${m.formula}`).join('; ')}`);
  if (c.calendar) said.push(`Years and year on year measures use the ${c.calendar.name} table`);
  return {
    text: `I read ${nV} visual${nV === 1 ? '' : 's'}${nPages > 1 ? ` on ${nPages} pages` : build.page ? ` for a new page "${build.page}"` : ''} with ${fresh} new measure${fresh === 1 ? '' : 's'}${have.length ? ` and ${have.length} already in the model` : ''}. Press Build to make them in the report.`,
    points: said.map(s => s.charAt(0).toUpperCase() + s.slice(1) + '.'),
    followUps: [], confidence: 0.9, build,
  };
}

/** Spread tiles over the 12 grid columns of a row (more rows when there are many): widths add up to the row. */
function row(vs: BuildVisual[], y: number, h: number, most: number): number {
  for (let at = 0; at < vs.length; at += most) {
    const part = vs.slice(at, at + most);
    const base = Math.floor(12 / part.length), extra = 12 - base * part.length;
    let x = 0;
    part.forEach((v, k) => { const w = base + (k < extra ? 1 : 0); v.layout = { x, y, w, h }; x += w; });
    y += h;
  }
  return y;
}

/** Slicers in a filter bar along the top, cards in a row under it, then the charts two to a row. */
export function layoutSpec(vs: BuildVisual[]) {
  const cards = vs.filter(v => v.type === 'card' || v.type === 'multiCard' || v.type === 'kpi' || v.type === 'gauge');
  const slicers = vs.filter(v => v.type === 'slicer');
  const rest = vs.filter(v => !cards.includes(v) && !slicers.includes(v));
  let y = row(slicers, 0, 2, 6);
  y = row(cards, y, 3, 6);
  rest.forEach((v, k) => {
    const alone = k === rest.length - 1 && k % 2 === 0;
    v.layout = { x: alone ? 0 : (k % 2) * 6, y: y + Math.floor(k / 2) * 8, w: alone ? 12 : 6, h: 8 };
  });
}

export { dateDim, dimOf };
export type { Visual };

