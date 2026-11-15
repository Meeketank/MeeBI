// Sheet charts as real Excel charts (DrawingML chart parts) and back.
//
// Writing: every chart on a sheet becomes a c:chartSpace part that points at
// the cells it is drawn from, so Excel opens it as an ordinary editable chart
// that redraws when the numbers change. Charts built from fields (counts or
// totals per value) have no cells to point at, so their summary goes on a
// hidden "Chart data" sheet and the chart points there. Chart types Excel
// does not have are written as the closest type it does have.
//
// Reading: the chart parts of an .xlsx come back as sheet charts over the
// same cells, with type, titles, legend, data labels and series colours.

import type { Range, Raw, Sheet, SheetChart, SheetChartType, Workbook, Value, ChartSeriesRef } from '../engine/types';
import { isError } from '../engine/types';
import type { CalcEngine } from '../engine/calc';
import { chartLayout, dataForChart, rangeCells, type CellReader, type ChartLayout } from '../engine/sheetChart';
import { colToLetters, parseRange, quoteSheetName, newId } from '../engine/address';
import { formatValue, isDateFormat } from '../engine/format';
import { getStyle, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../engine/workbook';

export const EMU = 9525;
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unxml = (t: string) => t.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&#(\d+);/g, (_, d) => String.fromCharCode(+d)).replace(/&amp;/g, '&');

// ── planning: which cells each chart points at ───────────────────────────

export interface PlanPart { ref?: string; values: (string | number | null)[] }
export interface PlanSeries { name: { ref?: string; text: string }; cat?: PlanPart; val: PlanPart }
export interface ChartPlan { chart: SheetChart; sheetIndex: number; series: PlanSeries[] }

export function cellReader(wb: Workbook, engine: CalcEngine, sheetId: string): CellReader {
  const sheet = wb.sheets.find(s => s.id === sheetId);
  return {
    value: (r, c) => engine.getValue(sheetId, r, c),
    text: (r, c) => { const v = engine.getValue(sheetId, r, c); return sheet ? formatValue(v, getStyle(sheet, r, c)?.nf).text : String(v ?? ''); },
    isDate: (r, c) => typeof engine.getValue(sheetId, r, c) === 'number' && !!sheet && isDateFormat(getStyle(sheet, r, c)?.nf),
  };
}

const numOf = (v: Value): number | null => (typeof v === 'number' ? v : typeof v === 'boolean' ? +v : typeof v === 'string' && v.trim() !== '' && !isNaN(+v) ? +v : isError(v) ? null : null);
const abs = (r: number, c: number) => `$${colToLetters(c)}$${r + 1}`;

/** Series references for a plain range chart, following the same layout MeeBI draws it with. */
export function seriesFromLayout(sheetName: string, read: CellReader, L: ChartLayout): PlanSeries[] {
  const q = quoteSheetName(sheetName) + '!';
  const at = (r: number, c: number): [number, number] => (L.seriesInRows ? [c, r] : [r, c]);
  const [b1, b2] = L.body;
  const line = (c: number) => { const [ra, ca] = at(b1, c), [rb, cb] = at(b2, c); return q + abs(ra, ca) + (ra === rb && ca === cb ? '' : ':' + abs(rb, cb)); };
  const cells = (c: number) => { const out: [number, number][] = []; for (let r = b1; r <= b2; r++) out.push(at(r, c)); return out; };
  const cat: PlanPart | undefined = L.cats !== null ? { ref: line(L.cats), values: cells(L.cats).map(([r, c]) => read.text(r, c)) } : undefined;
  return L.series.map((c, i) => ({
    name: L.header !== null ? { ref: q + abs(...at(L.header, c)), text: read.text(...at(L.header, c)) } : { text: `Series ${i + 1}` },
    cat,
    val: { ref: line(c), values: cells(c).map(([r, cc]) => numOf(read.value(r, cc))) },
  }));
}

/** Pick a name for the hidden sheet that holds summaries of charts built from fields. */
export function helperSheetName(wb: Workbook, also: string[] = []): string {
  const taken = new Set([...wb.sheets.map(s => s.name), ...also].map(n => n.toLowerCase()));
  let name = 'Chart data';
  for (let i = 2; taken.has(name.toLowerCase()); i++) name = `Chart data ${i}`;
  return name;
}

/**
 * Plan every chart in the workbook. Charts drawn straight from a range point at it; the
 * others get a block on the helper sheet (returned as rows to write).
 */
export function planCharts(wb: Workbook, engine: CalcEngine, helperName: string): { plans: ChartPlan[]; helperRows: Raw[][] } {
  const plans: ChartPlan[] = [];
  const helperRows: Raw[][] = [];
  wb.sheets.forEach((sheet, sheetIndex) => {
    for (const ch of sheet.charts ?? []) {
      if (ch.blank) continue;
      const src = wb.sheets.find(s => s.id === ch.source.sheetId);
      if (!src) continue;
      const read = cellReader(wb, engine, src.id);
      const kind = excelKind(ch.type);
      if (ch.series?.length && !ch.summarize && ch.type !== 'histogram' && ch.type !== 'boxWhisker') {
        const q = quoteSheetName(src.name) + '!';
        const refOf = (rg: Range) => q + abs(rg.r1, rg.c1) + (rg.r1 === rg.r2 && rg.c1 === rg.c2 ? '' : ':' + abs(rg.r2, rg.c2));
        let series: PlanSeries[] = ch.series.map((s, i) => ({
          name: s.nameAt ? { ref: q + abs(s.nameAt.r, s.nameAt.c), text: read.text(s.nameAt.r, s.nameAt.c) } : { text: s.name ?? `Series ${i + 1}` },
          cat: s.cats ? { ref: refOf(s.cats), values: rangeCells(s.cats).map(([r, c]) => read.text(r, c)) } : undefined,
          val: { ref: refOf(s.vals), values: rangeCells(s.vals).map(([r, c]) => numOf(read.value(r, c))) },
        }));
        if (kind.family === 'pie' || kind.family === 'doughnut') series = series.slice(0, 1);
        plans.push({ chart: ch, sheetIndex, series });
        continue;
      }
      if (!ch.summarize && ch.type !== 'histogram' && ch.type !== 'boxWhisker') {
        const L = chartLayout(read, ch.source.range, ch.seriesInRows, ch.categoriesFirst);
        if (!L.series.length) continue;
        let series = seriesFromLayout(src.name, read, L);
        if (kind.family === 'pie' || kind.family === 'doughnut') series = series.slice(0, 1);
        plans.push({ chart: ch, sheetIndex, series });
        continue;
      }
      // a summary: the numbers MeeBI shows go on the helper sheet
      const d = dataForChart(read, ch);
      if (!d.series.length || !d.categories.length) continue;
      const r0 = helperRows.length;
      helperRows.push(['', ...d.series.map(s => s.name)]);
      d.categories.forEach((cat, i) => helperRows.push([cat, ...d.series.map(s => s.values[i])]));
      helperRows.push([]);
      const q = quoteSheetName(helperName) + '!';
      const n = d.categories.length;
      const cat: PlanPart = { ref: `${q}${abs(r0 + 1, 0)}:${abs(r0 + n, 0)}`, values: d.categories };
      let series: PlanSeries[] = d.series.map((s, i) => ({
        name: { ref: q + abs(r0, i + 1), text: s.name }, cat,
        val: { ref: `${q}${abs(r0 + 1, i + 1)}:${abs(r0 + n, i + 1)}`, values: s.values },
      }));
      if (kind.family === 'pie' || kind.family === 'doughnut') series = series.slice(0, 1);
      plans.push({ chart: ch, sheetIndex, series });
    }
  });
  return { plans, helperRows };
}

// ── chart types ──────────────────────────────────────────────────────────

type Family = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'bubble' | 'radar';
export interface ExcelKind { family: Family; dir?: 'col' | 'bar'; grouping?: 'clustered' | 'stacked' | 'percentStacked' | 'standard'; markers?: boolean; smooth?: boolean; filled?: boolean; lines?: boolean; combo?: 'line' | 'area'; gap?: number }

/** The Excel chart closest to each MeeBI chart type. */
export function excelKind(t: SheetChartType): ExcelKind {
  switch (t) {
    case 'column': return { family: 'bar', dir: 'col', grouping: 'clustered' };
    case 'stackedColumn': return { family: 'bar', dir: 'col', grouping: 'stacked' };
    case 'percentColumn': return { family: 'bar', dir: 'col', grouping: 'percentStacked' };
    case 'bar': case 'funnel': return { family: 'bar', dir: 'bar', grouping: 'clustered' };
    case 'stackedBar': return { family: 'bar', dir: 'bar', grouping: 'stacked' };
    case 'percentBar': return { family: 'bar', dir: 'bar', grouping: 'percentStacked' };
    case 'histogram': return { family: 'bar', dir: 'col', grouping: 'clustered', gap: 5 };
    case 'pareto': case 'waterfall': case 'treemap': case 'heatmap': case 'kpi': case 'boxWhisker': return { family: 'bar', dir: 'col', grouping: 'clustered' };
    case 'line': case 'stepLine': return { family: 'line', grouping: 'standard' };
    case 'lineMarkers': case 'stock': return { family: 'line', grouping: 'standard', markers: true };
    case 'smoothLine': return { family: 'line', grouping: 'standard', smooth: true };
    case 'stackedLine': return { family: 'line', grouping: 'stacked' };
    case 'area': return { family: 'area', grouping: 'standard' };
    case 'stackedArea': return { family: 'area', grouping: 'stacked' };
    case 'percentArea': return { family: 'area', grouping: 'percentStacked' };
    case 'combo': return { family: 'bar', dir: 'col', grouping: 'clustered', combo: 'line' };
    case 'comboArea': return { family: 'bar', dir: 'col', grouping: 'clustered', combo: 'area' };
    case 'pie': case 'polarArea': return { family: 'pie' };
    case 'donut': case 'halfDonut': case 'sunburst': case 'gauge': return { family: 'doughnut' };
    case 'scatter': return { family: 'scatter' };
    case 'scatterLines': return { family: 'scatter', lines: true };
    case 'bubble': return { family: 'bubble' };
    case 'radar': return { family: 'radar', markers: true };
    case 'filledRadar': return { family: 'radar', filled: true };
  }
}

// ── writing chart XML ────────────────────────────────────────────────────

const rich = (text: string, size = 1400, bold = true) =>
  `<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="${bold ? 1 : 0}"/></a:pPr><a:r><a:rPr lang="en-US" sz="${size}" b="${bold ? 1 : 0}"/><a:t>${esc(text)}</a:t></a:r></a:p></c:rich></c:tx>`;
const titleXml = (text: string, size = 1400) => `<c:title>${rich(text, size)}<c:overlay val="0"/></c:title>`;
const hexOf = (c: string) => c.replace('#', '').slice(0, 6).toUpperCase();
const fill = (c: string) => `<a:solidFill><a:srgbClr val="${hexOf(c)}"/></a:solidFill>`;

function strData(tag: string, p: PlanPart): string {
  const pts = p.values.map((v, i) => (v === null || v === undefined ? '' : `<c:pt idx="${i}"><c:v>${esc(String(v))}</c:v></c:pt>`)).join('');
  const cache = `<c:strCache><c:ptCount val="${p.values.length}"/>${pts}</c:strCache>`;
  return p.ref ? `<c:${tag}><c:strRef><c:f>${esc(p.ref)}</c:f>${cache}</c:strRef></c:${tag}>` : `<c:${tag}><c:strLit><c:ptCount val="${p.values.length}"/>${pts}</c:strLit></c:${tag}>`;
}
function numData(tag: string, p: PlanPart, fmt = 'General'): string {
  const pts = p.values.map((v, i) => (typeof v === 'number' && isFinite(v) ? `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>` : '')).join('');
  const cache = `<c:formatCode>${esc(fmt)}</c:formatCode><c:ptCount val="${p.values.length}"/>${pts}`;
  return p.ref ? `<c:${tag}><c:numRef><c:f>${esc(p.ref)}</c:f><c:numCache>${cache}</c:numCache></c:numRef></c:${tag}>` : `<c:${tag}><c:numLit>${cache}</c:numLit></c:${tag}>`;
}
const serName = (s: PlanSeries) => (s.name.ref
  ? `<c:tx><c:strRef><c:f>${esc(s.name.ref)}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${esc(s.name.text)}</c:v></c:pt></c:strCache></c:strRef></c:tx>`
  : `<c:tx><c:v>${esc(s.name.text)}</c:v></c:tx>`);
const dLbls = (on: boolean, pct = false) => `<c:dLbls><c:showLegendKey val="0"/><c:showVal val="${on && !pct ? 1 : 0}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="${on && pct ? 1 : 0}"/><c:showBubbleSize val="0"/></c:dLbls>`;
const noMarker = '<c:marker><c:symbol val="none"/></c:marker>';
const marker = (c?: string) => `<c:marker><c:symbol val="circle"/><c:size val="5"/>${c ? `<c:spPr>${fill(c)}<a:ln>${fill(c)}</a:ln></c:spPr>` : ''}</c:marker>`;
const lineSp = (c?: string, w = 28575) => (c ? `<c:spPr><a:ln w="${w}" cap="rnd">${fill(c)}<a:round/></a:ln></c:spPr>` : '');
const trend = '<c:trendline><c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>';

interface AxisOpts { catTitle?: string; valTitle?: string; gridlines: boolean; horizontal?: boolean; percent?: boolean; xy?: boolean }
function axesXml(o: AxisOpts): string {
  const tx = (t?: string) => (t ? titleXml(t, 1000) : '');
  const grid = o.gridlines ? '<c:majorGridlines><c:spPr><a:ln w="9525">' + fill('#E2E8F0') + '</a:ln></c:spPr></c:majorGridlines>' : '';
  const catPos = o.horizontal ? 'l' : 'b', valPos = o.horizontal ? 'b' : 'l';
  if (o.xy) {
    return `<c:valAx><c:axId val="500100"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${tx(o.catTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500200"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`
      + `<c:valAx><c:axId val="500200"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>${grid}${tx(o.valTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500100"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`;
  }
  return `<c:catAx><c:axId val="500100"/><c:scaling><c:orientation val="${o.horizontal ? 'maxMin' : 'minMax'}"/></c:scaling><c:delete val="0"/><c:axPos val="${catPos}"/>${tx(o.catTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500200"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`
    + `<c:valAx><c:axId val="500200"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${valPos}"/>${grid}${tx(o.valTitle)}<c:numFmt formatCode="${o.percent ? '0%' : 'General'}" sourceLinked="${o.percent ? 0 : 1}"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500100"/><c:crosses val="${o.horizontal ? 'max' : 'autoZero'}"/><c:crossBetween val="between"/></c:valAx>`;
}

/** Where MeeBI puts the legend when the chart does not say (same rule the chart drawing uses). */
function legendOf(ch: SheetChart, nSeries: number): 'top' | 'bottom' | 'right' | 'none' {
  if (ch.legend) return ch.legend;
  const t = ch.type;
  if (t === 'pie' || t === 'donut' || t === 'halfDonut' || t === 'polarArea') return 'right';
  return nSeries > 1 && !['treemap', 'sunburst', 'heatmap', 'stock', 'bubble', 'scatter', 'scatterLines'].includes(t) ? 'bottom' : 'none';
}

/** The c:chartSpace part for one planned chart. */
export function chartSpaceXml(plan: ChartPlan, palette: string[] = []): string {
  const ch = plan.chart;
  const k = excelKind(ch.type);
  const color = (i: number): string | undefined => ch.colors?.[i] || palette[i % (palette.length || 1)];
  const S = plan.series;
  const cat = (s: PlanSeries) => (s.cat ? strData('cat', s.cat) : '');
  const labels = !!ch.dataLabels;
  const head = (s: PlanSeries, i: number) => `<c:idx val="${i}"/><c:order val="${i}"/>${serName(s)}`;
  let plot = '';
  let axes = '';
  const valTitle = ch.yTitle, catTitle = ch.xTitle;
  const grid = !ch.noGridlines;
  const trendOk = !!ch.trendline && (k.grouping === 'clustered' || k.grouping === 'standard' || k.family === 'scatter');
  if (k.family === 'bar') {
    const bars = k.combo ? S.slice(0, 1) : S;
    const sers = bars.map((s, i) => `<c:ser>${head(s, i)}${color(i) ? `<c:spPr>${fill(color(i)!)}</c:spPr>` : ''}<c:invertIfNegative val="0"/>${trendOk && i === 0 ? trend : ''}${cat(s)}${numData('val', s.val)}</c:ser>`).join('');
    const stackedish = k.grouping === 'stacked' || k.grouping === 'percentStacked';
    plot += `<c:barChart><c:barDir val="${k.dir}"/><c:grouping val="${k.grouping}"/><c:varyColors val="0"/>${sers}${dLbls(labels)}<c:gapWidth val="${k.gap ?? 150}"/>${stackedish ? '<c:overlap val="100"/>' : ''}<c:axId val="500100"/><c:axId val="500200"/></c:barChart>`;
    if (k.combo && S.length > 1) {
      const rest = S.slice(1).map((s, j) => {
        const i = j + 1;
        return k.combo === 'line'
          ? `<c:ser>${head(s, i)}${lineSp(color(i))}${noMarker}${cat(s)}${numData('val', s.val)}<c:smooth val="0"/></c:ser>`
          : `<c:ser>${head(s, i)}${color(i) ? `<c:spPr>${fill(color(i)!)}</c:spPr>` : ''}${cat(s)}${numData('val', s.val)}</c:ser>`;
      }).join('');
      plot += k.combo === 'line'
        ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${rest}${dLbls(labels)}<c:marker val="1"/><c:axId val="500100"/><c:axId val="500200"/></c:lineChart>`
        : `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${rest}${dLbls(labels)}<c:axId val="500100"/><c:axId val="500200"/></c:areaChart>`;
    }
    axes = axesXml({ catTitle, valTitle, gridlines: grid, horizontal: k.dir === 'bar', percent: k.grouping === 'percentStacked' });
  } else if (k.family === 'line') {
    const sers = S.map((s, i) => `<c:ser>${head(s, i)}${lineSp(color(i))}${k.markers ? marker(color(i)) : noMarker}${trendOk && i === 0 ? trend : ''}${cat(s)}${numData('val', s.val)}<c:smooth val="${k.smooth ? 1 : 0}"/></c:ser>`).join('');
    plot = `<c:lineChart><c:grouping val="${k.grouping}"/><c:varyColors val="0"/>${sers}${dLbls(labels)}<c:marker val="1"/><c:axId val="500100"/><c:axId val="500200"/></c:lineChart>`;
    axes = axesXml({ catTitle, valTitle, gridlines: grid, percent: k.grouping === 'percentStacked' });
  } else if (k.family === 'area') {
    const sers = S.map((s, i) => `<c:ser>${head(s, i)}${color(i) ? `<c:spPr>${fill(color(i)!)}</c:spPr>` : ''}${cat(s)}${numData('val', s.val)}</c:ser>`).join('');
    plot = `<c:areaChart><c:grouping val="${k.grouping}"/><c:varyColors val="0"/>${sers}${dLbls(labels)}<c:axId val="500100"/><c:axId val="500200"/></c:areaChart>`;
    axes = axesXml({ catTitle, valTitle, gridlines: grid, percent: k.grouping === 'percentStacked' });
  } else if (k.family === 'pie' || k.family === 'doughnut') {
    const s = S[0];
    const n = s.val.values.length;
    const pts = Array.from({ length: n }, (_, i) => (color(i) ? `<c:dPt><c:idx val="${i}"/><c:bubble3D val="0"/><c:spPr>${fill(color(i)!)}<a:ln w="19050">${fill('#FFFFFF')}</a:ln></c:spPr></c:dPt>` : '')).join('');
    const ser = `<c:ser>${head(s, 0)}${pts}${cat(s)}${numData('val', s.val)}</c:ser>`;
    plot = k.family === 'pie'
      ? `<c:pieChart><c:varyColors val="1"/>${ser}${dLbls(labels)}<c:firstSliceAng val="0"/></c:pieChart>`
      : `<c:doughnutChart><c:varyColors val="1"/>${ser}${dLbls(labels)}<c:firstSliceAng val="${ch.type === 'halfDonut' || ch.type === 'gauge' ? 270 : 0}"/><c:holeSize val="55"/></c:doughnutChart>`;
  } else if (k.family === 'scatter' || k.family === 'bubble') {
    // the first series holds X, the rest are Y (bubble: X, Y and size)
    const hasX = S.length > 1;
    const xPart = hasX ? S[0].val : undefined;
    if (k.family === 'bubble') {
      const y = hasX ? S[1] : S[0];
      const size = S[2];
      const ser = `<c:ser>${head(y, 0)}${color(0) ? `<c:spPr>${fill(color(0)!)}</c:spPr>` : ''}<c:invertIfNegative val="0"/>${xPart ? numData('xVal', xPart) : ''}${numData('yVal', y.val)}${size ? numData('bubbleSize', size.val) : numData('bubbleSize', { values: y.val.values.map(() => 1) })}<c:bubble3D val="0"/></c:ser>`;
      plot = `<c:bubbleChart><c:varyColors val="0"/>${ser}${dLbls(labels)}<c:bubbleScale val="100"/><c:showNegBubbles val="0"/><c:axId val="500100"/><c:axId val="500200"/></c:bubbleChart>`;
    } else {
      const ys = hasX ? S.slice(1) : S;
      const sers = ys.map((s, i) => `<c:ser>${head(s, i)}${k.lines ? lineSp(color(i), 19050) : '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>'}${marker(color(i))}${trendOk && i === 0 ? trend : ''}${xPart ? numData('xVal', xPart) : ''}${numData('yVal', s.val)}<c:smooth val="0"/></c:ser>`).join('');
      plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers}${dLbls(labels)}<c:axId val="500100"/><c:axId val="500200"/></c:scatterChart>`;
    }
    axes = axesXml({ catTitle, valTitle, gridlines: grid, xy: true });
  } else if (k.family === 'radar') {
    const sers = S.map((s, i) => `<c:ser>${head(s, i)}${k.filled ? (color(i) ? `<c:spPr>${fill(color(i)!)}</c:spPr>` : '') : lineSp(color(i))}${k.filled ? '' : marker(color(i))}${cat(s)}${numData('val', s.val)}</c:ser>`).join('');
    plot = `<c:radarChart><c:radarStyle val="${k.filled ? 'filled' : 'marker'}"/><c:varyColors val="0"/>${sers}${dLbls(labels)}<c:axId val="500100"/><c:axId val="500200"/></c:radarChart>`;
    axes = axesXml({ catTitle, valTitle, gridlines: grid });
  }
  const leg = legendOf(ch, S.length);
  const legend = leg === 'none' ? '' : `<c:legend><c:legendPos val="${leg === 'top' ? 't' : leg === 'bottom' ? 'b' : 'r'}"/><c:overlay val="0"/></c:legend>`;
  const title = ch.title ? titleXml(ch.title) + '<c:autoTitleDeleted val="0"/>' : '<c:autoTitleDeleted val="1"/>';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    + '<c:roundedCorners val="0"/>'
    + `<c:chart>${title}<c:plotArea><c:layout/>${plot}${axes}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>`
    + '<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>'
    + '</c:chartSpace>';
}

// ── placing charts on sheets ─────────────────────────────────────────────

/** Pixel offset from A1 to a cell plus an offset in EMUs, as drawing anchors want it. */
export function pixelToCell(sheet: Sheet, x: number, y: number): { col: number; colOff: number; row: number; rowOff: number } {
  let c = 0, px = 0;
  while (c < 16000) { const w = sheet.hiddenCols[c] ? 0 : sheet.colWidths[c] ?? DEFAULT_COL_WIDTH; if (px + w > x) break; px += w; c++; }
  let r = 0, py = 0;
  while (r < 1_048_000) { const h = sheet.hiddenRows[r] ? 0 : sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT; if (py + h > y) break; py += h; r++; }
  return { col: c, colOff: Math.round((x - px) * EMU), row: r, rowOff: Math.round((y - py) * EMU) };
}

/** Pixel position of a drawing anchor point. */
export function cellToPixel(sheet: Sheet, col: number, colOff: number, row: number, rowOff: number): { x: number; y: number } {
  let x = 0, y = 0;
  for (let c = 0; c < col; c++) x += sheet.hiddenCols[c] ? 0 : sheet.colWidths[c] ?? DEFAULT_COL_WIDTH;
  for (let r = 0; r < row; r++) y += sheet.hiddenRows[r] ? 0 : sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
  return { x: Math.round(x + colOff / EMU), y: Math.round(y + rowOff / EMU) };
}

function anchorXml(sheet: Sheet, ch: SheetChart, id: number, rid: string): string {
  const a = pixelToCell(sheet, ch.x, ch.y), b = pixelToCell(sheet, ch.x + ch.w, ch.y + ch.h);
  const pt = (tag: string, p: typeof a) => `<xdr:${tag}><xdr:col>${p.col}</xdr:col><xdr:colOff>${p.colOff}</xdr:colOff><xdr:row>${p.row}</xdr:row><xdr:rowOff>${p.rowOff}</xdr:rowOff></xdr:${tag}>`;
  return `<xdr:twoCellAnchor editAs="oneCell">${pt('from', a)}${pt('to', b)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${esc(ch.title || `Chart ${id}`)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
}

type Zip = import('jszip');
const REL_DRAWING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
const REL_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';

/** Add a relationship to a .rels file (made when missing); returns the new id. */
export async function addRel(zip: Zip, relsPath: string, type: string, target: string, prefix = 'rIdMee'): Promise<string> {
  const f = zip.file(relsPath);
  let xml = f ? await f.async('string') : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  let n = 1;
  while (xml.includes(`Id="${prefix}${n}"`)) n++;
  const id = `${prefix}${n}`;
  xml = xml.replace(/<\/Relationships>\s*$/, `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`);
  if (!/<Relationships[^>]*>/.test(xml)) xml = xml.replace('<Relationships/>', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`);
  zip.file(relsPath, xml);
  return id;
}

/** Register a part in [Content_Types].xml. */
export async function addOverride(zip: Zip, partName: string, contentType: string) {
  const ct = await zip.file('[Content_Types].xml')!.async('string');
  if (ct.includes(`PartName="${partName}"`)) return;
  zip.file('[Content_Types].xml', ct.replace('</Types>', `<Override PartName="${partName}" ContentType="${contentType}"/></Types>`));
}

/** Put an element into a worksheet at the place the schema wants it (before the first of `before`). */
export function insertInWorksheet(xml: string, el: string, before: string[]): string {
  let at = -1;
  for (const tag of before) { const i = xml.indexOf('<' + tag); if (i >= 0 && (at < 0 || i < at)) at = i; }
  if (at < 0) at = xml.lastIndexOf('</worksheet>');
  return xml.slice(0, at) + el + xml.slice(at);
}

const relTarget = (rels: string, id: string) => new RegExp(`<Relationship\\b[^>]*\\bId="${id}"[^>]*>`).exec(rels)?.[0].match(/Target="([^"]+)"/)?.[1];

/** Write the planned charts into a finished .xlsx (as a JSZip). */
export async function addNativeCharts(zip: Zip, sheets: Sheet[], plans: ChartPlan[], palette: (ch: SheetChart) => string[] = () => []) {
  if (!plans.length) return;
  let chartNo = 1;
  while (zip.file(`xl/charts/chart${chartNo}.xml`)) chartNo++;
  const bySheet = new Map<number, ChartPlan[]>();
  for (const p of plans) bySheet.set(p.sheetIndex, [...(bySheet.get(p.sheetIndex) ?? []), p]);
  for (const [si, list] of bySheet) {
    const sheetPath = `xl/worksheets/sheet${si + 1}.xml`;
    const sheetFile = zip.file(sheetPath);
    if (!sheetFile) continue;
    let sheetXml = await sheetFile.async('string');
    const sheetRelsPath = `xl/worksheets/_rels/sheet${si + 1}.xml.rels`;
    // reuse the drawing ExcelJS made for pictures, or start one
    let drawingPath: string | null = null;
    const existing = /<drawing\b[^>]*r:id="([^"]+)"/.exec(sheetXml)?.[1];
    if (existing) {
      const rels = await zip.file(sheetRelsPath)?.async('string');
      const t = rels ? relTarget(rels, existing) : undefined;
      if (t) drawingPath = 'xl/' + t.replace(/^(\.\.\/)+/, '').replace(/^\/?xl\//, '');
    }
    if (!drawingPath) {
      let d = 1;
      while (zip.file(`xl/drawings/drawing${d}.xml`)) d++;
      drawingPath = `xl/drawings/drawing${d}.xml`;
      zip.file(drawingPath, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"></xdr:wsDr>');
      await addOverride(zip, '/' + drawingPath, 'application/vnd.openxmlformats-officedocument.drawing+xml');
      const rid = await addRel(zip, sheetRelsPath, REL_DRAWING, '../drawings/' + drawingPath.split('/').pop());
      sheetXml = insertInWorksheet(sheetXml, `<drawing r:id="${rid}"/>`, ['legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst']);
      if (!/xmlns:r=/.test(sheetXml.slice(0, sheetXml.indexOf('>', sheetXml.indexOf('<worksheet'))))) sheetXml = sheetXml.replace('<worksheet', '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"');
      zip.file(sheetPath, sheetXml);
    }
    const drawingRels = drawingPath.replace(/([^/]+)$/, '_rels/$1.rels');
    let drawing = await zip.file(drawingPath)!.async('string');
    let anchors = '';
    let id = 1000;
    for (const plan of list) {
      const name = `chart${chartNo++}.xml`;
      zip.file(`xl/charts/${name}`, chartSpaceXml(plan, palette(plan.chart)));
      await addOverride(zip, `/xl/charts/${name}`, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml');
      const rid = await addRel(zip, drawingRels, REL_CHART, `../charts/${name}`);
      anchors += anchorXml(sheets[si], plan.chart, id++, rid);
    }
    drawing = drawing.replace(/<\/xdr:wsDr>\s*$/, anchors + '</xdr:wsDr>');
    zip.file(drawingPath, drawing);
  }
}

// ── reading charts back ──────────────────────────────────────────────────

export interface ReadChart { chart: Omit<SheetChart, 'source' | 'x' | 'y' | 'w' | 'h' | 'id'>; refs: string[]; seriesInRows: boolean; /** each series' own references */ series?: ReadSeries[] }
/** One series as the file names its cells: values, categories (or X values) and the name (a cell or typed text). */
export interface ReadSeries { val: string; cat?: string; tx?: string; txText?: string }

export const strip = (xml: string) => xml.replace(/<(\/?)[A-Za-z0-9]+:/g, '<$1');
const val = (xml: string, tag: string) => new RegExp(`<${tag}\\b[^>]*\\bval="([^"]*)"`).exec(xml)?.[1];
export const texts = (xml: string) => [...xml.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(m => unxml(m[1])).join('');
export const colorIn = (xml: string | undefined) => { const v = xml ? /<srgbClr\b[^>]*val="([0-9A-Fa-f]{6})"/.exec(xml)?.[1] : undefined; return v ? '#' + v.toLowerCase() : undefined; };

/** Text of a title element (rich text or the cached text of a cell reference). */
export function titleText(t: string | undefined): string | undefined {
  if (!t) return undefined;
  const fromRich = texts(t);
  if (fromRich) return fromRich;
  const cached = /<v>([\s\S]*?)<\/v>/.exec(t)?.[1];
  return cached ? unxml(cached) : undefined;
}

/** Cut the first balanced tag block (open to matching close) out of xml after `from`. */
export function block(xml: string, tag: string, from = 0): { text: string; end: number } | null {
  const open = new RegExp(`<${tag}(?=[\\s>/])`, 'g');
  open.lastIndex = from;
  const m = open.exec(xml);
  if (!m) return null;
  const selfClose = xml.indexOf('>', m.index);
  if (xml[selfClose - 1] === '/') return { text: xml.slice(m.index, selfClose + 1), end: selfClose + 1 };
  let depth = 0;
  const re = new RegExp(`<(/?)${tag}(?=[\\s>/])[^>]*?(/?)>`, 'g');
  re.lastIndex = m.index;
  let x: RegExpExecArray | null;
  while ((x = re.exec(xml))) {
    if (x[2] === '/') continue;
    depth += x[1] ? -1 : 1;
    if (depth === 0) return { text: xml.slice(m.index, re.lastIndex), end: re.lastIndex };
  }
  return null;
}
export const blocks = (xml: string, tag: string) => { const out: string[] = []; let at = 0; for (;;) { const b = block(xml, tag, at); if (!b) return out; out.push(b.text); at = b.end; } };

/** One c:chartSpace part as a sheet chart (null when it has no cell references to draw from). */
export function parseChartXml(raw: string): ReadChart | null {
  const xml = strip(raw);
  const chartEl = block(xml, 'chart')?.text ?? xml;
  const plotArea = block(chartEl, 'plotArea')?.text ?? '';
  const beforePlot = chartEl.slice(0, chartEl.indexOf('<plotArea'));
  const groups: { kind: string; body: string }[] = [];
  for (const kind of ['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart', 'pieChart', 'pie3DChart', 'ofPieChart', 'doughnutChart', 'scatterChart', 'bubbleChart', 'radarChart', 'stockChart']) {
    for (const b of blocks(plotArea, kind)) groups.push({ kind, body: b });
  }
  if (!groups.length) return null;
  groups.sort((a, b) => plotArea.indexOf(a.body) - plotArea.indexOf(b.body));
  const g0 = groups[0];
  const fam = g0.kind.replace(/3D/, '').replace('Chart', '');
  const grouping = val(g0.body, 'grouping') ?? 'standard';
  const pre = grouping === 'stacked' ? 'stacked' : grouping === 'percentStacked' ? 'percent' : '';
  let type: SheetChartType = 'column';
  const sers = groups.flatMap(g => blocks(g.body, 'ser'));
  const scatterHasLines = (s: string) => { const sp = block(s, 'spPr')?.text ?? ''; return !/<ln\b[^>]*>\s*<noFill\/>/.test(sp); };
  if (fam === 'bar') {
    const horizontal = val(g0.body, 'barDir') === 'bar';
    type = (pre ? pre + (horizontal ? 'Bar' : 'Column') : horizontal ? 'bar' : 'column') as SheetChartType;
    const second = groups[1]?.kind;
    if (second && /line/.test(second)) type = 'combo';
    else if (second && /area/.test(second)) type = 'comboArea';
  } else if (fam === 'line' || fam === 'stock') {
    const smooth = sers.some(s => val(s, 'smooth') === '1');
    const markers = sers.some(s => { const mk = block(s, 'marker')?.text; return !!mk && val(mk, 'symbol') !== 'none'; });
    type = pre === 'stacked' || pre === 'percent' ? 'stackedLine' : smooth ? 'smoothLine' : markers || fam === 'stock' ? 'lineMarkers' : 'line';
    if (groups[1] && /bar/.test(groups[1].kind)) type = 'combo';
  } else if (fam === 'area') {
    type = (pre ? pre + 'Area' : 'area') as SheetChartType;
    if (groups[1] && /bar/.test(groups[1].kind)) type = 'comboArea';
  } else if (fam === 'pie' || fam === 'ofPie') type = 'pie';
  else if (fam === 'doughnut') type = 'donut';
  else if (fam === 'scatter') type = sers.some(scatterHasLines) ? 'scatterLines' : 'scatter';
  else if (fam === 'bubble') type = 'bubble';
  else if (fam === 'radar') type = val(g0.body, 'radarStyle') === 'filled' ? 'filledRadar' : 'radar';

  // references: category / X first, then values, then series names
  const refs: string[] = [];
  const f = (s: string, tag: string) => { const b = block(s, tag)?.text; return b ? /<f>([\s\S]*?)<\/f>/.exec(b)?.[1] : undefined; };
  const valRefs: string[] = [];
  const colors: string[] = [];
  const pieLike = type === 'pie' || type === 'donut';
  const perSeries: ReadSeries[] = [];
  sers.forEach((s, i) => {
    {
      const v0 = f(s, 'val') ?? f(s, 'yVal');
      const txBlock = block(s, 'tx')?.text;
      const typed = txBlock && !/<f>/.test(txBlock) ? /<v>([\s\S]*?)<\/v>/.exec(txBlock)?.[1] : undefined;
      if (v0) perSeries.push({ val: unxml(v0), cat: (() => { const c0 = f(s, 'cat') ?? f(s, 'xVal'); return c0 ? unxml(c0) : undefined; })(), tx: (() => { const t0 = f(s, 'tx'); return t0 ? unxml(t0) : undefined; })(), txText: typed !== undefined ? unxml(typed) : undefined });
    }
    const c = f(s, 'cat') ?? f(s, 'xVal');
    if (c && i === 0) refs.push(unxml(c));
    const v = f(s, 'val') ?? f(s, 'yVal');
    if (v) { refs.push(unxml(v)); valRefs.push(unxml(v)); }
    const t = f(s, 'tx');
    if (t) refs.push(unxml(t));
    if (fam === 'bubble') { const z = f(s, 'bubbleSize'); if (z) refs.push(unxml(z)); }
    if (pieLike) for (const dp of blocks(s, 'dPt')) { const ix = +(val(dp, 'idx') ?? -1); const col = colorIn(block(dp, 'spPr')?.text); if (ix >= 0 && col) colors[ix] = col; }
    else { const sp = block(s, 'spPr')?.text; const col = colorIn(sp) ?? colorIn(block(block(s, 'marker')?.text ?? '', 'spPr')?.text); if (col) colors[i] = col; }
  });
  if (!valRefs.length) return null;
  // series run along rows when a value reference spans columns of one row
  const firstVal = parseRange(valRefs[0].replace(/^.*!/, ''));
  const seriesInRows = !!firstVal && firstVal.r1 === firstVal.r2 && firstVal.c2 > firstVal.c1;

  const out: ReadChart['chart'] = { type };
  const title = titleText(block(beforePlot, 'title')?.text);
  if (title) out.title = title;
  // axis titles: the category (or X) axis and the value (or Y) axis
  for (const ax of [...blocks(plotArea, 'catAx'), ...blocks(plotArea, 'dateAx'), ...blocks(plotArea, 'valAx')]) {
    const t = titleText(block(ax, 'title')?.text);
    const isVal = ax.startsWith('<valAx');
    const pos = val(ax, 'axPos');
    const horizontal = type === 'bar' || type === 'stackedBar' || type === 'percentBar';
    const xy = fam === 'scatter' || fam === 'bubble';
    const isX = xy ? pos === 'b' || pos === 't' : !isVal;
    if (t) { if (isX) out.xTitle = t; else out.yTitle = t; }
    if (isVal && (!xy || !isX) && !/<majorGridlines/.test(ax) && !pieLike) out.noGridlines = true;
    void horizontal;
  }
  const legend = block(chartEl, 'legend')?.text;
  const lp = legend ? val(legend, 'legendPos') : undefined;
  out.legend = !legend ? 'none' : lp === 't' ? 'top' : lp === 'b' ? 'bottom' : 'right';
  const lbl = groups.some(g => { const d = block(g.body, 'dLbls')?.text ?? sers.map(s => block(s, 'dLbls')?.text ?? '').join(''); return /<showVal val="1"/.test(d) || /<showPercent val="1"/.test(d); });
  if (lbl) out.dataLabels = true;
  if (sers.some(s => /<trendline\b/.test(s))) out.trendline = true;
  if (colors.some(Boolean)) out.colors = Array.from(colors, c => c ?? '');
  if (out.type === 'donut' && val(g0.body, 'firstSliceAng') === '270') out.type = 'halfDonut';
  return { chart: out, refs, seriesInRows, series: perSeries };
}

/** Sheet and range a reference points at ("'My data'!$A$1:$B$9"). */
export function splitRef(ref: string): { sheet?: string; range: Range } | null {
  const m = /^(?:(?:'((?:[^']|'')+)'|([^!]+))!)?(.+)$/.exec(ref.trim().replace(/^\(|\)$/g, ''));
  if (!m) return null;
  const range = parseRange(m[3].split(',')[0]);
  if (!range) return null;
  const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
  return { sheet, range };
}

export interface ChartAnchor { rid: string; x: number; y: number; w: number; h: number }

/** Chart frames in a drawing part, with their positions in pixels. */
export function drawingCharts(drawingXml: string, sheet: Sheet): ChartAnchor[] {
  const xml = strip(drawingXml);
  const out: ChartAnchor[] = [];
  for (const kind of ['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor']) {
    for (const a of blocks(xml, kind)) {
      const rid = /<chart\b[^>]*\bid="([^"]+)"/.exec(a)?.[1];
      if (!rid) continue;
      const pt = (tag: string) => { const b = block(a, tag)?.text; if (!b) return null; const n = (t: string) => +(new RegExp(`<${t}>(-?\\d+)</${t}>`).exec(b)?.[1] ?? 0); return cellToPixel(sheet, n('col'), n('colOff'), n('row'), n('rowOff')); };
      const ext = /<ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/.exec(a);
      let from = pt('from');
      if (!from) { const p = /<pos\b[^>]*x="(\d+)"[^>]*y="(\d+)"/.exec(a); from = p ? { x: Math.round(+p[1] / EMU), y: Math.round(+p[2] / EMU) } : { x: 0, y: 0 }; }
      const to = pt('to');
      const w = to ? to.x - from.x : ext ? Math.round(+ext[1] / EMU) : 480;
      const h = to ? to.y - from.y : ext ? Math.round(+ext[2] / EMU) : 288;
      out.push({ rid, x: from.x, y: from.y, w: Math.max(120, w), h: Math.max(80, h) });
    }
  }
  return out;
}

/** A sheet chart from a parsed chart part, its references resolved to sheets (by name). */
export function toSheetChart(rc: ReadChart, at: ChartAnchor, host: Sheet, sheetByName: (name: string) => Sheet | undefined): SheetChart | null {
  let target: Sheet | undefined;
  let box: Range | null = null;
  for (const ref of rc.refs) {
    const p = splitRef(ref);
    if (!p) continue;
    const sh = p.sheet ? sheetByName(p.sheet) : host;
    if (!sh) continue;
    if (!target) target = sh;
    if (sh !== target) continue;
    const r = p.range;
    box = box ? { r1: Math.min(box.r1, r.r1), c1: Math.min(box.c1, r.c1), r2: Math.max(box.r2, r.r2), c2: Math.max(box.c2, r.c2) } : { ...r };
  }
  if (!target || !box) return null;
  // the series with their own cells, when all of them are on the chart's source sheet
  let series: ChartSeriesRef[] | undefined = [];
  for (const s of rc.series ?? []) {
    const v = splitRef(s.val);
    const vs = v && (v.sheet ? sheetByName(v.sheet) : host);
    if (!v || vs !== target) { series = undefined; break; }
    const one: ChartSeriesRef = { vals: v.range };
    if (s.cat) { const c = splitRef(s.cat); if (c && (c.sheet ? sheetByName(c.sheet) : host) === target) one.cats = c.range; }
    if (s.tx) { const t = splitRef(s.tx); if (t && (t.sheet ? sheetByName(t.sheet) : host) === target) one.nameAt = { r: t.range.r1, c: t.range.c1 }; }
    else if (s.txText !== undefined) one.name = s.txText;
    series.push(one);
  }
  return { id: newId('ch'), ...rc.chart, source: { sheetId: target.id, range: box }, seriesInRows: rc.seriesInRows || undefined, ...(series?.length ? { series } : {}), x: at.x, y: at.y, w: at.w, h: at.h };
}
