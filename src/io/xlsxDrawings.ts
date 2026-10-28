// The rest of what an .xlsx draws over its cells, and the parts the import
// report counts: pictures, shapes and text boxes in a sheet's drawing, the
// Excel 2016 chart kinds (waterfall, treemap, funnel, histogram and the rest,
// kept in chartEx parts), sparklines in a worksheet's extensions, and the
// relationships of the workbook's data model.

import type { Sheet, SheetChartType, SheetObject, ShapeKind, Sparkline } from '../engine/types';
import { parseRange, newId } from '../engine/address';
import { strip, block, blocks, texts, colorIn, titleText, cellToPixel, EMU, type ReadChart } from './xlsxCharts';

export interface DrawnBox { x: number; y: number; w: number; h: number }

/** Where an anchor (two-cell, one-cell or absolute) puts its contents, in pixels. */
function anchorBox(a: string, sheet: Sheet): DrawnBox {
  const pt = (tag: string) => { const b = block(a, tag)?.text; if (!b) return null; const n = (t: string) => +(new RegExp(`<${t}>(-?\\d+)</${t}>`).exec(b)?.[1] ?? 0); return cellToPixel(sheet, n('col'), n('colOff'), n('row'), n('rowOff')); };
  const ext = /<ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/.exec(a);
  let from = pt('from');
  if (!from) { const p = /<pos\b[^>]*x="(\d+)"[^>]*y="(\d+)"/.exec(a); from = p ? { x: Math.round(+p[1] / EMU), y: Math.round(+p[2] / EMU) } : { x: 0, y: 0 }; }
  const to = pt('to');
  const w = to ? to.x - from.x : ext ? Math.round(+ext[1] / EMU) : 120;
  const h = to ? to.y - from.y : ext ? Math.round(+ext[2] / EMU) : 80;
  return { x: from.x, y: from.y, w: Math.max(8, w), h: Math.max(8, h) };
}

const PRESET: Record<string, ShapeKind> = {
  rect: 'rect', roundRect: 'roundRect', ellipse: 'ellipse', triangle: 'triangle', rtTriangle: 'rightTriangle', diamond: 'diamond',
  pentagon: 'pentagon', homePlate: 'pentagon', hexagon: 'hexagon', star5: 'star', rightArrow: 'arrowRight', leftArrow: 'arrowLeft',
  upArrow: 'arrowUp', downArrow: 'arrowDown', chevron: 'chevron', wedgeRectCallout: 'callout', wedgeRoundRectCallout: 'callout',
  line: 'line', straightConnector1: 'line', heart: 'heart', plus: 'plus', mathPlus: 'plus',
};

export interface DrawingPicture extends DrawnBox { rid: string; name?: string; alt?: string }
export interface DrawingContents {
  pictures: DrawingPicture[];
  /** shapes, text boxes and lines made into sheet objects */
  objects: SheetObject[];
  /** shape kinds MeeBI doesn't have, drawn as a rectangle (their Excel names) */
  reshaped: string[];
  /** grouped shapes (left out: their pieces are laid out inside the group) */
  groups: number;
  /** drawn things that are neither pictures nor shapes (ink, OLE frames) */
  other: number;
  /** shapes that run a macro */
  controls: number;
}

/** Pictures, shapes and text boxes in a drawing part (charts are read by drawingCharts). */
export function drawingContents(drawingXml: string, sheet: Sheet): DrawingContents {
  // the fallback of an Excel 2016 chart is a text box saying the chart can't be shown: not a shape of its own
  const xml = strip(drawingXml).replace(/<Fallback\b[\s\S]*?<\/Fallback>/g, '');
  const out: DrawingContents = { pictures: [], objects: [], reshaped: [], groups: 0, other: 0, controls: 0 };
  for (const kind of ['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor']) {
    for (const a of blocks(xml, kind)) {
      if (/<graphicFrame\b/.test(a)) continue;               // a chart
      const box = anchorBox(a, sheet);
      if (/<grpSp\b/.test(a)) { out.groups++; continue; }
      const pic = block(a, 'pic')?.text;
      if (pic) {
        const rid = /<blip\b[^>]*\bembed="([^"]+)"/.exec(pic)?.[1];
        const nv = /<cNvPr\b[^>]*>/.exec(pic)?.[0] ?? '';
        if (rid) out.pictures.push({ rid, ...box, name: attrOf(nv, 'name'), alt: attrOf(nv, 'descr') });
        else out.other++;
        continue;
      }
      const sp = block(a, 'sp')?.text ?? block(a, 'cxnSp')?.text;
      if (!sp) { out.other++; continue; }
      // form controls (Excel 2010+ draws them here too; the report counts them from their own parts)
      if (/<compatExt\b/.test(a)) continue;
      if (/\bmacro="[^"]+"/.test(sp)) { out.controls++; continue; }
      const txBox = /<cNvSpPr\b[^>]*txBox="1"/.test(sp);
      const prst = /<prstGeom\b[^>]*prst="([^"]+)"/.exec(sp)?.[1] ?? (sp.startsWith('<cxnSp') ? 'line' : 'rect');
      const text = blocks(sp, 'p').map(p => texts(p)).join('\n').trim();
      const spPr = block(sp, 'spPr')?.text ?? '';
      const fill = /<noFill\/>/.test(spPr.replace(/<ln\b[\s\S]*?<\/ln>/g, '')) ? 'transparent' : colorIn(spPr.replace(/<ln\b[\s\S]*?<\/ln>/g, ''));
      const stroke = colorIn(block(spPr, 'ln')?.text);
      const rPr = /<(?:rPr|defRPr)\b[^>]*>/.exec(sp)?.[0] ?? '';
      const sz = attrOf(rPr, 'sz');
      const algn = /<pPr\b[^>]*algn="(l|ctr|r)"/.exec(sp)?.[1];
      const o: SheetObject = { id: newId('obj'), kind: txBox ? 'textbox' : 'shape', ...box };
      if (!txBox) {
        const k = PRESET[prst];
        if (!k) out.reshaped.push(prst);
        o.shape = k ?? 'rect';
      }
      if (text) o.text = text;
      if (fill) o.fill = fill;
      if (stroke) o.stroke = stroke;
      if (sz) o.fontSize = Math.round(+sz / 100);
      if (attrOf(rPr, 'b') === '1') o.bold = true;
      if (attrOf(rPr, 'i') === '1') o.italic = true;
      const tc = colorIn(/<rPr\b[\s\S]*?<\/rPr>/.exec(sp)?.[0]);
      if (tc) o.color = tc;
      if (algn) o.align = algn === 'l' ? 'left' : algn === 'r' ? 'right' : 'center';
      const descr = attrOf(/<cNvPr\b[^>]*>/.exec(sp)?.[0] ?? '', 'descr');
      if (descr) o.alt = descr;
      out.objects.push(o);
    }
  }
  return out;
}

function attrOf(tag: string, name: string): string | undefined {
  const v = new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];
  return v === undefined ? undefined : v.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
}

const IMAGE_TYPES: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' };

/** A picture's bytes as a data URL, or null for kinds a browser can't draw (EMF, WMF, TIFF). */
export function pictureUrl(path: string, bytes: Uint8Array): string | null {
  const ext = path.split('.').pop()?.toLowerCase() ?? '';
  const mime = IMAGE_TYPES[ext];
  if (!mime) return null;
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return `data:${mime};base64,${btoa(bin)}`;
}

// ── Excel 2016 charts (chartEx) ─────────────────────────────────────────

const CHARTEX: Record<string, SheetChartType> = { waterfall: 'waterfall', treemap: 'treemap', sunburst: 'sunburst', funnel: 'funnel', boxWhisker: 'boxWhisker', clusteredColumn: 'histogram' };

/** One chartEx part as a chart over cells; `kind` names its Excel type either way, so a left-out one can be reported. */
export function parseChartExXml(raw: string): { chart: ReadChart | null; kind: string } {
  const xml = strip(raw);
  const layouts = [...xml.matchAll(/<series\b[^>]*\blayoutId="([^"]+)"/g)].map(m => m[1]);
  const kind = layouts[0] ?? 'unknown';
  let type = CHARTEX[kind];
  if (kind === 'clusteredColumn' && layouts.includes('paretoLine')) type = 'pareto';
  if (!type) return { chart: null, kind };
  const data = block(xml, 'chartData')?.text ?? '';
  const refs: string[] = [];
  const ref = (b: string | undefined) => (b ? /<f\b[^>]*>([\s\S]*?)<\/f>/.exec(b)?.[1] : undefined);
  for (const d of blocks(data, 'data').slice(0, 1)) {
    for (const dim of [...blocks(d, 'strDim'), ...blocks(d, 'numDim')].sort((a, b) => (/type="cat"/.test(b) ? 1 : 0) - (/type="cat"/.test(a) ? 1 : 0))) {
      const f = ref(dim);
      if (f) refs.push(f.replace(/&amp;/g, '&').replace(/&apos;/g, "'"));
    }
  }
  if (!refs.length) return { chart: null, kind };
  const chartEl = block(xml, 'chart')?.text ?? xml;
  const plot = chartEl.indexOf('<plotArea');
  const title = titleText(block(plot >= 0 ? chartEl.slice(0, plot) : chartEl, 'title')?.text);
  const legend = block(chartEl, 'legend')?.text;
  const pos = legend ? /\bpos="([^"]+)"/.exec(legend)?.[1] : undefined;
  const chart: ReadChart['chart'] = { type, legend: !legend ? 'none' : pos === 't' ? 'top' : pos === 'b' ? 'bottom' : 'right' };
  if (title) chart.title = title;
  if (/<dataLabels\b[^>]*>[\s\S]*?<visibility\b[^>]*value="1"/.test(xml)) chart.dataLabels = true;
  const first = parseRange((refs[refs.length - 1] ?? '').replace(/^.*!/, '').replace(/\$/g, ''));
  return { chart: { chart, refs, seriesInRows: !!first && first.r1 === first.r2 && first.c2 > first.c1 }, kind };
}

/** Excel's names for the chartEx kinds, for the report. */
export const CHARTEX_NAME: Record<string, string> = { waterfall: 'Waterfall', treemap: 'Treemap', sunburst: 'Sunburst', funnel: 'Funnel', boxWhisker: 'Box and whisker', clusteredColumn: 'Histogram', regionMap: 'Filled map', paretoLine: 'Pareto' };

// ── sparklines ──────────────────────────────────────────────────────────

/** Sparklines in a worksheet's extensions; `elsewhere` counts those that read another sheet (left out). */
export function readSparklines(sheetXml: string, sheetName: string): { sparklines: Sparkline[]; elsewhere: number } {
  const out: Sparkline[] = [];
  let elsewhere = 0;
  if (sheetXml.indexOf('sparklineGroup') < 0) return { sparklines: out, elsewhere };
  const xml = strip(sheetXml);
  for (const g of blocks(xml, 'sparklineGroup')) {
    const head = /<sparklineGroup\b[^>]*>/.exec(g)?.[0] ?? '';
    const t = attrOf(head, 'type');
    const type: Sparkline['type'] = t === 'column' ? 'column' : t === 'stacked' ? 'winloss' : 'line';
    const rgb = /<colorSeries\b[^>]*rgb="([0-9A-Fa-f]{6,8})"/.exec(g)?.[1];
    for (const sp of blocks(g, 'sparkline')) {
      const f = /<f>([\s\S]*?)<\/f>/.exec(sp)?.[1];
      const at = /<sqref>([\s\S]*?)<\/sqref>/.exec(sp)?.[1];
      if (!f || !at) continue;
      const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(f.replace(/&apos;/g, "'").replace(/&amp;/g, '&').trim());
      const sheet = m ? (m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]) : sheetName;
      const data = parseRange((m ? m[3] : f).replace(/\$/g, ''));
      const cell = parseRange(at.replace(/\$/g, ''));
      if (!data || !cell) continue;
      if (sheet.toLowerCase() !== sheetName.toLowerCase()) { elsewhere++; continue; }
      const s: Sparkline = { id: newId('spk'), type, data, at: { r: cell.r1, c: cell.c1 } };
      if (rgb) s.color = '#' + rgb.slice(-6).toLowerCase();
      if (attrOf(head, 'high') === '1') s.high = true;
      if (attrOf(head, 'low') === '1') s.low = true;
      if (attrOf(head, 'markers') === '1') s.markers = true;
      if (attrOf(head, 'first') === '1') s.first = true;
      if (attrOf(head, 'last') === '1') s.last = true;
      if (attrOf(head, 'negative') === '1' && type === 'line') s.negative = true;
      if (attrOf(head, 'displayXAxis') === '1') s.axis = true;
      out.push(s);
    }
  }
  return { sparklines: out, elsewhere };
}

// ── data model ──────────────────────────────────────────────────────────

export interface ModelRelationship { fromTable: string; fromColumn: string; toTable: string; toColumn: string }

/** The data model's tables and relationships, from the workbook part (Excel 2013 and later). */
export function readDataModel(workbookXml: string | null): { tables: string[]; relationships: ModelRelationship[] } {
  if (!workbookXml || workbookXml.indexOf('modelRelationship') < 0 && workbookXml.indexOf('modelTable') < 0) return { tables: [], relationships: [] };
  const xml = strip(workbookXml);
  const tables = [...xml.matchAll(/<modelTable\b[^>]*>/g)].map(m => attrOf(m[0], 'name')).filter((x): x is string => !!x);
  const relationships: ModelRelationship[] = [];
  for (const m of xml.matchAll(/<modelRelationship\b[^>]*>/g)) {
    const [fromTable, fromColumn, toTable, toColumn] = ['fromTable', 'fromColumn', 'toTable', 'toColumn'].map(k => attrOf(m[0], k));
    if (fromTable && fromColumn && toTable && toColumn) relationships.push({ fromTable, fromColumn, toTable, toColumn });
  }
  return { tables, relationships };
}

// ── what else is in the file ────────────────────────────────────────────

export interface PartsInventory {
  chartsheets: number; externalLinks: number; connections: number; queryTables: number; powerQuery: boolean; dataModel: boolean;
  slicers: number; timelines: number; activeX: number; formControls: number; embeddings: number; macroSheets: number; dialogSheets: number;
}

/** Count the parts of an .xlsx that MeeBI reports on without reading (from their paths, and a look inside a few). */
export function inventory(paths: string[], text: (path: string) => string | null, bytes: (path: string) => Uint8Array | null): PartsInventory {
  const n = (re: RegExp) => paths.filter(p => re.test(p)).length;
  const inside = (re: RegExp, tag: RegExp) => paths.filter(p => re.test(p)).reduce((s, p) => s + (text(p)?.match(tag)?.length ?? 0), 0);
  // Power Query keeps its queries in a custom XML part (often UTF-16) holding a DataMashup
  const powerQuery = paths.some(p => {
    if (!/^customXml\/item\d*\.xml$/i.test(p)) return false;
    const b = bytes(p);
    if (!b) return false;
    const head = b.subarray(0, 4000);
    const ascii = new TextDecoder('utf-8').decode(head);
    const wide = new TextDecoder('utf-16le').decode(head);
    return /DataMashup/.test(ascii) || /DataMashup/.test(wide);
  });
  return {
    chartsheets: n(/^xl\/chartsheets\/sheet\d*\.xml$/i),
    externalLinks: n(/^xl\/externalLinks\/externalLink\d*\.xml$/i),
    connections: inside(/^xl\/connections\.xml$/i, /<connection\b/g),
    queryTables: n(/^xl\/queryTables\/queryTable\d*\.xml$/i),
    powerQuery,
    dataModel: paths.some(p => /^xl\/model\/item\.data$/i.test(p)),
    slicers: inside(/^xl\/slicers\/slicer\d*\.xml$/i, /<(?:x14:)?slicer\b/g),
    timelines: inside(/^xl\/timelines\/timeline\d*\.xml$/i, /<(?:x15:)?timeline\b/g),
    activeX: n(/^xl\/activeX\/activeX\d*\.xml$/i),
    formControls: n(/^xl\/ctrlProps\/ctrlProp\d*\.xml$/i),
    embeddings: n(/^xl\/embeddings\//i),
    macroSheets: n(/^xl\/macrosheets\/sheet\d*\.xml$/i),
    dialogSheets: n(/^xl\/dialogsheets\/sheet\d*\.xml$/i),
  };
}

/** Kinds of conditional formatting rule MeeBI reads; the others are reported as left out. */
export const READ_CF = new Set(['cellIs', 'containsText', 'notContainsText', 'beginsWith', 'endsWith', 'containsBlanks', 'notContainsBlanks', 'top10', 'aboveAverage', 'duplicateValues', 'uniqueValues', 'colorScale', 'dataBar', 'iconSet', 'expression']);

/** Conditional formatting rules in a worksheet by kind (rules in the Excel 2010 extension too). */
export function condFormatKinds(sheetXml: string): { kind: string; count: number }[] {
  const counts = new Map<string, number>();
  for (const m of sheetXml.matchAll(/<conditionalFormatting\b[^>]*>([\s\S]*?)<\/conditionalFormatting>/g)) {
    for (const r of m[1].matchAll(/<cfRule\b[^>]*\btype="([^"]+)"/g)) counts.set(r[1], (counts.get(r[1]) ?? 0) + 1);
  }
  return [...counts].map(([kind, count]) => ({ kind, count }));
}

/** Excel's names for conditional formatting kinds, for the report. */
export const CF_NAME: Record<string, string> = { timePeriod: 'dates occurring', containsErrors: 'cells with errors', notContainsErrors: 'cells without errors' };

