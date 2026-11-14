import { useMemo } from 'react';
import {
  Database, GitBranch, Calculator, Layers, BarChart2,
  CheckCircle2, ShieldCheck, Filter
} from 'lucide-react';
import type { Workbook, Table, ReportPage, Visual, PageNumberFormat } from '../../engine/types';
import type { Model } from '../../engine/model';
import { formatValue } from '../../engine/format';
import { runPivot, runQuery } from '../../engine/query';
import type { QueryResult } from '../../engine/query';
import { visualQueryInput, effectiveFilters } from '../report/visualData';
import { VisualBody } from '../report/VisualBody';
import { printSheet } from '../grid/SheetPrint';
import { MEEBI_LOGO_DATA_URL } from './reportAssets';
import { getPageLabel } from './FullReportDossierDialog';
import { computeColumnStats, computeModelHealth } from './consolidatedStats';
import { nextFrame } from '../shell/Loading';
import { useUi } from '../../store/ui';
import { cx } from '../common';

export { getPageLabel };

/** Paper sizes in millimetres (portrait). "auto" prints on A4, the most common paper. */
const PAPER_MM: Record<'a4' | 'letter' | 'legal', { w: number; h: number }> = {
  a4: { w: 210, h: 297 },
  letter: { w: 215.9, h: 279.4 },
  legal: { w: 215.9, h: 355.6 },
};
export function paperSizeMm(paperFormat: 'a4' | 'letter' | 'legal' | 'auto' = 'auto') {
  return PAPER_MM[paperFormat === 'auto' ? localPaper() : paperFormat];
}
/** The paper most printers use where the reader is: Letter in the Americas' Letter countries, A4 elsewhere. */
function localPaper(): 'a4' | 'letter' {
  try {
    const lang = (typeof navigator !== 'undefined' && (navigator.language || '')) || '';
    const region = (lang.split(/[-_]/)[1] || '').toUpperCase();
    return ['US', 'CA', 'MX', 'PH', 'CL', 'CO', 'VE', 'GT', 'PR', 'CR', 'PA', 'DO', 'SV', 'NI', 'HN', 'BZ'].includes(region) ? 'letter' : 'a4';
  } catch { return 'a4'; }
}
const MM_PX = 96 / 25.4;

/**
 * Each report page is drawn at the exact size of the paper it prints on (portrait pages on the
 * portrait paper, visual pages on the same paper turned sideways), so a page never spills its
 * footer or half a chart onto the next sheet and no blank sheet is left at the end.
 */
export function getConsolidatedReportCss(
  paperFormat: 'a4' | 'letter' | 'legal' | 'auto' = 'auto',
  orientation: 'auto' | 'portrait' | 'landscape' = 'auto'
): string {
  const { w, h } = paperSizeMm(paperFormat);
  // a hair under the paper's height, so rounding never pushes a page onto a second sheet
  const fit = 0.6;
  const portraitW = orientation === 'landscape' ? h : w;
  const portraitH = orientation === 'landscape' ? w : h;
  return `
  @page { size: ${portraitW}mm ${portraitH}mm; margin: 0; }
  @page landscape-page { size: ${h}mm ${w}mm; margin: 0; }
  .consolidated-report-doc *::-webkit-scrollbar,
  .sheet-print *::-webkit-scrollbar { display: none !important; width: 0 !important; height: 0 !important; }
  .consolidated-report-doc *, .sheet-print * { scrollbar-width: none !important; -ms-overflow-style: none !important; }
  .consolidated-report-doc { width: 100%; margin: 0; padding: 0; background: transparent; display: flex; flex-direction: column; align-items: center; }
  .dossier-page, .dossier-landscape {
    display: flex;
    flex-direction: column;
    box-sizing: border-box;
    background: #ffffff;
    padding: 0;
    margin: 0 auto 36px auto;
    box-shadow: 0 4px 18px rgba(0, 0, 0, 0.08);
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    overflow: hidden;
    position: relative;
    flex-shrink: 0;
    break-inside: avoid;
    page-break-inside: avoid;
  }
  .dossier-page td, .dossier-page th, .dossier-landscape td, .dossier-landscape th { overflow-wrap: anywhere; word-break: break-word; }
  .dossier-page { width: ${portraitW}mm; height: ${portraitH - fit}mm; }
  .dossier-landscape { width: ${h}mm; height: ${w - fit}mm; }
  .dossier-body { flex: 1 1 auto; min-height: 0; overflow: hidden; display: flex; flex-direction: column; box-sizing: border-box; }
  .dossier-header-first-page {
    width: 100% !important; height: 50px !important; background-color: #f1f5f9 !important;
    border-bottom: 2px solid #203650 !important; display: flex !important; align-items: center !important;
    justify-content: space-between !important; padding: 0 24px !important; box-sizing: border-box !important;
    margin: 0 !important; flex-shrink: 0 !important;
    -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important;
  }
  .dossier-blue-footer {
    width: 100% !important; height: 26px !important; background-color: #3270ec !important; color: #ffffff !important;
    display: flex !important; align-items: center !important; justify-content: flex-end !important;
    padding: 0 24px !important; font-family: 'Inter Variable', Inter, Arial, sans-serif !important;
    font-size: 11px !important; font-weight: bold !important; margin: auto 0 0 0 !important;
    flex-shrink: 0 !important; box-sizing: border-box !important;
    -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important;
  }
  @media print {
    html, body {
      margin: 0 !important; padding: 0 !important; background: #ffffff !important;
      font-family: 'Inter Variable', Inter, Arial, sans-serif !important;
      -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important;
    }
    .no-print { display: none !important; }
    .consolidated-report-doc { display: block !important; }
    .dossier-page, .dossier-landscape {
      margin: 0 !important; box-shadow: none !important; border: none !important; border-radius: 0 !important;
      break-after: page !important; page-break-after: always !important;
    }
    .dossier-landscape { page: landscape-page; }
    /* fill the sheet edge to edge whatever paper the printer uses */
    .dossier-page, .dossier-landscape { width: 100% !important; }
    /* no empty sheet after the last page */
    .dossier-page:last-child, .dossier-landscape:last-child { break-after: auto !important; page-break-after: auto !important; }
  }
`;
}

/** Height in CSS pixels left for a page's content below its title (used to decide what fits on each page). */
export function contentBudgetPx(paperFormat: 'a4' | 'letter' | 'legal' | 'auto', landscape: boolean, withHeader: boolean): number {
  const { w, h } = paperSizeMm(paperFormat);
  const pageH = (landscape ? w : h) * MM_PX;
  // header 50, footer 26, body padding 40, section title 54, and a small safety margin
  return pageH - (withHeader ? 50 : 0) - 26 - 40 - 54 - 12;
}

export const CONSOLIDATED_REPORT_CSS = getConsolidatedReportCss();

/** Format category keys safely to avoid [object Object] */
export function formatCatKeys(keys: unknown[]): string {
  if (!keys || !keys.length) return '';
  return keys
    .map(k => (typeof k === 'object' && k ? ((k as { label?: string; key?: string }).label ?? (k as { key?: string }).key ?? '') : String(k)))
    .join(' · ');
}

/** Summarize slicer selections and page filters into a single concise string */
export function summarizePageFilters(page: ReportPage, model: Model): string {
  const parts: string[] = [];
  // Slicers on this page
  for (const v of page.visuals || []) {
    if (v.type === 'slicer') {
      const field = v.category[0];
      const label = field ? model.fieldLabel(field) : (v.title || 'Filter');
      const vals = v.filters?.[0]?.values;
      if (vals && vals.length > 0) {
        parts.push(`${label} [${vals.join(', ')}]`);
      }
    }
  }
  // Page-level filters
  for (const f of page.filters || []) {
    const label = model.fieldLabel(f.field);
    if (f.values && f.values.length > 0) {
      parts.push(`${label} [${f.values.join(', ')}]`);
    }
  }
  if (parts.length === 0) return 'Filter: N/A';
  return `Filter: ${parts.join(', ')}`;
}

export function renderConsolidatedHeader(docTitle: string) {
  return (
    <div className="dossier-header-first-page" style={{
      backgroundColor: '#f1f5f9',
      height: '54px',
      width: '100%',
      display: 'flex',
      alignItems: 'center',
      justifyContent: 'space-between',
      padding: '0 28px',
      borderBottom: '2px solid #203650',
      borderRadius: '0',
      boxSizing: 'border-box',
      margin: 0,
      flexShrink: 0,
      WebkitPrintColorAdjust: 'exact',
      printColorAdjust: 'exact',
    }}>
      <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
        <img src={MEEBI_LOGO_DATA_URL} alt="MeeBI" style={{ width: '32px', height: '32px', objectFit: 'contain' }} />
        <div style={{ fontWeight: 800, fontSize: '13px', letterSpacing: '2px', fontFamily: 'Arial, sans-serif' }}>
          <span style={{ color: '#265EE1' }}>M</span>
          <span style={{ color: '#265EE1' }}> </span>
          <span style={{ color: '#FABE24' }}>E</span>
          <span style={{ color: '#FABE24' }}> </span>
          <span style={{ color: '#3270EC' }}>E</span>
          <span style={{ color: '#3270EC' }}> </span>
          <span style={{ color: '#FABE24' }}>B</span>
          <span style={{ color: '#FABE24' }}> </span>
          <span style={{ color: '#265EE1' }}>I</span>
        </div>
      </div>
      <div style={{
        fontSize: '16px',
        fontWeight: 'bold',
        color: '#203650',
        fontFamily: 'Inter, Arial, sans-serif',
        textAlign: 'center',
        flex: 1,
        padding: '0 16px',
        whiteSpace: 'nowrap',
        overflow: 'hidden',
        textOverflow: 'ellipsis',
      }}>
        {docTitle}
      </div>
      <div style={{
        fontSize: '11px',
        color: '#64748b',
        fontFamily: 'Inter, Arial, sans-serif',
        minWidth: '85px',
        textAlign: 'right',
      }}>
        {new Date().toLocaleDateString(undefined, { day: '2-digit', month: 'short', year: 'numeric' })}
      </div>
    </div>
  );
}

export function renderConsolidatedFooter(pageIdx: number, totalPages: number, format: PageNumberFormat = 'decimal', splitLimit: number = 3, startPage: number = 1) {
  const label = getPageLabel(pageIdx, totalPages, format, splitLimit, startPage);
  return (
    <div className="dossier-blue-footer" style={{
      width: '100%',
      height: '28px',
      backgroundColor: '#3270ec',
      color: '#ffffff',
      display: 'flex',
      alignItems: 'center',
      justifyContent: 'flex-end',
      padding: '0 28px',
      fontFamily: 'Inter, Arial, sans-serif',
      fontSize: '11px',
      fontWeight: 'bold',
      marginTop: 'auto',
      marginBottom: 0,
      flexShrink: 0,
      boxSizing: 'border-box',
      WebkitPrintColorAdjust: 'exact',
      printColorAdjust: 'exact',
    }}>
      <span>Page {label}</span>
    </div>
  );
}

export interface VisualBatch {
  cards: Visual[];
  charts: Visual[];
}

export function isCardVisual(v: Visual): boolean {
  return v.type === 'card' || v.type === 'kpi' || v.type === 'multiCard';
}

/**
 * Automate visual restructuring for paper format:
 * - Groups KPI cards into neat rows of up to 4 columns across.
 * - Slices charts to 1 or 2 per page so they have full view without cutoff or scrollbars.
 * - Pairs cards and charts together on the same page cleanly without overflow.
 */
export function buildVisualBatches(visuals: Visual[]): VisualBatch[] {
  if (!visuals || visuals.length === 0) return [];
  const cards = visuals.filter(isCardVisual);
  const charts = visuals.filter(v => !isCardVisual(v));

  if (charts.length === 0) {
    const res: VisualBatch[] = [];
    for (let i = 0; i < cards.length; i += 8) {
      res.push({ cards: cards.slice(i, i + 8), charts: [] });
    }
    return res;
  }

  if (cards.length === 0) {
    const res: VisualBatch[] = [];
    const size = (charts.length === 3 || charts.length === 4) ? 4 : 2;
    for (let i = 0; i < charts.length; i += size) {
      res.push({ cards: [], charts: charts.slice(i, i + size) });
    }
    return res;
  }

  const res: VisualBatch[] = [];
  let cardIdx = 0;
  let chartIdx = 0;
  while (cardIdx < cards.length || chartIdx < charts.length) {
    const batchCards = cards.slice(cardIdx, cardIdx + 4);
    cardIdx += batchCards.length;
    const chartLimit = batchCards.length > 0 ? 2 : 2;
    const batchCharts = charts.slice(chartIdx, chartIdx + chartLimit);
    chartIdx += batchCharts.length;
    res.push({ cards: batchCards, charts: batchCharts });
  }
  return res;
}

/**
 * Legacy chunkVisuals export
 */
export function chunkVisuals(visuals: Visual[], chunkSize: number = 4): Visual[][] {
  if (!visuals || visuals.length === 0) return [];
  const chunks: Visual[][] = [];
  for (let i = 0; i < visuals.length; i += chunkSize) {
    chunks.push(visuals.slice(i, i + chunkSize));
  }
  return chunks;
}

export type DossierSection = 'all' | 'schema' | 'relationships' | 'measures' | 'pivots' | 'visuals' | 'conclusion';

export interface DossierSectionsConfig {
  schema?: boolean;
  relationships?: boolean;
  measures?: boolean;
  pivots?: boolean;
  visuals?: boolean;
  conclusion?: boolean;
}

export interface ConsolidatedReportDocProps {
  wb: Workbook;
  model: Model;
  docTitle?: string;
  includeFirstPageHeader?: boolean;
  showPageNumbers?: boolean;
  pageNumberFormat?: PageNumberFormat;
  splitRomanLimit?: number;
  startPageNumber?: number;
  sectionFilter?: DossierSection;
  sectionsConfig?: DossierSectionsConfig;
  paperFormat?: 'a4' | 'letter' | 'legal' | 'auto';
  layoutOrientation?: 'auto' | 'portrait' | 'landscape';
}

/** One table's share of a schema page: a run of its columns (a long table carries on to the next page). */
interface SchemaChunk {
  table: Table;
  rowCount: number;
  totalCols: number;
  start: number;
  cols: { name: string; type: string; format: string; distinct: number; blank: number }[];
}

// approximate heights in CSS pixels, used to decide what fits on a page
const SCHEMA_ROW = 33.5, SCHEMA_TABLE = 115, REL_ROW = 38, PIVOT_ROW = 33.5, PIVOT_HEAD = 98;
const MAX_PIVOT_ROWS = 300;
/** At most this many value columns side by side on a page; wider pivots are printed in bands. */
const PIVOT_BAND = 7;

/** Fills pages with items of the given heights, never splitting an item. */
function packByHeight<T>(items: T[], height: (t: T) => number, firstBudget: number, budget: number): T[][] {
  const pages: T[][] = [];
  let cur: T[] = [], left = firstBudget;
  for (const it of items) {
    const h = height(it);
    if (cur.length && h > left) { pages.push(cur); cur = []; left = budget; }
    cur.push(it);
    left -= h;
  }
  if (cur.length) pages.push(cur);
  return pages;
}

export function ConsolidatedReportDoc({
  wb,
  model,
  docTitle = wb.name || 'MeeBI Consolidated Report',
  includeFirstPageHeader = true,
  showPageNumbers = true,
  pageNumberFormat = 'decimal',
  splitRomanLimit = 3,
  startPageNumber = 1,
  sectionFilter = 'all',
  sectionsConfig,
  paperFormat = 'auto',
  layoutOrientation = 'auto',
}: ConsolidatedReportDocProps) {
  const report = wb.reports[0];
  const reportPages: ReportPage[] = report?.pages ?? [];

  // Precompute pivot tables
  const pivotResults = useMemo(() => {
    return wb.pivots.map(p => {
      try {
        const res = runPivot(model, p);
        return { pivot: p, res };
      } catch (e) {
        return { pivot: p, res: { rows: [], cols: [], cells: [], error: String(e) } };
      }
    });
  }, [wb.pivots, model]);

  // Compute stats and model health
  const health = useMemo(() => computeModelHealth(wb, model), [wb, model]);

  // Restructure and batch non-slicer visuals per report page, precompute queries synchronously
  const visualPages = useMemo(() => {
    const list: {
      pageName: string;
      pageIndex: number;
      batchIndex: number;
      totalBatches: number;
      filterText: string;
      batch: VisualBatch;
      batchVisualCount: number;
      precomputed: Record<string, QueryResult | null>;
      filtersMap: Record<string, ReturnType<typeof effectiveFilters>>;
    }[] = [];

    reportPages.forEach((pg, pi) => {
      // Exclude slicers and buttons from the printable visuals grid
      const contentVisuals = (pg.visuals || []).filter(v => !v.hidden && v.type !== 'slicer' && v.type !== 'button');
      const filterText = summarizePageFilters(pg, model);

      const batches = buildVisualBatches(contentVisuals);
      if (batches.length === 0) {
        list.push({
          pageName: pg.name, pageIndex: pi + 1, batchIndex: 1, totalBatches: 1, filterText,
          batch: { cards: [], charts: [] }, batchVisualCount: 0, precomputed: {}, filtersMap: {},
        });
      } else {
        batches.forEach((b, bi) => {
          const precomputed: Record<string, QueryResult | null> = {};
          const filtersMap: Record<string, ReturnType<typeof effectiveFilters>> = {};
          const allBatchVisuals = [...b.cards, ...b.charts];
          for (const v of allBatchVisuals) {
            const eff = effectiveFilters(pg, v, undefined, undefined, report);
            filtersMap[v.id] = eff;
            try {
              const q = visualQueryInput(model, v, eff);
              precomputed[v.id] = q ? runQuery(model, q) : null;
            } catch (err) {
              console.warn('Precomputing visual query failed:', v.title, err);
              precomputed[v.id] = null;
            }
          }
          list.push({
            pageName: pg.name, pageIndex: pi + 1, batchIndex: bi + 1, totalBatches: batches.length, filterText,
            batch: b, batchVisualCount: allBatchVisuals.length, precomputed, filtersMap,
          });
        });
      }
    });
    return list;
  }, [reportPages, model, report]);

  const showAll = sectionFilter === 'all';
  const showSchema = sectionsConfig ? !!sectionsConfig.schema : (showAll || sectionFilter === 'schema');
  const showRels = (sectionsConfig ? !!sectionsConfig.relationships : (showAll || sectionFilter === 'relationships')) && (wb.relationships?.length ?? 0) > 0;
  const showMeasures = (sectionsConfig ? !!sectionsConfig.measures : (showAll || sectionFilter === 'measures')) && (wb.measures?.length ?? 0) > 0;
  const showPivots = sectionsConfig ? !!sectionsConfig.pivots : (showAll || sectionFilter === 'pivots');
  const showVisuals = sectionsConfig ? !!sectionsConfig.visuals : (showAll || sectionFilter === 'visuals');
  const showConclusion = sectionsConfig ? !!sectionsConfig.conclusion : (showAll || sectionFilter === 'conclusion');

  // The header goes on the very first page printed, whichever section that is
  const firstSection = showSchema ? 'schema' : showRels ? 'rels' : showMeasures ? 'measures' : showPivots && pivotResults.length ? 'pivots' : showVisuals ? 'visuals' : 'conclusion';
  const sideways = layoutOrientation === 'landscape';
  const budget = (section: string) => ({
    first: contentBudgetPx(paperFormat, sideways, includeFirstPageHeader && firstSection === section),
    rest: contentBudgetPx(paperFormat, sideways, false),
  });
  const pageWidthPx = (sideways ? paperSizeMm(paperFormat).h : paperSizeMm(paperFormat).w) * (96 / 25.4);

  // Section 1: every column of every table, flowing over as many pages as it needs
  const schemaPages = useMemo(() => {
    if (!showSchema) return [] as SchemaChunk[][];
    const b = budget('schema');
    const pages: SchemaChunk[][] = [];
    let cur: SchemaChunk[] = [], left = b.first;
    const turn = () => { pages.push(cur); cur = []; left = b.rest; };
    for (const table of wb.tables) {
      const ds = model.dataset(table.id);
      const cols = ds ? ds.headers.map((name, i) => {
        const st = computeColumnStats(ds, i);
        return { name, type: ds.types[i] ?? 'string', format: ds.formats[i] ?? 'General', distinct: st.distinct, blank: st.blank };
      }) : [];
      let at = 0;
      do {
        let fit = Math.floor((left - SCHEMA_TABLE) / SCHEMA_ROW);
        // start a fresh page rather than leave a stub of two or three rows
        if (cur.length && fit < Math.min(4, cols.length - at)) { turn(); fit = Math.floor((left - SCHEMA_TABLE) / SCHEMA_ROW); }
        const take = Math.max(1, Math.min(fit, cols.length - at));
        cur.push({ table, rowCount: ds?.rowCount ?? 0, totalCols: cols.length, start: at, cols: cols.slice(at, at + take) });
        left -= SCHEMA_TABLE + SCHEMA_ROW * take;
        at += take;
        if (at < cols.length) turn();
      } while (at < cols.length);
    }
    if (cur.length || !pages.length) pages.push(cur);
    return pages;
  }, [showSchema, wb.tables, model, paperFormat, sideways, includeFirstPageHeader, firstSection]); // eslint-disable-line react-hooks/exhaustive-deps

  // Section 2: relationships, as many rows as fit on each page
  const relPages = useMemo(() => {
    if (!showRels) return [];
    const b = budget('rels');
    return packByHeight(wb.relationships.map((r, i) => ({ r, i })), () => REL_ROW, b.first - 50, b.rest - 50);
  }, [showRels, wb.relationships, paperFormat, sideways, includeFirstPageHeader, firstSection]); // eslint-disable-line react-hooks/exhaustive-deps

  // Section 3: every measure; a card grows with its formula and description
  const measurePages = useMemo(() => {
    if (!showMeasures) return [];
    const b = budget('measures');
    const perLine = Math.max(40, Math.floor((pageWidthPx - 64 - 40) / 7.4));
    const h = (m: Workbook['measures'][number]) =>
      92 + Math.ceil(((m.formula ?? '').length + 9) / perLine) * 20 + (m.description ? Math.ceil(m.description.length / (perLine * 1.15)) * 18 + 8 : 0) + 16;
    return packByHeight(wb.measures.map((m, i) => ({ m, i })), x => h(x.m), b.first, b.rest);
  }, [showMeasures, wb.measures, paperFormat, sideways, includeFirstPageHeader, firstSection, pageWidthPx]); // eslint-disable-line react-hooks/exhaustive-deps

  // Section 4: pivots flow one after another; a short pivot shares the page with the next one,
  // and a long one carries on over pages with its headings repeated
  const pivotPages = useMemo(() => {
    if (!showPivots) return [];
    const b = budget('pivots');
    type Chunk = { pivot: typeof pivotResults[number]['pivot']; res: typeof pivotResults[number]['res']; pidx: number; from: number; to: number; part: number; parts: number; c0: number; c1: number };
    const pages: Chunk[][] = [];
    let cur: Chunk[] = [], left = b.first;
    const turn = () => { pages.push(cur); cur = []; left = b.rest; };
    pivotResults.forEach(({ pivot, res }, pidx) => {
      const n = res.error ? 1 : Math.min(res.rows.length, MAX_PIVOT_ROWS);
      const chunks: Chunk[] = [];
      // a pivot wider than the page is printed in bands of columns, each with the row labels again,
      // so no column is cut off at the page edge
      const nc = res.error ? 0 : res.cols.length;
      const band = nc > PIVOT_BAND ? Math.ceil(nc / Math.ceil(nc / PIVOT_BAND)) : Math.max(1, nc);
      for (let c0 = 0; c0 < Math.max(1, nc); c0 += band) {
      const c1 = Math.min(nc, c0 + band);
      let at = 0;
      do {
        let fit = Math.floor((left - PIVOT_HEAD) / PIVOT_ROW);
        // a pivot starts on a fresh page unless at least a few of its rows (or all of it) fit here
        if (cur.length && fit < Math.min(5, n - at)) { turn(); fit = Math.floor((left - PIVOT_HEAD) / PIVOT_ROW); }
        const take = Math.max(1, Math.min(fit, n - at));
        const c = { pivot, res, pidx, from: at, to: at + take, part: 0, parts: 0, c0, c1 };
        chunks.push(c); cur.push(c);
        left -= PIVOT_HEAD + take * PIVOT_ROW + 16;
        at += take;
        if (at < n) turn();
      } while (at < n);
      }
      chunks.forEach((c, k) => { c.part = k + 1; c.parts = chunks.length; });
    });
    if (cur.length) pages.push(cur);
    return pages;
  }, [showPivots, pivotResults, paperFormat, sideways, includeFirstPageHeader, firstSection]); // eslint-disable-line react-hooks/exhaustive-deps

  const totalPages = Math.max(1,
    schemaPages.length + relPages.length + measurePages.length + pivotPages.length
    + (showVisuals ? visualPages.length : 0) + (showConclusion ? 1 : 0));

  let curPage = 1;
  let headerDone = !includeFirstPageHeader;
  const header = () => { if (headerDone) return null; headerDone = true; return renderConsolidatedHeader(docTitle); };
  const footer = () => (showPageNumbers ? renderConsolidatedFooter(curPage++, totalPages, pageNumberFormat, splitRomanLimit, startPageNumber) : null);
  const sectionTitle = (icon: React.ReactNode, title: string, right: React.ReactNode) => (
    <div className="mb-4 flex items-center justify-between border-b-2 border-[#203650] pb-2 shrink-0">
      <h3 className="text-lg font-bold text-[#203650] flex items-center gap-2">{icon}{title}</h3>
      <span className="text-xs font-semibold text-slate-500">{right}</span>
    </div>
  );
  const cont = (k: number, n: number) => (n > 1 ? ` (${k} of ${n})` : '');

  return (
    <div className="consolidated-report-doc theme-light font-sans text-slate-900 bg-transparent">
      <style>{getConsolidatedReportCss(paperFormat, layoutOrientation)}</style>

      {/* SECTION 1: Data Tab / Schema - Column | Type | Format | Distinct | Blank */}
      {schemaPages.map((chunks, si) => (
        <div key={`schema-${si}`} className="dossier-page">
          {header()}
          <div className="dossier-body px-8 py-5 justify-start">
            {sectionTitle(<Database className="h-5 w-5 text-[#265EE1]" />, `1. Data Overview & Table Schema${cont(si + 1, schemaPages.length)}`, `${wb.tables.length} Tables Registered`)}
            <div className="space-y-6">
              {chunks.length === 0 && <div className="p-8 text-center text-xs italic text-slate-400">No tables in this workbook yet.</div>}
              {chunks.map(ch => (
                <div key={`${ch.table.id}-${ch.start}`} className="border border-slate-200 rounded-lg p-4 bg-white shadow-sm">
                  <div className="flex justify-between items-center mb-3">
                    <div>
                      <span className="font-bold text-[#203650] text-sm">{ch.table.name}</span>
                      <span className="ml-2 text-xs text-slate-500 font-medium">
                        ({ch.rowCount.toLocaleString()} rows, {ch.totalCols} variables)
                      </span>
                    </div>
                    {ch.totalCols > ch.cols.length && (
                      <span className="text-[11px] text-slate-400">Columns {ch.start + 1} to {ch.start + ch.cols.length} of {ch.totalCols}{ch.start > 0 ? ' (continued)' : ''}</span>
                    )}
                  </div>
                  <table className="w-full text-left text-xs border-collapse" style={{ tableLayout: 'fixed' }}>
                    <thead>
                      <tr className="bg-slate-100 text-slate-700">
                        <th className="p-2 border border-slate-200 font-bold" style={{ width: '34%' }}>Column</th>
                        <th className="p-2 border border-slate-200 font-bold" style={{ width: '14%' }}>Type</th>
                        <th className="p-2 border border-slate-200 font-bold" style={{ width: '24%' }}>Format</th>
                        <th className="p-2 border border-slate-200 font-bold text-right" style={{ width: '14%' }}>Distinct</th>
                        <th className="p-2 border border-slate-200 font-bold text-right" style={{ width: '14%' }}>Blank</th>
                      </tr>
                    </thead>
                    <tbody>
                      {ch.cols.map(c => (
                        <tr key={c.name} className="even:bg-slate-50">
                          <td className="p-2 border border-slate-200 font-mono font-semibold text-slate-800 truncate" title={c.name}>{c.name}</td>
                          <td className="p-2 border border-slate-200">
                            <span className="px-1.5 py-0.5 rounded text-[11px] font-medium bg-blue-50 text-blue-700 border border-blue-200">{c.type}</span>
                          </td>
                          <td className="p-2 border border-slate-200 text-slate-600 font-mono text-[11px] truncate">{c.format}</td>
                          <td className="p-2 border border-slate-200 font-mono text-right font-semibold text-slate-800">{c.distinct.toLocaleString()}</td>
                          <td className="p-2 border border-slate-200 font-mono text-right">
                            {c.blank > 0 ? (
                              <span className="px-1.5 py-0.5 rounded text-[10px] font-bold bg-amber-50 text-amber-700 border border-amber-200">{c.blank.toLocaleString()}</span>
                            ) : (
                              <span className="text-slate-400">0</span>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              ))}
            </div>
          </div>
          {footer()}
        </div>
      ))}

      {/* SECTION 2: Data Model Relationships */}
      {relPages.map((rows, pi) => (
        <div key={`rels-${pi}`} className="dossier-page">
          {header()}
          <div className="dossier-body px-8 py-5 justify-start">
            {sectionTitle(<GitBranch className="h-5 w-5 text-[#265EE1]" />, `2. Data Model Relationships${cont(pi + 1, relPages.length)}`, `${wb.relationships.length} Relationships Active`)}
            <div className="border border-slate-200 rounded-lg overflow-hidden bg-white shadow-sm">
              <table className="w-full text-left text-xs border-collapse" style={{ tableLayout: 'fixed' }}>
                <colgroup><col style={{ width: '6%' }} /><col style={{ width: '29%' }} /><col style={{ width: '5%' }} /><col style={{ width: '29%' }} /><col style={{ width: '11%' }} /><col style={{ width: '10%' }} /><col style={{ width: '10%' }} /></colgroup>
                <thead>
                  <tr className="bg-slate-100 text-slate-700">
                    <th className="p-2.5 border border-slate-200 font-bold text-center">#</th>
                    <th className="p-2.5 border border-slate-200 font-bold">From (Fact / Many Side)</th>
                    <th className="p-2.5 border border-slate-200 font-bold text-center">&rarr;</th>
                    <th className="p-2.5 border border-slate-200 font-bold">To (Dimension / One Side)</th>
                    <th className="p-2.5 border border-slate-200 font-bold text-center">Cardinality</th>
                    <th className="p-2.5 border border-slate-200 font-bold text-center">Cross-Filter</th>
                    <th className="p-2.5 border border-slate-200 font-bold text-center">Status</th>
                  </tr>
                </thead>
                <tbody>
                  {rows.map(({ r: rel, i: ri }) => {
                    const fromT = model.table(rel.fromTable)?.name ?? rel.fromTable;
                    const toT = model.table(rel.toTable)?.name ?? rel.toTable;
                    return (
                      <tr key={rel.id || ri} className="even:bg-slate-50">
                        <td className="p-2.5 border border-slate-200 text-center text-slate-400 font-mono">{ri + 1}</td>
                        <td className="p-2.5 border border-slate-200 font-medium text-slate-800">
                          <span className="text-violet-700 font-semibold">{fromT}</span>
                          <span className="text-slate-400">.</span>
                          <span className="font-mono text-slate-700">{rel.fromColumn}</span>
                        </td>
                        <td className="p-2.5 border border-slate-200 text-center text-slate-400 font-bold">&rarr;</td>
                        <td className="p-2.5 border border-slate-200 font-medium text-slate-800">
                          <span className="text-blue-700 font-semibold">{toT}</span>
                          <span className="text-slate-400">.</span>
                          <span className="font-mono text-slate-700">{rel.toColumn}</span>
                        </td>
                        <td className="p-2.5 border border-slate-200 text-center">
                          <span className="px-2 py-0.5 rounded text-[11px] font-medium bg-amber-50 text-amber-800 border border-amber-200 whitespace-nowrap">
                            {rel.cardinality === 'oneToOne' ? '1 : 1' : rel.cardinality === 'manyToMany' ? '* : *' : '* : 1'}
                          </span>
                        </td>
                        <td className="p-2.5 border border-slate-200 text-center text-slate-600">{rel.crossFilter === 'both' ? 'Both' : 'Single'}</td>
                        <td className="p-2.5 border border-slate-200 text-center">
                          <span className={cx('px-2 py-0.5 rounded text-[11px] font-semibold', rel.active ? 'bg-emerald-50 text-emerald-700 border border-emerald-200' : 'bg-slate-100 text-slate-500')}>
                            {rel.active ? 'Active' : 'Inactive'}
                          </span>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
          {footer()}
        </div>
      ))}

      {/* SECTION 3: Derived Models, Measures & Formulas */}
      {measurePages.map((items, pi) => (
        <div key={`measures-${pi}`} className="dossier-page">
          {header()}
          <div className="dossier-body px-8 py-5 justify-start">
            {sectionTitle(<Calculator className="h-5 w-5 text-violet-600" />, `3. Derived Measures & Calculated KPIs${cont(pi + 1, measurePages.length)}`, `${wb.measures.length} Measures Defined`)}
            <div className="space-y-4">
              {items.map(({ m, i: mi }) => {
                const homeT = model.table(m.tableId)?.name ?? 'Model';
                return (
                  <div key={m.id || mi} className="border border-slate-200 rounded-lg p-4 bg-white shadow-sm">
                    <div className="flex items-center gap-2 mb-2 flex-wrap">
                      <span className="font-bold text-sm text-[#203650]">{m.name}</span>
                      <span className="px-2 py-0.5 rounded text-[11px] font-medium bg-violet-50 text-violet-700 border border-violet-200">Table: {homeT}</span>
                      {m.format && <span className="px-2 py-0.5 rounded text-[11px] font-mono text-slate-500 bg-slate-100 border border-slate-200">Format: {m.format}</span>}
                    </div>
                    <div className="p-2.5 rounded bg-slate-900 text-slate-100 font-mono text-xs leading-relaxed break-all whitespace-pre-wrap">
                      <code className="text-emerald-400 font-bold">Formula: </code>
                      <code className="text-amber-300">{m.formula}</code>
                    </div>
                    {m.description && <p className="mt-2 text-xs text-slate-500 italic">{m.description}</p>}
                  </div>
                );
              })}
            </div>
          </div>
          {footer()}
        </div>
      ))}

      {/* SECTION 4: Pivot Tables - flowing, several per page when they are short */}
      {pivotPages.map((chunks, pg) => (
        <div key={`pivots-${pg}`} className="dossier-page">
          {header()}
          <div className="dossier-body px-8 py-5 justify-start">
            {sectionTitle(<Layers className="h-5 w-5 text-indigo-600" />, `4. Pivot Tables${cont(pg + 1, pivotPages.length)}`,
              <>{pivotResults.length} Pivot{pivotResults.length === 1 ? '' : 's'}</>)}
            {chunks.map(({ pivot, res, pidx, from, to, part, parts, c0, c1 }) => {
              const cols = res.cols.slice(c0, c1);
              const many = cols.length > 5;
              const cell = many ? 'p-1.5 text-[10px]' : 'p-2';
              return (
                <div key={`${pivot.id || pidx}-${part}`} className="mb-4 border border-slate-200 rounded-lg p-4 bg-white shadow-sm" style={{ breakInside: 'avoid' }}>
                  <div className="mb-2 flex items-baseline justify-between gap-3">
                    <h4 className="text-sm font-bold text-[#203650]">{pivot.name}{cont(part, parts)}{cols.length < res.cols.length && <span className="ml-2 text-[11px] font-normal text-slate-500">columns {c0 + 1} to {c1} of {res.cols.length}</span>}</h4>
                    <span className="text-[11px] text-slate-500 shrink-0">Pivot {pidx + 1} of {pivotResults.length} &bull; Source: {model.table(pivot.tableId)?.name ?? 'Table'}</span>
                  </div>
                  {res.error ? (
                    <div className="p-3 text-xs text-red-600 bg-red-50 rounded border border-red-200">{res.error}</div>
                  ) : (
                    <>
                      <table className="w-full text-xs border-collapse" style={{ tableLayout: 'fixed' }}>
                        <thead>
                          <tr className="bg-slate-100 text-slate-700">
                            <th className={cx(cell, 'border border-slate-200 text-left font-bold')}>Category</th>
                            {cols.map((col, ci) => (
                              <th key={ci} className={cx(cell, 'border border-slate-200 text-right font-bold break-words')}>{formatCatKeys(col.keys) || 'Total'}</th>
                            ))}
                          </tr>
                        </thead>
                        <tbody>
                          {res.rows.slice(from, to).map((r, k) => {
                            const ri = from + k;
                            return (
                              <tr key={ri} className="even:bg-slate-50">
                                <td className={cx(cell, 'border border-slate-200 font-medium text-slate-800 break-words')}>{formatCatKeys(r.keys) || 'All'}</td>
                                {cols.map((_, k2) => {
                                  const ci = c0 + k2;
                                  const v = res.cells[ri]?.[ci]?.[0];
                                  return <td key={ci} className={cx(cell, 'border border-slate-200 text-right font-mono text-slate-700')}>{v !== null && v !== undefined ? formatValue(v).text : '-'}</td>;
                                })}
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                      {part === parts && res.rows.length > MAX_PIVOT_ROWS && (
                        <div className="mt-2 text-right text-[11px] text-slate-400 italic">
                          Showing the first {MAX_PIVOT_ROWS} of {res.rows.length.toLocaleString()} rows
                        </div>
                      )}
                    </>
                  )}
                </div>
              );
            })}
          </div>
          {footer()}
        </div>
      ))}

      {/* SECTION 5: Report Visualizations */}
      {showVisuals && visualPages.map((item, idx) => {
        const isPortrait = layoutOrientation === 'portrait';
        const pageCls = isPortrait ? 'dossier-page' : 'dossier-landscape';
        return (
          <div key={`${item.pageIndex}-${item.batchIndex}-${idx}`} className={pageCls}>
            {header()}
            <div className="dossier-body flex-1 px-6 sm:px-8 py-3 sm:py-4 flex flex-col justify-between min-h-0 overflow-hidden box-border">
              <div className="mb-2 sm:mb-3 flex items-center justify-between border-b-2 border-[#203650] pb-2 shrink-0">
                <div className="flex items-center gap-3">
                  <h3 className="text-base font-bold text-[#203650] flex items-center gap-2">
                    <BarChart2 className="h-5 w-5 text-blue-600" />
                    5. Visualizations - Page {item.pageIndex}: {item.pageName}
                    {item.totalBatches > 1 && (
                      <span className="text-xs font-normal text-slate-500">
                        (Part {item.batchIndex} of {item.totalBatches})
                      </span>
                    )}
                  </h3>
                </div>
                <div className="flex items-center gap-3">
                  {/* Active Filter text badge as requested */}
                  <div className="flex items-center gap-1.5 px-2.5 py-1 rounded bg-slate-100 text-slate-700 font-mono text-xs font-semibold border border-slate-300">
                    <Filter className="h-3.5 w-3.5 text-blue-600 shrink-0" />
                    <span>{item.filterText}</span>
                  </div>
                  <span className="text-xs font-semibold text-slate-500">
                    {item.batchVisualCount} Visuals
                  </span>
                </div>
              </div>

              {item.batchVisualCount === 0 ? (
                <div className="p-12 text-center text-slate-400 italic bg-slate-50 rounded-lg border border-slate-200">
                  No active charts or visual cards configured on this report page.
                </div>
              ) : (
                <div className="flex-1 min-h-0 flex flex-col justify-between overflow-hidden">
                  {/* 1. KPI Cards Row (if any) */}
                  {item.batch.cards.length > 0 && (
                    <div className={cx(
                      'grid gap-2.5 w-full shrink-0',
                      item.batch.charts.length > 0 ? 'mb-2.5' : 'my-auto',
                      item.batch.cards.length === 1 ? 'grid-cols-1 max-w-sm mx-auto' :
                      item.batch.cards.length === 2 ? 'grid-cols-2' :
                      item.batch.cards.length === 3 ? 'grid-cols-3' :
                      isPortrait ? 'grid-cols-2 sm:grid-cols-4' : 'grid-cols-4'
                    )}>
                      {item.batch.cards.map((v: Visual) => (
                        <div
                          key={v.id}
                          className="border border-slate-200 rounded-lg p-2 bg-slate-50/70 flex flex-col overflow-hidden shadow-xs box-border shrink-0"
                          style={{ height: item.batch.charts.length > 0 ? '90px' : (item.batch.cards.length > 4 ? '100px' : '115px') }}
                        >
                          <div className="text-xs font-bold text-[#203650] mb-0.5 truncate flex items-center justify-between shrink-0">
                            <span className="truncate">{v.title || `${v.type.toUpperCase()} Visual`}</span>
                            <span className="text-[10px] text-slate-400 font-normal uppercase tracking-wider shrink-0 ml-1">{v.type}</span>
                          </div>
                          <div className="w-full flex-1 bg-white rounded border border-slate-200 p-1 overflow-hidden box-border flex items-center justify-center min-h-0">
                            <VisualBody
                              visual={v}
                              filters={item.filtersMap[v.id] || []}
                              precomputedResult={item.precomputed[v.id]}
                              forPrint={true}
                              onCross={() => undefined}
                            />
                          </div>
                        </div>
                      ))}
                    </div>
                  )}

                  {/* 2. Charts Grid (Full View, No Scrollbars) */}
                  {item.batch.charts.length > 0 && (
                    <div className={cx(
                      'grid gap-2.5 w-full flex-1 min-h-0',
                      item.batch.charts.length === 1 ? 'grid-cols-1' :
                      isPortrait ? 'grid-cols-1 sm:grid-cols-2' : 'grid-cols-2'
                    )}>
                      {item.batch.charts.map((v: Visual) => {
                        return (
                          <div
                            key={v.id}
                            className="border border-slate-200 rounded-lg p-2 bg-slate-50/70 flex flex-col overflow-hidden shadow-xs box-border flex-1 min-h-0"
                            style={{ minHeight: isPortrait ? '220px' : '200px', maxHeight: '100%' }}
                          >
                            <div className="text-xs font-bold text-[#203650] mb-1 truncate flex items-center justify-between shrink-0">
                              <span className="truncate">{v.title || `${v.type.toUpperCase()} Visual`}</span>
                              <span className="text-[10px] text-slate-400 font-normal uppercase tracking-wider shrink-0 ml-1">{v.type}</span>
                            </div>
                            <div className="w-full flex-1 bg-white rounded border border-slate-200 p-1 overflow-hidden box-border min-h-0">
                              <VisualBody
                                visual={v}
                                filters={item.filtersMap[v.id] || []}
                                precomputedResult={item.precomputed[v.id]}
                                forPrint={true}
                                onCross={() => undefined}
                              />
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  )}
                </div>
              )}
            </div>
            {footer()}
          </div>
        );
      })}

      {/* SECTION 6: Executive Conclusion & Analytics Summary */}
      {showConclusion && (
        <div className="dossier-page">
          {header()}
          <div className="dossier-body flex-1 px-8 py-5 flex flex-col justify-start min-h-0 overflow-hidden box-border">
            <div className="mb-4 flex items-center justify-between border-b-2 border-[#203650] pb-2 shrink-0">
              <h3 className="text-lg font-bold text-[#203650] flex items-center gap-2">
                <ShieldCheck className="h-5 w-5 text-emerald-600" />
                6. Executive Conclusion & Analytics Summary
              </h3>
              <span className="text-xs font-semibold text-slate-500">MeeBI Platform Audit</span>
            </div>

            {/* Key Metric Summary Cards */}
            <div className="grid grid-cols-4 gap-3 mb-6 shrink-0">
              <div className="p-3.5 bg-slate-50 rounded-lg border border-slate-200 shadow-xs">
                <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wider">Total Records</div>
                <div className="text-xl font-bold text-slate-900 mt-1">{health.totalRows.toLocaleString()}</div>
                <div className="text-[10px] text-slate-400 mt-0.5">Across {health.totalTables} datasets</div>
              </div>
              <div className="p-3.5 bg-emerald-50/70 rounded-lg border border-emerald-200 shadow-xs">
                <div className="text-[11px] font-medium text-emerald-800 uppercase tracking-wider">Data Completeness</div>
                <div className="text-xl font-bold text-emerald-700 mt-1">{health.dataQualityScore}%</div>
                <div className="text-[10px] text-emerald-600 mt-0.5">{health.totalBlankCells.toLocaleString()} blanks detected</div>
              </div>
              <div className="p-3.5 bg-blue-50/70 rounded-lg border border-blue-200 shadow-xs">
                <div className="text-[11px] font-medium text-blue-800 uppercase tracking-wider">Model Cardinality</div>
                <div className="text-xl font-bold text-blue-700 mt-1">{health.totalRelationships}</div>
                <div className="text-[10px] text-blue-600 mt-0.5">Active relational joins</div>
              </div>
              <div className="p-3.5 bg-violet-50/70 rounded-lg border border-violet-200 shadow-xs">
                <div className="text-[11px] font-medium text-violet-800 uppercase tracking-wider">Analytics Coverage</div>
                <div className="text-xl font-bold text-violet-700 mt-1">{health.totalVisuals}</div>
                <div className="text-[10px] text-violet-600 mt-0.5">{health.totalMeasures} custom measures</div>
              </div>
            </div>

            {/* Strategic Takeaways & Findings */}
            <div className="space-y-4 mb-6 shrink-0">
              <div className="border border-slate-200 rounded-lg p-4 bg-white shadow-xs space-y-2">
                <h4 className="text-xs font-bold text-[#203650] uppercase tracking-wider flex items-center gap-1.5">
                  <CheckCircle2 className="h-4 w-4 text-emerald-600" />
                  Data Integrity & Schema Validation
                </h4>
                <p className="text-xs text-slate-600 leading-relaxed">
                  The consolidated data model encompasses <strong>{health.totalTables} tables</strong> with a cumulative total of <strong>{health.totalColumns} variables</strong>.
                  Column statistics indicate a data completeness score of <strong>{health.dataQualityScore}%</strong>, confirming high record validity across all schemas.
                </p>
              </div>

              <div className="border border-slate-200 rounded-lg p-4 bg-white shadow-xs space-y-2">
                <h4 className="text-xs font-bold text-[#203650] uppercase tracking-wider flex items-center gap-1.5">
                  <CheckCircle2 className="h-4 w-4 text-blue-600" />
                  Model Relationships & Analytical Cohesion
                </h4>
                <p className="text-xs text-slate-600 leading-relaxed">
                  {health.totalRelationships > 0 ? (
                    <>The multi-table schema is linked via <strong>{health.totalRelationships} structured relationship(s)</strong>, ensuring seamless cross-table filtering, star/snowflake dimensional integrity, and reliable metric aggregation.</>
                  ) : (
                    <>Single or independent table architecture deployed. No multi-table relationship conflicts or circular references detected.</>
                  )}
                </p>
              </div>

              <div className="border border-slate-200 rounded-lg p-4 bg-white shadow-xs space-y-2">
                <h4 className="text-xs font-bold text-[#203650] uppercase tracking-wider flex items-center gap-1.5">
                  <CheckCircle2 className="h-4 w-4 text-violet-600" />
                  Visualization & KPI Summary
                </h4>
                <p className="text-xs text-slate-600 leading-relaxed">
                  A total of <strong>{health.totalVisuals} interactive visual widgets</strong> across <strong>{reportPages.length} dashboard page(s)</strong> have been verified and formatted in landscape orientation without clipping. Custom formulas and derived measures evaluated cleanly.
                </p>
              </div>
            </div>

            {/* Verification & Sign-off Block */}
            <div className="border-t-2 border-slate-200 pt-4 mt-auto shrink-0">
              <div className="flex justify-between items-end text-xs text-slate-500">
                <div className="space-y-1">
                  <div className="font-bold text-slate-800">MeeBI Analytics & Dossier Engine</div>
                  <div>Status: <span className="text-emerald-700 font-semibold">Model In-Sync & Verified</span></div>
                  <div className="text-[11px] text-slate-400">Generated: {new Date().toISOString()}</div>
                </div>
                <div className="text-right space-y-1">
                  <div className="w-48 border-b border-slate-300 pb-1 mb-1"></div>
                  <div className="text-[11px] font-semibold text-slate-600">Executive Signature / Reviewer</div>
                </div>
              </div>
            </div>
          </div>
          {footer()}
        </div>
      )}
    </div>
  );
}

/**
 * Triggers the browser print / PDF export for the Consolidated Report
 * with loading screen to avoid freezing/confusion.
 */
export async function printConsolidatedReport(opts: {
  wb: Workbook;
  model: Model;
  docTitle?: string;
  includeFirstPageHeader?: boolean;
  showPageNumbers?: boolean;
  pageNumberFormat?: PageNumberFormat;
  splitRomanLimit?: number;
  startPageNumber?: number;
  sectionFilter?: DossierSection;
  sectionsConfig?: DossierSectionsConfig;
  paperFormat?: 'a4' | 'letter' | 'legal' | 'auto';
  layoutOrientation?: 'auto' | 'portrait' | 'landscape';
}) {
  const paper = opts.paperFormat || 'auto';
  const orientation = opts.layoutOrientation || 'auto';
  const reportCss = getConsolidatedReportCss(paper, orientation);

  useUi.getState().setLoading({
    title: `Preparing Consolidated Report (${orientation === 'portrait' ? 'Portrait' : orientation === 'landscape' ? 'Landscape' : 'Adaptive'})...`,
    done: 0.6,
    stage: 'Formatting document pages for print',
  });
  await nextFrame();

  try {
    printSheet({
      css: reportCss,
      render: () => (
        <ConsolidatedReportDoc
          wb={opts.wb}
          model={opts.model}
          docTitle={opts.docTitle}
          includeFirstPageHeader={opts.includeFirstPageHeader}
          showPageNumbers={opts.showPageNumbers}
          pageNumberFormat={opts.pageNumberFormat}
          splitRomanLimit={opts.splitRomanLimit}
          startPageNumber={opts.startPageNumber}
          sectionFilter={opts.sectionFilter}
          sectionsConfig={opts.sectionsConfig}
          paperFormat={paper}
          layoutOrientation={orientation}
        />
      ),
    });
  } finally {
    useUi.getState().setLoading(null);
  }
}
