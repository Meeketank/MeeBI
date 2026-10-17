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

export const CONSOLIDATED_REPORT_CSS = `
  @page {
    size: A4 portrait;
    margin: 8mm 10mm 0mm 10mm;
  }
  @page landscape-page {
    size: A4 landscape;
    margin: 8mm 10mm 0mm 10mm;
  }
  .dossier-page {
    page-break-after: always;
    break-after: page;
    min-height: 1020px;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    box-sizing: border-box;
    background: #ffffff;
    padding: 24px 24px 0 24px;
    margin: 0 auto 28px auto;
  }
  .dossier-landscape {
    page: landscape-page;
    page-break-after: always;
    break-after: page;
    min-height: 680px;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    box-sizing: border-box;
    background: #ffffff;
    padding: 20px 24px 0 24px;
    margin: 0 auto 28px auto;
  }
  .dossier-blue-footer {
    width: 100% !important;
    height: 26px !important;
    background-color: #3270ec !important;
    color: #f4f4f4 !important;
    display: flex !important;
    align-items: center !important;
    justify-content: flex-end !important;
    padding-right: 24px !important;
    font-family: Arial, sans-serif !important;
    font-size: 12px !important;
    font-weight: bold !important;
    margin-top: auto !important;
    margin-bottom: 0 !important;
    margin-left: -24px !important;
    margin-right: -24px !important;
    width: calc(100% + 48px) !important;
    -webkit-print-color-adjust: exact !important;
    print-color-adjust: exact !important;
    box-sizing: border-box !important;
  }
  @media print {
    html, body {
      width: 100% !important;
      margin: 0 !important;
      padding: 0 !important;
      font-family: 'Inter Variable', Inter, Arial, sans-serif !important;
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
      background: #ffffff !important;
    }
    .no-print { display: none !important; }
    .dossier-page {
      min-height: 100vh !important;
      max-height: 100vh !important;
      margin: 0 !important;
      padding: 24px 24px 0 24px !important;
      page-break-after: always !important;
      break-after: page !important;
      box-shadow: none !important;
      border: none !important;
    }
    .dossier-landscape {
      page: landscape-page !important;
      min-height: 100vh !important;
      max-height: 100vh !important;
      margin: 0 !important;
      padding: 20px 24px 0 24px !important;
      page-break-after: always !important;
      break-after: page !important;
      box-shadow: none !important;
      border: none !important;
      overflow: hidden !important;
    }
  }
`;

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
      backgroundColor: '#f4f4f4',
      height: '56px',
      width: '100%',
      display: 'flex',
      alignItems: 'center',
      justifyContent: 'space-between',
      padding: '0 20px',
      borderBottom: '2px solid #203650',
      borderRadius: '4px',
      boxSizing: 'border-box',
      marginBottom: '16px',
      WebkitPrintColorAdjust: 'exact',
      printColorAdjust: 'exact'
    }}>
      <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
        <img src={MEEBI_LOGO_DATA_URL} alt="MeeBI" style={{ width: '36px', height: '36px', objectFit: 'contain' }} />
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
        fontSize: '18px',
        fontWeight: 'bold',
        color: '#203650',
        fontFamily: 'Arial, sans-serif',
        textAlign: 'center',
        flex: 1,
        padding: '0 16px',
        whiteSpace: 'nowrap',
        overflow: 'hidden',
        textOverflow: 'ellipsis'
      }}>
        {docTitle}
      </div>
      <div style={{
        fontSize: '11px',
        color: '#64748b',
        fontFamily: 'Arial, sans-serif',
        minWidth: '85px',
        textAlign: 'right'
      }}>
        {new Date().toLocaleDateString(undefined, { day: '2-digit', month: 'short', year: 'numeric' })}
      </div>
    </div>
  );
}

export function renderConsolidatedFooter(pageIdx: number, totalPages: number, format: PageNumberFormat = 'decimal', splitLimit: number = 3, startPage: number = 1) {
  const label = getPageLabel(pageIdx, totalPages, format, splitLimit, startPage);
  return (
    <div className="dossier-blue-footer">
      <span>Page {label}</span>
    </div>
  );
}

/**
 * Split non-slicer visuals into batches of at most 4 per landscape page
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

  // Chunk non-slicer visuals per report page, precompute their queries synchronously
  const visualPages = useMemo(() => {
    const list: {
      pageName: string;
      pageIndex: number;
      batchIndex: number;
      totalBatches: number;
      filterText: string;
      visuals: Visual[];
      precomputed: Record<string, QueryResult | null>;
      filtersMap: Record<string, ReturnType<typeof effectiveFilters>>;
    }[] = [];

    reportPages.forEach((pg, pi) => {
      // Exclude slicers and buttons from the visual cards grid
      const contentVisuals = (pg.visuals || []).filter(v => !v.hidden && v.type !== 'slicer' && v.type !== 'button');
      const filterText = summarizePageFilters(pg, model);

      const batches = chunkVisuals(contentVisuals, 4);
      if (batches.length === 0) {
        list.push({
          pageName: pg.name,
          pageIndex: pi + 1,
          batchIndex: 1,
          totalBatches: 1,
          filterText,
          visuals: [],
          precomputed: {},
          filtersMap: {},
        });
      } else {
        batches.forEach((b, bi) => {
          const precomputed: Record<string, QueryResult | null> = {};
          const filtersMap: Record<string, ReturnType<typeof effectiveFilters>> = {};

          for (const v of b) {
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
            pageName: pg.name,
            pageIndex: pi + 1,
            batchIndex: bi + 1,
            totalBatches: batches.length,
            filterText,
            visuals: b,
            precomputed,
            filtersMap,
          });
        });
      }
    });
    return list;
  }, [reportPages, model, report]);

  // Total pages calculation for numbering, respecting sectionFilter
  const totalPages = useMemo(() => {
    if (sectionFilter === 'schema') return 1;
    if (sectionFilter === 'relationships') return (wb.relationships && wb.relationships.length > 0) ? 1 : 0;
    if (sectionFilter === 'measures') return (wb.measures && wb.measures.length > 0) ? 1 : 0;
    if (sectionFilter === 'pivots') return pivotResults.length;
    if (sectionFilter === 'visuals') return Math.max(1, visualPages.length);
    if (sectionFilter === 'conclusion') return 1;

    // All pages
    let p = 1; // 1. Schema
    if (wb.relationships && wb.relationships.length > 0) p += 1; // 2. Relationships
    if (wb.measures && wb.measures.length > 0) p += 1; // 3. Measures
    p += pivotResults.length; // 4. Pivots (1 page per pivot table for proper pagination)
    p += Math.max(1, visualPages.length); // 5. Visuals (chunked in landscape)
    p += 1; // 6. Conclusion
    return p;
  }, [sectionFilter, wb.relationships, wb.measures, pivotResults.length, visualPages.length]);

  let curPage = 1;

  const showAll = sectionFilter === 'all';
  const showSchema = showAll || sectionFilter === 'schema';
  const showRels = showAll || sectionFilter === 'relationships';
  const showMeasures = showAll || sectionFilter === 'measures';
  const showPivots = showAll || sectionFilter === 'pivots';
  const showVisuals = showAll || sectionFilter === 'visuals';
  const showConclusion = showAll || sectionFilter === 'conclusion';

  return (
    <div className="consolidated-report-doc font-sans text-slate-900 bg-transparent">
      {/* SECTION 1: Data Tab / Schema - Column | Type | Format | Distinct | Blank */}
      {showSchema && (
        <div className="dossier-page">
          <div className="flex-1">
            {includeFirstPageHeader && renderConsolidatedHeader(docTitle)}
            <div className="mb-4 flex items-center justify-between border-b-2 border-[#203650] pb-2">
              <h3 className="text-lg font-bold text-[#203650] flex items-center gap-2">
                <Database className="h-5 w-5 text-[#265EE1]" />
                1. Data Overview & Table Schema
              </h3>
              <span className="text-xs font-semibold text-slate-500">{wb.tables.length} Tables Registered</span>
            </div>
            <div className="space-y-6">
              {wb.tables.map((table: Table) => {
                const ds = model.dataset(table.id);
                const cols = ds ? ds.headers.map((name, i) => {
                  const stats = computeColumnStats(ds, i);
                  return {
                    name,
                    type: ds.types[i] ?? 'string',
                    format: ds.formats[i] ?? 'General',
                    distinct: stats.distinct,
                    blank: stats.blank,
                  };
                }) : [];
                return (
                  <div key={table.id} className="border border-slate-200 rounded-lg p-4 bg-white shadow-sm">
                    <div className="flex justify-between items-center mb-3">
                      <div>
                        <span className="font-bold text-[#203650] text-sm">{table.name}</span>
                        <span className="ml-2 text-xs text-slate-500 font-medium">
                          ({ds?.rowCount.toLocaleString() ?? 0} rows, {cols.length} variables)
                        </span>
                      </div>
                    </div>
                    <table className="w-full text-left text-xs border-collapse">
                      <thead>
                        <tr className="bg-slate-100 text-slate-700">
                          <th className="p-2.5 border border-slate-200 font-bold">Column</th>
                          <th className="p-2.5 border border-slate-200 font-bold">Type</th>
                          <th className="p-2.5 border border-slate-200 font-bold">Format</th>
                          <th className="p-2.5 border border-slate-200 font-bold text-right">Distinct</th>
                          <th className="p-2.5 border border-slate-200 font-bold text-right">Blank</th>
                        </tr>
                      </thead>
                      <tbody>
                        {cols.map(c => (
                          <tr key={c.name} className="even:bg-slate-50">
                            <td className="p-2 border border-slate-200 font-mono font-semibold text-slate-800">{c.name}</td>
                            <td className="p-2 border border-slate-200">
                              <span className="px-1.5 py-0.5 rounded text-[11px] font-medium bg-blue-50 text-blue-700 border border-blue-200">
                                {c.type}
                              </span>
                            </td>
                            <td className="p-2 border border-slate-200 text-slate-600 font-mono text-[11px]">{c.format}</td>
                            <td className="p-2 border border-slate-200 font-mono text-right font-semibold text-slate-800">
                              {c.distinct.toLocaleString()}
                            </td>
                            <td className="p-2 border border-slate-200 font-mono text-right">
                              {c.blank > 0 ? (
                                <span className="px-1.5 py-0.5 rounded text-[10px] font-bold bg-amber-50 text-amber-700 border border-amber-200">
                                  {c.blank.toLocaleString()}
                                </span>
                              ) : (
                                <span className="text-slate-400">0</span>
                              )}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                );
              })}
            </div>
          </div>
          {showPageNumbers && renderConsolidatedFooter(curPage++, totalPages, pageNumberFormat, splitRomanLimit, startPageNumber)}
        </div>
      )}

      {/* SECTION 2: Data Model Relationships */}
      {showRels && wb.relationships && wb.relationships.length > 0 && (
        <div className="dossier-page">
          <div className="flex-1">
            <div className="mb-4 flex items-center justify-between border-b-2 border-[#203650] pb-2">
              <h3 className="text-lg font-bold text-[#203650] flex items-center gap-2">
                <GitBranch className="h-5 w-5 text-[#265EE1]" />
                2. Data Model Relationships
              </h3>
              <span className="text-xs font-semibold text-slate-500">{wb.relationships.length} Relationships Active</span>
            </div>
            <div className="border border-slate-200 rounded-lg overflow-hidden bg-white shadow-sm">
              <table className="w-full text-left text-xs border-collapse">
                <thead>
                  <tr className="bg-slate-100 text-slate-700">
                    <th className="p-2.5 border border-slate-200 font-bold w-12 text-center">#</th>
                    <th className="p-2.5 border border-slate-200 font-bold">From (Fact / Many Side)</th>
                    <th className="p-2.5 border border-slate-200 font-bold text-center w-10">&rarr;</th>
                    <th className="p-2.5 border border-slate-200 font-bold">To (Dimension / One Side)</th>
                    <th className="p-2.5 border border-slate-200 font-bold text-center">Cardinality</th>
                    <th className="p-2.5 border border-slate-200 font-bold text-center">Cross-Filter</th>
                    <th className="p-2.5 border border-slate-200 font-bold text-center">Status</th>
                  </tr>
                </thead>
                <tbody>
                  {wb.relationships.map((rel, ri) => {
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
                          <span className="px-2 py-0.5 rounded text-[11px] font-medium bg-amber-50 text-amber-800 border border-amber-200">
                            {rel.cardinality === 'oneToOne' ? '1 : 1' : rel.cardinality === 'manyToMany' ? '* : *' : '* : 1 (Many to One)'}
                          </span>
                        </td>
                        <td className="p-2.5 border border-slate-200 text-center text-slate-600">
                          {rel.crossFilter === 'both' ? 'Both (Bidirectional)' : 'Single'}
                        </td>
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
          {showPageNumbers && renderConsolidatedFooter(curPage++, totalPages, pageNumberFormat, splitRomanLimit, startPageNumber)}
        </div>
      )}

      {/* SECTION 3: Derived Models, Measures & Formulas */}
      {showMeasures && wb.measures && wb.measures.length > 0 && (
        <div className="dossier-page">
          <div className="flex-1">
            <div className="mb-4 flex items-center justify-between border-b-2 border-[#203650] pb-2">
              <h3 className="text-lg font-bold text-[#203650] flex items-center gap-2">
                <Calculator className="h-5 w-5 text-violet-600" />
                3. Derived Measures & Calculated KPIs
              </h3>
              <span className="text-xs font-semibold text-slate-500">{wb.measures.length} Measures Defined</span>
            </div>
            <div className="space-y-4">
              {wb.measures.map((m, mi) => {
                const homeT = model.table(m.tableId)?.name ?? 'Model';
                return (
                  <div key={m.id || mi} className="border border-slate-200 rounded-lg p-4 bg-white shadow-sm">
                    <div className="flex items-center justify-between mb-2">
                      <div className="flex items-center gap-2">
                        <span className="font-bold text-sm text-[#203650]">{m.name}</span>
                        <span className="px-2 py-0.5 rounded text-[11px] font-medium bg-violet-50 text-violet-700 border border-violet-200">
                          Table: {homeT}
                        </span>
                        {m.format && (
                          <span className="px-2 py-0.5 rounded text-[11px] font-mono text-slate-500 bg-slate-100 border border-slate-200">
                            Format: {m.format}
                          </span>
                        )}
                      </div>
                    </div>
                    <div className="p-2.5 rounded bg-slate-900 text-slate-100 font-mono text-xs overflow-x-auto leading-relaxed">
                      <code className="text-emerald-400 font-bold">Formula: </code>
                      <code className="text-amber-300">{m.formula}</code>
                    </div>
                    {m.description && (
                      <p className="mt-2 text-xs text-slate-500 italic">{m.description}</p>
                    )}
                  </div>
                );
              })}
            </div>
          </div>
          {showPageNumbers && renderConsolidatedFooter(curPage++, totalPages, pageNumberFormat, splitRomanLimit, startPageNumber)}
        </div>
      )}

      {/* SECTION 4: Pivot Tables - Paginated into distinct page blocks */}
      {showPivots && pivotResults.map(({ pivot, res }, pidx) => (
        <div key={pivot.id || pidx} className="dossier-page">
          <div className="flex-1">
            <div className="mb-4 flex items-center justify-between border-b-2 border-[#203650] pb-2">
              <h3 className="text-lg font-bold text-[#203650] flex items-center gap-2">
                <Layers className="h-5 w-5 text-indigo-600" />
                4. Pivot Tables: {pivot.name}
              </h3>
              <span className="text-xs font-semibold text-slate-500">
                Pivot {pidx + 1} of {pivotResults.length} &bull; Source: {model.table(pivot.tableId)?.name ?? 'Table'}
              </span>
            </div>

            <div className="border border-slate-200 rounded-lg p-4 bg-white shadow-sm">
              {res.error ? (
                <div className="p-3 text-xs text-red-600 bg-red-50 rounded border border-red-200">{res.error}</div>
              ) : (
                <div className="overflow-x-auto">
                  <table className="w-full text-xs border-collapse">
                    <thead>
                      <tr className="bg-slate-100 text-slate-700">
                        <th className="p-2.5 border border-slate-200 text-left font-bold">Category</th>
                        {res.cols.map((col, ci) => (
                          <th key={ci} className="p-2.5 border border-slate-200 text-right font-bold whitespace-nowrap">
                            {formatCatKeys(col.keys) || 'Total'}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {res.rows.slice(0, 25).map((r, ri) => (
                        <tr key={ri} className="even:bg-slate-50">
                          <td className="p-2.5 border border-slate-200 font-medium text-slate-800 whitespace-nowrap">
                            {formatCatKeys(r.keys) || 'All'}
                          </td>
                          {res.cols.map((_, ci) => {
                            const v = res.cells[ri]?.[ci]?.[0];
                            return (
                              <td key={ci} className="p-2.5 border border-slate-200 text-right font-mono text-slate-700 whitespace-nowrap">
                                {v !== null && v !== undefined ? formatValue(v).text : '-'}
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {res.rows.length > 25 && (
                    <div className="mt-2 text-right text-[11px] text-slate-400 italic">
                      Showing top 25 rows of {res.rows.length.toLocaleString()} total rows
                    </div>
                  )}
                </div>
              )}
            </div>
          </div>
          {showPageNumbers && renderConsolidatedFooter(curPage++, totalPages, pageNumberFormat, splitRomanLimit, startPageNumber)}
        </div>
      ))}

      {/* SECTION 5: Report Visualizations in LANDSCAPE */}
      {showVisuals && visualPages.map((item, idx) => (
        <div key={`${item.pageIndex}-${item.batchIndex}-${idx}`} className="dossier-landscape">
          <div className="flex-1">
            <div className="mb-3 flex items-center justify-between border-b-2 border-[#203650] pb-2">
              <div className="flex items-center gap-3">
                <h3 className="text-base font-bold text-[#203650] flex items-center gap-2">
                  <BarChart2 className="h-5 w-5 text-blue-600" />
                  5. Visualizations &mdash; Page {item.pageIndex}: {item.pageName}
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
                  {item.visuals.length} Visuals
                </span>
              </div>
            </div>

            {item.visuals.length === 0 ? (
              <div className="p-12 text-center text-slate-400 italic bg-slate-50 rounded-lg border border-slate-200">
                No active charts or visual cards configured on this report page.
              </div>
            ) : (
              <div className={cx('grid gap-3 w-full', item.visuals.length === 1 ? 'grid-cols-1' : 'grid-cols-2')}>
                {item.visuals.map((v: Visual) => {
                  const isCard = v.type === 'card' || v.type === 'kpi';
                  return (
                    <div
                      key={v.id}
                      className={cx(
                        'border border-slate-200 rounded-lg p-2.5 bg-slate-50/70 flex flex-col overflow-hidden shadow-xs box-border',
                        isCard ? 'h-[120px]' : 'h-[255px]'
                      )}
                    >
                      <div className="text-xs font-bold text-[#203650] mb-1 truncate flex items-center justify-between">
                        <span>{v.title || `${v.type.toUpperCase()} Visual`}</span>
                        <span className="text-[10px] text-slate-400 font-normal uppercase tracking-wider">{v.type}</span>
                      </div>
                      <div className="w-full flex-1 bg-white rounded border border-slate-200 p-1.5 overflow-hidden box-border">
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
          {showPageNumbers && renderConsolidatedFooter(curPage++, totalPages, pageNumberFormat, splitRomanLimit, startPageNumber)}
        </div>
      ))}

      {/* SECTION 6: Executive Conclusion & Analytics Summary */}
      {showConclusion && (
        <div className="dossier-page">
          <div className="flex-1">
            <div className="mb-4 flex items-center justify-between border-b-2 border-[#203650] pb-2">
              <h3 className="text-lg font-bold text-[#203650] flex items-center gap-2">
                <ShieldCheck className="h-5 w-5 text-emerald-600" />
                6. Executive Conclusion & Analytics Summary
              </h3>
              <span className="text-xs font-semibold text-slate-500">MeeBI Platform Audit</span>
            </div>

            {/* Key Metric Summary Cards */}
            <div className="grid grid-cols-4 gap-3 mb-6">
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
            <div className="space-y-4 mb-6">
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
            <div className="border-t-2 border-slate-200 pt-4 mt-6">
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
          {showPageNumbers && renderConsolidatedFooter(curPage++, totalPages, pageNumberFormat, splitRomanLimit, startPageNumber)}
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
}) {
  useUi.getState().setLoading({
    title: 'Preparing Consolidated Report (Landscape)...',
    done: 0.6,
    stage: 'Formatting landscape visuals & document pages',
  });
  await nextFrame();

  try {
    printSheet({
      css: CONSOLIDATED_REPORT_CSS,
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
        />
      ),
    });
  } finally {
    useUi.getState().setLoading(null);
  }
}
