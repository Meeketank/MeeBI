import { useMemo, useState } from 'react';
import {
  FileText, Printer, Download, Layers, BarChart2,
  Database, BookOpen, GitBranch, Calculator, ShieldCheck
} from 'lucide-react';
import JSZip from 'jszip';
import { useStore } from '../../store/store';
import { Modal, Btn, Checkbox, Select, TextInput, cx } from '../common';
import { runPivot } from '../../engine/query';
import { formatValue } from '../../engine/format';
import { type PageNumberFormat, type Table, type ReportPage } from '../../engine/types';
import { downloadBlob } from '../../io/exporter';
import { withLoading } from '../shell/Loading';
import { computeColumnStats, computeModelHealth } from './consolidatedStats';
import {
  printConsolidatedReport,
  renderConsolidatedHeader, renderConsolidatedFooter
} from './ConsolidatedReportDoc';

/** Maximum columns allowed for a raw data sheet in export before it is considered congested and omitted */
export const MAX_EXPORT_SHEET_COLS = 10;

/** Convert a number to Roman numerals */
export function toRoman(num: number, upper = false): string {
  if (num <= 0) return String(num);
  const romanLookup: [number, string][] = [
    [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'],
    [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'],
    [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']
  ];
  let res = '';
  let n = num;
  for (const [val, sym] of romanLookup) {
    while (n >= val) {
      res += sym;
      n -= val;
    }
  }
  return upper ? res.toUpperCase() : res;
}

/** Formats page number based on selected format and split range */
export function getPageLabel(
  pageIndex: number, // 1-based page index
  totalPages: number,
  format: PageNumberFormat,
  splitRomanLimit: number = 3,
  startPage: number = 1
): string {
  const actualNum = pageIndex + (startPage - 1);
  if (format === 'roman-lower') {
    return toRoman(actualNum, false);
  }
  if (format === 'roman-upper') {
    return toRoman(actualNum, true);
  }
  if (format === 'page-of-pages') {
    return `${actualNum} of ${totalPages + (startPage - 1)}`;
  }
  if (format === 'split-roman-decimal') {
    if (actualNum <= splitRomanLimit) {
      return toRoman(actualNum, false);
    }
    return String(actualNum);
  }
  return String(actualNum);
}

export { computeColumnStats } from './consolidatedStats';

export function FullReportDossierDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);

  const report = wb.reports[0];
  const reportPages: ReportPage[] = report?.pages ?? [];

  // Configuration options
  const [docTitle, setDocTitle] = useState(wb.name || 'MeeBI Analytics Report');
  const [includeFirstPageHeader, setIncludeFirstPageHeader] = useState(true);
  const [showPageNumbers, setShowPageNumbers] = useState(true);
  const [pageNumberFormat, setPageNumberFormat] = useState<PageNumberFormat>('decimal');
  const [splitRomanLimit, setSplitRomanLimit] = useState(3);
  const [startPageNumber, setStartPageNumber] = useState(1);
  const [paperFormat, setPaperFormat] = useState<'auto' | 'a4' | 'letter' | 'legal'>('auto');
  const [layoutOrientation, setLayoutOrientation] = useState<'auto' | 'portrait' | 'landscape'>('auto');

  // Section inclusion options (in strict required order)
  const [includeSchema, setIncludeSchema] = useState(true);
  const [includeRelationships, setIncludeRelationships] = useState(true);
  const [includeMeasures, setIncludeMeasures] = useState(true);
  const [includePivots, setIncludePivots] = useState(true);
  const [includeVisuals, setIncludeVisuals] = useState(true);
  const [includeConclusion, setIncludeConclusion] = useState(true);

  const [activeTab, setActiveTab] = useState<'preview' | 'schema' | 'relationships' | 'measures' | 'pivots' | 'visuals' | 'conclusion'>('preview');

  // Stats calculation
  const stats = useMemo(() => {
    const totalSheets = wb.sheets.length;
    const totalTables = wb.tables.length;
    const totalVisuals = reportPages.reduce((acc: number, p: ReportPage) => acc + (p.visuals?.length ?? 0), 0);
    const totalPivots = wb.pivots.length;
    const totalRelationships = wb.relationships?.length ?? 0;
    const totalMeasures = wb.measures?.length ?? 0;
    let totalRows = 0;
    for (const t of wb.tables) {
      const ds = model.dataset(t.id);
      if (ds) totalRows += ds.rowCount;
    }
    return { totalSheets, totalTables, totalVisuals, totalPivots, totalRelationships, totalMeasures, totalRows };
  }, [wb, model, reportPages]);

  // Model health calculation
  const health = useMemo(() => computeModelHealth(wb, model), [wb, model]);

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

  const handlePrint = () => {
    printConsolidatedReport({
      wb,
      model,
      docTitle,
      includeFirstPageHeader,
      showPageNumbers,
      pageNumberFormat,
      splitRomanLimit,
      startPageNumber,
      paperFormat,
      layoutOrientation,
      sectionsConfig: {
        schema: includeSchema,
        relationships: includeRelationships,
        measures: includeMeasures,
        pivots: includePivots,
        visuals: includeVisuals,
        conclusion: includeConclusion,
      },
    });
  };

  const handleDownloadDocx = () => withLoading('Making the Word report (.docx)', 'Filling in the report template', async () => {
    try {
      let resp = await fetch('/report-template.docx');
      if (!resp.ok) {
        resp = await fetch('/Exports/Report.docx');
      }
      const arrayBuffer = await resp.arrayBuffer();
      const zip = await JSZip.loadAsync(arrayBuffer);

      let docXml = await zip.file('word/document.xml')?.async('text');
      if (docXml) {
        const safeName = (docTitle || wb.name || 'FILE NAME').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
        docXml = docXml.replace(/(<w:t>FILE <\/w:t>[\s\S]*?<w:t>)NAME(<\/w:t>)/, `$1${safeName}$2`);
        docXml = docXml.replace(/<w:bookmarkStart w:name="FILE NAME" w:id="1"\/>/g, `<w:bookmarkStart w:name="FILE NAME" w:id="1"/><w:r><w:rPr><w:b/><w:color w:val="203650"/><w:sz w:val="24"/></w:rPr><w:t>${safeName}</w:t></w:r>`);

        const footerLabel = getPageLabel(1, 10, pageNumberFormat, splitRomanLimit, startPageNumber);
        docXml = docXml.replace(/(<w:t>Page<\/w:t>[\s\S]*?<w:t>)1(<\/w:t>)/, `$1${footerLabel}$2`);

        zip.file('word/document.xml', docXml);
      }

      const generatedBlob = await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
      downloadBlob(generatedBlob, `${(wb.name || 'Report').replace(/[^a-zA-Z0-9_-]/g, '_')}_Consolidated_Report.docx`);
      useStore.getState().toast('Downloaded formatted Word Report (.docx)', 'success');
    } catch (err) {
      console.error('Word export failed:', err);
      useStore.getState().toast('Failed to download Word report. Use Print / Save as PDF.', 'error');
    }
  });

  const handleDownloadHtml = () => {
    const html = `<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>${docTitle || wb.name}</title>
  <style>
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif; margin: 40px; color: #1e293b; background: #fff; }
    .header-bar { background: #f4f4f4; padding: 12px 20px; display: flex; align-items: center; justify-content: space-between; border-bottom: 2px solid #203650; margin-bottom: 30px; }
    .logo-text { font-weight: 800; font-size: 14px; letter-spacing: 2px; }
    .file-title { font-size: 20px; font-weight: bold; color: #203650; }
    h2 { color: #203650; border-bottom: 1px solid #cbd5e1; padding-bottom: 6px; margin-top: 36px; }
    table { width: 100%; border-collapse: collapse; margin-bottom: 24px; font-size: 12px; }
    th, td { border: 1px solid #cbd5e1; padding: 6px 10px; text-align: left; overflow-wrap: anywhere; word-break: break-word; }
    th { background: #f1f5f9; font-weight: 600; color: #334155; }
    .footer-strip { background: #3270ec; color: #f4f4f4; padding: 8px 20px; font-weight: bold; font-size: 12px; text-align: right; margin-top: 40px; }
  </style>
</head>
<body>
  <div class="header-bar">
    <div class="logo-text">
      <span style="color:#265EE1">M</span> <span style="color:#FABE24">E</span> <span style="color:#3270EC">E</span> <span style="color:#FABE24">B</span> <span style="color:#265EE1">I</span>
    </div>
    <div class="file-title">${docTitle || wb.name}</div>
    <div style="font-size: 12px; color: #64748b;">${new Date().toLocaleDateString()}</div>
  </div>
  <h2>1. Data Overview & Table Schema</h2>
  ${wb.tables.map((t: Table) => {
    const ds = model.dataset(t.id);
    const cols = ds ? ds.headers.map((name, i) => {
      const colStat = computeColumnStats(ds, i);
      return { name, type: ds.types[i] || 'string', format: ds.formats[i] || 'General', distinct: colStat.distinct, blank: colStat.blank };
    }) : [];
    return `
    <div>
      <h3>${t.name} (${cols.length} columns, ${ds?.rowCount.toLocaleString() ?? 0} rows)</h3>
      <table>
        <thead><tr><th>Column</th><th>Type</th><th>Format</th><th>Distinct</th><th>Blank</th></tr></thead>
        <tbody>
          ${cols.map(c => `<tr><td><code>${c.name}</code></td><td>${c.type}</td><td>${c.format}</td><td>${c.distinct}</td><td>${c.blank}</td></tr>`).join('')}
        </tbody>
      </table>
    </div>`;
  }).join('')}
  <h2>6. Conclusion</h2>
  <p>Data Completeness: ${health.dataQualityScore}%. Total Records: ${health.totalRows.toLocaleString()}.</p>
</body>
</html>`;
    const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
    downloadBlob(blob, `${(wb.name || 'Report').replace(/[^a-zA-Z0-9_-]/g, '_')}_Consolidated_Report.html`);
    useStore.getState().toast('Downloaded HTML Analytical Dossier', 'success');
  };

  return (
    <Modal
      title={
        <div className="flex items-center gap-2">
          <FileText className="h-5 w-5 text-[#265EE1]" />
          <span className="font-bold text-slate-800">Consolidated Report (Full Visuals & Analysis)</span>
        </div>
      }
      onClose={onClose}
      width={1080}
      footer={
        <>
          <Btn onClick={handleDownloadDocx} variant="ghost" className="gap-1.5 text-xs text-blue-700 hover:bg-blue-50 border border-blue-200">
            <Download className="h-3.5 w-3.5" />
            Download Word Report (.docx)
          </Btn>
          <Btn onClick={handleDownloadHtml} variant="ghost" className="mr-auto gap-1.5 text-xs text-slate-600">
            <Download className="h-3.5 w-3.5" />
            HTML Dossier
          </Btn>
          <Btn onClick={onClose}>Close</Btn>
          <Btn variant="primary" onClick={handlePrint} className="gap-2 bg-[#265EE1] hover:bg-blue-700">
            <Printer className="h-4 w-4" />
            Print / Save as PDF
          </Btn>
        </>
      }
    >
      <div className="grid grid-cols-[300px_1fr] gap-6 max-h-[75vh] overflow-hidden">
        {/* Left Column: Configuration Controls */}
        <div className="space-y-4 overflow-y-auto pr-2 border-r border-slate-200 text-xs">
          <div>
            <label className="text-xs font-semibold text-slate-700 block mb-1">Report Document Name</label>
            <TextInput value={docTitle} onChange={e => setDocTitle(e.target.value)} className="w-full text-xs font-medium" />
          </div>

          <div className="space-y-2 border-t border-slate-200 pt-3">
            <div className="text-xs font-semibold text-[#203650] uppercase tracking-wider">Page Header & Footer</div>
            <Checkbox
              checked={includeFirstPageHeader}
              onChange={setIncludeFirstPageHeader}
              label="Top Header on First Page Only (MeeBI Logo & File Name)"
            />
            <Checkbox
              checked={showPageNumbers}
              onChange={setShowPageNumbers}
              label="Blue Strip Footer with Page Number"
            />
          </div>

          {showPageNumbers && (
            <div className="space-y-2 border-t border-slate-200 pt-3 bg-blue-50/60 p-3 rounded-lg border border-blue-100">
              <div className="text-xs font-semibold text-blue-900">Footer Page Numbering Style</div>
              <Select
                value={pageNumberFormat}
                onChange={v => setPageNumberFormat(v as PageNumberFormat)}
                options={[
                  { value: 'decimal', label: 'Normal Arabic (1, 2, 3…)' },
                  { value: 'roman-lower', label: 'Roman Lower (i, ii, iii…)' },
                  { value: 'roman-upper', label: 'Roman Upper (I, II, III…)' },
                  { value: 'split-roman-decimal', label: 'Split Range: Roman for 1..N, then 4+ Normal' },
                  { value: 'page-of-pages', label: 'Page 1 of N' },
                ]}
              />

              {pageNumberFormat === 'split-roman-decimal' && (
                <div className="flex items-center justify-between gap-2 pt-1">
                  <span className="text-[11px] text-blue-800">Roman numeral up to page:</span>
                  <div className="flex items-center gap-1">
                    <TextInput
                      type="number"
                      min="1"
                      max="20"
                      value={String(splitRomanLimit)}
                      onChange={e => setSplitRomanLimit(Math.max(1, parseInt(e.target.value) || 1))}
                      className="w-14 text-xs text-center font-bold"
                    />
                    <span className="text-[10px] text-blue-600">(then 4, 5…)</span>
                  </div>
                </div>
              )}

              <div className="flex items-center justify-between gap-2 pt-1 border-t border-blue-200/50">
                <span className="text-[11px] text-slate-600">Start Page Counter:</span>
                <TextInput
                  type="number"
                  min="1"
                  value={String(startPageNumber)}
                  onChange={e => setStartPageNumber(Math.max(1, parseInt(e.target.value) || 1))}
                  className="w-14 text-xs text-center"
                />
              </div>
            </div>
          )}

          <div className="space-y-2 border-t border-slate-200 pt-3">
            <div className="text-xs font-semibold text-[#203650] uppercase tracking-wider">Print Paper & Orientation</div>
            <div className="space-y-2">
              <div>
                <label className="text-[11px] text-slate-600 block mb-0.5">Paper Format (PDF / Print)</label>
                <Select
                  value={paperFormat}
                  onChange={v => setPaperFormat(v as 'auto' | 'a4' | 'letter' | 'legal')}
                  options={[
                    { value: 'auto', label: 'Auto (Match Printer / Window)' },
                    { value: 'a4', label: 'A4 (210 x 297 mm)' },
                    { value: 'letter', label: 'US Letter (8.5 x 11 in - Default Windows PDF)' },
                    { value: 'legal', label: 'US Legal (8.5 x 14 in)' },
                  ]}
                />
              </div>
              <div>
                <label className="text-[11px] text-slate-600 block mb-0.5">Orientation Mode</label>
                <Select
                  value={layoutOrientation}
                  onChange={v => setLayoutOrientation(v as 'auto' | 'portrait' | 'landscape')}
                  options={[
                    { value: 'auto', label: 'Auto-Adaptive (Portrait + Landscape Visuals)' },
                    { value: 'portrait', label: 'All Portrait (Standard)' },
                    { value: 'landscape', label: 'All Landscape (Wide)' },
                  ]}
                />
              </div>
            </div>
          </div>

          <div className="space-y-2 border-t border-slate-200 pt-3">
            <div className="text-xs font-semibold text-[#203650] uppercase tracking-wider">Report Order & Sections</div>
            <Checkbox checked={includeSchema} onChange={setIncludeSchema} label="1. Data Schema (Column, Type, Format, Distinct, Blank)" />
            <Checkbox checked={includeRelationships} onChange={setIncludeRelationships} label={`2. Model Relationships (${stats.totalRelationships})`} />
            <Checkbox checked={includeMeasures} onChange={setIncludeMeasures} label={`3. Measures & Formulas (${stats.totalMeasures})`} />
            <Checkbox checked={includePivots} onChange={setIncludePivots} label={`4. Pivot Tables (${stats.totalPivots})`} />
            <Checkbox checked={includeVisuals} onChange={setIncludeVisuals} label="5. Visualizations (Auto Fit - No Cutoff)" />
            <Checkbox checked={includeConclusion} onChange={setIncludeConclusion} label="6. Executive Conclusion & Summary" />
          </div>

          <div className="p-3 bg-slate-50 rounded-lg border border-slate-200 text-slate-600 text-[11px] space-y-1">
            <div className="font-semibold text-slate-800">No Raw Sheets Dump:</div>
            <div>Raw spreadsheet data is excluded to keep the analytical document concise, fast, and structured. Use Print Sheet Data (Ctrl+P) for active Excel tables.</div>
          </div>
        </div>

        {/* Right Column: Live Dossier Preview */}
        <div className="flex flex-col min-h-0 bg-slate-100 rounded-xl p-4 overflow-hidden">
          {/* Navigation Tabs */}
          <div className="flex items-center gap-1.5 mb-3 bg-white p-1 rounded-lg border border-slate-200 shrink-0 overflow-x-auto">
            {[
              { id: 'preview', label: 'First Page & Overview', icon: BookOpen },
              { id: 'schema', label: `1. Schema (${stats.totalTables})`, icon: Database },
              { id: 'relationships', label: `2. Relations (${stats.totalRelationships})`, icon: GitBranch },
              { id: 'measures', label: `3. Measures (${stats.totalMeasures})`, icon: Calculator },
              { id: 'pivots', label: `4. Pivots (${stats.totalPivots})`, icon: Layers },
              { id: 'visuals', label: `5. Visuals (${stats.totalVisuals})`, icon: BarChart2 },
              { id: 'conclusion', label: '6. Conclusion', icon: ShieldCheck },
            ].map(tab => {
              const Icon = tab.icon;
              return (
                <button
                  key={tab.id}
                  onClick={() => setActiveTab(tab.id as typeof activeTab)}
                  className={cx(
                    'flex items-center gap-1 px-2.5 py-1.5 rounded-md text-xs font-medium transition-colors whitespace-nowrap',
                    activeTab === tab.id ? 'bg-[#265EE1] text-white shadow-sm' : 'text-slate-600 hover:bg-slate-100'
                  )}
                >
                  <Icon className="h-3.5 w-3.5" />
                  <span>{tab.label}</span>
                </button>
              );
            })}
          </div>

          {/* Tab Content Preview */}
          <div className="flex-1 overflow-y-auto bg-white rounded-lg border border-slate-200 p-6 shadow-sm">
            {activeTab === 'preview' && (
              <div className="space-y-6">
                {includeFirstPageHeader && renderConsolidatedHeader(docTitle)}

                <div>
                  <h4 className="text-sm font-bold text-[#203650] mb-1">Consolidated Report Overview</h4>
                  <p className="text-xs text-slate-500">
                    Structured business intelligence report in required sequence: Data Schema &rarr; Relationships &rarr; Measures &rarr; Pivots &rarr; Landscape Visualizations &rarr; Conclusion.
                  </p>
                </div>

                <div className="grid grid-cols-4 gap-3 pt-2">
                  <div className="p-3 bg-slate-50 rounded-lg border border-slate-200">
                    <div className="text-[11px] text-slate-500">Datasets / Tables</div>
                    <div className="text-xl font-bold text-slate-800">{stats.totalTables}</div>
                  </div>
                  <div className="p-3 bg-slate-50 rounded-lg border border-slate-200">
                    <div className="text-[11px] text-slate-500">Relationships</div>
                    <div className="text-xl font-bold text-violet-600">{stats.totalRelationships}</div>
                  </div>
                  <div className="p-3 bg-slate-50 rounded-lg border border-slate-200">
                    <div className="text-[11px] text-slate-500">Measures / Formulas</div>
                    <div className="text-xl font-bold text-blue-600">{stats.totalMeasures}</div>
                  </div>
                  <div className="p-3 bg-slate-50 rounded-lg border border-slate-200">
                    <div className="text-[11px] text-slate-500">Report Visuals</div>
                    <div className="text-xl font-bold text-emerald-600">{stats.totalVisuals}</div>
                  </div>
                </div>

                <div className="p-3.5 rounded-lg bg-slate-50 border border-slate-200 text-xs text-slate-700 space-y-1">
                  <div className="font-bold text-[#203650]">Formatting & Layout Rules:</div>
                  <ul className="list-disc list-inside space-y-0.5 text-slate-600 text-[11px]">
                    <li>Schema format: <code>Column | Type | Format | Distinct | Blank</code> for all datasets.</li>
                    <li>Visualizations: Strictly formatted in <strong>Landscape</strong> orientation with auto-fit so no charts are cut off.</li>
                    <li>Executive Conclusion: Comprehensive data quality analysis and sign-off block.</li>
                    <li>Raw Excel Data: Excluded from dossier to maintain fast, clean executive document presentation.</li>
                  </ul>
                </div>

                {renderConsolidatedFooter(1, 6)}
              </div>
            )}

            {activeTab === 'schema' && (
              <div className="space-y-6">
                <div className="flex justify-between items-center pb-2 border-b border-slate-200">
                  <h4 className="font-bold text-sm text-[#203650]">1. Data Overview & Table Schema</h4>
                  <span className="text-xs text-slate-500">{wb.tables.length} tables</span>
                </div>
                {wb.tables.map(t => {
                  const ds = model.dataset(t.id);
                  const cols = ds ? ds.headers.map((name, i) => {
                    const colStats = computeColumnStats(ds, i);
                    return {
                      name,
                      type: ds.types[i] ?? 'string',
                      format: ds.formats[i] ?? 'General',
                      distinct: colStats.distinct,
                      blank: colStats.blank,
                    };
                  }) : [];
                  return (
                    <div key={t.id} className="border border-slate-200 rounded-lg p-4 bg-white shadow-xs">
                      <div className="font-bold text-sm text-[#203650] mb-2">{t.name} ({ds?.rowCount.toLocaleString() ?? 0} rows, {cols.length} variables)</div>
                      <table className="w-full text-left text-xs border-collapse [&_td]:[overflow-wrap:anywhere]">
                        <thead>
                          <tr className="bg-slate-100 text-slate-700">
                            <th className="p-2 border border-slate-200 font-bold">Column</th>
                            <th className="p-2 border border-slate-200 font-bold">Type</th>
                            <th className="p-2 border border-slate-200 font-bold">Format</th>
                            <th className="p-2 border border-slate-200 font-bold text-right">Distinct</th>
                            <th className="p-2 border border-slate-200 font-bold text-right">Blank</th>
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
                              <td className="p-2 border border-slate-200 font-mono text-right font-semibold text-slate-800">{c.distinct.toLocaleString()}</td>
                              <td className="p-2 border border-slate-200 font-mono text-right">{c.blank.toLocaleString()}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  );
                })}
              </div>
            )}

            {activeTab === 'relationships' && (
              <div className="space-y-4">
                <div className="flex justify-between items-center pb-2 border-b border-slate-200">
                  <h4 className="font-bold text-sm text-[#203650]">2. Data Model Relationships</h4>
                  <span className="text-xs text-slate-500">{stats.totalRelationships} relationships</span>
                </div>
                {stats.totalRelationships === 0 ? (
                  <div className="p-4 rounded-lg bg-slate-50 text-slate-500 text-xs italic text-center">
                    No relationships created yet in the model.
                  </div>
                ) : (
                  <div className="space-y-2">
                    {wb.relationships.map((rel, ri) => (
                      <div key={rel.id || ri} className="p-3 rounded-lg border border-slate-200 bg-white flex items-center justify-between text-xs">
                        <div className="font-medium text-slate-800">
                          <span className="text-violet-700 font-bold">{model.table(rel.fromTable)?.name ?? rel.fromTable}</span>.{rel.fromColumn}
                          <span className="mx-2 text-slate-400">&rarr;</span>
                          <span className="text-blue-700 font-bold">{model.table(rel.toTable)?.name ?? rel.toTable}</span>.{rel.toColumn}
                        </div>
                        <span className="px-2 py-0.5 rounded text-[11px] font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200">
                          {rel.cardinality || '* : 1'}
                        </span>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}

            {activeTab === 'measures' && (
              <div className="space-y-4">
                <div className="flex justify-between items-center pb-2 border-b border-slate-200">
                  <h4 className="font-bold text-sm text-[#203650]">3. Derived Measures & Formulas</h4>
                  <span className="text-xs text-slate-500">{stats.totalMeasures} measures</span>
                </div>
                {stats.totalMeasures === 0 ? (
                  <div className="p-4 rounded-lg bg-slate-50 text-slate-500 text-xs italic text-center">
                    No derived measures or custom KPIs saved in the workbook.
                  </div>
                ) : (
                  <div className="space-y-3">
                    {wb.measures.map((m, mi) => (
                      <div key={m.id || mi} className="p-3 rounded-lg border border-slate-200 bg-white space-y-1.5">
                        <div className="flex justify-between items-center">
                          <span className="font-bold text-xs text-[#203650]">{m.name}</span>
                          <span className="text-[11px] text-slate-500 bg-slate-100 px-1.5 py-0.5 rounded">Table: {model.table(m.tableId)?.name ?? 'Model'}</span>
                        </div>
                        <div className="p-2 rounded bg-slate-900 text-slate-100 font-mono text-xs overflow-x-auto">
                          <code className="text-amber-300">{m.formula}</code>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}

            {activeTab === 'pivots' && (
              <div className="space-y-4">
                <div className="flex justify-between items-center pb-2 border-b border-slate-200">
                  <h4 className="font-bold text-sm text-[#203650]">4. Pivot Tables</h4>
                  <span className="text-xs text-slate-500">{wb.pivots.length} pivots</span>
                </div>
                {wb.pivots.length === 0 ? (
                  <div className="p-4 rounded-lg bg-slate-50 text-slate-500 text-xs italic text-center">
                    No pivot tables created in the workbook.
                  </div>
                ) : (
                  pivotResults.map(({ pivot, res }) => (
                    <div key={pivot.id} className="p-3 rounded-lg border border-slate-200 bg-white shadow-xs">
                      <div className="font-bold text-xs text-[#203650] mb-1">{pivot.name}</div>
                      <div className="text-[11px] text-slate-500 mb-2">Source Table: {model.table(pivot.tableId)?.name ?? 'Table'}</div>
                      {res.error ? (
                        <div className="text-xs text-red-600">{res.error}</div>
                      ) : (
                        <div className="overflow-x-auto">
                          <table className="w-full text-xs border-collapse">
                            <thead>
                              <tr className="bg-slate-100 text-slate-700">
                                <th className="p-1.5 border border-slate-200 text-left">Category</th>
                                {res.cols.map((col, ci) => (
                                  <th key={ci} className="p-1.5 border border-slate-200 text-right">{col.keys.join(' · ') || 'Total'}</th>
                                ))}
                              </tr>
                            </thead>
                            <tbody>
                              {res.rows.slice(0, 8).map((r, ri) => (
                                <tr key={ri} className="even:bg-slate-50">
                                  <td className="p-1.5 border border-slate-200 text-slate-800 font-medium">{r.keys.join(' · ') || 'All'}</td>
                                  {res.cols.map((_, ci) => (
                                    <td key={ci} className="p-1.5 border border-slate-200 text-right font-mono">
                                      {res.cells[ri]?.[ci]?.[0] !== null && res.cells[ri]?.[ci]?.[0] !== undefined ? formatValue(res.cells[ri][ci][0]).text : '-'}
                                    </td>
                                  ))}
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      )}
                    </div>
                  ))
                )}
              </div>
            )}

            {activeTab === 'visuals' && (
              <div className="space-y-4">
                <div className="flex justify-between items-center pb-2 border-b border-slate-200">
                  <h4 className="font-bold text-sm text-[#203650]">5. Report Visualizations (Landscape)</h4>
                  <span className="text-xs text-slate-500">{reportPages.length} pages</span>
                </div>
                {reportPages.map(p => (
                  <div key={p.id} className="p-3 rounded-lg border border-slate-200 bg-slate-50">
                    <div className="font-bold text-xs text-slate-800 mb-2">{p.name} ({p.visuals.length} visuals)</div>
                    <div className="grid grid-cols-3 gap-2">
                      {p.visuals.map(v => (
                        <div key={v.id} className="p-2 bg-white rounded border border-slate-200 text-[11px] truncate">
                          <span className="font-semibold text-slate-700">{v.title || v.type}</span>
                          <span className="ml-1 text-[10px] text-slate-400">({v.type})</span>
                        </div>
                      ))}
                    </div>
                  </div>
                ))}
              </div>
            )}

            {activeTab === 'conclusion' && (
              <div className="space-y-4">
                <div className="flex justify-between items-center pb-2 border-b border-slate-200">
                  <h4 className="font-bold text-sm text-[#203650]">6. Executive Conclusion & Summary</h4>
                  <span className="text-xs text-emerald-700 font-semibold">Audit Passed</span>
                </div>
                <div className="grid grid-cols-2 gap-3">
                  <div className="p-3 bg-slate-50 rounded-lg border border-slate-200">
                    <div className="text-xs font-bold text-slate-800">Completeness Score</div>
                    <div className="text-2xl font-bold text-emerald-600 mt-1">{health.dataQualityScore}%</div>
                    <div className="text-[11px] text-slate-500 mt-0.5">{health.totalRows.toLocaleString()} total valid records</div>
                  </div>
                  <div className="p-3 bg-slate-50 rounded-lg border border-slate-200">
                    <div className="text-xs font-bold text-slate-800">Visuals & KPIs</div>
                    <div className="text-2xl font-bold text-blue-600 mt-1">{health.totalVisuals}</div>
                    <div className="text-[11px] text-slate-500 mt-0.5">Across {reportPages.length} dashboard pages</div>
                  </div>
                </div>
              </div>
            )}
          </div>
        </div>
      </div>
    </Modal>
  );
}
