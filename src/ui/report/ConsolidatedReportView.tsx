import { useState, useMemo, useEffect, useLayoutEffect, useRef } from 'react';
import {
  FileText, Printer, Download, Settings, ZoomIn, ZoomOut,
} from 'lucide-react';
import JSZip from 'jszip';
import { useStore } from '../../store/store';
import { Btn, TextInput, Select, cx, Checkbox } from '../common';
import {
  ConsolidatedReportDoc,
  printConsolidatedReport,
  getPageLabel,
  paperSizeMm,
  type DossierSection
} from '../export/ConsolidatedReportDoc';
import { exportPagesPdf } from './capture';
import { useUi } from '../../store/ui';
import type { PageNumberFormat } from '../../engine/types';
import { downloadBlob } from '../../io/exporter';
import { withLoading } from '../shell/Loading';

export function ConsolidatedReportView() {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);

  const [docTitle, setDocTitle] = useState(wb.name || 'MeeBI Analytics Report');
  const [includeFirstPageHeader, setIncludeFirstPageHeader] = useState(true);
  const [showPageNumbers, setShowPageNumbers] = useState(true);
  const [pageNumberFormat, setPageNumberFormat] = useState<PageNumberFormat>('decimal');
  const [splitRomanLimit, setSplitRomanLimit] = useState(3);
  const [startPageNumber, setStartPageNumber] = useState(1);
  const [showSettings, setShowSettings] = useState(false);

  const [activeSection, setActiveSection] = useState<DossierSection>('all');
  const [docLoading, setDocLoading] = useState(true);
  // the pages are A4 wide; on a phone or tablet they shrink to fit the screen (like a PDF viewer), with zoom buttons
  const scrollRef = useRef<HTMLDivElement>(null);
  const docRef = useRef<HTMLDivElement>(null);
  const [zoom, setZoom] = useState<number | null>(null); // null = fit to width
  const [box, setBox] = useState({ cw: 0, w: 0, h: 0 });
  useLayoutEffect(() => {
    const sc = scrollRef.current, doc = docRef.current;
    if (!sc || !doc) return;
    const measure = () => {
      const cs = getComputedStyle(sc);
      const cw = sc.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight);
      setBox(b => (b.cw === cw && b.w === doc.offsetWidth && b.h === doc.offsetHeight ? b : { cw, w: doc.offsetWidth, h: doc.offsetHeight }));
    };
    measure();
    const ro = new ResizeObserver(measure);
    ro.observe(sc); ro.observe(doc);
    return () => ro.disconnect();
  }, [docLoading]);
  const fitScale = box.w > 0 && box.cw > 0 ? Math.min(1, box.cw / box.w) : 1;
  const scale = zoom ?? fitScale;
  const narrow = fitScale < 0.999;

  useEffect(() => {
    setDocLoading(true);
    const t = setTimeout(() => {
      setDocLoading(false);
    }, 140);
    return () => clearTimeout(t);
  }, []);

  const stats = useMemo(() => {
    const totalTables = wb.tables.length;
    const totalRelationships = wb.relationships?.length ?? 0;
    const totalMeasures = wb.measures?.length ?? 0;
    const totalPivots = wb.pivots.length;
    const totalVisuals = wb.reports.reduce((acc, r) => acc + (r.pages?.reduce((pAcc, p) => pAcc + (p.visuals?.length ?? 0), 0) ?? 0), 0);
    return { totalTables, totalRelationships, totalMeasures, totalPivots, totalVisuals };
  }, [wb]);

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
      sectionFilter: activeSection,
    });
  };

  // the PDF is made from the pages on screen, so it matches the preview exactly; printing goes through the
  // browser, and phone browsers (Safari above all) squeeze, split and add their own headers to the pages
  const [pdfBusy, setPdfBusy] = useState(false);
  const handleDownloadPdf = async () => {
    const doc = docRef.current;
    const nodes = doc ? Array.from(doc.querySelectorAll<HTMLElement>('.dossier-page, .dossier-landscape')) : [];
    if (!nodes.length || pdfBusy) return;
    const { w, h } = paperSizeMm('auto');
    setPdfBusy(true);
    try {
      await exportPagesPdf(
        nodes.map(node => (node.classList.contains('dossier-landscape') ? { node, widthMm: h, heightMm: w } : { node, widthMm: w, heightMm: h })),
        docTitle || wb.name || 'MeeBI Report',
        i => useUi.getState().setLoading({ title: i === 0 ? 'Making the PDF…' : undefined, done: i / nodes.length, stage: `Page ${i + 1} of ${nodes.length}` }),
      );
      useStore.getState().toast('Downloaded the report as a PDF', 'success');
    } catch (err) {
      console.error('PDF export failed:', err);
      useStore.getState().toast('The PDF could not be made. Use Print instead.', 'error');
    } finally {
      useUi.getState().setLoading(null);
      setPdfBusy(false);
    }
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
    th, td { border: 1px solid #cbd5e1; padding: 6px 10px; text-align: left; }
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
  <p>Consolidated data schema generated by MeeBI.</p>
</body>
</html>`;
    const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
    downloadBlob(blob, `${(wb.name || 'Report').replace(/[^a-zA-Z0-9_-]/g, '_')}_Consolidated_Report.html`);
    useStore.getState().toast('Downloaded HTML Dossier', 'success');
  };

  return (
    <div className="flex flex-col h-full min-h-0 w-full overflow-hidden bg-slate-200/70">
      {/* Top Action & Navigation Bar */}
      <div className="no-print flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-white px-3 sm:px-4 py-2.5 shadow-xs shrink-0 z-10">
        <div className="flex flex-wrap items-center gap-3">
          <div className="flex items-center gap-2">
            <span className="flex h-8 w-8 items-center justify-center rounded-lg bg-blue-600 text-white shadow-xs shrink-0">
              <FileText className="h-4 w-4" />
            </span>
            <div className="hidden sm:block">
              <div className="text-xs font-bold text-slate-900 leading-tight">Consolidated Report</div>
              <div className="text-[10px] text-slate-500">Full Visuals, Formulas, Schema & Conclusion</div>
            </div>
          </div>

          <div className="hidden sm:block h-5 w-px bg-slate-200" />

          {/* Document Title Editor */}
          <div className="flex items-center gap-1.5">
            <span id="crv-title-l" className="text-[11px] font-medium text-slate-500 shrink-0">Title:</span>
            <TextInput aria-labelledby="crv-title-l"
              value={docTitle}
              onChange={e => setDocTitle(e.target.value)}
              className="text-xs font-semibold text-[#203650] w-36 sm:w-56 h-7"
            />
          </div>

          {/* Section Selector Dropdown (Replaces horizontal pills to save space & support mobile) */}
          <div className="flex items-center gap-1.5">
            <span id="crv-section-l" className="text-[11px] font-medium text-slate-500 shrink-0">Section:</span>
            <Select aria-labelledby="crv-section-l"
              value={activeSection}
              onChange={v => setActiveSection(v as DossierSection)}
              options={[
                { value: 'all', label: `All Pages (Complete Dossier)` },
                { value: 'schema', label: `1. Schema (${stats.totalTables})` },
                ...(stats.totalRelationships > 0 ? [{ value: 'relationships', label: `2. Relations (${stats.totalRelationships})` }] : []),
                ...(stats.totalMeasures > 0 ? [{ value: 'measures', label: `3. Measures (${stats.totalMeasures})` }] : []),
                ...(stats.totalPivots > 0 ? [{ value: 'pivots', label: `4. Pivots (${stats.totalPivots})` }] : []),
                { value: 'visuals', label: `5. Visuals (${stats.totalVisuals})` },
                { value: 'conclusion', label: `6. Conclusion & Audit` },
              ]}
              className="text-xs font-semibold text-[#203650] h-7 w-44 sm:w-56"
            />
          </div>
        </div>

        {/* Action Buttons */}
        <div className="flex flex-wrap items-center gap-2">
          <Select aria-label="Page number style"
            value={pageNumberFormat}
            onChange={v => setPageNumberFormat(v as PageNumberFormat)}
            options={[
              { value: 'decimal', label: 'Page 1, 2, 3…' },
              { value: 'page-of-pages', label: 'Page 1 of N' },
              { value: 'roman-lower', label: 'Roman i, ii, iii…' },
              { value: 'split-roman-decimal', label: 'Split Roman' },
            ]}
            className="text-xs h-7 w-32 shrink-0"
          />

          {narrow && (
            <div className="flex shrink-0 items-center rounded-md border border-slate-200" role="group" aria-label="Page zoom">
              <button type="button" className="p-1.5 text-slate-600 disabled:opacity-40" aria-label="Zoom out" disabled={scale <= 0.3} onClick={() => setZoom(Math.max(0.3, Math.round((scale - 0.1) * 10) / 10))}><ZoomOut className="h-3.5 w-3.5" /></button>
              <button type="button" className="min-w-[3.25rem] px-1 text-[11px] font-semibold text-slate-700" title="Fit the page to the screen" onClick={() => setZoom(null)}>{zoom === null ? 'Fit' : `${Math.round(scale * 100)}%`}</button>
              <button type="button" className="p-1.5 text-slate-600 disabled:opacity-40" aria-label="Zoom in" disabled={scale >= 1.5} onClick={() => setZoom(Math.min(1.5, Math.round((scale + 0.1) * 10) / 10))}><ZoomIn className="h-3.5 w-3.5" /></button>
            </div>
          )}

          <button
            type="button"
            onClick={() => setShowSettings(!showSettings)}
            className={cx('p-1.5 rounded-md border text-slate-600 hover:bg-slate-50 transition-colors shrink-0', showSettings ? 'bg-blue-50 border-blue-300 text-blue-700' : 'border-slate-200')}
            title="Report Page & Layout Settings"
          >
            <Settings className="h-3.5 w-3.5" />
          </button>

          <Btn onClick={handleDownloadDocx} variant="ghost" size="sm" className="hidden sm:inline-flex gap-1 text-xs text-blue-700 hover:bg-blue-50 border border-blue-200 h-7 shrink-0">
            <Download className="h-3 w-3" />
            Word (.docx)
          </Btn>

          <Btn onClick={handleDownloadHtml} variant="ghost" size="sm" className="hidden md:inline-flex gap-1 text-xs text-slate-600 h-7 shrink-0">
            <Download className="h-3 w-3" />
            HTML
          </Btn>

          <Btn size="sm" onClick={handlePrint} title="Print with the browser" className="gap-1.5 text-xs h-7 shrink-0">
            <Printer className="h-3.5 w-3.5" />
            <span className="hidden sm:inline">Print</span>
          </Btn>

          <Btn variant="primary" size="sm" onClick={handleDownloadPdf} disabled={pdfBusy || docLoading} title="Save the report as a PDF, page for page as shown here" className="gap-1.5 bg-[#265EE1] hover:bg-blue-700 text-xs font-semibold h-7 shadow-xs shrink-0">
            <Download className="h-3.5 w-3.5" />
            <span>Download PDF</span>
          </Btn>
        </div>
      </div>

      {/* Settings Bar (if opened) */}
      {showSettings && (
        <div className="bg-white border-b border-slate-200 px-4 sm:px-6 py-2 flex flex-wrap items-center justify-between gap-4 text-xs text-slate-700 shadow-xs shrink-0">
          <div className="flex flex-wrap items-center gap-6">
            <Checkbox
              checked={includeFirstPageHeader}
              onChange={setIncludeFirstPageHeader}
              label="MeeBI First Page Header"
            />
            <Checkbox
              checked={showPageNumbers}
              onChange={setShowPageNumbers}
              label="Blue Strip Footer with Page Numbers"
            />
          </div>
          <div className="flex items-center gap-4">
            {pageNumberFormat === 'split-roman-decimal' && (
              <div className="flex items-center gap-1.5">
                <span className="text-[11px] text-slate-500">Roman limit:</span>
                <TextInput
                  type="number"
                  min="1"
                  max="10"
                  value={String(splitRomanLimit)}
                  onChange={e => setSplitRomanLimit(Math.max(1, parseInt(e.target.value) || 1))}
                  className="w-12 h-6 text-xs text-center font-bold"
                />
              </div>
            )}
            <div className="flex items-center gap-1.5">
              <span className="text-[11px] text-slate-500">Start Page:</span>
              <TextInput
                type="number"
                min="1"
                value={String(startPageNumber)}
                onChange={e => setStartPageNumber(Math.max(1, parseInt(e.target.value) || 1))}
                className="w-12 h-6 text-xs text-center"
              />
            </div>
          </div>
        </div>
      )}

      {/* Main Document Preview Container (Fully scrollable with authentic page paper look) */}
      <div ref={scrollRef} tabIndex={0} aria-label="Report preview" className="flex-1 min-h-0 w-full overflow-y-auto overflow-x-auto p-3 sm:p-6 md:p-8 flex flex-col items-center">
        {docLoading ? (
          <div className="w-full max-w-3xl flex flex-col items-center justify-center min-h-[460px] p-8 space-y-4 bg-white rounded-xl border border-slate-200 shadow-sm animate-pulse">
            <div className="flex h-14 w-14 items-center justify-center rounded-2xl bg-blue-600 text-white shadow-xl shadow-blue-500/25">
              <FileText className="h-7 w-7" />
            </div>
            <div className="text-center space-y-1">
              <div className="text-base font-bold text-slate-800">Compiling Consolidated Report…</div>
              <div className="text-xs text-slate-500 flex items-center justify-center gap-1.5">
                <span className="inline-block h-2 w-2 rounded-full bg-blue-600 animate-ping" />
                <span>Generating schema tables, relationships, DAX formulas, pivots and landscape visuals…</span>
              </div>
            </div>
            <div className="w-full space-y-3 pt-4">
              <div className="h-4 w-1/3 bg-slate-200 rounded" />
              <div className="h-28 w-full bg-slate-100 rounded-lg" />
              <div className="h-4 w-1/4 bg-slate-200 rounded" />
              <div className="h-28 w-full bg-slate-100 rounded-lg" />
            </div>
          </div>
        ) : (
          // the scaled page keeps its scaled size in the layout, so the screen scrolls over all of it and nothing is cut off
          <div className="shrink-0" style={narrow ? { width: box.w * scale, height: box.h * scale, alignSelf: scale * box.w > box.cw ? 'flex-start' : undefined } : undefined}>
          <div ref={docRef} className="w-max consolidated-preview-container flex flex-col items-center" style={narrow ? { transform: `scale(${scale})`, transformOrigin: 'top left' } : undefined}>
            <ConsolidatedReportDoc
              wb={wb}
              model={model}
              docTitle={docTitle}
              includeFirstPageHeader={includeFirstPageHeader}
              showPageNumbers={showPageNumbers}
              pageNumberFormat={pageNumberFormat}
              splitRomanLimit={splitRomanLimit}
              startPageNumber={startPageNumber}
              sectionFilter={activeSection}
            />
          </div>
          </div>
        )}
      </div>
    </div>
  );
}
