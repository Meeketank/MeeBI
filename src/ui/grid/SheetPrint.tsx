// Printing a sheet (Page Layout tab, Ctrl+P): the grid on screen only draws the
// visible cells, so printing renders the print area as a real table instead —
// with formatting, merged cells, conditional formats, repeated header rows,
// optional gridlines/headings, fit-to-width scaling and the sheet's charts.
import React, { useEffect, useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import { Printer } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import type { Sheet, Range, PageSetup, Workbook, PageNumberFormat } from '../../engine/types';
import type { CalcEngine } from '../../engine/calc';
import { getStyle, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../../engine/workbook';
import { PAPER, MARGINS, defaultPageSetup, printRange, pageContentWidth } from '../../engine/pagination';
import { formatValue } from '../../engine/format';
import { isError } from '../../engine/types';
import { cellKey, colToLetters, rangeToA1, parseRange } from '../../engine/address';
import { buildCondFormats } from './condFormat';
import { scalar } from '../../engine/formula/evaluator';
import { TABLE_THEMES } from './Grid';
import { dataForChart } from '../../engine/sheetChart';
import { borderCss, fillCss, textDecoCss, textAlignCss, textSpanCss } from './cellCss';
import { chartToPng, readerFor } from './SheetCharts';
import { Modal, Btn, Select, Checkbox, Field, TextInput } from '../common';
import { headerFooterText, HF_CODES } from '../../engine/objects';
import { MEEBI_LOGO_DATA_URL } from '../export/reportAssets';
import { getPageLabel } from '../export/FullReportDossierDialog';
import { nextFrame } from '../shell/Loading';

export { defaultPageSetup, printRange, pageContentWidth };
type FullPS = ReturnType<typeof defaultPageSetup>;

/** MeeBI Branded Header for Document Print & Preview (matching Exports/Report.docx) */
export function MeeBIPrintHeader({
  fileName,
  sheetName,
  centerText,
}: {
  fileName?: string;
  sheetName?: string;
  centerText?: string;
}) {
  return (
    <div
      className="meebi-print-header"
      style={{
        backgroundColor: '#f4f4f4',
        minHeight: '52px',
        width: '100%',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'space-between',
        padding: '8px 18px',
        borderBottom: '2px solid #203650',
        borderRadius: '4px',
        boxSizing: 'border-box',
        marginBottom: '14px',
        WebkitPrintColorAdjust: 'exact',
        printColorAdjust: 'exact',
      }}
    >
      <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
        <img
          src={MEEBI_LOGO_DATA_URL}
          alt="MeeBI"
          style={{ width: '32px', height: '32px', objectFit: 'contain' }}
        />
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
      <div
        style={{
          fontFamily: 'Inter, Arial, sans-serif',
          fontWeight: 700,
          fontSize: '16px',
          color: '#203650',
          letterSpacing: '0.3px',
          textAlign: 'center',
          flex: 1,
          padding: '0 12px',
          overflow: 'hidden',
          textOverflow: 'ellipsis',
          whiteSpace: 'nowrap',
        }}
      >
        {centerText || fileName || 'Worksheet Document'}
      </div>
      <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end', gap: '2px' }}>
        {sheetName && (
          <span
            style={{
              display: 'inline-block',
              padding: '2px 8px',
              fontSize: '11px',
              fontWeight: 600,
              borderRadius: '4px',
              backgroundColor: '#e0e7ff',
              color: '#3730a3',
              fontFamily: 'Inter, Arial, sans-serif',
            }}
          >
            {sheetName}
          </span>
        )}
        <span style={{ fontSize: '10px', color: '#64748b', fontFamily: 'Arial, sans-serif' }}>
          {new Date().toLocaleDateString(undefined, { year: 'numeric', month: 'short', day: 'numeric' })}
        </span>
      </div>
    </div>
  );
}

/** Signature #3270EC Blue Strip Footer for Document Print & Preview (matching Exports/Report.docx) */
export function MeeBIPrintFooter({
  label = 'Page 1',
  customLeft,
  centerText,
}: {
  label?: string;
  customLeft?: string;
  centerText?: string;
}) {
  return (
    <div
      className="meebi-print-blue-footer"
      style={{
        width: '100%',
        height: '28px',
        backgroundColor: '#3270EC',
        color: '#FFFFFF',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'space-between',
        padding: '0 18px',
        fontFamily: 'Inter, Arial, sans-serif',
        fontSize: '11px',
        fontWeight: 600,
        letterSpacing: '0.3px',
        boxSizing: 'border-box',
        marginTop: '16px',
        borderRadius: '3px',
        WebkitPrintColorAdjust: 'exact',
        printColorAdjust: 'exact',
      }}
    >
      <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
        <img
          src={MEEBI_LOGO_DATA_URL}
          alt="MeeBI"
          style={{ width: '16px', height: '16px', objectFit: 'contain', filter: 'brightness(0) invert(1)' }}
        />
        <span>{customLeft || 'MeeBI Analytics Platform'}</span>
      </div>
      {centerText && <div style={{ fontSize: '10px', opacity: 0.9 }}>{centerText}</div>}
      <div style={{ fontFamily: 'monospace, Arial', fontWeight: 700 }}>
        {label}
      </div>
    </div>
  );
}

function SheetTable({
  wb,
  engine,
  sheet,
  ps,
  isPreview = false,
}: {
  wb: Workbook;
  engine: CalcEngine;
  sheet: Sheet;
  ps: FullPS;
  isPreview?: boolean;
}) {
  const rg = printRange(sheet);
  const getValue = (r: number, c: number) => engine.getValue(sheet.id, r, c);
  const cf = buildCondFormats(sheet, getValue, (f, r, c) => scalar(engine.evaluateFormula(f, sheet.id, r, c)));
  const cols: number[] = [], rows: number[] = [];
  for (let c = rg.c1; c <= rg.c2; c++) if (!sheet.hiddenCols[c]) cols.push(c);
  // In preview mode: only render Page 1 rows (24-36 rows) to keep UI lightning-fast with zero lag.
  // In print mode: limit to 5,000 rows to prevent browser out-of-memory crash on massive 100k+ row datasets.
  const maxRowsLimit = isPreview
    ? Math.min(rg.r2, rg.r1 + (ps.orientation === 'landscape' ? 24 : 36))
    : Math.min(rg.r2, rg.r1 + 5000);
  for (let r = rg.r1; r <= maxRowsLimit; r++) if (!sheet.hiddenRows[r]) rows.push(r);

  const merged = new Map<string, Range>(), covered = new Set<string>();
  for (const m of sheet.merges) {
    merged.set(cellKey(m.r1, m.c1), m);
    for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(cellKey(r, c));
  }
  const widths = cols.map(c => sheet.colWidths[c] ?? DEFAULT_COL_WIDTH);
  const total = widths.reduce((a, b) => a + b, 0) + (ps.headings ? 40 : 0);
  const avail = pageContentWidth(ps);
  // Guarantee NO CUTOFF: fit width if explicitly requested OR if content naturally exceeds printable width
  const shouldScale = ps.fit === 'width' || total > avail;
  const scale = shouldScale ? Math.min(1, avail / Math.max(total, 1)) : 1;
  const grid = ps.gridlines ? '1px solid #d4d4d8' : '1px solid #e2e8f0';
  const headRows = Math.max(0, Math.min(ps.repeatRows, rows.length));

  const cell = (r: number, c: number) => {
    const k = cellKey(r, c);
    if (covered.has(k)) return null;
    const m = merged.get(k);
    const v = getValue(r, c);
    const t = wb.tables.find(x => x.sheetId === sheet.id && r >= x.headerRow && r <= x.endRow && c >= x.c1 && c <= x.c2 && x.banded !== false);
    const th = t ? TABLE_THEMES[t.color ?? 'blue'] ?? TABLE_THEMES.blue : undefined;

    // Professional table styling matching Exports/Report.docx
    const isHeader = r === rg.r1 || (t && r === t.headerRow);
    const isBanded = !isHeader && ((r - (t ? t.headerRow : rg.r1)) % 2 === 1);
    const defaultBg = isHeader ? '#203650' : isBanded ? '#f8fafc' : '#ffffff';
    const defaultFc = isHeader ? '#ffffff' : '#1e293b';

    const tstyle = !t || !th ? undefined : r === t.headerRow ? { bg: th.head, fc: '#ffffff', b: true } : (r - t.headerRow) % 2 === 1 ? { bg: th.band } : undefined;
    const st = { ...(tstyle ?? {}), ...(getStyle(sheet, r, c) ?? {}), ...(cf(r, c, v)?.style ?? {}) };
    const text = isError(v) ? v.code : formatValue(v, st.nf).text;
    const num = typeof v === 'number';
    const span = m ? { rowSpan: rows.filter(x => x >= m.r1 && x <= m.r2).length, colSpan: cols.filter(x => x >= m.c1 && x <= m.c2).length } : {};

    const bg = st.bg || defaultBg;
    const fc = st.fc || defaultFc;
    const isBold = st.b || isHeader;
    const fontSize = scale < 0.65 ? '10px' : scale < 0.85 ? '11px' : st.fs ? `${Math.round(st.fs * 1.15)}px` : '12px';

    return (
      <td key={c} {...span} style={{
        printColorAdjust: 'exact',
        WebkitPrintColorAdjust: 'exact',
        fontWeight: isBold ? 700 : undefined,
        fontStyle: st.i ? 'italic' : undefined,
        ...textDecoCss(st),
        color: fc,
        backgroundColor: bg,
        ...fillCss(st),
        fontSize,
        fontFamily: st.ff || 'Inter, -apple-system, sans-serif',
        textAlign: textAlignCss(st.ha) ?? (num ? 'right' : undefined),
        verticalAlign: st.va === 'top' ? 'top' : st.va === 'middle' ? 'middle' : 'bottom',
        whiteSpace: st.wrap ? 'pre-wrap' : 'nowrap',
        padding: '5px 8px',
        paddingLeft: st.indent ? 8 + st.indent * 10 : 8,
        overflow: 'hidden',
        textOverflow: 'ellipsis',
        boxSizing: 'border-box',
        borderTop: st.bd?.t ? borderCss(st.bd.t, st.bds?.t) : grid,
        borderBottom: st.bd?.b ? borderCss(st.bd.b, st.bds?.b) : grid,
        borderLeft: st.bd?.l ? borderCss(st.bd.l, st.bds?.l) : grid,
        borderRight: st.bd?.r ? borderCss(st.bd.r, st.bds?.r) : grid,
      }}>
        <span style={textSpanCss(st)}>{text}</span>
      </td>
    );
  };

  const manualBreaks = new Set(ps.rowBreaks ?? []);
  const row = (r: number) => (
    <tr key={r} style={{ height: sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT, breakBefore: manualBreaks.has(r) && r > rg.r1 ? 'page' : undefined }}>
      {ps.headings && <th className="ph" style={{ padding: '0 4px', boxSizing: 'border-box', backgroundColor: '#e2e8f0', color: '#475569', fontSize: '10px' }}>{r + 1}</th>}
      {cols.map(c => cell(r, c))}
    </tr>
  );

  return (
    <div className="sheet-print-scale" style={{
      width: shouldScale ? `${avail}px` : `${Math.max(total, avail)}px`,
      maxWidth: '100%',
      zoom: scale,
      transformOrigin: 'top left',
      boxSizing: 'border-box',
    } as React.CSSProperties}>
      <table className="sheet-print-table" style={{ width: '100%', tableLayout: 'fixed', borderCollapse: 'collapse', boxSizing: 'border-box' }}>
        <colgroup>
          {ps.headings && <col style={{ width: 40 }} />}
          {widths.map((w, i) => (
            <col key={i} style={{ width: `${(w / total) * 100}%` }} />
          ))}
        </colgroup>
        {(headRows > 0 || ps.headings) && (
          <thead>
            {ps.headings && (
              <tr>
                <th className="ph" style={{ padding: '0 4px', boxSizing: 'border-box', backgroundColor: '#e2e8f0' }} />
                {cols.map(c => (
                  <th key={c} className="ph" style={{ padding: '4px', boxSizing: 'border-box', backgroundColor: '#e2e8f0', color: '#475569', fontSize: '10px', textAlign: 'center' }}>
                    {colToLetters(c)}
                  </th>
                ))}
              </tr>
            )}
            {rows.slice(0, headRows).map(row)}
          </thead>
        )}
        <tbody>{rows.slice(headRows).map(row)}</tbody>
      </table>
      {(sheet.charts ?? []).map(ch => {
        let url: string | null = null;
        try { url = chartToPng(ch, dataForChart(readerFor(wb, engine, ch.source.sheetId), ch), ch.w, ch.h); } catch { url = null; }
        return url ? <img key={ch.id} src={url} alt={ch.title ?? 'Chart'} style={{ width: ch.w, height: ch.h, display: 'block', marginTop: 16, breakInside: 'avoid' }} /> : null;
      })}
    </div>
  );
}

function pageCss(ps: FullPS, _ctx: { sheet: string; file: string }) {
  const startPage = ps.startPageNumber && ps.startPageNumber > 1 ? ps.startPageNumber : 1;

  return `
    @page {
      size: ${PAPER[ps.paper].label} ${ps.orientation};
      margin: ${MARGINS[ps.margins] / 96}in;
      ${startPage > 1 ? `counter-reset: page ${startPage - 1};` : ''}
    }
    @media print {
      html, body {
        width: 100% !important;
        height: auto !important;
        margin: 0 !important;
        padding: 0 !important;
        overflow: visible !important;
        -webkit-print-color-adjust: exact !important;
        print-color-adjust: exact !important;
        font-family: Inter, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif !important;
      }
      .sheet-print {
        width: 100% !important;
        max-width: 100% !important;
        overflow: visible !important;
      }
      .meebi-print-header {
        -webkit-print-color-adjust: exact !important;
        print-color-adjust: exact !important;
        background-color: #f4f4f4 !important;
      }
      .meebi-print-blue-footer {
        -webkit-print-color-adjust: exact !important;
        print-color-adjust: exact !important;
        background-color: #3270ec !important;
      }
      .sheet-print-scale {
        width: 100% !important;
        max-width: 100% !important;
        overflow: visible !important;
      }
      .sheet-print-table {
        width: 100% !important;
        max-width: 100% !important;
        border-collapse: collapse !important;
        table-layout: fixed !important;
      }
      tr {
        page-break-inside: avoid !important;
      }
      td, th {
        word-break: break-word !important;
        box-sizing: border-box !important;
      }
    }
  `;
}

/** Insert → Header & Footer: text for the top and bottom of every printed page. */
export function HeaderFooterDialog({ onClose }: { onClose: () => void }) {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId)!);
  const file = useStore(s => s.wb.name);
  const [header, setHeader] = useState({ l: '', c: '', r: '', ...sheet.pageSetup?.header });
  const [footer, setFooter] = useState({ l: '', c: '', r: '', ...sheet.pageSetup?.footer });
  const [focus, setFocus] = useState<{ part: 'header' | 'footer'; side: 'l' | 'c' | 'r' }>({ part: 'header', side: 'c' });
  const add = (code: string) => {
    const set = focus.part === 'header' ? setHeader : setFooter;
    set(p => ({ ...p, [focus.side]: (p[focus.side] ? p[focus.side] + ' ' : '') + code }));
  };
  const presets: { label: string; part: 'header' | 'footer'; side: 'l' | 'c' | 'r'; text: string }[] = [
    { label: 'Page 1 of ?', part: 'footer', side: 'c', text: 'Page &[Page] of &[Pages]' },
    { label: 'Sheet name in header', part: 'header', side: 'c', text: '&[Sheet]' },
    { label: 'File name in header', part: 'header', side: 'l', text: '&[File]' },
    { label: 'Printed date', part: 'footer', side: 'r', text: 'Printed &[Date]' },
  ];
  const ctx = { sheet: sheet.name, file };
  const trim = (o: { l: string; c: string; r: string }) => (o.l.trim() || o.c.trim() || o.r.trim() ? { l: o.l.trim() || undefined, c: o.c.trim() || undefined, r: o.r.trim() || undefined } : undefined);
  const save = () => {
    useStore.getState().updateSheet(sheet.id, s => ({ ...s, pageSetup: { ...s.pageSetup, header: trim(header), footer: trim(footer) } }), 'Header and footer');
    onClose();
  };
  const row = (part: 'header' | 'footer', v: { l: string; c: string; r: string }, set: typeof setHeader) => (
    <div className="grid grid-cols-3 gap-2">
      {(['l', 'c', 'r'] as const).map(side => (
        <div key={side}>
          <div className="mb-0.5 text-[11px] text-slate-500">{side === 'l' ? 'Left' : side === 'c' ? 'Centre' : 'Right'}</div>
          <TextInput value={v[side]} onFocus={() => setFocus({ part, side })} onChange={e => set(p => ({ ...p, [side]: e.target.value }))} className={focus.part === part && focus.side === side ? 'ring-1 ring-blue-400' : undefined} />
          <div className="mt-0.5 h-4 truncate text-[11px] text-slate-400">{v[side] ? headerFooterText(v[side], { ...ctx, page: 1, pages: 3 }) : ''}</div>
        </div>
      ))}
    </div>
  );
  return (
    <Modal title="Header & Footer" onClose={onClose} width={620}
      footer={<><Btn onClick={() => { setHeader({ l: '', c: '', r: '' }); setFooter({ l: '', c: '', r: '' }); }}>Clear all</Btn><span className="flex-1" /><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={save}>OK</Btn></>}>
      <div className="space-y-4">
        <div>
          <div className="mb-1 text-sm font-semibold text-slate-700">Header</div>
          {row('header', header, setHeader)}
        </div>
        <div>
          <div className="mb-1 text-sm font-semibold text-slate-700">Footer</div>
          {row('footer', footer, setFooter)}
        </div>
        <div>
          <div className="mb-1 text-xs text-slate-500">Insert into the box you clicked last</div>
          <div className="flex flex-wrap gap-1">{HF_CODES.map(c => <Btn key={c.code} size="sm" onClick={() => add(c.code)}>{c.label}</Btn>)}</div>
        </div>
        <div>
          <div className="mb-1 text-xs text-slate-500">Quick choices</div>
          <div className="flex flex-wrap gap-1">{presets.map(p => <Btn key={p.label} size="sm" onClick={() => (p.part === 'header' ? setHeader : setFooter)(x => ({ ...x, [p.side]: p.text }))}>{p.label}</Btn>)}</div>
        </div>
      </div>
    </Modal>
  );
}

/** Something other than the active sheet to print through the same path: its pages and their @page rule. */
export interface PrintJob { render: () => React.ReactNode; css: string }

/**
 * Print the active sheet (renders an off-screen table, then opens the browser print dialog).
 * Paginated reports pass their own pages as a job; they print the same way.
 */
export function printSheet(job?: PrintJob) {
  window.dispatchEvent(new CustomEvent('meebi:print-sheet', { detail: job }));
}

/** Mounted once: renders the printable table while printing. */
export function SheetPrintHost() {
  const [on, setOn] = useState(false);
  const [job, setJob] = useState<PrintJob | null>(null);
  const wb = useStore(s => s.wb);
  const engine = useStore(s => s.engine);
  const sid = useStore(s => s.activeSheetId);

  useEffect(() => {
    const go = (e: Event) => {
      setJob((e as CustomEvent<PrintJob | undefined>).detail ?? null);
      setOn(true);
    };
    const done = () => {
      setOn(false);
      setJob(null);
      document.body.classList.remove('printing-sheet');
      useUi.getState().setLoading(null);
    };
    window.addEventListener('meebi:print-sheet', go);
    window.addEventListener('afterprint', done);
    return () => {
      window.removeEventListener('meebi:print-sheet', go);
      window.removeEventListener('afterprint', done);
    };
  }, []);

  useEffect(() => {
    if (!on) return;
    document.body.classList.add('printing-sheet');
    useUi.getState().setLoading({
      title: 'Preparing Print / PDF Document',
      stage: 'Rendering pages with MeeBI branding...',
      done: 0.85,
      note: 'Please select "Save as PDF" or your printer in the print dialog.',
    });
    const delay = job ? 800 : 150;
    const t = setTimeout(() => {
      window.print();
      setTimeout(() => {
        setOn(false);
        document.body.classList.remove('printing-sheet');
        useUi.getState().setLoading(null);
      }, 500);
    }, delay);
    return () => clearTimeout(t);
  }, [on, job]);

  if (!on) return null;
  if (job) return createPortal(<div className="sheet-print theme-light"><style>{job.css}</style>{job.render()}</div>, document.body);
  const sheet = wb.sheets.find(s => s.id === sid);
  if (!sheet) return null;
  const ps = { ...defaultPageSetup(), ...sheet.pageSetup };
  const totalRows = Math.max(1, printRange(sheet).r2 - printRange(sheet).r1 + 1);
  const estPages = Math.max(1, Math.ceil(totalRows / 35));
  const footerLabel = getPageLabel(1, estPages, ps.pageNumberFormat ?? 'decimal', ps.splitRomanCount ?? 3, ps.startPageNumber ?? 1);

  return createPortal(
    <div className="sheet-print theme-light">
      <style>{pageCss(ps, { sheet: sheet.name, file: wb.name })}</style>
      <div style={{ textAlign: ps.center ? 'center' : undefined }}>
        <div style={{ display: 'inline-block', textAlign: 'left', width: '100%', maxWidth: '100%' }}>
          <MeeBIPrintHeader
            fileName={ps.showHeaderFileName !== false ? wb.name : ''}
            sheetName={sheet.name}
            centerText={ps.header?.c ? headerFooterText(ps.header.c, { sheet: sheet.name, file: wb.name, page: 1 }) : undefined}
          />

          <SheetTable wb={wb} engine={engine} sheet={sheet} ps={ps} isPreview={false} />

          <MeeBIPrintFooter
            label={footerLabel}
            customLeft={ps.showFooterLogo !== false ? 'MeeBI Analytics Platform' : ''}
            centerText={ps.footer?.c ? headerFooterText(ps.footer.c, { sheet: sheet.name, file: wb.name, page: 1 }) : undefined}
          />
        </div>
      </div>
    </div>,
    document.body,
  );
}

/** Ctrl+P / File → Print: settings on the left, a page preview on the right (like Excel's Backstage print). */
export function PrintPreviewDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const engine = useStore(s => s.engine);
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId)!);
  const ps = { ...defaultPageSetup(), ...sheet.pageSetup };
  const [areaText, setAreaText] = useState(sheet.pageSetup?.area ? rangeToA1(sheet.pageSetup.area) : '');
  const set = (patch: Partial<PageSetup>) => useStore.getState().updateSheet(sheet.id, s => ({ ...s, pageSetup: { ...s.pageSetup, ...patch } }), 'Page setup');
  const paper = PAPER[ps.paper];
  const pw = ps.orientation === 'landscape' ? paper.h : paper.w, ph = ps.orientation === 'landscape' ? paper.w : paper.h;
  const previewScale = Math.min(1, 460 / pw);
  const rg = printRange(sheet);
  const totalRows = Math.max(1, rg.r2 - rg.r1 + 1);
  const cells = useMemo(() => totalRows * (rg.c2 - rg.c1 + 1), [totalRows, rg.c1, rg.c2]);
  const estPages = Math.max(1, Math.ceil(totalRows / (ps.orientation === 'landscape' ? 24 : 36)));
  const pageLabel = getPageLabel(1, estPages, ps.pageNumberFormat ?? 'decimal', ps.splitRomanCount ?? 3, ps.startPageNumber ?? 1);

  const handlePrintClick = async () => {
    useUi.getState().setLoading({
      title: 'Preparing Print / PDF Document',
      stage: `Compiling ${sheet.name} with MeeBI branding...`,
      done: 0.35,
      note: 'Generating high-resolution printable layout. The browser print window will open automatically.',
    });
    await nextFrame();
    onClose();
    setTimeout(() => {
      printSheet();
    }, 60);
  };

  return (
    <Modal
      title="Print"
      onClose={onClose}
      width={1020}
      footer={
        <>
          <span className="mr-auto self-center text-xs text-slate-500">
            Printing {sheet.name}!{rangeToA1(rg)} · {cells.toLocaleString()} cells (~{estPages} page{estPages > 1 ? 's' : ''}){sheet.charts?.length ? ` · ${sheet.charts.length} chart${sheet.charts.length > 1 ? 's' : ''}` : ''}
          </span>
          <Btn onClick={onClose}>Cancel</Btn>
          <Btn variant="primary" onClick={handlePrintClick}>
            <Printer className="h-4 w-4" />
            Print / Save as PDF
          </Btn>
        </>
      }
    >
      <div className="grid gap-5 md:grid-cols-[260px_1fr]">
        <div className="space-y-3">
          <Field label="Orientation"><Select value={ps.orientation} onChange={v => set({ orientation: v as PageSetup['orientation'] })} options={[{ value: 'portrait', label: 'Portrait' }, { value: 'landscape', label: 'Landscape' }]} /></Field>
          <Field label="Paper size"><Select value={ps.paper} onChange={v => set({ paper: v as PageSetup['paper'] })} options={Object.entries(PAPER).map(([k, p]) => ({ value: k, label: p.label }))} /></Field>
          <Field label="Margins"><Select value={ps.margins} onChange={v => set({ margins: v as PageSetup['margins'] })} options={[{ value: 'normal', label: 'Normal (0.75")' }, { value: 'narrow', label: 'Narrow (0.375")' }, { value: 'wide', label: 'Wide (1")' }]} /></Field>
          <Field label="Scaling"><Select value={ps.fit} onChange={v => set({ fit: v as PageSetup['fit'] })} options={[{ value: 'none', label: 'Actual size' }, { value: 'width', label: 'Fit all columns on one page' }]} /></Field>
          <Field label="Print area" hint="Leave empty to print everything used on the sheet.">
            <div className="flex gap-1">
              <TextInput value={areaText} onChange={e => setAreaText(e.target.value)} placeholder={rangeToA1(printRange({ ...sheet, pageSetup: undefined }))} className="font-mono" />
              <Btn size="sm" onClick={() => { const r = areaText.trim() ? parseRange(areaText.trim()) : null; if (areaText.trim() && !r) { useStore.getState().toast('Type a range like A1:F40.', 'error'); return; } set({ area: r ?? undefined }); }}>Set</Btn>
            </div>
          </Field>
          <Field label="Repeat header rows on every page"><Select value={String(ps.repeatRows)} onChange={v => set({ repeatRows: +v })} options={[0, 1, 2, 3].map(n => ({ value: String(n), label: n ? `First ${n} row${n > 1 ? 's' : ''}` : 'None' }))} /></Field>
          <div className="space-y-1.5 border-t border-slate-200 pt-2.5">
            <Checkbox checked={ps.showHeaderFileName !== false} onChange={b => set({ showHeaderFileName: b })} label="Show file name in header (top left)" />
            <Checkbox checked={ps.showFooterLogo !== false} onChange={b => set({ showFooterLogo: b })} label="Show MeeBI branding in footer (bottom left)" />
          </div>
          <div className="space-y-2 border-t border-slate-200 pt-2.5">
            <Field label="Page numbering format">
              <Select value={ps.pageNumberFormat ?? 'decimal'} onChange={v => set({ pageNumberFormat: v as PageNumberFormat })} options={[
                { value: 'decimal', label: 'Normal Arabic (1, 2, 3…)' },
                { value: 'page-of-pages', label: 'Page 1 of N' },
                { value: 'roman-lower', label: 'Roman Lower (i, ii, iii…)' },
                { value: 'roman-upper', label: 'Roman Upper (I, II, III…)' },
                { value: 'split-roman-decimal', label: 'Split: Roman on front page(s), then 1…' },
              ]} />
            </Field>
            {ps.pageNumberFormat === 'split-roman-decimal' && (
              <Field label="Roman front pages count">
                <TextInput type="number" min="1" value={String(ps.splitRomanCount ?? 1)} onChange={e => set({ splitRomanCount: Math.max(1, parseInt(e.target.value) || 1) })} />
              </Field>
            )}
            <Field label="Start numbering from page">
              <TextInput type="number" min="1" value={String(ps.startPageNumber ?? 1)} onChange={e => set({ startPageNumber: Math.max(1, parseInt(e.target.value) || 1) })} placeholder="1" />
            </Field>
          </div>
          <div className="space-y-1.5 border-t border-slate-200 pt-2.5">
            <Checkbox checked={ps.gridlines} onChange={b => set({ gridlines: b })} label="Print gridlines" />
            <Checkbox checked={ps.headings} onChange={b => set({ headings: b })} label="Print row and column headings" />
            <Checkbox checked={ps.center} onChange={b => set({ center: b })} label="Center on page" />
          </div>
        </div>
        <div className="flex max-h-[62vh] justify-center overflow-auto rounded-lg bg-slate-200 p-4">
          <div className="theme-light relative shrink-0 overflow-hidden bg-white shadow-xl rounded-sm" style={{ width: pw * previewScale, height: ph * previewScale }} aria-label="Page 1 preview">
            <div
              className="sheet-print-preview absolute left-0 top-0 origin-top-left flex flex-col justify-between"
              style={{
                width: pw,
                height: ph,
                padding: MARGINS[ps.margins],
                transform: `scale(${previewScale})`,
                textAlign: ps.center ? 'center' : undefined,
                overflow: 'hidden',
                boxSizing: 'border-box',
              }}
            >
              <div>
                <MeeBIPrintHeader
                  fileName={ps.showHeaderFileName !== false ? wb.name : ''}
                  sheetName={sheet.name}
                  centerText={ps.header?.c ? headerFooterText(ps.header.c, { sheet: sheet.name, file: wb.name, page: 1 }) : undefined}
                />
                <div style={{ width: '100%', overflow: 'hidden' }}>
                  <SheetTable wb={wb} engine={engine} sheet={sheet} ps={ps} isPreview={true} />
                </div>
                {totalRows > (ps.orientation === 'landscape' ? 24 : 36) && (
                  <div className="text-[11px] text-slate-400 text-center mt-2 font-sans italic">
                    Showing Page 1 of ~{estPages} pages ({cells.toLocaleString()} cells total)
                  </div>
                )}
              </div>
              <MeeBIPrintFooter
                label={pageLabel}
                customLeft={ps.showFooterLogo !== false ? 'MeeBI Analytics Platform' : ''}
                centerText={ps.footer?.c ? headerFooterText(ps.footer.c, { sheet: sheet.name, file: wb.name, page: 1 }) : undefined}
              />
            </div>
          </div>
        </div>
      </div>
    </Modal>
  );
}

