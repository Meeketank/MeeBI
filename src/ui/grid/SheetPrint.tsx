// Printing a sheet (Page Layout tab, Ctrl+P): the grid on screen only draws the
// visible cells, so printing renders the print area as a real table instead —
// with formatting, merged cells, conditional formats, repeated header rows,
// optional gridlines/headings, fit-to-width scaling and the sheet's charts.

import React, { useEffect, useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import { Printer } from 'lucide-react';
import { useStore } from '../../store/store';
import type { Sheet, Range, PageSetup, Workbook } from '../../engine/types';
import type { CalcEngine } from '../../engine/calc';
import { getStyle, usedExtent, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../../engine/workbook';
import { formatValue } from '../../engine/format';
import { isError } from '../../engine/types';
import { cellKey, colToLetters, rangeToA1, parseRange } from '../../engine/address';
import { buildCondFormats } from './condFormat';
import { TABLE_THEMES } from './Grid';
import { dataForChart } from '../../engine/sheetChart';
import { borderCss, fillCss, textDecoCss, textAlignCss, textSpanCss } from './cellCss';
import { chartToPng, readerFor } from './SheetCharts';
import { Modal, Btn, Select, Checkbox, Field, TextInput } from '../common';
import { headerFooterCss, headerFooterText, HF_CODES } from '../../engine/objects';

const PAPER = { a4: { w: 794, h: 1123, label: 'A4' }, letter: { w: 816, h: 1056, label: 'Letter' }, legal: { w: 816, h: 1344, label: 'Legal' }, a3: { w: 1123, h: 1587, label: 'A3' } } as const;
const MARGINS = { normal: 72, narrow: 36, wide: 96 } as const;

export function defaultPageSetup(): Required<Omit<PageSetup, 'area' | 'header' | 'footer'>> & Pick<PageSetup, 'area' | 'header' | 'footer'> {
  return { orientation: 'portrait', paper: 'a4', margins: 'normal', fit: 'width', gridlines: false, headings: false, repeatRows: 0, center: false, area: undefined };
}

export function printRange(sheet: Sheet): Range {
  if (sheet.pageSetup?.area) return sheet.pageSetup.area;
  const ext = usedExtent(sheet);
  let r2 = Math.max(0, ext.rows - 1), c2 = Math.max(0, ext.cols - 1);
  for (const m of sheet.merges) { r2 = Math.max(r2, m.r2); c2 = Math.max(c2, m.c2); }
  return { r1: 0, c1: 0, r2, c2 };
}

/** Printable page content width in CSS pixels. */
export function pageContentWidth(ps: ReturnType<typeof defaultPageSetup>) {
  const paper = PAPER[ps.paper];
  return (ps.orientation === 'landscape' ? paper.h : paper.w) - 2 * MARGINS[ps.margins];
}

function SheetTable({ wb, engine, sheet, ps }: { wb: Workbook; engine: CalcEngine; sheet: Sheet; ps: ReturnType<typeof defaultPageSetup> }) {
  const rg = printRange(sheet);
  const getValue = (r: number, c: number) => engine.getValue(sheet.id, r, c);
  const cf = buildCondFormats(sheet, getValue);
  const cols: number[] = [], rows: number[] = [];
  for (let c = rg.c1; c <= rg.c2; c++) if (!sheet.hiddenCols[c]) cols.push(c);
  for (let r = rg.r1; r <= Math.min(rg.r2, rg.r1 + 20000); r++) if (!sheet.hiddenRows[r]) rows.push(r);
  const merged = new Map<string, Range>(), covered = new Set<string>();
  for (const m of sheet.merges) {
    merged.set(cellKey(m.r1, m.c1), m);
    for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(cellKey(r, c));
  }
  const widths = cols.map(c => sheet.colWidths[c] ?? DEFAULT_COL_WIDTH);
  const total = widths.reduce((a, b) => a + b, 0) + (ps.headings ? 40 : 0);
  const avail = pageContentWidth(ps);
  const scale = ps.fit === 'width' ? Math.min(1, avail / total) : 1;
  const grid = ps.gridlines ? '1px solid #d4d4d8' : undefined;
  const headRows = Math.max(0, Math.min(ps.repeatRows, rows.length));
  const cell = (r: number, c: number) => {
    const k = cellKey(r, c);
    if (covered.has(k)) return null;
    const m = merged.get(k);
    const v = getValue(r, c);
    const t = wb.tables.find(x => x.sheetId === sheet.id && r >= x.headerRow && r <= x.endRow && c >= x.c1 && c <= x.c2 && x.banded !== false);
    const th = t ? TABLE_THEMES[t.color ?? 'blue'] ?? TABLE_THEMES.blue : undefined;
    const tstyle = !t || !th ? undefined : r === t.headerRow ? { bg: th.head, fc: '#ffffff', b: true } : (r - t.headerRow) % 2 === 1 ? { bg: th.band } : undefined;
    const st = { ...(tstyle ?? {}), ...(getStyle(sheet, r, c) ?? {}), ...(cf(r, c, v)?.style ?? {}) };
    const text = isError(v) ? v.code : formatValue(v, st.nf).text;
    const num = typeof v === 'number';
    const span = m ? { rowSpan: rows.filter(x => x >= m.r1 && x <= m.r2).length, colSpan: cols.filter(x => x >= m.c1 && x <= m.c2).length } : {};
    return (
      <td key={c} {...span} style={{ printColorAdjust: 'exact', WebkitPrintColorAdjust: 'exact',
        fontWeight: st.b ? 700 : undefined, fontStyle: st.i ? 'italic' : undefined, ...textDecoCss(st),
        color: st.fc, backgroundColor: st.bg, ...fillCss(st), fontSize: st.fs ? st.fs * 1.2 : undefined, fontFamily: st.ff,
        textAlign: textAlignCss(st.ha) ?? (num ? 'right' : undefined), verticalAlign: st.va === 'top' ? 'top' : st.va === 'middle' ? 'middle' : 'bottom',
        whiteSpace: st.wrap ? 'pre-wrap' : 'pre', paddingLeft: st.indent ? 4 + st.indent * 10 : undefined,
        borderTop: st.bd?.t ? borderCss(st.bd.t, st.bds?.t) : grid, borderBottom: st.bd?.b ? borderCss(st.bd.b, st.bds?.b) : grid,
        borderLeft: st.bd?.l ? borderCss(st.bd.l, st.bds?.l) : grid, borderRight: st.bd?.r ? borderCss(st.bd.r, st.bds?.r) : grid,
      }}><span style={textSpanCss(st)}>{text}</span></td>
    );
  };
  const row = (r: number) => (
    <tr key={r} style={{ height: sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT }}>
      {ps.headings && <th className="ph">{r + 1}</th>}
      {cols.map(c => cell(r, c))}
    </tr>
  );
  return (
    <div className="sheet-print-scale" style={{ zoom: scale } as React.CSSProperties}>
      <table className="sheet-print-table" style={{ width: total }}>
        <colgroup>{ps.headings && <col style={{ width: 40 }} />}{widths.map((w, i) => <col key={i} style={{ width: w }} />)}</colgroup>
        {(headRows > 0 || ps.headings) && (
          <thead>
            {ps.headings && <tr><th className="ph" />{cols.map(c => <th key={c} className="ph">{colToLetters(c)}</th>)}</tr>}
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

function pageCss(ps: ReturnType<typeof defaultPageSetup>, ctx: { sheet: string; file: string }) {
  // header and footer go in the page margin boxes, so every printed page gets them with its own page number
  const box = (where: string, s?: string) => (s?.trim() ? `@${where} { content: ${headerFooterCss(s, ctx)}; font: 9pt Inter, Arial, sans-serif; color: #334155; }` : '');
  const hf = [box('top-left', ps.header?.l), box('top-center', ps.header?.c), box('top-right', ps.header?.r), box('bottom-left', ps.footer?.l), box('bottom-center', ps.footer?.c), box('bottom-right', ps.footer?.r)].join(' ');
  return `@page { size: ${PAPER[ps.paper].label} ${ps.orientation}; margin: ${MARGINS[ps.margins] / 96}in; ${hf} }`;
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
    const go = (e: Event) => { setJob((e as CustomEvent<PrintJob | undefined>).detail ?? null); setOn(true); };
    const done = () => { setOn(false); setJob(null); document.body.classList.remove('printing-sheet'); };
    window.addEventListener('meebi:print-sheet', go);
    window.addEventListener('afterprint', done);
    return () => { window.removeEventListener('meebi:print-sheet', go); window.removeEventListener('afterprint', done); };
  }, []);
  useEffect(() => {
    if (!on) return;
    document.body.classList.add('printing-sheet');
    const t = setTimeout(() => { window.print(); setTimeout(() => { setOn(false); document.body.classList.remove('printing-sheet'); }, 500); }, 60);
    return () => clearTimeout(t);
  }, [on]);
  if (!on) return null;
  if (job) return createPortal(<div className="sheet-print"><style>{job.css}</style>{job.render()}</div>, document.body);
  const sheet = wb.sheets.find(s => s.id === sid);
  if (!sheet) return null;
  const ps = { ...defaultPageSetup(), ...sheet.pageSetup };
  return createPortal(
    <div className="sheet-print">
      <style>{pageCss(ps, { sheet: sheet.name, file: wb.name })}</style>
      <div style={{ textAlign: ps.center ? 'center' : undefined }}><div style={{ display: 'inline-block', textAlign: 'left' }}><SheetTable wb={wb} engine={engine} sheet={sheet} ps={ps} /></div></div>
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
  const cells = useMemo(() => (rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1), [rg.r1, rg.r2, rg.c1, rg.c2]);
  return (
    <Modal title="Print" onClose={onClose} width={980}
      footer={<><span className="mr-auto self-center text-xs text-slate-500">Printing {sheet.name}!{rangeToA1(rg)} · {cells.toLocaleString()} cells{sheet.charts?.length ? ` · ${sheet.charts.length} chart${sheet.charts.length > 1 ? 's' : ''}` : ''}</span>
        <Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={() => { onClose(); setTimeout(() => printSheet(), 50); }}><Printer className="h-4 w-4" />Print / Save as PDF</Btn></>}>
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
          <div className="space-y-1.5">
            <Checkbox checked={ps.gridlines} onChange={b => set({ gridlines: b })} label="Print gridlines" />
            <Checkbox checked={ps.headings} onChange={b => set({ headings: b })} label="Print row and column headings" />
            <Checkbox checked={ps.center} onChange={b => set({ center: b })} label="Center on page" />
          </div>
        </div>
        <div className="flex max-h-[62vh] justify-center overflow-auto rounded-lg bg-slate-200 p-4">
          <div className="relative shrink-0 overflow-hidden bg-white shadow-lg" style={{ width: pw * previewScale, height: ph * previewScale }} aria-label="Page 1 preview">
            <div className="sheet-print-preview absolute left-0 top-0 origin-top-left" style={{ width: pw, height: ph, padding: MARGINS[ps.margins], transform: `scale(${previewScale})`, textAlign: ps.center ? 'center' : undefined, overflow: 'hidden' }}>
              <div style={{ display: 'inline-block', textAlign: 'left' }}><SheetTable wb={wb} engine={engine} sheet={sheet} ps={ps} /></div>
            </div>
            {(['header', 'footer'] as const).map(part => ps[part] && (
              <div key={part} className="absolute left-0 right-0 flex justify-between gap-2 text-slate-600" style={{ [part === 'header' ? 'top' : 'bottom']: (MARGINS[ps.margins] / 2.6) * previewScale, padding: `0 ${MARGINS[ps.margins] * previewScale}px`, fontSize: Math.max(7, 12 * previewScale) }}>
                {(['l', 'c', 'r'] as const).map(side => <span key={side} className="min-w-0 flex-1 truncate" style={{ textAlign: side === 'l' ? 'left' : side === 'c' ? 'center' : 'right' }}>{ps[part]?.[side] ? headerFooterText(ps[part]![side]!, { sheet: sheet.name, file: wb.name, page: 1 }) : ''}</span>)}
              </div>
            ))}
          </div>
        </div>
      </div>
    </Modal>
  );
}
