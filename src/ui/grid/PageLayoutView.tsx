// Page Layout view (View > Page Layout), as in Excel: the sheet laid out on its printed pages, with
// the paper, the margins, the header and the footer, so what prints is what is seen while working.
// Click a cell to select it, double-click it to edit it in Normal view, click the header or footer
// to change them. Only the pages near the screen are drawn, so a long sheet stays quick.

import React, { useEffect, useMemo, useRef, useState } from 'react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import type { CellStyle, PageSetup, Sheet, Table } from '../../engine/types';
import { isError } from '../../engine/types';
import { getStyle, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../../engine/workbook';
import { PAPER, MARGINS, paginate, defaultPageSetup } from '../../engine/pagination';
import { formatValue } from '../../engine/format';
import { cellKey, colToLetters } from '../../engine/address';
import { headerFooterText } from '../../engine/objects';
import { borderCss, fillCss, textAlignCss, textDecoCss } from './cellCss';
import { filterHiddenRows } from './geometry';
import { openObjectDialog } from './SheetObjects';
import { TABLE_THEMES } from './Grid';

const GAP = 28;

export function PageLayoutView() {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId)!);
  const tables = useStore(s => s.wb.tables);
  const wbName = useStore(s => s.wb.name);
  const engine = useStore(s => s.engine);
  useStore(s => s.gen);
  const sel = useStore(s => s.selections[s.activeSheetId]);
  const zoom = useUi(s => s.zoom);
  const ps = { ...defaultPageSetup(), ...sheet.pageSetup };
  const get = (r: number, c: number) => engine.getValue(sheet.id, r, c);
  const hidden = useMemo(() => filterHiddenRows(sheet, get), [sheet, engine]); // eslint-disable-line react-hooks/exhaustive-deps
  const layout = useMemo(() => paginate(sheet, hidden), [sheet, hidden]);
  const paper = PAPER[ps.paper];
  const pw = ps.orientation === 'landscape' ? paper.h : paper.w, ph = ps.orientation === 'landscape' ? paper.w : paper.h;
  const m = MARGINS[ps.margins];

  const box = useRef<HTMLDivElement>(null);
  const [view, setView] = useState({ top: 0, h: 800, w: 1000 });
  useEffect(() => {
    const el = box.current;
    if (!el) return;
    const ro = new ResizeObserver(() => setView(v => ({ ...v, h: el.clientHeight, w: el.clientWidth })));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  // the page at its real size times the zoom, made smaller only when the window is narrower than the paper
  const scale = Math.max(0.3, Math.min(zoom, (view.w - 48) / pw));
  const pageH = ph * scale + GAP;
  const pages = layout.pages;
  const firstShown = Math.max(0, Math.floor(view.top / pageH) - 1);
  const lastShown = Math.min(pages.length - 1, Math.ceil((view.top + view.h) / pageH) + 1);

  const set = (patch: Partial<PageSetup>) => useStore.getState().updateSheet(sheet.id, s => ({ ...s, pageSetup: { ...s.pageSetup, ...patch } }), 'Page setup');
  const normalAt = (r: number, c: number) => {
    const st = useStore.getState();
    st.select(sheet.id, { r, c }, { r, c });
    useUi.getState().setPageLayoutView(false);
  };

  return (
    <div className="flex min-h-0 flex-1 flex-col bg-slate-200">
      <div className="flex shrink-0 flex-wrap items-center gap-3 border-b border-slate-300 bg-white px-3 py-1.5 text-xs text-slate-600">
        <b className="text-slate-800">Page Layout</b>
        <span>{pages.length.toLocaleString()} page{pages.length === 1 ? '' : 's'}</span>
        <label className="flex items-center gap-1">Paper
          <select className="rounded border border-slate-300 px-1 py-0.5" value={ps.paper} onChange={e => set({ paper: e.target.value as PageSetup['paper'] })}>
            {Object.entries(PAPER).map(([k, p]) => <option key={k} value={k}>{p.label}</option>)}
          </select>
        </label>
        <label className="flex items-center gap-1">Orientation
          <select className="rounded border border-slate-300 px-1 py-0.5" value={ps.orientation} onChange={e => set({ orientation: e.target.value as PageSetup['orientation'] })}>
            <option value="portrait">Portrait</option><option value="landscape">Landscape</option>
          </select>
        </label>
        <label className="flex items-center gap-1">Margins
          <select className="rounded border border-slate-300 px-1 py-0.5" value={ps.margins} onChange={e => set({ margins: e.target.value as PageSetup['margins'] })}>
            <option value="normal">Normal</option><option value="narrow">Narrow</option><option value="wide">Wide</option>
          </select>
        </label>
        <label className="flex items-center gap-1">Scaling
          <select className="rounded border border-slate-300 px-1 py-0.5" value={ps.fit} onChange={e => set({ fit: e.target.value as PageSetup['fit'] })}>
            <option value="none">Actual size</option><option value="width">Fit all columns on one page</option>
          </select>
        </label>
        <label className="flex items-center gap-1"><input type="checkbox" checked={ps.gridlines} onChange={e => set({ gridlines: e.target.checked })} />Gridlines</label>
        <label className="flex items-center gap-1"><input type="checkbox" checked={ps.headings} onChange={e => set({ headings: e.target.checked })} />Headings</label>
        <span className="ml-auto text-slate-400">Double-click a cell to edit it in Normal view</span>
        <button type="button" className="rounded border border-slate-300 px-2 py-0.5 hover:bg-slate-100" onClick={() => useUi.getState().setPageLayoutView(false)}>Normal view</button>
      </div>
      <div ref={box} className="relative min-h-0 flex-1 overflow-auto" onScroll={e => { const t = e.currentTarget.scrollTop; setView(v => (v.top === t ? v : { ...v, top: t })); }}>
        <div style={{ height: pages.length * pageH + GAP, position: 'relative', minWidth: pw * scale + 48 }}>
          {pages.slice(firstShown, lastShown + 1).map(pg => (
            <div key={pg.n} className="absolute left-1/2 overflow-hidden bg-white shadow-md" style={{ top: GAP + (pg.n - 1) * pageH, width: pw * scale, height: ph * scale, marginLeft: -(pw * scale) / 2 }} aria-label={`Page ${pg.n}`}>
              <div style={{ width: pw, height: ph, transform: `scale(${scale})`, transformOrigin: 'top left', position: 'relative' }}>
                <HeaderFooter where="header" ps={ps} page={pg.n} pages={pages.length} sheet={sheet} file={wbName} margin={m} />
                <div style={{ position: 'absolute', left: m, top: m, right: m, bottom: m, overflow: 'hidden', outline: '1px dashed #e2e8f0' }}>
                  <PageCells sheet={sheet} tables={tables} ps={ps} pg={pg} scale={layout.scale} hidden={hidden} get={get} area={layout.area} sel={sel} onPick={(r, c) => useStore.getState().select(sheet.id, { r, c }, { r, c })} onEdit={normalAt} />
                </div>
                <HeaderFooter where="footer" ps={ps} page={pg.n} pages={pages.length} sheet={sheet} file={wbName} margin={m} />
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

function HeaderFooter({ where, ps, page, pages, sheet, file, margin }: { where: 'header' | 'footer'; ps: ReturnType<typeof defaultPageSetup>; page: number; pages: number; sheet: Sheet; file: string; margin: number }) {
  const hf = where === 'header' ? ps.header : ps.footer;
  const ctx = { sheet: sheet.name, file, page, pages };
  const text = (s?: string) => (s ? headerFooterText(s, ctx) : '');
  const parts = [text(hf?.l), text(hf?.c) || (where === 'footer' && !hf?.l && !hf?.r ? `Page ${page} of ${pages}` : ''), text(hf?.r)];
  return (
    <button type="button" title={`Click to edit the ${where}`} onClick={() => openObjectDialog({ kind: 'headerFooter' })}
      className="group absolute left-0 right-0 grid grid-cols-3 items-center px-[inherit] text-[11px] text-slate-500 hover:bg-blue-50/60"
      style={{ [where === 'header' ? 'top' : 'bottom']: 0, height: margin * 0.75, paddingLeft: margin, paddingRight: margin }}>
      <span className="truncate text-left">{parts[0]}</span>
      <span className="truncate text-center">{parts[1] || <span className="opacity-0 group-hover:opacity-60">Add {where}</span>}</span>
      <span className="truncate text-right">{parts[2]}</span>
    </button>
  );
}

function PageCells({ sheet, tables, ps, pg, scale, hidden, get, area, sel, onPick, onEdit }: {
  sheet: Sheet; tables: Table[]; ps: ReturnType<typeof defaultPageSetup>; pg: { r1: number; r2: number; c1: number; c2: number }; scale: number; hidden: Set<number>;
  get: (r: number, c: number) => ReturnType<ReturnType<typeof useStore.getState>['engine']['getValue']>;
  area: { r1: number }; sel?: { anchor: { r: number; c: number }; focus: { r: number; c: number } };
  onPick: (r: number, c: number) => void; onEdit: (r: number, c: number) => void;
}) {
  const cols: number[] = [];
  for (let c = pg.c1; c <= pg.c2; c++) if (!sheet.hiddenCols[c]) cols.push(c);
  const rows: number[] = [];
  // print titles: the first rows repeat at the top of every page after the first
  for (let r = area.r1; r < area.r1 + ps.repeatRows && r < pg.r1; r++) if (!sheet.hiddenRows[r] && !hidden.has(r)) rows.push(r);
  for (let r = pg.r1; r <= pg.r2; r++) if (!sheet.hiddenRows[r] && !hidden.has(r)) rows.push(r);
  const covered = new Set<string>();
  const merged = new Map<string, { rs: number; cs: number }>();
  for (const mg of sheet.merges) {
    if (mg.r2 < pg.r1 || mg.r1 > pg.r2 || mg.c2 < pg.c1 || mg.c1 > pg.c2) continue;
    merged.set(cellKey(mg.r1, mg.c1), { rs: rows.filter(x => x >= mg.r1 && x <= mg.r2).length, cs: cols.filter(x => x >= mg.c1 && x <= mg.c2).length });
    for (let r = mg.r1; r <= mg.r2; r++) for (let c = mg.c1; c <= mg.c2; c++) if (r !== mg.r1 || c !== mg.c1) covered.add(cellKey(r, c));
  }
  const r1 = sel ? Math.min(sel.anchor.r, sel.focus.r) : -1, r2 = sel ? Math.max(sel.anchor.r, sel.focus.r) : -1;
  const c1 = sel ? Math.min(sel.anchor.c, sel.focus.c) : -1, c2 = sel ? Math.max(sel.anchor.c, sel.focus.c) : -1;
  const grid = ps.gridlines ? '1px solid #d4d4d8' : '1px solid #f1f5f9';
  const head: React.CSSProperties = { background: '#f1f5f9', color: '#64748b', fontSize: 10, textAlign: 'center', border: '1px solid #cbd5e1', fontWeight: 500 };
  return (
    <table style={{ borderCollapse: 'collapse', tableLayout: 'fixed', zoom: scale } as React.CSSProperties}>
      <colgroup>
        {ps.headings && <col style={{ width: 40 }} />}
        {cols.map(c => <col key={c} style={{ width: sheet.colWidths[c] ?? DEFAULT_COL_WIDTH }} />)}
      </colgroup>
      <tbody>
        {ps.headings && <tr style={{ height: DEFAULT_ROW_HEIGHT }}><th style={head} />{cols.map(c => <th key={c} style={head}>{colToLetters(c)}</th>)}</tr>}
        {rows.map(r => (
          <tr key={r} style={{ height: sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT }}>
            {ps.headings && <th style={head}>{r + 1}</th>}
            {cols.map(c => {
              const k = cellKey(r, c);
              if (covered.has(k)) return null;
              const mg = merged.get(k);
              const v = get(r, c);
              // a table's banded look, then the cell's own format, as on the sheet
              const t = tables.find(x => x.sheetId === sheet.id && !x.big && r >= x.headerRow && r <= x.endRow && c >= x.c1 && c <= x.c2 && x.banded !== false);
              const th = t ? TABLE_THEMES[t.color ?? 'blue'] ?? TABLE_THEMES.blue : undefined;
              const ts: CellStyle | undefined = !t || !th ? undefined : r === t.headerRow ? { bg: th.head, fc: '#ffffff', b: true } : (r - t.headerRow) % 2 === 1 ? { bg: th.band } : undefined;
              const st: CellStyle = { ...ts, ...getStyle(sheet, r, c) };
              const text = v === null || v === undefined ? '' : isError(v) ? v.code : formatValue(v, st.nf).text;
              const on = r >= r1 && r <= r2 && c >= c1 && c <= c2;
              return (
                <td key={c} rowSpan={mg?.rs} colSpan={mg?.cs} onMouseDown={() => onPick(r, c)} onDoubleClick={() => onEdit(r, c)}
                  style={{
                    padding: '0 4px', overflow: 'hidden', whiteSpace: st.wrap ? 'pre-wrap' : 'nowrap', fontSize: Math.round((st.fs ?? 11) * 1.2),
                    fontFamily: st.ff ? `"${st.ff}", Inter, sans-serif` : 'Inter, system-ui, sans-serif', fontWeight: st.b ? 700 : undefined, fontStyle: st.i ? 'italic' : undefined,
                    color: st.fc ?? '#111827', backgroundColor: st.bg, ...fillCss(st), ...textDecoCss(st),
                    textAlign: textAlignCss(st.ha) ?? (typeof v === 'number' ? 'right' : undefined),
                    verticalAlign: st.va === 'top' ? 'top' : st.va === 'middle' ? 'middle' : 'bottom',
                    borderTop: st.bd?.t ? borderCss(st.bd.t, st.bds?.t) : grid, borderBottom: st.bd?.b ? borderCss(st.bd.b, st.bds?.b) : grid,
                    borderLeft: st.bd?.l ? borderCss(st.bd.l, st.bds?.l) : grid, borderRight: st.bd?.r ? borderCss(st.bd.r, st.bds?.r) : grid,
                    boxShadow: on ? 'inset 0 0 0 2px #2563eb' : undefined, cursor: 'cell',
                  }}>{text}</td>
              );
            })}
          </tr>
        ))}
      </tbody>
    </table>
  );
}
