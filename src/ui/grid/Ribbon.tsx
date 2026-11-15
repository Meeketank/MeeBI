import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from 'react';
import { sidewaysWheel, useEdgeFade } from '../edgeFade';
import { fitColumnWidths, fitRowHeights, withColWidths, withRowHeights } from './autofit';
import { askConfirm, askText } from '../ask';
import {
  FileSpreadsheet,
  ClipboardPaste, Scissors, Copy, Paintbrush, Bold, Italic, Underline, Strikethrough, PaintBucket, Baseline, AlignLeft, AlignCenter, AlignRight,
  AlignVerticalJustifyStart, AlignVerticalJustifyCenter, AlignVerticalJustifyEnd, WrapText, Merge, Percent, Sigma, ArrowDownAZ, ArrowDownZA, Filter, FilterX,
  Search, Table2, LayoutGrid, BarChart3, FunctionSquare, Snowflake, Grid3x3, Eraser, Rows, Columns, Trash2, Crosshair, Target, Split, CopyPlus,
  Database, Link2, Calculator, ZoomIn, ZoomOut, Square, Replace, Upload, Settings2, TableProperties, Eye, ListFilter,
  StickyNote, Tag, Sparkles, Layers, ListChecks, Lock, Unlock, History, Code2, FileCode2, Radar, Circle, Play, Printer, RectangleHorizontal, RectangleVertical, Crop, Expand, Heading,
  ScanText, GitCompareArrows, Bug, Wrench, Globe, ArrowRightLeft, RefreshCw, DatabaseZap, HardDrive, ListTree, MessageSquare, Rocket, Stethoscope, Lightbulb, Wand2, Indent as IndentIncrease, Outdent as IndentDecrease,
  Image as ImageIcon, MessageSquarePlus, MessagesSquare, SplitSquareHorizontal, Shapes, LineChart, BarChart2 as WinLossIcon, SlidersHorizontal, CalendarRange, Type as TypeIcon, PanelTop, Combine, TrendingUp,
  Accessibility, LayoutTemplate, Plus,
} from 'lucide-react';
import { autopilot } from '../insights/Automation';
import { defaultPageSetup } from './SheetPrint';
import { hasManualBreak } from '../../engine/pagination';
import { filterViewsOf, activeFilterView as activeFilterViewOf } from '../../engine/filterViews';
import { FileCheck2, BookLock, LockKeyhole, SeparatorHorizontal, Bookmark } from 'lucide-react';
import { rangeToA1 } from '../../engine/address';
import type { PageSetup } from '../../engine/types';
import { runMacro } from '../../macros/runtime';
import { toggleSplit } from './SplitGrid';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { useDataNav } from '../data/ModelTools';
import { CalendarDays, CheckSquare, FileDiff, UserCheck, Camera, FileText, BookOpenText, Network } from 'lucide-react';
import { layoutSmartArt, parseSmartArtText, SMARTART_LAYOUTS, type SmartArtLayout } from '../../engine/smartart';
import { IconBtn, Menu, MenuTrigger, ColorButton, cx, type MenuItem } from '../common';
import { FORMAT_PRESETS, adjustDecimals, describeFormat } from '../../engine/format';
import { currencyFormat, parseCurrencyFormat, defaultCurrencyCode } from '../../engine/currency';
import { CurrencySelect } from './CurrencyPicker';
import { bigBridge } from '../../store/bigBridge';
import { getStyle, currentRegion, usedExtent, DEFAULT_ROW_HEIGHT, DEFAULT_COL_WIDTH } from '../../engine/workbook';
import { isFormula } from '../../engine/formula/parser';
import { isError } from '../../engine/types';
import { applyBorders } from './FormatCells';
import { LINE_STYLES, borderCss } from './cellCss';
import { copyToSystem, pasteFromSystem } from './clipboard';
import { SCALE_PRESETS, HIGHLIGHT_STYLES, ICON_SETS } from './condFormat';
import { FUNCTION_CATEGORIES, FUNCTION_HELP } from '../../engine/formula/help';
import { useEdit } from './edit';
import { TABLE_THEME_NAMES } from './Grid';
import type { CellStyle, CondOp, Range, IconSet, LineStyle } from '../../engine/types';
import { quickChartFromSelection } from '../report/quick';
import { insertChart } from './SheetCharts';
import { openCreatePivot } from '../pivot/SheetPivot';
import { trace as traceArrows } from './actions';
import { OutlineRibbon, AuditingExtras } from './ExcelTools';
import { FinanceRibbon } from '../finance/FinanceRibbon';
import { DepartmentsRibbon } from '../finance/DepartmentsRibbon';
import { useAddons } from '../../store/addons';
import { ADDONS, addonByTab } from '../../engine/finance/addonRegistry';
import { LabsRibbon } from '../labs/LabsRibbon';
import { CHART_TYPES, CHART_FAMILIES } from './chartConfig';
import { ChartThumb } from './ChartThumb';
import { importIntoWorkbook } from '../shell/fileActions';
import { insertShape, insertTextBox, insertWordArt, insertPicture, openObjectDialog, WORDART_STYLES, insertSmartArt } from './SheetObjects';
import { SHAPES, shapePath } from '../../engine/objects';
import type { ShapeKind, Sparkline } from '../../engine/types';
import { invalidCells } from '../../engine/validation';
import { finishRecording } from '../shell/recording';

type Tab = 'Auto' | 'Home' | 'Insert' | 'Page Layout' | 'Formulas' | 'Data' | 'Finance' | 'Departments' | 'HR' | 'Sales' | 'Marketing' | 'Operations' | 'Projects' | 'MeeLabs' | 'Review' | 'View' | 'Developer';

type StyleItem = { label: string; style: CellStyle; sample?: string };

/** Excel's Cell Styles gallery, grouped the same way. */
function cellStyleGallery(currency: string): { group: string; items: StyleItem[] }[] {
  const box = (c: string) => ({ t: c, b: c, l: c, r: c });
  const accents = [['Accent 1', '#4472c4'], ['Accent 2', '#ed7d31'], ['Accent 3', '#a5a5a5'], ['Accent 4', '#ffc000'], ['Accent 5', '#5b9bd5'], ['Accent 6', '#70ad47']] as const;
  const tint = (hex: string, k: number) => '#' + [1, 3, 5].map(i => Math.round(parseInt(hex.slice(i, i + 2), 16) + (255 - parseInt(hex.slice(i, i + 2), 16)) * k).toString(16).padStart(2, '0')).join('');
  return [
    { group: 'Good, bad and neutral', items: [
      { label: 'Normal', style: {} },
      { label: 'Good', style: { bg: '#c6efce', fc: '#006100' } },
      { label: 'Bad', style: { bg: '#ffc7ce', fc: '#9c0006' } },
      { label: 'Neutral', style: { bg: '#ffeb9c', fc: '#9c5700' } },
    ] },
    { group: 'Data and model', items: [
      { label: 'Calculation', style: { bg: '#f2f2f2', fc: '#fa7d00', b: true, bd: box('#7f7f7f') } },
      { label: 'Check cell', style: { bg: '#a5a5a5', fc: '#ffffff', b: true, bd: box('#3f3f3f'), bds: { t: 'double', b: 'double', l: 'double', r: 'double' } } },
      { label: 'Explanatory text', style: { fc: '#7f7f7f', i: true } },
      { label: 'Input', style: { bg: '#ffcc99', fc: '#3f3f76', bd: box('#7f7f7f') } },
      { label: 'Linked cell', style: { fc: '#fa7d00', bd: { b: '#ff8001' }, bds: { b: 'double' } } },
      { label: 'Note', style: { bg: '#ffffcc', bd: box('#b2b2b2') } },
      { label: 'Output', style: { bg: '#f2f2f2', fc: '#3f3f3f', b: true, bd: box('#3f3f3f') } },
      { label: 'Warning text', style: { fc: '#ff0000' } },
    ] },
    { group: 'Titles and headings', items: [
      { label: 'Title', style: { b: true, fs: 18, fc: '#1f3864' } },
      { label: 'Heading 1', style: { b: true, fs: 15, fc: '#1f3864', bd: { b: '#4472c4' }, bds: { b: 'thick' } } },
      { label: 'Heading 2', style: { b: true, fs: 13, fc: '#1f3864', bd: { b: '#a9c4eb' }, bds: { b: 'thick' } } },
      { label: 'Heading 3', style: { b: true, fc: '#1f3864', bd: { b: '#8eaadb' }, bds: { b: 'medium' } } },
      { label: 'Heading 4', style: { b: true, fc: '#1f3864' } },
      { label: 'Total', style: { b: true, bd: { t: '#4472c4', b: '#4472c4' }, bds: { t: 'thin', b: 'double' } } },
    ] },
    { group: 'Themed cell styles', items: accents.flatMap(([name, c]) => [
      { label: `20% ${name}`, style: { bg: tint(c, 0.8) } },
      { label: `60% ${name}`, style: { bg: tint(c, 0.4), fc: '#ffffff' } },
      { label: name, style: { bg: c, fc: '#ffffff' } },
    ]) },
    { group: 'Number format', items: [
      { label: 'Comma', style: { nf: '#,##0.00' }, sample: '1,234.00' },
      { label: 'Comma [0]', style: { nf: '#,##0' }, sample: '1,234' },
      { label: 'Currency', style: { nf: currencyFormat({ code: currency }) }, sample: currency },
      { label: 'Currency [0]', style: { nf: currencyFormat({ code: currency, decimals: 0 }) }, sample: `${currency} 0` },
      { label: 'Percent', style: { nf: '0%' }, sample: '12%' },
    ] },
  ];
}

function ShapeIcon({ kind }: { kind: ShapeKind }) {
  return <svg width="20" height="14" viewBox="-1 -1 22 16" aria-hidden="true">{kind === 'line' ? <path d="M0,7 L20,7" stroke="#2f5597" strokeWidth="1.6" /> : <path d={shapePath(kind, 20, 14)} fill="#dbe5f5" stroke="#2f5597" strokeWidth="1.2" />}</svg>;
}

/** A thumbnail of a SmartArt layout, drawn by the same layout code as the real thing. */
function SmartArtIcon({ layout }: { layout: SmartArtLayout }) {
  const sample = layout === 'hierarchy' ? 'a\n\tb\n\tc' : 'a\nb\nc';
  const { nodes, links } = layoutSmartArt(layout, parseSmartArtText(sample), 90, 60);
  return (
    <svg width="22" height="15" viewBox="0 0 90 60" aria-hidden="true">
      {links.map((l, i) => <path key={i} d={l.d} fill={l.arrow ? '#2f5597' : 'none'} stroke={l.arrow ? 'none' : '#2f5597'} strokeWidth={3} />)}
      {nodes.map((n, i) => <path key={i} d={shapePath(n.shape, n.w, n.h)} transform={`translate(${n.x},${n.y})`} fill="#dbe5f5" stroke="#2f5597" strokeWidth={3} />)}
    </svg>
  );
}

const FONTS = ['Inter', 'Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Verdana'];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48];

function Group({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="flex shrink-0 flex-col items-center border-r border-slate-200 px-2 last:border-r-0" role="group" aria-label={label}>
      <div className="flex h-[30px] items-center gap-0.5">{children}</div>
      <div className="mt-1.5 text-[9.5px] font-medium uppercase leading-3 tracking-[.08em] text-slate-400">{label}</div>
    </div>
  );
}

export function Ribbon() {
  const [tab, setTab] = useState<Tab>('Home');
  // Ctrl+F1 folds the ribbon to its tab names; Alt + a key tip opens a tab (see appKeys)
  const [folded, setFolded] = useState(false);
  // after clicking a ribbon button the focus is on that button (or nowhere): Ctrl+Z / Ctrl+Y still undo
  // and redo, as in Excel. The grid, inputs and dialogs handle their own keys.
  useEffect(() => {
    const k = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.altKey || e.defaultPrevented) return;
      const key = e.key.toLowerCase();
      if (key !== 'z' && key !== 'y') return;
      const t = (e.target as HTMLElement | null) ?? document.body;
      if (t !== document.body && !t.closest('.mb-ribbon, button, [role="tab"], [role="toolbar"]')) return;
      if (t.closest('input, textarea, select, [contenteditable="true"], [role="dialog"]')) return;
      e.preventDefault();
      if (key === 'y' || e.shiftKey) useStore.getState().redo(); else useStore.getState().undo();
    };
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  }, []);
  useEffect(() => {
    const h = (e: Event) => {
      const d = (e as CustomEvent<{ tab?: Tab; toggle?: boolean; focus?: boolean }>).detail ?? {};
      if (d.toggle) setFolded(f => !f);
      if (d.tab) { setTab(d.tab); setFolded(false); }
      if (d.focus) requestAnimationFrame(() => document.querySelector<HTMLElement>('[role="tablist"][aria-label="Ribbon"] [aria-selected="true"]')?.focus());
    };
    window.addEventListener('meebi:ribbon', h);
    return () => window.removeEventListener('meebi:ribbon', h);
  }, []);
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId) ?? s.wb.sheets[0]);
  const sheetIsBig = useStore(s => s.wb.tables.some(t => t.big && t.sheetId === s.activeSheetId));
  const sel = useStore(s => s.selections[s.activeSheetId]);
  useStore(s => s.gen);
  const ui = useUi();
  const s = useStore.getState;
  const anchor = sel?.anchor ?? { r: 0, c: 0 };
  const st: CellStyle = getStyle(sheet, anchor.r, anchor.c) ?? {};
  const range = (): Range => s().selectedRange();
  const set = (patch: Partial<CellStyle>) => s().styleSelection(patch);
  const [lastFont, setLastFont] = useState('#dc2626');
  const [lastFill, setLastFill] = useState('#fff2cc');
  const [penColor, setPenColor] = useState('#000000');
  const [penStyle, setPenStyle] = useState<LineStyle>('thin');

  const addRule = (op: CondOp, style = HIGHLIGHT_STYLES[0].style, value = '', value2?: string) => {
    s().addCondFormat({ kind: 'rule', range: range(), op, value, value2, style });
  };
  const askRule = (op: CondOp, _label: string) => ui.open('condFormat', { op });

  const insertFn = (name: string) => {
    const ed = useEdit.getState();
    if (ed.active) { const t = ed.text.slice(0, ed.caret) + name + '(' + ed.text.slice(ed.caret); ed.setText(t, ed.caret + name.length + 1); return; }
    ed.start(sheet.id, anchor.r, anchor.c, `=${name}(`, 'edit');
  };

  const formatAsTable = (color: string) => {
    const rg = range();
    const t = s().wb.tables.find(t => t.sheetId === sheet.id && rg.r1 >= t.headerRow && rg.r1 <= t.endRow && rg.c1 >= t.c1 && rg.c1 <= t.c2);
    if (t) { s().commit('Table style', wb => ({ ...wb, tables: wb.tables.map(x => (x.id === t.id ? { ...x, color, banded: true } : x)) })); return; }
    const region = rg.r1 === rg.r2 && rg.c1 === rg.c2 ? currentRegion(sheet, rg.r1, rg.c1) : rg;
    const created = s().createTable(sheet.id, region);
    if (created) s().commit('Table style', wb => ({ ...wb, tables: wb.tables.map(x => (x.id === created.id ? { ...x, color } : x)) }));
  };

  const cellStyles = cellStyleGallery(defaultCurrencyCode(s().wb.settings));

  const borderEdges = (e: Parameters<typeof applyBorders>[2]) => s().updateSheet(sheet.id, sh => applyBorders(sh, range(), e), 'Borders');
  const pen = { color: penColor, style: penStyle };
  const borderItems: MenuItem[] = [
    { header: 'Borders' },
    { label: 'Bottom border', onClick: () => borderEdges({ b: pen }) },
    { label: 'Top border', onClick: () => borderEdges({ t: pen }) },
    { label: 'Left border', onClick: () => borderEdges({ l: pen }) },
    { label: 'Right border', onClick: () => borderEdges({ r: pen }) },
    { divider: true },
    { label: 'No border', onClick: () => s().styleSelection(() => ({ bd: undefined, bds: undefined, dg: undefined })) },
    { label: 'All borders', onClick: () => borderEdges({ t: pen, b: pen, l: pen, r: pen, h: pen, v: pen }) },
    { label: 'Outside borders', onClick: () => borderEdges({ t: pen, b: pen, l: pen, r: pen }) },
    { label: 'Thick outside borders', onClick: () => borderEdges({ t: { ...pen, style: 'thick' }, b: { ...pen, style: 'thick' }, l: { ...pen, style: 'thick' }, r: { ...pen, style: 'thick' } }) },
    { divider: true },
    { label: 'Bottom double border', onClick: () => borderEdges({ b: { ...pen, style: 'double' } }) },
    { label: 'Thick bottom border', onClick: () => borderEdges({ b: { ...pen, style: 'thick' } }) },
    { label: 'Top and bottom border', onClick: () => borderEdges({ t: pen, b: pen }) },
    { label: 'Top and thick bottom border', onClick: () => borderEdges({ t: pen, b: { ...pen, style: 'thick' } }) },
    { label: 'Top and double bottom border', onClick: () => borderEdges({ t: pen, b: { ...pen, style: 'double' } }) },
    { header: 'Draw borders' },
    { label: 'Line colour', icon: <span className="block h-3 w-4 rounded-sm border border-slate-300" style={{ background: penColor }} />, submenu: ['#000000', '#595959', '#a6a6a6', '#1f3864', '#2f5597', '#c00000', '#ff0000', '#ffc000', '#00b050', '#7030a0'].map(c => ({ label: c, checked: penColor === c, icon: <span className="block h-3 w-4 rounded-sm" style={{ background: c }} />, onClick: () => setPenColor(c) })) },
    { label: 'Line style', submenu: LINE_STYLES.map(l => ({ label: l.label, checked: penStyle === l.style, icon: <span className="block w-8" style={{ borderTop: borderCss('#0f172a', l.style) }} />, onClick: () => setPenStyle(l.style) })) },
    { label: 'Diagonal down', onClick: () => borderEdges({ down: pen }) },
    { label: 'Diagonal up', onClick: () => borderEdges({ up: pen }) },
    { divider: true },
    { label: 'More borders…', onClick: () => ui.open('formatCells', { tab: 'Border' }) },
  ];
  /** How many leading rows (or columns) of the selection already hold values, so Series continues from them. */
  const filledRows = (r: Range) => { let n = 0; while (r.r1 + n <= r.r2 && sheet.rows[r.r1 + n]?.slice(r.c1, r.c2 + 1).some(v => v !== null && v !== undefined && v !== '')) n++; return n; };
  const filledCols = (r: Range) => { let n = 0; while (r.c1 + n <= r.c2 && Array.from({ length: r.r2 - r.r1 + 1 }, (_, i) => sheet.rows[r.r1 + i]?.[r.c1 + n]).some(v => v !== null && v !== undefined && v !== '')) n++; return n; };

  /** Go To Special: mark every matching cell in the selection (or the used sheet when one cell is selected). */
  const goToSpecial = (k: 'formulas' | 'constants' | 'blanks' | 'notes' | 'condFormats' | 'validation' | 'errors') => {
    // a big table counts them over every row and marks them as they scroll into view
    const bb = bigBridge(sheet.id);
    if (bb?.goToSpecial) { bb.goToSpecial(k); return; }
    const sel0 = range();
    const ext = usedExtent(sheet);
    const rg = sel0.r1 === sel0.r2 && sel0.c1 === sel0.c2 ? { r1: 0, c1: 0, r2: Math.max(0, ext.rows - 1), c2: Math.max(0, ext.cols - 1) } : sel0;
    const inAny = (r: number, c: number, list: { range: Range }[] | undefined) => !!list?.some(x => r >= x.range.r1 && r <= x.range.r2 && c >= x.range.c1 && c <= x.range.c2);
    const cells: { sid: string; r: number; c: number }[] = [];
    for (let r = rg.r1; r <= Math.min(rg.r2, rg.r1 + 20000) && cells.length < 20000; r++) {
      for (let c = rg.c1; c <= Math.min(rg.c2, rg.c1 + 500); c++) {
        const raw = sheet.rows[r]?.[c];
        const empty = raw === null || raw === undefined || raw === '';
        const hit = k === 'formulas' ? isFormula(raw)
          : k === 'constants' ? !empty && !isFormula(raw)
          : k === 'blanks' ? empty
          : k === 'notes' ? !!sheet.notes?.[`${r}:${c}`]
          : k === 'condFormats' ? inAny(r, c, sheet.condFormats)
          : k === 'validation' ? inAny(r, c, sheet.validations)
          : isError(s().engine.getValue(sheet.id, r, c));
        if (hit) cells.push({ sid: sheet.id, r, c });
      }
    }
    ui.setTrace(cells.length ? cells : null);
    s().toast(cells.length ? `Marked ${cells.length} cell${cells.length === 1 ? '' : 's'}. Press Esc to clear the marks.` : 'No cells match.', cells.length ? 'success' : 'info');
  };

  /** Change the sparklines in the selected cells. */
  const sparkEdit = (patch: Partial<Sparkline> | ((p: Sparkline) => Partial<Sparkline>)) => {
    const r = range();
    const inSel = (p: Sparkline) => p.at.r >= r.r1 && p.at.r <= r.r2 && p.at.c >= r.c1 && p.at.c <= r.c2;
    if (!(sheet.sparklines ?? []).some(inSel)) { s().toast('Select the cells that hold the sparklines first.', 'info'); return; }
    s().updateSheet(sheet.id, x => ({ ...x, sparklines: (x.sparklines ?? []).map(p => (inSel(p) ? { ...p, ...(typeof patch === 'function' ? patch(p) : patch) } : p)) }), 'Sparklines');
  };

  // a new tab starts its tools at the left (a phone kept the last tab's place and cut the first
  // group off), and the open tab is scrolled into sight so its name is never half hidden
  const tabsRef = useRef<HTMLDivElement>(null), toolsRef = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    if (toolsRef.current) toolsRef.current.scrollLeft = 0;
    const on = tabsRef.current?.querySelector<HTMLElement>('[aria-selected="true"]');
    const bar = tabsRef.current;
    if (on && bar) {
      const b = bar.getBoundingClientRect(), o = on.getBoundingClientRect();
      if (o.left < b.left + 28) bar.scrollLeft -= b.left + 28 - o.left;
      else if (o.right > b.right - 28) bar.scrollLeft += o.right - (b.right - 28);
    }
  }, [tab]);
  useEdgeFade(tabsRef);
  useEdgeFade(toolsRef, [tab, folded]);
  // each department installed from Plug-ins (HR Department, Marketing Department…) brings a tab of its own
  const installedAddons = useAddons(a => a.installed);
  const deptTabs = ADDONS.filter(a => a.tabLabel && installedAddons.includes(a.id)).map(a => a.tabLabel as Tab);
  const tabs: Tab[] = ['Auto', 'Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Finance', ...deptTabs, 'MeeLabs', 'Review', 'View', 'Developer'];
  useEffect(() => {
    // "Departments" (an older shortcut) opens the first department installed
    if (tab === 'Departments') setTab(deptTabs[0] ?? 'Finance');
    else if (addonByTab(tab) && !deptTabs.includes(tab)) setTab('Finance');
  }, [tab, deptTabs.join()]); // eslint-disable-line react-hooks/exhaustive-deps
  const ps = { ...defaultPageSetup(), ...sheet.pageSetup };
  const views = filterViewsOf(sheet);
  const activeView = activeFilterViewOf(sheet);
  const wbProtected = !!s().wb.protection?.structure;
  const setPage = (patch: Partial<PageSetup>, label = 'Page setup') => s().updateSheet(sheet.id, x => ({ ...x, pageSetup: { ...x.pageSetup, ...patch } }), label);
  const split = useUi(u => u.splits[sheet.id]);
  const gridBox = () => { const r = document.querySelector('[aria-label="Spreadsheet grid"]')?.parentElement?.getBoundingClientRect(); return { w: r?.width ?? 800, h: r?.height ?? 500 }; };

  return (
    <div className="mb-ribbon shrink-0 border-b border-slate-200 bg-slate-50">
      <div ref={tabsRef} onWheel={sidewaysWheel} className="mb-fade no-scrollbar flex items-center gap-1 overflow-x-auto px-2 pt-1" role="tablist" aria-label="Ribbon"
        onKeyDown={e => {
          // after Alt or F10: arrows move between tabs, Down goes into the tools, Esc goes back to the sheet
          const i = tabs.indexOf(tab);
          if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') { e.preventDefault(); const t = tabs[(i + (e.key === 'ArrowRight' ? 1 : -1) + tabs.length) % tabs.length]; setTab(t); requestAnimationFrame(() => document.querySelector<HTMLElement>('[role="tablist"][aria-label="Ribbon"] [aria-selected="true"]')?.focus()); }
          else if (e.key === 'ArrowDown') { e.preventDefault(); setFolded(false); requestAnimationFrame(() => document.querySelector<HTMLElement>('[role="toolbar"][aria-label$=" tools"] button')?.focus()); }
          else if (e.key === 'Escape') { e.preventDefault(); window.dispatchEvent(new CustomEvent('meebi:focus-grid')); }
        }}>
        {tabs.map(t => (
          <button type="button" key={t} onClick={() => { setTab(t); setFolded(false); }} onDoubleClick={() => setFolded(f => !f)} role="tab" aria-selected={tab === t}
            className={cx('shrink-0 whitespace-nowrap rounded-t-md px-3 py-1 text-[13px]', tab === t ? 'mb-tab-on bg-white font-semibold text-blue-700 shadow-[0_-1px_0_#e2e8f0,1px_0_0_#e2e8f0,-1px_0_0_#e2e8f0]' : 'text-slate-600 hover:bg-slate-200/60 hover:text-slate-900')}>
            {t === 'Auto' ? <span className="flex items-center gap-1"><Sparkles className="h-3.5 w-3.5 text-violet-600" />Auto</span> : t}
          </button>
        ))}
      </div>
      <div ref={toolsRef} onWheel={sidewaysWheel} className={cx('mb-fade no-scrollbar min-h-[48px] items-stretch overflow-x-auto bg-white px-1 py-1', folded ? 'hidden' : 'flex')} role="toolbar" aria-label={`${tab} tools`}
        onClick={e => {
          // a tool clicked with the mouse hands the keys back to the sheet, as in Excel, so Ctrl+C, the arrows
          // and typing go on working; a tool that opens a menu, a dialog or a pane keeps them
          if (e.detail === 0) return;
          const btn = (e.target as HTMLElement).closest('button');
          if (!btn || btn.hasAttribute('aria-haspopup') || btn.getAttribute('aria-expanded') === 'true') return;
          requestAnimationFrame(() => {
            if (document.activeElement !== btn || useUi.getState().dialog) return;
            if (document.querySelector('[data-layer], [role="dialog"], [role="menu"], [role="listbox"]')) return;
            window.dispatchEvent(new Event('meebi:focus-grid'));
          });
        }}>
        {tab === 'Auto' && (
          <>
            <Group label="One click">
              <AutoTile icon={<Rocket className="h-4 w-4" />} tone="violet" label="Clean & build dashboards" title="Autopilot: clean the data, build dashboards and show what stands out" onClick={() => { void autopilot(); }} />
            </Group>
            <Group label="This sheet">
              <AutoTile icon={<FileSpreadsheet className="h-4 w-4" />} tone="violet" label="Auto sheet" title="This sheet, done for you: reads every heading, line and figure (plan, actual, months, totals), asks where unsure, then formats it and builds a report beside it, pivot tables and a dashboard" onClick={() => ui.open('autoSheet')} />
              <AutoTile icon={<Sparkles className="h-4 w-4" />} tone="violet" label="Auto-format" title="Finds every table on the sheet and gives each one a title, bold centred headings, alignment by column, number formats, readable colours and fitted widths" onClick={() => { const ch = s().autoFormat(); s().toast(ch.length ? `Auto-format: ${ch.join(', ')}.` : 'This sheet is already tidy.', ch.length ? 'success' : 'info'); }} />
              <AutoTile icon={<Stethoscope className="h-4 w-4" />} tone="emerald" label="Clean data" title="Data Doctor: find and fix spaces, text numbers, text dates, spelling variants, duplicates and empty rows" onClick={() => ui.open('doctor')} />
            </Group>
            <Group label="Understand">
              <AutoTile icon={<Lightbulb className="h-4 w-4" />} tone="amber" label="Insights" title="What the data says: overdue items, where averages are worst, shares, unusual records, trends" onClick={() => ui.open('insights')} />
              <AutoTile icon={<Radar className="h-4 w-4" />} tone="amber" label="Anomaly scan" title="One click: outliers, spikes and dips, trend shifts, correlations and seasonal patterns in every table" onClick={() => ui.open('anomalies')} />
              <AutoTile icon={<Wand2 className="h-4 w-4" />} tone="blue" label="Dashboards" title="Ready-made dashboards built from what the data means" onClick={() => ui.open('recommend')} />
              <AutoTile icon={<LayoutGrid className="h-4 w-4" />} tone="blue" label="Pivot tables" title="Build the pivot tables this data calls for" onClick={() => { const n = s().autoPivots(); s().toast(n ? `Built ${n} pivot table${n > 1 ? 's' : ''}. Pick one on the left.` : 'The suggested pivot tables are already here.', n ? 'success' : 'info'); }} />
              <AutoTile icon={<BarChart3 className="h-4 w-4" />} tone="blue" label="Chart" title="Chart the selected cells (or the table around the cursor)" onClick={() => quickChartFromSelection()} />
            </Group>
            <Group label="Excel tools">
              <AutoTile icon={<ScanText className="h-4 w-4" />} tone="emerald" label="Image to Excel" title="Photo, screenshot or camera picture of a table to an editable sheet (offline text reading)" onClick={() => ui.open('excelTools', { tool: 'image' })} />
              <AutoTile icon={<GitCompareArrows className="h-4 w-4" />} tone="emerald" label="Reconcile" title="Compare columns, rows or sheets across files: missing, duplicate and mismatched items, with or without order" onClick={() => ui.open('excelTools', { tool: 'reconcile' })} />
              <AutoTile icon={<Bug className="h-4 w-4" />} tone="emerald" label="Debug formulas" title="Find formula errors on this sheet and apply corrections" onClick={() => ui.open('excelTools', { tool: 'debug' })} />
              <AutoTile icon={<Sigma className="h-4 w-4" />} tone="emerald" label="English to formula" title="Say what you want in words and get the formula" onClick={() => ui.open('excelTools', { tool: 'english' })} />
              <AutoTile icon={<Wrench className="h-4 w-4" />} tone="emerald" label="All Excel tools" title="Data fixer, analyzer, version comparison, format translator and more" onClick={() => ui.open('excelTools', { tool: 'fixer' })} />
              <AutoTile icon={<Sparkles className="h-4 w-4" />} tone="violet" label="MeeLabs add-ins" title="Free add-ins: QM models (queues, transport, CPM, inventory…), statistics tests, QR codes, mail merge and custom report visuals" onClick={() => ui.open('meeLabs')} />
            </Group>
            <Group label="Language Commands">
              <AutoTile icon={<MessageSquare className="h-4 w-4" />} tone="slate" label="Ask a question" title="e.g. which employees are likely to leave and why, where are we losing money, average aging by practice" onClick={() => ui.open('ask')} />
              <AutoTile icon={<Code2 className="h-4 w-4" />} tone="slate" label="Macros" title="e.g. open Sheet1, filter Location is Pune and copy the rows to a new sheet called Pune" onClick={() => ui.open('macros', { english: '' })} />
              <AutoTile icon={<FunctionSquare className="h-4 w-4" />} tone="slate" label="Formula" title="Starts a formula in the selected cell: type what you want in words (e.g. biggest value, weighted average) and pick the suggestion" onClick={() => useEdit.getState().start(sheet.id, anchor.r, anchor.c, '=', 'edit')} />
            </Group>
          </>
        )}
        {tab === 'Home' && (
          <>
            <Group label="Clipboard">
              <Menu trigger={o => <MenuTrigger open={o} icon={<ClipboardPaste className="h-4 w-4" />} label="Paste" />} items={[
                { label: 'Paste', shortcut: 'Ctrl+V', onClick: () => pasteFromSystem('all') },
                { label: 'Paste values', onClick: () => pasteFromSystem('values') },
                { label: 'Paste formatting', onClick: () => pasteFromSystem('formats') },
                { label: 'Paste transposed', onClick: () => pasteFromSystem('transpose') },
                { label: 'Paste formulas', onClick: () => pasteFromSystem('formulas') },
                { divider: true },
                { label: 'Paste special…', shortcut: 'Ctrl+Alt+V', onClick: () => ui.open('pasteSpecial') },
              ]} />
              <IconBtn label="Cut (Ctrl+X)" onClick={() => copyToSystem(true)}><Scissors className="h-4 w-4" /></IconBtn>
              <IconBtn label="Copy (Ctrl+C)" onClick={() => copyToSystem(false)}><Copy className="h-4 w-4" /></IconBtn>
              <IconBtn label="Format painter: click, then select cells to copy formatting to" active={!!ui.formatPainter} onClick={() => ui.setFormatPainter(ui.formatPainter ? null : { ...(getStyle(sheet, anchor.r, anchor.c) ?? {}) })}><Paintbrush className="h-4 w-4" /></IconBtn>
            </Group>
            <Group label="Font">
              <select aria-label="Font" value={st.ff ?? 'Inter'} onChange={e => set({ ff: e.target.value === 'Inter' ? undefined : e.target.value })} className="h-7 w-28 rounded border border-slate-300 px-1 text-xs">
                {FONTS.map(f => <option key={f}>{f}</option>)}
              </select>
              <select aria-label="Font size" value={st.fs ?? 11} onChange={e => set({ fs: +e.target.value === 11 ? undefined : +e.target.value })} className="h-7 w-14 rounded border border-slate-300 px-1 text-xs">
                {SIZES.map(z => <option key={z}>{z}</option>)}
              </select>
              <IconBtn label="Increase font size" onClick={() => s().styleSelection(prev => { const cur = prev?.fs ?? 11; const next = SIZES.find(z => z > cur) ?? cur + 4; return { fs: next === 11 ? undefined : next }; })}><span className="text-[13px] font-semibold leading-none">A<sup className="text-[8px]">▲</sup></span></IconBtn>
              <IconBtn label="Decrease font size" onClick={() => s().styleSelection(prev => { const cur = prev?.fs ?? 11; const next = [...SIZES].reverse().find(z => z < cur) ?? Math.max(1, cur - 1); return { fs: next === 11 ? undefined : next }; })}><span className="text-[11px] font-semibold leading-none">A<sup className="text-[7px]">▼</sup></span></IconBtn>
              <IconBtn label="Bold (Ctrl+B)" active={st.b} onClick={() => set({ b: !st.b || undefined })}><Bold className="h-4 w-4" /></IconBtn>
              <IconBtn label="Italic (Ctrl+I)" active={st.i} onClick={() => set({ i: !st.i || undefined })}><Italic className="h-4 w-4" /></IconBtn>
              <IconBtn label="Underline (Ctrl+U)" active={st.u || st.u2} onClick={() => set({ u: !(st.u || st.u2) || undefined, u2: undefined })}><Underline className="h-4 w-4" /></IconBtn>
              <Menu trigger={o => <MenuTrigger open={o} label="Underline styles" compact className="!px-0.5" />} items={[
                { label: 'Underline', checked: !!st.u, onClick: () => set({ u: true, u2: undefined }) },
                { label: 'Double underline', checked: !!st.u2, onClick: () => set({ u2: true, u: undefined }) },
                { label: 'No underline', onClick: () => set({ u: undefined, u2: undefined }) },
                { divider: true },
                { label: 'Superscript', checked: !!st.sup, onClick: () => set({ sup: !st.sup || undefined, sub: undefined }) },
                { label: 'Subscript', checked: !!st.sub, onClick: () => set({ sub: !st.sub || undefined, sup: undefined }) },
                { label: 'Font settings…', shortcut: 'Ctrl+Shift+F', onClick: () => ui.open('formatCells', { tab: 'Font' }) },
              ]} />
              <IconBtn label="Strikethrough" active={st.s} onClick={() => set({ s: !st.s || undefined })}><Strikethrough className="h-4 w-4" /></IconBtn>
              <Menu trigger={o => <MenuTrigger open={o} icon={<Square className="h-4 w-4" />} label="Borders" compact />} items={borderItems} />
              <ColorButton label="Fill colour" icon={<PaintBucket className="h-4 w-4" />} color={lastFill} noneLabel="No fill" onPick={c => { if (c) setLastFill(c); set({ bg: c }); }} />
              <ColorButton label="Font colour" icon={<Baseline className="h-4 w-4" />} color={lastFont} noneLabel="Automatic" onPick={c => { if (c) setLastFont(c); set({ fc: c }); }} />
            </Group>
            <Group label="Alignment">
              <IconBtn label="Top align" active={st.va === 'top'} onClick={() => set({ va: 'top' })}><AlignVerticalJustifyStart className="h-4 w-4" /></IconBtn>
              <IconBtn label="Middle align" active={st.va === 'middle'} onClick={() => set({ va: 'middle' })}><AlignVerticalJustifyCenter className="h-4 w-4" /></IconBtn>
              <IconBtn label="Bottom align" active={!st.va || st.va === 'bottom'} onClick={() => set({ va: undefined })}><AlignVerticalJustifyEnd className="h-4 w-4" /></IconBtn>
              <IconBtn label="Align left" active={st.ha === 'left'} onClick={() => set({ ha: st.ha === 'left' ? undefined : 'left' })}><AlignLeft className="h-4 w-4" /></IconBtn>
              <IconBtn label="Center" active={st.ha === 'center'} onClick={() => set({ ha: st.ha === 'center' ? undefined : 'center' })}><AlignCenter className="h-4 w-4" /></IconBtn>
              <IconBtn label="Align right" active={st.ha === 'right'} onClick={() => set({ ha: st.ha === 'right' ? undefined : 'right' })}><AlignRight className="h-4 w-4" /></IconBtn>
              <Menu trigger={o => <MenuTrigger open={o} label="Orientation" compact icon={<span className="inline-block -rotate-45 text-[11px] font-semibold leading-none">ab</span>} />} items={[
                { label: 'Angle counterclockwise', checked: st.rot === 45, onClick: () => set({ rot: st.rot === 45 ? undefined : 45, vert: undefined }) },
                { label: 'Angle clockwise', checked: st.rot === -45, onClick: () => set({ rot: st.rot === -45 ? undefined : -45, vert: undefined }) },
                { label: 'Vertical text', checked: !!st.vert, onClick: () => set({ vert: !st.vert || undefined, rot: undefined }) },
                { label: 'Rotate text up', checked: st.rot === 90, onClick: () => set({ rot: st.rot === 90 ? undefined : 90, vert: undefined }) },
                { label: 'Rotate text down', checked: st.rot === -90, onClick: () => set({ rot: st.rot === -90 ? undefined : -90, vert: undefined }) },
                { divider: true },
                { label: 'Format cell alignment…', onClick: () => ui.open('formatCells', { tab: 'Alignment' }) },
              ]} />
              <IconBtn label="Decrease indent" onClick={() => s().styleSelection(prev => ({ indent: Math.max(0, (prev?.indent ?? 0) - 1) || undefined }))}><IndentDecrease className="h-4 w-4" /></IconBtn>
              <IconBtn label="Increase indent" onClick={() => s().styleSelection(prev => ({ indent: Math.min(15, (prev?.indent ?? 0) + 1), ha: prev?.ha === 'right' || prev?.ha === 'distributed' ? prev.ha : 'left' }))}><IndentIncrease className="h-4 w-4" /></IconBtn>
              <IconBtn label="Wrap text" active={st.wrap} onClick={() => set({ wrap: !st.wrap || undefined })}><WrapText className="h-4 w-4" /></IconBtn>
              <Menu trigger={o => <MenuTrigger open={o} icon={<Merge className="h-4 w-4" />} label="Merge" compact />} items={[
                { label: 'Merge & Center', onClick: () => s().merge(range(), 'center') },
                { label: 'Merge Across', onClick: () => s().merge(range(), 'across') },
                { label: 'Merge Cells', onClick: () => s().merge(range(), 'merge') },
                { label: 'Unmerge Cells', onClick: () => s().unmerge(range()) },
              ]} />
            </Group>
            <Group label="Number">
              <NumberFormatPicker nf={st.nf} onPick={nf => set({ nf })} />
              <IconBtn label={`Currency format (${defaultCurrencyCode(s().wb.settings)})`} onClick={() => set({ nf: currencyFormat({ code: defaultCurrencyCode(s().wb.settings) }) })}><span className="text-sm font-semibold">{s().wb.settings.currency}</span></IconBtn>
              <IconBtn label="Percent style" onClick={() => set({ nf: '0%' })}><Percent className="h-4 w-4" /></IconBtn>
              <IconBtn label="Comma style" onClick={() => set({ nf: '#,##0.00' })}><span className="text-sm font-bold">,</span></IconBtn>
              <IconBtn label="Increase decimals" onClick={() => s().styleSelection(prev => ({ nf: adjustDecimals(prev?.nf, 1) }))}><span className="text-[10px] font-semibold">.0→.00</span></IconBtn>
              <IconBtn label="Decrease decimals" onClick={() => s().styleSelection(prev => ({ nf: adjustDecimals(prev?.nf, -1) }))}><span className="text-[10px] font-semibold">.00→.0</span></IconBtn>
            </Group>
            <Group label="Styles">
              <Menu trigger={o => <MenuTrigger open={o} label="Conditional" icon={<ListFilter className="h-4 w-4" />} />} items={[
                { header: 'Highlight cells' },
                { label: 'Greater than…', onClick: () => askRule('gt', 'greater than') },
                { label: 'Less than…', onClick: () => askRule('lt', 'less than') },
                { label: 'Between…', onClick: () => askRule('between', 'between') },
                { label: 'Equal to…', onClick: () => askRule('eq', 'equal to') },
                { label: 'Text that contains…', onClick: () => askRule('contains', 'containing') },
                { label: 'Duplicate values', onClick: () => addRule('duplicate') },
                { label: 'Text that begins with…', onClick: () => askRule('begins', 'begins with') },
                { label: 'Unique values', onClick: () => addRule('unique', HIGHLIGHT_STYLES[2].style) },
                { label: 'Blank cells', onClick: () => addRule('blank', HIGHLIGHT_STYLES[1].style) },
                { header: 'Top / bottom' },
                { label: 'Top 10 items', onClick: () => addRule('top10', HIGHLIGHT_STYLES[2].style, '10') },
                { label: 'Top 10%', onClick: () => addRule('top10pct', HIGHLIGHT_STYLES[2].style, '10') },
                { label: 'Bottom 10 items', onClick: () => addRule('bottom10', HIGHLIGHT_STYLES[0].style, '10') },
                { label: 'Bottom 10%', onClick: () => addRule('bottom10pct', HIGHLIGHT_STYLES[0].style, '10') },
                { label: 'Above average', onClick: () => addRule('aboveAvg', HIGHLIGHT_STYLES[2].style) },
                { label: 'Below average', onClick: () => addRule('belowAvg') },
                { divider: true },
                { label: 'Data bars', submenu: ['#638ec6', '#63be7b', '#ffb628', '#f8696b', '#8e44ad'].map(color => ({ label: color, icon: <span className="block h-3 w-4 rounded-sm" style={{ background: color }} />, onClick: () => s().addCondFormat({ kind: 'bar', range: range(), color }) })) },
                { label: 'Colour scales', submenu: SCALE_PRESETS.map(p => ({ label: p.label, icon: <span className="block h-3 w-8 rounded-sm" style={{ background: `linear-gradient(90deg, ${p.min}, ${p.mid ?? p.min}, ${p.max})` }} />, onClick: () => s().addCondFormat({ kind: 'scale', range: range(), min: p.min, mid: p.mid, max: p.max }) })) },
                { label: 'Icon sets', submenu: (Object.keys(ICON_SETS) as IconSet[]).map(k => ({ label: ICON_SETS[k].label, icon: <span className="flex w-14 gap-0.5 text-[11px] leading-none">{ICON_SETS[k].icons.map((ic, i) => <span key={i} style={{ color: ic.color }}>{ic.glyph.slice(-1)}</span>)}</span>, onClick: () => s().addCondFormat({ kind: 'icons', range: range(), set: k }) })) },
                { label: 'More rules…', onClick: () => ui.open('condFormat') },
                { label: 'Use a formula…', onClick: () => ui.open('condFormat', { kind: 'formula' }) },
                { label: 'Manage rules…', onClick: () => ui.open('manageRules') },
                { divider: true },
                { label: 'Clear rules from selection', onClick: () => s().removeCondFormats(range()) },
                { label: 'Clear rules from sheet', onClick: () => s().removeCondFormats(null) },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="As table" icon={<Table2 className="h-4 w-4" />} />} items={TABLE_THEME_NAMES.map(n => ({ label: n[0].toUpperCase() + n.slice(1), onClick: () => formatAsTable(n) }))} />
              <RibbonBig icon={<Sparkles className="h-4 w-4 text-violet-600" />} label="Auto-format" title="Auto-format: remove empty rows/columns on top, style every table on the sheet, number formats, fit widths" onClick={() => { const ch = s().autoFormat(); s().toast(ch.length ? `Auto-format: ${ch.join(', ')}.` : 'This sheet is already tidy.', ch.length ? 'success' : 'info'); }} />
              <Menu trigger={o => <MenuTrigger open={o} icon={<LayoutTemplate className="h-4 w-4 text-blue-600" />} label="Cell styles" />} items={cellStyles.flatMap(g => [{ header: g.group } as MenuItem, ...g.items.map(c => ({
                label: c.label,
                icon: <span className="block h-4 w-12 truncate rounded-sm border border-slate-200 px-0.5 text-[9px] leading-4" style={{ background: c.style.bg, color: c.style.fc, fontWeight: c.style.b ? 700 : undefined, fontStyle: c.style.i ? 'italic' : undefined, borderBottom: c.style.bd?.b ? `2px solid ${c.style.bd.b}` : undefined }}>{c.sample ?? 'Abc'}</span>,
                onClick: () => { if (!Object.keys(c.style).length) s().clearRange(sheet.id, range(), 'formats'); else set(c.style); },
              }))])} />
              <div className="hidden xl:flex items-center gap-1 pl-1 border-l border-slate-200">
                <button type="button" title="Apply 'Good' style (soft green)" onClick={() => set({ bg: '#c6efce', fc: '#006100' })} className="h-6 rounded px-1.5 text-[10px] font-semibold border border-green-200 bg-[#c6efce] text-[#006100] hover:brightness-95">Good</button>
                <button type="button" title="Apply 'Bad' style (soft red)" onClick={() => set({ bg: '#ffc7ce', fc: '#9c0006' })} className="h-6 rounded px-1.5 text-[10px] font-semibold border border-red-200 bg-[#ffc7ce] text-[#9c0006] hover:brightness-95">Bad</button>
                <button type="button" title="Apply 'Neutral' style (soft yellow)" onClick={() => set({ bg: '#ffeb9c', fc: '#9c5700' })} className="h-6 rounded px-1.5 text-[10px] font-semibold border border-amber-200 bg-[#ffeb9c] text-[#9c5700] hover:brightness-95">Neutral</button>
                <button type="button" title="Apply 'Heading 1' style" onClick={() => set({ b: true, fs: 14, fc: '#1f3864' })} className="h-6 rounded px-1.5 text-[10px] font-bold border border-slate-200 text-[#1f3864] hover:bg-slate-50">Heading</button>
                <button type="button" title="Apply 'Total' style" onClick={() => set({ b: true, bd: { t: '#4472c4', b: '#4472c4' }, bds: { t: 'thin', b: 'double' } })} className="h-6 rounded px-1.5 text-[10px] font-bold border-y border-y-[#4472c4] text-slate-800 hover:bg-slate-50">Total</button>
              </div>
            </Group>
            <Group label="Cells">
              <Menu trigger={o => <MenuTrigger open={o} label="Insert" icon={<Rows className="h-4 w-4" />} compact />} items={[
                { label: 'Insert rows above', onClick: () => { const r = range(); s().insertRows(r.r1, r.r2 - r.r1 + 1); } },
                { label: 'Insert columns left', onClick: () => { const r = range(); s().insertCols(r.c1, r.c2 - r.c1 + 1); } },
                { label: 'Insert rows below', onClick: () => { const r = range(); s().insertRows(r.r2 + 1, r.r2 - r.r1 + 1); } },
                { label: 'Insert columns right', onClick: () => { const r = range(); s().insertCols(r.c2 + 1, r.c2 - r.c1 + 1); } },
                { label: 'Insert sheet', onClick: () => s().addSheet() },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Delete" icon={<Trash2 className="h-4 w-4" />} compact />} items={[
                { label: 'Delete rows', onClick: () => { const r = range(); s().deleteRows(r.r1, r.r2 - r.r1 + 1); } },
                { label: 'Delete columns', onClick: () => { const r = range(); s().deleteCols(r.c1, r.c2 - r.c1 + 1); } },
                { label: 'Delete sheet', danger: true, onClick: async () => { if (await askConfirm(`Delete sheet "${sheet.name}"?`)) s().deleteSheet(sheet.id); } },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Format" icon={<Settings2 className="h-4 w-4" />} compact />} items={[
                { header: 'Cell size' },
                { label: 'Row height…', onClick: async () => { const r = range(); const v = await askText('Row height (pixels)', String(sheet.rowHeights[r.r1] ?? DEFAULT_ROW_HEIGHT)); if (v && +v > 0) s().setRowHeight(sheet.id, Array.from({ length: r.r2 - r.r1 + 1 }, (_, i) => r.r1 + i), Math.min(400, +v)); } },
                { label: 'AutoFit row height', onClick: () => { const r = range(); const bb = bigBridge(sheet.id); if (bb) { bb.autoFitRows(Array.from({ length: Math.min(r.r2 - r.r1 + 1, 100_000) }, (_, i) => r.r1 + i)); return; } const rows = Array.from({ length: Math.max(0, Math.min(r.r2, usedExtent(sheet).rows - 1) - r.r1 + 1) }, (_, i) => r.r1 + i); const h = fitRowHeights(sheet, rows, (rr, c) => s().engine.getValue(sheet.id, rr, c)); s().updateSheet(sheet.id, x => withRowHeights(x, h), 'AutoFit rows'); } },
                { label: 'Column width…', onClick: async () => { const r = range(); const v = await askText('Column width (pixels)', String(sheet.colWidths[r.c1] ?? DEFAULT_COL_WIDTH)); if (v && +v > 0) s().setColWidth(sheet.id, Array.from({ length: r.c2 - r.c1 + 1 }, (_, i) => r.c1 + i), Math.min(1000, +v)); } },
                { label: 'AutoFit column width', onClick: () => { const r = range(); const cols = Array.from({ length: Math.min(r.c2, r.c1 + 16383) - r.c1 + 1 }, (_, i) => r.c1 + i); const bb = bigBridge(sheet.id); if (bb) { bb.autoFit(cols); return; } const w = fitColumnWidths(sheet, cols, (rr, c) => s().engine.getValue(sheet.id, rr, c), s().wb.tables); s().updateSheet(sheet.id, x => withColWidths(x, w), 'AutoFit columns'); } },
                { label: 'Default width…', onClick: async () => { const v = await askText('Width for every column without its own width (pixels)', String(DEFAULT_COL_WIDTH)); if (v && +v > 0) { const r = { c1: 0, c2: Math.max(sheet.colCount - 1, 0) }; s().setColWidth(sheet.id, Array.from({ length: r.c2 + 1 }, (_, i) => i).filter(c => sheet.colWidths[c] === undefined), Math.min(1000, +v)); } } },
                { header: 'Visibility' },
                { label: 'Hide rows', onClick: () => { const r = range(); s().hideRows(Array.from({ length: r.r2 - r.r1 + 1 }, (_, i) => r.r1 + i), true); } },
                { label: 'Hide columns', onClick: () => { const r = range(); s().hideCols(Array.from({ length: r.c2 - r.c1 + 1 }, (_, i) => r.c1 + i), true); } },
                { label: 'Unhide all rows', onClick: () => s().updateSheet(sheet.id, x => ({ ...x, hiddenRows: {} }), 'Unhide rows') },
                { label: 'Unhide all columns', onClick: () => s().updateSheet(sheet.id, x => ({ ...x, hiddenCols: {} }), 'Unhide columns') },
                { label: 'Hide sheet', disabled: s().wb.sheets.filter(x => !x.hidden).length < 2, onClick: () => s().hideSheet(sheet.id, true) },
                { label: 'Unhide sheets…', disabled: !s().wb.sheets.some(x => x.hidden), onClick: () => ui.open('unhideSheets') },
                { header: 'Organise sheets' },
                { label: 'Rename sheet…', onClick: async () => { const n = await askText('Sheet name', sheet.name); if (n?.trim()) s().renameSheet(sheet.id, n.trim()); } },
                { label: 'Move or copy sheet (make a copy)', onClick: () => s().duplicateSheet(sheet.id) },
                { label: 'Tab colour', submenu: [undefined, '#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#7030a0'].map(c => ({ label: c ? c : 'No colour', checked: sheet.tabColor === c, icon: <span className="block h-3 w-4 rounded-sm border border-slate-200" style={{ background: c }} />, onClick: () => s().setTabColor(sheet.id, c) })) },
                { header: 'Protection' },
                { label: sheet.protected ? 'Unprotect sheet…' : 'Protect sheet…', onClick: () => ui.open('protect') },
                { label: s().wb.protection?.structure ? 'Unprotect workbook…' : 'Protect workbook…', onClick: () => ui.open('protectWorkbook') },
                { label: 'Lock cell', checked: !sheet.unlocked?.[`${anchor.r}:${anchor.c}`], onClick: () => s().setUnlocked(sheet.id, range(), !sheet.unlocked?.[`${anchor.r}:${anchor.c}`]) },
                { label: 'Format cells…', shortcut: 'Ctrl+1', onClick: () => ui.open('formatCells') },
              ]} />
            </Group>
            <Group label="Editing">
              <Menu trigger={o => <MenuTrigger open={o} label="AutoSum" icon={<Sigma className="h-4 w-4" />} compact />} items={[
                { label: 'Sum', shortcut: 'Alt+=', onClick: () => window.dispatchEvent(new CustomEvent('meebi:autosum')) },
                ...['AVERAGE', 'COUNT', 'MAX', 'MIN'].map(f => ({ label: f[0] + f.slice(1).toLowerCase(), onClick: () => window.dispatchEvent(new CustomEvent('meebi:autosum', { detail: f })) })),
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Fill" icon={<CopyPlus className="h-4 w-4" />} compact />} items={[
                { label: 'Fill down', shortcut: 'Ctrl+D', onClick: () => s().fill('down') },
                { label: 'Fill right', onClick: () => s().fill('right') },
                { label: 'Series (continue the pattern down)', onClick: () => { const r = range(); if (r.r2 > r.r1) s().autoFill(sheet.id, { ...r, r2: r.r1 + Math.max(0, filledRows(r) - 1) }, r); } },
                { label: 'Series (continue the pattern right)', onClick: () => { const r = range(); if (r.c2 > r.c1) s().autoFill(sheet.id, { ...r, c2: r.c1 + Math.max(0, filledCols(r) - 1) }, r); } },
                { label: 'Flash Fill', shortcut: 'Ctrl+E', onClick: () => { const a = s().selectedRange(); const n = s().flashFill(sheet.id, a.r1, a.c1); if (n < 0) return; s().toast(n ? `Flash Fill filled ${n} cells.` : 'Type one or two examples next to your data, select the next empty cell and try again.', n ? 'success' : 'info'); } },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Clear" icon={<Eraser className="h-4 w-4" />} compact />} items={[
                { label: 'Clear all', onClick: () => s().clearRange(sheet.id, range(), 'all') },
                { label: 'Clear formats', onClick: () => s().clearRange(sheet.id, range(), 'formats') },
                { label: 'Clear contents', shortcut: 'Del', onClick: () => s().clearRange(sheet.id, range(), 'contents') },
                { label: 'Clear notes and comments', onClick: () => s().clearRange(sheet.id, range(), 'notes') },
                { label: 'Clear hyperlinks', onClick: () => s().updateSheet(sheet.id, x => { const r = range(); const links = { ...(x.links ?? {}) }; for (const k of Object.keys(links)) { const [rr, cc] = k.split(':').map(Number); if (rr >= r.r1 && rr <= r.r2 && cc >= r.c1 && cc <= r.c2) delete links[k]; } return { ...x, links }; }, 'Clear hyperlinks') },
                { label: 'Clear conditional formats', onClick: () => s().removeCondFormats(range()) },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Sort & Filter" icon={<Filter className="h-4 w-4" />} compact />} items={[
                { label: 'Sort A to Z', icon: <ArrowDownAZ className="h-4 w-4" />, onClick: () => ui.open('sort', { asc: true, quick: true }) },
                { label: 'Sort Z to A', icon: <ArrowDownZA className="h-4 w-4" />, onClick: () => ui.open('sort', { asc: false, quick: true }) },
                { label: 'Custom sort…', onClick: () => ui.open('sort') },
                { divider: true },
                { label: sheet.filter ? 'Remove filter' : 'Filter', shortcut: 'Ctrl+Shift+L', onClick: () => s().toggleFilter() },
                { label: 'Clear filters', disabled: !sheet.filter, onClick: () => s().updateSheet(sheet.id, x => (x.filter ? { ...x, filter: { ...x.filter, criteria: {} } } : x), 'Clear filters') },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Find" icon={<Search className="h-4 w-4" />} compact />} items={[
                { label: 'Find…', shortcut: 'Ctrl+F', onClick: () => ui.open('find') },
                { label: 'Replace…', shortcut: 'Ctrl+H', onClick: () => ui.open('replace') },
                { label: 'Go to…', shortcut: 'Ctrl+G', onClick: () => ui.open('goTo') },
                { label: 'Go to special (mark the cells)', submenu: ([['formulas', 'Formulas'], ['constants', 'Constants'], ['blanks', 'Blanks in the data'], ['notes', 'Notes'], ['condFormats', 'Conditional formats'], ['validation', 'Data validation'], ['errors', 'Errors']] as const).map(([k, label]) => ({ label, onClick: () => goToSpecial(k) })) },
                { label: 'Clear marks', onClick: () => ui.setTrace(null) },
              ]} />
            </Group>
          </>
        )}
        {tab === 'Insert' && (
          <>
            <Group label="Tables">
              <RibbonBig icon={<LayoutGrid className="h-4 w-4" />} label="PivotTable" title="Insert a PivotTable on a new or existing sheet" onClick={() => insertPivot()} />
              <RibbonBig icon={<Sparkles className="h-4 w-4 text-violet-600" />} label="Recommended PivotTables" title="Build the pivot tables this data calls for" onClick={() => { const n = s().autoPivots(); s().toast(n ? `Built ${n} pivot table${n > 1 ? 's' : ''}. Pick one on the left.` : 'The suggested pivot tables are already here.', n ? 'success' : 'info'); }} />
              <RibbonBig icon={<Table2 className="h-4 w-4" />} label="Table" onClick={() => ui.open('createTable')} />
            </Group>
            <Group label="Illustrations">
              <RibbonBig icon={<ImageIcon className="h-4 w-4" />} label="Pictures" title="Insert a picture from this device" onClick={() => insertPicture()} />
              <Menu trigger={o => <MenuTrigger open={o} label="Shapes" icon={<Shapes className="h-4 w-4" />} compact />} items={(['Rectangles', 'Basic shapes', 'Block arrows', 'Lines', 'Callouts'] as const).flatMap(g => [
                { header: g } as MenuItem,
                ...SHAPES.filter(x => x.group === g).map(x => ({ label: x.label, icon: <ShapeIcon kind={x.kind} />, onClick: () => insertShape(x.kind) })),
              ])} />
              <Menu trigger={o => <MenuTrigger open={o} label="SmartArt" icon={<Network className="h-4 w-4" />} compact />} items={[
                { header: 'SmartArt' } as MenuItem,
                ...SMARTART_LAYOUTS.map(l => ({ label: `${l.label}: ${l.note.toLowerCase()}`, icon: <SmartArtIcon layout={l.layout} />, onClick: () => insertSmartArt(l.layout) })),
              ]} />
              <RibbonBig icon={<Camera className="h-4 w-4" />} label="Camera" title="Linked picture: a live picture of a range that changes when its cells do" onClick={() => openObjectDialog({ kind: 'camera' })} />
            </Group>
            <Group label="Reports">
              <RibbonBig icon={<BookOpenText className="h-4 w-4" />} label="Paginated report" title="A printable multi-page table or matrix with row groups, subtotals, page numbers and headings on every page" onClick={() => ui.open('paginated')} />
            </Group>
            <Group label="Sparklines">
              <RibbonBig icon={<LineChart className="h-4 w-4" />} label="Line" title="Line sparklines: a tiny line chart in a cell for each row" onClick={() => openObjectDialog({ kind: 'sparkline', type: 'line' })} />
              <RibbonBig icon={<BarChart3 className="h-4 w-4" />} label="Column" title="Column sparklines" onClick={() => openObjectDialog({ kind: 'sparkline', type: 'column' })} />
              <RibbonBig icon={<WinLossIcon className="h-4 w-4" />} label="Win/Loss" title="Win/Loss sparklines: up for gains, down for losses" onClick={() => openObjectDialog({ kind: 'sparkline', type: 'winloss' })} />
              <Menu trigger={o => <MenuTrigger open={o} label="" compact />} items={[
                { label: 'Clear sparklines from selection', disabled: !sheet.sparklines?.length, onClick: () => { const r = range(); s().updateSheet(sheet.id, x => ({ ...x, sparklines: (x.sparklines ?? []).filter(p => !(p.at.r >= r.r1 && p.at.r <= r.r2 && p.at.c >= r.c1 && p.at.c <= r.c2)) }), 'Clear sparklines'); } },
                { label: 'Clear all sparklines on this sheet', disabled: !sheet.sparklines?.length, onClick: () => s().updateSheet(sheet.id, x => ({ ...x, sparklines: [] }), 'Clear sparklines') },
                { header: 'Selected sparklines' },
                { label: 'Colour', submenu: ['#2f5597', '#4472c4', '#00b050', '#c00000', '#ed7d31', '#7030a0', '#262626'].map(c => ({ label: c, icon: <span className="block h-3 w-4 rounded-sm" style={{ background: c }} />, onClick: () => sparkEdit({ color: c }) })) },
                { label: 'Show high point', onClick: () => sparkEdit(p => ({ high: !p.high })) },
                { label: 'Show low point', onClick: () => sparkEdit(p => ({ low: !p.low })) },
                { label: 'Show first point', onClick: () => sparkEdit(p => ({ first: !p.first })) },
                { label: 'Show last point', onClick: () => sparkEdit(p => ({ last: !p.last })) },
                { label: 'Show negative points (line)', onClick: () => sparkEdit(p => ({ negative: !p.negative })) },
                { label: 'Show markers (line)', onClick: () => sparkEdit(p => ({ markers: !p.markers })) },
                { label: 'Show axis', onClick: () => sparkEdit(p => ({ axis: !p.axis })) },
                { label: 'Change type', submenu: (['line', 'column', 'winloss'] as const).map(k => ({ label: k === 'winloss' ? 'Win/Loss' : k[0].toUpperCase() + k.slice(1), onClick: () => sparkEdit({ type: k }) })) },
              ]} />
            </Group>
            <Group label="Filters">
              <RibbonBig icon={<SlidersHorizontal className="h-4 w-4" />} label="Slicer" title="Buttons that filter the table by a column" onClick={() => openObjectDialog({ kind: 'slicer' })} />
              <RibbonBig icon={<CalendarRange className="h-4 w-4" />} label="Timeline" title="Filter the table by a date range" onClick={() => openObjectDialog({ kind: 'timeline' })} />
            </Group>
            <Group label="Links & notes">
              <RibbonBig icon={<Link2 className="h-4 w-4" />} label="Link" onClick={() => ui.open('link')} />
              <RibbonBig icon={<StickyNote className="h-4 w-4" />} label="Note" onClick={() => ui.open('note')} />
            </Group>
            <Group label="Cell controls">
              <RibbonBig icon={<CheckSquare className="h-4 w-4" />} label="Checkbox" title="Show the selection as checkboxes: TRUE is ticked, FALSE is not, and empty cells become FALSE. Click or press Space to tick" onClick={() => s().insertCheckboxes()} />
            </Group>
            <Group label="Charts">
              <RibbonBig icon={<BarChart3 className="h-4 w-4" />} label="Recommended" title="Recommended chart for the selection (Alt+F1)" onClick={() => insertChart('recommended')} />
              {CHART_FAMILIES.map(f => {
                const kinds = CHART_TYPES.filter(k => k.family === f.family);
                return (
                  <Menu key={f.family} trigger={o => <MenuTrigger open={o} compact icon={<ChartThumb type={kinds[0].type} className="h-5 w-7" />} label={f.label} />}
                    items={[{ header: f.label }, ...kinds.map(k => ({ label: k.label, icon: <ChartThumb type={k.type} className="h-5 w-7" />, onClick: () => insertChart(k.type) }))]} />
                );
              })}
              <Menu trigger={o => <MenuTrigger open={o} label="More" compact />} items={[
                { label: 'Chart on a new sheet', shortcut: 'F11', onClick: () => insertChart('recommended', true) },
                { label: 'Report visual (dashboard)', onClick: () => quickChartFromSelection() },
              ]} />
            </Group>
            <Group label="Text">
              <RibbonBig icon={<TypeIcon className="h-4 w-4" />} label="Text box" onClick={() => insertTextBox()} />
              <RibbonBig icon={<PanelTop className="h-4 w-4" />} label="Header & Footer" onClick={() => openObjectDialog({ kind: 'headerFooter' })} />
              <Menu trigger={o => <MenuTrigger open={o} label="WordArt" icon={<span className="font-serif text-[15px] font-bold italic leading-none text-blue-700">A</span>} compact />} items={WORDART_STYLES.map(w => ({ label: w.label, icon: <span className="font-serif text-base font-bold leading-none" style={{ color: w.style.color, WebkitTextStroke: w.style.stroke ? `0.6px ${w.style.stroke}` : undefined }}>A</span>, onClick: () => insertWordArt(w.style) }))} />
            </Group>
            <Group label="Symbols">
              <RibbonBig icon={<span className="text-[15px] font-semibold leading-none">Ω</span>} label="Symbol" onClick={() => openObjectDialog({ kind: 'symbol' })} />
              <RibbonBig icon={<FunctionSquare className="h-4 w-4" />} label="Function" onClick={() => ui.open('insertFunction')} />
            </Group>
          </>
        )}
        {tab === 'Page Layout' && (
          <>
            <Group label="Page setup">
              <Menu trigger={o => <MenuTrigger open={o} label="Margins" icon={<Expand className="h-4 w-4" />} />} items={(['normal', 'narrow', 'wide'] as const).map(m => ({ label: m === 'normal' ? 'Normal (0.75")' : m === 'narrow' ? 'Narrow (0.375")' : 'Wide (1")', checked: ps.margins === m, onClick: () => setPage({ margins: m }) }))} />
              <Menu trigger={o => <MenuTrigger open={o} label="Orientation" icon={ps.orientation === 'landscape' ? <RectangleHorizontal className="h-4 w-4" /> : <RectangleVertical className="h-4 w-4" />} />} items={[
                { label: 'Portrait', checked: ps.orientation === 'portrait', onClick: () => setPage({ orientation: 'portrait' }) },
                { label: 'Landscape', checked: ps.orientation === 'landscape', onClick: () => setPage({ orientation: 'landscape' }) },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Size" />} items={(['a4', 'letter', 'legal', 'a3'] as const).map(p => ({ label: p === 'a4' ? 'A4' : p === 'a3' ? 'A3' : p[0].toUpperCase() + p.slice(1), checked: ps.paper === p, onClick: () => setPage({ paper: p }) }))} />
              <Menu trigger={o => <MenuTrigger open={o} label="Print area" icon={<Crop className="h-4 w-4" />} />} items={[
                { label: 'Set print area to selection', onClick: () => { const r = range(); setPage({ area: r }, 'Set print area'); s().toast(`Print area set to ${rangeToA1(r)}.`, 'success'); } },
                { label: 'Clear print area', disabled: !ps.area, onClick: () => setPage({ area: undefined }, 'Clear print area') },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Breaks" icon={<SeparatorHorizontal className="h-4 w-4" />} />} items={[
                { label: 'Insert page break', onClick: () => s().insertPageBreak() },
                { label: 'Remove page break', disabled: !hasManualBreak(sheet.pageSetup, anchor), onClick: () => s().removePageBreak() },
                { label: 'Reset all page breaks', disabled: !sheet.pageSetup?.rowBreaks?.length && !sheet.pageSetup?.colBreaks?.length, onClick: () => s().resetPageBreaks() },
                { divider: true },
                { label: 'Page Break Preview', checked: ui.pageBreakPreview, onClick: () => ui.setPageBreakPreview(!ui.pageBreakPreview) },
                { label: 'Page Layout view', checked: ui.pageLayoutView, disabled: sheetIsBig, onClick: () => ui.setPageLayoutView(!ui.pageLayoutView) },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Print titles" icon={<Heading className="h-4 w-4" />} />} items={[0, 1, 2, 3].map(n => ({ label: n ? `Repeat the first ${n} row${n > 1 ? 's' : ''} on every page` : 'Don\'t repeat rows', checked: ps.repeatRows === n, onClick: () => setPage({ repeatRows: n }) }))} />
            </Group>
            <Group label="Scale to fit">
              <RibbonBig icon={<Expand className="h-4 w-4" />} label="Fit to page width" active={ps.fit === 'width'} onClick={() => setPage({ fit: ps.fit === 'width' ? 'none' : 'width' })} />
            </Group>
            <Group label="Sheet options">
              <RibbonBig icon={<Grid3x3 className="h-4 w-4" />} label="Print gridlines" active={ps.gridlines} onClick={() => setPage({ gridlines: !ps.gridlines })} />
              <RibbonBig icon={<Heading className="h-4 w-4" />} label="Print headings" active={ps.headings} onClick={() => setPage({ headings: !ps.headings })} />
            </Group>
            <Group label="Print">
              <RibbonBig icon={<Printer className="h-4 w-4" />} label="Print preview" title="Print preview (Ctrl+P)" onClick={() => ui.open('print')} />
              <RibbonBig icon={<BookOpenText className="h-4 w-4" />} label="Paginated report" title="Print a table as pages with row groups, subtotals, page numbers and headings on every page" onClick={() => ui.open('paginated')} />
            </Group>
          </>
        )}
        {tab === 'Formulas' && (
          <>
            <Group label="Function library">
              <RibbonBig icon={<FunctionSquare className="h-4 w-4" />} label="Insert" onClick={() => ui.open('insertFunction')} />
              <RibbonBig icon={<Sigma className="h-4 w-4" />} label="AutoSum" onClick={() => window.dispatchEvent(new CustomEvent('meebi:autosum'))} />
              <RibbonBig icon={<Sparkles className="h-4 w-4 text-violet-600" />} label="DAX from English" title="Write DAX from your own words: measures, new columns and pivots (typos are fine)" onClick={() => ui.open('daxEnglish')} />
              <RibbonBig icon={<Calculator className="h-4 w-4 text-violet-600" />} label="Derived KPI" title="Create a Derived KPI from sheet cells (e.g. A1*B2, SUM(A1:A20)) or columns" onClick={() => ui.open('derivedKpi')} />
              {FUNCTION_CATEGORIES.map(cat => (
                <Menu key={cat} trigger={o => <MenuTrigger open={o} label={cat} />} items={Object.values(FUNCTION_HELP).filter(f => f.cat === cat).map(f => ({ label: f.name, onClick: () => insertFn(f.name) }))} />
              ))}
            </Group>
            <Group label="Defined names">
              <RibbonBig icon={<Tag className="h-4 w-4" />} label="Name manager" onClick={() => ui.open('nameManager')} />
              <RibbonBig icon={<Plus className="h-4 w-4" />} label="Define Name" title="Define a new named range or formula" onClick={() => ui.open('nameManager')} />
              <RibbonBig icon={<Sparkles className="h-4 w-4 text-violet-600" />} label="Train Custom Formula" title="Train / Create custom Excel formulas saved to local system storage" onClick={() => ui.open('trainFormula')} />
            </Group>
            <Group label="Auditing">
              <RibbonBig icon={<Sparkles className="h-4 w-4" />} label="Explain formula" onClick={() => ui.open('explain')} />
              <RibbonBig icon={<Crosshair className="h-4 w-4" />} label="Precedents" onClick={() => trace('pre')} />
              <RibbonBig icon={<Crosshair className="h-4 w-4" />} label="Dependents" onClick={() => trace('dep')} />
              <RibbonBig icon={<Eraser className="h-4 w-4" />} label="Remove arrows" onClick={() => ui.setTrace(null)} />
              <RibbonBig icon={<Eye className="h-4 w-4" />} label="Show formulas" active={ui.showFormulas} onClick={() => ui.setShowFormulas(!ui.showFormulas)} />
              <AuditingExtras Big={RibbonBig} />
            </Group>
            <Group label="Calculation">
              <RibbonBig icon={<Calculator className="h-4 w-4" />} label="Calculate now" onClick={() => { const { engine, wb } = s(); engine.fullRecalc(wb); useStore.setState({ gen: engine.generation }); s().toast('Workbook recalculated.', 'success'); }} />
            </Group>
          </>
        )}
        {tab === 'Data' && (
          <>
            <Group label="Get data">
              <RibbonBig icon={<DatabaseZap className="h-4 w-4" />} label="Get data" title="Connect a folder, database, REST or GraphQL API, big file or Parquet, and shape it with applied steps" onClick={() => ui.open('getData')} />
              <RibbonBig icon={<Upload className="h-4 w-4" />} label="Import file" onClick={() => importIntoWorkbook()} />
              <RibbonBig icon={<FileText className="h-4 w-4" />} label="From PDF" title="Find the tables in a PDF, pick one and load it" onClick={() => ui.open('getData', { view: 'pdf' })} />
              <RibbonBig icon={<Globe className="h-4 w-4" />} label="From web" title="Load a table from a link (Google Sheets, CSV, JSON API); it refreshes when you ask" onClick={() => ui.open('web')} />
              <RibbonBig icon={<HardDrive className="h-4 w-4" />} label="Big data" title="Query CSV, Parquet or JSON files with millions of rows using SQL (DuckDB), then load the result" onClick={() => ui.open('bigData')} />
            </Group>
            <Group label="Queries">
              <RibbonBig icon={<RefreshCw className="h-4 w-4" />} label="Refresh all" title="Refresh every query, web-linked table and PivotTable now. Queries and web tables refresh only when you ask." onClick={() => { void import('../data/queryRuntime').then(m => m.refreshAll()); }} />
              <RibbonBig icon={<ListTree className="h-4 w-4" />} label="Queries" title="Queries and connections: refresh, edit or delete" onClick={() => ui.open('queries')} />
            </Group>
            <Group label="Sort & filter">
              <IconBtn label="Sort A to Z" onClick={() => ui.open('sort', { asc: true, quick: true })}><ArrowDownAZ className="h-4 w-4" /></IconBtn>
              <IconBtn label="Sort Z to A" onClick={() => ui.open('sort', { asc: false, quick: true })}><ArrowDownZA className="h-4 w-4" /></IconBtn>
              <RibbonBig icon={<ListFilter className="h-4 w-4" />} label="Sort…" onClick={() => ui.open('sort')} />
              <RibbonBig icon={<Filter className="h-4 w-4" />} label="Filter" active={!!sheet.filter} onClick={() => s().toggleFilter()} />
              <RibbonBig icon={<FilterX className="h-4 w-4" />} label="Clear" title="Clear filters" disabled={!sheet.filter || !Object.keys(sheet.filter.criteria).length} onClick={() => s().updateSheet(sheet.id, x => (x.filter ? { ...x, filter: { ...x.filter, criteria: {} } } : x), 'Clear filters')} />
              <Menu trigger={o => <MenuTrigger open={o} label={activeView ? `View: ${activeView.name}` : 'Filter views'} icon={<Bookmark className={cx('h-4 w-4', activeView && 'text-blue-600')} />} />} items={() => [
                { label: 'New filter view', onClick: () => s().createFilterView() },
                { label: 'Close filter view', disabled: !activeView, onClick: () => s().showFilterView(null) },
                ...(views.length ? [{ header: 'Show' } as MenuItem, ...views.map(v => ({ label: v.name, checked: v.id === sheet.activeFilterView, onClick: () => s().showFilterView(v.id === sheet.activeFilterView ? null : v.id) }))] : []),
                { divider: true },
                { label: 'Rename this view…', disabled: !activeView, onClick: async () => { if (!activeView) return; const n = await askText('Filter view name', activeView.name); if (n) s().renameFilterView(activeView.id, n); } },
                { label: 'Duplicate this view', disabled: !activeView, onClick: () => activeView && s().duplicateFilterView(activeView.id) },
                { label: 'Delete this view', disabled: !activeView, danger: true, onClick: () => activeView && s().deleteFilterView(activeView.id) },
                { label: 'Manage filter views…', onClick: () => ui.open('filterViews') },
              ]} />
            </Group>
            <Group label="Data tools">
              <RibbonBig icon={<Sparkles className="h-4 w-4" />} label="Flash fill" onClick={() => { const a = s().selectedRange(); const n = s().flashFill(sheet.id, a.r1, a.c1); if (n < 0) return; s().toast(n ? `Flash Fill filled ${n} cells.` : 'Type one or two examples next to your data, select the next empty cell and try again.', n ? 'success' : 'info'); }} />
              <Menu trigger={o => <MenuTrigger open={o} label="Validation" icon={<ListChecks className="h-4 w-4" />} />} items={[
                { label: 'Data validation…', onClick: () => ui.open('dataValidation') },
                { label: 'Circle invalid data', disabled: !sheet.validations?.length, onClick: () => {
                  ui.setCircleInvalid(sheet.id);
                  const n = invalidCells(sheet, s().engine, sheet.id).length;
                  s().toast(n ? (n > 1 ? `${n.toLocaleString()} cells break a validation rule. They are circled in red.` : '1 cell breaks a validation rule. It is circled in red.') : 'Every cell meets its validation rule.', n ? 'info' : 'success');
                } },
                { label: 'Clear validation circles', disabled: ui.circleInvalid !== sheet.id, onClick: () => ui.setCircleInvalid(null) },
              ]} />
              <RibbonBig icon={<Layers className="h-4 w-4" />} label="Transform data" onClick={() => ui.open('powerQuery')} />
              <RibbonBig icon={<Split className="h-4 w-4" />} label="Text to columns" onClick={() => ui.open('textToColumns')} />
              <RibbonBig icon={<CopyPlus className="h-4 w-4" />} label="Remove duplicates" onClick={() => ui.open('removeDuplicates')} />
              <RibbonBig icon={<Combine className="h-4 w-4" />} label="Consolidate" title="Combine ranges from several sheets into one, matching by labels (Sum, Average, Count…)" onClick={() => ui.open('consolidate')} />
              <Menu trigger={o => <MenuTrigger open={o} label="What-If Analysis" icon={<Target className="h-4 w-4" />} />} items={[
                { label: 'Scenario Manager…', onClick: () => ui.open('scenarios') },
                { label: 'Goal Seek…', onClick: () => ui.open('goalSeek') },
                { label: 'Data Table…', onClick: () => ui.open('dataTable') },
                { label: 'Solver…', onClick: () => ui.open('solver') },
              ]} />
            </Group>
            <Group label="Forecast">
              <RibbonBig icon={<TrendingUp className="h-4 w-4" />} label="Forecast sheet" title="Forecast a timeline of values on a new sheet, with confidence bounds and a chart" onClick={() => ui.open('forecastSheet')} />
            </Group>
            <OutlineRibbon Group={Group} Big={RibbonBig} />
            <Group label="Currency">
              <RibbonBig icon={<ArrowRightLeft className="h-4 w-4" />} label="Exchange rates" title="Convert currencies, see and type rates, insert FXCONVERT formulas" onClick={() => ui.open('fx')} />
              <RibbonBig icon={<RefreshCw className="h-4 w-4" />} label="Refresh rates" title={s().wb.fx ? `Rates as of ${new Date(s().wb.fx!.at).toLocaleString()}. Click to download the latest.` : 'Download current exchange rates (only when you click)'} onClick={() => { void s().refreshFxRates(); }} />
            </Group>
            <Group label="Data model">
              <RibbonBig icon={<Sparkles className="h-4 w-4 text-violet-600" />} label="DAX from English" title="Type what you want in your own words (typos are fine) and get the DAX for a measure, a new column or a pivot" onClick={() => ui.open('daxEnglish')} />
              <RibbonBig icon={<TableProperties className="h-4 w-4" />} label="Create table" onClick={() => ui.open('createTable')} />
              <RibbonBig icon={<Link2 className="h-4 w-4" />} label="Relationships" title="Model diagram: drag columns between tables to relate them" onClick={() => { useDataNav.getState().set({ tab: 'relationships' }); s().setView('data'); }} />
              <RibbonBig icon={<Database className="h-4 w-4" />} label="Measures" onClick={() => { useDataNav.getState().set({ tab: 'measures' }); s().setView('data'); }} />
              <RibbonBig icon={<FileCode2 className="h-4 w-4" />} label="Document workbook" title="Download every formula, measure, query step and visual with what it does in plain English" onClick={() => ui.open('workbookDoc')} />
              <RibbonBig icon={<FileCheck2 className="h-4 w-4" />} label="Import report" title="What the opened Excel, OpenDocument or CSV file kept, changed, can't do here or left out: formulas, formatting, PivotTables, charts, relationships and more" onClick={() => ui.open('importReport')} />
              <RibbonBig icon={<CalendarDays className="h-4 w-4" />} label="Calendar table" title="Make a date table from every date in the model, with fiscal years" onClick={() => { useDataNav.getState().set({ tab: 'relationships', calendar: true }); s().setView('data'); }} />
            </Group>
          </>
        )}
        {tab === 'Finance' && <FinanceRibbon Group={Group} Big={RibbonBig} />}
        {addonByTab(tab) && <DepartmentsRibbon Group={Group} Big={RibbonBig} only={addonByTab(tab)!.id} />}
        {tab === 'MeeLabs' && <LabsRibbon Group={Group} Big={RibbonBig} />}
        {tab === 'Review' && (
          <>
            <Group label="Comments">
              <RibbonBig icon={<MessageSquarePlus className="h-4 w-4 text-violet-600" />} label={sheet.comments?.[`${anchor.r}:${anchor.c}`] ? 'Reply' : 'New comment'} title="Threaded comment (Ctrl+Alt+M)"
                onClick={() => window.dispatchEvent(new CustomEvent('meebi:open-comment', { detail: { r: anchor.r, c: anchor.c, compose: !sheet.comments?.[`${anchor.r}:${anchor.c}`] } }))} />
              <RibbonBig icon={<MessagesSquare className="h-4 w-4" />} label="Show comments" onClick={() => ui.open('comments')} />
              <RibbonBig icon={<UserCheck className="h-4 w-4 text-violet-600" />} label="Assign to…" disabled={!sheet.comments?.[`${anchor.r}:${anchor.c}`]} title="Assign this cell's comment to someone (or type @name in a comment)"
                onClick={() => { void askText('Assign this comment to', sheet.comments?.[`${anchor.r}:${anchor.c}`]?.assignee ?? '', 'Type a name, or leave it empty to unassign.').then(who => { if (who !== null) s().assignComment(sheet.id, anchor.r, anchor.c, who.trim() || null); }); }} />
              <RibbonBig icon={<ListChecks className="h-4 w-4" />} label={sheet.comments?.[`${anchor.r}:${anchor.c}`]?.resolved ? 'Reopen' : 'Resolve'} disabled={!sheet.comments?.[`${anchor.r}:${anchor.c}`]}
                onClick={() => s().resolveComment(sheet.id, anchor.r, anchor.c, !sheet.comments?.[`${anchor.r}:${anchor.c}`]?.resolved)} />
              <RibbonBig icon={<Trash2 className="h-4 w-4" />} label="Delete comment" disabled={!sheet.comments?.[`${anchor.r}:${anchor.c}`]} onClick={() => s().deleteComment(sheet.id, anchor.r, anchor.c)} />
            </Group>
            <Group label="Notes">
              <RibbonBig icon={<StickyNote className="h-4 w-4" />} label="New / edit note" title="Yellow note shown on hover (Shift+F2)" onClick={() => ui.open('note')} />
              <RibbonBig icon={<Trash2 className="h-4 w-4" />} label="Delete note" onClick={() => s().setNote(sheet.id, anchor.r, anchor.c, null)} />
            </Group>
            <Group label="Accessibility">
              <RibbonBig icon={<Accessibility className="h-4 w-4 text-blue-600" />} label="Check accessibility" title="Find charts and pictures without alt text, merged cells, default sheet names, hard-to-read text and tables without headers" onClick={() => ui.open('accessibility')} />
            </Group>
            <Group label="Protect">
              <RibbonBig icon={sheet.protected ? <Unlock className="h-4 w-4" /> : <Lock className="h-4 w-4" />} label={sheet.protected ? 'Unprotect sheet' : 'Protect sheet'} active={sheet.protected} title="Lock cells, with an optional password and a list of what stays allowed" onClick={() => ui.open('protect')} />
              <RibbonBig icon={<BookLock className="h-4 w-4" />} label={wbProtected ? 'Unprotect workbook' : 'Protect workbook'} active={wbProtected} title="Stop sheets being added, deleted, renamed, moved or hidden" onClick={() => ui.open('protectWorkbook')} />
              <RibbonBig icon={<LockKeyhole className="h-4 w-4" />} label="Allow edit ranges" title="Ranges people may change while the sheet is protected" onClick={() => ui.open('allowEditRanges')} />
            </Group>
            <Group label="Compare">
              <RibbonBig icon={<FileDiff className="h-4 w-4 text-blue-600" />} label="Compare files" title="Compare this workbook with another .xlsx or .meebi file: changed values, formulas and formats, added and removed sheets" onClick={() => ui.open('compare')} />
            </Group>
            <Group label="History">
              <RibbonBig icon={<History className="h-4 w-4" />} label="Version history" onClick={() => ui.open('versions')} />
            </Group>
          </>
        )}
        {tab === 'Developer' && (
          <>
            <Group label="Code">
              <RibbonBig icon={<Code2 className="h-4 w-4" />} label="Macros" onClick={() => ui.open('macros')} />
              <RibbonBig icon={<FileCode2 className="h-4 w-4 text-amber-600" />} label="Python" title="Write a Python script (pandas, NumPy and SciPy, all offline) that reads tables and writes results back" onClick={() => ui.open('macros', { lang: 'python' })} />
              <RibbonBig icon={<MessageSquare className="h-4 w-4 text-violet-600" />} label="Macro in English" title="Describe the steps in plain English, e.g. filter Name is Raju and copy the rows to a new sheet" onClick={() => ui.open('macros', { english: '' })} />
              {useStore.getState().recording
                ? <RibbonBig icon={<Square className="h-4 w-4 text-red-600" />} label="Stop recording" onClick={finishRecording} />
                : <RibbonBig icon={<Circle className="h-4 w-4 text-red-600" />} label="Record macro" onClick={() => { s().startRecording(); s().toast('Recording… your edits are being written as a macro.', 'info'); }} />}
            </Group>
            <Group label="Run">
              {(useStore.getState().wb.macros ?? []).slice(0, 6).map(m => <RibbonBig key={m.id} icon={<Play className="h-4 w-4 text-emerald-600" />} label={m.name} onClick={() => runMacro(m).then(r => { if (!r.ok) s().toast(r.error ?? 'Macro failed', 'error'); })} />)}
              {!(useStore.getState().wb.macros ?? []).length && <span className="px-2 text-xs text-slate-400">No macros yet</span>}
            </Group>
          </>
        )}
        {tab === 'View' && (
          <>
            <Group label="Workbook views">
              <RibbonBig icon={<Grid3x3 className="h-4 w-4" />} label="Normal" active={!ui.pageBreakPreview && !ui.pageLayoutView} onClick={() => { ui.setPageBreakPreview(false); ui.setPageLayoutView(false); }} />
              <RibbonBig icon={<SeparatorHorizontal className="h-4 w-4" />} label="Page Break Preview" title="See where the pages break; drag the blue lines to move them" active={ui.pageBreakPreview} onClick={() => ui.setPageBreakPreview(!ui.pageBreakPreview)} />
              <RibbonBig icon={<FileText className="h-4 w-4" />} label="Page Layout" title="See the sheet on its printed pages, with margins, header and footer" active={ui.pageLayoutView} onClick={() => { if (sheetIsBig) { useStore.getState().toast('A big table prints from Page Break Preview: Page Layout lays out ordinary sheets.', 'info'); ui.setPageBreakPreview(true); return; } ui.setPageLayoutView(!ui.pageLayoutView); }} />
              <RibbonBig icon={<LayoutTemplate className="h-4 w-4" />} label={`Custom views${(sheet.views ?? []).length ? ` (${sheet.views!.length})` : ''}`} title="Save and show named views: hidden rows and columns, filter, zoom and selection" onClick={() => ui.open('customViews')} />
            </Group>
            <Group label="Window">
              <Menu trigger={o => <MenuTrigger open={o} label="Freeze panes" icon={<Snowflake className="h-4 w-4" />} />} items={[
                { label: 'Freeze panes at selection', onClick: () => s().setFreeze(anchor.r, anchor.c) },
                { label: 'Freeze top row', onClick: () => s().setFreeze(1, 0) },
                { label: 'Freeze first column', onClick: () => s().setFreeze(0, 1) },
                { label: 'Unfreeze panes', disabled: !sheet.freeze.rows && !sheet.freeze.cols, onClick: () => s().setFreeze(0, 0) },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Split" icon={<SplitSquareHorizontal className="h-4 w-4" />} />} items={[
                { label: split ? 'Remove split' : 'Split at the active cell', checked: !!split, onClick: () => toggleSplit() },
                { label: 'Split top and bottom', onClick: () => ui.setSplit(sheet.id, { x: null, y: Math.round(gridBox().h / 2) }) },
                { label: 'Split left and right', onClick: () => ui.setSplit(sheet.id, { x: Math.round(gridBox().w / 2), y: null }) },
                { label: 'Split into four', onClick: () => ui.setSplit(sheet.id, { x: Math.round(gridBox().w / 2), y: Math.round(gridBox().h / 2) }) },
              ]} />
            </Group>
            <Group label="Show">
              <RibbonBig icon={<Grid3x3 className="h-4 w-4" />} label="Gridlines" active={sheet.showGridlines !== false} onClick={() => s().updateSheet(sheet.id, x => ({ ...x, showGridlines: x.showGridlines === false }), 'Gridlines')} />
              <ColorButton icon={<Grid3x3 className="h-4 w-4" style={{ color: sheet.gridColor ?? '#94a3b8' }} />} label="Gridline colour" noneLabel="Automatic (light grey)" color={sheet.gridColor}
                onPick={c => s().updateSheet(sheet.id, x => ({ ...x, gridColor: c, showGridlines: true }), 'Gridline colour')} />
              <RibbonBig icon={<Printer className="h-4 w-4" />} label="Print gridlines" active={!!ps.gridlines} onClick={() => setPage({ gridlines: !ps.gridlines })} />
              <RibbonBig icon={<Eye className="h-4 w-4" />} label="Formulas" active={ui.showFormulas} onClick={() => ui.setShowFormulas(!ui.showFormulas)} />
            </Group>
            <Group label="Zoom">
              <IconBtn label="Zoom out" onClick={() => ui.setZoom(ui.zoom - 0.1)}><ZoomOut className="h-4 w-4" /></IconBtn>
              <button type="button" className="h-7 w-12 rounded text-xs hover:bg-slate-100" onClick={() => ui.setZoom(1)}>{Math.round(ui.zoom * 100)}%</button>
              <IconBtn label="Zoom in" onClick={() => ui.setZoom(ui.zoom + 0.1)}><ZoomIn className="h-4 w-4" /></IconBtn>
            </Group>
            <Group label="Find">
              <RibbonBig icon={<Replace className="h-4 w-4" />} label="Replace" onClick={() => ui.open('replace')} />
              <RibbonBig icon={<Columns className="h-4 w-4" />} label="Go to" onClick={() => ui.open('goTo')} />
            </Group>
          </>
        )}
      </div>
    </div>
  );

  function trace(kind: 'pre' | 'dep') { traceArrows(kind); }

  function insertPivot() {
    const rg = range();
    const inTable = s().wb.tables.some(t => t.sheetId === sheet.id && rg.r1 >= t.headerRow && rg.r1 <= t.endRow && rg.c1 >= t.c1 && rg.c1 <= t.c2);
    const region = currentRegion(sheet, rg.r1, rg.c1);
    if (!inTable && !s().wb.tables.length && region.r2 <= region.r1) { s().toast('Select a cell inside your data first (a header row plus data rows).', 'error'); return; }
    openCreatePivot();
  }
}

const TILE_TONE: Record<string, string> = {
  violet: 'text-violet-700 bg-violet-50 ring-violet-200 hover:bg-violet-100', blue: 'text-blue-700 bg-blue-50 ring-blue-200 hover:bg-blue-100',
  emerald: 'text-emerald-700 bg-emerald-50 ring-emerald-200 hover:bg-emerald-100', amber: 'text-amber-800 bg-amber-50 ring-amber-200 hover:bg-amber-100',
  slate: 'text-slate-700 bg-slate-50 ring-slate-200 hover:bg-slate-100',
};

/** A prominent one-click button on the Auto tab. */
function AutoTile({ icon, label, onClick, title, tone = 'slate' }: { icon: ReactNode; label: string; onClick: () => void; title?: string; tone?: keyof typeof TILE_TONE }) {
  return (
    <button type="button" onClick={onClick} title={title ?? label} aria-label={title ?? label}
      className={cx('mx-0.5 flex h-[30px] shrink-0 items-center gap-1.5 whitespace-nowrap rounded-md px-2.5 text-xs font-medium ring-1 transition-colors', TILE_TONE[tone])}>
      {icon}<span>{label}</span>
    </button>
  );
}

function RibbonBig({ icon, label, onClick, active, disabled, title }: { icon: ReactNode; label: string; onClick: () => void; active?: boolean; disabled?: boolean; title?: string }) {
  return (
    <button type="button" onClick={onClick} title={title ?? label} aria-label={title ?? label} disabled={disabled} aria-pressed={active}
      className={cx('flex h-[30px] shrink-0 items-center gap-1.5 whitespace-nowrap rounded px-2 text-xs text-slate-700 hover:bg-slate-200/70 disabled:pointer-events-none disabled:opacity-40', active && 'bg-blue-100 text-blue-700')}>
      {icon}<span>{label}</span>
    </button>
  );
}

/**
 * Number format dropdown: one "Currency" and one "Accounting" category, with a
 * second dropdown beside it to pick any currency.
 */
function NumberFormatPicker({ nf, onPick }: { nf?: string; onPick: (nf: string | undefined) => void }) {
  const settings = useStore(x => x.wb.settings);
  const cur = parseCurrencyFormat(nf);
  const value = cur ? (cur.accounting ? '__accounting' : '__currency') : FORMAT_PRESETS.find(p => p.code === (nf ?? 'General'))?.code ?? '__custom';
  const code = cur?.code ?? defaultCurrencyCode(settings);
  return (
    <>
      <select aria-label="Number format" value={value} className="h-7 w-28 rounded border border-slate-300 px-1 text-xs"
        onChange={e => {
          const v = e.target.value;
          if (v === '__currency') onPick(currencyFormat({ code, ...(cur ? { decimals: cur.decimals, lakh: cur.lakh, negative: cur.negative } : {}) }));
          else if (v === '__accounting') onPick(currencyFormat({ code, accounting: true, ...(cur ? { decimals: cur.decimals, lakh: cur.lakh } : {}) }));
          else if (v === '__more') useUi.getState().open('formatCells');
          else if (v !== '__custom') onPick(v === 'General' ? undefined : v);
        }}>
        {FORMAT_PRESETS.slice(0, 3).map(p => <option key={p.code} value={p.code}>{p.label}</option>)}
        <option value="__currency">Currency</option>
        <option value="__accounting">Accounting</option>
        {FORMAT_PRESETS.slice(3).map(p => <option key={p.code} value={p.code}>{p.label}</option>)}
        {value === '__custom' && <option value="__custom">{describeFormat(nf)}</option>}
        <option value="__more">More formats…</option>
      </select>
      {cur && <CurrencySelect compact value={cur.code} onChange={c => onPick(currencyFormat({ ...cur, code: c, decimals: undefined }))} />}
    </>
  );
}
