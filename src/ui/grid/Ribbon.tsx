import { useState, type ReactNode } from 'react';
import { askConfirm } from '../ask';
import {
  ClipboardPaste, Scissors, Copy, Paintbrush, Bold, Italic, Underline, Strikethrough, PaintBucket, Baseline, AlignLeft, AlignCenter, AlignRight,
  AlignVerticalJustifyStart, AlignVerticalJustifyCenter, AlignVerticalJustifyEnd, WrapText, Merge, Percent, Sigma, ArrowDownAZ, ArrowDownZA, Filter, FilterX,
  Search, Table2, LayoutGrid, BarChart3, FunctionSquare, Snowflake, Grid3x3, Eraser, Rows, Columns, Trash2, Crosshair, Target, Split, CopyPlus,
  Database, Link2, Calculator, ZoomIn, ZoomOut, Square, Replace, Upload, Settings2, TableProperties, Eye, ListFilter,
  StickyNote, Tag, Sparkles, Layers, ListChecks, Lock, Unlock, History, Code2, Circle, Play, Printer, RectangleHorizontal, RectangleVertical, Crop, Expand, Heading,
  Globe, ArrowRightLeft, RefreshCw, MessageSquare, Rocket, Stethoscope, Lightbulb, Wand2,
} from 'lucide-react';
import { autopilot } from '../insights/Automation';
import { defaultPageSetup } from './SheetPrint';
import { rangeToA1 } from '../../engine/address';
import type { PageSetup } from '../../engine/types';
import { runMacro } from '../../macros/runtime';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { IconBtn, Menu, MenuTrigger, ColorButton, cx, type MenuItem } from '../common';
import { FORMAT_PRESETS, adjustDecimals, describeFormat } from '../../engine/format';
import { currencyFormat, parseCurrencyFormat, defaultCurrencyCode } from '../../engine/currency';
import { CurrencySelect } from './CurrencyPicker';
import { getStyle, currentRegion } from '../../engine/workbook';
import { copyToSystem, pasteFromSystem } from './clipboard';
import { SCALE_PRESETS, HIGHLIGHT_STYLES } from './condFormat';
import { FUNCTION_CATEGORIES, FUNCTION_HELP } from '../../engine/formula/help';
import { useEdit } from './edit';
import { TABLE_THEME_NAMES } from './Grid';
import type { CellStyle, CondOp, Range } from '../../engine/types';
import { quickChartFromSelection } from '../report/quick';
import { insertChart } from './SheetCharts';
import { CHART_TYPES, CHART_FAMILIES } from './chartConfig';
import { ChartThumb } from './ChartThumb';
import { importIntoWorkbook } from '../shell/fileActions';

type Tab = 'Auto' | 'Home' | 'Insert' | 'Page Layout' | 'Formulas' | 'Data' | 'Review' | 'View' | 'Developer';

const FONTS = ['Inter', 'Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Verdana'];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48];

function Group({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="flex shrink-0 flex-col items-center border-r border-slate-200 px-2 last:border-r-0">
      <div className="flex h-[30px] items-center gap-0.5">{children}</div>
      <div className="mt-1.5 text-[10px] leading-3 text-slate-400">{label}</div>
    </div>
  );
}

export function Ribbon() {
  const [tab, setTab] = useState<Tab>('Home');
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId) ?? s.wb.sheets[0]);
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

  const cellStyles: { label: string; style: CellStyle }[] = [
    { label: 'Normal', style: {} },
    { label: 'Good', style: { bg: '#c6efce', fc: '#006100' } },
    { label: 'Bad', style: { bg: '#ffc7ce', fc: '#9c0006' } },
    { label: 'Neutral', style: { bg: '#ffeb9c', fc: '#9c5700' } },
    { label: 'Title', style: { b: true, fs: 18, fc: '#1f3864' } },
    { label: 'Heading 1', style: { b: true, fs: 15, fc: '#1f3864', bd: { b: '#4472c4' } } },
    { label: 'Heading 2', style: { b: true, fs: 13, fc: '#1f3864', bd: { b: '#a9c4eb' } } },
    { label: 'Total', style: { b: true, bd: { t: '#4472c4', b: '#4472c4' } } },
    { label: 'Input', style: { bg: '#ffcc99', fc: '#3f3f76', bd: { t: '#7f7f7f', b: '#7f7f7f', l: '#7f7f7f', r: '#7f7f7f' } } },
    { label: 'Note', style: { bg: '#ffffcc', bd: { t: '#b2b2b2', b: '#b2b2b2', l: '#b2b2b2', r: '#b2b2b2' } } },
    { label: 'Currency', style: { nf: currencyFormat({ code: defaultCurrencyCode(s().wb.settings) }) } },
    { label: 'Percent', style: { nf: '0%' } },
  ];

  const borderItems: MenuItem[] = [
    { label: 'All borders', onClick: () => set({ bd: { t: '#000000', r: '#000000', b: '#000000', l: '#000000' } }) },
    { label: 'Outside borders', onClick: () => outside() },
    { label: 'Bottom border', onClick: () => s().styleSelection(prev => ({ bd: { ...(prev?.bd || {}), b: '#000000' } })) },
    { label: 'Top border', onClick: () => s().styleSelection(prev => ({ bd: { ...(prev?.bd || {}), t: '#000000' } })) },
    { label: 'Left border', onClick: () => s().styleSelection(prev => ({ bd: { ...(prev?.bd || {}), l: '#000000' } })) },
    { label: 'Right border', onClick: () => s().styleSelection(prev => ({ bd: { ...(prev?.bd || {}), r: '#000000' } })) },
    { label: 'Thick bottom (double)', onClick: () => s().styleSelection(prev => ({ bd: { ...(prev?.bd || {}), b: '#111827' }, b: prev?.b })) },
    { divider: true },
    { label: 'No border', onClick: () => set({ bd: undefined }) },
  ];
  const outside = () => {
    const rg = range();
    const sid = sheet.id;
    s().updateSheet(sid, sh => {
      const styles = { ...sh.styles };
      const put = (r: number, c: number, side: 't' | 'b' | 'l' | 'r') => {
        const k = `${r}:${c}`; const cur = styles[k] ?? sh.colStyles[c] ?? {};
        styles[k] = { ...cur, bd: { ...(cur.bd || {}), [side]: '#000000' } };
      };
      const r2 = Math.min(rg.r2, rg.r1 + 5000);
      for (let c = rg.c1; c <= rg.c2; c++) { put(rg.r1, c, 't'); put(r2, c, 'b'); }
      for (let r = rg.r1; r <= r2; r++) { put(r, rg.c1, 'l'); put(r, rg.c2, 'r'); }
      return { ...sh, styles };
    }, 'Borders');
  };

  const tabs: Tab[] = ['Auto', 'Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View', 'Developer'];
  const ps = { ...defaultPageSetup(), ...sheet.pageSetup };
  const setPage = (patch: Partial<PageSetup>, label = 'Page setup') => s().updateSheet(sheet.id, x => ({ ...x, pageSetup: { ...x.pageSetup, ...patch } }), label);

  return (
    <div className="shrink-0 border-b border-slate-200 bg-slate-50">
      <div className="no-scrollbar flex items-center gap-1 overflow-x-auto px-2 pt-1">
        {tabs.map(t => (
          <button type="button" key={t} onClick={() => setTab(t)}
            className={cx('shrink-0 whitespace-nowrap rounded-t-md px-3 py-1 text-[13px]', tab === t ? 'bg-white font-semibold text-blue-700 shadow-[0_-1px_0_#e2e8f0,1px_0_0_#e2e8f0,-1px_0_0_#e2e8f0]' : 'text-slate-600 hover:bg-slate-200/60')}>
            {t === 'Auto' ? <span className="flex items-center gap-1"><Sparkles className="h-3.5 w-3.5 text-violet-600" />Auto</span> : t}
          </button>
        ))}
      </div>
      <div className="flex min-h-[48px] items-stretch overflow-x-auto bg-white px-1 py-1">
        {tab === 'Auto' && (
          <>
            <Group label="One click">
              <AutoTile icon={<Rocket className="h-4 w-4" />} tone="violet" label="Do everything" title="Autopilot: clean the data, build dashboards and show what stands out" onClick={() => { void autopilot(); }} />
            </Group>
            <Group label="This sheet">
              <AutoTile icon={<Sparkles className="h-4 w-4" />} tone="violet" label="Auto-format" title="Title, bold centred headings, alignment by column, number formats, readable colours, frozen heading, fitted widths" onClick={() => { const ch = s().autoFormat(); s().toast(ch.length ? `Auto-format: ${ch.join(', ')}.` : 'This sheet is already tidy.', ch.length ? 'success' : 'info'); }} />
              <AutoTile icon={<Stethoscope className="h-4 w-4" />} tone="emerald" label="Clean data" title="Data Doctor: find and fix spaces, text numbers, text dates, spelling variants, duplicates and empty rows" onClick={() => ui.open('doctor')} />
            </Group>
            <Group label="Understand">
              <AutoTile icon={<Lightbulb className="h-4 w-4" />} tone="amber" label="Insights" title="What the data says: overdue items, where averages are worst, shares, unusual records, trends" onClick={() => ui.open('insights')} />
              <AutoTile icon={<Wand2 className="h-4 w-4" />} tone="blue" label="Dashboards" title="Ready-made dashboards built from what the data means" onClick={() => ui.open('recommend')} />
              <AutoTile icon={<LayoutGrid className="h-4 w-4" />} tone="blue" label="Pivot tables" title="Build the pivot tables this data calls for" onClick={() => { const n = s().autoPivots(); s().toast(n ? `Built ${n} pivot table${n > 1 ? 's' : ''}. Pick one on the left.` : 'The suggested pivot tables are already here.', n ? 'success' : 'info'); }} />
              <AutoTile icon={<BarChart3 className="h-4 w-4" />} tone="blue" label="Chart" title="Chart the selected cells (or the table around the cursor)" onClick={() => quickChartFromSelection()} />
            </Group>
            <Group label="Language Commands">
              <AutoTile icon={<MessageSquare className="h-4 w-4" />} tone="slate" label="Ask a question" title="e.g. average aging by practice, how many critical requisitions in Pune" onClick={() => ui.open('ask')} />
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
              <IconBtn label="Bold (Ctrl+B)" active={st.b} onClick={() => set({ b: !st.b || undefined })}><Bold className="h-4 w-4" /></IconBtn>
              <IconBtn label="Italic (Ctrl+I)" active={st.i} onClick={() => set({ i: !st.i || undefined })}><Italic className="h-4 w-4" /></IconBtn>
              <IconBtn label="Underline (Ctrl+U)" active={st.u} onClick={() => set({ u: !st.u || undefined })}><Underline className="h-4 w-4" /></IconBtn>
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
                { header: 'Top / bottom' },
                { label: 'Top 10 items', onClick: () => addRule('top10', HIGHLIGHT_STYLES[2].style, '10') },
                { label: 'Above average', onClick: () => addRule('aboveAvg', HIGHLIGHT_STYLES[2].style) },
                { label: 'Below average', onClick: () => addRule('belowAvg') },
                { divider: true },
                { label: 'Data bars', submenu: ['#638ec6', '#63be7b', '#ffb628', '#f8696b', '#8e44ad'].map(color => ({ label: color, icon: <span className="block h-3 w-4 rounded-sm" style={{ background: color }} />, onClick: () => s().addCondFormat({ kind: 'bar', range: range(), color }) })) },
                { label: 'Colour scales', submenu: SCALE_PRESETS.map(p => ({ label: p.label, onClick: () => s().addCondFormat({ kind: 'scale', range: range(), min: p.min, mid: p.mid, max: p.max }) })) },
                { label: 'More rules…', onClick: () => ui.open('condFormat') },
                { divider: true },
                { label: 'Clear rules from selection', onClick: () => s().removeCondFormats(range()) },
                { label: 'Clear rules from sheet', onClick: () => s().removeCondFormats(null) },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="As table" icon={<Table2 className="h-4 w-4" />} />} items={TABLE_THEME_NAMES.map(n => ({ label: n[0].toUpperCase() + n.slice(1), onClick: () => formatAsTable(n) }))} />
              <RibbonBig icon={<Sparkles className="h-4 w-4 text-violet-600" />} label="Auto-format" title="Auto-format: remove empty rows/columns on top, style and freeze the header, number formats, fit widths" onClick={() => { const ch = s().autoFormat(); s().toast(ch.length ? `Auto-format: ${ch.join(', ')}.` : 'This sheet is already tidy.', ch.length ? 'success' : 'info'); }} />
              <Menu trigger={o => <MenuTrigger open={o} label="Cell styles" />} items={cellStyles.map(c => ({ label: c.label, onClick: () => { if (!Object.keys(c.style).length) s().clearRange(sheet.id, range(), 'formats'); else set(c.style); } }))} />
            </Group>
            <Group label="Cells">
              <Menu trigger={o => <MenuTrigger open={o} label="Insert" icon={<Rows className="h-4 w-4" />} compact />} items={[
                { label: 'Insert rows above', onClick: () => { const r = range(); s().insertRows(r.r1, r.r2 - r.r1 + 1); } },
                { label: 'Insert columns left', onClick: () => { const r = range(); s().insertCols(r.c1, r.c2 - r.c1 + 1); } },
                { label: 'Insert sheet', onClick: () => s().addSheet() },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Delete" icon={<Trash2 className="h-4 w-4" />} compact />} items={[
                { label: 'Delete rows', onClick: () => { const r = range(); s().deleteRows(r.r1, r.r2 - r.r1 + 1); } },
                { label: 'Delete columns', onClick: () => { const r = range(); s().deleteCols(r.c1, r.c2 - r.c1 + 1); } },
                { label: 'Delete sheet', danger: true, onClick: async () => { if (await askConfirm(`Delete sheet "${sheet.name}"?`)) s().deleteSheet(sheet.id); } },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Format" icon={<Settings2 className="h-4 w-4" />} compact />} items={[
                { label: 'Format cells…', shortcut: 'Ctrl+1', onClick: () => ui.open('formatCells') },
                { label: 'Hide rows', onClick: () => { const r = range(); s().hideRows(Array.from({ length: r.r2 - r.r1 + 1 }, (_, i) => r.r1 + i), true); } },
                { label: 'Hide columns', onClick: () => { const r = range(); s().hideCols(Array.from({ length: r.c2 - r.c1 + 1 }, (_, i) => r.c1 + i), true); } },
                { label: 'Unhide all rows', onClick: () => s().updateSheet(sheet.id, x => ({ ...x, hiddenRows: {} }), 'Unhide rows') },
                { label: 'Unhide all columns', onClick: () => s().updateSheet(sheet.id, x => ({ ...x, hiddenCols: {} }), 'Unhide columns') },
              ]} />
            </Group>
            <Group label="Editing">
              <Menu trigger={o => <MenuTrigger open={o} label="AutoSum" icon={<Sigma className="h-4 w-4" />} compact />} items={[
                { label: 'Sum', shortcut: 'Alt+=', onClick: () => window.dispatchEvent(new CustomEvent('meebi:autosum')) },
                ...['AVERAGE', 'COUNT', 'MAX', 'MIN'].map(f => ({ label: f[0] + f.slice(1).toLowerCase(), onClick: () => window.dispatchEvent(new CustomEvent('meebi:autosum', { detail: f })) })),
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Fill" icon={<CopyPlus className="h-4 w-4" />} compact />} items={[
                { label: 'Fill down', shortcut: 'Ctrl+D', onClick: () => s().fill('down') },
                { label: 'Fill right', shortcut: 'Ctrl+R', onClick: () => s().fill('right') },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Clear" icon={<Eraser className="h-4 w-4" />} compact />} items={[
                { label: 'Clear all', onClick: () => s().clearRange(sheet.id, range(), 'all') },
                { label: 'Clear formats', onClick: () => s().clearRange(sheet.id, range(), 'formats') },
                { label: 'Clear contents', shortcut: 'Del', onClick: () => s().clearRange(sheet.id, range(), 'contents') },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Sort & Filter" icon={<Filter className="h-4 w-4" />} compact />} items={[
                { label: 'Sort A → Z', icon: <ArrowDownAZ className="h-4 w-4" />, onClick: () => ui.open('sort', { asc: true, quick: true }) },
                { label: 'Sort Z → A', icon: <ArrowDownZA className="h-4 w-4" />, onClick: () => ui.open('sort', { asc: false, quick: true }) },
                { label: 'Custom sort…', onClick: () => ui.open('sort') },
                { divider: true },
                { label: sheet.filter ? 'Remove filter' : 'Filter', shortcut: 'Ctrl+Shift+L', onClick: () => s().toggleFilter() },
                { label: 'Clear filters', disabled: !sheet.filter, onClick: () => s().updateSheet(sheet.id, x => (x.filter ? { ...x, filter: { ...x.filter, criteria: {} } } : x), 'Clear filters') },
              ]} />
              <Menu trigger={o => <MenuTrigger open={o} label="Find" icon={<Search className="h-4 w-4" />} compact />} items={[
                { label: 'Find…', shortcut: 'Ctrl+F', onClick: () => ui.open('find') },
                { label: 'Replace…', shortcut: 'Ctrl+H', onClick: () => ui.open('replace') },
                { label: 'Go to…', shortcut: 'Ctrl+G', onClick: () => ui.open('goTo') },
              ]} />
            </Group>
          </>
        )}
        {tab === 'Insert' && (
          <>
            <Group label="Tables">
              <RibbonBig icon={<Table2 className="h-4 w-4" />} label="Table" onClick={() => ui.open('createTable')} />
              <RibbonBig icon={<LayoutGrid className="h-4 w-4" />} label="PivotTable" onClick={() => insertPivot()} />
            </Group>
            <Group label="Links & notes">
              <RibbonBig icon={<Link2 className="h-4 w-4" />} label="Link" onClick={() => ui.open('link')} />
              <RibbonBig icon={<StickyNote className="h-4 w-4" />} label="Note" onClick={() => ui.open('note')} />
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
            <Group label="Functions">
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
            </Group>
          </>
        )}
        {tab === 'Formulas' && (
          <>
            <Group label="Function library">
              <RibbonBig icon={<FunctionSquare className="h-4 w-4" />} label="Insert" onClick={() => ui.open('insertFunction')} />
              <RibbonBig icon={<Sigma className="h-4 w-4" />} label="AutoSum" onClick={() => window.dispatchEvent(new CustomEvent('meebi:autosum'))} />
              {FUNCTION_CATEGORIES.map(cat => (
                <Menu key={cat} trigger={o => <MenuTrigger open={o} label={cat} />} items={Object.values(FUNCTION_HELP).filter(f => f.cat === cat).map(f => ({ label: f.name, onClick: () => insertFn(f.name) }))} />
              ))}
            </Group>
            <Group label="Defined names">
              <RibbonBig icon={<Tag className="h-4 w-4" />} label="Name manager" onClick={() => ui.open('nameManager')} />
            </Group>
            <Group label="Auditing">
              <RibbonBig icon={<Sparkles className="h-4 w-4" />} label="Explain formula" onClick={() => ui.open('explain')} />
              <RibbonBig icon={<Crosshair className="h-4 w-4" />} label="Precedents" onClick={() => trace('pre')} />
              <RibbonBig icon={<Crosshair className="h-4 w-4" />} label="Dependents" onClick={() => trace('dep')} />
              <RibbonBig icon={<Eraser className="h-4 w-4" />} label="Remove arrows" onClick={() => ui.setTrace(null)} />
              <RibbonBig icon={<Eye className="h-4 w-4" />} label="Show formulas" active={ui.showFormulas} onClick={() => ui.setShowFormulas(!ui.showFormulas)} />
            </Group>
            <Group label="Calculation">
              <RibbonBig icon={<Calculator className="h-4 w-4" />} label="Calculate now" onClick={() => { const { engine, wb } = s(); engine.fullRecalc(wb); useStore.setState({ gen: engine.generation }); s().toast('Workbook recalculated.', 'success'); }} />
            </Group>
          </>
        )}
        {tab === 'Data' && (
          <>
            <Group label="Get data">
              <RibbonBig icon={<Upload className="h-4 w-4" />} label="Import file" onClick={() => importIntoWorkbook()} />
              <RibbonBig icon={<Globe className="h-4 w-4" />} label="From web" title="Load a table from a link (Google Sheets, CSV, JSON API) and keep it refreshed" onClick={() => ui.open('web')} />
            </Group>
            <Group label="Sort & filter">
              <IconBtn label="Sort A → Z" onClick={() => ui.open('sort', { asc: true, quick: true })}><ArrowDownAZ className="h-4 w-4" /></IconBtn>
              <IconBtn label="Sort Z → A" onClick={() => ui.open('sort', { asc: false, quick: true })}><ArrowDownZA className="h-4 w-4" /></IconBtn>
              <RibbonBig icon={<ListFilter className="h-4 w-4" />} label="Sort…" onClick={() => ui.open('sort')} />
              <RibbonBig icon={<Filter className="h-4 w-4" />} label="Filter" active={!!sheet.filter} onClick={() => s().toggleFilter()} />
              <RibbonBig icon={<FilterX className="h-4 w-4" />} label="Clear" title="Clear filters" disabled={!sheet.filter || !Object.keys(sheet.filter.criteria).length} onClick={() => s().updateSheet(sheet.id, x => (x.filter ? { ...x, filter: { ...x.filter, criteria: {} } } : x), 'Clear filters')} />
            </Group>
            <Group label="Data tools">
              <RibbonBig icon={<Sparkles className="h-4 w-4" />} label="Flash fill" onClick={() => { const a = s().selectedRange(); const n = s().flashFill(sheet.id, a.r1, a.c1); s().toast(n ? `Flash Fill filled ${n} cells.` : 'Type one or two examples next to your data, select the next empty cell and try again.', n ? 'success' : 'info'); }} />
              <RibbonBig icon={<ListChecks className="h-4 w-4" />} label="Validation" onClick={() => ui.open('dataValidation')} />
              <RibbonBig icon={<Layers className="h-4 w-4" />} label="Transform data" onClick={() => ui.open('powerQuery')} />
              <RibbonBig icon={<Split className="h-4 w-4" />} label="Text to columns" onClick={() => ui.open('textToColumns')} />
              <RibbonBig icon={<CopyPlus className="h-4 w-4" />} label="Remove duplicates" onClick={() => ui.open('removeDuplicates')} />
              <RibbonBig icon={<Target className="h-4 w-4" />} label="Goal seek" onClick={() => ui.open('goalSeek')} />
            </Group>
            <Group label="Currency">
              <RibbonBig icon={<ArrowRightLeft className="h-4 w-4" />} label="Exchange rates" title="Convert currencies, see and type rates, insert FXCONVERT formulas" onClick={() => ui.open('fx')} />
              <RibbonBig icon={<RefreshCw className="h-4 w-4" />} label="Refresh rates" title={s().wb.fx ? `Rates as of ${new Date(s().wb.fx!.at).toLocaleString()}. Click to download the latest.` : 'Download current exchange rates (only when you click)'} onClick={() => { void s().refreshFxRates(); }} />
            </Group>
            <Group label="Data model">
              <RibbonBig icon={<TableProperties className="h-4 w-4" />} label="Create table" onClick={() => ui.open('createTable')} />
              <RibbonBig icon={<Link2 className="h-4 w-4" />} label="Relationships" onClick={() => s().setView('data')} />
              <RibbonBig icon={<Database className="h-4 w-4" />} label="Measures" onClick={() => s().setView('data')} />
            </Group>
          </>
        )}
        {tab === 'Review' && (
          <>
            <Group label="Notes">
              <RibbonBig icon={<StickyNote className="h-4 w-4" />} label="New / edit note" onClick={() => ui.open('note')} />
              <RibbonBig icon={<Trash2 className="h-4 w-4" />} label="Delete note" onClick={() => s().setNote(sheet.id, anchor.r, anchor.c, null)} />
            </Group>
            <Group label="Protect">
              <RibbonBig icon={sheet.protected ? <Unlock className="h-4 w-4" /> : <Lock className="h-4 w-4" />} label={sheet.protected ? 'Unprotect sheet' : 'Protect sheet'} active={sheet.protected} onClick={() => ui.open('protect')} />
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
              <RibbonBig icon={<MessageSquare className="h-4 w-4 text-violet-600" />} label="Macro in English" title="Describe the steps in plain English, e.g. filter Name is Raju and copy the rows to a new sheet" onClick={() => ui.open('macros', { english: '' })} />
              {useStore.getState().recording
                ? <RibbonBig icon={<Square className="h-4 w-4 text-red-600" />} label="Stop recording" onClick={() => { const lines = s().stopRecording(); ui.open('macros', { code: `// Recorded ${new Date().toLocaleString()}\n` + (lines ?? []).join('\n') }); }} />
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
            <Group label="Window">
              <Menu trigger={o => <MenuTrigger open={o} label="Freeze panes" icon={<Snowflake className="h-4 w-4" />} />} items={[
                { label: 'Freeze panes at selection', onClick: () => s().setFreeze(anchor.r, anchor.c) },
                { label: 'Freeze top row', onClick: () => s().setFreeze(1, 0) },
                { label: 'Freeze first column', onClick: () => s().setFreeze(0, 1) },
                { label: 'Unfreeze panes', disabled: !sheet.freeze.rows && !sheet.freeze.cols, onClick: () => s().setFreeze(0, 0) },
              ]} />
            </Group>
            <Group label="Show">
              <RibbonBig icon={<Grid3x3 className="h-4 w-4" />} label="Gridlines" active={sheet.showGridlines !== false} onClick={() => s().updateSheet(sheet.id, x => ({ ...x, showGridlines: x.showGridlines === false }), 'Gridlines')} />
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

  function trace(kind: 'pre' | 'dep') {
    const { engine } = s();
    const cells = kind === 'pre'
      ? (() => { const p = engine.precedentsOf(sheet.id, anchor.r, anchor.c); const out = [...p.cells]; p.ranges.forEach(x => { for (let rr = x.range.r1; rr <= Math.min(x.range.r2, x.range.r1 + 200); rr++) for (let cc = x.range.c1; cc <= Math.min(x.range.c2, x.range.c1 + 50); cc++) out.push({ sid: x.sid, r: rr, c: cc }); }); return out; })()
      : engine.dependentsOf(sheet.id, anchor.r, anchor.c);
    ui.setTrace(cells.length ? cells : null);
    if (!cells.length) s().toast(kind === 'pre' ? 'The active cell has no precedents.' : 'No formulas refer to the active cell.', 'info');
  }

  function insertPivot() {
    const rg = range();
    const t = s().wb.tables.find(t => t.sheetId === sheet.id && rg.r1 >= t.headerRow && rg.r1 <= t.endRow && rg.c1 >= t.c1 && rg.c1 <= t.c2) ?? s().wb.tables[0];
    if (!t) {
      const region = currentRegion(sheet, rg.r1, rg.c1);
      const created = region.r2 > region.r1 ? s().createTable(sheet.id, region) : null;
      if (!created) { s().toast('Select a cell inside your data first (a header row plus data rows).', 'error'); return; }
      s().addPivot(created.id);
      return;
    }
    s().addPivot(t.id);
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
    <button type="button" onClick={onClick} title={title ?? label}
      className={cx('mx-0.5 flex h-[30px] shrink-0 items-center gap-1.5 whitespace-nowrap rounded-md px-2.5 text-xs font-medium ring-1 transition-colors', TILE_TONE[tone])}>
      {icon}<span>{label}</span>
    </button>
  );
}

function RibbonBig({ icon, label, onClick, active, disabled, title }: { icon: ReactNode; label: string; onClick: () => void; active?: boolean; disabled?: boolean; title?: string }) {
  return (
    <button type="button" onClick={onClick} title={title ?? label} disabled={disabled} aria-pressed={active}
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
