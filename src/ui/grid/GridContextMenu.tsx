import { MessageSquare, StickyNote, Scissors, Copy, ClipboardPaste, Trash2, ArrowDownAZ, ArrowDownZA, Filter, Paintbrush, Table2, EyeOff, Eye, Crosshair, Rows, Columns, BarChart3 } from 'lucide-react';
import { askText } from '../ask';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { ContextMenu, type MenuItem } from '../common';
import { copyToSystem, pasteFromSystem } from './clipboard';
import { currentRegion } from '../../engine/workbook';
import { insertChart } from './SheetCharts';
import { formatValue } from '../../engine/format';
import { getStyle } from '../../engine/workbook';

export function GridContextMenu({ x, y, area, onClose, onComment }: { x: number; y: number; area: 'cell' | 'col' | 'row'; onClose: () => void; onComment?: (compose: boolean) => void }) {
  const s = useStore.getState();
  const sheet = s.wb.sheets.find(q => q.id === s.activeSheetId)!;
  const rg = s.selectedRange();
  const nRows = rg.r2 - rg.r1 + 1, nCols = rg.c2 - rg.c1 + 1;
  const ui = useUi.getState();

  const trace = (kind: 'pre' | 'dep') => {
    const { r1: r, c1: c } = rg;
    const cells = kind === 'pre'
      ? (() => { const p = s.engine.precedentsOf(sheet.id, r, c); const out = [...p.cells]; p.ranges.forEach(x => { for (let rr = x.range.r1; rr <= Math.min(x.range.r2, x.range.r1 + 200); rr++) for (let cc = x.range.c1; cc <= Math.min(x.range.c2, x.range.c1 + 50); cc++) out.push({ sid: x.sid, r: rr, c: cc }); }); return out; })()
      : s.engine.dependentsOf(sheet.id, r, c);
    ui.setTrace(cells.length ? cells : null);
    if (!cells.length) s.toast(kind === 'pre' ? 'This cell has no precedents.' : 'No formulas refer to this cell.', 'info');
  };

  const sortBy = (asc: boolean) => {
    const region = rg.r1 === rg.r2 && rg.c1 === rg.c2 ? currentRegion(sheet, rg.r1, rg.c1) : rg;
    const t = s.wb.tables.find(t => t.sheetId === sheet.id && rg.c1 >= t.c1 && rg.c1 <= t.c2 && rg.r1 > t.headerRow && rg.r1 <= t.endRow);
    if (t) { s.sort({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, [{ col: rg.c1, asc }], true); return; }
    const first = sheet.rows[region.r1]?.[rg.c1];
    const hasHeader = typeof first === 'string' && region.r2 > region.r1 && typeof sheet.rows[region.r1 + 1]?.[rg.c1] !== 'string';
    s.sort(region, [{ col: rg.c1, asc }], hasHeader);
  };

  const filterByValue = () => {
    const v = s.engine.getValue(sheet.id, rg.r1, rg.c1);
    const text = formatValue(v, getStyle(sheet, rg.r1, rg.c1)?.nf).text;
    if (!sheet.filter) s.toggleFilter();
    s.setFilterCriterion(rg.c1, { kind: 'values', values: [text] });
  };

  const common: MenuItem[] = [
    { label: 'Cut', icon: <Scissors className="h-4 w-4" />, shortcut: 'Ctrl+X', onClick: () => copyToSystem(true) },
    { label: 'Copy', icon: <Copy className="h-4 w-4" />, shortcut: 'Ctrl+C', onClick: () => copyToSystem(false) },
    { label: 'Paste', icon: <ClipboardPaste className="h-4 w-4" />, shortcut: 'Ctrl+V', onClick: () => pasteFromSystem('all') },
    {
      label: 'Paste special', submenu: [
        { label: 'Values', onClick: () => pasteFromSystem('values'), disabled: !s.clipboard },
        { label: 'Formulas', onClick: () => pasteFromSystem('formulas'), disabled: !s.clipboard },
        { label: 'Formats', onClick: () => pasteFromSystem('formats'), disabled: !s.clipboard },
        { label: 'Transpose', onClick: () => pasteFromSystem('transpose'), disabled: !s.clipboard },
        { label: 'Paste link', onClick: () => { const t = s.selectedRange(); if (s.clipboard) s.pasteSpecial({ r: t.r1, c: t.c1 }, s.clipboard, { what: 'all', op: 'none', skipBlanks: false, transpose: false, link: true }); }, disabled: !s.clipboard },
        { divider: true },
        { label: 'Paste special…', shortcut: 'Ctrl+Alt+V', onClick: () => ui.open('pasteSpecial') },
      ],
    },
    { divider: true },
  ];

  let items: MenuItem[];
  if (area === 'col') {
    items = [
      ...common,
      { label: `Insert ${nCols} column${nCols > 1 ? 's' : ''} left`, icon: <Columns className="h-4 w-4" />, onClick: () => s.insertCols(rg.c1, nCols) },
      { label: `Insert ${nCols} column${nCols > 1 ? 's' : ''} right`, onClick: () => s.insertCols(rg.c2 + 1, nCols) },
      { label: `Delete column${nCols > 1 ? 's' : ''}`, icon: <Trash2 className="h-4 w-4" />, onClick: () => s.deleteCols(rg.c1, nCols), danger: true },
      { label: 'Clear contents', onClick: () => s.clearRange(sheet.id, rg, 'contents') },
      { divider: true },
      { label: 'Sort sheet A to Z by this column', icon: <ArrowDownAZ className="h-4 w-4" />, onClick: () => sortBy(true) },
      { label: 'Sort sheet Z to A by this column', icon: <ArrowDownZA className="h-4 w-4" />, onClick: () => sortBy(false) },
      { divider: true },
      { label: 'Hide', icon: <EyeOff className="h-4 w-4" />, onClick: () => s.hideCols(Array.from({ length: nCols }, (_, i) => rg.c1 + i), true) },
      { label: 'Unhide', icon: <Eye className="h-4 w-4" />, onClick: () => s.hideCols(Array.from({ length: nCols + 2 }, (_, i) => Math.max(0, rg.c1 - 1) + i), false) },
      { label: 'Column width…', onClick: async () => { const w = await askText('Column width (pixels)', String(sheet.colWidths[rg.c1] ?? 100)); if (w && +w > 0) s.setColWidth(sheet.id, Array.from({ length: nCols }, (_, i) => rg.c1 + i), +w); } },
    ];
  } else if (area === 'row') {
    items = [
      ...common,
      { label: `Insert ${nRows} row${nRows > 1 ? 's' : ''} above`, icon: <Rows className="h-4 w-4" />, onClick: () => s.insertRows(rg.r1, nRows) },
      { label: `Insert ${nRows} row${nRows > 1 ? 's' : ''} below`, onClick: () => s.insertRows(rg.r2 + 1, nRows) },
      { label: `Delete row${nRows > 1 ? 's' : ''}`, icon: <Trash2 className="h-4 w-4" />, onClick: () => s.deleteRows(rg.r1, nRows), danger: true },
      { label: 'Clear contents', onClick: () => s.clearRange(sheet.id, rg, 'contents') },
      { divider: true },
      { label: 'Hide', icon: <EyeOff className="h-4 w-4" />, onClick: () => s.hideRows(Array.from({ length: nRows }, (_, i) => rg.r1 + i), true) },
      { label: 'Unhide', icon: <Eye className="h-4 w-4" />, onClick: () => s.hideRows(Array.from({ length: nRows + 2 }, (_, i) => Math.max(0, rg.r1 - 1) + i), false) },
      { label: 'Row height…', onClick: async () => { const h = await askText('Row height (pixels)', String(sheet.rowHeights[rg.r1] ?? 24)); if (h && +h > 0) s.setRowHeight(sheet.id, Array.from({ length: nRows }, (_, i) => rg.r1 + i), +h); } },
    ];
  } else {
    items = [
      ...common,
      {
        label: 'Insert', icon: <Rows className="h-4 w-4" />, submenu: [
          { label: `Row${nRows > 1 ? 's' : ''} above`, onClick: () => s.insertRows(rg.r1, nRows) },
          { label: `Row${nRows > 1 ? 's' : ''} below`, onClick: () => s.insertRows(rg.r2 + 1, nRows) },
          { label: `Column${nCols > 1 ? 's' : ''} left`, onClick: () => s.insertCols(rg.c1, nCols) },
          { label: `Column${nCols > 1 ? 's' : ''} right`, onClick: () => s.insertCols(rg.c2 + 1, nCols) },
        ],
      },
      {
        label: 'Delete', icon: <Trash2 className="h-4 w-4" />, submenu: [
          { label: `Entire row${nRows > 1 ? 's' : ''}`, onClick: () => s.deleteRows(rg.r1, nRows) },
          { label: `Entire column${nCols > 1 ? 's' : ''}`, onClick: () => s.deleteCols(rg.c1, nCols) },
        ],
      },
      {
        label: 'Fill', submenu: [
          { label: 'Down', shortcut: 'Ctrl+D', onClick: () => s.fill('down') },
          { label: 'Right', shortcut: 'Ctrl+R', onClick: () => s.fill('right') },
          { label: 'Flash fill', shortcut: 'Ctrl+E', onClick: () => { const n = s.flashFill(sheet.id, rg.r1, rg.c1); s.toast(n ? `Flash Fill filled ${n} cells.` : 'Type one or two examples next to your data, select the next empty cell and try again.', n ? 'success' : 'info'); } },
        ],
      },
      {
        label: 'Clear', submenu: [
          { label: 'Contents', shortcut: 'Del', onClick: () => s.clearRange(sheet.id, rg, 'contents') },
          { label: 'Formats', onClick: () => s.clearRange(sheet.id, rg, 'formats') },
          { label: 'Notes and comments', onClick: () => s.clearRange(sheet.id, rg, 'notes') },
          { label: 'All', onClick: () => s.clearRange(sheet.id, rg, 'all') },
        ],
      },
      { divider: true },
      { label: 'Sort A to Z', icon: <ArrowDownAZ className="h-4 w-4" />, onClick: () => sortBy(true) },
      { label: 'Sort Z to A', icon: <ArrowDownZA className="h-4 w-4" />, onClick: () => sortBy(false) },
      { label: "Filter by this cell's value", icon: <Filter className="h-4 w-4" />, onClick: filterByValue },
      { divider: true },
      { label: 'Format cells…', icon: <Paintbrush className="h-4 w-4" />, shortcut: 'Ctrl+1', onClick: () => ui.open('formatCells') },
      { label: 'Insert chart', icon: <BarChart3 className="h-4 w-4" />, onClick: () => insertChart('recommended') },
      { label: 'Create table…', icon: <Table2 className="h-4 w-4" />, shortcut: 'Ctrl+T', onClick: () => ui.open('createTable') },
      sheet.comments?.[`${rg.r1}:${rg.c1}`]
        ? { label: 'Comment', icon: <MessageSquare className="h-4 w-4" />, submenu: [
          { label: 'Reply…', onClick: () => onComment?.(false) },
          { label: sheet.comments[`${rg.r1}:${rg.c1}`].resolved ? 'Reopen' : 'Resolve', onClick: () => s.resolveComment(sheet.id, rg.r1, rg.c1, !sheet.comments![`${rg.r1}:${rg.c1}`].resolved) },
          { label: 'Delete comment', danger: true, onClick: () => s.deleteComment(sheet.id, rg.r1, rg.c1) },
        ] }
        : { label: 'New comment', icon: <MessageSquare className="h-4 w-4" />, shortcut: 'Ctrl+Alt+M', onClick: () => onComment?.(true) },
      { label: sheet.notes?.[`${rg.r1}:${rg.c1}`] ? 'Edit note…' : 'New note…', icon: <StickyNote className="h-4 w-4" />, shortcut: 'Shift+F2', onClick: () => ui.open('note') },
      { label: sheet.links?.[`${rg.r1}:${rg.c1}`] ? 'Edit link…' : 'Link…', shortcut: 'Ctrl+K', onClick: () => ui.open('link') },
      { label: 'Data validation…', onClick: () => ui.open('dataValidation') },
      { label: 'Explain this formula', onClick: () => ui.open('explain') },
      { label: 'Trace precedents', icon: <Crosshair className="h-4 w-4" />, onClick: () => trace('pre') },
      { label: 'Trace dependents', onClick: () => trace('dep') },
    ];
  }
  return <ContextMenu x={x} y={y} items={items} onClose={onClose} />;
}
