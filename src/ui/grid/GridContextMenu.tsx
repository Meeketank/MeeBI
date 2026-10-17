import { MessageSquare, StickyNote, Scissors, Copy, ClipboardPaste, Trash2, ArrowDownAZ, ArrowDownZA, Filter, Paintbrush, Table2, EyeOff, Eye, Crosshair, Rows, Columns, BarChart3, Snowflake, Calculator } from 'lucide-react';
import { askText } from '../ask';
import { useStore } from '../../store/store';
import { isError } from '../../engine/types';
import { useUi } from '../../store/ui';
import { ContextMenu, type MenuItem } from '../common';
import { copyToSystem, pasteFromSystem } from './clipboard';
import { currentRegion } from '../../engine/workbook';
import { insertChart } from './SheetCharts';
import { trace as traceArrows } from './actions';
import { formatValue } from '../../engine/format';
import { getStyle } from '../../engine/workbook';
import { colToLetters, cellKey } from '../../engine/address';
import { pivotAt, pivotBlock } from '../../engine/pivotLayout';
import { askConfirm } from '../ask';

export function GridContextMenu({ x, y, area, onClose, onComment }: { x: number; y: number; area: 'cell' | 'col' | 'row'; onClose: () => void; onComment?: (compose: boolean) => void }) {
  return <ContextMenu x={x} y={y} items={gridMenuItems(area, onComment)} onClose={onClose} />;
}

/** The right-click menu of a cell, a column or a row, for the sheet and (with `big`) for a big table, which shares most of it. */
export function gridMenuItems(area: 'cell' | 'col' | 'row', onComment?: (compose: boolean) => void, big?: { filterByValue: () => void }): MenuItem[] {
  const s = useStore.getState();
  const sheet = s.wb.sheets.find(q => q.id === s.activeSheetId)!;
  const rg = s.selectedRange();
  const nRows = rg.r2 - rg.r1 + 1, nCols = rg.c2 - rg.c1 + 1;
  // inside a table (as an imported file's data is), the menu offers the table's own options, as Excel does
  const inTable = s.wb.tables.find(t => t.sheetId === sheet.id && !t.big && rg.c1 >= t.c1 && rg.c1 <= t.c2 && rg.r1 >= t.headerRow && rg.r1 <= t.endRow);
  const ui = useUi.getState();

  const trace = (kind: 'pre' | 'dep') => traceArrows(kind);

  const sortBy = (asc: boolean) => {
    const region = rg.r1 === rg.r2 && rg.c1 === rg.c2 ? currentRegion(sheet, rg.r1, rg.c1) : rg;
    const t = s.wb.tables.find(t => t.sheetId === sheet.id && rg.c1 >= t.c1 && rg.c1 <= t.c2 && rg.r1 > t.headerRow && rg.r1 <= t.endRow);
    if (t) { s.sort({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, [{ col: rg.c1, asc }], true); return; }
    const first = sheet.rows[region.r1]?.[rg.c1];
    const hasHeader = typeof first === 'string' && region.r2 > region.r1 && typeof sheet.rows[region.r1 + 1]?.[rg.c1] !== 'string';
    s.sort(region, [{ col: rg.c1, asc }], hasHeader);
  };

  const filterByValue = () => {
    if (big) { big.filterByValue(); return; }
    const v = s.engine.getValue(sheet.id, rg.r1, rg.c1);
    const text = formatValue(v, getStyle(sheet, rg.r1, rg.c1)?.nf).text;
    if (!sheet.filter) s.toggleFilter();
    s.setFilterCriterion(rg.c1, { kind: 'values', values: [text] });
  };

  // freezing only ever happens from here, the View tab or an English command: never on its own
  const fz = sheet.freeze;
  const pinned = !!sheet.headerBlocks?.length;
  const unfreeze = () => s.updateSheet(sheet.id, sh => ({ ...sh, freeze: { rows: 0, cols: 0 }, headerBlocks: undefined }), 'Unfreeze panes');
  const freeze: MenuItem = {
    label: fz.rows || fz.cols ? 'Freeze or unfreeze' : 'Freeze', icon: <Snowflake className="h-4 w-4" />, submenu: [
      ...(area === 'cell' && (rg.r1 > 0 || rg.c1 > 0) ? [{ label: rg.r1 > 0 && rg.c1 > 0 ? `Freeze rows above and columns left of ${colToLetters(rg.c1)}${rg.r1 + 1}` : rg.r1 > 0 ? `Freeze rows above row ${rg.r1 + 1}` : `Freeze columns left of ${colToLetters(rg.c1)}`, onClick: () => s.setFreeze(rg.r1, rg.c1) }] : []),
      ...(area !== 'col' ? [{ label: rg.r2 === 0 ? 'Freeze top row' : `Freeze rows 1 to ${rg.r2 + 1}`, onClick: () => s.setFreeze(rg.r2 + 1, area === 'row' ? 0 : fz.cols) }] : []),
      ...(area !== 'row' ? [{ label: rg.c2 === 0 ? 'Freeze first column' : `Freeze columns A to ${colToLetters(rg.c2)}`, onClick: () => s.setFreeze(area === 'col' ? 0 : fz.rows, rg.c2 + 1) }] : []),
      ...(area === 'cell' ? [{ label: 'Freeze top row', onClick: () => s.setFreeze(1, 0) }, { label: 'Freeze first column', onClick: () => s.setFreeze(0, 1) }].filter(x => !(rg.r2 === 0 && x.label === 'Freeze top row') && !(rg.c2 === 0 && x.label === 'Freeze first column')) : []),
      { divider: true },
      { label: 'Unfreeze rows', onClick: () => s.setFreeze(0, fz.cols), disabled: !fz.rows },
      { label: 'Unfreeze columns', onClick: () => s.setFreeze(fz.rows, 0), disabled: !fz.cols },
      { label: pinned ? 'Unfreeze all (also stops table headings staying in view)' : 'Unfreeze all', onClick: unfreeze, disabled: !fz.rows && !fz.cols && !pinned },
    ],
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
  const pivot = area === 'cell' ? pivotAt(s.wb, sheet.id, rg.r1, rg.c1) : undefined;
  if (pivot?.place) {
    // a cell of a PivotTable: Excel's PivotTable menu
    const block = pivotBlock(s.model, pivot);
    const rr = rg.r1 - pivot.place.r, cc = rg.c1 - pivot.place.c;
    const toggle = block.toggles.find(t => t.r === rr && t.c === cc);
    const upd = (p: Partial<typeof pivot>) => s.updatePivot(pivot.id, p);
    items = [
      common[1],
      { divider: true },
      { label: 'Refresh', icon: <Rows className="h-4 w-4" />, onClick: () => { void s.refreshPivots(pivot.id); } },
      ...(block.values.has(cellKey(rr, cc)) ? [{ label: 'Show details', onClick: () => s.drillPivot(sheet.id, rg.r1, rg.c1) }] : []),
      ...(toggle ? [{ label: toggle.collapsed ? 'Expand' : 'Collapse', onClick: () => s.togglePivotGroup(pivot.id, toggle.path) }] : []),
      ...(pivot.collapsed?.length ? [{ label: 'Expand entire field', onClick: () => upd({ collapsed: [] }) }] : []),
      { divider: true },
      { label: 'Report layout', submenu: (['compact', 'outline', 'tabular'] as const).map(l => ({ label: `${l[0].toUpperCase()}${l.slice(1)} form`, checked: (pivot.layout ?? 'compact') === l, onClick: () => upd({ layout: l }) })) },
      { label: 'Subtotals', checked: !!pivot.showSubtotals, onClick: () => upd({ showSubtotals: !pivot.showSubtotals }) },
      { label: 'Grand totals', submenu: [
        { label: 'On for rows and columns', checked: pivot.showRowTotals !== false && pivot.showColTotals !== false, onClick: () => upd({ showRowTotals: true, showColTotals: true }) },
        { label: 'Off for rows and columns', checked: pivot.showRowTotals === false && pivot.showColTotals === false, onClick: () => upd({ showRowTotals: false, showColTotals: false }) },
        { label: 'On for rows only', checked: pivot.showRowTotals !== false && pivot.showColTotals === false, onClick: () => upd({ showRowTotals: true, showColTotals: false }) },
        { label: 'On for columns only', checked: pivot.showRowTotals === false && pivot.showColTotals !== false, onClick: () => upd({ showRowTotals: false, showColTotals: true }) },
      ] },
      { label: 'Format cells…', icon: <Paintbrush className="h-4 w-4" />, shortcut: 'Ctrl+1', onClick: () => ui.open('formatCells') },
      { divider: true },
      { label: 'Delete PivotTable', icon: <Trash2 className="h-4 w-4" />, danger: true, onClick: async () => { if (await askConfirm(`Delete ${pivot.name}?`, 'Its cells are cleared. You can undo this with Ctrl+Z.')) s.deletePivot(pivot.id); } },
    ];
  } else if (area === 'col') {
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
      freeze,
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
      freeze,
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
          { label: 'Right', onClick: () => s.fill('right') },
          { label: 'Flash fill', shortcut: 'Ctrl+E', onClick: () => { const n = s.flashFill(sheet.id, rg.r1, rg.c1); if (n < 0) return; s.toast(n ? `Flash Fill filled ${n} cells.` : 'Type one or two examples next to your data, select the next empty cell and try again.', n ? 'success' : 'info'); } },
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
      {
        label: 'Apply Cell Style To…',
        icon: <Paintbrush className="h-4 w-4 text-primary-500" />,
        submenu: [
          {
            label: 'All Headers on this sheet',
            shortcut: 'Ctrl+Alt+H',
            onClick: () => s.applyCellStyleBulk('headers', false),
          },
          {
            label: 'All Headers across all sheets',
            shortcut: 'Ctrl+Alt+Shift+H',
            onClick: () => s.applyCellStyleBulk('headers', true),
          },
          { divider: true },
          {
            label: 'All Normal / Data cells on this sheet',
            shortcut: 'Ctrl+Alt+D',
            onClick: () => s.applyCellStyleBulk('data', false),
          },
          {
            label: 'All Normal / Data cells across all sheets',
            shortcut: 'Ctrl+Alt+Shift+D',
            onClick: () => s.applyCellStyleBulk('data', true),
          },
        ],
      },
      freeze,
      { label: 'Insert chart', icon: <BarChart3 className="h-4 w-4" />, onClick: () => insertChart('recommended') },
      {
        label: 'Save as Derived KPI / Measure…',
        icon: <Calculator className="h-4 w-4" />,
        onClick: () => {
          const defaultName = `KPI_${colToLetters(rg.c1)}${rg.r1 + 1}`;
          const isSingle = rg.r1 === rg.r2 && rg.c1 === rg.c2;
          const cellRef = isSingle
            ? `${sheet.name}!${colToLetters(rg.c1)}${rg.r1 + 1}`
            : `SUM(${sheet.name}!${colToLetters(rg.c1)}${rg.r1 + 1}:${colToLetters(rg.c2)}${rg.r2 + 1})`;
          ui.open('derivedKpi', { initialName: defaultName, initialFormula: cellRef });
        },
      },
      big ? undefined
      : inTable
        ? { label: `Table ${inTable.name}`, icon: <Table2 className="h-4 w-4" />, submenu: [
          { label: 'Rename table…', onClick: async () => { const n = await askText('Table name', inTable.name); if (n) s.renameTable(inTable.id, n); } },
          { label: 'Total row', checked: !!inTable.totals, onClick: () => s.commit('Total row', wb => ({ ...wb, tables: wb.tables.map(t => (t.id === inTable.id ? { ...t, totals: t.totals ? undefined : { [String(sheet.rows[t.headerRow]?.[t.c2] ?? '')]: 'sum' } } : t)) })) },
          { label: 'Banded rows', checked: inTable.banded !== false, onClick: () => s.commit('Banded rows', wb => ({ ...wb, tables: wb.tables.map(t => (t.id === inTable.id ? { ...t, banded: t.banded === false } : t)) })) },
          { label: 'Select table', onClick: () => s.select(sheet.id, { r: inTable.headerRow, c: inTable.c1 }, { r: inTable.endRow, c: inTable.c2 }) },
          { label: 'Convert to range', onClick: () => s.deleteTable(inTable.id) },
        ] }
        : {
          label: 'Make as Header (Auto-detect table downwards)',
          icon: <Table2 className="h-4 w-4 text-primary-500" />,
          onClick: () => {
            const r = rg.r1;
            let c1 = rg.c1;
            let c2 = rg.c2;
            // If single cell, scan left and right for contiguous non-empty cells in this row
            if (c1 === c2) {
              while (c1 > 0) {
                const prev = sheet.rows[r]?.[c1 - 1];
                if (prev === null || prev === undefined || prev === '') break;
                c1--;
              }
              while (c2 + 1 < sheet.colCount) {
                const next = sheet.rows[r]?.[c2 + 1];
                if (next === null || next === undefined || next === '') break;
                c2++;
              }
            }

            // Scan downward from r + 1 until break of 1-2 lines
            let lastDataRow = r;
            let consecutiveEmpty = 0;
            for (let currR = r + 1; currR < sheet.rowCount; currR++) {
              let rowHasData = false;
              for (let c = c1; c <= c2; c++) {
                const v = sheet.rows[currR]?.[c];
                if (v !== null && v !== undefined && v !== '') {
                  rowHasData = true;
                  break;
                }
              }
              if (rowHasData) {
                lastDataRow = currR;
                consecutiveEmpty = 0;
              } else {
                consecutiveEmpty++;
                // Stop immediately if there is a 1-2 line break
                if (consecutiveEmpty >= 1) break;
              }
            }

            // If user only had 1 line data (header only), allocate 1 data row so table can be created
            if (lastDataRow === r) {
              lastDataRow = r + 1;
            }

            const targetRange = { r1: r, c1, r2: lastDataRow, c2 };
            const tbl = s.createTable(sheet.id, targetRange, undefined, true);
            if (tbl) {
              s.select(sheet.id, { r: targetRange.r1, c: targetRange.c1 }, { r: targetRange.r2, c: targetRange.c2 });
              s.toast(`Table "${tbl.name}" created (${colToLetters(c1)}${r + 1}:${colToLetters(c2)}${lastDataRow + 1}) from header.`, 'success');
            }
          },
        },
      big || inTable ? undefined : { label: 'Create table…', icon: <Table2 className="h-4 w-4" />, shortcut: 'Ctrl+T', onClick: () => ui.open('createTable') },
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
      ...(big ? [] : [
        { label: isError(useStore.getState().engine.getValue(sheet.id, rg.r1, rg.c1)) ? 'Explain and fix this error' : 'Explain this formula', onClick: () => ui.open('explain') },
        { label: 'Trace precedents', icon: <Crosshair className="h-4 w-4" />, onClick: () => trace('pre') },
        { label: 'Trace dependents', onClick: () => trace('dep') },
      ]),
    ].filter((i): i is MenuItem => !!i);
  }
  return items;
}
