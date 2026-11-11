import { useState, useMemo, useRef, useEffect } from 'react';
import { Check, AlertCircle, Sparkles, Table2, Layers, Lightbulb } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, Select, Field, cx } from '../common';
import { formatValue } from '../../engine/format';
import { isError, CellError, type Value, type Measure, type Sheet } from '../../engine/types';
import { newId, colToLetters, lettersToCol, parseRange } from '../../engine/address';
import { daxFromEnglish } from '../../engine/daxFromEnglish';
import { bigColumnTotals } from '../../engine/bigStats';
import { loadBigTotals } from '../../io/bigStats';
import { findColumnMeta } from '../../engine/customFormula';
import { maxOf, minOf } from '../../engine/safeMath';

export interface DerivedKpiPayload {
  visualId?: string;
  target?: 'value' | 'subKpi' | 'secondary';
  initialName?: string;
  initialFormula?: string;
}

interface Suggestion {
  insert: string;
  title: string;
  detail: string;
  badge: string;
  type: 'sheet' | 'column' | 'sumall' | 'sumrange' | 'cell';
  replaceStart: number;
}

export function parseSeriesCellRefs(seriesStr: string): { type: 'range' | 'cell'; rows: number[]; col?: string }[] {
  const items = seriesStr.split(',').map(s => s.trim()).filter(Boolean);
  const result: { type: 'range' | 'cell'; rows: number[]; col?: string }[] = [];
  for (const item of items) {
    const rangeMatch = item.match(/^(\$?[A-Za-z]+)?\$?(\d+)\s*:\s*(\$?[A-Za-z]+)?\$?(\d+)$/i);
    if (rangeMatch) {
      const r1 = parseInt(rangeMatch[2], 10);
      const r2 = parseInt(rangeMatch[4], 10);
      const min = Math.min(r1, r2);
      const max = Math.max(r1, r2);
      const rows: number[] = [];
      for (let r = min; r <= max; r++) rows.push(r);
      result.push({ type: 'range', rows, col: rangeMatch[1]?.replace('$', '').toUpperCase() });
      continue;
    }
    const cellMatch = item.match(/^(\$?[A-Za-z]+)?\$?(\d+)$/i);
    if (cellMatch) {
      result.push({ type: 'cell', rows: [parseInt(cellMatch[2], 10)], col: cellMatch[1]?.replace('$', '').toUpperCase() });
      continue;
    }
  }
  return result;
}

export function DerivedKpiDialog({ onClose, payload }: { onClose: () => void; payload?: unknown }) {
  const opts = (payload as DerivedKpiPayload) ?? {};
  const wb = useStore(st => st.wb);
  const model = useStore(st => st.model);
  const gen = useStore(st => st.gen);
  const currency = wb.settings.currency || '$';

  const activeSheetId = useStore(st => st.activeSheetId);
  const activeSheet = useMemo(() => wb.sheets.find(s => s.id === activeSheetId) || wb.sheets[0], [wb, activeSheetId]);
  const activeTable = useMemo(() => wb.tables.find(t => t.sheetId === activeSheetId) || wb.tables[0], [wb, activeSheetId]);
  const defaultSheet = activeSheet?.name || wb.sheets[0]?.name || 'Sheet1';
  const defaultTargetName = activeTable?.name || defaultSheet;

  // First numeric column of active table or sheet
  const firstNumCol = useMemo(() => {
    if (activeTable?.big?.columns) {
      const col = activeTable.big.columns.find(c => /int|float|double|num|dec|real/i.test(c.type));
      return col?.name;
    }
    const ds = activeTable ? model.dataset(activeTable.id) : null;
    if (ds) {
      const idx = ds.types.findIndex(t => t === 'number');
      if (idx >= 0) return ds.headers[idx];
      return ds.headers[0];
    }
    return undefined;
  }, [activeTable, model]);

  const defaultCol = firstNumCol || (activeTable ? (activeTable.big?.columns[0]?.name || 'Amount') : 'A1');
  const [name, setName] = useState(opts.initialName || (activeTable ? `${activeTable.name}_KPI` : 'Custom_KPI'));
  const [formula, setFormula] = useState(
    opts.initialFormula || (firstNumCol ? `SumAllC({${defaultTargetName}[${firstNumCol}]})` : `{${defaultTargetName}[${defaultCol}]}`)
  );

  useEffect(() => {
    if (activeTable?.big) {
      loadBigTotals(activeTable).catch(() => null);
    }
  }, [activeTable]);
  // currencySymbol is the user-chosen symbol; formatType tracks which base template is selected
  const [currencySymbol, setCurrencySymbol] = useState(currency);
  const [formatType, setFormatType] = useState<'curr_whole' | 'curr_2dp' | 'whole' | 'decimal' | 'pct' | 'general'>('general');
  // Derive the actual format string from formatType + currencySymbol
  const format = useMemo(() => {
    switch (formatType) {
      case 'curr_whole': return `"${currencySymbol}"#,##0`;
      case 'curr_2dp':   return `"${currencySymbol}"#,##0.00`;
      case 'whole':      return '#,##0';
      case 'decimal':    return '#,##0.00';
      case 'pct':        return '0.0%';
      case 'general':    return 'General';
    }
  }, [formatType, currencySymbol]);
  const isCurrencyFormat = formatType === 'curr_whole' || formatType === 'curr_2dp';
  const [cursorPos, setCursorPos] = useState<number | null>(null);
  const [selectedIndex, setSelectedIndex] = useState(0);
  const [showSuggestions, setShowSuggestions] = useState(true);

  const inputRef = useRef<HTMLInputElement>(null);
  const tableId = activeTable?.id || wb.tables[0]?.id || '';

  // Helper to extract numbers from a range in a sheet
  const getRangeNumbers = (rangeStr: string, sh?: Sheet): number[] => {
    if (!sh) return [];
    const r = parseRange(rangeStr);
    if (!r) return [];
    const nums: number[] = [];
    const maxR = Math.min(r.r2, sh.rows.length - 1);
    for (let row = r.r1; row <= maxR; row++) {
      const rowData = sh.rows[row] ?? [];
      for (let col = r.c1; col <= r.c2; col++) {
        const v = rowData[col];
        const num = typeof v === 'number' ? v : parseFloat(String(v ?? ''));
        if (!isNaN(num) && isFinite(num)) nums.push(num);
      }
    }
    return nums;
  };

  // Helper to extract numbers from a column in a table or sheet
  const getColumnNumbers = (targetName: string, colName: string): number[] => {
    const table = wb.tables.find(t => t.name.toLowerCase() === targetName.toLowerCase());
    if (table) {
      const ds = model.dataset(table.id);
      if (ds) {
        const colIdx = ds.headers.findIndex(h => h.toLowerCase() === colName.toLowerCase());
        if (colIdx >= 0 && ds.cols[colIdx]) {
          const res = (ds.cols[colIdx] as (number | string)[])
            .map(v => typeof v === 'number' ? v : parseFloat(String(v ?? '')))
            .filter((n): n is number => !isNaN(n) && isFinite(n));
          if (res.length > 0) return res;
        }
      }
      // Check table's sheet
      const tSheet = wb.sheets.find(s => s.id === table.sheetId) || wb.sheets.find(s => s.name.toLowerCase() === table.name.toLowerCase());
      if (tSheet) {
        const headerRow = tSheet.rows[table.headerRow] ?? [];
        let colIdx = headerRow.findIndex(h => String(h ?? '').trim().toLowerCase() === colName.toLowerCase());
        if (colIdx >= 0) {
          const nums: number[] = [];
          const maxR = Math.min(tSheet.rows.length, table.headerRow + 1 + 500);
          for (let r = table.headerRow + 1; r < maxR; r++) {
            const v = tSheet.rows[r]?.[colIdx];
            const num = typeof v === 'number' ? v : parseFloat(String(v ?? ''));
            if (!isNaN(num) && isFinite(num)) nums.push(num);
          }
          if (nums.length > 0) return nums;
        }
      }
    }
    const sheet = wb.sheets.find(s => s.name.toLowerCase() === targetName.toLowerCase());
    if (sheet) {
      const headerRow = sheet.rows[0] ?? [];
      let colIdx = headerRow.findIndex(h => String(h ?? '').trim().toLowerCase() === colName.toLowerCase());
      if (colIdx === -1 && /^[A-Za-z]+$/.test(colName)) colIdx = lettersToCol(colName);
      if (colIdx >= 0) {
        const nums: number[] = [];
        const maxR = Math.min(sheet.rows.length, 501);
        for (let r = 1; r < maxR; r++) {
          const v = sheet.rows[r]?.[colIdx];
          const num = typeof v === 'number' ? v : parseFloat(String(v ?? ''));
          if (!isNaN(num) && isFinite(num)) nums.push(num);
        }
        return nums;
      }
    }
    return [];
  };

  // A series such as "E2:E17" or "E2, E5, E8" for {Sheet[Col]}, written as sheet references the
  // measure itself can read (Sales!E2:E17), so the saved KPI gives the same number as the preview.
  // Row numbers are the sheet's own row numbers; the column comes from {Sheet[Col]} when it is found.
  const sheetPrefix = (name: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);
  const seriesRefs = (targetName: string, colName: string, seriesStr: string): string | null => {
    const table = targetName ? wb.tables.find(t => t.name.toLowerCase() === targetName.toLowerCase()) : undefined;
    const sheet = (table ? wb.sheets.find(x => x.id === table.sheetId) : undefined)
      || (targetName ? wb.sheets.find(x => x.name.toLowerCase() === targetName.toLowerCase()) : undefined)
      || activeSheet || wb.sheets[0];
    if (!sheet) return null;
    let letter = '';
    if (colName) {
      const headerRow = sheet.rows[table?.headerRow ?? 0] ?? [];
      const idx = headerRow.findIndex(h => String(h ?? '').trim().toLowerCase() === colName.toLowerCase());
      if (idx >= 0) letter = colToLetters(idx);
      else if (/^[A-Za-z]{1,3}$/.test(colName)) letter = colName.toUpperCase();
    }
    const pre = sheetPrefix(sheet.name);
    const out: string[] = [];
    for (const raw of seriesStr.split(',').map(x => x.trim()).filter(Boolean)) {
      if (raw.includes('!')) { out.push(raw); continue; }
      const rg = raw.match(/^(\$?[A-Za-z]{1,3})?\$?(\d+)\s*:\s*(\$?[A-Za-z]{1,3})?\$?(\d+)$/);
      if (rg) {
        const l1 = letter || (rg[1] ?? '').replace('$', '').toUpperCase();
        const l2 = letter || (rg[3] ?? rg[1] ?? '').replace('$', '').toUpperCase();
        if (!l1 || !l2) return null;
        out.push(`${pre}!${l1}${rg[2]}:${l2}${rg[4]}`);
        continue;
      }
      const cell = raw.match(/^(\$?[A-Za-z]{1,3})?\$?(\d+)$/);
      if (cell) {
        const l = letter || (cell[1] ?? '').replace('$', '').toUpperCase();
        if (!l) return null;
        out.push(`${pre}!${l}${cell[2]}`);
        continue;
      }
      if (parseRange(raw)) { out.push(`${pre}!${raw.toUpperCase()}`); continue; }
      return null;
    }
    return out.length ? out.join(', ') : null;
  };

  // Helper to extract numbers for a series of cells (e.g. "a1:a17" or "a1, a5, a7") from a column or sheet
  const getSeriesNumbers = (targetName: string, colName: string, seriesStr: string): number[] => {
    const colNums = targetName && colName ? getColumnNumbers(targetName, colName) : [];
    const table = targetName ? wb.tables.find(t => t.name.toLowerCase() === targetName.toLowerCase()) : undefined;
    const sheet = (table ? wb.sheets.find(s => s.id === table.sheetId) : null) ||
                  (targetName ? wb.sheets.find(s => s.name.toLowerCase() === targetName.toLowerCase()) : null) ||
                  activeSheet || wb.sheets[0];

    let colIdx = -1;
    if (sheet && colName) {
      const headerRow = sheet.rows[table?.headerRow ?? 0] ?? [];
      colIdx = headerRow.findIndex(h => String(h ?? '').trim().toLowerCase() === colName.toLowerCase());
      if (colIdx === -1 && /^[A-Za-z]+$/.test(colName)) colIdx = lettersToCol(colName);
    }

    const items = seriesStr.split(',').map(s => s.trim()).filter(Boolean);
    const result: number[] = [];

    const getValAtRow = (rowNum: number): number | undefined => {
      // 1. Try sheet row at rowNum (e.g. row 1, 2, ...):
      // sheet row numbers start at 1: row 2 is rows[1]
      if (sheet && colIdx >= 0) {
        const v0 = sheet.rows[rowNum - 1]?.[colIdx];
        const n0 = typeof v0 === 'number' ? v0 : parseFloat(String(v0 ?? ''));
        return !isNaN(n0) && isFinite(n0) ? n0 : undefined;
      }
      // 2. Try colNums array (1-based data index)
      if (colNums.length > 0) {
        if (rowNum - 1 >= 0 && rowNum - 1 < colNums.length) return colNums[rowNum - 1];
        if (rowNum >= 0 && rowNum < colNums.length) return colNums[rowNum];
      }
      return undefined;
    };

    for (const item of items) {
      // Range: e.g. a1:a17 or A1:A17 or 1:17
      const rangeMatch = item.match(/^(\$?[A-Za-z]+)?\$?(\d+)\s*:\s*(\$?[A-Za-z]+)?\$?(\d+)$/i);
      if (rangeMatch) {
        const rStart = parseInt(rangeMatch[2], 10);
        const rEnd = parseInt(rangeMatch[4], 10);
        const rMin = Math.min(rStart, rEnd);
        const rMax = Math.max(rStart, rEnd);

        for (let r = rMin; r <= rMax; r++) {
          const val = getValAtRow(r);
          if (val !== undefined) {
            result.push(val);
          } else if (sheet && rangeMatch[1]) {
            const c = lettersToCol(rangeMatch[1].replace('$', ''));
            const v = sheet.rows[r]?.[c];
            const n = typeof v === 'number' ? v : parseFloat(String(v ?? ''));
            if (!isNaN(n) && isFinite(n)) result.push(n);
          }
        }
        continue;
      }

      // Single cell or row: e.g. a1, a5, a7 or A1 or 5
      const cellMatch = item.match(/^(\$?[A-Za-z]+)?\$?(\d+)$/i);
      if (cellMatch) {
        const r = parseInt(cellMatch[2], 10);
        const val = getValAtRow(r);
        if (val !== undefined) {
          result.push(val);
        } else if (sheet && cellMatch[1]) {
          const c = lettersToCol(cellMatch[1].replace('$', ''));
          const v = sheet.rows[r]?.[c];
          const n = typeof v === 'number' ? v : parseFloat(String(v ?? ''));
          if (!isNaN(n) && isFinite(n)) result.push(n);
        }
        continue;
      }

      // Range string fallback via parseRange
      if (sheet) {
        const rNums = getRangeNumbers(item, sheet);
        result.push(...rNums);
      }
    }

    return result;
  };

  // Collect sheet & table column metadata for autocomplete with detected data types
  const sheetsAndColumns = useMemo(() => {
    const list: {
      name: string;
      isTable: boolean;
      columns: { name: string; cell: string; range: string; type: 'number' | 'text' | 'date' }[];
    }[] = [];

    const extractSheetCols = (sh: Sheet) => {
      const headerRow = sh.rows[0] ?? [];
      const cols: { name: string; cell: string; range: string; type: 'number' | 'text' | 'date' }[] = [];
      for (let c = 0; c < headerRow.length; c++) {
        const val = headerRow[c];
        const colLetter = colToLetters(c);
        const colName = (val !== null && val !== undefined && String(val).trim()) ? String(val).trim() : colLetter;
        const lastRow = Math.max(2, Math.min(sh.rows.length, 100));

        let isNum = false;
        let isDate = false;
        for (let r = 1; r < Math.min(sh.rows.length, 15); r++) {
          const v = sh.rows[r]?.[c];
          if (typeof v === 'number') { isNum = true; break; }
          if (typeof v === 'string' && !isNaN(Number(v)) && v.trim() !== '') { isNum = true; break; }
          if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v)) { isDate = true; break; }
        }
        const colType: 'number' | 'text' | 'date' = isDate ? 'date' : isNum ? 'number' : 'text';

        cols.push({
          name: colName,
          cell: `${colLetter}2`,
          range: `${colLetter}2:${colLetter}${lastRow}`,
          type: colType,
        });
      }
      return cols;
    };

    // 1. Tables (including Big Tables)
    for (const t of wb.tables) {
      const ds = model.dataset(t.id);
      let cols: { name: string; cell: string; range: string; type: 'number' | 'text' | 'date' }[] = [];

      if (t.big?.columns && t.big.columns.length > 0) {
        cols = t.big.columns.map((c, i) => ({
          name: c.name,
          cell: `${colToLetters(t.c1 + i)}${t.headerRow + 2}`,
          range: `${colToLetters(t.c1 + i)}${t.headerRow + 2}:${colToLetters(t.c1 + i)}${t.headerRow + 1 + t.big!.rows}`,
          type: (/int|float|double|num|dec|real/i.test(c.type) ? 'number' : /date|time/i.test(c.type) ? 'date' : 'text') as 'number' | 'text' | 'date',
        }));
      } else if (ds && ds.headers.length > 0) {
        cols = ds.headers.map((h, i) => ({
          name: h,
          cell: `${colToLetters(t.c1 + i)}${t.headerRow + 2}`,
          range: `${colToLetters(t.c1 + i)}${t.headerRow + 2}:${colToLetters(t.c1 + i)}${t.endRow + 1}`,
          type: (ds.types[i] ?? 'number') as 'number' | 'text' | 'date',
        }));
      } else {
        const sh = wb.sheets.find(s => s.id === t.sheetId) || wb.sheets.find(s => s.name.toLowerCase() === t.name.toLowerCase());
        if (sh) {
          const sheetCols = extractSheetCols(sh);
          if (sheetCols.length > 0) cols = sheetCols;
        }
      }

      list.push({
        name: t.name,
        isTable: true,
        columns: cols,
      });
    }

    // 2. Sheets
    for (const sh of wb.sheets) {
      if (list.some(item => item.isTable && item.name.toLowerCase() === sh.name.toLowerCase())) {
        continue;
      }
      const cols = extractSheetCols(sh);
      if (cols.length === 0 && list.length > 0) continue;

      list.push({
        name: sh.name,
        isTable: false,
        columns: cols,
      });
    }

    // Sort to place active sheet / table at the very top
    const activeName = activeSheet?.name?.toLowerCase() || '';
    list.sort((a, b) => {
      const aIsActive = a.name.toLowerCase() === activeName;
      const bIsActive = b.name.toLowerCase() === activeName;
      if (aIsActive && !bIsActive) return -1;
      if (!aIsActive && bIsActive) return 1;
      return b.columns.length - a.columns.length;
    });

    return list;
  }, [wb, model, gen, activeSheet]);

  // Helper to generate full suite of options for a given column
  const buildColOptions = (scName: string, col: { name: string; cell: string; range: string; type: 'number' | 'text' | 'date' }, replaceStart: number): Suggestion[] => {
    const opts: Suggestion[] = [];
    const isNum = col.type === 'number';

    if (isNum) {
      // 1. Standard Outer Functions (SUM, AVERAGE, COUNT, MAX, MIN, MEDIAN)
      opts.push({
        insert: `SUM({${scName}[${col.name}]}, ${col.range})`,
        title: `SUM({${scName}[${col.name}]}, ${col.range})`,
        detail: `Sum series of cells (${col.range})`,
        badge: 'Series Sum',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `SUM({${scName}[${col.name}]}, ${col.cell}, ${col.range.split(':')[0]})`,
        title: `SUM({${scName}[${col.name}]}, ${col.cell}, ...)`,
        detail: `Sum specific cells (${col.cell}, ...)`,
        badge: 'Cells Sum',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `AVERAGE({${scName}[${col.name}]})`,
        title: `AVERAGE({${scName}[${col.name}]})`,
        detail: `Average of ${col.name}`,
        badge: 'Average',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `COUNT({${scName}[${col.name}]})`,
        title: `COUNT({${scName}[${col.name}]})`,
        detail: `Count of entries in ${col.name}`,
        badge: 'Count',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MAX({${scName}[${col.name}]})`,
        title: `MAX({${scName}[${col.name}]})`,
        detail: `Maximum of ${col.name}`,
        badge: 'Max',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MIN({${scName}[${col.name}]})`,
        title: `MIN({${scName}[${col.name}]})`,
        detail: `Minimum of ${col.name}`,
        badge: 'Min',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MEDIAN({${scName}[${col.name}]})`,
        title: `MEDIAN({${scName}[${col.name}]})`,
        detail: `Median of ${col.name}`,
        badge: 'Median',
        type: 'column',
        replaceStart,
      });

      // 2. Outer Full Column / Row Functions (MaxAllC, MaxAllR, SumAllC, SumAllR, etc.)
      opts.push({
        insert: `SUMALLC({${scName}[${col.name}]})`,
        title: `SUMALLC({${scName}[${col.name}]})`,
        detail: `Entire column sum (${col.name})`,
        badge: 'Col Sum (C)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `SUMALLR({${scName}[${col.name}]})`,
        title: `SUMALLR({${scName}[${col.name}]})`,
        detail: `Row sum across record (${col.name})`,
        badge: 'Row Sum (R)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `AVGALLC({${scName}[${col.name}]})`,
        title: `AVGALLC({${scName}[${col.name}]})`,
        detail: `Entire column average (${col.name})`,
        badge: 'Col Avg (C)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `AVGALLR({${scName}[${col.name}]})`,
        title: `AVGALLR({${scName}[${col.name}]})`,
        detail: `Row average across record (${col.name})`,
        badge: 'Row Avg (R)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MAXALLC({${scName}[${col.name}]})`,
        title: `MAXALLC({${scName}[${col.name}]})`,
        detail: `Entire column max (${col.name})`,
        badge: 'Col Max (C)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MAXALLR({${scName}[${col.name}]})`,
        title: `MAXALLR({${scName}[${col.name}]})`,
        detail: `Row max across record (${col.name})`,
        badge: 'Row Max (R)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MINALLC({${scName}[${col.name}]})`,
        title: `MINALLC({${scName}[${col.name}]})`,
        detail: `Entire column min (${col.name})`,
        badge: 'Col Min (C)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MINALLR({${scName}[${col.name}]})`,
        title: `MINALLR({${scName}[${col.name}]})`,
        detail: `Row min across record (${col.name})`,
        badge: 'Row Min (R)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `COUNTALLC({${scName}[${col.name}]})`,
        title: `COUNTALLC({${scName}[${col.name}]})`,
        detail: `Entire column count (${col.name})`,
        badge: 'Col Count (C)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `COUNTALLR({${scName}[${col.name}]})`,
        title: `COUNTALLR({${scName}[${col.name}]})`,
        detail: `Row count across record (${col.name})`,
        badge: 'Row Count (R)',
        type: 'column',
        replaceStart,
      });

      // 3. Modifiers Inside Brackets (C for Column, R for Row)
      opts.push({
        insert: `{${scName}[${col.name}(SumAllC)]}`,
        title: `{${scName}[${col.name}(SumAllC)]}`,
        detail: `Column sum modifier (${col.name})`,
        badge: 'SumAllC',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(SumAllR)]}`,
        title: `{${scName}[${col.name}(SumAllR)]}`,
        detail: `Row sum modifier across record`,
        badge: 'SumAllR',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(AvgAllC)]}`,
        title: `{${scName}[${col.name}(AvgAllC)]}`,
        detail: `Column average modifier (${col.name})`,
        badge: 'AvgAllC',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(AvgAllR)]}`,
        title: `{${scName}[${col.name}(AvgAllR)]}`,
        detail: `Row average modifier across record`,
        badge: 'AvgAllR',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(MaxAllC)]}`,
        title: `{${scName}[${col.name}(MaxAllC)]}`,
        detail: `Column max modifier (${col.name})`,
        badge: 'MaxAllC',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(MaxAllR)]}`,
        title: `{${scName}[${col.name}(MaxAllR)]}`,
        detail: `Row max modifier across record`,
        badge: 'MaxAllR',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(MinAllC)]}`,
        title: `{${scName}[${col.name}(MinAllC)]}`,
        detail: `Column min modifier (${col.name})`,
        badge: 'MinAllC',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(MinAllR)]}`,
        title: `{${scName}[${col.name}(MinAllR)]}`,
        detail: `Row min modifier across record`,
        badge: 'MinAllR',
        type: 'sumall',
        replaceStart,
      });

      // 4. Series with Range
      opts.push({
        insert: `AVERAGE({${scName}[${col.name}]}, ${col.range})`,
        title: `AVERAGE({${scName}[${col.name}]}, ${col.range})`,
        detail: `Series: Average of column + range`,
        badge: 'Series Avg',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `AVERAGE({${scName}[${col.name}(SumAll)]}, ${col.range})`,
        title: `AVERAGE({${scName}[${col.name}(SumAll)]}, ${col.range})`,
        detail: `Series: Average of column SumAll + range`,
        badge: 'Series Avg',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `SUM({${scName}[${col.name}]}, ${col.range})`,
        title: `SUM({${scName}[${col.name}]}, ${col.range})`,
        detail: `Series: Sum of column + range`,
        badge: 'Series Sum',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MAX({${scName}[${col.name}]}, ${col.range})`,
        title: `MAX({${scName}[${col.name}]}, ${col.range})`,
        detail: `Series: Max of column + range`,
        badge: 'Series Max',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MIN({${scName}[${col.name}]}, ${col.range})`,
        title: `MIN({${scName}[${col.name}]}, ${col.range})`,
        detail: `Series: Min of column + range`,
        badge: 'Series Min',
        type: 'column',
        replaceStart,
      });

      // 5. Specific Range, Cell, and Direct Reference
      opts.push({
        insert: `{${scName}[${col.name}(Sum(${col.range}))]}`,
        title: `{${scName}[${col.name}(Sum(${col.range}))]}`,
        detail: `Sum specific range ${col.range}`,
        badge: 'Range Sum',
        type: 'sumrange',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(${col.cell})]}`,
        title: `{${scName}[${col.name}(${col.cell})]}`,
        detail: `Cell ${col.cell} value`,
        badge: 'Cell Value',
        type: 'cell',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}]}`,
        title: `{${scName}[${col.name}]}`,
        detail: `Direct reference to ${col.name}`,
        badge: 'Column Ref',
        type: 'column',
        replaceStart,
      });

      // 6. Weighted Average option
      const scItem = sheetsAndColumns.find(s => s.name.toLowerCase() === scName.toLowerCase());
      const wtCol = scItem?.columns.find(c => c.name.toLowerCase() !== col.name.toLowerCase() && c.type === 'number');
      if (wtCol) {
        opts.push({
          insert: `WEIGHTEDAVG({${scName}[${col.name}]}, {${scName}[${wtCol.name}]})`,
          title: `WEIGHTEDAVG({${scName}[${col.name}]}, {${scName}[${wtCol.name}]})`,
          detail: `Weighted average of ${col.name} weighted by ${wtCol.name}`,
          badge: 'Weighted Avg',
          type: 'column',
          replaceStart,
        });
      }
    } else {
      // Text / Categorical column (e.g. Gender, Department, Role)
      // 1. Standard Outer Formulas
      opts.push({
        insert: `DISTINCTCOUNT({${scName}[${col.name}]})`,
        title: `DISTINCTCOUNT({${scName}[${col.name}]})`,
        detail: `Distinct count of unique ${col.name}`,
        badge: 'Distinct',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `COUNT({${scName}[${col.name}]})`,
        title: `COUNT({${scName}[${col.name}]})`,
        detail: `Total count of ${col.name} values`,
        badge: 'Count',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MAX({${scName}[${col.name}]})`,
        title: `MAX({${scName}[${col.name}]})`,
        detail: `Latest / Max alphabetical value in ${col.name}`,
        badge: 'Max',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MIN({${scName}[${col.name}]})`,
        title: `MIN({${scName}[${col.name}]})`,
        detail: `Earliest / Min alphabetical value in ${col.name}`,
        badge: 'Min',
        type: 'column',
        replaceStart,
      });

      // 2. Outer Full Column / Row Functions (MaxAllC, MaxAllR, CountAllC, CountAllR)
      opts.push({
        insert: `MAXALLC({${scName}[${col.name}]})`,
        title: `MAXALLC({${scName}[${col.name}]})`,
        detail: `Max across entire column ${col.name}`,
        badge: 'Col Max (C)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MAXALLR({${scName}[${col.name}]})`,
        title: `MAXALLR({${scName}[${col.name}]})`,
        detail: `Max across row record`,
        badge: 'Row Max (R)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MINALLC({${scName}[${col.name}]})`,
        title: `MINALLC({${scName}[${col.name}]})`,
        detail: `Min across entire column ${col.name}`,
        badge: 'Col Min (C)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `MINALLR({${scName}[${col.name}]})`,
        title: `MINALLR({${scName}[${col.name}]})`,
        detail: `Min across row record`,
        badge: 'Row Min (R)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `COUNTALLC({${scName}[${col.name}]})`,
        title: `COUNTALLC({${scName}[${col.name}]})`,
        detail: `Count across entire column ${col.name}`,
        badge: 'Col Count (C)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `COUNTALLR({${scName}[${col.name}]})`,
        title: `COUNTALLR({${scName}[${col.name}]})`,
        detail: `Count across row record`,
        badge: 'Row Count (R)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `DISTINCTALLC({${scName}[${col.name}]})`,
        title: `DISTINCTALLC({${scName}[${col.name}]})`,
        detail: `Distinct count of column ${col.name}`,
        badge: 'Col Distinct (C)',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `DISTINCTALLR({${scName}[${col.name}]})`,
        title: `DISTINCTALLR({${scName}[${col.name}]})`,
        detail: `Distinct count across row record`,
        badge: 'Row Distinct (R)',
        type: 'column',
        replaceStart,
      });

      // 3. Modifiers Inside Brackets (C for Column, R for Row)
      opts.push({
        insert: `{${scName}[${col.name}(MaxAllC)]}`,
        title: `{${scName}[${col.name}(MaxAllC)]}`,
        detail: `Column max modifier (${col.name})`,
        badge: 'MaxAllC',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(MaxAllR)]}`,
        title: `{${scName}[${col.name}(MaxAllR)]}`,
        detail: `Row max modifier across record`,
        badge: 'MaxAllR',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(MinAllC)]}`,
        title: `{${scName}[${col.name}(MinAllC)]}`,
        detail: `Column min modifier (${col.name})`,
        badge: 'MinAllC',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(MinAllR)]}`,
        title: `{${scName}[${col.name}(MinAllR)]}`,
        detail: `Row min modifier across record`,
        badge: 'MinAllR',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(CountAllC)]}`,
        title: `{${scName}[${col.name}(CountAllC)]}`,
        detail: `Entire column count of ${col.name}`,
        badge: 'CountAllC',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(CountAllR)]}`,
        title: `{${scName}[${col.name}(CountAllR)]}`,
        detail: `Row count across record`,
        badge: 'CountAllR',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(DistinctAllC)]}`,
        title: `{${scName}[${col.name}(DistinctAllC)]}`,
        detail: `Distinct count of entire column`,
        badge: 'DistinctAllC',
        type: 'sumall',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}(DistinctAllR)]}`,
        title: `{${scName}[${col.name}(DistinctAllR)]}`,
        detail: `Distinct count across row record`,
        badge: 'DistinctAllR',
        type: 'sumall',
        replaceStart,
      });

      // 4. Table Rows & Direct Reference
      opts.push({
        insert: `COUNTROWS(${scName})`,
        title: `COUNTROWS(${scName})`,
        detail: `Total count of rows in ${scName}`,
        badge: 'Table Rows',
        type: 'column',
        replaceStart,
      });
      opts.push({
        insert: `{${scName}[${col.name}]}`,
        title: `{${scName}[${col.name}]}`,
        detail: `Direct reference to ${col.name}`,
        badge: 'Column Ref',
        type: 'column',
        replaceStart,
      });
    }

    return opts;
  };

  // Compute active suggestions based on cursor position in formula input
  const suggestions: Suggestion[] = useMemo(() => {
    if (!showSuggestions) return [];
    const pos = cursorPos !== null ? cursorPos : formula.length;
    const textBefore = formula.slice(0, pos);
    const lastOpenBrace = textBefore.lastIndexOf('{');

    if (lastOpenBrace === -1) {
      // User is typing without { (e.g. "sales", "gender", "salary", "avg", "weight")
      const wordMatch = textBefore.match(/([A-Za-z0-9_.]+)$/);
      const query = (wordMatch ? wordMatch[1] : textBefore.trim()).toLowerCase();
      if (!query && !formula.trim()) {
        const sc = sheetsAndColumns[0];
        if (!sc) return [];
        const firstCol = sc.columns.find(c => c.type === 'number') || sc.columns[0];
        if (!firstCol) return [];
        return buildColOptions(sc.name, firstCol, 0).slice(0, 16);
      }
      if (!query) return [];

      const wordStart = wordMatch ? textBefore.length - wordMatch[1].length : 0;
      const results: Suggestion[] = [];

      // 1. Check if query matches column names across tables & sheets
      for (const sc of sheetsAndColumns) {
        for (const col of sc.columns) {
          if (col.name.toLowerCase().includes(query)) {
            results.push(...buildColOptions(sc.name, col, wordStart));
          }
        }
      }

      // 2. Check if query matches table/sheet name
      const matchedSheets = sheetsAndColumns.filter(s => s.name.toLowerCase().includes(query));
      for (const sc of matchedSheets) {
        for (const col of sc.columns.slice(0, 4)) {
          results.push(...buildColOptions(sc.name, col, wordStart));
        }
        if (sc.isTable) {
          results.push({
            insert: `COUNTROWS(${sc.name})`,
            title: `COUNTROWS(${sc.name})`,
            detail: `Total count of rows in ${sc.name}`,
            badge: 'Table Rows',
            type: 'column',
            replaceStart: wordStart,
          });
        }
      }

      // 3. Check if query matches mathematical functions
      if (/weight|wavg/i.test(query)) {
        const sc = sheetsAndColumns[0];
        const numCols = sc?.columns.filter(c => c.type === 'number') ?? [];
        const valCol = numCols[0]?.name || 'Salary';
        const wtCol = numCols[1]?.name || 'Performance';
        if (sc) {
          results.push({
            insert: `WEIGHTEDAVG({${sc.name}[${valCol}]}, {${sc.name}[${wtCol}]})`,
            title: `WEIGHTEDAVG({${sc.name}[${valCol}]}, {${sc.name}[${wtCol}]})`,
            detail: `Weighted average of ${valCol} weighted by ${wtCol}`,
            badge: 'Weighted Avg',
            type: 'column',
            replaceStart: wordStart,
          });
        }
      }
      if (/avg|average/i.test(query)) {
        const sc = sheetsAndColumns[0];
        const numCol = sc?.columns.find(c => c.type === 'number') || sc?.columns[0];
        if (sc && numCol) {
          results.push({
            insert: `AVERAGE({${sc.name}[${numCol.name}]})`,
            title: `AVERAGE({${sc.name}[${numCol.name}]})`,
            detail: `Average of ${numCol.name}`,
            badge: 'Average',
            type: 'column',
            replaceStart: wordStart,
          });
        }
      }
      if (/count/i.test(query)) {
        const sc = sheetsAndColumns[0];
        const c = sc?.columns[0];
        if (sc && c) {
          results.push({
            insert: `COUNT({${sc.name}[${c.name}]})`,
            title: `COUNT({${sc.name}[${c.name}]})`,
            detail: `Count of entries in ${c.name}`,
            badge: 'Count',
            type: 'column',
            replaceStart: wordStart,
          });
          if (sc.isTable) {
            results.push({
              insert: `COUNTROWS(${sc.name})`,
              title: `COUNTROWS(${sc.name})`,
              detail: `Total count of rows in ${sc.name}`,
              badge: 'Table Rows',
              type: 'column',
              replaceStart: wordStart,
            });
          }
        }
      }

      // Return unique suggestions
      const seen = new Set<string>();
      return results.filter(r => {
        if (seen.has(r.insert)) return false;
        seen.add(r.insert);
        return true;
      }).slice(0, 40);
    }

    // Check if closing brace already exists between open brace and cursor
    const lastCloseBrace = textBefore.lastIndexOf('}');
    if (lastCloseBrace > lastOpenBrace) {
      // User has closed {...} and is typing arguments (e.g. after comma, or colon in range)
      // e.g. "SumAllC({Table[Col]}, " or "Sum({Sheet[Col]}, G2:"
      const commaArgMatch = textBefore.match(/\{([^\[]+)\[([^\]\(\)]+)(?:\([^)]*\))?\]\}\s*,\s*([^,)]*)$/i);
      if (commaArgMatch) {
        const sheetPart = commaArgMatch[1].trim();
        const colPart = commaArgMatch[2].trim();
        const typed = commaArgMatch[3];
        const typedTrimmed = typed.trim();
        const meta = findColumnMeta(wb, model, sheetPart, colPart);
        const colL = meta.colLetter;
        const startR = meta.startRow;
        const endR = meta.endRow;
        const replaceStart = pos - typed.length;
        const afterText = formula.slice(pos).trim();
        const closing = afterText.startsWith(')') ? '' : ')';

        const results: Suggestion[] = [];

        if (typedTrimmed.endsWith(':')) {
          // Colon continuation: Suggest ending cell in column
          results.push({
            insert: `${colL}${endR}${closing}`,
            title: `${typed}${colL}${endR}`,
            detail: `End cell for column ${colL} (${colPart})`,
            badge: `Col ${colL} End`,
            type: 'sumrange',
            replaceStart: pos,
          });
          results.push({
            insert: `${colL}${meta.rowCount}${closing}`,
            title: `${typed}${colL}${meta.rowCount}`,
            detail: `Full column end row (${meta.rowCount} rows)`,
            badge: `Col ${colL} Max`,
            type: 'sumrange',
            replaceStart: pos,
          });
        } else {
          const spacePrefix = typed.endsWith(' ') ? '' : typed ? ' ' : '';

          // 1. Column ranges & cells
          results.push({
            insert: `${spacePrefix}${meta.defaultRange}${closing}`,
            title: meta.defaultRange,
            detail: `Range for ${colPart} (${colL}${startR} to ${colL}${endR})`,
            badge: `Col ${colL} Range`,
            type: 'sumrange',
            replaceStart,
          });

          results.push({
            insert: `${spacePrefix}${meta.defaultCells}${closing}`,
            title: meta.defaultCells,
            detail: `Sample cells in column ${colL} (${colPart})`,
            badge: `Col ${colL} Cells`,
            type: 'cell',
            replaceStart,
          });

          results.push({
            insert: `${spacePrefix}${colL}${startR}${closing}`,
            title: `${colL}${startR}`,
            detail: `First data cell of ${colPart}`,
            badge: `Cell ${colL}${startR}`,
            type: 'cell',
            replaceStart,
          });

          results.push({
            insert: `${spacePrefix}SUM${closing}`,
            title: `SUM`,
            detail: `Sum of entire column ${colPart}`,
            badge: `Col Total`,
            type: 'sumall',
            replaceStart,
          });

          results.push({
            insert: `${spacePrefix}R${closing}`,
            title: `R`,
            detail: `Full data rows (row-by-row)`,
            badge: `All Rows`,
            type: 'column',
            replaceStart,
          });

          // 2. Next columns in the same table/sheet
          const target = sheetsAndColumns.find(s => s.name.toLowerCase() === sheetPart.toLowerCase()) || sheetsAndColumns[0];
          if (target) {
            for (const otherCol of target.columns) {
              if (otherCol.name.toLowerCase() !== colPart.toLowerCase()) {
                results.push({
                  insert: `${spacePrefix}{${target.name}[${otherCol.name}]}${closing}`,
                  title: `{${target.name}[${otherCol.name}]}`,
                  detail: `Column: ${otherCol.name} (${otherCol.type})`,
                  badge: otherCol.type === 'number' ? 'Num Col' : 'Column',
                  type: 'column',
                  replaceStart,
                });
              }
            }
          }

          // 3. Other tables & sheets
          for (const sc of sheetsAndColumns) {
            if (sc.name.toLowerCase() !== sheetPart.toLowerCase()) {
              results.push({
                insert: `${spacePrefix}{${sc.name}[`,
                title: `{${sc.name}[...]}`,
                detail: `${sc.isTable ? 'Table' : 'Sheet'}: ${sc.name} (${sc.columns.length} cols)`,
                badge: sc.isTable ? 'Table' : 'Sheet',
                type: 'sheet',
                replaceStart,
              });
            }
          }
        }

        if (typedTrimmed) {
          const filtered = results.filter(r =>
            r.title.toLowerCase().includes(typedTrimmed.toLowerCase()) ||
            r.insert.toLowerCase().includes(typedTrimmed.toLowerCase())
          );
          return filtered.length > 0 ? filtered : results;
        }

        return results;
      }

      return [];
    }

    const inside = textBefore.slice(lastOpenBrace + 1);
    const bracketIndex = inside.indexOf('[');

    if (bracketIndex === -1) {
      // User is typing sheet or table name: e.g. "{", "{Emp"
      const query = inside.trim().toLowerCase();
      const matches = sheetsAndColumns.filter(s => s.name.toLowerCase().includes(query));
      return matches.map(m => ({
        insert: `{${m.name}[`,
        title: m.name,
        detail: m.isTable ? 'Data Table' : 'Sheet',
        badge: m.isTable ? 'Table' : 'Sheet',
        type: 'sheet' as const,
        replaceStart: lastOpenBrace,
      }));
    } else {
      // User is typing column name: e.g. "{Employees[", "{Employees[Gen"
      const sheetPart = inside.slice(0, bracketIndex).trim();
      const colPart = inside.slice(bracketIndex + 1).toLowerCase();

      const target = sheetsAndColumns.find(s => s.name.toLowerCase() === sheetPart.toLowerCase())
        || sheetsAndColumns[0];
      if (!target) return [];

      const matchedCols = target.columns.filter(c => c.name.toLowerCase().includes(colPart) || colPart === '');
      const results: Suggestion[] = [];

      for (const c of matchedCols.slice(0, 6)) {
        results.push(...buildColOptions(target.name, c, lastOpenBrace));
      }

      const seen = new Set<string>();
      return results.filter(r => {
        if (seen.has(r.insert)) return false;
        seen.add(r.insert);
        return true;
      }).slice(0, 40);
    }
  }, [formula, cursorPos, sheetsAndColumns, showSuggestions, wb, model]);

  // Ghost inline autosuggestion calculation (in light color, filled via Right Arrow, Tab, or click)
  const ghostSuggestion = useMemo((): {
    ghostText: string;
    insertionText: string;
    displayHint: string;
  } | null => {
    if (!formula) return null;
    const pos = cursorPos !== null ? cursorPos : formula.length;
    const textBefore = formula.slice(0, pos);
    const textAfter = formula.slice(pos);

    // 1. Check if user is typing after `{SheetOrTable[Col]}` and comma `,`
    const commaArgMatch = textBefore.match(/\{([^\[]+)\[([^\]\(\)]+)(?:\([^)]*\))?\]\}\s*,\s*([^,)]*)$/i);
    if (commaArgMatch) {
      const sheetPart = commaArgMatch[1].trim();
      const colPart = commaArgMatch[2].trim();
      const typed = commaArgMatch[3];
      const typedTrimmed = typed.trim();
      const meta = findColumnMeta(wb, model, sheetPart, colPart);
      const colL = meta.colLetter;
      const startR = meta.startRow;
      const endR = meta.endRow;
      const fullRange = `${colL}${startR}:${colL}${endR}`;
      const hasClosingParen = textAfter.trim().startsWith(')');

      // User typed comma, but no range yet (e.g. "," or ", ")
      if (typedTrimmed === '') {
        const spacePrefix = typed.endsWith(' ') ? '' : ' ';
        const completion = `${spacePrefix}${fullRange}${hasClosingParen ? '' : ')'}`;
        return {
          ghostText: completion,
          insertionText: completion,
          displayHint: fullRange,
        };
      }

      // User typed colon (e.g. "G2:" or "A1:")
      if (typedTrimmed.endsWith(':')) {
        const targetEnd = `${colL}${endR}${hasClosingParen ? '' : ')'}`;
        return {
          ghostText: targetEnd,
          insertionText: targetEnd,
          displayHint: `${colL}${endR}`,
        };
      }

      // User typed after colon (e.g. "G2:G" or "G2:g")
      const afterColonMatch = typedTrimmed.match(/:([A-Za-z]+)$/);
      if (afterColonMatch) {
        const typedEndCol = afterColonMatch[1].toUpperCase();
        if (colL.startsWith(typedEndCol)) {
          const remainingEnd = colL.slice(typedEndCol.length) + `${endR}${hasClosingParen ? '' : ')'}`;
          return {
            ghostText: remainingEnd,
            insertionText: remainingEnd,
            displayHint: `${colL}${endR}`,
          };
        }
      }

      // User typed just column letter (e.g. "G" or "g")
      if (/^[A-Za-z]+$/i.test(typedTrimmed)) {
        const up = typedTrimmed.toUpperCase();
        if (colL.startsWith(up)) {
          const remaining = colL.slice(up.length) + `${startR}:${colL}${endR}${hasClosingParen ? '' : ')'}`;
          return {
            ghostText: remaining,
            insertionText: remaining,
            displayHint: fullRange,
          };
        }
      }

      // User typed start cell (e.g. "G2")
      if (typedTrimmed.toUpperCase() === `${colL}${startR}`) {
        const remaining = `:${colL}${endR}${hasClosingParen ? '' : ')'}`;
        return {
          ghostText: remaining,
          insertionText: remaining,
          displayHint: `:${colL}${endR}`,
        };
      }

      // User typed partial range (e.g. "G2:G1")
      if (fullRange.toUpperCase().startsWith(typedTrimmed.toUpperCase())) {
        const remaining = fullRange.slice(typedTrimmed.length) + `${hasClosingParen ? '' : ')'}`;
        return {
          ghostText: remaining,
          insertionText: remaining,
          displayHint: fullRange,
        };
      }
    }

    // 2. Bracket matching column name: e.g. "{Sheet[" or "{Sheet[Ord"
    const bracketMatch = textBefore.match(/\{([^\[]+)\[([^\]\(\)]*)$/i);
    if (bracketMatch) {
      const sheetPart = bracketMatch[1].trim();
      const colTyped = bracketMatch[2].toLowerCase();
      const sc = sheetsAndColumns.find(s => s.name.toLowerCase() === sheetPart.toLowerCase()) || sheetsAndColumns[0];
      if (sc && colTyped.length > 0) {
        const matchedCol = sc.columns.find(c => c.name.toLowerCase().startsWith(colTyped));
        if (matchedCol) {
          const remaining = matchedCol.name.slice(colTyped.length) + ']}';
          return {
            ghostText: remaining,
            insertionText: remaining,
            displayHint: matchedCol.name,
          };
        }
      }
    }

    return null;
  }, [formula, cursorPos, sheetsAndColumns, wb, model]);

  // Keep selected index in bounds
  useEffect(() => {
    setSelectedIndex(0);
  }, [suggestions.length]);

  const acceptGhost = () => {
    if (!ghostSuggestion) return;
    const pos = cursorPos !== null ? cursorPos : formula.length;
    let after = formula.slice(pos);
    if (ghostSuggestion.insertionText.endsWith(')') && after.startsWith(')')) {
      after = after.slice(1);
    }
    const newFormula = formula.slice(0, pos) + ghostSuggestion.insertionText + after;
    setFormula(newFormula);
    const newCursor = pos + ghostSuggestion.insertionText.length;
    setCursorPos(newCursor);
    setTimeout(() => {
      if (inputRef.current) {
        inputRef.current.focus();
        inputRef.current.setSelectionRange(newCursor, newCursor);
      }
    }, 10);
  };

  const applySuggestion = (s: Suggestion) => {
    const pos = cursorPos ?? formula.length;
    const before = formula.slice(0, s.replaceStart);
    let insertText = s.insert;
    let after = formula.slice(pos).replace(/^[^\s+\-*/,)]*\]?\}?/, '');
    if (insertText.endsWith(')') && after.startsWith(')')) {
      after = after.slice(1);
    }
    const newFormula = before + insertText + after;
    setFormula(newFormula);

    const newCursor = before.length + insertText.length;
    setTimeout(() => {
      if (inputRef.current) {
        inputRef.current.focus();
        inputRef.current.setSelectionRange(newCursor, newCursor);
        setCursorPos(newCursor);
      }
    }, 10);
  };

  const handleKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    // Right Arrow or Tab accepts ghost autosuggestion
    if (ghostSuggestion && (e.key === 'ArrowRight' || e.key === 'Tab')) {
      const pos = inputRef.current?.selectionStart ?? cursorPos ?? formula.length;
      if (e.key === 'Tab' || pos >= formula.length) {
        e.preventDefault();
        acceptGhost();
        return;
      }
    }

    if (!suggestions.length) return;

    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setSelectedIndex(i => (i + 1) % suggestions.length);
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setSelectedIndex(i => (i - 1 + suggestions.length) % suggestions.length);
    } else if (e.key === 'Enter') {
      if (suggestions[selectedIndex]) {
        e.preventDefault();
        applySuggestion(suggestions[selectedIndex]);
      }
    } else if (e.key === 'Escape') {
      setShowSuggestions(false);
    }
  };

  // Resolve formula to valid DAX measure, handling {Sheet[Col(Mod)]}, English queries, series, and bare column names
  const resolved = useMemo((): { dax: string; tableId?: string; explain?: string; calculatedValue?: Value } => {
    let f = formula.trim().replace(/^=/, '');
    if (!f) return { dax: '' };

    // 1. Bare column name or table name typed by user (e.g. "salary", "gender", "employees")
    const cleanWord = f.toLowerCase();
    const isSingleWord = /^[A-Za-z0-9_.\s]+$/.test(cleanWord) && !cleanWord.includes('(') && !cleanWord.includes('{');
    if (isSingleWord) {
      for (const sc of sheetsAndColumns) {
        for (const col of sc.columns) {
          if (col.name.toLowerCase() === cleanWord || (cleanWord.length >= 3 && col.name.toLowerCase().includes(cleanWord))) {
            const colRef = `'${sc.name}'[${col.name}]`;
            const table = wb.tables.find(t => t.name.toLowerCase() === sc.name.toLowerCase());
            if (col.type === 'number') {
              const nums = getColumnNumbers(sc.name, col.name);
              const sum = nums.reduce((a, b) => a + b, 0);
              return { dax: `SUM(${colRef})`, tableId: table?.id, explain: `Sum of ${col.name}`, calculatedValue: table?.big ? sum : undefined };
            } else {
              return { dax: `DISTINCTCOUNT(${colRef})`, tableId: table?.id, explain: `Distinct count of ${col.name}` };
            }
          }
        }
        if (sc.name.toLowerCase() === cleanWord) {
          const numCol = sc.columns.find(c => c.type === 'number');
          const dax = numCol ? `SUM('${sc.name}'[${numCol.name}])` : `COUNTROWS('${sc.name}')`;
          const table = wb.tables.find(t => t.name.toLowerCase() === sc.name.toLowerCase());
          return { dax, tableId: table?.id, explain: numCol ? `Total ${numCol.name}` : `Total rows in ${sc.name}` };
        }
      }
    }

    // 2. WEIGHTEDAVG(valCol, weightCol)
    const weightedMatch = f.match(/WEIGHTEDAVG\s*\(\s*([^,]+)\s*,\s*([^)]+)\s*\)/i);
    if (weightedMatch) {
      const vRaw = weightedMatch[1].trim();
      const wRaw = weightedMatch[2].trim();

      const vInner = vRaw.match(/\{([^\[]+)\[([^\]\(\)]+)/);
      const wInner = wRaw.match(/\{([^\[]+)\[([^\]\(\)]+)/);

      if (vInner && wInner) {
        const vTable = vInner[1].trim();
        const vCol = vInner[2].trim();
        const wTable = wInner[1].trim();
        const wCol = wInner[2].trim();

        const vNums = getColumnNumbers(vTable, vCol);
        const wNums = getColumnNumbers(wTable, wCol);
        let numSum = 0;
        let denomSum = 0;
        const len = Math.min(vNums.length, wNums.length);
        for (let i = 0; i < len; i++) {
          if (!isNaN(vNums[i]) && !isNaN(wNums[i])) {
            numSum += vNums[i] * wNums[i];
            denomSum += wNums[i];
          }
        }
        const val = denomSum !== 0 ? numSum / denomSum : 0;
        const table = wb.tables.find(t => t.name.toLowerCase() === vTable.toLowerCase());
        const tName = table ? table.name : vTable;
        return {
          dax: `DIVIDE(SUMX('${tName}', '${tName}'[${vCol}] * '${tName}'[${wCol}]), SUM('${tName}'[${wCol}]))`,
          tableId: table?.id,
          explain: `Weighted average of ${vCol} weighted by ${wCol}`,
          calculatedValue: table?.big ? val : undefined,
        };
      }

      // Range arguments e.g. WEIGHTEDAVG(A2:A20, B2:B20)
      const activeSh = activeSheet || wb.sheets[0];
      const vNums = getRangeNumbers(vRaw, activeSh);
      const wNums = getRangeNumbers(wRaw, activeSh);
      if (vNums.length > 0 && wNums.length > 0) {
        let numSum = 0;
        let denomSum = 0;
        const len = Math.min(vNums.length, wNums.length);
        for (let i = 0; i < len; i++) {
          numSum += vNums[i] * wNums[i];
          denomSum += wNums[i];
        }
        const val = denomSum !== 0 ? numSum / denomSum : 0;
        const vRef = seriesRefs('', '', vRaw) ?? vRaw, wRef = seriesRefs('', '', wRaw) ?? wRaw;
        return {
          dax: `WEIGHTEDAVG(${vRef}, ${wRef})`,
          explain: `Weighted average of range ${vRaw} by ${wRaw}`,
          calculatedValue: Number.isFinite(val) ? undefined : val,
        };
      }
    }

    // 3a. SumAll / All-rows outer functions (SumAllC, SumAllR, SumAll, MaxAllC, MaxAllR, etc.)
    const sumAllMatch = f.match(/^(SUMALL|SUMALLC|SUMALLR|AVGALL|AVGALLC|AVGALLR|MAXALL|MAXALLC|MAXALLR|MINALL|MINALLC|MINALLR|COUNTALL|COUNTALLC|COUNTALLR)\s*\(\s*(\{[^{}]+\})\s*\)$/i);
    if (sumAllMatch) {
      const rawFn = sumAllMatch[1].toUpperCase();
      const refPart = sumAllMatch[2];
      const innerRefMatch = refPart.match(/\{([^\[]+)\[([^\]\(\)]+)/);
      const tName = innerRefMatch ? innerRefMatch[1].trim() : '';
      const cName = innerRefMatch ? innerRefMatch[2].trim() : '';
      const colNums = getColumnNumbers(tName, cName);
      const table = wb.tables.find(t => t.name.toLowerCase() === tName.toLowerCase());
      const bt = table?.big ? bigColumnTotals(table, cName) : undefined;
      const totalRowCount = table?.big ? table.big.rows : colNums.length;

      let fn = 'SUM';
      let val = 0;
      if (bt) {
        if (rawFn.startsWith('SUM')) { fn = 'SUM'; val = bt.sum ?? 0; }
        else if (rawFn.startsWith('AVG')) { fn = 'AVERAGE'; val = bt.nums ? (bt.sum ?? 0) / bt.nums : 0; }
        else if (rawFn.startsWith('MAX')) { fn = 'MAX'; val = bt.max ?? 0; }
        else if (rawFn.startsWith('MIN')) { fn = 'MIN'; val = bt.min ?? 0; }
        else if (rawFn.startsWith('COUNT')) { fn = 'COUNT'; val = bt.filled; }
      } else if (rawFn.startsWith('SUM')) {
        fn = 'SUM';
        val = colNums.reduce((a, b) => a + b, 0);
      } else if (rawFn.startsWith('AVG')) {
        fn = 'AVERAGE';
        val = colNums.length ? colNums.reduce((a, b) => a + b, 0) / colNums.length : 0;
      } else if (rawFn.startsWith('MAX')) {
        fn = 'MAX';
        val = colNums.length ? maxOf(colNums) : 0;
      } else if (rawFn.startsWith('MIN')) {
        fn = 'MIN';
        val = colNums.length ? minOf(colNums) : 0;
      } else if (rawFn.startsWith('COUNT')) {
        fn = 'COUNT';
        val = colNums.length;
      }
      return {
        dax: `${fn}('${table ? table.name : tName}'[${cName}])`,
        tableId: table?.id,
        explain: `${rawFn} across entire column ${cName} (all ${totalRowCount.toLocaleString()} rows)`,
        calculatedValue: bt ? val : undefined,
      };
    }

    // 3b. Series with range or cells: e.g. SUM({Employees[Salary]}, a1:a17) or SUM({Employees[Salary]}, a1, a5, a7)
    const seriesMatch = f.match(/^(AVERAGE|AVG|SUM|COUNT|MAX|MIN|MEDIAN)\s*\(\s*(\{[^{}]+\})\s*,\s*([^)]+)\s*\)$/i);
    if (seriesMatch) {
      const rawFn = seriesMatch[1].toUpperCase();
      let fn = rawFn;
      if (fn.startsWith('SUM')) fn = 'SUM';
      else if (fn.startsWith('AVG')) fn = 'AVERAGE';
      else if (fn.startsWith('COUNT')) fn = 'COUNT';
      else if (fn.startsWith('MAX')) fn = 'MAX';
      else if (fn.startsWith('MIN')) fn = 'MIN';
      else if (fn === 'MEDIAN') fn = 'MEDIAN';

      const refPart = seriesMatch[2];
      const seriesPart = seriesMatch[3].trim();

      const innerRefMatch = refPart.match(/\{([^\[]+)\[([^\]\(\)]+)/);
      const tName = innerRefMatch ? innerRefMatch[1].trim() : '';
      const cName = innerRefMatch ? innerRefMatch[2].trim() : '';

      const combined = getSeriesNumbers(tName, cName, seriesPart);

      const table = wb.tables.find(t => t.name.toLowerCase() === tName.toLowerCase());
      const refs = seriesRefs(tName, cName, seriesPart);
      if (refs) {
        return {
          dax: `${fn}(${refs})`,
          tableId: table?.id,
          explain: `${fn} of ${cName} for the cells ${seriesPart}`,
        };
      }
      return {
        dax: `${fn}('${table ? table.name : tName}'[${cName}], ${seriesPart})`,
        tableId: table?.id,
        explain: `${fn} of ${cName} for series (${seriesPart}): ${combined.length} cell${combined.length === 1 ? '' : 's'}`,
        calculatedValue: new CellError('#REF!', `Couldn't read the cells "${seriesPart}". Use rows like E2:E17 or E2, E5, E8.`),
      };
    }

    // 3c. Single-argument SUM/AVERAGE/etc. without series: user must mention series of cells or use SumAllC
    const singleArgFnMatch = f.match(/^(AVERAGE|AVG|SUM|COUNT|MAX|MIN|MEDIAN)\s*\(\s*(\{[^{}]+\})\s*\)$/i);
    if (singleArgFnMatch) {
      const rawFn = singleArgFnMatch[1].toUpperCase();
      let fn = rawFn;
      if (fn.startsWith('SUM')) fn = 'SUM';
      else if (fn.startsWith('AVG')) fn = 'AVERAGE';
      else if (fn.startsWith('COUNT')) fn = 'COUNT';
      else if (fn.startsWith('MAX')) fn = 'MAX';
      else if (fn.startsWith('MIN')) fn = 'MIN';
      else if (fn === 'MEDIAN') fn = 'MEDIAN';

      const refPart = singleArgFnMatch[2];
      const innerRefMatch = refPart.match(/\{([^\[]+)\[([^\]\(\)]+)/);
      const tName = innerRefMatch ? innerRefMatch[1].trim() : '';
      const cName = innerRefMatch ? innerRefMatch[2].trim() : '';
      const table = wb.tables.find(t => t.name.toLowerCase() === tName.toLowerCase());

      return {
        dax: `${fn}('${table ? table.name : tName}'[${cName}])`,
        tableId: table?.id,
        explain: `${fn} of ${cName} over all rows. To use only some rows, add the cells: ${fn}({${tName}[${cName}]}, E2:E17).`,
      };
    }

    // 3d. Direct sheet cells without {Sheet[Col]}: e.g. SUM(A1:A17) or SUM(a1, a5, a7)
    const directSheetSeries = f.match(/^(AVERAGE|AVG|SUM|COUNT|MAX|MIN|MEDIAN)\s*\(\s*([A-Za-z0-9:!$,\s]+)\s*\)$/i);
    if (directSheetSeries && !f.includes('{')) {
      const rawFn = directSheetSeries[1].toUpperCase();
      let fn = rawFn;
      if (fn.startsWith('SUM')) fn = 'SUM';
      else if (fn.startsWith('AVG')) fn = 'AVERAGE';
      else if (fn.startsWith('COUNT')) fn = 'COUNT';
      else if (fn.startsWith('MAX')) fn = 'MAX';
      else if (fn.startsWith('MIN')) fn = 'MIN';
      else if (fn === 'MEDIAN') fn = 'MEDIAN';

      const seriesPart = directSheetSeries[2].trim();
      const refs = seriesRefs('', '', seriesPart);
      if (refs) return { dax: `${fn}(${refs})`, explain: `${fn} of the cells ${seriesPart} on ${activeSheet?.name ?? 'the sheet'}` };
      const combined = getSeriesNumbers('', '', seriesPart);
      let val: number = 0;
      if (fn === 'SUM') val = combined.reduce((a, b) => a + b, 0);
      else if (fn === 'AVERAGE') val = combined.length ? combined.reduce((a, b) => a + b, 0) / combined.length : 0;
      else if (fn === 'COUNT') val = combined.length;
      else if (fn === 'MAX') val = combined.length ? maxOf(combined) : 0;
      else if (fn === 'MIN') val = combined.length ? minOf(combined) : 0;
      else if (fn === 'MEDIAN') {
        const sorted = [...combined].sort((a, b) => a - b);
        const mid = Math.floor(sorted.length / 2);
        val = sorted.length % 2 !== 0 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
      }
      return {
        dax: `${fn}(${seriesPart})`,
        explain: `${fn} of sheet cells (${seriesPart}): ${combined.length} cells`,
        calculatedValue: val,
      };
    }

    // 4. Resolve custom {SheetOrTable[Column(Modifier)]} syntax (handling SumAllC, SumAllR, MaxAllC, MaxAllR, etc.)
    if (f.includes('{') && f.includes('}')) {
      f = f.replace(/\{([^\[]+)\[([^\]\(\)]+)(?:\(([^)]+)\))?\]\}/g, (_, targetName, colName, modifier) => {
        const tName = String(targetName).trim();
        const cName = String(colName).trim();
        const mod = modifier ? String(modifier).trim().toLowerCase() : '';

        // Check if target is a registered table
        const table = wb.tables.find(t => t.name.toLowerCase() === tName.toLowerCase());
        if (table) {
          const ds = model.dataset(table.id);
          const col = ds?.headers.find(h => h.toLowerCase() === cName.toLowerCase()) || cName;

          if (mod.startsWith('sumallc') || mod === 'sumall' || mod.startsWith('sum(')) return `SUM('${table.name}'[${col}])`;
          if (mod.startsWith('sumallr')) return `SUM('${table.name}'[${col}])`;
          if (mod.startsWith('avgallc') || mod === 'avgall' || mod.startsWith('avg(') || mod.startsWith('average(')) return `AVERAGE('${table.name}'[${col}])`;
          if (mod.startsWith('avgallr')) return `AVERAGE('${table.name}'[${col}])`;
          if (mod.startsWith('countallc') || mod === 'countall' || mod.startsWith('count(')) return `COUNT('${table.name}'[${col}])`;
          if (mod.startsWith('countallr')) return `COUNT('${table.name}'[${col}])`;
          if (mod.startsWith('maxallc') || mod === 'maxall' || mod.startsWith('max(')) return `MAX('${table.name}'[${col}])`;
          if (mod.startsWith('maxallr')) return `MAX('${table.name}'[${col}])`;
          if (mod.startsWith('minallc') || mod === 'minall' || mod.startsWith('min(')) return `MIN('${table.name}'[${col}])`;
          if (mod.startsWith('minallr')) return `MIN('${table.name}'[${col}])`;
          if (mod.startsWith('medianallc') || mod === 'medianall') return `MEDIAN('${table.name}'[${col}])`;
          if (mod.startsWith('medianallr')) return `MEDIAN('${table.name}'[${col}])`;
          if (mod.startsWith('distinctallc') || mod.startsWith('distinctallr') || mod === 'distinctall' || mod.startsWith('distinct(')) return `DISTINCTCOUNT('${table.name}'[${col}])`;
          // one cell of the column, such as {Sales[Units(E2)]} or {Sales[Units(2)]}
          if (/^\$?[a-z]{0,3}\$?\d+$/.test(mod)) { const ref = seriesRefs(table.name, col, mod); if (ref) return ref; }

          // Default column reference for outer function
          return `'${table.name}'[${col}]`;
        }

        // Check if target is a worksheet
        const sheet = wb.sheets.find(s => s.name.toLowerCase() === tName.toLowerCase());
        if (sheet) {
          let colIdx = -1;
          const headerRow = sheet.rows[0] ?? [];
          for (let c = 0; c < headerRow.length; c++) {
            if (String(headerRow[c] ?? '').trim().toLowerCase() === cName.toLowerCase()) {
              colIdx = c;
              break;
            }
          }
          if (colIdx === -1 && /^[A-Za-z]+$/.test(cName)) {
            colIdx = lettersToCol(cName);
          }

          if (colIdx >= 0) {
            const assocTable = wb.tables.find(t => t.sheetId === sheet.id);
            if (assocTable) {
              const ds = model.dataset(assocTable.id);
              const col = ds?.headers.find(h => h.toLowerCase() === cName.toLowerCase()) || cName;
              return `SUM('${assocTable.name}'[${col}])`;
            }

            let sum = 0;
            let count = 0;
            let maxVal = -Infinity;
            let minVal = Infinity;
            const unique = new Set<string>();
            const maxR = Math.min(sheet.rows.length, 501);
            for (let r = 1; r < maxR; r++) {
              const v = sheet.rows[r]?.[colIdx];
              if (v !== null && v !== undefined && String(v).trim() !== '') {
                unique.add(String(v));
                const num = typeof v === 'number' ? v : parseFloat(String(v ?? ''));
                if (!isNaN(num)) {
                  sum += num;
                  count++;
                  if (num > maxVal) maxVal = num;
                  if (num < minVal) minVal = num;
                }
              }
            }
            if (mod.startsWith('distinctall') || mod.startsWith('distinct(')) {
              return String(unique.size);
            }
            if (mod.startsWith('avgall') || mod.startsWith('average(') || mod.startsWith('avg(')) {
              return count > 0 ? String(sum / count) : '0';
            }
            if (mod.startsWith('countall') || mod.startsWith('count(')) {
              return String(count);
            }
            if (mod.startsWith('maxall') || mod.startsWith('max(')) {
              return count > 0 ? String(maxVal) : '0';
            }
            if (mod.startsWith('minall') || mod.startsWith('min(')) {
              return count > 0 ? String(minVal) : '0';
            }
            return String(sum);
          }
        }

        return `'${tName}'[${cName}]`;
      });
    }

    // 5. Natural language or plain English query check
    const isPureDax = /^[A-Z_]+\s*\(|^VAR\s+|^\[[^\]]+\]|^\d+/.test(f.trim()) || /!\$?[A-Za-z]{1,3}\$?\d/.test(f);
    if (!isPureDax) {
      try {
        const draft = daxFromEnglish(model, f);
        if (draft?.dax && !draft.dax.startsWith('EVALUATE')) {
          return { dax: draft.dax, tableId: draft.tableId, explain: draft.explain };
        }
      } catch {
        // ignore
      }

      const lower = f.toLowerCase();
      const isAvg = /\b(average|avg|mean)\b/.test(lower);
      const isCount = /\b(count|headcount|number of)\b/.test(lower);

      for (const table of wb.tables) {
        const ds = model.dataset(table.id);
        if (!ds) continue;
        for (let i = 0; i < ds.headers.length; i++) {
          const h = ds.headers[i];
          const hNorm = h.toLowerCase();
          if (lower.includes(hNorm) || (hNorm.includes('employee') && lower.includes('employee')) || (hNorm.includes('count') && lower.includes('count'))) {
            const colRef = `'${table.name}'[${h}]`;
            if (ds.types[i] === 'number') {
              const agg = isAvg ? 'AVERAGE' : isCount ? 'COUNT' : 'SUM';
              return { dax: `${agg}(${colRef})`, tableId: table.id, explain: `${agg} of ${h}` };
            } else {
              return { dax: `DISTINCTCOUNT(${colRef})`, tableId: table.id, explain: `Distinct count of ${h}` };
            }
          }
        }
      }
    }

    return { dax: f };
  }, [formula, model, wb]);

  // Asynchronous DuckDB preview calculation for big tables
  const [bigPreview, setBigPreview] = useState<{ key: string; val: Value } | null>(null);

  useEffect(() => {
    let active = true;
    const f = resolved.dax.trim();
    if (!f) return;
    const referencedTable = wb.tables.find(t => t.big && (
      f.toLowerCase().includes(t.name.toLowerCase()) ||
      (t.id === tableId) ||
      (t.id === activeTable?.id)
    ));
    if (!referencedTable?.big) return;

    const timer = setTimeout(async () => {
      try {
        const { queryFrame } = await import('../../io/duck');
        const view = referencedTable.big!.view;
        const qid = (s: string) => `"${s.replace(/"/g, '""')}"`;

        if (/^COUNTROWS\b/i.test(f)) {
          if (active) setBigPreview({ key: f, val: referencedTable.big!.rows });
          return;
        }

        const aggMatch = f.match(/^(SUM|AVERAGE|AVG|MIN|MAX|COUNT|COUNTA|MEDIAN|DISTINCTCOUNT)\s*\(\s*(?:'[^']+'|[^\[]+)?\[([^\]]+)\](?:\s*,\s*([A-Za-z0-9:$,\s]+))?\s*\)$/i);
        if (aggMatch) {
          const fn = aggMatch[1].toUpperCase();
          const colName = aggMatch[2];
          const series = aggMatch[3];
          const aggSql =
            fn === 'SUM' ? `COALESCE(SUM(TRY_CAST(${qid(colName)} AS DOUBLE)), 0)` :
            fn === 'AVERAGE' || fn === 'AVG' ? `AVG(TRY_CAST(${qid(colName)} AS DOUBLE))` :
            fn === 'MIN' ? `MIN(TRY_CAST(${qid(colName)} AS DOUBLE))` :
            fn === 'MAX' ? `MAX(TRY_CAST(${qid(colName)} AS DOUBLE))` :
            fn === 'COUNT' ? `COUNT(TRY_CAST(${qid(colName)} AS DOUBLE))` :
            fn === 'COUNTA' ? `COUNT(NULLIF(CAST(${qid(colName)} AS VARCHAR), ''))` :
            fn === 'MEDIAN' ? `MEDIAN(TRY_CAST(${qid(colName)} AS DOUBLE))` :
            `COUNT(DISTINCT ${qid(colName)})`;

          let sql: string;
          if (series) {
            const m = series.trim().match(/^(\$?[A-Za-z]+)?\$?(\d+)\s*:\s*(\$?[A-Za-z]+)?\$?(\d+)$/i);
            if (m) {
              const r1 = parseInt(m[2], 10);
              const r2 = parseInt(m[4], 10);
              const rMin = Math.min(r1, r2);
              const rMax = Math.max(r1, r2);
              const dataStart = referencedTable.headerRow + 2;
              const offset = Math.max(0, rMin - dataStart);
              const limit = Math.max(1, rMax - rMin + 1);
              sql = `SELECT ${aggSql} FROM (SELECT ${qid(colName)} FROM ${qid(view)} LIMIT ${limit} OFFSET ${offset}) AS sub`;
            } else {
              sql = `SELECT ${aggSql} FROM ${qid(view)}`;
            }
          } else {
            sql = `SELECT ${aggSql} FROM ${qid(view)}`;
          }

          const res = await queryFrame(sql);
          const raw = res.rows[0]?.[0];
          const val = typeof raw === 'bigint' ? Number(raw) : (typeof raw === 'number' ? raw : Number(raw ?? 0));
          if (active) setBigPreview({ key: f, val });
          return;
        }

        const weightedMatch = f.match(/DIVIDE\s*\(\s*SUMX\s*\(\s*(?:'[^']+'|[^,]+)\s*,\s*(?:'[^']+'|[^\[]+)?\[([^\]]+)\]\s*\*\s*(?:'[^']+'|[^\[]+)?\[([^\]]+)\]\s*\)\s*,\s*SUM\s*\(\s*(?:'[^']+'|[^\[]+)?\[([^\]]+)\]\s*\)\s*\)/i);
        if (weightedMatch) {
          const col1 = weightedMatch[1];
          const col2 = weightedMatch[2];
          const wCol = weightedMatch[3];
          const sql = `SELECT COALESCE(SUM(TRY_CAST(${qid(col1)} AS DOUBLE) * TRY_CAST(${qid(col2)} AS DOUBLE)) / NULLIF(SUM(TRY_CAST(${qid(wCol)} AS DOUBLE)), 0), 0) FROM ${qid(view)}`;
          const res = await queryFrame(sql);
          const raw = res.rows[0]?.[0];
          const val = typeof raw === 'bigint' ? Number(raw) : (typeof raw === 'number' ? raw : Number(raw ?? 0));
          if (active) setBigPreview({ key: f, val });
          return;
        }
      } catch {
        // ignore errors
      }
    }, 120);

    return () => {
      active = false;
      clearTimeout(timer);
    };
  }, [resolved.dax, tableId, activeTable, wb.tables]);

  // Live preview evaluation
  const preview: Value = useMemo(() => {
    if (bigPreview && bigPreview.key === resolved.dax.trim()) {
      return bigPreview.val;
    }
    if (resolved.calculatedValue !== undefined && resolved.calculatedValue !== null) {
      return resolved.calculatedValue;
    }
    const f = resolved.dax.trim();
    if (!f) return null;
    if (/^-?\d+(\.\d+)?$/.test(f)) {
      return parseFloat(f);
    }
    if (/^[0-9+\-*/().\s]+$/.test(f)) {
      try {
        const val = Function(`"use strict"; return (${f});`)();
        if (typeof val === 'number' && !isNaN(val)) return val;
      } catch {
        // fall through
      }
    }
    try {
      return model.evalMeasure(f, []);
    } catch (err: unknown) {
      return new CellError('#VALUE!', err instanceof Error ? err.message : String(err));
    }
  }, [resolved.dax, resolved.calculatedValue, bigPreview, model]);

  const handleSave = () => {
    const cleanName = name.trim();
    const cleanFormula = resolved.dax.trim() || formula.trim().replace(/^=/, '');
    if (!cleanName || !cleanFormula) return;

    const tId = resolved.tableId || tableId || wb.tables[0]?.id || '';
    const newMeasure: Measure = {
      id: newId('ms'),
      name: cleanName,
      tableId: tId,
      formula: cleanFormula,
      format,
      description: resolved.explain || 'Derived KPI / custom formula',
    };

    useStore.getState().commit('Add derived KPI measure', w => ({
      ...w,
      measures: [...w.measures, newMeasure],
    }));

    // If opened from a visual, bind it immediately
    if (opts.visualId) {
      const v = wb.reports.flatMap(r => r.pages).flatMap(p => p.visuals).find(x => x.id === opts.visualId);
      if (v) {
        if (opts.target === 'subKpi') {
          const subId = newId('skpi');
          const existing = v.format.subKpis ?? [];
          useStore.getState().updateVisual(v.id, x => ({
            ...x,
            layout: { ...x.layout, h: Math.max(x.layout.h, 4), w: Math.max(x.layout.w, 4) },
            format: {
              ...x.format,
              subKpis: [...existing, { id: subId, title: cleanName, field: { measure: newMeasure.id } }],
            },
          }), 'Add derived sub-KPI');
        } else if (opts.target === 'secondary') {
          useStore.getState().updateVisual(v.id, x => ({
            ...x,
            secondary: [{ measure: newMeasure.id }],
          }), 'Set derived KPI target');
        } else {
          useStore.getState().updateVisual(v.id, x => ({
            ...x,
            values: [{ measure: newMeasure.id }],
          }), 'Set derived KPI value');
        }
      }
    }

    useStore.getState().toast(`Derived KPI "${cleanName}" created and ready to use!`, 'success');
    onClose();
  };

  return (
    <Modal
      title="Create Custom & Derived KPI"
      onClose={onClose}
      width={620}
      footer={
        <>
          <Btn onClick={onClose}>Cancel</Btn>
          <Btn variant="primary" onClick={handleSave} disabled={!name.trim() || !formula.trim() || isError(preview)}>
            <Check className="h-4 w-4" />Save & Use Derived KPI
          </Btn>
        </>
      }
    >
      <div className="space-y-4">
        <div className="rounded-lg bg-blue-50/70 p-2.5 text-xs text-blue-900 border border-blue-100">
          <div className="flex items-center gap-1.5 font-semibold">
            <Lightbulb className="h-3.5 w-3.5 text-blue-600" />
            <span>Smart Custom KPI Syntax:</span>
          </div>
          <p className="mt-1 leading-relaxed">
            Series of cells: <code className="bg-blue-100 px-1 py-0.5 rounded font-mono">{`SUM({Sheet[Col]}, ColLetter2:ColLetter17)`}</code>, <code className="bg-blue-100 px-1 py-0.5 rounded font-mono">{`SUM({Sheet[Col]}, ColLetter2, ColLetter5, ColLetter10)`}</code>. Entire column (All rows): <code className="bg-blue-100 px-1 py-0.5 rounded font-mono">{`SumAllC({Sheet[Col]})`}</code>, <code className="bg-blue-100 px-1 py-0.5 rounded font-mono">{`MaxAllC({Sheet[Col]})`}</code>, or <code className="bg-blue-100 px-1 py-0.5 rounded font-mono">{`{Sheet[Col(SumAllC)]}`}</code>.
          </p>
        </div>

        <div className="grid grid-cols-2 gap-3">
          <Field label="KPI / Measure Name">
            <input
              type="text"
              autoFocus
              value={name}
              onChange={e => setName(e.target.value)}
              placeholder="e.g. Weighted_Profit_KPI"
              className="w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-primary-500"
            />
          </Field>
          <Field label="Format">
            <Select
              value={formatType}
              onChange={v => setFormatType(v as typeof formatType)}
              options={[
                { value: 'curr_whole', label: `Currency (Whole)` },
                { value: 'curr_2dp',   label: `Currency (2dp)` },
                { value: 'whole',      label: 'Whole Number' },
                { value: 'decimal',    label: 'Decimal (2dp)' },
                { value: 'pct',        label: 'Percentage' },
                { value: 'general',    label: 'General' },
              ]}
            />
          </Field>
        </div>

        {/* Currency symbol picker - shown only when a Currency format is active */}
        {isCurrencyFormat && (
          <div className="flex items-center gap-3 rounded-lg border border-amber-200 bg-amber-50/60 px-3 py-2 dark:border-amber-800/40 dark:bg-amber-950/20">
            <span className="text-xs font-semibold text-amber-700 dark:text-amber-400 whitespace-nowrap">Currency Symbol:</span>
            <div className="flex flex-wrap gap-1.5">
              {[
                { sym: '$',  label: '$ USD' },
                { sym: '€',  label: '€ EUR' },
                { sym: '£',  label: '£ GBP' },
                { sym: '¥',  label: '¥ JPY' },
                { sym: '₹',  label: '₹ INR' },
                { sym: '₩',  label: '₩ KRW' },
                { sym: '₪',  label: '₪ ILS' },
                { sym: '₣',  label: '₣ CHF' },
                { sym: '₦',  label: '₦ NGN' },
                { sym: '₽',  label: '₽ RUB' },
              ].map(({ sym, label }) => (
                <button
                  key={sym}
                  type="button"
                  title={label}
                  onClick={() => setCurrencySymbol(sym)}
                  className={[
                    'min-w-[2rem] rounded border px-2 py-0.5 text-sm font-bold transition-colors',
                    currencySymbol === sym
                      ? 'border-amber-500 bg-amber-500 text-white shadow-sm'
                      : 'border-amber-200 bg-white text-amber-700 hover:bg-amber-100 dark:border-amber-700 dark:bg-slate-800 dark:text-amber-300 dark:hover:bg-amber-900/30',
                  ].join(' ')}
                >
                  {sym}
                </button>
              ))}
            </div>
            <span className="ml-auto text-[11px] text-amber-600 dark:text-amber-400 font-mono">
              Preview: <strong>{currencySymbol}1,234</strong>
            </span>
          </div>
        )}

        <div className="relative">
          <Field label="Formula" hint="Start typing { or column name to see recommendations" group>
            <div className="relative">
              {/* Ghost inline autosuggestion in light color */}
              {ghostSuggestion && (
                <div
                  className="pointer-events-none absolute inset-0 flex items-center px-3 py-1.5 font-mono text-sm overflow-hidden select-none z-0"
                  aria-hidden="true"
                >
                  <span className="invisible whitespace-pre">{formula.slice(0, cursorPos ?? formula.length)}</span>
                  <span
                    onClick={acceptGhost}
                    className="pointer-events-auto cursor-pointer text-slate-400 dark:text-slate-500 hover:text-primary-600 font-mono font-medium transition-colors whitespace-pre"
                    title="Click or press Right Arrow [→] or [Tab] to autofill"
                  >
                    {ghostSuggestion.ghostText}
                  </span>
                </div>
              )}

              <input
                ref={inputRef}
                type="text"
                spellCheck={false}
                value={formula}
                onFocus={e => {
                  setCursorPos(e.target.selectionStart ?? e.target.value.length);
                  setShowSuggestions(true);
                }}
                onChange={e => {
                  setFormula(e.target.value);
                  setCursorPos(e.target.selectionStart);
                  setShowSuggestions(true);
                }}
                onKeyDown={handleKeyDown}
                onClick={e => {
                  setCursorPos((e.target as HTMLInputElement).selectionStart);
                  setShowSuggestions(true);
                }}
                onKeyUp={e => setCursorPos((e.target as HTMLInputElement).selectionStart)}
                placeholder={`e.g. WEIGHTEDAVG({${defaultTargetName}[Salary]}, {${defaultTargetName}[Performance]})`}
                className={cx(
                  'w-full rounded-md border border-slate-300 px-3 py-1.5 font-mono text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-primary-500 relative z-10',
                  ghostSuggestion ? 'bg-transparent' : 'bg-white'
                )}
              />

              {/* Autocomplete Recommendations Dropdown directly anchored to input */}
              {suggestions.length > 0 && (
                <div className="absolute z-50 left-0 right-0 top-full mt-1 max-h-72 overflow-y-auto rounded-lg border border-slate-200 bg-white shadow-xl dark:border-slate-700 dark:bg-slate-800 animate-in fade-in slide-in-from-top-1 duration-150">
                  <div className="sticky top-0 z-10 bg-slate-50 px-3 py-1.5 text-[11px] font-semibold text-slate-500 border-b border-slate-100 dark:bg-slate-800/95 dark:border-slate-700 flex items-center justify-between backdrop-blur-sm">
                    <span>Recommendations ({suggestions.length} available - scroll down to see all)</span>
                    <span className="text-[10px] text-slate-400">Esc to dismiss</span>
                  </div>
                  <div className="py-1 divide-y divide-slate-100/60 dark:divide-slate-700/40">
                    {suggestions.map((s, idx) => (
                      <button
                        key={idx}
                        type="button"
                        onClick={() => applySuggestion(s)}
                        className={cx(
                          'w-full text-left px-3 py-2 text-xs flex items-center justify-between transition-colors',
                          idx === selectedIndex
                            ? 'bg-primary-50 text-primary-900 dark:bg-primary-950/50 dark:text-primary-200 font-medium'
                            : 'text-slate-700 hover:bg-slate-50 dark:text-slate-300 dark:hover:bg-slate-700/50'
                        )}
                      >
                        <div className="flex items-center gap-2 truncate">
                          {s.type === 'sheet' ? (
                            <Layers className="h-3.5 w-3.5 text-blue-500 shrink-0" />
                          ) : (
                            <Table2 className="h-3.5 w-3.5 text-emerald-500 shrink-0" />
                          )}
                          <span className="font-mono truncate">{s.title}</span>
                          <span className="text-[11px] text-slate-400 truncate font-normal">({s.detail})</span>
                        </div>
                        <span className="text-[10px] px-1.5 py-0.5 rounded font-mono bg-slate-100 text-slate-600 dark:bg-slate-700 dark:text-slate-300 shrink-0">
                          {s.badge}
                        </span>
                      </button>
                    ))}
                  </div>
                </div>
              )}
            </div>

            {/* Clickable Ghost Recommendation Pill */}
            {ghostSuggestion && (
              <div className="mt-1.5 flex items-center justify-between text-xs animate-in fade-in">
                <div className="flex items-center gap-1.5">
                  <span className="text-slate-500 flex items-center gap-1 text-[11px] font-medium">
                    <Sparkles className="h-3.5 w-3.5 text-amber-500" />
                    Auto-suggestion:
                  </span>
                  <button
                    type="button"
                    onClick={acceptGhost}
                    className="inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md bg-blue-50 hover:bg-blue-100 text-blue-700 border border-blue-200 font-mono text-xs font-semibold cursor-pointer transition-all shadow-2xs group"
                    title="Click or press Right Arrow [→] or [Tab] to fill"
                  >
                    <span>{ghostSuggestion.ghostText.trim()}</span>
                    <span className="text-[10px] text-blue-500 font-normal group-hover:underline">
                      (Press [→] Right Arrow or [Tab] to fill)
                    </span>
                  </button>
                </div>
              </div>
            )}

            {resolved.dax && resolved.dax !== formula.trim() && (
              <div className="mt-1.5 flex items-center gap-1.5 rounded bg-violet-50/80 px-2 py-1 text-xs text-violet-700 font-mono">
                <Sparkles className="h-3.5 w-3.5 shrink-0 text-violet-600" />
                <span className="truncate">Interpreted DAX: <strong>{resolved.dax}</strong></span>
              </div>
            )}
          </Field>

          {/* Quick Modern Formula Chips */}
          <div className="mt-2.5 flex flex-wrap items-center gap-1.5">
            <span className="text-[11px] font-semibold text-slate-500">Instant Formulas:</span>
            <button
              type="button"
              onClick={() => {
                const sc = sheetsAndColumns[0];
                const numCols = sc?.columns.filter(c => c.type === 'number') ?? [];
                const c1 = numCols[0]?.name || 'Salary';
                const c2 = numCols[1]?.name || 'Performance';
                setFormula(`WEIGHTEDAVG({${sc?.name || defaultTargetName}[${c1}]}, {${sc?.name || defaultTargetName}[${c2}]})`);
              }}
              className="rounded bg-emerald-50 px-2 py-0.5 text-xs font-medium text-emerald-700 hover:bg-emerald-100 border border-emerald-200/60"
            >
              WEIGHTEDAVG(Val, Wt)
            </button>
            <button
              type="button"
              onClick={() => {
                const sc = sheetsAndColumns[0];
                const c = sc?.columns.find(x => x.type === 'number') || sc?.columns[0];
                const target = sc?.name || defaultTargetName;
                const col = c?.name || 'Salary';
                const meta = findColumnMeta(wb, model, target, col);
                setFormula(`SUM({${target}[${col}]}, ${meta.defaultRange})`);
              }}
              className="rounded bg-violet-50 px-2 py-0.5 text-xs font-medium text-violet-700 hover:bg-violet-100 border border-violet-200/60"
            >
              SUM Series (Range)
            </button>
            <button
              type="button"
              onClick={() => {
                const sc = sheetsAndColumns[0];
                const c = sc?.columns.find(x => x.type === 'number') || sc?.columns[0];
                const target = sc?.name || defaultTargetName;
                const col = c?.name || 'Salary';
                const meta = findColumnMeta(wb, model, target, col);
                setFormula(`SUM({${target}[${col}]}, ${meta.defaultCells})`);
              }}
              className="rounded bg-violet-50 px-2 py-0.5 text-xs font-medium text-violet-700 hover:bg-violet-100 border border-violet-200/60"
            >
              SUM Series (Cells)
            </button>
            <button
              type="button"
              onClick={() => {
                const sc = sheetsAndColumns[0];
                const c = sc?.columns.find(x => x.type === 'number')?.name || sc?.columns[0]?.name || 'Salary';
                setFormula(`SumAllC({${sc?.name || defaultTargetName}[${c}]})`);
              }}
              className="rounded bg-purple-50 px-2 py-0.5 text-xs font-medium text-purple-700 hover:bg-purple-100 border border-purple-200/60"
            >
              SumAllC (All Rows)
            </button>
            <button
              type="button"
              onClick={() => {
                const sc = sheetsAndColumns[0];
                const c = sc?.columns.find(x => x.type === 'number')?.name || sc?.columns[0]?.name || 'Salary';
                setFormula(`MaxAllC({${sc?.name || defaultTargetName}[${c}]})`);
              }}
              className="rounded bg-sky-50 px-2 py-0.5 text-xs font-medium text-sky-700 hover:bg-sky-100 border border-sky-200/60"
            >
              MaxAllC
            </button>
            <button
              type="button"
              onClick={() => {
                const sc = sheetsAndColumns[0];
                const c = sc?.columns.find(x => x.type === 'number')?.name || sc?.columns[0]?.name || 'Salary';
                setFormula(`MaxAllR({${sc?.name || defaultTargetName}[${c}]})`);
              }}
              className="rounded bg-sky-50 px-2 py-0.5 text-xs font-medium text-sky-700 hover:bg-sky-100 border border-sky-200/60"
            >
              MaxAllR
            </button>
            <button
              type="button"
              onClick={() => {
                const sc = sheetsAndColumns[0];
                const c = sc?.columns.find(x => x.type === 'number') || sc?.columns[0];
                setFormula(`AVERAGE({${sc?.name || defaultTargetName}[${c?.name || 'Salary'}]}, ${c?.range || 'A2:A20'})`);
              }}
              className="rounded bg-indigo-50 px-2 py-0.5 text-xs font-medium text-indigo-700 hover:bg-indigo-100 border border-indigo-200/60"
            >
              Series Avg
            </button>
            <button
              type="button"
              onClick={() => {
                const sc = sheetsAndColumns[0];
                const c = sc?.columns.find(x => x.type === 'number') || sc?.columns[0];
                setFormula(`{${sc?.name || defaultTargetName}[${c?.name || 'Salary'}(Sum(${c?.range || 'A2:A20'}))]}`);
              }}
              className="rounded bg-violet-50 px-2 py-0.5 text-xs font-medium text-violet-700 hover:bg-violet-100 border border-violet-200/60"
            >
              Sum Range
            </button>
            <button
              type="button"
              onClick={() => {
                const sc = sheetsAndColumns[0];
                const c = sc?.columns.find(x => x.type === 'number') ?? sc?.columns[0];
                setFormula(`{${sc?.name || defaultTargetName}[${c?.name || 'A'}(2)]}`);
              }}
              className="rounded bg-violet-50 px-2 py-0.5 text-xs font-medium text-violet-700 hover:bg-violet-100 border border-violet-200/60"
            >
              Single Cell
            </button>
            <button
              type="button"
              onClick={() => {
                const sc = sheetsAndColumns[0];
                const nums = sc?.columns.filter(x => x.type === 'number') ?? [];
                const t = sc?.name || defaultTargetName;
                const a = nums[nums.length - 1]?.name ?? sc?.columns[0]?.name ?? 'A';
                const b = nums[0]?.name ?? sc?.columns[1]?.name ?? 'B';
                setFormula(`SAFE_DIVIDE({${t}[${a}(SumAllC)]}, {${t}[${b}(SumAllC)]}, 0)`);
              }}
              className="rounded bg-sky-50 px-2 py-0.5 text-xs font-medium text-sky-700 hover:bg-sky-100 border border-sky-200/60"
            >
              SAFE_DIVIDE
            </button>
            <button
              type="button"
              onClick={() => {
                const sc = sheetsAndColumns[0];
                const c = sc?.columns.find(x => x.type === 'number') ?? sc?.columns[0];
                const t = sc?.name || defaultTargetName;
                setFormula(`PCTCHANGE({${t}[${c?.name ?? 'A'}(2)]}, {${t}[${c?.name ?? 'A'}(3)]})`);
              }}
              className="rounded bg-amber-50 px-2 py-0.5 text-xs font-medium text-amber-700 hover:bg-amber-100 border border-amber-200/60"
            >
              PCTCHANGE
            </button>
          </div>
        </div>

        {/* Live Calculation Preview */}
        <div className={cx('rounded-xl border p-3.5 transition-colors', isError(preview) ? 'border-red-200 bg-red-50/70' : 'border-slate-200 bg-slate-50/90')}>
          <div className="flex items-center justify-between text-xs font-medium text-slate-500">
            <span className="flex items-center gap-1.5"><Sparkles className="h-3.5 w-3.5 text-violet-600" />Real-time Live Calculation Preview</span>
            <span className="text-[11px] font-mono">{format}</span>
          </div>
          <div className="mt-1.5 flex items-baseline gap-2">
            <span className={cx('text-2xl font-bold tabular-nums', isError(preview) ? 'text-red-600' : 'text-slate-900')}>
              {formula.trim() ? (isError(preview) ? preview.code : formatValue(preview, format).text || '(blank)') : 'Enter a formula above'}
            </span>
          </div>
          {isError(preview) && preview.detail && (
            <div className="mt-1 flex items-center gap-1 text-xs text-red-600">
              <AlertCircle className="h-3.5 w-3.5 shrink-0" />
              <span>{preview.detail}</span>
            </div>
          )}
        </div>
      </div>
    </Modal>
  );
}
