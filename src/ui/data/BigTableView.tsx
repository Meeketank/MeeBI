// A big table on screen: the rows stay in DuckDB and only the window being
// looked at is fetched (a few hundred rows at a time), so scrolling through ten
// million rows costs the same as scrolling through a thousand. Opening a big
// file runs in DuckDB's own worker with progress, so the page keeps answering.

import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { openExternal } from '../../security/links';
import { AlertTriangle, ArrowDownAZ, ArrowUpAZ, Check, ChevronDown, Download, Filter, FilterX, HardDrive, Layers, Link2, Pencil, Plus, RefreshCw, Search, Sigma, Sparkles, Trash2, X, Zap } from 'lucide-react';
import { useStore, renameFieldRefs, normalizeFormula, formulaError } from '../../store/store';
import { useUi } from '../../store/ui';
import { Btn, ContextMenu, Popover, cx, type MenuItem } from '../common';
import { askConfirm, askText } from '../ask';
import type { AggregationDef, DateLevel, Raw, Table } from '../../engine/types';
import { newId, colToLetters, lettersToCol, cellKey } from '../../engine/address';
import { duckType } from '../../engine/bigQuery';
import { LEVEL_LABEL } from '../../engine/model';
import { formatValue } from '../../engine/format';
import { addSheet, createTable, createWorkbook } from '../../engine/workbook';
import { BIG_PREVIEW_ROWS, bigPage, bigCount, bigCsv, bigDistinct, formulaType, readyBig, type BigView } from '../../io/bigTables';
import { downloadBlob } from '../../io/exporter';
import { bigVersion, formulaToSql, stepCountSql, typeKind, formulaCells, formulaColumns, baseColumns, bigCellKey, flashFillSql, flashSourceText, type BigCriterion } from '../../engine/bigEdits';
import { learn } from '../../engine/flashfill';
import { detectSeries } from '../../engine/fill';
import { shiftFormula } from '../../engine/formula/parser';
import { parseInput } from '../../engine/values';
import { NOT_EDITABLE, changeBig, freeName, misfit, newRowId, transformBig } from './bigActions';
import { SignatureHint, SuggestionList, useSuggestions, argNamesAt, type Suggestion } from '../grid/autocomplete';
import { toggleAbsolute } from '../grid/edit';
import { CellError, type BigCellChange, type CellStyle } from '../../engine/types';
import { splitDelimited } from '../../io/pasteParser';
import { Matrix } from '../../engine/formula/evaluator';
import { isDateFormat } from '../../engine/format';
import type { BigSource } from '../../io/duck';
import { setBigBridge, setBigActive, type BigBridge, type FindOptions, type GoToSpecialKind } from '../../store/bigBridge';
import { makeRowLayout, bigRowSizes, rowsInView, dropSheetRows, hasRowFormats, MAX_ROWS_PER_STEP, specialGrid, combine, pageBreakPositions, pageNumberAt } from '../../engine/bigRows';
import { outlineGroups, type OutlineGroup } from '../../engine/outline';
import { setStyles, DEFAULT_ROW_HEIGHT } from '../../engine/workbook';
import { textNumber } from '../../engine/errorCheck';
import { cellImage, imageCss } from '../../engine/cellImage';
import { listOptions } from '../../engine/validation';
import { pageSetupOf, pageContentHeight, pageContentWidth, moveBreak } from '../../engine/pagination';
import { CellCard } from '../grid/GridTools';
import { gridMenuItems } from '../grid/GridContextMenu';
import { toggleGroup } from '../grid/toolActions';
import { SheetObjectLayer } from '../grid/SheetObjects';
import { useTouchPan } from '../touchPan';
import { objectPanes, gridViewport } from '../grid/objectPanes';
import { fitRowHeights, withRowHeights } from '../grid/autofit';
import { rememberCopied } from '../grid/clipboard';
import { OutlineMark } from '../grid/ExcelTools';
import { readableOn } from '../../engine/color';
import { useAppearance } from '../shell/appearance';
import { validationAt, checkValidation, errorStyleOf } from '../../engine/validation';
import { bigRules, bigRuleStats, bigCellFormat, bigFormulaText } from './bigCondFormat';
import { currencyFormat, defaultCurrencyCode } from '../../engine/currency';
import { insertChart } from '../grid/SheetCharts';
import { appShortcut, sheetPointer, wheelZoom } from '../grid/appKeys';
import { measure } from '../grid/autofit';
import type { BigEdit, CondFormat, CondOp } from '../../engine/types';
import { cfTruthy } from '../grid/condFormat';
import { outlineBorder } from '../grid/actions';
import { borderCss, fillCss, textAlignCss, textSpanCss } from '../grid/cellCss';

const BASE_ROW_H = DEFAULT_ROW_HEIGHT;
const PAGE = 256;
const MAX_PAGES = 48;
/** Browsers cap how tall an element can be, so very long tables scroll on a scaled track. */
const MAX_TRACK = 12_000_000;
/** Empty rows and columns past the data, as on a sheet: typing in one adds a row or a column. */
const SPARE_ROWS = 30;
const SPARE_COLS = 4;
/** Records that can be frozen under the headings. */
const MAX_FROZEN_ROWS = 30;
/** The most rows a copy, paste, fill or clear of a block reads at once (whole columns have no limit). */
const BLOCK_ROWS = 200_000;
/** The most cells a copy puts on the clipboard (a million rows of five columns); beyond that, CSV download. */
const COPY_CELLS = 5_000_000;
/** Rows read from DuckDB at a time when a copy is longer than the screen. */
const COPY_CHUNK = 100_000;

const qid = (s: string) => '"' + s.replace(/"/g, '""') + '"';
const tsvCell = (t: string) => (/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t);

const qText = (s: string) => '"' + s.replace(/"/g, '""') + '"';

/**
 * A formula typed into one cell of a big table, worked out as a sheet formula: this row's columns
 * ([Units], [@Units], Sales[@Units]) read the row's values, and whole columns such as
 * SUM(Sales[Revenue]) are worked out by DuckDB over every row.
 */
async function workOutCell(formula: string, table: Table, row: Raw[] | null, rowAtPos?: (pos: number) => Raw[] | null): Promise<Raw | CellError> {
  const cols = table.big!.columns;
  const lit = (name: string, r?: Raw[] | null): string | null => {
    const i = cols.findIndex(c => c.name.toLowerCase() === name.trim().toLowerCase());
    if (i < 0) return null;
    const v = (r ?? row)?.[i] ?? null;
    if (v === null) return typeKind(cols[i].type) === 'text' ? '""' : '0';
    return typeof v === 'number' ? `(${v})` : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : qText(String(v));
  };
  const tname = table.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // Sales[@Units] or [Units] / [@Units] alone; Sales[Units] is the whole column
  const own = new RegExp(String.raw`(^|[^A-Za-z0-9_.\]])(?:${tname}\[@|\[@?)(?:\[([^\]]+)\]|([^\[\]]+))\]`, 'gi');
  let missing = '';
  // swap this row's columns for their values, outside quoted text
  let text = formula.split('"').map((part, k) => {
    if (k % 2 === 1) return part;
    return part.replace(own, (m, pre: string, a?: string, b?: string) => {
      const name = (a ?? b ?? '').trim();
      if (/^#/.test(name)) return m;
      const v = lit(name);
      if (v === null) { missing ||= name; return m; }
      return pre + v;
    });
  }).join('"');
  if (missing) return new CellError('#REF!', `There is no column called ${missing}`);

  // Replace column-spanning cell ranges like G2:G5000001 or G:G with table.name[col]
  // so DuckDB queries run over all millions of rows:
  text = text.split('"').map((part, k) => {
    if (k % 2 === 1) return part;
    return part.replace(/(^|[^A-Za-z0-9_!])([A-Za-z]{1,7})(\d*):([A-Za-z]{1,7})(\d*)/g, (m, pre, c1Str, r1Str, c2Str, r2Str) => {
      if (c1Str.toUpperCase() !== c2Str.toUpperCase()) return m;
      // only a range over every row is the whole column; G2:G10 stays as it is and is worked out on those rows
      if (r1Str || r2Str) {
        const a = parseInt(r1Str || '1', 10), b = parseInt(r2Str || '1', 10);
        const firstData = table.headerRow + 2, lastData = table.headerRow + 1 + table.big!.rows;
        if (!(Math.min(a, b) <= firstData && Math.max(a, b) >= lastData)) return m;
      }
      const cIdx = lettersToCol(c1Str) - table.c1;
      if (cIdx < 0 || cIdx >= cols.length) return m;
      const colName = cols[cIdx].name;
      const safeCol = /[^A-Za-z0-9_ ]/.test(colName) ? `[${colName}]` : colName;
      return `${pre}${table.name}[${safeCol}]`;
    });
  }).join('"');

  // Resolve single cell references like G5000001 to their row value if loaded:
  if (rowAtPos) {
    text = text.split('"').map((part, k) => {
      if (k % 2 === 1) return part;
      return part.replace(/(^|[^A-Za-z0-9_!:$])([A-Za-z]{1,7})(\d+)(?![:A-Za-z0-9_])/g, (m, pre, cStr, rStr) => {
        const cIdx = lettersToCol(cStr) - table.c1;
        if (cIdx < 0 || cIdx >= cols.length) return m;
        const sheetR = parseInt(rStr, 10);
        const p = sheetR - (table.headerRow + 2);
        const targetRow = rowAtPos(p);
        if (targetRow) {
          const v = lit(cols[cIdx].name, targetRow);
          if (v !== null) return pre + v;
        }
        return m;
      });
    }).join('"');
  }

  for (let tries = 0; tries < 3000; tries++) {
    const r = useStore.getState().engine.evaluateFormula(text, table.sheetId, 0, 0);
    const v = r instanceof Matrix ? r.rows[0]?.[0] ?? null : r;
    if (!(v instanceof CellError) || v.code !== '#GETTING_DATA') return v as Raw | CellError;
    await new Promise(res => setTimeout(res, 100));
  }
  return new CellError('#GETTING_DATA', 'This took too long to work out');
}

const size = (b: number) => (b > 1e9 ? `${(b / 1e9).toFixed(1)} GB` : b > 1e6 ? `${(b / 1e6).toFixed(1)} MB` : `${Math.max(1, Math.round(b / 1e3))} KB`);

/**
 * Open a CSV, Parquet or JSON file as a big table: DuckDB reads it in its worker (with progress on
 * the loading screen), a preview goes into a new sheet so the model knows the columns, and the
 * table is marked big so visuals and the grid go to DuckDB for the rows.
 */
export async function openBigTable(file: File, asNew = false): Promise<Table | null> {
  const s = useStore.getState();
  const ui = useUi.getState();
  ui.setLoading({ title: `Opening ${file.name}`, done: 0, stage: `Reading ${size(file.size)} in the background` });
  try {
    const d = await import('../../io/duck');
    const src = await d.openBigFile(file, undefined, (done, stage) => ui.setLoading({ done: done * 0.9, stage }));
    { const why = d.bigMemoryNotice(); if (why) useStore.getState().toast(why, 'info', undefined, 15_000); }
    ui.setLoading({ done: 0.92, stage: 'Reading a preview of the rows' });
    const preview = await d.queryFrame(`SELECT * FROM "${src.name.replace(/"/g, '""')}" LIMIT ${BIG_PREVIEW_ROWS}`);
    const table = addBigTable(src, preview.headers, preview.rows, preview.formats, asNew);
    ui.setLoading(null);
    s.toast(`${file.name}: ${src.rows.toLocaleString()} rows are in DuckDB${src.inMemory ? ', ready to edit' : ' (read from the file)'}. Visuals on it run there.`, 'success');
    // the copy kept in this browser starts at once, so a reload soon after still finds the table
    if (table) { void keep(table, file); void summarise(table); }
    return table;
  } catch (e) {
    ui.setLoading(null);
    s.toast(`Couldn't open ${file.name}: ${(e as Error).message}`, 'error');
    return null;
  }
}

/** Add and build summary tables in the background, so dashboards and Ask on millions of rows answer at once. */
async function summarise(table: Table) {
  try {
    if ((useStore.getState().wb.aggregations ?? []).some(a => a.tableId === table.id)) return;
    const { suggestAggregations, warmAggregations } = await import('../../io/bigTables');
    const defs = await suggestAggregations(table);
    if (!defs.length) return;
    useStore.getState().commit('Summary tables', wb => ({ ...wb, aggregations: [...(wb.aggregations ?? []), ...defs] }));
    await warmAggregations(table, defs);
  } catch (e) { console.warn('summary tables', e); }
}

/** Keep a copy in the browser's own storage, so the table is still there after a reload. */
async function keep(table: Table, file: File) {
  const { keepBigSource } = await import('../../io/duck');
  if (await keepBigSource(table.big!.view, file)) useStore.getState().toast(`${table.name} is kept in this browser, so it opens again after a reload without picking the file.`, 'info');
}

/** Put a big source into the workbook as a sheet holding the preview and a table marked big. */
export function addBigTable(src: BigSource, headers: string[], rows: Raw[][], formats?: (string | undefined)[], asNew = false): Table | null {
  const s = useStore.getState();
  // opened as a workbook of its own: named after the file, with no empty sheet beside it, so it
  // shows under its own name in Recent workbooks
  const fresh = asNew || !s.started;
  if (fresh) s.openWorkbook(createWorkbook(src.fileName.replace(/\.[^.]+$/, '') || 'Big table'));
  let made: Table | null = null;
  useStore.getState().commit(`Open ${src.fileName}`, wb => {
    const r0 = addSheet(wb, src.name, [headers, ...rows]);
    // the empty sheet a new workbook starts with goes
    const r = fresh ? { ...r0, wb: { ...r0.wb, sheets: r0.wb.sheets.filter(sh => sh.id === r0.sheet.id || sh.rows.some(row => row?.some(v => v !== null && v !== ''))) } } : r0;
    const colStyles = { ...r.sheet.colStyles };
    formats?.forEach((f, c) => { if (f) colStyles[c] = { ...(colStyles[c] ?? {}), nf: f }; });
    const w1 = { ...r.wb, sheets: r.wb.sheets.map(sh => (sh.id === r.sheet.id ? { ...sh, colStyles } : sh)) };
    const t = createTable(w1, r.sheet.id, { r1: 0, c1: 0, r2: Math.max(1, rows.length), c2: Math.max(0, headers.length - 1) }, src.name);
    made = { ...t.table, big: { view: src.name, fileName: src.fileName, kind: src.kind, rows: src.rows, fileRows: src.rows, bytes: src.bytes, columns: src.columns, inMemory: src.inMemory } };
    return { ...t.wb, tables: t.wb.tables.map(x => (x.id === t.table.id ? made! : x)) };
  });
  const sheetId = (made as Table | null)?.sheetId;
  if (sheetId) useStore.getState().setActiveSheet(sheetId);
  return made;
}

function pickFile(accept: string): Promise<File | null> {
  return new Promise(resolve => {
    const input = document.createElement('input');
    input.type = 'file'; input.accept = accept;
    input.onchange = () => resolve(input.files?.[0] ?? null);
    input.addEventListener('cancel', () => resolve(null));
    input.click();
  });
}

interface Page { rows: Raw[][]; rids: number[] }

/** The formulas of the last block copied from a big table, so a paste in MeeBI keeps them (the clipboard holds values). */
let copiedFormulas: { tableId: string; tsv: string; r1: number; c1: number; grid: (string | null)[][] } | null = null;

/** A cell given a formula by a block change: its value, and the formula it keeps. */
class WithFormula { constructor(readonly value: Raw, readonly formula: string) {} }

export function BigTableView({ table, paneId = 'main' }: { table: Table; /** which part of a split window this is */ paneId?: string }) {
  const big = table.big!;
  // the cells' text colour depends on the look: a switch between light and dark draws them again
  const dark = useAppearance(a => a.dark);
  // in a split window only the pane being worked in answers the ribbon, the formula bar and the keys
  const activePane = useUi(u => u.activePane);
  const isActive = paneId === activePane || !useUi.getState().splits[table.sheetId];
  const activeRef = useRef(isActive);
  activeRef.current = isActive;
  const box = useRef<HTMLDivElement>(null);
  // a finger scrolls the table held to one direction with a short glide, like the sheet (see touchPan.ts)
  useTouchPan(box);
  const editBox = useRef<HTMLInputElement>(null);
  const [view, setView] = useState({ top: 0, h: 600, left: 0, w: 900 });
  const [open, setOpen] = useState<boolean | null>(null);
  const [, bump] = useState(0);
  const [aggOpen, setAggOpen] = useState(false);
  const aggCount = useStore(s => (s.wb.aggregations ?? []).filter(a => a.tableId === table.id).length);
  const dateOrder = useStore(s => s.wb.settings.dateOrder);
  // sort levels (the first, then "then by"), as the Sort dialog sets them
  const [sorts, setSorts] = useState<{ col: string; desc: boolean }[]>([]);
  const sort = sorts[0] as BigView['sort'];
  const setSort = (v?: { col: string; desc: boolean }) => setSorts(v ? [v] : []);
  const [filter, setFilter] = useState<BigView['filter']>();
  // the filter's conditions (Ctrl+Shift+L, then a heading's filter button), as on a sheet
  const [where, setWhere] = useState<BigCriterion[]>([]);
  const [filterOn, setFilterOn] = useState(false);
  const [filterAt, setFilterAt] = useState<{ col: number; x: number; y: number } | null>(null);
  const [replaceOpen, setReplaceOpen] = useState(false);
  const [replText, setReplText] = useState('');
  const [fOpts, setFOpts] = useState<FindOptions>({ matchCase: false, whole: false, regex: false });
  const [filtered, setFiltered] = useState<number | null>(null);
  const [search, setSearch] = useState('');
  const [searchText, setSearchText] = useState('');
  const [sel, setSel] = useState<{ pos: number; col: number } | null>(null);
  const [rowSel, setRowSel] = useState<{ a: number; b: number } | null>(null);
  // the other corner of a block of cells, as on a sheet (none: just the active cell)
  const [corner, setCornerState] = useState<{ pos: number; col: number } | null>(null);
  const [fixed, setFixed] = useState<{ r1: number; r2: number; c1: number; c2: number } | null>(null);
  const setCorner: typeof setCornerState = v => { setFixed(null); setCornerState(v); };
  const dragging = useRef(false);
  const rowDrag = useRef(false);
  // the format painter is armed by a click on the cells and lets go of its format when the mouse is released
  const painterArmed = useRef(false);
  // the fill handle: the block it was dragged from, and the cell the pointer is over
  const filling = useRef<{ r1: number; r2: number; c1: number; c2: number } | null>(null);
  const [fillTo, setFillTo] = useState<{ pos: number; col: number } | null>(null);
  const finishFill = useRef<(() => void) | null>(null);
  const touchEnter = useRef<((pos: number, col: number) => void) | null>(null);
  useEffect(() => {
    const up = () => {
      dragging.current = false; rowDrag.current = false; pointingDrag.current = false;
      finishFill.current?.();
      if (painterArmed.current) { painterArmed.current = false; setTimeout(() => tools.current?.applyPainter(), 0); }
    };
    // a finger dragging the fill handle or a selection: find the cell under it (no mouseenter on touch)
    const move = (e: PointerEvent) => {
      if (e.pointerType === 'mouse' || !(filling.current || dragging.current || pointingDrag.current)) return;
      const el = document.elementFromPoint(e.clientX, e.clientY) as HTMLElement | null;
      const cell = el?.closest('[data-col]') as HTMLElement | null, row = el?.closest('[data-pos]') as HTMLElement | null;
      if (cell && row) touchEnter.current?.(Number(row.dataset.pos), Number(cell.dataset.col));
    };
    window.addEventListener('mouseup', up);
    window.addEventListener('pointerup', up);
    window.addEventListener('pointermove', move);
    return () => { window.removeEventListener('mouseup', up); window.removeEventListener('pointerup', up); window.removeEventListener('pointermove', move); };
  }, []);
  // typed: started by typing over the cell, so arrow keys finish it and move, as on a sheet
  const [editing, setEditingState] = useState<{ pos: number; col: number; text: string; caret: number; typed?: boolean } | null>(null);
  const [dodged, setDodged] = useState(false);
  useEffect(() => { setDodged(false); }, [editing?.pos, editing?.col]);
  const findBox = useRef<HTMLInputElement>(null);
  const [acIdx, setAcIdx] = useState(0);
  const [acOff, setAcOff] = useState(false);
  const caretTo = useRef<number | null>(null);
  // after a suggestion is picked, the caret goes to the end of what it put in
  useLayoutEffect(() => { if (caretTo.current !== null) { editBox.current?.setSelectionRange(caretTo.current, caretTo.current); caretTo.current = null; } });
  const sugg = useSuggestions(editing?.text ?? '', editing?.caret ?? 0);
  const editingRef = useRef(editing);
  const setEditing = (e: typeof editing) => { editingRef.current = e; setEditingState(e); };
  const [menu, setMenu] = useState<{ x: number; y: number; items: MenuItem[] } | null>(null);
  const pages = useRef(new Map<number, Page>());
  const asked = useRef(new Set<number>());
  const formats = useRef<(string | undefined)[]>([]);
  const gen = useRef(0);

  const version = `${bigVersion(big)}|${big.columns.map(c => c.name).join('\u0001')}|${JSON.stringify(sorts)}|${JSON.stringify(filter ?? null)}|${JSON.stringify(where)}|${search}`;
  const narrowed = !!filter || !!search || where.length > 0;
  const shown: BigView = { sort, thenBy: sorts.slice(1), filter, where, search };
  // the sheet's own settings: protection, hidden and frozen columns, and its formatting rules
  const sheetOf = useStore(s => s.wb.sheets.find(x => x.id === table.sheetId));
  const locked = !!sheetOf?.protected;
  const total = narrowed ? filtered ?? 0 : big.rows;
  const canEdit = !!big.inMemory && open === true && !locked;
  // past the last row and column there is room to type, as on a sheet
  const spareR = canEdit && !narrowed ? SPARE_ROWS : 0;
  const spareC = canEdit ? SPARE_COLS : 0;
  const span = total + spareR;
  const nCols = big.columns.length + spareC;

  // a change, undo, redo, sort or filter: the rows on screen are read again
  useEffect(() => {
    let live = true;
    pages.current.clear(); asked.current.clear(); gen.current++;
    setFiltered(null);
    void readyBig(table).then(async ok => {
      if (!live) return;
      if (ok) {
        // a table read from the file before can be edited once it is held in the engine's store on disk
        const editable = (await import('../../io/duck')).bigSourceEditable(big.view);
        if (editable !== !!big.inMemory) useStore.getState().commitQuiet('Big table', wb => ({ ...wb, tables: wb.tables.map(x => (x.id === table.id && x.big ? { ...x, big: { ...x.big, inMemory: editable } } : x)) }));
      }
      if (ok && (filter || search || where.length)) { const n = await bigCount(table, { filter, where, search }); if (live) setFiltered(n); }
      setOpen(ok);
      bump(n => n + 1);
    }).catch(e => { if (live) { setOpen(true); useStore.getState().toast(`The rows couldn't be read: ${(e as Error).message}`, 'error'); } });
    return () => { live = false; };
  }, [version]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    const el = box.current;
    if (!el) return;
    const ro = new ResizeObserver(() => setView(v => ({ ...v, h: el.clientHeight, w: el.clientWidth })));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  useEffect(() => { const t = setTimeout(() => setSearch(searchText.trim()), 350); return () => clearTimeout(t); }, [searchText]);

  useEffect(() => { if (editing) editBox.current?.focus(); }, [editing?.pos, editing?.col]); // eslint-disable-line react-hooks/exhaustive-deps

  // scaled scrolling: the track is at most MAX_TRACK pixels and maps onto every row
  // View → Zoom and the gridlines setting apply here as on a sheet
  const zoom = useUi(s => s.zoom);
  const errorChecking = useUi(s => s.errorChecking);
  const showFormulas = useUi(s => s.showFormulas);
  // Go To Special: the kind of cell marked in the selected columns (on every row), until Esc or Clear marks
  const [special, setSpecial] = useState<{ kind: GoToSpecialKind; c1: number; c2: number } | null>(null);
  const traceOn = useUi(s => s.traceCells !== null);
  useEffect(() => { if (!traceOn) setSpecial(null); }, [traceOn]);
  const painter = useUi(s => s.formatPainter);
  const pageBreakPreview = useUi(s => s.pageBreakPreview);
  const ROW_H = Math.round(BASE_ROW_H * zoom);
  const zs: React.CSSProperties = zoom === 1 ? {} : { fontSize: Math.round(12 * zoom), lineHeight: `${ROW_H}px` };
  // the field names are the sheet's heading row: its height is kept like any row's
  const [dragRow, setDragRow] = useState<{ pos: number; h: number } | null>(null);
  const HEAD_ROW = dragRow?.pos === -1 ? dragRow.h : Math.round((sheetOf?.rowHeights?.[table.headerRow] ?? BASE_ROW_H) * zoom);
  const HEAD_H = ROW_H + HEAD_ROW; // the column letters, then the field names (row 1 of the sheet)
  // row heights and hidden rows are kept on the table's sheet under the row each record is shown on
  const firstRow = table.headerRow + 1;
  const sizes = useMemo(() => {
    const m = bigRowSizes(sheetOf, firstRow, span, ROW_H, zoom);
    return m;
  }, [sheetOf?.rowHeights, sheetOf?.hiddenRows, firstRow, span, ROW_H, zoom]); // eslint-disable-line react-hooks/exhaustive-deps
  const layout = useMemo(() => makeRowLayout(span, ROW_H, dragRow && dragRow.pos >= 0 ? { ...sizes, [dragRow.pos]: dragRow.h } : sizes), [span, ROW_H, sizes, dragRow]);
  // frozen records stay under the headings while the others scroll (View → Freeze panes)
  const frozenRecs = Math.min(MAX_FROZEN_ROWS, span, Math.max(0, (sheetOf?.freeze?.rows ?? 0) - firstRow));
  const FH = layout.offset(frozenRecs);
  const availH = Math.max(0, view.h - HEAD_H - FH);
  const scrollH = Math.max(0, layout.total - FH);
  const trackH = Math.min(scrollH, MAX_TRACK);
  const range = Math.max(0, trackH - availH);
  const yTop = FH + (range > 0 ? Math.min(1, view.top / range) * Math.max(0, scrollH - availH) : 0);
  const first = Math.max(frozenRecs, layout.at(yTop));
  const shift = layout.offset(first) - yTop;
  const rowList = rowsInView(layout, first, availH - shift);
  const visible = Math.max(1, rowList.length);
  const lastShown = rowList[rowList.length - 1] ?? first;
  const frozenList = rowsInView(layout, 0, FH, MAX_FROZEN_ROWS).filter(p => p < frozenRecs);

  const fetchPages = useCallback(() => {
    if (!open) return;
    const p1 = Math.floor(first / PAGE), p2 = Math.floor(lastShown / PAGE);
    const wanted = frozenRecs ? [0, ...Array.from({ length: p2 - p1 + 1 }, (_, i) => p1 + i)] : Array.from({ length: p2 - p1 + 1 }, (_, i) => p1 + i);
    for (const p of wanted) {
      if (pages.current.has(p) || asked.current.has(p)) continue;
      asked.current.add(p);
      const g = gen.current;
      void bigPage(table, p * PAGE, PAGE, shown).then(f => {
        if (g !== gen.current) return;
        formats.current = f.formats ?? [];
        pages.current.set(p, { rows: f.rows, rids: f.rids });
        asked.current.delete(p);
        // keep memory flat: forget the pages furthest from where the user is
        if (pages.current.size > MAX_PAGES) {
          const far = [...pages.current.keys()].filter(k => !(frozenRecs && k === 0)).sort((a, b) => Math.abs(b - p1) - Math.abs(a - p1)).slice(0, pages.current.size - MAX_PAGES);
          for (const k of far) pages.current.delete(k);
        }
        bump(n => n + 1);
      }).catch(() => asked.current.delete(p));
    }
  }, [first, lastShown, frozenRecs, open, table, version]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => { const t = setTimeout(fetchPages, 40); return () => clearTimeout(t); }, [fetchPages]);

  const reconnect = async () => {
    const f = await pickFile('.csv,.tsv,.txt,.parquet,.pq,.json,.jsonl,.ndjson,.gz');
    if (!f) return;
    const ui = useUi.getState();
    ui.setLoading({ title: `Reconnecting ${f.name}`, done: 0, stage: 'Reading in the background' });
    try {
      const d = await import('../../io/duck');
      const src = await d.openBigFile(f, big.view, (done, stage) => ui.setLoading({ done, stage }));
      // the edits made before are replayed on the file picked now
      useStore.getState().commit(`Reconnect ${f.name}`, wb => ({ ...wb, tables: wb.tables.map(t => (t.id === table.id ? { ...t, big: { ...big, fileName: f.name, fileRows: src.rows, bytes: src.bytes, inMemory: src.inMemory } } : t)) }));
      setOpen(null);
      bump(n => n + 1);
    } catch (e) { useStore.getState().toast(`Couldn't open ${f.name}: ${(e as Error).message}`, 'error'); }
    finally { ui.setLoading(null); }
  };

  // column widths are kept on the table's sheet, and a heading's edge drags to resize, as on a sheet
  const colWidths = useStore(s => s.wb.sheets.find(x => x.id === table.sheetId)?.colWidths);
  const [dragW, setDragW] = useState<{ col: number; w: number } | null>(null);
  const widths = useMemo(() => [
    ...big.columns.map((c, j) => (sheetOf?.hiddenCols?.[table.c1 + j] ? 0 : dragW?.col === j ? dragW.w : Math.round(zoom * (colWidths?.[table.c1 + j] ?? Math.min(260, Math.max(96, c.name.length * 8 + 40, /^(DATE|TIMESTAMP)/i.test(c.type) ? 110 : 0)))))),
    ...Array<number>(SPARE_COLS).fill(Math.round(96 * zoom)),
  ], [big.columns, colWidths, dragW, table.c1, sheetOf?.hiddenCols, zoom]);
  /** Double-click a heading's edge: the column as wide as what is on screen in it, as on a sheet. */
  // double-clicking a column's edge fits it to its longest value in every row (DuckDB finds the candidates),
  // and fits every selected column when the column is part of the selection, as on a sheet
  const autofit = (j: number) => fitCols(rect && wholeCols && j >= rect.c1 && j <= rect.c2 ? Array.from({ length: Math.min(rect.c2, big.columns.length - 1) - rect.c1 + 1 }, (_, i) => rect.c1 + i) : [j]);
  const fitCols = async (cols: number[]) => {
    cols = cols.filter(k => k >= 0 && k < big.columns.length);
    if (!cols.length) return;
    const fontOf = (k: number) => { const st = styleOf(k); return `${st?.i ? 'italic ' : ''}${st?.b ? 'bold ' : ''}${st?.fs ? Math.round(st.fs * 1.1) : 12}px ${st?.ff ? `"${st.ff}", ` : ''}"Inter Variable", Inter, system-ui, sans-serif`; };
    const apply = (w: Record<number, number>) => useStore.getState().commit(cols.length > 1 ? 'AutoFit columns' : 'AutoFit column', wb => ({ ...wb, sheets: wb.sheets.map(sh => (sh.id === table.sheetId ? { ...sh, colWidths: { ...sh.colWidths, ...w } } : sh)) }));
    // at once: fit what is loaded (the rows on and near the screen), so the click answers straight away
    const quick: Record<number, number> = {};
    for (const k of cols) {
      const font = fontOf(k);
      let w = measure(big.columns[k].name, 'bold 12px "Inter Variable", Inter, system-ui, sans-serif') + 44;
      for (const pg of pages.current.values()) for (const row of pg.rows) { const v = row?.[k]; if (v !== null && v !== undefined) w = Math.max(w, measure(show(v as Raw, k), font) + 20); }
      w = Math.max(w, belowWidth(k, font));
      quick[table.c1 + k] = Math.min(800, Math.max(48, Math.ceil(w)));
    }
    apply(quick);
    // then every row: DuckDB finds the longest values (a long file can take a moment)
    const { queryFrame } = await import('../../io/duck');
    const widths: Record<number, number> = {};
    for (const k of cols) {
      const col = big.columns[k], c = qid(col.name), t = qid(big.view);
      const st = styleOf(k);
      const font = `${st?.i ? 'italic ' : ''}${st?.b ? 'bold ' : ''}${st?.fs ? Math.round(st.fs * 1.1) : 12}px ${st?.ff ? `"${st.ff}", ` : ''}"Inter Variable", Inter, system-ui, sans-serif`;
      let w = Math.max(measure(col.name, 'bold 12px "Inter Variable", Inter, system-ui, sans-serif') + 44, belowWidth(k, font));
      try {
        const f = await queryFrame(`SELECT v FROM (SELECT ${c} AS v FROM ${t} WHERE ${c} IS NOT NULL ORDER BY length(CAST(${c} AS VARCHAR)) DESC LIMIT 40) UNION ALL SELECT max(${c}) FROM ${t} UNION ALL SELECT min(${c}) FROM ${t}`);
        for (const row of f.rows) if (row[0] !== null && row[0] !== undefined) w = Math.max(w, measure(show(row[0] as Raw, k), font) + 20);
      } catch { /* keep the heading's width */ }
      widths[table.c1 + k] = Math.max(quick[table.c1 + k], Math.min(800, Math.max(48, Math.ceil(w))));
    }
    if (Object.keys(widths).some(c => widths[+c] !== quick[+c])) apply(widths);
  };
  /** The widest answer of the formulas typed under the data in a column (a total in bold, as shown). */
  const belowWidth = (k: number, font: string): number => {
    let w = 0;
    for (const [key, v] of Object.entries(belowValsRef.current)) {
      if (Number(key.split(':')[1]) !== k || v === null || v === undefined) continue;
      const text = v instanceof CellError ? v.code : show(v as Raw, k);
      // bold, with figures as wide as the cell shows them (tabular), and room to spare
      w = Math.max(w, measure(text, /\bbold\b/.test(font) ? font : `bold ${font}`) + 28);
    }
    return w;
  };
  const startResize = (e: React.MouseEvent, j: number) => {
    e.preventDefault(); e.stopPropagation();
    const x0 = e.clientX, w0 = widths[j];
    let w = w0;
    const move = (ev: MouseEvent) => { w = Math.max(40, Math.round(w0 + ev.clientX - x0)); setDragW({ col: j, w }); };
    const up = () => {
      window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up);
      setDragW(null);
      if (w !== w0) useStore.getState().commit('Column width', wb => ({ ...wb, sheets: wb.sheets.map(sh => (sh.id === table.sheetId ? { ...sh, colWidths: { ...sh.colWidths, [table.c1 + j]: Math.round(w / zoom) } } : sh)) }));
    };
    window.addEventListener('pointermove', move); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', up);
  };
  const numW = Math.max(56, String(span + table.headerRow + 2).length * 8 + 16);
  /** the sheet's row number of a record: the field names are the header row, records follow it */
  const sheetRow = (pos: number) => table.headerRow + 2 + pos;
  const rowAt = (pos: number) => { const pg = pages.current.get(Math.floor(pos / PAGE)); return pg ? { r: pg.rows[pos % PAGE] ?? null, rid: pg.rids[pos % PAGE] } : null; };
  // formulas kept in cells of the data, and the columns worked out by a formula, as on a sheet
  const cellFx = useMemo(() => formulaCells(big.edits ?? []), [big.edits]);
  const colFx = useMemo(() => formulaColumns(big.edits ?? [], baseColumns(big)), [big.edits]); // eslint-disable-line react-hooks/exhaustive-deps
  /** The formula a cell of the data holds (its own, or its column's), or null for a plain value. */
  const formulaAt = (pos: number, col: number): string | null => {
    if (pos < 0 || pos >= total || col >= big.columns.length) return null;
    const name = big.columns[col].name, at = rowAt(pos);
    const own = at ? cellFx.get(bigCellKey(at.rid, name)) : undefined;
    return own?.formula ?? colFx.get(name)?.formula ?? null;
  };
  /**
   * A formula typed into a data cell, with references to its own row (I2 typed in row 2) written as
   * the row's columns ([@[Units Sold]]), as an Excel table does. `live` when DuckDB can work it out
   * for the row, so it follows the row's changes and fills down every row in one step.
   */
  const rowForm = (text: string, pos: number): { formula: string; live: boolean } => {
    const own = sheetRow(pos);
    const names = big.columns.map(c => c.name);
    const f = text.split('"').map((part, k) => (k % 2 === 1 ? part : part.replace(/(^|[^A-Za-z0-9_!:$.\]])\$?([A-Za-z]{1,3})\$?(\d+)(?![:A-Za-z0-9_(\[])/g, (m, pre: string, cs: string, rs: string) => {
      const j = lettersToCol(cs) - table.c1;
      if (Number(rs) !== own || j < 0 || j >= names.length) return m;
      return `${pre}[@[${names[j]}]]`;
    }))).join('"');
    return 'sql' in formulaToSql(f, names) ? { formula: f, live: true } : { formula: text, live: false };
  };
  /** Load the page a row is on (when it scrolled away) and give the row. */
  const ensureRow = async (pos: number): Promise<{ r: Raw[] | null; rid: number } | null> => {
    const have = rowAt(pos);
    if (have?.r) return have;
    if (pos < 0 || pos >= total) return null;
    const p = Math.floor(pos / PAGE), g = gen.current;
    const f = await bigPage(table, p * PAGE, PAGE, shown);
    if (g !== gen.current) return rowAt(pos);
    pages.current.set(p, { rows: f.rows, rids: f.rids });
    bump(n => n + 1);
    return rowAt(pos);
  };
  const rows: { i: number; r: Raw[] | null }[] = [];
  for (let i = first; i < Math.min(span, first + visible); i++) rows.push({ i, r: i < total ? rowAt(i)?.r ?? null : null });
  // a column's look is kept on the table's sheet, so the Home tab's formats, fonts and colours apply here too
  const colStyles = useStore(s => s.wb.sheets.find(x => x.id === table.sheetId)?.colStyles);
  const styleOf = (c: number): CellStyle | undefined => colStyles?.[table.c1 + c];
  /** A cell's own format (set on a few cells of the sheet, kept under the row it is shown on) over its column's. */
  const styleAt = (pos: number, c: number): CellStyle | undefined => {
    if (!sheetOf || pos < 0) return styleOf(c);
    const own = sheetOf.styles[cellKey(firstRow + pos, table.c1 + c)];
    const col = colStyles?.[table.c1 + c];
    return own && col ? { ...col, ...own } : own ?? col;
  };
  /** A value as its format shows it, with the colour a format such as [Red] gives it. */
  const showFull = (v: Raw, c: number, pos = -1): { text: string; color?: string } => {
    if (v === null) return { text: '' };
    const nf = styleAt(pos, c)?.nf ?? formats.current[c];
    if (typeof v === 'number') { if (!nf) return { text: String(Math.round(v * 1e6) / 1e6) }; const f = formatValue(v, nf); return { text: f.text, color: f.color }; }
    // TRUE and FALSE in capitals, as on a sheet
    if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE' };
    return { text: String(v) };
  };
  const show = (v: Raw, c: number, pos = -1) => showFull(v, c, pos).text;
  // Formulas typed under the data (a total, a MAX...) stay formulas in those cells, as on a sheet:
  // they are not added to the table as a row, and they are worked out again when the rows change.
  const below = big.below ?? {};
  const belowKey = (pos: number, col: number) => `${pos - total}:${col}`;
  const [belowVals, setBelowVals] = useState<Record<string, Raw | CellError>>({});
  const belowValsRef = useRef(belowVals);
  belowValsRef.current = belowVals;
  const belowDeps = `${big.rows}|${bigVersion(big)}|${big.columns.map(c => c.name).join('\u0001')}|${JSON.stringify(big.below ?? {})}`;
  useEffect(() => {
    let dead = false;
    const list = Object.entries(big.below ?? {});
    if (!list.length) { setBelowVals({}); return; }
    void (async () => {
      const out: Record<string, Raw | CellError> = {};
      for (const [k, f] of list) {
        out[k] = await workOutCell(f, table, null, p => rowAt(p)?.r ?? null);
        if (dead) return;
        setBelowVals({ ...out });
      }
    })();
    return () => { dead = true; };
  }, [belowDeps]); // eslint-disable-line react-hooks/exhaustive-deps
  const setBelow = (changes: Record<string, string | null>, what: string) => useStore.getState().commit(what, wb => ({
    ...wb,
    tables: wb.tables.map(t => {
      if (t.id !== table.id || !t.big) return t;
      const b = { ...(t.big.below ?? {}) };
      for (const [k, f] of Object.entries(changes)) { if (f) b[k] = f; else delete b[k]; }
      return { ...t, big: { ...t.big, below: Object.keys(b).length ? b : undefined } };
    }),
  }));
  const cssOf = (c: number, st: CellStyle | undefined = styleOf(c)): React.CSSProperties => {
    if (!st) return {};
    const line = (x?: string, style?: Parameters<typeof borderCss>[1]) => (x ? borderCss(x, style) : undefined);
    return {
      fontWeight: st.b ? 600 : undefined, fontStyle: st.i ? 'italic' : undefined,
      textDecoration: [(st.u || st.u2) && 'underline', st.s && 'line-through'].filter(Boolean).join(' ') || undefined, textDecorationStyle: st.u2 ? 'double' : undefined,
      color: st.fc, background: st.bg, ...fillCss(st), textAlign: textAlignCss(st.ha),
      fontFamily: st.ff, fontSize: st.fs ? Math.min(st.fs, 16) : st.sup || st.sub ? 9 : undefined, verticalAlign: st.sup ? 'super' : st.sub ? 'sub' : undefined,
      paddingLeft: st.indent ? 8 + st.indent * 9 : undefined, whiteSpace: st.wrap ? 'normal' : undefined, lineHeight: st.wrap ? '1.25' : undefined,
      // line styles (dashed, double, thick...) and diagonals, pattern and gradient fills, as on a sheet
      borderTop: line(st.bd?.t, st.bds?.t), borderBottom: line(st.bd?.b, st.bds?.b), borderLeft: line(st.bd?.l, st.bds?.l), borderRight: line(st.bd?.r, st.bds?.r),
    };
  };
  // conditional formatting on the sheet applies to every row, worked out with DuckDB's numbers
  const rules = useMemo(() => bigRules(table, sheetOf?.condFormats ?? []), [table, sheetOf?.condFormats]);
  const [ruleStats, setRuleStats] = useState<Awaited<ReturnType<typeof bigRuleStats>>>(new Map());
  useEffect(() => {
    if (!rules.length || !open) { setRuleStats(new Map()); return; }
    let live = true;
    void bigRuleStats(table, rules).then(m => { if (live) setRuleStats(m); }).catch(() => undefined);
    return () => { live = false; };
  }, [rules, open, bigVersion(big)]); // eslint-disable-line react-hooks/exhaustive-deps
  // formula rules: the row's own cells swapped for its values, worked out like a sheet formula (one answer per text)
  const formulaAnswers = useRef(new Map<string, boolean>());
  useEffect(() => { formulaAnswers.current.clear(); }, [rules, bigVersion(big)]); // eslint-disable-line react-hooks/exhaustive-deps
  const formulaHit = (pos: number, j: number, row: Raw[] | null) => (cf: Extract<CondFormat, { kind: 'formula' }>): boolean => {
    const text = bigFormulaText(table, cf, pos, j, row, sheetOf?.name);
    if (!text) return false;
    const key = `${table.headerRow + 1 + pos}|${table.c1 + j}|${text}`;
    let hit = formulaAnswers.current.get(key);
    if (hit === undefined) {
      const res = useStore.getState().engine.evaluateFormula(text, table.sheetId, table.headerRow + 1 + pos, table.c1 + j);
      const v = res instanceof Matrix ? res.rows[0]?.[0] ?? null : res;
      hit = cfTruthy(v);
      if (formulaAnswers.current.size > 20_000) formulaAnswers.current.clear();
      formulaAnswers.current.set(key, hit);
    }
    return hit;
  };
  /** A cell's look: its column's format, then its conditional formatting. */
  const cellLook = (c: number, v: Raw, pos = 0, row: Raw[] | null = null): { css: React.CSSProperties; icon?: { glyph: string; color: string }; st: CellStyle | undefined } => {
    const base = styleAt(pos, c);
    if (c >= big.columns.length) return { css: base ? cssOf(c, base) : {}, st: base };
    const cf = rules.length ? bigCellFormat(table, rules, ruleStats, c, v, formulaHit(pos, c, row)) : null;
    if (!cf) return { css: cssOf(c, base), st: base };
    const css = cssOf(c, cf.style ? { ...(base ?? {}), ...cf.style } : base);
    if (cf.bar) css.background = `linear-gradient(90deg, ${cf.bar.color}99 ${Math.round(cf.bar.pct * 100)}%, transparent ${Math.round(cf.bar.pct * 100)}%)`;
    return { css, icon: cf.icon, st: cf.style ? { ...(base ?? {}), ...cf.style } : base };
  };
  // hidden and frozen columns are kept on the sheet (Home → Format, View → Freeze panes)
  const hiddenCol = (j: number) => j < big.columns.length && !!sheetOf?.hiddenCols?.[table.c1 + j];
  const noGrid = sheetOf?.showGridlines === false;
  const frozen = Math.min(big.columns.length, Math.max(0, (sheetOf?.freeze?.cols ?? 0) - table.c1));

  const derived = sel ? {
    r1: Math.min(sel.pos, corner?.pos ?? sel.pos), r2: Math.max(sel.pos, corner?.pos ?? sel.pos),
    c1: Math.min(sel.col, corner?.col ?? sel.col), c2: Math.max(sel.col, corner?.col ?? sel.col),
  } : null;
  // Enter and Tab move the active cell inside a block without changing the block
  const rect = fixed && sel && sel.pos >= fixed.r1 && sel.pos <= fixed.r2 && sel.col >= fixed.c1 && sel.col <= fixed.c2 ? fixed : derived;
  const inRect = (pos: number, col: number) => !!rect && pos >= rect.r1 && pos <= rect.r2 && col >= rect.c1 && col <= rect.c2;
  const multi = !!rect && (rect.r1 !== rect.r2 || rect.c1 !== rect.c2);
  const wholeCols = !!rect && rect.r1 === 0 && rect.r2 >= total - 1 && !narrowed;

  // ── moving around ──
  // Ctrl+wheel, a pinch or Ctrl+= / Ctrl+- over the cells zoom toward the cell under the pointer
  const pendingZoom = useRef<{ left: number; y: number } | null>(null);
  const zoomAt = (z: number, cx: number, cy: number) => {
    const el = box.current;
    if (!el) return;
    const ui = useUi.getState();
    const z0 = ui.zoom;
    ui.setZoom(z);
    const z1 = useUi.getState().zoom;
    if (z1 === z0) return;
    const r = el.getBoundingClientRect();
    const ox = Math.max(0, cx - r.left - numW), oy = Math.max(0, cy - r.top - HEAD_H - FH);
    const k = z1 / z0;
    pendingZoom.current = { left: (el.scrollLeft + ox) * k - ox, y: (yTop + oy) * k - oy };
  };
  useLayoutEffect(() => {
    const p = pendingZoom.current, el = box.current;
    if (!p || !el) return;
    pendingZoom.current = null;
    el.scrollLeft = Math.max(0, p.left);
    const room = scrollH - availH;
    el.scrollTop = room > 0 ? Math.max(0, Math.min(1, (p.y - FH) / room)) * range : 0;
  }, [zoom]); // eslint-disable-line react-hooks/exhaustive-deps
  const zoomAtRef = useRef(zoomAt);
  zoomAtRef.current = zoomAt;
  const edgeRef = useRef([numW, HEAD_H]);
  edgeRef.current = [numW, HEAD_H];
  useEffect(() => {
    const el = box.current;
    if (!el) return;
    const inCells = (e: MouseEvent) => { const r = el.getBoundingClientRect(), [w, h] = edgeRef.current; return e.clientX > r.left + w && e.clientY > r.top + h && e.clientX < r.right && e.clientY < r.bottom; };
    const here = (z: number, x: number, y: number) => zoomAtRef.current(z, x, y);
    const move = (e: MouseEvent) => { sheetPointer.over = inCells(e); sheetPointer.x = e.clientX; sheetPointer.y = e.clientY; sheetPointer.zoomAt = here; };
    const leave = () => { sheetPointer.over = false; };
    const wheel = (e: WheelEvent) => { if ((e.ctrlKey || e.metaKey) && inCells(e)) { sheetPointer.zoomAt = here; wheelZoom(e); } };
    el.addEventListener('mousemove', move);
    el.addEventListener('mouseleave', leave);
    el.addEventListener('wheel', wheel, { passive: false });
    return () => {
      el.removeEventListener('mousemove', move); el.removeEventListener('mouseleave', leave); el.removeEventListener('wheel', wheel);
      if (sheetPointer.zoomAt === here) { sheetPointer.zoomAt = null; sheetPointer.over = false; }
    };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const scrollTo = (pos: number, col?: number) => {
    const el = box.current;
    if (el && col !== undefined) scrollToCol(el, col);
    if (!el || pos < frozenRecs) return;
    const y0 = layout.offset(pos), y1 = y0 + layout.size(pos);
    let want: number;
    if (y0 < yTop) want = y0 - FH; else if (y1 > yTop + availH) want = y1 - availH - FH; else return;
    want = Math.max(0, Math.min(Math.max(0, scrollH - availH), want));
    el.scrollTop = scrollH > availH ? (want / (scrollH - availH)) * range : 0;
  };
  /** Bring a column into view sideways, past the frozen columns, as moving to a cell does on a sheet. */
  const scrollToCol = (el: HTMLDivElement, col: number) => {
    if (col < frozen || col >= nCols) return;
    const sum = (n: number) => widths.slice(0, n).reduce((a, b) => a + b, 0);
    const x0 = numW + sum(col), x1 = x0 + widths[col], fw = sum(frozen);
    if (x0 < el.scrollLeft + numW + fw) el.scrollLeft = Math.max(0, x0 - numW - fw);
    else if (x1 > el.scrollLeft + el.clientWidth) el.scrollLeft = x1 - el.clientWidth;
  };
  /** The next row up or down that is not hidden. */
  const stepRow = (pos: number, d: number) => {
    if (!d) return pos;
    const dir = d > 0 ? 1 : -1;
    let p = pos;
    for (let n = Math.abs(d); n > 0; n--) { const q = layout.shown(p + dir, dir); if (q < 0) break; p = q; }
    return p;
  };
  const go = (pos: number, col: number) => {
    const p = Math.max(0, Math.min(span - 1, pos)), c = Math.max(0, Math.min(nCols - 1, col));
    setSel({ pos: p, col: c }); setCorner(null); setRowSel(null); scrollTo(p, c);
  };
  // Shift+arrows and Shift+click grow the block from the active cell
  const extend = (pos: number, col: number) => {
    if (!sel) return go(pos, col);
    const p = Math.max(0, Math.min(span - 1, pos)), c = Math.max(0, Math.min(nCols - 1, col));
    setCorner({ pos: p, col: c }); setRowSel(null); scrollTo(p, c);
  };
  const selectColumns = (c1: number, c2: number) => {
    if (!total) return;
    setSel({ pos: 0, col: c1 }); setCorner({ pos: total - 1, col: c2 }); setRowSel(null); scrollTo(0);
  };
  // the corner: everything, as on a sheet (the empty rows and columns past the data too)
  const selectAll = () => { if (span) { setSel({ pos: 0, col: 0 }); setCorner({ pos: span - 1, col: nCols - 1 }); setRowSel(null); } };
  // Ctrl+A: the data first, then (pressed again) everything, as on a sheet
  const selectData = () => {
    if (!total || !big.columns.length) return selectAll();
    if (rect && rect.r1 === 0 && rect.c1 === 0 && rect.r2 === total - 1 && rect.c2 === big.columns.length - 1) return selectAll();
    setSel({ pos: 0, col: 0 }); setCorner({ pos: total - 1, col: big.columns.length - 1 }); setRowSel(null); scrollTo(0);
  };
  // F8 extends with the arrows; End then an arrow goes to the data's edge
  const keyMode = useRef({ extend: false, end: false });

  // ── changes ──
  const startEdit = (pos: number, col: number, text?: string, typed = text !== undefined) => {
    if (!canEdit) { if (locked) useStore.getState().toast('This sheet is protected. Unprotect it on the Review tab to change it.', 'info'); else if (open && !big.inMemory) useStore.getState().toast(NOT_EDITABLE(big.fileName), 'error'); return; }
    const blank = pos >= total || col >= big.columns.length;
    const r = pos < total ? rowAt(pos)?.r : null;
    // the row's page is still being read (a jump to the far end): start once it is in, so no key is lost
    if (!r && !blank) { void ensureRow(pos).then(at => { if (at?.r && !editingRef.current) startEdit(pos, col, text, typed); }); return; }
    const t = text ?? (r && col < big.columns.length ? formulaAt(pos, col) ?? show(r[col] ?? null, col, pos) : pos >= total ? below[belowKey(pos, col)] ?? '' : '');
    setEditing({ pos, col, text: t, caret: t.length, typed });
    setAcIdx(0);
  };
  // [ on its own lists this row's columns, as in a table on a sheet
  const ownCols = (() => {
    if (!editing || !editing.text.startsWith('=')) return null;
    const m = /(^|[^A-Za-z0-9_.\]])\[(@?)([^\]\[]*)$/.exec(editing.text.slice(0, editing.caret));
    if (!m) return null;
    const pref = m[3].toLowerCase();
    const items: Suggestion[] = big.columns.filter(c => c.name.toLowerCase().startsWith(pref)).slice(0, 12)
      .map(c => ({ text: c.name, insert: m[2] + (/[^A-Za-z0-9_ ]/.test(c.name) ? `[${c.name}]` : c.name) + ']', kind: 'column', hint: 'This row' }));
    return { start: editing.caret - m[3].length - m[2].length, items };
  })();
  const ac = ownCols ?? sugg;
  const showAc = !!editing && !acOff && ac.items.length > 0;
  const accept = (sg: Suggestion) => {
    const e = editingRef.current;
    if (!e) return;
    const text = e.text.slice(0, ac.start) + sg.insert + e.text.slice(e.caret);
    const caret = ac.start + sg.insert.length;
    setEditing({ ...e, text, caret });
    setAcIdx(0);
    caretTo.current = caret;
  };
  const commitEdit = async (move: 0 | 1 | -1 = 1) => {
    // Enter commits and moves focus away, which blurs the box and would commit a second time
    const cur = editingRef.current;
    if (!cur) return;
    editingRef.current = null;
    pointSpan.current = null;
    const { pos, col, text } = cur;
    setEditing(null);
    box.current?.focus();
    const newRow = pos >= total;
    if (move) go(stepRow(pos, move), col);
    if (!newRow && !(await ensureRow(pos))?.r) return;
    await applyText(pos, col, text);
  };
  /** Put text in a cell as typing it and pressing Enter would: a value, or a formula worked out for the row. */
  const applyText = async (pos: number, col: number, text: string) => {
    // close what was left open, as Excel does: =SUM(A2:A9 is =SUM(A2:A9)
    if (text.length > 1 && text[0] === '=') text = normalizeFormula(text);
    const newRow = pos >= total;
    const newCol = col >= big.columns.length;
    const at = newRow ? null : await ensureRow(pos);
    if (!newRow && !at?.r) return;
    if ((newRow || newCol) && text.trim() === '') return;
    const toast = useStore.getState().toast;
    const formula = text.startsWith('=') && text.trim().length > 1;
    if (newRow) {
      const key = belowKey(pos, col);
      if (formula) {
        const err = formulaError(text);
        if (err) { toast(`${text}: ${err}`, 'error'); return; }
        if (below[key] !== text) setBelow({ [key]: text }, 'Formula under the table');
        return;
      }
      // a value typed over a formula under the data takes its place, as on a sheet
      if (below[key] !== undefined) { setBelow({ [key]: null }, text.trim() === '' ? 'Clear cell' : 'Edit cell'); if (text.trim() === '') return; }
    }
    if (formula && /\b(FXCONVERT|FXRATE|EXCHANGERATE|CURRENCYRATE|CONVERTCURRENCY|CURRENCYCONVERT)\(/i.test(text)) {
      const fx = useStore.getState().wb.fx;
      const isStale = !fx || (Date.now() - Date.parse(fx.at)) > 24 * 3600 * 1000;
      if (isStale) {
        useStore.getState().toast('Fetching recent live exchange rates...', 'info');
        void useStore.getState().refreshFxRates();
      }
    }
    // a formula typed in the empty column next to the data works for every row, as a table's calculated column does
    if (formula && newCol && !newRow && !('error' in formulaToSql(text, big.columns.map(c => c.name)))) {
      await makeFormulaColumn(freeName(table, 'Column'), text);
      return;
    }
    let value: Raw;
    let parsedDate = false;
    if (formula) {
      const v = await workOutCell(text, table, at?.r ?? null, p => rowAt(p)?.r ?? null);
      if (v instanceof CellError) { toast(`${text} gives ${v.code}${v.detail ? `: ${v.detail}` : ''}`, 'error'); return; }
      value = v;
    } else if (!newCol && typeKind(big.columns[col].type) === 'text') value = text === '' ? null : text;
    else { const p = parseInput(text, dateOrder); value = p.value as Raw; parsedDate = !!p.format && isDateFormat(p.format); }
    let c = big.columns[col];
    if (newCol) {
      const type = typeof value === 'number' ? (parsedDate ? 'DATE' : 'DOUBLE') : 'VARCHAR';
      if (type === 'VARCHAR' && value !== null) value = String(value);
      const name = freeName(table, 'Column');
      if (!(await changeBig(table.id, { op: 'addColumn', name, type }, `Add column ${name}`))) return;
      c = { name, type };
    } else if (typeKind(c.type) === 'text' && value !== null && typeof value !== 'string') value = String(value);
    const why = misfit(value, c);
    if (why) { toast(why, 'error'); return; }
    if (!newCol && invalid(value, col, pos)) return;
    if (newRow) {
      const t = useStore.getState().wb.tables.find(x => x.id === table.id)!;
      const cols = t.big!.columns;
      await changeBig(table.id, { op: 'append', rid: newRowId(t), values: cols.map(x => (x.name === c.name ? value : null)), cols: cols.map(x => x.name), types: cols.map(x => x.type) }, 'Add a row');
      return;
    }
    const old = newCol ? null : at!.r![col] ?? null;
    // the cell keeps the formula, as on a sheet: shown in the formula bar and worked out again when its row changes
    const fx = formula ? rowForm(text, pos) : null;
    const had = cellFx.get(bigCellKey(at!.rid, c.name))?.formula;
    const same = value === old || show(value, col, pos) === show(old, col, pos) && typeKind(c.type) !== 'text';
    if (!newCol && same && (fx?.formula ?? undefined) === had) return;
    await changeBig(table.id, { op: 'set', rid: at!.rid, col: c.name, type: c.type, value, old, ...(fx ? { formula: fx.formula } : {}) }, `Edit ${c.name}`);
  };
  const addRow = async () => {
    const t = useStore.getState().wb.tables.find(x => x.id === table.id)!;
    const ok = await changeBig(table.id, { op: 'append', rid: newRowId(t), values: big.columns.map(() => null), cols: big.columns.map(c => c.name), types: big.columns.map(c => c.type) }, 'Add a row');
    if (ok && !sort && !narrowed) setTimeout(() => go(big.rows, 0), 60);
  };
  const deleteRows = async (a: number, b: number) => {
    const lo = Math.min(a, b), hi = Math.max(a, b);
    if (hi - lo + 1 > 10_000) { useStore.getState().toast('Delete up to 10,000 rows at a time this way, or filter to a value and use "Delete every row with this value".', 'error'); return; }
    const rids: number[] = [];
    for (let p = lo; p <= hi; p++) { const at = rowAt(p); if (!at) { useStore.getState().toast('Scroll through the rows first so they are loaded, then delete them.', 'error'); return; } rids.push(at.rid); }
    if (rids.length > 1 && !(await askConfirm(`Delete ${rids.length.toLocaleString()} rows?`, 'You can undo this with Ctrl+Z.'))) return;
    // rows below move up, and what the sheet keeps under them (heights, notes, formats...) moves with them
    const moveBelow = !narrowed && !sort && !!sheetOf && hasRowFormats(sheetOf, firstRow + lo);
    const also = moveBelow ? (wb: import('../../engine/types').Workbook) => ({ ...wb, sheets: wb.sheets.map(sh => (sh.id === table.sheetId ? dropSheetRows(sh, firstRow + lo, firstRow + hi) : sh)) }) : undefined;
    if (await changeBig(table.id, { op: 'delete', rids }, rids.length === 1 ? 'Delete a row' : `Delete ${rids.length} rows`, also)) { setRowSel(null); setSel(s => (s ? { ...s, pos: Math.min(s.pos, Math.max(0, total - rids.length - 1)) } : s)); }
  };
  const addColumn = async (type: 'VARCHAR' | 'DOUBLE' | 'DATE') => {
    const t = useStore.getState().wb.tables.find(x => x.id === table.id)!;
    const name = (await askText('New column heading', freeName(t, type === 'DOUBLE' ? 'Amount' : type === 'DATE' ? 'Date' : 'Notes')))?.trim();
    if (!name) return;
    if (big.columns.some(c => c.name.toLowerCase() === name.toLowerCase())) { useStore.getState().toast(`There is already a column called ${name}.`, 'error'); return; }
    await changeBig(table.id, { op: 'addColumn', name, type }, `Add column ${name}`);
  };
  const addFormulaColumn = async () => {
    const t = useStore.getState().wb.tables.find(x => x.id === table.id)!;
    const name = (await askText('New formula column heading', freeName(t, 'Calculated')))?.trim();
    if (!name) return;
    if (big.columns.some(c => c.name.toLowerCase() === name.toLowerCase())) { useStore.getState().toast(`There is already a column called ${name}.`, 'error'); return; }
    const example = big.columns.filter(c => typeKind(c.type) === 'number').slice(0, 2).map(c => `[${c.name}]`).join('*') || `[${big.columns[0].name}]`;
    const formula = (await askText(`Formula for ${name}`, `=${example}`, 'Use column names in square brackets, with + - * / & and more than 100 sheet functions, such as IF, IFS, SWITCH, ROUND, TEXT, LEFT, FIND, SUBSTITUTE, DATE, EOMONTH, DATEDIF and WEEKDAY. It is worked out for every row, and again for a row when you change a cell it reads.'))?.trim();
    if (!formula) return;
    await makeFormulaColumn(name, formula);
  };
  const makeFormulaColumn = async (name: string, formula: string) => {
    const f = formulaToSql(formula, big.columns.map(c => c.name));
    if ('error' in f) { useStore.getState().toast(f.error, 'error'); return; }
    const ty = await formulaType(table, f.sql);
    if ('error' in ty) { useStore.getState().toast(`That formula doesn't work out: ${ty.error}`, 'error'); return; }
    const ui = useUi.getState();
    ui.setLoading({ title: `Working out ${name}`, done: 0.4, stage: `${big.rows.toLocaleString()} rows` });
    try { await changeBig(table.id, { op: 'addColumn', name, type: ty.type, formula: formula.startsWith('=') ? formula : `=${formula}` }, `Add formula column ${name}`); }
    finally { ui.setLoading(null); }
  };
  const renameColumn = async (col: number) => {
    const c = big.columns[col];
    const name = (await askText(`Rename ${c.name}`, c.name))?.trim();
    if (!name || name === c.name) return;
    if (big.columns.some(x => x.name.toLowerCase() === name.toLowerCase() && x !== c)) { useStore.getState().toast(`There is already a column called ${name}.`, 'error'); return; }
    forget(c.name);
    await changeBig(table.id, { op: 'renameColumn', from: c.name, to: name }, `Rename ${c.name}`, wb => renameFieldRefs(wb, table.id, c.name, name));
  };
  /** A column renamed or deleted leaves the sort and the filter. */
  const forget = (name: string) => {
    setSorts(ks => ks.filter(k => k.col !== name));
    if (filter?.col === name) setFilter(undefined);
    setWhere(w => w.filter(k => k.col !== name));
  };
  const dropColumn = async (col: number) => {
    const c = big.columns[col];
    if (big.columns.length < 2) return;
    if (!(await askConfirm(`Delete the ${c.name} column?`, 'You can undo this with Ctrl+Z.'))) return;
    forget(c.name);
    await changeBig(table.id, { op: 'dropColumn', name: c.name }, `Delete column ${c.name}`);
  };
  const deleteWhere = async (col: number, value: Raw) => {
    const c = big.columns[col];
    const f = { col: c.name, type: c.type, value };
    const count = await bigCount(table, { filter: f });
    if (!count) return;
    if (!(await askConfirm(`Delete ${count.toLocaleString()} rows where ${c.name} is ${value === null ? 'empty' : show(value, col)}?`, 'You can undo this with Ctrl+Z.'))) return;
    if (await changeBig(table.id, { op: 'deleteWhere', col: c.name, type: c.type, value, count }, `Delete rows where ${c.name} is ${value === null ? 'empty' : show(value, col)}`)) setFilter(undefined);
  };
  // ── blocks of cells, as on a sheet ──
  /** The rows at positions lo..hi as shown (sorted and filtered), read from DuckDB when not on screen. */
  const rowsIn = async (lo: number, hi: number): Promise<{ rows: Raw[][]; rids: number[] }> => {
    const rs: Raw[][] = [], ids: number[] = [];
    for (let p = lo; p <= hi; p++) {
      const at = rowAt(p);
      if (!at?.r) { const f = await bigPage(table, lo, hi - lo + 1, shown); return { rows: f.rows, rids: f.rids }; }
      rs.push(at.r); ids.push(at.rid);
    }
    return { rows: rs, rids: ids };
  };
  const tooMany = (n: number) => {
    if (n <= BLOCK_ROWS) return false;
    useStore.getState().toast(`That is ${n.toLocaleString()} rows: select up to ${BLOCK_ROWS.toLocaleString()} rows for this, or click a column heading to change the whole column.`, 'error');
    return true;
  };
  /** Text as a value of a column, as typing it into the cell would give. */
  const asValue = (text: string, c: { name: string; type: string }): Raw => {
    if (typeKind(c.type) === 'text') return text === '' ? null : text;
    return parseInput(text, dateOrder).value as Raw;
  };
  /** The sheet's data validation on a column, checked as typing into the cell would be (a Stop rule refuses). */
  const invalid = (v: Raw, j: number, pos = 0): boolean => {
    const st = useStore.getState();
    const sh = st.wb.sheets.find(x => x.id === table.sheetId);
    const r = firstRow + pos, c = table.c1 + j;
    const dv = sh && validationAt(sh, r, c);
    if (!dv) return false;
    const why = checkValidation(dv, v, st.engine, table.sheetId, r, c);
    if (!why) return false;
    if (errorStyleOf(dv) === 'stop') { st.toast(why, 'error'); return true; }
    st.toast(why, 'info');
    return false;
  };
  /** Change the cells of a block in one step; `valueAt` gives a cell's new value (undefined: leave it). */
  const changeBlock = async (r1: number, r2: number, c1: number, c2: number, label: string,
    valueAt: (k: number, j: number, old: Raw, all: Raw[][], rids: number[]) => Raw | CellError | WithFormula | undefined | Promise<Raw | CellError | WithFormula | undefined>) => {
    r2 = Math.min(r2, total - 1); c2 = Math.min(c2, big.columns.length - 1);
    if (r1 > r2 || c1 > c2 || tooMany(r2 - r1 + 1)) return;
    const toast = useStore.getState().toast;
    const ui = useUi.getState();
    const n = r2 - r1 + 1;
    if (n > 2000) ui.setLoading({ title: label, done: 0.3, stage: `${n.toLocaleString()} rows` });
    try {
      const { rows: all, rids } = await rowsIn(r1, r2);
      const cells: BigCellChange[] = [];
      for (let k = 0; k < all.length; k++) {
        for (let j = c1; j <= c2; j++) {
          const c = big.columns[j], old = all[k][j] ?? null;
          const got = await valueAt(k, j, old, all, rids);
          if (got === undefined) continue;
          if (got instanceof CellError) { toast(`Row ${(r1 + k + 1).toLocaleString()} gives ${got.code}${got.detail ? `: ${got.detail}` : ''}`, 'error'); return; }
          const formula = got instanceof WithFormula ? got.formula : undefined;
          let v = got instanceof WithFormula ? got.value : got;
          if (typeKind(c.type) === 'text' && v !== null && typeof v !== 'string') v = String(v);
          const why = misfit(v, c);
          if (why) { toast(why, 'error'); return; }
          if (v !== old && invalid(v, j, r1 + k)) return;
          // a formula kept in the cell before goes when a value replaces it
          const had = cellFx.get(bigCellKey(rids[k], c.name))?.formula;
          if (v !== old || formula !== had) cells.push({ rid: rids[k], col: c.name, type: c.type, value: v, old, ...(formula ? { formula } : {}) });
        }
      }
      if (cells.length) await changeBig(table.id, { op: 'cells', cells }, label);
    } catch (e) { toast(`That couldn't be done: ${(e as Error).message}`, 'error'); }
    finally { ui.setLoading(null); }
  };
  /** The same text (or a formula, worked out for each row) in every cell of the block: Ctrl+Enter. */
  const fillBlock = async (text: string) => {
    if (!rect || !canEdit) return;
    const formula = text.startsWith('=') && text.trim().length > 1;
    const c2 = Math.min(rect.c2, big.columns.length - 1);
    const at = sel ?? { pos: rect.r1, col: rect.c1 };
    if (formula) {
      if (text.length > 1) text = normalizeFormula(text);
      const fx = rowForm(text, at.pos);
      // a formula on the row's own columns over whole columns: one step that DuckDB works out for every row
      if (fx.live && wholeCols) {
        for (let j = rect.c1; j <= c2; j++) await fillColumnWith(j, null, fx.formula);
        return;
      }
      if (fx.live) { await changeBlock(rect.r1, rect.r2, rect.c1, rect.c2, 'Fill cells', (_k, _j, old) => new WithFormula(old, fx.formula)); return; }
      // other formulas move their references with each cell, as Ctrl+Enter does on a sheet
      await changeBlock(rect.r1, rect.r2, rect.c1, rect.c2, 'Fill cells', async (k, j, _old, all) => {
        const f = shiftFormula(text, rect.r1 + k - at.pos, j - at.col);
        const v = await workOutCell(f, table, all[k], p => rowAt(p)?.r ?? null);
        return v instanceof CellError ? v : new WithFormula(v, f);
      });
      return;
    }
    if (wholeCols && total > BLOCK_ROWS) {
      for (let j = rect.c1; j <= c2; j++) {
        const c = big.columns[j], v = asValue(text, c);
        const why = misfit(v, c);
        if (why) { useStore.getState().toast(why, 'error'); return; }
        await fillColumnWith(j, v);
      }
      return;
    }
    await changeBlock(rect.r1, rect.r2, rect.c1, rect.c2, 'Fill cells', (_k, j) => asValue(text, big.columns[j]));
  };
  /** Every row of a column set to one value, or worked out by a row formula (it becomes a calculated column). */
  const fillColumnWith = async (j: number, value: Raw, formula?: string) => {
    const c = big.columns[j];
    const ui = useUi.getState();
    if (formula) ui.setLoading({ title: `Filling ${c.name}`, done: 0.4, stage: `${total.toLocaleString()} rows in DuckDB` });
    try { await changeBig(table.id, { op: 'fillColumn', col: c.name, type: c.type, value, ...(formula ? { formula } : {}) }, formula ? `Fill ${c.name} with ${formula}` : value === null ? `Clear ${c.name}` : `Fill ${c.name}`); }
    finally { if (formula) ui.setLoading(null); }
  };
  /**
   * Fill down from the source rows s1..s2 to row `to`, as the fill handle and Ctrl+D do on a sheet:
   * formulas move with the row, one number or text is copied, and a run such as 1, 2 or Q1, Q2 goes on.
   * From the first row to the last it is one step over every row, whatever the table's size.
   */
  const fillDown = async (s1: number, s2: number, c1: number, c2: number, to: number, series: boolean, label = 'Fill down') => {
    if (!canEdit) return;
    c2 = Math.min(c2, big.columns.length - 1); to = Math.min(to, total - 1);
    if (to <= s2 || c1 > c2) return;
    const src = await rowsIn(s1, s2);
    const n = src.rows.length;
    const forms = Array.from({ length: c2 - c1 + 1 }, (_, x) => src.rows.map((_r, k) => {
      const f = formulaAt(s1 + k, c1 + x);
      return f ? rowForm(f, s1 + k) : null;
    }));
    // the whole column from one source cell: one statement in DuckDB, so a million rows take a moment
    if (s1 === 0 && n === 1 && to >= total - 1 && (to - s2 > BLOCK_ROWS || forms.every(fs => fs[0]?.live))) {
      const ok = forms.every(fs => !fs[0] || fs[0].live);
      if (!ok) {
        // say what stops DuckDB working it out: another row's cell, or a function it can't write yet
        const bad = forms.map(fs => fs[0]).find(f => f && !f.live)!;
        const why = formulaToSql(bad.formula, big.columns.map(c => c.name));
        useStore.getState().toast(`${'error' in why ? why.error + ' ' : ''}A formula like this can be filled down up to ${BLOCK_ROWS.toLocaleString()} rows at a time. A formula on the row's own columns, such as =[@[Units Sold]]*[@[Unit Price]], fills every row.`, 'error');
        return;
      }
      for (let j = c1; j <= c2; j++) await fillColumnWith(j, forms[j - c1][0] ? null : src.rows[0][j] ?? null, forms[j - c1][0]?.formula);
      return;
    }
    const runs = Array.from({ length: c2 - c1 + 1 }, (_, x) => (series && forms[x].every(f => !f) ? detectSeries(src.rows.map(r => r[c1 + x] ?? null)) : null));
    await changeBlock(s2 + 1, to, c1, c2, label, async (k, j, old, all) => {
      const x = j - c1, from = k % n, f = forms[x][from];
      if (f?.live) return new WithFormula(old, f.formula);
      if (f) {
        const moved = shiftFormula(f.formula, s2 + 1 + k - (s1 + from), 0);
        const v = await workOutCell(moved, table, all[k], p => rowAt(p)?.r ?? null);
        return v instanceof CellError ? v : new WithFormula(v, moved);
      }
      const run = runs[x];
      return run ? run(k) : src.rows[from][j] ?? null;
    });
  };
  /** Fill right from the source columns s1..s2 to column `to`, in rows r1..r2 (Ctrl+R and the fill handle). */
  const fillRight = async (r1: number, r2: number, s1: number, s2: number, to: number, series: boolean, label = 'Fill right') => {
    if (!canEdit) return;
    to = Math.min(to, big.columns.length - 1);
    if (to <= s2) return;
    const w = s2 - s1 + 1;
    await changeBlock(r1, r2, s2 + 1, to, label, async (k, j, _old, all) => {
      const from = s1 + ((j - s2 - 1) % w);
      const f = formulaAt(r1 + k, from);
      if (f) {
        const fx = rowForm(f, r1 + k);
        if (fx.live) return new WithFormula(all[k][j] ?? null, fx.formula);
        const moved = shiftFormula(f, 0, j - from);
        const v = await workOutCell(moved, table, all[k], p => rowAt(p)?.r ?? null);
        return v instanceof CellError ? v : new WithFormula(v, moved);
      }
      const run = series ? detectSeries(all[k].slice(s1, s2 + 1)) : null;
      return run ? run(j - s2 - 1) : all[k][from] ?? null;
    });
  };
  const clearBlock = async () => {
    if (!rect || !canEdit) return;
    // formulas under the data in the block go too
    const gone: Record<string, null> = {};
    for (const k of Object.keys(below)) { const [d, j] = k.split(':').map(Number); if (total + d >= rect.r1 && total + d <= rect.r2 && j >= rect.c1 && j <= rect.c2) gone[k] = null; }
    if (Object.keys(gone).length) setBelow(gone, 'Clear cells');
    if (rect.r1 >= total) return;
    const c2 = Math.min(rect.c2, big.columns.length - 1);
    if (wholeCols && total > BLOCK_ROWS) {
      for (let j = rect.c1; j <= c2; j++) { const c = big.columns[j]; await changeBig(table.id, { op: 'fillColumn', col: c.name, type: c.type, value: null }, `Clear ${c.name}`); }
      return;
    }
    await changeBlock(rect.r1, rect.r2, rect.c1, rect.c2, multi ? 'Clear cells' : `Clear ${big.columns[rect.c1]?.name ?? ''}`, () => null);
  };
  /** Ctrl+D copies the block's top row down it; Ctrl+R copies its left column across. */
  /** Where a fill handle drag reaches: further down, or else further right, from the block. */
  const fillReach = (b: { r1: number; r2: number; c1: number; c2: number }, to: { pos: number; col: number } | null) => {
    if (!to) return null;
    const dr = to.pos - b.r2, dc = to.col - b.c2;
    if (dr > 0 && dr >= dc) return { r1: b.r1, r2: Math.min(to.pos, total - 1), c1: b.c1, c2: b.c2, down: true };
    if (dc > 0) return { r1: b.r1, r2: b.r2, c1: b.c1, c2: Math.min(to.col, big.columns.length - 1), down: false };
    return null;
  };
  finishFill.current = () => {
    const b = filling.current;
    if (!b) return;
    filling.current = null;
    const reach = fillReach(b, fillTo);
    setFillTo(null);
    if (!reach) return;
    setCorner({ pos: reach.r2, col: reach.c2 });
    if (reach.down) void fillDown(b.r1, b.r2, b.c1, b.c2, reach.r2, true, 'Auto Fill');
    else void fillRight(b.r1, b.r2, b.c1, b.c2, reach.c2, true, 'Auto Fill');
  };
  const startFill = (e: React.MouseEvent) => {
    if (e.button !== 0 || !rect) return;
    e.preventDefault(); e.stopPropagation();
    filling.current = { r1: rect.r1, r2: Math.min(rect.r2, total - 1), c1: rect.c1, c2: Math.min(rect.c2, big.columns.length - 1) };
    setFillTo({ pos: rect.r2, col: rect.c2 });
  };
  /** Double-clicking the fill handle fills the block down to the last row, as on a sheet. */
  const fillToEnd = (e: React.MouseEvent) => {
    e.preventDefault(); e.stopPropagation();
    filling.current = null; setFillTo(null);
    if (!rect) return;
    const r2 = Math.min(rect.r2, total - 1);
    setCorner({ pos: total - 1, col: rect.c2 });
    void fillDown(rect.r1, r2, rect.c1, rect.c2, total - 1, true, 'Auto Fill');
  };
  const fillFrom = (down: boolean) => {
    if (!rect || !canEdit) return;
    if (down) void fillDown(rect.r1, rect.r1, rect.c1, rect.c2, rect.r2, false);
    else void fillRight(rect.r1, Math.min(rect.r2, total - 1), rect.c1, rect.c1, rect.c2, false);
  };
  /** The rows lo..hi as tab-separated text, read from DuckDB a chunk at a time (with progress) when long. */
  const rowsTsv = async (lo: number, hi: number, c1: number, c2: number, head?: string): Promise<string | null> => {
    const n = hi - lo + 1, w = c2 - c1 + 1;
    if (n * w > COPY_CELLS) {
      useStore.getState().toast(`That is ${(n * w).toLocaleString()} cells. Copy up to ${COPY_CELLS.toLocaleString()} cells at a time (a million rows of five columns), or use CSV to download every row.`, 'error');
      return null;
    }
    const ui = useUi.getState();
    const long = n > COPY_CHUNK;
    const out: string[] = head ? [head] : [];
    // formulas in the block go with it for a paste in MeeBI (column formulas and formulas typed in cells)
    const names = big.columns.slice(c1, c2 + 1).map(c => c.name);
    const anyFx = !head && n <= BLOCK_ROWS && (cellFx.size > 0 || names.some(nm => colFx.has(nm)));
    const grid: (string | null)[][] = [];
    let hasFx = false;
    try {
      for (let a = lo; a <= hi; a += COPY_CHUNK) {
        const b = Math.min(hi, a + COPY_CHUNK - 1);
        if (long) ui.setLoading({ title: 'Copying', done: (a - lo) / n, stage: `${(a - lo).toLocaleString()} of ${n.toLocaleString()} rows` });
        const { rows: part, rids } = await rowsIn(a, b);
        for (let i = 0; i < part.length; i++) {
          out.push(part[i].slice(c1, c2 + 1).map((v, k) => tsvCell(show(v, c1 + k, a + i))).join('\t'));
          if (anyFx) {
            const fs = names.map(nm => cellFx.get(bigCellKey(rids[i], nm))?.formula ?? colFx.get(nm)?.formula ?? null);
            if (fs.some(Boolean)) hasFx = true;
            grid.push(fs);
          }
        }
      }
    } finally { if (long) ui.setLoading(null); }
    const tsv = out.join('\n');
    copiedFormulas = hasFx ? { tableId: table.id, tsv, r1: lo, c1, grid } : null;
    return tsv;
  };
  const blockTsv = async (): Promise<string | null> => {
    if (rowSel) {
      const lo = Math.min(rowSel.a, rowSel.b), hi = Math.min(Math.max(rowSel.a, rowSel.b), total - 1);
      return rowsTsv(lo, hi, 0, big.columns.length - 1, big.columns.map(c => c.name).join('\t'));
    }
    if (!rect) return null;
    const r2 = Math.min(rect.r2, total - 1), c2 = Math.min(rect.c2, big.columns.length - 1);
    if (r2 < rect.r1 || c2 < rect.c1) return '';
    return rowsTsv(rect.r1, r2, rect.c1, c2);
  };
  /** Copy (and cut): straight onto the clipboard when the rows are on screen, else once they are read. */
  const onCopy = (e: React.ClipboardEvent, cut: boolean) => {
    if (editing) return;
    e.preventDefault();
    const loaded = rect && !rowSel && (() => { for (let p = rect.r1; p <= Math.min(rect.r2, total - 1); p++) if (!rowAt(p)?.r) return false; return true; })();
    const done = (tsv: string | null) => {
      if (tsv === null) return;
      useStore.getState().toast(rowSel ? 'Copied the rows.' : multi ? 'Copied the cells.' : 'Copied.', 'success');
      if (cut) void clearBlock();
    };
    if (loaded && rect.r2 - rect.r1 < 5000) {
      void blockTsv().then(tsv => { if (tsv !== null) void navigator.clipboard?.writeText(tsv).catch(() => undefined); });
      // the synchronous path keeps the browser's own clipboard in step
      const r2 = Math.min(rect.r2, total - 1), c2 = Math.min(rect.c2, big.columns.length - 1);
      const lines: string[] = [];
      for (let p = rect.r1; p <= r2; p++) lines.push(rowAt(p)!.r!.slice(rect.c1, c2 + 1).map((v, k) => tsvCell(show(v, rect.c1 + k, p))).join('\t'));
      e.clipboardData.setData('text/plain', lines.join('\n'));
      done(lines.join('\n'));
      return;
    }
    void blockTsv().then(async tsv => { if (tsv === null) return; await navigator.clipboard?.writeText(tsv); done(tsv); })
      .catch(err => useStore.getState().toast(`Couldn't copy: ${(err as Error).message}`, 'error'));
  };
  /** Paste a block of text at the active cell: past the last row it adds rows, past the last column it adds columns. */
  const pasteText = async (text: string, o?: { op?: string; skipBlanks?: boolean; transpose?: boolean }) => {
    if (!rect || !canEdit) { if (open && !big.inMemory) useStore.getState().toast(NOT_EDITABLE(big.fileName), 'error'); return; }
    let grid = splitDelimited(text.replace(/\r\n?/g, '\n').replace(/\n$/, ''), '\t');
    if (!grid.length) return;
    if (o?.transpose) grid = specialGrid(grid, { transpose: true });
    const op = (o?.op ?? 'none') as 'none' | 'add' | 'subtract' | 'multiply' | 'divide';
    const fxGrid = copiedFormulas && copiedFormulas.tableId === table.id && copiedFormulas.tsv === text.replace(/\r\n?/g, '\n').replace(/\n$/, '') && !o?.transpose ? copiedFormulas.grid : null;
    // one value pasted into a block fills the block, as on a sheet
    if (grid.length === 1 && grid[0].length === 1 && multi && op === 'none' && !o?.skipBlanks) {
      const f = fxGrid?.[0]?.[0], at = sel ?? { pos: rect.r1, col: rect.c1 };
      return fillBlock(f ? ('sql' in formulaToSql(f, big.columns.map(c => c.name)) ? f : shiftFormula(f, at.pos - copiedFormulas!.r1, at.col - copiedFormulas!.c1)) : grid[0][0]);
    }
    const h = grid.length, w = Math.max(...grid.map(r => r.length));
    const r0 = rect.r1, c0 = rect.c1;
    if (tooMany(h)) return;
    const toast = useStore.getState().toast;
    const ui = useUi.getState();
    if (h > 2000) ui.setLoading({ title: 'Pasting', done: 0.3, stage: `${h.toLocaleString()} rows` });
    try {
      const cur = () => useStore.getState().wb.tables.find(x => x.id === table.id)!;
      // new columns first, typed from what is pasted into them
      for (let j = big.columns.length; j < c0 + w; j++) {
        const vals = grid.map(r => r[j - c0] ?? '').filter(v => v.trim() !== '');
        const ps = vals.map(v => parseInput(v, dateOrder));
        const type = vals.length && ps.every(p => typeof p.value === 'number') ? (ps.every(p => p.format && isDateFormat(p.format)) ? 'DATE' : 'DOUBLE') : 'VARCHAR';
        const name = freeName(cur(), 'Column');
        if (!(await changeBig(table.id, { op: 'addColumn', name, type }, `Add column ${name}`))) return;
      }
      const cols = cur().big!.columns;
      const valueOf = (s: string, j: number): Raw => {
        let v = asValue(s, cols[j]);
        if (typeKind(cols[j].type) === 'text' && v !== null && typeof v !== 'string') v = String(v);
        return v;
      };
      const bad = (v: Raw, j: number, pos = r0) => { const why = misfit(v, cols[j]); if (why) toast(why, 'error'); return !!why || (j < big.columns.length && invalid(v, j, pos)); };
      const inRows = Math.max(0, Math.min(h, total - r0));
      if (inRows) {
        const { rows: all, rids } = await rowsIn(r0, r0 + inRows - 1);
        const cells: BigCellChange[] = [];
        for (let k = 0; k < all.length; k++) {
          for (let x = 0; x < (grid[k]?.length ?? 0); x++) {
            const j = c0 + x, old = all[k][j] ?? null;
            if (o?.skipBlanks && grid[k][x] === '') continue;
            // a block copied here with formulas pastes the formulas, their references moved, as on a sheet
            const f = fxGrid?.[k]?.[x];
            if (f && op === 'none') {
              if ('sql' in formulaToSql(f, cols.map(c => c.name))) { cells.push({ rid: rids[k], col: cols[j].name, type: cols[j].type, value: old, old, formula: f }); continue; }
              const moved = shiftFormula(f, r0 - copiedFormulas!.r1, c0 - copiedFormulas!.c1);
              const fv = await workOutCell(moved, table, all[k], p => rowAt(p)?.r ?? null);
              if (fv instanceof CellError) { toast(`${moved} gives ${fv.code}`, 'error'); return; }
              const val = typeKind(cols[j].type) === 'text' && fv !== null && typeof fv !== 'string' ? String(fv) : fv;
              if (bad(val, j, r0 + k)) return;
              cells.push({ rid: rids[k], col: cols[j].name, type: cols[j].type, value: val, old, formula: moved });
              continue;
            }
            let v = valueOf(grid[k][x], j);
            if (op !== 'none') {
              // Add, Subtract, Multiply, Divide combine the pasted number with the cell's own
              if (typeof old !== 'number' || typeof v !== 'number') continue;
              const n = combine(old, v, op);
              if (n === null) { toast('Can\'t divide by zero.', 'error'); return; }
              v = n;
            }
            if (bad(v, j, r0 + k)) return;
            if (v !== old) cells.push({ rid: rids[k], col: cols[j].name, type: cols[j].type, value: v, old });
          }
        }
        if (cells.length && !(await changeBig(table.id, { op: 'cells', cells }, 'Paste'))) return;
      }
      if (h > inRows) {
        let rid = newRowId(cur());
        const add: Raw[][] = [], rids: number[] = [];
        for (let k = inRows; k < h; k++) {
          const row: Raw[] = cols.map(() => null);
          for (let x = 0; x < grid[k].length; x++) { const j = c0 + x, v = valueOf(grid[k][x], j); if (bad(v, j, r0 + k)) return; row[j] = v; }
          add.push(row); rids.push(rid++);
        }
        await changeBig(table.id, { op: 'appendRows', rids, rows: add, cols: cols.map(c => c.name), types: cols.map(c => c.type) }, h - inRows === 1 ? 'Paste a row' : `Paste ${(h - inRows).toLocaleString()} rows`);
      }
      setCorner(h > 1 || w > 1 ? { pos: r0 + h - 1, col: c0 + w - 1 } : null);
    } finally { ui.setLoading(null); }
  };
  const onPaste = (e: React.ClipboardEvent) => {
    if (editing) return;
    e.preventDefault();
    const text = e.clipboardData.getData('text/plain');
    if (text) void pasteText(text);
  };
  // Point mode for formula editing (Excel / Google Sheets style):
  interface PointSpan {
    start: number;
    end: number;
    anchor: { pos: number; col: number };
    focus: { pos: number; col: number };
  }
  const pointSpan = useRef<PointSpan | null>(null);
  const pointingDrag = useRef(false);

  const cellRefStr = (pos: number, col: number) => `${colToLetters(table.c1 + col)}${sheetRow(pos)}`;
  const rangeRefStr = (a: { pos: number; col: number }, b: { pos: number; col: number }) => {
    if (a.pos === b.pos && a.col === b.col) return cellRefStr(a.pos, a.col);
    const r1 = Math.min(a.pos, b.pos), r2 = Math.max(a.pos, b.pos);
    const c1 = Math.min(a.col, b.col), c2 = Math.max(a.col, b.col);
    return `${colToLetters(table.c1 + c1)}${sheetRow(r1)}:${colToLetters(table.c1 + c2)}${sheetRow(r2)}`;
  };
  const canPoint = (text: string, caret: number): boolean => {
    if (!text.startsWith('=')) return false;
    if (pointSpan.current && pointSpan.current.end === caret) return true;
    let i = caret - 1;
    while (i >= 0 && text[i] === ' ') i--;
    if (i < 0) return false;
    let q = false;
    for (let k = 0; k < caret; k++) if (text[k] === '"') q = !q;
    if (q) return false;
    if (caret < text.length && /[A-Za-z0-9_$]/.test(text[caret])) return false;
    return /[=(,+\-*/&^<>:;{]/.test(text[i]);
  };
  const typedRangeStartBig = (text: string, caret: number): { start: number; cell: { pos: number; col: number } } | null => {
    const m = /(\$?([A-Za-z]{1,7})\$?(\d+)):$/.exec(text.slice(0, caret));
    if (!m) return null;
    const before = text[m.index - 1];
    if (before !== undefined && /[A-Za-z0-9_.!]/.test(before)) return null;
    const c = lettersToCol(m[2]) - table.c1;
    const sheetR = parseInt(m[3], 10);
    const tablePos = sheetR - (table.headerRow + 2);
    return { start: m.index, cell: { pos: tablePos, col: c } };
  };
  const insertRef = (ref: string) => {
    const cur = editingRef.current;
    if (!cur) return;
    const ps = pointSpan.current && pointSpan.current.end === cur.caret ? pointSpan.current : null;
    const start = ps ? ps.start : cur.caret;
    const end = ps ? ps.end : cur.caret;
    const text = cur.text.slice(0, start) + ref + cur.text.slice(end);
    const caret = start + ref.length;
    setEditing({ ...cur, text, caret });
    caretTo.current = caret;
    pointSpan.current = null;
    requestAnimationFrame(() => editBox.current?.focus());
  };
  const colRef = (j: number) => { const n = big.columns[j]?.name ?? ''; return /[^A-Za-z0-9_ ]/.test(n) ? `[${n}]` : n; };

  // The Name Box, the formula bar and the ribbon follow the selection. The store keeps it in sheet cells:
  // a record is on sheet row `firstRow + position`, a column on `table.c1 + column`; whole columns and
  // whole rows are kept as such, so the Home tab's formats and Format > Row height reach every row.
  const pushed = useRef('');
  const storeSel = (): { anchor: { r: number; c: number }; focus: { r: number; c: number } } | null => {
    if (!sel) return null;
    const lastCol = Math.max(0, (sheetOf?.colCount ?? 26) - 1);
    if (rowSel) return { anchor: { r: firstRow + Math.min(rowSel.a, rowSel.b), c: 0 }, focus: { r: firstRow + Math.max(rowSel.a, rowSel.b), c: lastCol } };
    if (wholeCols && rect) return { anchor: { r: 0, c: table.c1 + rect.c1 }, focus: { r: 1_048_575, c: table.c1 + Math.min(rect.c2, nCols - 1) } };
    const cell = (pos: number, col: number) => ({ r: firstRow + pos, c: table.c1 + col });
    if (fixed && rect && inRect(sel.pos, sel.col)) return { anchor: cell(rect.r1, rect.c1), focus: cell(rect.r2, rect.c2) };
    return { anchor: cell(sel.pos, sel.col), focus: corner ? cell(corner.pos, corner.col) : cell(sel.pos, sel.col) };
  };
  useEffect(() => {
    if (!isActive) return;
    const next = storeSel();
    if (!next) return;
    const key = JSON.stringify(next);
    const cur = useStore.getState().selections[table.sheetId];
    pushed.current = key;
    if (cur && JSON.stringify({ anchor: cur.anchor, focus: cur.focus }) === key) return;
    useStore.getState().select(table.sheetId, next.anchor, next.focus);
  }, [isActive, sel?.pos, sel?.col, corner?.pos, corner?.col, rowSel?.a, rowSel?.b, fixed, wholeCols, table.sheetId, table.c1, firstRow, nCols]); // eslint-disable-line react-hooks/exhaustive-deps
  // Go To, the Name Box, Find and the comments list move the store's selection: the grid goes there
  useEffect(() => {
    if (!isActive) return;
    return useStore.subscribe((st, prev) => {
      if (st.activeSheetId !== table.sheetId) return;
      const a = st.selections[table.sheetId];
      if (!a || a === prev.selections[table.sheetId]) return;
      if (JSON.stringify({ anchor: a.anchor, focus: a.focus }) === pushed.current) return;
      tools.current?.reveal();
    });
  }, [isActive, table.sheetId]);
  // what the active cell holds, for the formula bar (the rows are in DuckDB, not in the sheet)
  const activeText = (() => {
    if (sel && sel.pos >= total) return editing ? editing.text : below[belowKey(sel.pos, sel.col)] ?? '';
    if (sel && editing && editing.pos === sel.pos && editing.col === sel.col) return editing.text;
    if (!sel || sel.col >= big.columns.length) return '';
    const r = rowAt(sel.pos)?.r;
    return r ? formulaAt(sel.pos, sel.col) ?? show(r[sel.col] ?? null, sel.col, sel.pos) : '';
  })();
  useEffect(() => {
    if (!isActive) return;
    setBigActive(sel ? { sheetId: table.sheetId, text: activeText, editable: canEdit } : null);
  }, [isActive, sel?.pos, sel?.col, activeText, canEdit, table.sheetId]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => () => { if (activeRef.current) setBigActive(null); }, []);

  // the sum, average, count, min and max of the block, as on a sheet's status bar (evaluated via DuckDB over all rows)
  const [blockStats, setBlockStats] = useState<{ count: number; nums: number; sum: number; min: number | null; max: number | null } | null>(null);

  const rectKey = rect ? `${rect.r1},${rect.r2},${rect.c1},${rect.c2}|${version}` : '';
  useEffect(() => {
    setBlockStats(null);
    if (!rect || !multi || !open) return;
    let live = true;
    const t = setTimeout(async () => {
      const c2 = Math.min(rect.c2, big.columns.length - 1), r2 = Math.min(rect.r2, total - 1);
      if (c2 < rect.c1 || r2 < rect.r1) return;
      const cols = big.columns.slice(rect.c1, c2 + 1);
      try {
        const { queryFrame, ridExpr } = await import('../../io/duck');
        const { whereOf, orderOf } = await import('../../io/bigTables');
        const parts = cols.flatMap(c => [
          `COUNT(NULLIF(CAST(${qid(c.name)} AS VARCHAR), ''))`,
          `COUNT(TRY_CAST(${qid(c.name)} AS DOUBLE))`,
          `COALESCE(SUM(TRY_CAST(${qid(c.name)} AS DOUBLE)), 0)`,
          `MIN(TRY_CAST(${qid(c.name)} AS DOUBLE))`,
          `MAX(TRY_CAST(${qid(c.name)} AS DOUBLE))`
        ]);

        let f: import('../../engine/pipeline').Frame;
        if (rect.r1 === 0 && r2 >= total - 1) {
          const whereSql = whereOf(table, shown);
          f = await queryFrame(`SELECT ${parts.join(', ')} FROM ${qid(big.view)}${whereSql}`);
        } else {
          const rid = ridExpr(big.view);
          const whereSql = whereOf(table, shown);
          const orderSql = orderOf(shown, rid);
          const subLimit = r2 - rect.r1 + 1;
          const subOffset = rect.r1;
          const colList = cols.map(c => qid(c.name)).join(', ');
          f = await queryFrame(
            `SELECT ${parts.join(', ')} FROM (SELECT ${colList} FROM ${qid(big.view)}${whereSql}${orderSql} LIMIT ${subLimit} OFFSET ${subOffset}) AS sub`
          );
        }
        const r = (f.rows[0] ?? []).map(v => (v != null ? Number(v) : null));
        let count = 0, nums = 0, sum = 0;
        let min: number | null = null;
        let max: number | null = null;
        for (let k = 0; k < cols.length; k++) {
          count += Number(r[k * 5] ?? 0);
          nums += Number(r[k * 5 + 1] ?? 0);
          sum += Number(r[k * 5 + 2] ?? 0);
          const cMin = r[k * 5 + 3];
          const cMax = r[k * 5 + 4];
          if (cMin !== null) {
            min = min === null ? cMin : Math.min(min, cMin);
          }
          if (cMax !== null) {
            max = max === null ? cMax : Math.max(max, cMax);
          }
        }
        if (live) setBlockStats({ count, nums, sum, min, max });
      } catch { /* the bar stays empty on error */ }
    }, 150);
    return () => { live = false; clearTimeout(t); };
  }, [rectKey]); // eslint-disable-line react-hooks/exhaustive-deps
  // the numbers go to the status bar at the bottom, next to the zoom, as on any sheet
  useEffect(() => {
    if (!isActive) return;
    useUi.getState().setBigSelStats(blockStats ? { sheetId: table.sheetId, ...blockStats } : null);
  }, [isActive, blockStats, table.sheetId]);
  useEffect(() => () => {
    const cur = useUi.getState().bigSelStats;
    if (cur?.sheetId === table.sheetId) useUi.getState().setBigSelStats(null);
  }, [table.sheetId]);

  const onKey = (e: React.KeyboardEvent) => {
    if (editing) return;
    if (appShortcut(e)) return;
    const mod = e.ctrlKey || e.metaKey;
    // Ctrl+2, 3 and 4 are Excel's other keys for bold, italic and underline
    const k = mod && !e.shiftKey && !e.altKey ? ({ '2': 'b', '3': 'i', '4': 'u' } as Record<string, string>)[e.key] ?? e.key.toLowerCase() : e.key.toLowerCase();
    const st = useStore.getState();
    const km = keyMode.current;
    if (e.key === 'F8' && !mod && !e.altKey) { e.preventDefault(); km.extend = !km.extend; st.toast(km.extend ? 'Extend selection: the arrow keys now stretch the selection. F8 or Esc to stop.' : 'Extend selection is off.', 'info'); return; }
    if (e.key === 'End' && !mod && !e.shiftKey && !e.altKey) { e.preventDefault(); km.end = !km.end; return; }
    const endJump = km.end && e.key.startsWith('Arrow');
    if (e.key !== 'Shift') km.end = false;
    if (e.key === 'Escape') km.extend = false;
    if (e.key === 'Backspace' && e.shiftKey && sel) { e.preventDefault(); setCorner(null); setRowSel(null); return; }
    // the sheet's other keys: paste special, filter, go to, find and replace, repeat, charts, sheets
    if (mod && e.altKey && k === 'v') { e.preventDefault(); useUi.getState().open('pasteSpecial'); return; }
    if (mod && e.altKey && k === 'm' && sel) { e.preventDefault(); openCardAt(sel.pos, sel.col, true, !sheetOf?.comments?.[keyOf(sel.pos, sel.col)]); return; }
    if (mod && e.shiftKey && k === 'l') { e.preventDefault(); toggleFilter(); return; }
    if (mod && !e.shiftKey && k === 'g') { e.preventDefault(); useUi.getState().open('goTo'); return; }
    if (mod && !e.shiftKey && k === 'h') { e.preventDefault(); tools.current!.openFind(true); return; }
    if (mod && !e.shiftKey && k === 'e') { e.preventDefault(); void flashFillBig(); return; }
    if (mod && !e.shiftKey && k === 'k') { e.preventDefault(); useUi.getState().open('link'); return; }
    if (mod && (k === '9' || k === '0') && !e.shiftKey) { e.preventDefault(); if (k === '9') hideSelectedRows(true); else if (rect) st.hideCols(Array.from({ length: Math.min(rect.c2, big.columns.length - 1) - rect.c1 + 1 }, (_, i) => table.c1 + rect.c1 + i), true); return; }
    // Ctrl+Shift+( and ) show the rows and columns hidden in or next to the selection
    if (mod && e.shiftKey && (e.key === '(' || e.key === ')')) {
      e.preventDefault();
      if (e.key === '(') hideSelectedRows(false);
      else if (rect) { const lo = Math.max(0, table.c1 + rect.c1 - 1); st.hideCols(Array.from({ length: rect.c2 - rect.c1 + 3 }, (_, i) => lo + i), false); }
      return;
    }
    if (mod && e.shiftKey && k === 'u') { e.preventDefault(); useUi.getState().setBarExpanded(!useUi.getState().barExpanded); return; }
    if (e.key === 'F2' && e.shiftKey && !e.altKey && sel) { e.preventDefault(); if (mod) openCardAt(sel.pos, sel.col, true, !sheetOf?.comments?.[keyOf(sel.pos, sel.col)]); else useUi.getState().open('note'); return; }
    if (e.key === 'ArrowDown' && e.altKey && !mod) { e.preventDefault(); openList(); return; }
    // Ctrl+Shift+O selects the first cell with a note or comment; Ctrl+Shift+* the data
    if (mod && e.shiftKey && k === 'o') {
      e.preventDefault();
      const keys = [...Object.keys(sheetOf?.notes ?? {}), ...Object.keys(sheetOf?.comments ?? {})].map(x => x.split(':').map(Number)).filter(([r, c]) => r >= firstRow && c >= table.c1).sort((a, b) => a[0] - b[0] || a[1] - b[1]);
      if (!keys.length) { st.toast('No cells on this sheet have notes or comments.', 'info'); return; }
      st.select(table.sheetId, { r: keys[0][0], c: keys[0][1] }, { r: keys[0][0], c: keys[0][1] });
      st.toast(`${keys.length} cell${keys.length === 1 ? ' has' : 's have'} a note or comment. The first is selected.`, 'info');
      return;
    }
    if (mod && e.shiftKey && (e.key === '*' || e.key === '8')) { e.preventDefault(); selectData(); return; }
    if (mod && e.key === 'Backspace' && sel) { e.preventDefault(); scrollTo(sel.pos); return; }
    // Ctrl+. moves the active cell round the corners of the selection
    if (mod && e.key === '.' && rect && sel) {
      e.preventDefault();
      const corners = [{ pos: rect.r1, col: rect.c1 }, { pos: rect.r1, col: rect.c2 }, { pos: rect.r2, col: rect.c2 }, { pos: rect.r2, col: rect.c1 }];
      const i = corners.findIndex(p => p.pos === sel.pos && p.col === sel.col);
      setFixed(rect);
      setSel(corners[(i + 1) % 4]);
      scrollTo(corners[(i + 1) % 4].pos, corners[(i + 1) % 4].col);
      return;
    }
    if (mod && (e.key === 'PageDown' || e.key === 'PageUp')) {
      e.preventDefault();
      const list = st.wb.sheets.filter(x => !x.hidden);
      const i = list.findIndex(x => x.id === table.sheetId);
      const next = list[(i + (e.key === 'PageDown' ? 1 : -1) + list.length) % list.length];
      if (next) st.setActiveSheet(next.id);
      return;
    }
    if (e.key === 'F4' && !mod) { e.preventDefault(); st.repeatLast(); return; }
    if (e.key === 'F11' && e.shiftKey) { e.preventDefault(); st.addSheet(); return; }
    if (e.key === 'F11' || (e.key === 'F1' && e.altKey)) { e.preventDefault(); insertChart('recommended'); return; }
    if (e.key === 'F9') { e.preventDefault(); bump(n => n + 1); pages.current.clear(); asked.current.clear(); gen.current++; return; }
    // Ctrl+C, X and V come as copy, cut and paste events; Ctrl+Z, Y, S, O and P are the app's own
    if (mod && !e.shiftKey && ['c', 'x', 'v', 'z', 'y', 's', 'o', 'p'].includes(k)) return;
    if (mod && k === 'a') { e.preventDefault(); selectData(); return; }
    if (!sel) { if (e.key.startsWith('Arrow') || e.key === 'Enter') { e.preventDefault(); go(0, 0); } return; }
    if (e.key === ' ' && !mod && !e.shiftKey && !e.altKey && toggleBoxes()) { e.preventDefault(); return; }
    // (Ctrl+Shift+R is Recalculate and Ctrl+Alt+D a cell style, as on a sheet: the app handles those)
    if (mod && k === 'd' && !e.shiftKey && !e.altKey) { e.preventDefault(); fillFrom(true); return; }
    if (mod && k === 'r' && !e.shiftKey && !e.altKey) { e.preventDefault(); fillFrom(false); return; }
    if (mod && e.shiftKey && k === 'r') return;
    // Ctrl+` shows formulas in place of their values; Ctrl+[ and Ctrl+] go to what a formula reads and what reads the cell
    if (mod && (e.key === '`' || e.code === 'Backquote') && !e.altKey) { e.preventDefault(); useUi.getState().setShowFormulas(!useUi.getState().showFormulas); return; }
    if (mod && (e.key === '[' || e.key === ']') && !e.altKey) { e.preventDefault(); traceBig(e.key === '[' ? 'pre' : 'dep'); return; }
    // Ctrl+Shift+& puts a box round the selection; Ctrl+Shift+_ takes its borders off
    if (mod && e.shiftKey && (e.key === '&' || e.key === '7') && !e.altKey) {
      e.preventDefault();
      if (rect && Math.min(rect.r2, total - 1) - rect.r1 > 5000) { st.toast('Put a box round up to 5,000 rows at a time, or give whole columns borders from Home > Borders.', 'info'); return; }
      outlineBorder();
      return;
    }
    if (mod && e.shiftKey && (e.key === '_' || e.key === '-') && e.code !== 'NumpadSubtract' && !e.altKey) { e.preventDefault(); st.styleSelection({ bd: undefined, bds: undefined }); return; }
    // formats, fonts and colours apply to the selected columns (every row), as the Home tab does
    const head = styleOf(sel.col);
    if (mod && !e.shiftKey && (k === 'b' || k === 'i' || k === 'u' || k === '5')) {
      e.preventDefault();
      const key = k === '5' ? 's' : k;
      st.styleSelection({ [key]: !head?.[key as 'b' | 'i' | 'u' | 's'] });
      return;
    }
    if (mod && e.shiftKey) {
      const fmts: Record<string, string | undefined> = { '$': currencyFormat({ code: defaultCurrencyCode(st.wb.settings) }), '%': '0%', '#': 'dd-mmm-yy', '@': 'h:mm AM/PM', '!': '#,##0.00', '~': undefined, '^': '0.00E+00' };
      if (e.key in fmts) { e.preventDefault(); st.styleSelection({ nf: fmts[e.key] }); return; }
      if (e.key === ':') { e.preventDefault(); const n = new Date(); startEdit(sel.pos, sel.col, `${n.getHours()}:${String(n.getMinutes()).padStart(2, '0')}`); return; }
      if (e.key === '"') { e.preventDefault(); copyAbove(); return; }
    }
    if (mod && k === '1') { e.preventDefault(); useUi.getState().open('formatCells'); return; }
    if (mod && k === ';') { e.preventDefault(); const n = new Date(); startEdit(sel.pos, sel.col, `${n.getFullYear()}-${n.getMonth() + 1}-${n.getDate()}`); return; }
    if (mod && k === "'") { e.preventDefault(); copyAbove(); return; }
    if (mod && k === 'f') { e.preventDefault(); findBox.current?.focus(); findBox.current?.select(); return; }
    // Ctrl+- deletes the selected rows; Ctrl++ adds a row (or, with whole columns selected, a column)
    // (plain Ctrl+= / Ctrl+- zoom; Ctrl+numpad- deletes rows, Ctrl++ adds one)
    if (mod && e.key === '-' && e.code === 'NumpadSubtract') { e.preventDefault(); if (rowSel) void deleteRows(rowSel.a, rowSel.b); else if (rect && !wholeCols) void deleteRows(rect.r1, Math.min(rect.r2, total - 1)); return; }
    if (mod && e.key === '+') { e.preventDefault(); if (wholeCols) void addColumn('VARCHAR'); else void addRow(); return; }
    if (e.altKey && e.key === '=') { e.preventDefault(); void autoSum(); return; }
    const step = Math.max(1, visible - 2);
    const moves: Record<string, [number, number]> = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], PageDown: [step, 0], PageUp: [-step, 0] };
    if (moves[e.key] && e.altKey && (e.key === 'PageDown' || e.key === 'PageUp')) {
      // Alt+Page Down / Up: a screen to the right or left
      e.preventDefault();
      const n = Math.max(1, Math.floor((box.current?.clientWidth ?? 800) / 140)), from = e.shiftKey || km.extend ? corner ?? sel : sel;
      const c = from.col + (e.key === 'PageDown' ? n : -n);
      if (e.shiftKey || km.extend) extend(from.pos, c); else go(from.pos, c);
      return;
    }
    if (moves[e.key]) {
      e.preventDefault();
      const [dr, dc] = moves[e.key];
      const ext = e.shiftKey || km.extend;
      const jumpTo = mod || endJump;
      const from = ext ? corner ?? sel : sel;
      // Ctrl+arrow goes to the edge of the data (from past it, back to the data's edge), as on a sheet
      const p = jumpTo && dr ? (dr > 0 ? (from.pos >= total - 1 ? span - 1 : total - 1) : (from.pos > total ? total - 1 : 0)) : stepRow(from.pos, dr);
      const c = jumpTo && dc ? (dc > 0 ? (from.col >= big.columns.length - 1 ? nCols - 1 : big.columns.length - 1) : (from.col > big.columns.length ? big.columns.length - 1 : 0)) : from.col + dc;
      if (ext) extend(p, c); else go(p, c);
      return;
    }
    if (e.key === 'Tab') { e.preventDefault(); if (multi) moveInBlock(0, e.shiftKey ? -1 : 1); else go(sel.pos, sel.col + (e.shiftKey ? -1 : 1)); return; }
    // Enter moves down (within a selected block, as on a sheet); F2 edits
    if (e.key === 'Enter') { e.preventDefault(); if (multi) moveInBlock(e.shiftKey ? -1 : 1, 0); else go(stepRow(sel.pos, e.shiftKey ? -1 : 1), sel.col); return; }
    if (e.key === ' ' && mod && e.shiftKey) { e.preventDefault(); selectData(); return; }
    if (e.key === ' ' && mod) { e.preventDefault(); selectColumns(rect!.c1, rect!.c2); return; }
    if (e.key === ' ' && e.shiftKey) { e.preventDefault(); setRowSel({ a: rect!.r1, b: rect!.r2 }); setCorner(null); return; }
    if (e.key === 'Home') { e.preventDefault(); if (e.shiftKey || km.extend) extend(mod ? 0 : (corner ?? sel).pos, 0); else go(mod ? 0 : sel.pos, 0); return; }
    if (e.key === 'End') { e.preventDefault(); if (e.shiftKey) extend(mod ? total - 1 : (corner ?? sel).pos, big.columns.length - 1); else go(mod ? total - 1 : sel.pos, big.columns.length - 1); return; }
    if (e.key === 'F2') { e.preventDefault(); startEdit(sel.pos, sel.col, undefined, false); return; }
    if (e.key === 'Delete') { e.preventDefault(); if (rowSel) void deleteRows(rowSel.a, rowSel.b); else if (deleteBoxes()) return; else if (canEdit) void clearBlock(); return; }
    // Backspace empties the cell and starts typing in it, as on a sheet
    if (e.key === 'Backspace') { e.preventDefault(); if (rowSel) void deleteRows(rowSel.a, rowSel.b); else if (multi) void clearBlock(); else startEdit(sel.pos, sel.col, ''); return; }
    if (e.key === 'ContextMenu' || (e.key === 'F10' && e.shiftKey)) {
      e.preventDefault();
      const el = box.current?.querySelector('[data-active="1"]') as HTMLElement | null;
      const r = el?.getBoundingClientRect() ?? box.current!.getBoundingClientRect();
      cellMenu({ preventDefault() {}, clientX: r.left + 8, clientY: r.bottom } as unknown as React.MouseEvent, sel.pos, sel.col);
      return;
    }
    if (e.key === 'Escape') { pointSpan.current = null; setRowSel(null); setCorner(null); setCard(null); useUi.getState().setFormatPainter(null); if (special) { setSpecial(null); useUi.getState().setTrace(null); } return; }
    if (e.key.length === 1 && !mod && !e.altKey) { e.preventDefault(); startEdit(sel.pos, sel.col, e.key); }
  };
  /** The active cell moves through the block (Enter, Tab), wrapping as on a sheet. */
  const moveInBlock = (dr: number, dc: number) => {
    if (!rect || !sel) return;
    let { pos, col } = sel;
    pos = dr ? stepRow(pos, dr) : pos; col += dc;
    if (dr) {
      if (pos > rect.r2) { pos = rect.r1; col = col + 1 > rect.c2 ? rect.c1 : col + 1; }
      if (pos < rect.r1) { pos = rect.r2; col = col - 1 < rect.c1 ? rect.c2 : col - 1; }
    } else {
      if (col > rect.c2) { col = rect.c1; pos = pos + 1 > rect.r2 ? rect.r1 : pos + 1; }
      if (col < rect.c1) { col = rect.c2; pos = pos - 1 < rect.r1 ? rect.r2 : pos - 1; }
    }
    setFixed(rect);
    setSel({ pos, col });
    scrollTo(pos, col);
  };
  /** The columns a formula reads: its own row's columns (both DuckDB formulas and ones the engine works out). */
  const formulaReads = (f: string): number[] => {
    const names = big.columns.map(c => c.name.toLowerCase());
    const out = new Set<number>();
    for (const m of f.split('"').filter((_, k) => k % 2 === 0).join(' ').matchAll(/\[@?(?:\[([^\]]+)\]|([^\[\]]+))\]/g)) {
      const j = names.indexOf((m[1] ?? m[2] ?? '').trim().toLowerCase());
      if (j >= 0) out.add(j);
    }
    return [...out].sort((a, b) => a - b);
  };
  /** Ctrl+[ goes to the cells the active cell's formula reads; Ctrl+] to the cells on its row whose formulas read it. */
  const traceBig = (kind: 'pre' | 'dep') => {
    const st = useStore.getState();
    if (!sel || sel.pos >= total || sel.col >= big.columns.length) return;
    let cols: number[];
    if (kind === 'pre') {
      const f = formulaAt(sel.pos, sel.col);
      if (!f) { st.toast('The active cell has no formula, so it has no precedents.', 'info'); return; }
      cols = formulaReads(f);
      if (!cols.length) { st.toast(`${f} doesn't read any cell of this row.`, 'info'); return; }
    } else {
      cols = big.columns.map((_, j) => j).filter(j => j !== sel.col && formulaReads(formulaAt(sel.pos, j) ?? '').includes(sel.col));
      if (!cols.length) { st.toast('No formulas on this row read the active cell.', 'info'); return; }
    }
    // the cells are on the same row: the block from the first to the last, the active cell on the first
    setSel({ pos: sel.pos, col: cols[0] }); setCorner({ pos: sel.pos, col: cols[cols.length - 1] }); setRowSel(null); setFixed(null);
    scrollTo(sel.pos, cols[0]);
    st.toast(`${kind === 'pre' ? 'Reads' : 'Read by'} ${cols.map(j => big.columns[j].name).join(', ')}.`, 'info');
  };
  /** Go To Special on a big table: count the cells of that kind over every row and mark the ones in view. */
  const goToSpecial = async (kind: GoToSpecialKind) => {
    const st = useStore.getState();
    const c1 = rect && !(rect.c1 === rect.c2 && rect.r1 === rect.r2) ? Math.min(rect.c1, big.columns.length - 1) : 0;
    const c2 = rect && !(rect.c1 === rect.c2 && rect.r1 === rect.r2) ? Math.min(rect.c2, big.columns.length - 1) : big.columns.length - 1;
    const names = big.columns.slice(c1, c2 + 1).map(c => c.name);
    const where = names.length === big.columns.length ? 'in the table' : `in ${names.join(', ')}`;
    let count = 0;
    try {
      if (kind === 'blanks' || kind === 'constants') {
        const { queryFrame } = await import('../../io/duck');
        const blank = (c: string) => `COUNT(*) FILTER (WHERE ${qid(c)} IS NULL OR CAST(${qid(c)} AS VARCHAR) = '')`;
        const f = await queryFrame(`SELECT ${names.map(blank).join(', ')} FROM ${qid(big.view)}`);
        const blanks = (f.rows[0] ?? []).reduce((a: number, v) => a + Number(v ?? 0), 0);
        if (kind === 'blanks') count = blanks;
        else {
          const fx = names.filter(nm => colFx.has(nm)).length * total + [...cellFx.values()].filter(x => names.includes(x.col) && !colFx.has(x.col)).length;
          count = Math.max(0, names.length * total - blanks - fx);
        }
      } else if (kind === 'formulas') {
        count = names.filter(nm => colFx.has(nm)).length * total + [...cellFx.values()].filter(x => names.includes(x.col) && !colFx.has(x.col)).length;
      } else if (kind === 'notes') {
        count = [...Object.keys(sheetOf?.notes ?? {}), ...Object.keys(sheetOf?.comments ?? {})].filter(k => { const [r, c] = k.split(':').map(Number); return r >= firstRow && c >= table.c1 + c1 && c <= table.c1 + c2; }).length;
      } else if (kind === 'condFormats' || kind === 'validation') {
        const list = kind === 'condFormats' ? sheetOf?.condFormats ?? [] : sheetOf?.validations ?? [];
        const hit = names.filter((_, k) => list.some(x => table.c1 + c1 + k >= x.range.c1 && table.c1 + c1 + k <= x.range.c2 && x.range.r2 >= firstRow));
        count = hit.length * total;
      }
    } catch (e) { st.toast(`Couldn't count them: ${(e as Error).message}`, 'error'); return; }
    if (!count) { setSpecial(null); st.toast(kind === 'errors' ? 'No cells hold errors: a big table keeps a mistake as a blank.' : `No cells match ${where}.`, 'info'); return; }
    setSpecial({ kind, c1, c2 });
    useUi.getState().setTrace([]);
    st.toast(`${count.toLocaleString()} cell${count === 1 ? '' : 's'} ${where} match. They are marked as you scroll. Press Esc to clear the marks.`, 'success');
  };
  const specialHit = (pos: number, col: number, v: Raw): boolean => {
    if (!special || col < special.c1 || col > special.c2 || pos >= total) return false;
    const key = keyOf(pos, col);
    switch (special.kind) {
      case 'blanks': return v === null || v === '';
      case 'constants': return v !== null && v !== '' && !formulaAt(pos, col);
      case 'formulas': return !!formulaAt(pos, col);
      case 'notes': return !!(sheetOf?.notes?.[key] || sheetOf?.comments?.[key]);
      case 'condFormats': return !!sheetOf?.condFormats.some(x => table.c1 + col >= x.range.c1 && table.c1 + col <= x.range.c2 && firstRow + pos >= x.range.r1 && firstRow + pos <= x.range.r2);
      case 'validation': return !!(sheetOf && validationAt(sheetOf, firstRow + pos, table.c1 + col));
      default: return false;
    }
  };
  /**
   * Flash Fill (Ctrl+E): learn the pattern from the values typed in the active text column (the
   * examples in the rows read so far) and fill its blank cells on every row, as one DuckDB step.
   */
  const flashFillBig = async () => {
    const st = useStore.getState();
    const hint = 'Type one or two examples in a text column next to your data (such as first names from a Name column), then press Ctrl+E in that column.';
    if (!sel || sel.col >= big.columns.length) { st.toast(hint, 'info'); return; }
    if (!canEdit) { st.toast(locked ? 'This sheet is protected.' : NOT_EDITABLE(big.fileName), 'error'); return; }
    const target = big.columns[sel.col];
    if (typeKind(target.type) !== 'text') { st.toast(`Flash Fill fills a text column. ${target.name} holds ${typeKind(target.type) === 'number' ? 'numbers' : typeKind(target.type) === 'date' ? 'dates' : 'TRUE/FALSE'}.`, 'info'); return; }
    const others = big.columns.map((c, j) => ({ c, j })).filter(x => x.j !== sel.col);
    const examples: { sources: string[]; output: string }[] = [];
    for (const p of [...pages.current.keys()].sort((a, b) => a - b)) {
      for (const row of pages.current.get(p)!.rows) {
        const out = row?.[sel.col];
        if (out === null || out === undefined || out === '') continue;
        examples.push({ sources: others.map(x => flashSourceText(row[x.j] ?? null, x.c.type)), output: String(out) });
        if (examples.length >= 6) break;
      }
      if (examples.length >= 6) break;
    }
    if (!examples.length) { st.toast(hint, 'info'); return; }
    const prog = learn(examples.slice(0, 4)) ?? (examples.length > 1 ? learn(examples.slice(1, 5)) : null);
    if (!prog) { st.toast(`Flash Fill couldn't see a pattern in the examples in ${target.name}. Type another example or two and press Ctrl+E again.`, 'info'); return; }
    const pieces = prog.map(pc => (pc.kind === 'lit' ? pc : { ...pc, col: others[pc.col].c.name }));
    if (!flashFillSql(pieces)) { st.toast('That pattern takes the end of a text counted from its last word, which Flash Fill can only do on a sheet. Try an example that starts from the first word.', 'info'); return; }
    const step = { op: 'flashFill' as const, col: target.name, type: target.type, pieces };
    const n = await countOf(step).catch(() => 0);
    if (!n) { st.toast(`No blank cells in ${target.name} fit the pattern.`, 'info'); return; }
    const ui = useUi.getState();
    if (n > 50_000) ui.setLoading({ title: 'Flash Fill', done: 0.4, stage: `${n.toLocaleString()} cells` });
    try {
      if (await changeBig(table.id, step, 'Flash fill')) st.toast(`Flash Fill filled ${n.toLocaleString()} cell${n === 1 ? '' : 's'} in ${target.name}.`, 'success');
    } finally { if (n > 50_000) ui.setLoading(null); }
  };
  /** Ctrl+' : the value from the cell above, ready to change. */
  const copyAbove = () => {
    if (!sel || sel.pos === 0 || sel.col >= big.columns.length) return;
    const r = rowAt(sel.pos - 1)?.r;
    if (r) startEdit(sel.pos, sel.col, show(r[sel.col] ?? null, sel.col, sel.pos - 1));
  };
  /** Alt+= : the total of the column above the active cell (every row of it) typed in as a formula. */
  const autoSum = async (fn = 'SUM') => {
    if (!sel || sel.col >= big.columns.length) return;
    const c = big.columns[sel.col];
    if (typeKind(c.type) !== 'number' && fn !== 'COUNT' && fn !== 'COUNTA') { useStore.getState().toast(`${c.name} isn't a number column.`, 'info'); return; }
    startEdit(sel.pos, sel.col, `=${fn}(${table.name}[${colRef(sel.col)}])`, false);
  };

  // ── the ribbon's and dialogs' tools, on every row ──
  const colsOf = (cols: number[]) => [...new Set(cols.map(c => c - table.c1).filter(j => j >= 0 && j < big.columns.length))];
  const countOf = async (e: Parameters<typeof changeBig>[1]): Promise<number> => {
    const { queryFrame } = await import('../../io/duck');
    const sql = stepCountSql(big.view, { id: 'count', ...e } as BigEdit, big.columns.map(c => c.name));
    return sql ? Number((await queryFrame(sql)).rows[0]?.[0] ?? 0) : 0;
  };
  /** Replace all: in the selected columns, or in every column, over every row. */
  const replaceAll = async (find: string, to: string, o: FindOptions): Promise<number> => {
    const toast = useStore.getState().toast;
    if (!find) return 0;
    if (!canEdit) { toast(locked ? 'This sheet is protected.' : NOT_EDITABLE(big.fileName), 'error'); return 0; }
    if (o.regex) { try { new RegExp(find); } catch (e) { toast(`That pattern doesn't work: ${(e as Error).message}`, 'error'); return 0; } }
    const cols = multi && rect ? big.columns.slice(rect.c1, Math.min(rect.c2, big.columns.length - 1) + 1) : big.columns;
    const ui = useUi.getState();
    ui.setLoading({ title: `Replacing "${find}"`, done: 0.3, stage: `${big.rows.toLocaleString()} rows` });
    let n = 0;
    try {
      for (const c of cols) {
        const step = { op: 'replace' as const, col: c.name, type: c.type, find, to, matchCase: !!o.matchCase, whole: !!o.whole, regex: !!o.regex };
        const k = await countOf(step);
        if (k && (await changeBig(table.id, step, `Replace in ${c.name}`))) n += k;
      }
    } catch (e) { toast(`That couldn't be replaced: ${(e as Error).message}`, 'error'); }
    finally { ui.setLoading(null); }
    toast(n ? `Replaced in ${n.toLocaleString()} cell${n === 1 ? '' : 's'}.` : `Couldn't find "${find}".`, n ? 'success' : 'info');
    return n;
  };
  /** Remove duplicates: rows repeating an earlier row in the key columns go, over every row. */
  const removeDuplicates = async (keyCols: number[]) => {
    const toast = useStore.getState().toast;
    if (!canEdit) { toast(locked ? 'This sheet is protected.' : NOT_EDITABLE(big.fileName), 'error'); return; }
    const keys = colsOf(keyCols).map(j => big.columns[j].name);
    if (!keys.length) return;
    const n = await countOf({ op: 'dedupe', count: 0, keys });
    if (!n) { toast('No duplicates found.', 'info'); return; }
    if (await changeBig(table.id, { op: 'dedupe', count: n, keys }, 'Remove duplicates')) toast(`Removed ${n.toLocaleString()} duplicate row${n === 1 ? '' : 's'}.`, 'success');
  };
  /** Text to columns: each part of a column's text in a new column beside the others, for every row. */
  const textToColumns = async (col: number, delim: string) => {
    const toast = useStore.getState().toast;
    const j = col - table.c1;
    const c = big.columns[j];
    if (!c || !delim) return;
    if (!canEdit) { toast(locked ? 'This sheet is protected.' : NOT_EDITABLE(big.fileName), 'error'); return; }
    const { queryFrame } = await import('../../io/duck');
    const s = `CAST(${qid(c.name)} AS VARCHAR)`, d = "'" + delim.replace(/'/g, "''") + "'";
    const parts = Math.min(20, Number((await queryFrame(`SELECT max(len(string_split(${s}, ${d}))) FROM ${qid(big.view)}`)).rows[0]?.[0] ?? 0));
    if (parts < 2) { toast(`No value in ${c.name} has "${delim}" in it.`, 'info'); return; }
    // a part that is a number in every row becomes a number column
    const part = (i: number) => `NULLIF(trim(split_part(${s}, ${d}, ${i})), '')`;
    const nums = (await queryFrame(`SELECT ${Array.from({ length: parts }, (_, i) => `bool_and(${part(i + 1)} IS NULL OR TRY_CAST(${part(i + 1)} AS DOUBLE) IS NOT NULL)`).join(', ')} FROM ${qid(big.view)}`)).rows[0] ?? [];
    const ui = useUi.getState();
    ui.setLoading({ title: `Splitting ${c.name}`, done: 0.3, stage: `${parts} columns` });
    try {
      for (let i = 1; i <= parts; i++) {
        const name = freeName(useStore.getState().wb.tables.find(x => x.id === table.id)!, `${c.name} ${i}`);
        if (!(await changeBig(table.id, { op: 'addColumn', name, type: nums[i - 1] ? 'DOUBLE' : 'VARCHAR', split: { col: c.name, delim, part: i } }, `Split ${c.name}`))) break;
      }
      toast(`Split ${c.name} into ${parts} columns at the end of the table.`, 'success');
    } finally { ui.setLoading(null); }
  };
  const deleteCols = async (cols: number[]) => {
    const js = colsOf(cols);
    if (!js.length || !canEdit) return;
    if (js.length === 1) { await dropColumn(js[0]); return; }
    if (js.length >= big.columns.length) { useStore.getState().toast('A table keeps at least one column.', 'error'); return; }
    if (!(await askConfirm(`Delete ${js.length} columns?`, 'You can undo this with Ctrl+Z.'))) return;
    const names = js.map(j => big.columns[j].name);
    for (const n of names) { forget(n); if (!(await changeBig(table.id, { op: 'dropColumn', name: n }, `Delete column ${n}`))) break; }
  };
  const copyOut = async (cut: boolean) => {
    const tsv = await blockTsv();
    if (tsv === null) return;
    rememberCopied(tsv);
    try { await navigator.clipboard.writeText(tsv); } catch { useStore.getState().toast('Press Ctrl+C to copy here.', 'info'); return; }
    useStore.getState().toast(rowSel ? 'Copied the rows.' : multi ? 'Copied the cells.' : 'Copied.', 'success');
    if (cut) void clearBlock();
  };
  const pasteIn = async (text?: string) => {
    let t = text;
    if (t === undefined) { try { t = await navigator.clipboard.readText(); } catch { useStore.getState().toast('Press Ctrl+V to paste here.', 'info'); return; } }
    if (t) await pasteText(t);
  };
  const typeIn = (text: string) => {
    const e = editingRef.current;
    if (e) { const t = e.text.slice(0, e.caret) + text + e.text.slice(e.caret); setEditing({ ...e, text: t, caret: e.caret + text.length }); caretTo.current = e.caret + text.length; requestAnimationFrame(() => editBox.current?.focus()); return; }
    if (sel) startEdit(sel.pos, sel.col, text, false);
  };
  const toggleFilter = () => {
    if (filterOn || where.length || filter) { setFilterOn(false); setWhere([]); setFilter(undefined); setFilterAt(null); return; }
    setFilterOn(true);
    useStore.getState().toast('Use the filter button on a heading to pick values or a condition.', 'info');
  };
  /** Go to the cells the store has selected (Go To, the Name Box, a match found elsewhere). */
  const reveal = () => {
    const st = useStore.getState();
    if (st.activeSheetId !== table.sheetId) return;
    const cur = st.selections[table.sheetId];
    if (!cur) return;
    const r1 = Math.min(cur.anchor.r, cur.focus.r), r2 = Math.max(cur.anchor.r, cur.focus.r);
    const c1 = Math.min(cur.anchor.c, cur.focus.c), c2 = Math.max(cur.anchor.c, cur.focus.c);
    const colOf = (c: number) => Math.max(0, Math.min(nCols - 1, c - table.c1));
    const posOf = (r: number) => Math.max(0, Math.min(Math.max(0, span - 1), r - firstRow));
    pushed.current = JSON.stringify({ anchor: cur.anchor, focus: cur.focus });
    if (r2 - r1 > 1000 && r1 < firstRow + 1) { selectColumns(colOf(c1), Math.max(colOf(c1), colOf(c2))); box.current?.focus(); return; }
    if (c1 <= table.c1 && c2 >= Math.max(table.c1 + big.columns.length - 1, (sheetOf?.colCount ?? 1) - 1) && r2 >= r1 && (r2 - r1 < 1_000_000)) {
      setSel({ pos: posOf(r1), col: sel?.col ?? 0 }); setCorner(null); setRowSel({ a: posOf(r1), b: posOf(r2) }); scrollTo(posOf(r1)); box.current?.focus(); return;
    }
    const at = { pos: posOf(cur.anchor.r), col: colOf(cur.anchor.c) }, to = { pos: posOf(cur.focus.r), col: colOf(cur.focus.c) };
    setRowSel(null);
    setSel(at);
    setCorner(at.pos === to.pos && at.col === to.col ? null : to);
    scrollTo(at.pos, at.col);
    box.current?.focus();
  };
  // ── rows: heights, hiding and fitting, kept on the sheet under the row each record is shown on ──
  const rowsOfSel = (): [number, number] | null => (rowSel ? [Math.min(rowSel.a, rowSel.b), Math.max(rowSel.a, rowSel.b)] : rect ? [rect.r1, Math.min(rect.r2, span - 1)] : null);
  /** Fit rows (the sheet's row numbers; the field names are one) to their tallest cell. */
  const autoFitRows = async (sheetRows: number[]) => {
    const wanted = [...new Set(sheetRows)].filter(r => r >= table.headerRow).sort((a, b) => a - b);
    if (!wanted.length) return;
    const recs = wanted.filter(r => r > table.headerRow).map(r => r - firstRow).filter(p => p < total);
    if (recs.length && recs[recs.length - 1] - recs[0] >= 5000) { useStore.getState().toast('AutoFit up to 5,000 rows at a time.', 'info'); return; }
    let data: Raw[][] = [];
    const lo = recs[0] ?? 0;
    if (recs.length) data = (await rowsIn(lo, recs[recs.length - 1])).rows;
    const sh = useStore.getState().wb.sheets.find(x => x.id === table.sheetId);
    if (!sh) return;
    const value = (r: number, c: number): Raw => {
      const j = c - table.c1;
      if (j < 0 || j >= big.columns.length) return null;
      if (r === table.headerRow) return big.columns[j].name;
      return data[r - firstRow - lo]?.[j] ?? null;
    };
    const h = fitRowHeights(sh, wanted, value as never, { rows: Number.MAX_SAFE_INTEGER, cols: table.c1 + big.columns.length });
    useStore.getState().updateSheet(table.sheetId, x => withRowHeights(x, h), wanted.length > 1 ? 'AutoFit rows' : 'AutoFit row');
  };
  const commitHeight = (pos: number, hUnzoomed: number) => {
    const sp = rowSel ? rowsOfSel() : null;
    let rows: number[];
    if (pos === -1) rows = [table.headerRow];
    else if (sp && pos >= sp[0] && pos <= sp[1]) rows = Array.from({ length: Math.min(sp[1] - sp[0] + 1, MAX_ROWS_PER_STEP) }, (_, i) => firstRow + sp[0] + i);
    else rows = [firstRow + pos];
    useStore.getState().setRowHeight(table.sheetId, rows, hUnzoomed);
  };
  /** Drag the bottom edge of a row number to resize the row (every selected row, when it is one of them). */
  const startRowResize = (e: React.MouseEvent, pos: number) => {
    e.preventDefault(); e.stopPropagation();
    const y0 = e.clientY, h0 = pos === -1 ? HEAD_ROW : layout.size(pos);
    let h = h0;
    const move = (ev: MouseEvent) => { h = Math.max(8, Math.round(h0 + ev.clientY - y0)); setDragRow({ pos, h }); };
    const up = () => {
      window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up);
      setDragRow(null);
      if (h !== h0) commitHeight(pos, Math.round(h / zoom));
    };
    window.addEventListener('pointermove', move); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', up);
  };
  const fitRowAt = (pos: number) => {
    const sp = rowSel ? rowsOfSel() : null;
    const recs = sp && pos >= sp[0] && pos <= sp[1] ? Array.from({ length: Math.min(sp[1] - sp[0] + 1, 5000) }, (_, i) => sp[0] + i) : [pos];
    void autoFitRows(pos === -1 ? [table.headerRow] : recs.map(p => firstRow + p));
  };
  /** Ctrl+9 hides the selected rows; Ctrl+Shift+9 shows the ones in and next to the selection. */
  const hideSelectedRows = (hide: boolean) => {
    const sp = rowsOfSel();
    if (!sp) return;
    const lo = hide ? sp[0] : Math.max(0, sp[0] - 1), hi = hide ? sp[1] : Math.min(span - 1, sp[1] + 1);
    useStore.getState().hideRows(Array.from({ length: Math.min(hi - lo + 1, MAX_ROWS_PER_STEP) }, (_, i) => firstRow + lo + i), hide);
  };

  // ── notes, comments, links, the list arrow and error checks on the cells ──
  const [card, setCard] = useState<{ pos: number; col: number; pinned: boolean; compose?: boolean; at: { left: number; top: number } } | null>(null);
  const hoverTimer = useRef(0);
  const [dvMenu, setDvMenu] = useState<{ pos: number; col: number; rect: { left: number; right: number; top: number; bottom: number } } | null>(null);
  const [issueMenu, setIssueMenu] = useState<{ x: number; y: number; pos: number; col: number } | null>(null);
  const [activeRect, setActiveRect] = useState<{ left: number; top: number; right: number; bottom: number } | null>(null);
  useLayoutEffect(() => {
    const el = box.current?.querySelector<HTMLElement>('[data-active="1"]');
    const r = el?.getBoundingClientRect();
    const next = r && r.width > 0 ? { left: r.left, top: r.top, right: r.right, bottom: r.bottom } : null;
    setActiveRect(cur => (cur && next && cur.left === next.left && cur.top === next.top && cur.right === next.right && cur.bottom === next.bottom ? cur : !cur && !next ? cur : next));
  });
  const keyOf = (pos: number, col: number) => cellKey(firstRow + pos, table.c1 + col);
  const openCardAt = (pos: number, col: number, pinned: boolean, compose?: boolean) => {
    const el = box.current?.querySelector<HTMLElement>(`[data-pos="${pos}"] [data-col="${col}"]`) ?? box.current?.querySelector<HTMLElement>('[data-active="1"]');
    const r = el?.getBoundingClientRect() ?? box.current?.getBoundingClientRect();
    if (!r) return;
    setCard({ pos, col, pinned, compose, at: { left: r.right + 6, top: r.top } });
  };
  const openList = () => {
    if (!sel || !sheetOf || sel.col >= big.columns.length || sel.pos >= total) return;
    const dv = validationAt(sheetOf, firstRow + sel.pos, table.c1 + sel.col);
    if (!dv || dv.rule.kind !== 'list' || !activeRect) return;
    setDvMenu({ pos: sel.pos, col: sel.col, rect: activeRect });
  };
  const activeDv = sel && sheetOf && sel.col < big.columns.length && sel.pos < total && !multi && !editing ? validationAt(sheetOf, firstRow + sel.pos, table.c1 + sel.col) : undefined;
  /** A number written as text sits in a text column: error checking flags it, as on a sheet. */
  const hasIssue = (pos: number, col: number, v: Raw) =>
    errorChecking && typeof v === 'string' && col < big.columns.length && textNumber(v) !== null && !sheetOf?.ignoredErrors?.[keyOf(pos, col)];
  const issueItems = (pos: number, col: number): MenuItem[] => {
    const c = big.columns[col];
    return [
      { header: 'Number stored as text' },
      { label: `Convert ${c.name} to numbers`, disabled: !canEdit, onClick: () => void transformBig(table.id, c.name, 'toNumber') },
      { label: 'Ignore error', onClick: () => useStore.getState().updateSheet(table.sheetId, x => ({ ...x, ignoredErrors: { ...(x.ignoredErrors ?? {}), [keyOf(pos, col)]: true } }), 'Ignore error') },
      { divider: true },
      { label: 'Turn off background error checking', onClick: () => useUi.getState().setErrorChecking(false) },
    ];
  };

  // ── checkboxes: a TRUE/FALSE column shown as boxes ──
  const isBox = (pos: number, col: number) => col < big.columns.length && typeKind(big.columns[col].type) === 'bool' && !!styleAt(pos, col)?.cb;
  const insertCheckboxes = async () => {
    const st = useStore.getState();
    if (!rect) { st.toast('Select a TRUE/FALSE column first.', 'info'); return; }
    if (!canEdit) { st.toast(locked ? 'This sheet is protected.' : NOT_EDITABLE(big.fileName), 'error'); return; }
    const done: number[] = [];
    const skipped: string[] = [];
    for (let j = rect.c1; j <= rect.c2; j++) {
      if (j >= big.columns.length) {
        // an empty column beside the data becomes a new TRUE/FALSE column, every row FALSE
        const t = useStore.getState().wb.tables.find(x => x.id === table.id)!;
        const name = freeName(t, 'Done');
        if (!(await changeBig(table.id, { op: 'addColumn', name, type: 'BOOLEAN' }, `Add column ${name}`))) return;
        if (!(await changeBig(table.id, { op: 'fillColumn', col: name, type: 'BOOLEAN', value: false }, `Fill ${name}`))) return;
        done.push(useStore.getState().wb.tables.find(x => x.id === table.id)!.big!.columns.length - 1);
      } else if (typeKind(big.columns[j].type) === 'bool') done.push(j);
      else skipped.push(big.columns[j].name);
    }
    if (done.length) st.styleRange(table.sheetId, { r1: 0, r2: 1_048_575, c1: table.c1 + Math.min(...done), c2: table.c1 + Math.max(...done) }, { cb: true });
    if (skipped.length) st.toast(`${skipped.join(', ')} ${skipped.length === 1 ? 'holds' : 'hold'} numbers, dates or text, and a column keeps one kind of value. Checkboxes need a TRUE/FALSE column: add a formula column such as =[Units]>0, or select an empty column beside the data.`, 'info');
    else if (done.length) st.toast('The column shows checkboxes: click one, or press Space, to tick it.', 'success');
  };
  /** Space or a click: the selected checkboxes are ticked, or all unticked when every one is ticked. */
  const toggleBoxes = (at?: { pos: number; col: number }): boolean => {
    if (!canEdit) return false;
    const base = at ?? sel;
    if (!base || base.pos >= total || !isBox(base.pos, base.col)) return false;
    const block = at ? { r1: at.pos, r2: at.pos, c1: at.col, c2: at.col } : rect;
    if (!block) return false;
    void (async () => {
      const r2 = Math.min(block.r2, total - 1), c2 = Math.min(block.c2, big.columns.length - 1);
      if (tooMany(r2 - block.r1 + 1)) return;
      const { rows: all } = await rowsIn(block.r1, r2);
      let any = false, every = true;
      for (let k = 0; k < all.length; k++) for (let j = block.c1; j <= c2; j++) if (isBox(block.r1 + k, j)) { any = true; if (all[k][j] !== true) every = false; }
      if (!any) return;
      await changeBlock(block.r1, r2, block.c1, c2, every ? 'Untick' : 'Tick', (k, j) => (isBox(block.r1 + k, j) ? !every : undefined));
    })();
    return true;
  };
  /** Delete on checkboxes: ticked ones are unticked; with none ticked the boxes themselves go. */
  const deleteBoxes = (): boolean => {
    if (!rect || !canEdit || !isBox(rect.r1, rect.c1)) return false;
    const block = rect;
    void (async () => {
      const r2 = Math.min(block.r2, total - 1), c2 = Math.min(block.c2, big.columns.length - 1);
      if (tooMany(r2 - block.r1 + 1)) return;
      const { rows: all } = await rowsIn(block.r1, r2);
      let ticked = false;
      for (let k = 0; k < all.length && !ticked; k++) for (let j = block.c1; j <= c2; j++) if (isBox(block.r1 + k, j) && all[k][j] === true) { ticked = true; break; }
      if (ticked) await changeBlock(block.r1, r2, block.c1, c2, 'Untick', (k, j) => (isBox(block.r1 + k, j) ? false : undefined));
      else useStore.getState().styleRange(table.sheetId, { r1: 0, r2: 1_048_575, c1: table.c1 + block.c1, c2: table.c1 + c2 }, { cb: undefined });
    })();
    return true;
  };

  // ── the format painter, filter by value, and Paste Special ──
  const applyPainter = () => {
    const p = useUi.getState().formatPainter;
    if (!p || !rect) return;
    const st = useStore.getState();
    const c1 = table.c1 + rect.c1, c2 = table.c1 + Math.min(rect.c2, nCols - 1);
    const whole = wholeCols || rect.r2 - rect.r1 > 5000;
    const range = whole ? { r1: 0, r2: 1_048_575, c1, c2 } : { r1: firstRow + rect.r1, r2: firstRow + rect.r2, c1, c2 };
    st.updateSheet(table.sheetId, x => setStyles(x, range, () => (Object.keys(p).length ? { ...p } : undefined)), 'Paste formatting');
    useUi.getState().setFormatPainter(null);
  };
  const filterByValue = () => {
    if (!sel || sel.col >= big.columns.length || sel.pos >= total) return;
    const c = big.columns[sel.col];
    setFilter({ col: c.name, type: c.type, value: rowAt(sel.pos)?.r?.[sel.col] ?? null });
    setSel(null); setCorner(null);
  };
  /** The formats, notes or widths of cells copied from a sheet, put on the cells at the selection. */
  const pasteLooks = (what: 'formats' | 'notes' | 'colWidths', clip: NonNullable<ReturnType<typeof useStore.getState>['clipboard']>) => {
    if (!rect) return;
    useStore.getState().commit(what === 'formats' ? 'Paste formatting' : what === 'notes' ? 'Paste notes' : 'Paste column widths', wb => ({
      ...wb,
      sheets: wb.sheets.map(sh => {
        if (sh.id !== table.sheetId) return sh;
        if (what === 'colWidths') { const cw = { ...sh.colWidths }; clip.colWidths.forEach((w, j) => { if (w !== undefined) cw[table.c1 + rect.c1 + j] = w; }); return { ...sh, colWidths: cw }; }
        const styles = { ...sh.styles }, notes = { ...(sh.notes ?? {}) };
        const rows = Math.min(clip.rows.length, MAX_ROWS_PER_STEP);
        for (let i = 0; i < rows; i++) for (let j = 0; j < (clip.rows[i]?.length ?? 0); j++) {
          const key = cellKey(firstRow + rect.r1 + i, table.c1 + rect.c1 + j);
          if (what === 'formats') { const stl = clip.styles[i]?.[j]; if (stl) styles[key] = stl; else delete styles[key]; }
          else { const n = clip.notes[i]?.[j]; if (n !== undefined) notes[key] = n; }
        }
        return { ...sh, styles, notes };
      }),
    }));
  };
  /** Paste Special on a big table: what to paste, an operation on the numbers already there, blanks, transpose. */
  const pasteSpecial = async (text: string, o: { what: string; op: string; skipBlanks: boolean; transpose: boolean }) => {
    const st = useStore.getState();
    const clip = st.clipboard;
    if (o.what === 'validation') { st.toast('Data validation is set on the sheet (Data > Data validation). It can\'t be pasted onto the rows of a big table.', 'info'); return; }
    if (o.what === 'formats' || o.what === 'notes' || o.what === 'colWidths') {
      if (!clip || !rect) { st.toast('Copy cells from a sheet first: their formats, notes and widths come with the copied cells.', 'info'); return; }
      pasteLooks(o.what, clip);
      return;
    }
    await pasteText(text, { op: o.op, skipBlanks: o.skipBlanks, transpose: o.transpose });
    // the copied cells' formats come along with an ordinary paste, as on a sheet
    if (o.what === 'all' && clip && !o.transpose && clip.styles.some(r => r.some(Boolean))) pasteLooks('formats', clip);
  };

  const live = useRef({ firstRow, total, c1: table.c1, cols: big.columns.length, open: openCardAt });
  live.current = { firstRow, total, c1: table.c1, cols: big.columns.length, open: openCardAt };
  const tools = useRef<BigBridge | null>(null);
  tools.current = {
    sheetId: table.sheetId,
    sort: keys => {
      const ks = keys.map(k => ({ col: big.columns[k.col - table.c1]?.name, desc: !k.asc })).filter((k): k is { col: string; desc: boolean } => !!k.col);
      setSorts(ks);
      if (ks.length) useStore.getState().toast(`Sorted ${total.toLocaleString()} rows by ${ks.map(k => k.col).join(', then ')}.`, 'success');
    },
    toggleFilter,
    insertRows: () => { if (canEdit) { void addRow(); useStore.getState().toast('New rows of a big table go at the end of the table (records have no place in between). Sort it to put them in order.', 'info'); } },
    deleteRows: () => { if (!canEdit) return; if (rowSel) void deleteRows(rowSel.a, rowSel.b); else if (rect && rect.r1 < total) void deleteRows(rect.r1, Math.min(rect.r2, total - 1)); },
    insertCols: () => { if (canEdit) { void addColumn('VARCHAR'); useStore.getState().toast('New columns of a big table go at the end of the table.', 'info'); } },
    deleteCols: cols => void deleteCols(cols),
    fill: dir => fillFrom(dir === 'down'),
    clear: () => { if (canEdit) void clearBlock(); },
    copy: copyOut,
    paste: pasteIn,
    openFind: rep => { setReplaceOpen(rep); requestAnimationFrame(() => { findBox.current?.focus(); findBox.current?.select(); }); },
    replace: replaceAll,
    removeDuplicates,
    textToColumns,
    autoSum: fn => void autoSum(fn),
    autoFit: cols => void fitCols(cols.map(c => c - table.c1)),
    type: typeIn,
    reveal,
    autoFitRows: rows => void autoFitRows(rows),
    pasteSpecial,
    insertCheckboxes: () => void insertCheckboxes(),
    toggleCheckboxes: () => toggleBoxes(),
    filterByValue,
    editActive: () => { if (sel) startEdit(sel.pos, sel.col, undefined, false); },
    setActiveText: async text => { if (sel) await applyText(sel.pos, sel.col, text); },
    applyPainter,
    goToSpecial: (k: GoToSpecialKind) => { void goToSpecial(k); },
    flashFill: () => { void flashFillBig(); },
    findAndGo: async (text: string): Promise<boolean> => {
      const q = text.trim();
      if (!q || !open) return false;
      const { queryFrame } = await import('../../io/duck');
      if (!(await readyBig(table))) return false;
      const qi = (s: string) => '"' + s.replace(/"/g, '""') + '"';
      const like = "'%" + q.replace(/'/g, "''").replace(/([%_\\])/g, '\\$1') + "%'";
      const conds = big.columns.map((c, idx) => `WHEN CAST(${qi(c.name)} AS VARCHAR) ILIKE ${like} ESCAPE '\\' THEN ${idx}`).join(' ');
      const orConds = big.columns.map(c => `CAST(${qi(c.name)} AS VARCHAR) ILIKE ${like} ESCAPE '\\'`).join(' OR ');
      try {
        const sql = `
          WITH matched AS (
            SELECT ROW_NUMBER() OVER () - 1 AS _pos, CASE ${conds} ELSE 0 END AS _col
            FROM ${qi(big.view)}
            WHERE (${orConds})
            LIMIT 1
          )
          SELECT _pos, _col FROM matched
        `;
        const f = await queryFrame(sql);
        if (f.rows.length > 0) {
          const p = Number(f.rows[0][0]);
          const c = Number(f.rows[0][1]);
          go(p, c);
          useStore.getState().toast(`Found "${q}" at row ${(p + 1).toLocaleString()}, column ${big.columns[c]?.name ?? colToLetters(table.c1 + c)}.`, 'success');
          return true;
        }
      } catch (e) {
        console.warn('findAndGo query error', e);
      }
      return false;
    },
  };
  useEffect(() => {
    const b: BigBridge = {
      sheetId: table.sheetId,
      sort: k => tools.current!.sort(k), toggleFilter: () => tools.current!.toggleFilter(),
      insertRows: () => tools.current!.insertRows(), deleteRows: () => tools.current!.deleteRows(),
      insertCols: () => tools.current!.insertCols(), deleteCols: c => tools.current!.deleteCols(c),
      fill: d => tools.current!.fill(d), clear: () => tools.current!.clear(),
      copy: c => tools.current!.copy(c), paste: t => tools.current!.paste(t),
      openFind: r => tools.current!.openFind(r), replace: (f, t, o) => tools.current!.replace(f, t, o),
      removeDuplicates: c => tools.current!.removeDuplicates(c), textToColumns: (c, d) => tools.current!.textToColumns(c, d),
      autoSum: f => tools.current!.autoSum(f), autoFit: c => tools.current!.autoFit(c), type: t => tools.current!.type(t), reveal: () => tools.current!.reveal(),
      autoFitRows: r => tools.current!.autoFitRows(r), pasteSpecial: (t, o) => tools.current!.pasteSpecial(t, o),
      insertCheckboxes: () => tools.current!.insertCheckboxes(), toggleCheckboxes: () => tools.current!.toggleCheckboxes(),
      filterByValue: () => tools.current!.filterByValue(), editActive: () => tools.current!.editActive(),
      setActiveText: t => tools.current!.setActiveText(t), applyPainter: () => tools.current!.applyPainter(),
      findAndGo: t => tools.current!.findAndGo!(t),
      goToSpecial: k => tools.current!.goToSpecial!(k), flashFill: () => tools.current!.flashFill!(),
    };
    if (!isActive) return;
    setBigBridge(b);
    const sum = (e: Event) => { if (useStore.getState().activeSheetId === table.sheetId) tools.current!.autoSum((e as CustomEvent<string | undefined>).detail); };
    const rev = () => tools.current!.reveal();
    const back = () => { if (useStore.getState().activeSheetId === table.sheetId) box.current?.focus(); };
    // a comment opened from the Comments list or the ribbon: the card shows beside its cell
    const comment = (e: Event) => {
      const d = (e as CustomEvent<{ r: number; c: number; compose?: boolean }>).detail;
      if (!d || useStore.getState().activeSheetId !== table.sheetId) return;
      const l = live.current;
      const pos = d.r - l.firstRow, col = d.c - l.c1;
      if (pos < 0 || pos >= l.total || col < 0 || col >= l.cols) return;
      requestAnimationFrame(() => live.current.open(pos, col, true, d.compose));
    };
    window.addEventListener('meebi:open-comment', comment);
    window.addEventListener('meebi:autosum', sum);
    window.addEventListener('meebi:reveal', rev);
    window.addEventListener('meebi:focus-grid', back);
    return () => { setBigBridge(null, b); window.removeEventListener('meebi:open-comment', comment); window.removeEventListener('meebi:autosum', sum); window.removeEventListener('meebi:reveal', rev); window.removeEventListener('meebi:focus-grid', back); };
  }, [table.sheetId, isActive]); // eslint-disable-line react-hooks/exhaustive-deps

  const cellDown = (e: React.MouseEvent, pos: number, col: number) => {
    if (e.button !== 0) return;
    if (editingRef.current && (pointSpan.current || canPoint(editingRef.current.text, editingRef.current.caret))) {
      e.preventDefault();
      const cur = editingRef.current;
      const ps = pointSpan.current && pointSpan.current.end === cur.caret ? pointSpan.current : null;
      const start = ps ? ps.start : cur.caret;
      const end = ps ? ps.end : cur.caret;
      const anchor = e.shiftKey && ps ? ps.anchor : { pos, col };
      const focus = { pos, col };
      const ref = rangeRefStr(anchor, focus);
      const nextText = cur.text.slice(0, start) + ref + cur.text.slice(end);
      const nextCaret = start + ref.length;
      setEditing({ ...cur, text: nextText, caret: nextCaret });
      caretTo.current = nextCaret;
      pointSpan.current = { start, end: nextCaret, anchor, focus };
      pointingDrag.current = true;
      requestAnimationFrame(() => editBox.current?.focus());
      return;
    }
    // Ctrl+click on a cell with a link opens it
    if ((e.ctrlKey || e.metaKey) && !editingRef.current) {
      const url = sheetOf?.links?.[keyOf(pos, col)];
      if (url) { e.preventDefault(); if (!openExternal(url)) useStore.getState().toast('That link was not opened: only web (http/https), email and phone links open from a sheet.', 'error'); return; }
    }
    if (editingRef.current) void commitEdit(0);
    setRowSel(null);
    if (useUi.getState().formatPainter) painterArmed.current = true;
    if (e.shiftKey && sel) { setCorner({ pos, col }); return; }
    setSel({ pos, col }); setCorner(null);
    dragging.current = true;
  };
  touchEnter.current = (pos: number, col: number) => cellEnter(pos, col);
  const cellEnter = (pos: number, col: number) => {
    if (filling.current) { setFillTo(t => (t?.pos === pos && t.col === col ? t : { pos, col })); return; }
    if (pointingDrag.current && pointSpan.current && editingRef.current) {
      const cur = editingRef.current;
      const ps = pointSpan.current;
      const anchor = ps.anchor;
      const focus = { pos, col };
      const ref = rangeRefStr(anchor, focus);
      const nextText = cur.text.slice(0, ps.start) + ref + cur.text.slice(ps.end);
      const nextCaret = ps.start + ref.length;
      setEditing({ ...cur, text: nextText, caret: nextCaret });
      caretTo.current = nextCaret;
      pointSpan.current = { start: ps.start, end: nextCaret, anchor, focus };
      return;
    }
    if (dragging.current && sel) setCorner(c => (c?.pos === pos && c.col === col ? c : { pos, col }));
  };

  const cellMenu = (ev: React.MouseEvent, pos: number, col: number, area: 'cell' | 'row' = 'cell') => {
    ev.preventDefault();
    const st = useStore.getState();
    const lastCol = Math.max(0, (sheetOf?.colCount ?? 26) - 1);
    const inRows = !!rowSel && pos >= Math.min(rowSel.a, rowSel.b) && pos <= Math.max(rowSel.a, rowSel.b);
    if (area === 'row') {
      if (!inRows) {
        setRowSel({ a: pos, b: pos }); setSel({ pos, col: sel?.col ?? 0 }); setCorner(null);
        st.select(table.sheetId, { r: firstRow + pos, c: 0 }, { r: firstRow + pos, c: lastCol });
      }
    } else {
      if (pos >= total || col >= big.columns.length) { setSel({ pos, col }); setCorner(null); setRowSel(null); return; }
      if (!inRows && !inRect(pos, col)) {
        setSel({ pos, col }); setCorner(null); setRowSel(null);
        st.select(table.sheetId, { r: firstRow + pos, c: table.c1 + col }, { r: firstRow + pos, c: table.c1 + col });
      }
    }
    const v = rowAt(pos)?.r?.[col] ?? null;
    const c = big.columns[Math.min(col, big.columns.length - 1)];
    const rowA = rowSel ? Math.min(rowSel.a, rowSel.b) : pos;
    const rowB = rowSel ? Math.max(rowSel.a, rowSel.b) : pos;
    const nR = rowB - rowA + 1;
    const first = area === 'cell' ? [
      { label: 'Edit cell', icon: <Pencil className="h-4 w-4" />, shortcut: 'F2', disabled: !canEdit || inRows, onClick: () => startEdit(pos, col) },
      { label: `Show only ${c.name} = ${v === null ? '(empty)' : show(v, col, pos).slice(0, 30)}`, icon: <Filter className="h-4 w-4" />, onClick: filterByValue },
      { label: `Delete every row where ${c.name} = ${v === null ? '(empty)' : show(v, col, pos).slice(0, 24)}`, icon: <Trash2 className="h-4 w-4" />, danger: true, disabled: !canEdit, onClick: () => void deleteWhere(col, v) },
      { divider: true } as MenuItem,
    ] : area === 'row' ? [
      { header: nR > 1 ? `Rows ${sheetRow(rowA)} to ${sheetRow(rowB)}` : `Row line ${sheetRow(pos)}` },
      { label: `Delete row line${nR > 1 ? 's' : ''}`, icon: <Trash2 className="h-4 w-4" />, danger: true, disabled: !canEdit, onClick: () => void deleteRows(rowA, rowB) },
      { label: 'Insert row line above', icon: <Plus className="h-4 w-4" />, disabled: !canEdit, onClick: () => void addRow() },
      { divider: true } as MenuItem,
    ] : [];
    const baseItems = gridMenuItems(area, compose => openCardAt(pos, Math.min(col, big.columns.length - 1), true, compose), { filterByValue });
    const filteredItems = area === 'row' ? baseItems.filter(it => !('label' in it && typeof it.label === 'string' && it.label.startsWith('Delete row'))) : baseItems;
    setMenu({ x: ev.clientX, y: ev.clientY, items: [...first, ...filteredItems] });
  };
  const headMenu = (ev: React.MouseEvent, col: number) => {
    ev.preventDefault();
    ev.stopPropagation();
    const c = big.columns[col];
    if (!(wholeCols && rect && col >= rect.c1 && col <= rect.c2)) {
      selectColumns(col, col);
      useStore.getState().select(table.sheetId, { r: 0, c: table.c1 + col }, { r: 1_048_575, c: table.c1 + col });
    }
    setMenu({ x: ev.clientX, y: ev.clientY, items: [
      { header: c.name },
      { label: 'Sort smallest to largest', icon: <ArrowUpAZ className="h-4 w-4" />, checked: sort?.col === c.name && !sort.desc, onClick: () => setSort({ col: c.name, desc: false }) },
      { label: 'Sort largest to smallest', icon: <ArrowDownAZ className="h-4 w-4" />, checked: sort?.col === c.name && sort.desc, onClick: () => setSort({ col: c.name, desc: true }) },
      ...(sort ? [{ label: 'Original order', onClick: () => setSort(undefined) }] : []),
      ...(filter ? [{ label: `Show all rows (clear the ${filter.col} filter)`, icon: <FilterX className="h-4 w-4" />, onClick: () => setFilter(undefined) }] : []),
      { label: 'Filter…', icon: <Filter className="h-4 w-4" />, shortcut: 'Ctrl+Shift+L', onClick: () => { setFilterOn(true); setFilterAt({ col, x: ev.clientX, y: ev.clientY }); } },
      ...(crit(c.name).length ? [{ label: `Clear the filter on ${c.name}`, icon: <FilterX className="h-4 w-4" />, onClick: () => setWhere(w => w.filter(k => k.col !== c.name)) }] : []),
      { label: 'Hide column', onClick: () => useStore.getState().hideCols([table.c1 + col], true) },
      ...(big.columns.some((_, k) => hiddenCol(k)) ? [{ label: 'Unhide all columns', onClick: () => useStore.getState().hideCols(big.columns.map((_, k) => table.c1 + k), false) }] : []),
      { divider: true },
      { label: 'Rename column…', icon: <Pencil className="h-4 w-4" />, disabled: !canEdit, onClick: () => void renameColumn(col) },
      { label: 'Add a text column…', icon: <Plus className="h-4 w-4" />, disabled: !canEdit, onClick: () => void addColumn('VARCHAR') },
      { label: 'Add a number column…', icon: <Plus className="h-4 w-4" />, disabled: !canEdit, onClick: () => void addColumn('DOUBLE') },
      { label: 'Add a date column…', icon: <Plus className="h-4 w-4" />, disabled: !canEdit, onClick: () => void addColumn('DATE') },
      { label: 'Add a formula column…', icon: <Sigma className="h-4 w-4" />, disabled: !canEdit, onClick: () => void addFormulaColumn() },
      { label: 'Delete column', icon: <Trash2 className="h-4 w-4" />, danger: true, disabled: !canEdit || big.columns.length < 2, onClick: () => void dropColumn(col) },
      { divider: true },
      ...gridMenuItems('col', undefined, { filterByValue }).filter(i => 'label' in i && /^(Cut|Copy|Paste|Freeze|Column width|Unhide)/.test(i.label)),
    ] });
  };
  // a heading click selects the column (Shift or a drag: several), as on a sheet; while typing a formula it puts the column in
  const headDown = (e: React.MouseEvent, col: number) => {
    if (e.button !== 0) return;
    if (editingRef.current && (pointSpan.current || canPoint(editingRef.current.text, editingRef.current.caret))) { e.preventDefault(); insertRef(`${table.name}[${colRef(col)}]`); return; }
    if (editingRef.current) void commitEdit(0);
    if (e.shiftKey && rect) selectColumns(Math.min(rect.c1, col), Math.max(rect.c2, col));
    else selectColumns(col, col);
    dragging.current = true;
    if (useUi.getState().formatPainter) painterArmed.current = true;
    box.current?.focus();
  };
  const headEnter = (col: number) => { if (dragging.current && sel && corner && sel.pos === 0 && corner.pos === total - 1) setCorner({ pos: total - 1, col }); };
  const rowHeadClick = (ev: React.MouseEvent, pos: number) => {
    setEditing(null);
    setCorner(null);
    if (ev.shiftKey && (rowSel || sel)) setRowSel({ a: rowSel?.a ?? sel!.pos, b: pos });
    else setRowSel({ a: pos, b: pos });
    setSel({ pos, col: sel?.col ?? 0 });
    box.current?.focus();
  };
  const download = async () => {
    const ui = useUi.getState();
    ui.setLoading({ title: `Writing ${table.name}.csv`, done: 0.3, stage: `${total.toLocaleString()} rows` });
    try {
      const bytes = await bigCsv(table, shown);
      downloadBlob(new Blob([bytes as BlobPart], { type: 'text/csv' }), `${table.name}${filter ? ` (${filter.col} ${String(filter.value ?? 'empty')})` : ''}.csv`);
    } catch (e) { useStore.getState().toast(`The CSV couldn't be written: ${(e as Error).message}`, 'error'); }
    finally { ui.setLoading(null); }
  };
  /** Frozen columns stay at the left while the others scroll under them. */
  const stick = (j: number, head = false): React.CSSProperties => (j < frozen ? { position: 'sticky', left: numW + widths.slice(0, j).reduce((a, b) => a + b, 0), zIndex: head ? 12 : 1, background: head ? '#f1f5f9' : '#fff' } : {});
  const sortAt = (name: string) => sorts.findIndex(k => k.col === name);
  const crit = (name: string) => where.filter(k => k.col === name);
  const inRowSel = (pos: number) => !!rowSel && pos >= Math.min(rowSel.a, rowSel.b) && pos <= Math.max(rowSel.a, rowSel.b);
  const edits = big.edits?.length ?? 0;

  const contentW = numW + widths.slice(0, nCols).reduce((a, b) => a + b, 0);
  // the outline of grouped rows is worked out once, not for every row drawn
  const outRows = useMemo<OutlineGroup[]>(() => (sheetOf?.rowLevels ? outlineGroups(sheetOf, 'rows') : []), [sheetOf?.rowLevels, sheetOf?.hiddenRows]); // eslint-disable-line react-hooks/exhaustive-deps
  const rowMark = (sr: number) => {
    const lv = sheetOf?.rowLevels?.[sr];
    const g = outRows.length ? outRows.filter(x => x.end === sr - 1).pop() : undefined;
    if (!lv && !g) return null;
    return (
      <>
        {lv ? <span className="absolute left-[5px] top-0 h-full w-px bg-slate-500" /> : null}
        {g && (
          <button type="button" data-noselect title={g.collapsed ? 'Show detail' : 'Hide detail'} onMouseDown={e => { e.stopPropagation(); e.preventDefault(); toggleGroup('rows', g); }}
            className="absolute left-[1px] top-1/2 z-20 flex h-[11px] w-[11px] -translate-y-1/2 items-center justify-center border border-slate-500 bg-white text-[10px] leading-none text-slate-700 hover:bg-blue-50">{g.collapsed ? '+' : '-'}</button>
        )}
      </>
    );
  };
  const hoverCell = (e: React.MouseEvent, pos: number, col: number, has: boolean) => {
    cellEnter(pos, col);
    if (dragging.current || e.buttons || card?.pinned) return;
    clearTimeout(hoverTimer.current);
    if (has) {
      const el = e.currentTarget as HTMLElement;
      hoverTimer.current = window.setTimeout(() => { const r = el.getBoundingClientRect(); setCard({ pos, col, pinned: false, at: { left: r.right + 6, top: r.top } }); }, 250);
    } else if (card) hoverTimer.current = window.setTimeout(() => setCard(null), 300);
  };
  const theEngine = useStore.getState().engine;
  const renderRow = (i: number, r: Raw[] | null) => {
    const h = layout.size(i);
    const sr = firstRow + i;
    return (
      <div key={i} data-pos={i} data-row={sr + 1} className={cx('flex border-b border-slate-100 text-xs', inRowSel(i) && 'bg-blue-50')} style={{ height: h, ...zs, ...(noGrid ? { borderColor: 'transparent' } : {}) }}>
        <div onMouseDown={e => { if (e.button === 0) { rowHeadClick(e, i); rowDrag.current = true; } }} onMouseEnter={() => { if (rowDrag.current) setRowSel(rs => (rs ? { ...rs, b: i } : rs)); }} onContextMenu={e => cellMenu(e, i, sel?.col ?? 0, 'row')}
          className={cx('sticky left-0 z-[2] shrink-0 cursor-pointer border-r border-slate-200 pr-2 text-right tabular-nums hover:bg-slate-200', inRowSel(i) || sel?.pos === i ? 'bg-blue-100 text-blue-800' : 'bg-slate-50 text-slate-400')} style={{ width: numW, lineHeight: `${Math.min(h, ROW_H)}px`, ...(zoom === 1 ? {} : { fontSize: zs.fontSize }) }}>
          {sheetRow(i).toLocaleString()}
          {rowMark(sr)}
          <span role="separator" aria-label={`Resize row ${sheetRow(i)}`} title="Drag to resize, double-click to fit the tallest cell" data-resize-row={i} onMouseDown={e => startRowResize(e, i)} onPointerDown={e => { if (e.pointerType !== 'mouse') startRowResize(e, i); }} onClick={e => e.stopPropagation()} onDoubleClick={e => { e.stopPropagation(); fitRowAt(i); }}
            className="absolute -bottom-[3px] left-0 z-10 h-[6px] w-full cursor-row-resize hover:bg-blue-400/60" />
        </div>
        {widths.slice(0, nCols).map((_, c) => cellAt(i, c, r, h))}
      </div>
    );
  };
  /** The cell's editor. While its row is scrolled out of view (pointing at a range far above), it floats at the foot of the grid so typing goes on. */
  // a range pointed at in a formula shows only while that formula is being typed
  if (!editing && pointSpan.current) pointSpan.current = null;
  const floatEdit = !!editing && !rowList.includes(editing.pos) && !frozenList.includes(editing.pos);
  // the editor moves between its cell and the floating box as its row scrolls: keep typing in it
  useLayoutEffect(() => {
    const cur = editingRef.current, el = editBox.current;
    if (!cur || !el || document.activeElement === el) return;
    el.focus();
    el.setSelectionRange(cur.caret, cur.caret);
  }, [floatEdit]); // eslint-disable-line react-hooks/exhaustive-deps
  const editorCell = (i: number, c: number, h: number, floating: boolean): React.ReactNode => {
    if (!editing) return null;
    return (
        <div key={c} className="relative shrink-0" style={{ width: floating ? Math.max(widths[c] ?? 0, 360) : widths[c], height: h }}>
          <input ref={editBox} value={editing.text} aria-label={`Edit ${big.columns[c]?.name ?? 'a new column'}`} autoComplete="off" spellCheck={false}
            onChange={e => { if (!editingRef.current) return; pointSpan.current = null; setEditing({ ...editingRef.current, text: e.target.value, caret: e.target.selectionStart ?? e.target.value.length }); setAcIdx(0); setAcOff(false); }}
            onSelect={e => { const cur = editingRef.current, k = e.currentTarget.selectionStart ?? 0; if (cur && k !== cur.caret) setEditing({ ...cur, caret: k }); }}
            onKeyUp={e => { const cur = editingRef.current, k = e.currentTarget.selectionStart ?? 0; if (cur && k !== cur.caret) setEditing({ ...cur, caret: k }); }}
            onClick={e => { const cur = editingRef.current, k = e.currentTarget.selectionStart ?? 0; if (cur && k !== cur.caret) setEditing({ ...cur, caret: k }); }}
            onBlur={e => { if (!e.currentTarget.isConnected) return; void commitEdit(0); }}
            onKeyDown={e => {
              if (showAc) {
                if (e.key === 'ArrowDown') { e.preventDefault(); setAcIdx(k => (k + 1) % ac.items.length); return; }
                if (e.key === 'ArrowUp') { e.preventDefault(); setAcIdx(k => (k - 1 + ac.items.length) % ac.items.length); return; }
                if (e.key === 'Tab' || (e.key === 'Enter' && !e.altKey)) { e.preventDefault(); accept(ac.items[Math.min(acIdx, ac.items.length - 1)]); return; }
                if (e.key === 'Escape') { e.preventDefault(); setAcOff(true); return; }
              }
              const cur = editingRef.current ?? editing;
              const ctl = e.ctrlKey || e.metaKey;
              // F4: toggle absolute references ($G$5000001 -> G$5000001 -> $G5000001 -> G5000001)
              if (e.key === 'F4') {
                e.preventDefault();
                const at = editBox.current?.selectionStart ?? cur.caret;
                const r = toggleAbsolute(cur.text, at);
                if (r) {
                  setEditing({ ...cur, text: r.text, caret: r.caret });
                  caretTo.current = r.caret;
                  if (pointSpan.current) {
                    const diff = r.text.length - cur.text.length;
                    pointSpan.current = { ...pointSpan.current, end: pointSpan.current.end + diff };
                  }
                }
                return;
              }
              // Ctrl+Enter puts what was typed into every selected cell
              if (e.key === 'Enter' && ctl && multi) {
                e.preventDefault();
                const t = editing.text;
                editingRef.current = null;
                setEditing(null);
                pointSpan.current = null;
                box.current?.focus();
                void fillBlock(t);
                return;
              }
              if (e.key === 'Enter') {
                e.preventDefault();
                pointSpan.current = null;
                void commitEdit(e.shiftKey ? -1 : 1);
                return;
              }
              if (ctl && e.shiftKey && e.key.toLowerCase() === 'a') {
                // fill in the function's argument names, as Excel does
                e.preventDefault();
                const el = e.currentTarget, at = el.selectionStart ?? cur.text.length, add = argNamesAt(cur.text, at);
                if (add) {
                  const text = cur.text.slice(0, at) + add + cur.text.slice(el.selectionEnd ?? at);
                  setEditing({ ...cur, text, caret: at + add.length });
                  caretTo.current = at + add.length;
                }
                return;
              }
              if (ctl && e.key === 'Delete') {
                e.preventDefault();
                const at = e.currentTarget.selectionStart ?? 0;
                setEditing({ ...cur, text: cur.text.slice(0, at), caret: at });
                pointSpan.current = null;
                return;
              }
              const arrow: Record<string, [number, number]> = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
              if (arrow[e.key] && cur.text.startsWith('=')) {
                let ps = pointSpan.current && pointSpan.current.end === cur.caret ? pointSpan.current : null;
                const typed = !ps ? typedRangeStartBig(cur.text, cur.caret) : null;
                if (typed) {
                  ps = { start: typed.start, end: cur.caret, anchor: typed.cell, focus: typed.cell };
                  pointSpan.current = ps;
                }
                if (ps || canPoint(cur.text, cur.caret)) {
                  e.preventDefault();
                  const [dr, dc] = arrow[e.key];
                  const extend = e.shiftKey || !!typed;
                  const jump = ctl;
                  const jumpPos = (delta: number) => (delta < 0 ? 0 : total - 1);
                  const jumpCol = (delta: number) => (delta < 0 ? 0 : Math.max(0, big.columns.length - 1));

                  let nextPos: number, nextCol: number, anchor: { pos: number; col: number };
                  if (ps) {
                    if (jump) {
                      nextPos = dr !== 0 ? jumpPos(dr) : ps.focus.pos;
                      nextCol = dc !== 0 ? jumpCol(dc) : ps.focus.col;
                    } else {
                      nextPos = Math.max(0, Math.min(total - 1, ps.focus.pos + dr));
                      nextCol = Math.max(0, Math.min(big.columns.length - 1, ps.focus.col + dc));
                    }
                    anchor = extend ? ps.anchor : { pos: nextPos, col: nextCol };
                  } else {
                    const startPos = Math.max(0, Math.min(total - 1, i + dr));
                    const startCol = Math.max(0, Math.min(big.columns.length - 1, c + dc));
                    if (jump) {
                      nextPos = dr !== 0 ? jumpPos(dr) : startPos;
                      nextCol = dc !== 0 ? jumpCol(dc) : startCol;
                    } else {
                      nextPos = startPos;
                      nextCol = startCol;
                    }
                    anchor = extend ? { pos: startPos, col: startCol } : { pos: nextPos, col: nextCol };
                  }

                  const focus = { pos: nextPos, col: nextCol };
                  const start = ps ? ps.start : cur.caret;
                  const end = ps ? ps.end : cur.caret;
                  const ref = rangeRefStr(anchor, focus);
                  const nextText = cur.text.slice(0, start) + ref + cur.text.slice(end);
                  const nextCaret = start + ref.length;
                  setEditing({ ...cur, text: nextText, caret: nextCaret });
                  caretTo.current = nextCaret;
                  pointSpan.current = { start, end: nextCaret, anchor, focus };
                  scrollTo(nextPos);
                  return;
                }
              }
              // with Ctrl or Shift held without pointing, Left and Right move or select through the text
              if ((e.key === 'ArrowLeft' || e.key === 'ArrowRight') && (ctl || e.shiftKey)) return;
              if (arrow[e.key] && editing.typed && !canPoint(cur.text, cur.caret)) {
                e.preventDefault();
                pointSpan.current = null;
                const [dr, dc] = arrow[e.key];
                void commitEdit(0).then(() => go(stepRow(i, dr), c + dc));
                return;
              }
              else if (e.key === 'Tab') {
                e.preventDefault();
                pointSpan.current = null;
                void commitEdit(0).then(() => go(i, c + (e.shiftKey ? -1 : 1)));
              }
              else if (e.key === 'Escape') {
                e.preventDefault();
                pointSpan.current = null;
                setEditing(null);
                box.current?.focus();
              }
            }}
            className="h-full w-full border-2 border-blue-500 px-1.5 text-xs leading-5 outline-none" />
          {editing.text.startsWith('=') && (
            <div
              onPointerEnter={() => {
                if (!showAc) setDodged(d => !d);
              }}
              className={cx(
                'absolute left-0 z-30 flex flex-col gap-1 transition-all duration-150',
                !showAc && 'pointer-events-auto select-none cursor-default',
                (floating || rowList.indexOf(i) > visible - 4 ? !dodged : dodged) ? 'bottom-full mb-1' : 'top-full mt-1'
              )}
            >
              {showAc ? (
                <SuggestionList items={ac.items} active={Math.min(acIdx, ac.items.length - 1)} onPick={accept} />
              ) : (
                <SignatureHint
                  text={editing.text}
                  caret={editing.caret}
                  onInsert={snippet => {
                    const before = editing.text.slice(0, editing.caret);
                    const after = editing.text.slice(editing.caret);
                    setEditing({ ...editing, text: before + snippet + after, caret: editing.caret + snippet.length });
                  }}
                />
              )}
            </div>
          )}
        </div>
    );
  };
  const cellAt = (i: number, c: number, r: Raw[] | null, h: number): React.ReactNode => {
    const v = r ? r[c] ?? null : null;
    const spare = i >= total || c >= big.columns.length;
    const hasBelow = i >= total && below[belowKey(i, c)] !== undefined;
    const bv = hasBelow ? belowVals[belowKey(i, c)] : undefined;
    const here = sel?.pos === i && sel.col === c;
    if (editing && editing.pos === i && editing.col === c && !floatEdit) return editorCell(i, c, h, false);
    const look = r && !spare ? cellLook(c, v, i, r) : { css: {} as React.CSSProperties, st: styleAt(i, c), icon: undefined as { glyph: string; color: string } | undefined };
    const st = look.st;
    const key = keyOf(i, c);
    const note = sheetOf?.notes?.[key], thread = sheetOf?.comments?.[key], link = sheetOf?.links?.[key];
    const checkbox = !!st?.cb && !spare && typeKind(big.columns[c].type) === 'bool' && (typeof v === 'boolean' || v === null);
    const img = r && !spare && typeof v === 'string' && v.charCodeAt(0) === 61 ? cellImage(v, f => theEngine.evaluateFormula(f, table.sheetId, 0, 0)) : null;
    const shown: { text: string; color?: string } = r && !spare ? { ...showFull(v, c, i) }
      : hasBelow ? (bv === undefined ? { text: '…' } : bv instanceof CellError ? { text: bv.code, color: '#b91c1c' } : showFull(bv, c, i))
      : { text: '' };
    // Formulas > Show Formulas (Ctrl+`): a cell's formula in place of its value, as on a sheet
    const fxText = showFormulas ? (r && !spare ? formulaAt(i, c) : hasBelow ? below[belowKey(i, c)] : null) : null;
    if (fxText) shown.text = fxText;
    const isNum = !fxText && (typeof v === 'number' || typeof bv === 'number') && !!shown.text;
    const issue = r && !spare && hasIssue(i, c, v);
    const ha = fxText ? 'left' : st?.ha ?? (typeof v === 'number' || typeof bv === 'number' ? 'right' : checkbox || typeof v === 'boolean' ? 'center' : 'left');
    // a number too wide for its column shows ###, never a cut-off number; Fill repeats the text; Shrink to fit makes it smaller
    let fontPx: number | undefined;
    if (shown.text && !st?.wrap && (isNum || st?.ha === 'fill' || st?.shrink)) {
      const px = st?.fs ? Math.min(st.fs, 16) * zoom : 12 * zoom;
      const font = `${st?.i ? 'italic ' : ''}${st?.b ? '600 ' : ''}${px}px "Inter Variable", Inter, system-ui, sans-serif`;
      const room = widths[c] - 16 - (look.icon ? 14 : 0);
      const need = measure(shown.text, font);
      if (st?.shrink && need > room) fontPx = Math.max(5, Math.floor((px * room) / need));
      else if (isNum && need > room) shown.text = '#'.repeat(Math.max(1, Math.floor(room / Math.max(1, measure('#', font)))));
      else if (st?.ha === 'fill' && need > 0) shown.text = shown.text.repeat(Math.max(1, Math.floor(room / need)));
    }
    const tall = h > ROW_H + 2;
    const align = st?.va === 'top' ? 'flex-start' : st?.va === 'middle' ? 'center' : st?.va === 'bottom' || tall ? 'flex-end' : 'center';
    const boxPx = Math.round(13 * zoom);
    const bg = look.css.background as string | undefined ?? st?.bg;
    const pt = pointSpan.current;
    const pr = pt ? { r1: Math.min(pt.anchor.pos, pt.focus.pos), r2: Math.max(pt.anchor.pos, pt.focus.pos), c1: Math.min(pt.anchor.col, pt.focus.col), c2: Math.max(pt.anchor.col, pt.focus.col) } : null;
    const fr = filling.current ? fillReach(filling.current, fillTo) : null;
    const isPointed = (!!pr && i >= pr.r1 && i <= pr.r2 && c >= pr.c1 && c <= pr.c2) || (!!fr && i >= fr.r1 && i <= fr.r2 && c >= fr.c1 && c <= fr.c2);
    const edge = pr ?? fr;
    const handle = canEdit && !editing && !!rect && !wholeCols && !rowSel && i === Math.min(rect.r2, total - 1) && c === Math.min(rect.c2, big.columns.length - 1) && i < total && c < big.columns.length;
    // one dashed box around the whole range, not a box around every cell
    const pointEdge: React.CSSProperties | undefined = isPointed && edge ? {
      borderTop: i === edge.r1 ? '2px dashed #2563eb' : undefined, borderBottom: i === edge.r2 ? '2px dashed #2563eb' : undefined,
      borderLeft: c === edge.c1 ? '2px dashed #2563eb' : undefined, borderRight: c === edge.c2 ? '2px dashed #2563eb' : undefined,
    } : undefined;
    return (
      <div key={c} data-col={c} data-active={here ? '1' : undefined} onMouseDown={e => cellDown(e, i, c)} onPointerDown={e => { if (e.pointerType !== 'mouse') cellDown(e, i, c); }} onMouseEnter={e => hoverCell(e, i, c, !!(note || thread))} onMouseLeave={() => clearTimeout(hoverTimer.current)}
        onDoubleClick={() => { if (!checkbox) startEdit(i, c); }} onContextMenu={e => cellMenu(e, i, c)}
        title={note || thread ? undefined : link ? `${link}\nCtrl+click to open` : isNum && /^#+$/.test(shown.text) ? showFull(v ?? (bv as Raw), c, i).text : undefined}
        className={cx('relative shrink-0 cursor-cell select-none overflow-hidden border-r border-slate-100 px-2', multi && inRect(i, c) && !here && 'bg-blue-100/60', (typeof v === 'number' || typeof bv === 'number') && 'tabular-nums', !r && !hasBelow && 'text-slate-300', hasBelow && 'font-semibold', here && 'outline outline-2 -outline-offset-2 outline-blue-500', isPointed && 'bg-blue-100/40')}
        style={{ ...stick(c), width: widths[c], ...zs, display: hiddenCol(c) ? 'none' : 'flex', alignItems: st?.rot || st?.vert ? 'center' : align, justifyContent: ha === 'center' || ha === 'centerAcross' || st?.rot || st?.vert ? 'center' : ha === 'right' ? 'flex-end' : 'flex-start', ...(noGrid ? { borderRightColor: 'transparent' } : {}), ...look.css, color: (r && !spare) || hasBelow ? readableOn(shown.color ?? st?.fc, bg ?? (dark && (shown.color ?? st?.fc) ? '#151a25' : undefined)) : undefined }}>
        {pointEdge && <span className="pointer-events-none absolute inset-0 z-10" style={pointEdge} />}
        {special && r && specialHit(i, c, v) && <span className="pointer-events-none absolute inset-0 z-[9] border-2 border-amber-500/80 bg-amber-200/30" />}
        {handle && <span data-fill="1" role="button" aria-label="Fill handle: drag to fill, double-click to fill down to the last row" title="Drag to fill; double-click to fill down to the last row"
          onMouseDown={startFill} onPointerDown={e => { if (e.pointerType !== 'mouse') startFill(e); }} onDoubleClick={fillToEnd} className="absolute bottom-0 right-0 z-20 h-[7px] w-[7px] cursor-crosshair border border-white bg-blue-600" />}
        {issue && <span className="pointer-events-none absolute left-0 top-0 h-0 w-0 border-r-[6px] border-t-[6px] border-r-transparent border-t-green-700" />}
        {note && !thread && <span className="pointer-events-none absolute right-0 top-0 h-0 w-0 border-l-[6px] border-t-[6px] border-l-transparent border-t-red-500" />}
        {thread && <span className={`pointer-events-none absolute right-0 top-0 h-0 w-0 border-l-[8px] border-t-[8px] border-l-transparent ${thread.resolved ? 'border-t-slate-400' : 'border-t-violet-600'}`} />}
        {look.icon && <span className="mr-1 shrink-0" style={{ color: look.icon.color }}>{look.icon.glyph}</span>}
        {checkbox ? (
          <span data-cb role="checkbox" aria-checked={v === true} className="relative flex shrink-0 cursor-pointer items-center justify-center rounded-[3px] border"
            onMouseDown={e => { if (e.button !== 0) return; e.stopPropagation(); e.preventDefault(); const multiHit = multi && inRect(i, c); if (!multiHit) { setSel({ pos: i, col: c }); setCorner(null); setRowSel(null); } toggleBoxes(multiHit ? undefined : { pos: i, col: c }); box.current?.focus(); }}
            style={{ width: boxPx, height: boxPx, background: v === true ? '#2563eb' : '#ffffff', borderColor: v === true ? '#2563eb' : '#64748b' }}>
            {v === true && <Check className="text-white" style={{ width: boxPx - 3, height: boxPx - 3 }} strokeWidth={3} />}
          </span>
        ) : img ? (
          <img src={img.src} alt={img.alt} title={img.alt || undefined} referrerPolicy="no-referrer" loading="lazy" draggable={false} className="m-auto block" style={imageCss(img, widths[c], h)} />
        ) : (
          <span className={cx('min-w-0', st?.wrap ? 'whitespace-pre-wrap break-words' : st?.rot || st?.vert ? '' : 'truncate', fxText && 'font-mono text-slate-700')} style={{ ...(st?.wrap ? { lineHeight: 1.25 } : { lineHeight: `${Math.min(h, ROW_H)}px` }), ...(st ? textSpanCss(st) : {}), ...(fontPx ? { fontSize: fontPx } : {}) }}>
            {(r && c < big.columns.length) || hasBelow ? shown.text : spare || open === false ? '' : '...'}
          </span>
        )}
      </div>
    );
  };

  // View > Page Break Preview: where the pages of a big table print, worked out for the rows in view only
  const pbEls: React.ReactNode[] = [];
  const [breakDrag, setBreakDrag] = useState<{ from: number; to: number } | null>(null);
  const rowsBox = useRef<HTMLDivElement>(null);
  const startBreakDrag = (e: React.MouseEvent, from: number) => {
    e.preventDefault(); e.stopPropagation();
    const top0 = layout.offset(first);
    let to = from;
    const toPos = (ev: MouseEvent) => layout.at(ev.clientY - (rowsBox.current?.getBoundingClientRect().top ?? 0) + top0);
    const move = (ev: MouseEvent) => { to = toPos(ev); setBreakDrag({ from, to }); };
    const up = () => {
      window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up);
      setBreakDrag(null);
      if (to !== from) useStore.getState().updateSheet(table.sheetId, sh => ({ ...sh, pageSetup: moveBreak(sh.pageSetup, 'row', firstRow + from, firstRow + to, { r1: firstRow, c1: table.c1, r2: firstRow + Math.max(0, total - 1), c2: table.c1 }) }), 'Move page break');
    };
    window.addEventListener('pointermove', move); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', up);
  };
  if (pageBreakPreview && open && sheetOf && total > 0) {
    const ps = pageSetupOf(sheetOf);
    const colsW = big.columns.reduce((a, _, j) => a + (sheetOf.hiddenCols?.[table.c1 + j] ? 0 : sheetOf.colWidths?.[table.c1 + j] ?? Math.min(260, Math.max(96, big.columns[j].name.length * 8 + 40))), 0) + (ps.headings ? 40 : 0);
    const scale = ps.fit === 'width' && colsW > 0 ? Math.min(1, pageContentWidth(ps) / colsW) : 1;
    const pageH = Math.max(40, pageContentHeight(ps) / scale - (ps.headings ? DEFAULT_ROW_HEIGHT : 0)) * zoom;
    const manual = ps.rowBreaks ?? [];
    const base = layout.offset(first);
    const breaks = pageBreakPositions(layout, firstRow, pageH, HEAD_ROW, manual, Math.max(0, first - 1), Math.min(total, lastShown + 1));
    const line = (pos: number, isManual: boolean, preview = false) => (
      <div key={`pb${preview ? 'd' : ''}${pos}`} className="absolute left-0 z-[6]" style={{ top: layout.offset(pos) - base - 1.5, width: contentW, height: 0, pointerEvents: 'none' }}>
        <div className="absolute left-0 right-0 top-0" style={{ borderTop: `3px ${isManual || preview ? 'solid' : 'dashed'} ${preview ? '#1d4ed8' : '#2563eb'}`, opacity: preview ? 0.8 : 1 }} />
        {!preview && (
          <div data-noselect="1" role="separator" aria-orientation="horizontal" aria-label={`${isManual ? 'Manual' : 'Automatic'} page break before row ${sheetRow(pos)}: drag to move`} title="Drag to move this page break"
            className="absolute left-0 right-0" style={{ top: -5, height: 10, cursor: 'row-resize', pointerEvents: 'auto' }} onMouseDown={e => startBreakDrag(e, pos)} onPointerDown={e => { if (e.pointerType !== 'mouse') startBreakDrag(e, pos); }} />
        )}
      </div>
    );
    for (const b of breaks) if (!(breakDrag && breakDrag.from === b.pos)) pbEls.push(line(b.pos, b.manual));
    if (breakDrag) pbEls.push(line(breakDrag.to, true, true));
    const starts = [first, ...breaks.map(b => b.pos).filter(p => p > first)];
    starts.forEach((s0, k) => {
      const e0 = k + 1 < starts.length ? starts[k + 1] : lastShown + 1;
      const y0 = layout.offset(s0) - base, y1 = layout.offset(Math.min(e0, span)) - base;
      pbEls.push(
        <div key={`pbw${s0}`} className="pointer-events-none absolute z-[3] flex items-center justify-center overflow-hidden" style={{ top: y0, height: Math.max(0, y1 - y0), left: numW + view.left, width: Math.max(0, view.w - numW) }} aria-hidden="true">
          <span style={{ fontSize: Math.max(14, Math.min(64, (y1 - y0) / 4)), fontWeight: 700, color: 'rgba(100,116,139,0.28)', whiteSpace: 'nowrap', userSelect: 'none' }}>Page {pageNumberAt(layout, firstRow, pageH, HEAD_ROW, manual, s0)}</span>
        </div>,
      );
    });
    // manual breaks between columns
    (ps.colBreaks ?? []).forEach(cb => {
      const j = cb - table.c1;
      if (j <= 0 || j >= nCols) return;
      pbEls.push(<div key={`pbc${cb}`} className="pointer-events-none absolute z-[6] top-0" style={{ left: numW + widths.slice(0, j).reduce((a, b2) => a + b2, 0) - 1.5, height: Math.max(0, layout.offset(Math.min(span, lastShown + 1)) - base), borderLeft: '3px solid #2563eb' }} />);
    });
  }
  // pictures, shapes and text boxes over the cells: they sit at their pixel positions, so they show while the table is short enough to scroll at its true size
  const objectsEl = sheetOf?.objects?.length && layout.total <= MAX_TRACK
    ? <SheetObjectLayer sheet={sheetOf} zoom={zoom} panes={objectPanes({ hw: numW, hh: ROW_H, vw: contentW, vh: trackH + HEAD_H + FH, fw: 0, fh: 0, scroll: { x: 0, y: 0 } })} />
    : null;
  useEffect(() => {
    if (!isActive) return;
    Object.assign(gridViewport, { x: view.left / zoom, y: (view.top + HEAD_ROW + FH) / zoom, w: Math.max(100, (view.w - numW) / zoom), h: Math.max(100, availH / zoom), fw: 0, fh: 0 });
  });
  useEffect(() => { const keep = () => clearTimeout(hoverTimer.current); window.addEventListener('meebi:card-hover', keep); return () => window.removeEventListener('meebi:card-hover', keep); }, []);


  return (
    <div className="flex min-h-0 flex-1 flex-col bg-white">
      <div className="flex flex-wrap items-center gap-2 border-b border-slate-200 bg-slate-50 px-3 py-1.5 text-xs text-slate-600">
        <HardDrive className="h-3.5 w-3.5 text-violet-600" />
        <span className="font-semibold text-slate-800">{table.name}</span>
        <span>{big.rows.toLocaleString()} rows · {big.columns.length} columns{big.bytes ? ` · ${size(big.bytes)}` : ''} · {big.inMemory ? 'in DuckDB\'s columnar store' : 'read from the file, not editable'}</span>
        {edits > 0 && <span className="text-slate-500" title="Your changes are kept in the workbook and applied to the rows each time it opens">{edits.toLocaleString()} change{edits === 1 ? '' : 's'}</span>}
        <span className="hidden items-center gap-1 text-emerald-700 lg:flex"><Zap className="h-3 w-3" />Visuals on this table run in DuckDB</span>
        <div className="flex-1" />
        <label className="flex h-7 items-center gap-1 rounded-md border border-slate-300 bg-white px-2 focus-within:border-blue-400">
          <Search className="h-3.5 w-3.5 text-slate-400" />
          <input ref={findBox} value={searchText} onChange={e => setSearchText(e.target.value)} placeholder="Find in every row" aria-label="Find in every row" className="w-32 bg-transparent text-xs focus:outline-none sm:w-40" />
          {searchText && <button type="button" title="Clear" onClick={() => setSearchText('')} className="rounded p-0.5 hover:bg-slate-100"><X className="h-3 w-3" /></button>}
        </label>
        {canEdit && !replaceOpen && <Btn size="sm" onClick={() => setReplaceOpen(true)} title="Replace text in every row (Ctrl+H)">Replace</Btn>}
        {replaceOpen && (
          <span className="flex flex-wrap items-center gap-1.5">
            <input value={replText} onChange={e => setReplText(e.target.value)} placeholder="Replace with" aria-label="Replace with"
              onKeyDown={e => { if (e.key === 'Enter') void replaceAll(searchText, replText, fOpts); if (e.key === 'Escape') setReplaceOpen(false); }}
              className="h-7 w-28 rounded-md border border-slate-300 bg-white px-2 text-xs focus:border-blue-400 focus:outline-none" />
            {(['matchCase', 'whole', 'regex'] as const).map(k => (
              <label key={k} className="flex items-center gap-1"><input type="checkbox" checked={!!fOpts[k]} onChange={e => setFOpts(o => ({ ...o, [k]: e.target.checked }))} />{k === 'matchCase' ? 'Match case' : k === 'whole' ? 'Whole cell' : 'Pattern'}</label>
            ))}
            <Btn size="sm" variant="primary" disabled={!searchText || !canEdit} onClick={() => void replaceAll(searchText, replText, fOpts)} title={multi ? 'Replace in the selected columns, in every row' : 'Replace in every column and row'}>Replace all</Btn>
            <button type="button" title="Close" onClick={() => setReplaceOpen(false)} className="rounded p-0.5 hover:bg-slate-200"><X className="h-3 w-3" /></button>
          </span>
        )}
        {search && <span className="rounded-full bg-blue-50 px-2 py-0.5 text-blue-700">{filtered === null ? 'Finding…' : `${(filtered ?? 0).toLocaleString()} rows contain "${search}"`}</span>}
        {filter && <span className="flex items-center gap-1 rounded-full bg-blue-50 px-2 py-0.5 text-blue-700"><Filter className="h-3 w-3" />{filter.col} = {filter.value === null ? '(empty)' : String(filter.value)} · {total.toLocaleString()} rows<button type="button" title="Show all rows" onClick={() => setFilter(undefined)} className="rounded p-0.5 hover:bg-blue-100"><X className="h-3 w-3" /></button></span>}
        {where.length > 0 && <span className="flex items-center gap-1 rounded-full bg-blue-50 px-2 py-0.5 text-blue-700"><Filter className="h-3 w-3" />{[...new Set(where.map(k => k.col))].join(', ')} · {filtered === null ? '…' : total.toLocaleString()} rows<button type="button" title="Clear the filter" onClick={() => setWhere([])} className="rounded p-0.5 hover:bg-blue-100"><X className="h-3 w-3" /></button></span>}
        {sort && <span className="flex items-center gap-1 rounded-full bg-blue-50 px-2 py-0.5 text-blue-700">Sorted by {sorts.map(k => `${k.col}${k.desc ? ' (largest first)' : ''}`).join(', then ')}<button type="button" title="Original order" onClick={() => setSort(undefined)} className="rounded p-0.5 hover:bg-blue-100"><X className="h-3 w-3" /></button></span>}
        {canEdit && <Btn size="sm" onClick={() => void addRow()} title="Add an empty row at the end"><Plus className="h-3.5 w-3.5" />Row</Btn>}
        {canEdit && <Btn size="sm" onClick={() => void addColumn('VARCHAR')} title="Add a column at the end"><Plus className="h-3.5 w-3.5" />Column</Btn>}
        {canEdit && <Btn size="sm" onClick={() => void addFormulaColumn()} title="Add a column worked out by a formula for every row, such as =[Units]*[Price]"><Sigma className="h-3.5 w-3.5" />Formula</Btn>}
        <Btn size="sm" onClick={() => useUi.getState().open('derivedKpi', { initialName: `${table.name}_KPI`, initialFormula: '' })} title="Make a KPI (one number, such as total sales or average order value) or a formula worked out over every row of this table"><Sparkles className="h-3.5 w-3.5 text-violet-600" />KPI / Formula</Btn>
        <Btn size="sm" onClick={() => void download()} title={filter || sort ? 'Download the rows as shown (filtered and sorted) as a CSV file' : 'Download every row, with your changes, as a CSV file'}><Download className="h-3.5 w-3.5" />CSV</Btn>
        <Btn size="sm" onClick={() => setAggOpen(o => !o)} title="Ready-made totals of this table (for example by Region and Month) that charts read instead of every row, so they answer at once"><Layers className="h-3.5 w-3.5" />Summary tables{aggCount ? ` (${aggCount})` : ''}</Btn>
        {open === false && <Btn onClick={() => void reconnect()}><Link2 className="h-3.5 w-3.5" />Open {big.fileName} again to show the rows</Btn>}
      </div>
      {aggOpen && <AggregationsPanel table={table} onClose={() => setAggOpen(false)} />}
      <div ref={box} tabIndex={0} data-big-grid="1" onKeyDown={onKey} onCopy={e => onCopy(e, false)} onCut={e => onCopy(e, true)} onPaste={onPaste} aria-label={`${table.name}: ${total.toLocaleString()} rows. Arrow keys move, Enter edits, right-click for more.`}
        onMouseDownCapture={() => { if (paneId) useUi.getState().setActivePane?.(paneId); }}
        className="relative min-h-0 flex-1 overflow-auto focus:outline-none" style={{ touchAction: 'none', overscrollBehavior: 'contain', ...(painter ? { cursor: 'copy' } : {}) }} onScroll={e => { const t = e.currentTarget.scrollTop, l = e.currentTarget.scrollLeft; setView(v => (v.top === t && v.left === l ? v : { ...v, top: t, left: l })); }}>
        <div style={{ height: trackH + HEAD_H + FH, width: contentW }} className="relative">
          {objectsEl}
          <div className="sticky top-0 z-10 bg-white text-xs font-semibold text-slate-700" style={{ height: HEAD_H + FH }}>
          <div className="flex border-b border-slate-300 bg-slate-100" style={{ height: ROW_H, ...zs }}>
            <div role="button" aria-label="Select everything" title="Select everything (Ctrl+A)" onMouseDown={e => { e.preventDefault(); selectAll(); box.current?.focus(); }}
              className="sticky left-0 z-[13] shrink-0 cursor-pointer bg-slate-100 border-r border-slate-300 hover:bg-slate-200" style={{ width: numW, ...zs }} />
            {big.columns.map((c, j) => (
              <div key={`L${c.name}`} data-col-letter={colToLetters(table.c1 + j)} title={`Column ${colToLetters(table.c1 + j)}. Click to select it, right-click for more, drag the edge to resize, double-click the edge to fit.`} onContextMenu={e => headMenu(e, j)}
                onMouseDown={e => headDown(e, j)} onMouseEnter={() => headEnter(j)}
                className={cx('relative flex shrink-0 cursor-pointer select-none items-center justify-center border-r border-slate-300 hover:bg-slate-200', rect && j >= rect.c1 && j <= rect.c2 && (wholeCols ? 'bg-blue-200 text-blue-900' : 'bg-blue-100/70'))} style={{ ...stick(j, true), width: widths[j], ...zs, display: hiddenCol(j) ? 'none' : undefined }}>
                {colToLetters(table.c1 + j)}
                {sheetOf && <OutlineMark sheet={sheetOf} axis="cols" at={table.c1 + j} />}
                <span role="separator" aria-label={`Resize column ${colToLetters(table.c1 + j)}`} title="Drag to resize, double-click to fit the longest value" onMouseDown={e => startResize(e, j)} onPointerDown={e => { if (e.pointerType !== 'mouse') startResize(e, j); }} onClick={e => e.stopPropagation()} onDoubleClick={e => { e.stopPropagation(); void autofit(j); }}
                  className="absolute right-0 top-0 h-full w-1.5 cursor-col-resize hover:bg-blue-400" />
              </div>
            ))}
            {Array.from({ length: spareC }, (_, k) => (
              <div key={`LS${k}`} onMouseDown={e => { if (e.button === 0) { e.preventDefault(); selectColumns(big.columns.length + k, big.columns.length + k); box.current?.focus(); } }} className={cx('flex shrink-0 cursor-pointer select-none items-center justify-center border-r border-slate-300 hover:bg-slate-200', sel?.col === big.columns.length + k && 'bg-blue-100/70')} style={{ width: widths[big.columns.length + k], ...zs }}>{colToLetters(table.c1 + big.columns.length + k)}</div>
            ))}
          </div>
          <div className="relative flex border-b border-slate-300 bg-slate-100" style={{ height: HEAD_ROW, ...zs }}>
            <div className="sticky left-0 z-[13] shrink-0 border-r border-slate-300 bg-slate-100 pr-2 text-right font-normal tabular-nums text-slate-400" style={{ width: numW, lineHeight: `${Math.min(HEAD_ROW, ROW_H)}px`, ...(zoom === 1 ? {} : { fontSize: zs.fontSize }) }}>{(table.headerRow + 1).toLocaleString()}
              <span role="separator" aria-label="Resize the field names row" title="Drag to resize, double-click to fit" data-resize-row="-1" onMouseDown={e => startRowResize(e, -1)} onPointerDown={e => { if (e.pointerType !== 'mouse') startRowResize(e, -1); }} onClick={e => e.stopPropagation()} onDoubleClick={e => { e.stopPropagation(); fitRowAt(-1); }}
                className="absolute -bottom-[3px] left-0 z-10 h-[6px] w-full cursor-row-resize hover:bg-blue-400/60" />
            </div>
            {big.columns.map((c, j) => (
              <div key={c.name} title={`${c.name} (${c.type.toLowerCase()}). Click to select the column; right-click or ▾ to sort, filter, rename or delete.`} onContextMenu={e => headMenu(e, j)}
                onMouseDown={e => headDown(e, j)} onMouseEnter={() => headEnter(j)}
                className={cx('group relative flex shrink-0 cursor-pointer select-none items-center gap-1 truncate border-r border-slate-200 px-2 hover:bg-slate-200', rect && j >= rect.c1 && j <= rect.c2 && (wholeCols ? 'bg-blue-200 text-blue-900' : 'bg-blue-100/70'))} style={{ ...stick(j, true), width: widths[j], ...zs, display: hiddenCol(j) ? 'none' : undefined }}>
                <span className="flex-1 truncate">{c.name}</span>
                {sortAt(c.name) >= 0 && <span className="flex shrink-0 items-center text-blue-600">{sorts[sortAt(c.name)].desc ? <ArrowDownAZ className="h-3 w-3" /> : <ArrowUpAZ className="h-3 w-3" />}{sorts.length > 1 && <sub>{sortAt(c.name) + 1}</sub>}</span>}
                {filter?.col === c.name && <Filter className="h-3 w-3 shrink-0 text-blue-600" />}
                {filterOn && (
                  <button type="button" title={`Filter ${c.name}`} aria-label={`Filter ${c.name}`} onMouseDown={e => e.stopPropagation()}
                    onClick={e => { e.stopPropagation(); const r = (e.currentTarget as HTMLElement).getBoundingClientRect(); setFilterAt({ col: j, x: r.left, y: r.bottom + 2 }); }}
                    className={cx('shrink-0 rounded border px-0.5', crit(c.name).length ? 'border-blue-500 bg-blue-500 text-white' : 'border-slate-300 bg-white text-slate-500 hover:bg-slate-50')}><Filter className="h-3 w-3" /></button>
                )}
                <button type="button" title={`Sort, filter or change ${c.name}`} aria-label={`${c.name} menu`} onMouseDown={e => e.stopPropagation()} onClick={e => headMenu(e, j)}
                  className="shrink-0 rounded px-0.5 text-slate-400 opacity-0 hover:bg-slate-300 hover:text-slate-700 group-hover:opacity-100"><ChevronDown className="h-3 w-3" /></button>
                <span role="separator" aria-label={`Resize ${c.name}`} title="Drag to resize" onMouseDown={e => startResize(e, j)} onPointerDown={e => { if (e.pointerType !== 'mouse') startResize(e, j); }} onClick={e => e.stopPropagation()} onDoubleClick={e => { e.stopPropagation(); void autofit(j); }}
                  className="absolute right-0 top-0 h-full w-1.5 cursor-col-resize hover:bg-blue-400" />
              </div>
            ))}
            {Array.from({ length: spareC }, (_, k) => (
              <div key={`spare${k}`} title="Type in this column to add it to the table" onMouseDown={e => { if (e.button === 0) { e.preventDefault(); selectColumns(big.columns.length + k, big.columns.length + k); box.current?.focus(); } }} className={cx('shrink-0 border-r border-slate-200 px-2 font-normal text-slate-400', sel?.col === big.columns.length + k && 'bg-blue-100/70')} style={{ width: widths[big.columns.length + k] }} />
            ))}
          </div>
            {frozenList.map(i => renderRow(i, i < total ? rowAt(i)?.r ?? null : null))}
          </div>
          <div ref={rowsBox} className="absolute left-0" style={{ top: view.top + HEAD_H + FH + shift }}>
            {rowList.map(i => renderRow(i, i < total ? rowAt(i)?.r ?? null : null))}
            {pbEls}
          </div>
          {floatEdit && editing && (
            <div className="absolute z-30 flex items-stretch rounded shadow-lg ring-1 ring-blue-300" data-float-editor="1"
              style={{ top: view.top + HEAD_H + FH + Math.max(0, availH - ROW_H - 8), left: view.left + numW + 8, height: ROW_H }}>
              <span className="flex items-center bg-blue-600 px-2 text-[11px] font-semibold text-white" title="The cell you are typing in">{colToLetters(table.c1 + editing.col)}{sheetRow(editing.pos)}</span>
              <div className="flex bg-white">{editorCell(editing.pos, editing.col, ROW_H, true)}</div>
            </div>
          )}
          {filtered === null && narrowed && (
            <div className="absolute inset-x-0 z-20 flex flex-col items-center justify-center gap-2 py-16 bg-white/80 backdrop-blur-sm" style={{ top: HEAD_H }}>
              <div className="flex items-center gap-2 text-sm font-semibold text-blue-600">
                <RefreshCw className="h-5 w-5 animate-spin text-blue-600" />
                <span>Searching {big.rows.toLocaleString()} rows in DuckDB…</span>
              </div>
              <p className="text-xs text-slate-500">Scanning columns for &ldquo;{search}&rdquo;. This runs in DuckDB-WASM and takes only a few seconds.</p>
            </div>
          )}
          {open && filtered !== null && total === 0 && (
            <div className="absolute left-0 right-0 text-center text-sm text-slate-500" style={{ top: HEAD_H + ROW_H * 2 }}>
              {narrowed ? (
                <div className="flex flex-col items-center gap-2">
                  <span>No rows match &ldquo;{search || 'the active filter'}&rdquo;.</span>
                  {search && <button type="button" onClick={() => setSearchText('')} className="text-xs font-medium text-blue-600 hover:underline">Clear search</button>}
                </div>
              ) : 'This table has no rows.'}
            </div>
          )}
        </div>
      </div>
      {activeDv && activeDv.rule.kind === 'list' && activeRect && !dvMenu && (
        <button type="button" aria-label="Show the list" title="Show the list (Alt+Down)" onMouseDown={e => { e.preventDefault(); e.stopPropagation(); openList(); }}
          className="fixed z-30 flex items-center justify-center border border-slate-400 bg-slate-100 text-slate-600 hover:bg-slate-200" style={{ left: activeRect.right - 18, top: activeRect.top + 1, width: 17, height: Math.max(14, activeRect.bottom - activeRect.top - 2) }}><ChevronDown className="h-3 w-3" /></button>
      )}
      {activeDv?.inputMessage && activeRect && !card && (
        <div className="pointer-events-none fixed z-30 max-w-[240px] rounded border border-slate-400 bg-amber-50 px-2 py-1 text-xs text-slate-800 shadow" style={{ left: activeRect.left, top: activeRect.bottom + 4 }}>{activeDv.inputTitle && <b className="block">{activeDv.inputTitle}</b>}{activeDv.inputMessage}</div>
      )}
      {sel && activeRect && !editing && sel.pos < total && sel.col < big.columns.length && hasIssue(sel.pos, sel.col, rowAt(sel.pos)?.r?.[sel.col] ?? null) && (
        <button type="button" aria-label="Error checking options" title="Number stored as text" onMouseDown={e => { e.preventDefault(); e.stopPropagation(); const r = e.currentTarget.getBoundingClientRect(); setIssueMenu({ x: r.left, y: r.bottom + 2, pos: sel.pos, col: sel.col }); }}
          className="fixed z-30 flex items-center justify-center rounded-sm border border-amber-500 bg-amber-300 text-amber-900" style={{ left: activeRect.left - 20, top: activeRect.top + 1, width: 18, height: 18 }}><AlertTriangle className="h-3 w-3" /></button>
      )}
      {card && sheetOf && (
        <CellCard sheetId={table.sheetId} r={firstRow + card.pos} c={table.c1 + card.col} at={card.at} pinned={card.pinned} compose={card.compose}
          onPin={() => setCard(cd => (cd ? { ...cd, pinned: true } : cd))} onClose={() => { setCard(null); box.current?.focus(); }} />
      )}
      {dvMenu && sheetOf && (() => {
        const dv = validationAt(sheetOf, firstRow + dvMenu.pos, table.c1 + dvMenu.col);
        if (!dv) return null;
        return (
          <Popover anchor={dvMenu.rect} onClose={() => { setDvMenu(null); box.current?.focus(); }} className="max-h-72 min-w-[160px] overflow-auto py-1">
            {listOptions(dv, theEngine, table.sheetId, firstRow + dvMenu.pos, table.c1 + dvMenu.col).map(o => (
              <button type="button" key={o} className="block w-full px-3 py-1 text-left text-sm hover:bg-blue-50" onClick={() => { const m = dvMenu; setDvMenu(null); void applyText(m.pos, m.col, o); box.current?.focus(); }}>{o}</button>
            ))}
          </Popover>
        );
      })()}
      {issueMenu && <ContextMenu x={issueMenu.x} y={issueMenu.y} items={issueItems(issueMenu.pos, issueMenu.col)} onClose={() => setIssueMenu(null)} />}
      {menu && <ContextMenu x={menu.x} y={menu.y} items={menu.items} onClose={() => setMenu(null)} />}
      {filterAt && big.columns[filterAt.col] && (
        <FilterPanel key={filterAt.col} table={table} col={big.columns[filterAt.col]} x={filterAt.x} y={filterAt.y}
          others={{ filter, where: where.filter(k => k.col !== big.columns[filterAt.col].name), search }} current={crit(big.columns[filterAt.col].name)}
          show={v => show(v, filterAt.col)} dateOrder={dateOrder}
          onSort={desc => { setSort({ col: big.columns[filterAt.col].name, desc }); setFilterAt(null); }}
          onApply={ks => { const name = big.columns[filterAt.col].name; setWhere(w => [...w.filter(k => k.col !== name), ...ks]); setSel(null); setCorner(null); setFilterAt(null); }}
          onClose={() => setFilterAt(null)} />
      )}
    </div>
  );
}

/** Define the summary tables of a big table: group-by columns, with dates at a level. */
function AggregationsPanel({ table, onClose }: { table: Table; onClose: () => void }) {
  // pick the list, then filter it: a selector that builds a new array each time re-renders forever
  const all = useStore(s => s.wb.aggregations);
  const aggs = useMemo(() => (all ?? []).filter(a => a.tableId === table.id), [all, table.id]);
  const cols = table.big!.columns;
  const [pick, setPick] = useState<Record<string, DateLevel | '' | undefined>>({});
  const chosen = Object.entries(pick).filter(([, v]) => v !== undefined);
  const save = (next: AggregationDef[]) => useStore.getState().commit('Summary tables', wb => ({ ...wb, aggregations: [...(wb.aggregations ?? []).filter(a => a.tableId !== table.id), ...next] }));
  const keyOf = (g: AggregationDef['groupBy']) => g.map(x => `${x.column}|${x.dateLevel ?? ''}`).sort().join(',');
  const add = () => {
    if (!chosen.length) return;
    const groupBy = chosen.map(([column, lv]) => ({ column, ...(lv ? { dateLevel: lv } : {}) }));
    if (aggs.some(a => keyOf(a.groupBy) === keyOf(groupBy))) { useStore.getState().toast('That summary table is already there.', 'info'); setPick({}); return; }
    save([...aggs, { id: newId('agg'), tableId: table.id, groupBy: chosen.map(([column, lv]) => ({ column, ...(lv ? { dateLevel: lv } : {}) })) }]);
    setPick({});
  };
  const describe = (a: AggregationDef) => a.groupBy.map(g => (g.dateLevel ? `${g.column} (${LEVEL_LABEL[g.dateLevel]})` : g.column)).join(', ');
  return (
    <div className="border-b border-slate-200 bg-white px-3 py-2 text-xs text-slate-700">
      <div className="mb-1.5 flex items-center gap-2">
        <span className="shrink-0 whitespace-nowrap font-semibold">Summary tables</span>
        <span className="text-slate-500">Small ready-made totals of this table, such as sales by Region and Month. A chart, card or Ask question that only needs those totals reads the summary instead of all {table.big!.rows.toLocaleString()} rows, so it answers at once. MeeBI adds a few by itself; add your own below.</span>
        <div className="flex-1" />
        <button type="button" title="Close" onClick={onClose} className="rounded p-0.5 hover:bg-slate-100"><X className="h-3.5 w-3.5" /></button>
      </div>
      {aggs.length === 0 && <div className="mb-1 rounded bg-slate-50 px-2 py-1 text-slate-500">No summary tables yet. Tick the columns you group by most, then Add summary.</div>}
      {aggs.map(a => (
        <div key={a.id} className="mb-1 flex items-center gap-2 rounded bg-slate-50 px-2 py-1">
          <Layers className="h-3 w-3 text-violet-600" /><span className="flex-1">Grouped by {describe(a)}</span>
          <button type="button" title="Remove this summary" onClick={() => save(aggs.filter(x => x.id !== a.id))} className="rounded p-0.5 hover:bg-slate-200"><X className="h-3 w-3" /></button>
        </div>
      ))}
      <div className="mt-1 flex flex-wrap items-center gap-x-3 gap-y-1">
        <span className="text-slate-500">Group by:</span>
        {cols.map(c => {
          const on = pick[c.name] !== undefined;
          const isDate = duckType(c.type) === 'date';
          return (
            <span key={c.name} className="flex items-center gap-1">
              <label className="flex items-center gap-1"><input type="checkbox" checked={on} onChange={e => setPick(p => ({ ...p, [c.name]: e.target.checked ? (isDate ? 'yearMonth' : '') : undefined }))} />{c.name}</label>
              {on && isDate && (
                <select aria-label={`${c.name} level`} value={pick[c.name] ?? ''} onChange={e => setPick(p => ({ ...p, [c.name]: e.target.value as DateLevel | '' }))} className="h-6 rounded border border-slate-300 px-1">
                  <option value="">Each date</option>{(['day', 'yearMonth', 'quarter', 'year'] as DateLevel[]).map(l => <option key={l} value={l}>{LEVEL_LABEL[l]}</option>)}
                </select>
              )}
            </span>
          );
        })}
        <Btn size="sm" variant="primary" disabled={!chosen.length} onClick={add}>Add summary</Btn>
      </div>
    </div>
  );
}

const OPS: { op: CondOp; label: string; two?: boolean; none?: boolean; kinds?: string[] }[] = [
  { op: 'eq', label: 'Equals' }, { op: 'neq', label: 'Does not equal' },
  { op: 'gt', label: 'Greater than' }, { op: 'gte', label: 'Greater than or equal to' },
  { op: 'lt', label: 'Less than' }, { op: 'lte', label: 'Less than or equal to' },
  { op: 'between', label: 'Between', two: true },
  { op: 'contains', label: 'Contains' }, { op: 'notContains', label: 'Does not contain' },
  { op: 'begins', label: 'Begins with' }, { op: 'ends', label: 'Ends with' },
  { op: 'blank', label: 'Is empty', none: true }, { op: 'notBlank', label: 'Is not empty', none: true },
  { op: 'top10', label: 'Top N', kinds: ['number', 'date'] }, { op: 'bottom10', label: 'Bottom N', kinds: ['number', 'date'] },
  { op: 'top10pct', label: 'Top N %', kinds: ['number'] }, { op: 'aboveAvg', label: 'Above average', none: true, kinds: ['number'] },
  { op: 'belowAvg', label: 'Below average', none: true, kinds: ['number'] },
  { op: 'duplicate', label: 'Repeated values', none: true }, { op: 'unique', label: 'Values that appear once', none: true },
];

/** A heading's filter on a big table, as on a sheet: tick the values to keep, or set a condition. */
function FilterPanel({ table, col, x, y, others, current, show, dateOrder, onSort, onApply, onClose }: {
  table: Table; col: { name: string; type: string }; x: number; y: number; others: BigView; current: BigCriterion[];
  show: (v: Raw) => string; dateOrder: 'dmy' | 'mdy' | 'ymd'; onSort: (desc: boolean) => void; onApply: (ks: BigCriterion[]) => void; onClose: () => void;
}) {
  const kind = typeKind(col.type);
  const [list, setList] = useState<{ values: { value: Raw; n: number }[]; more: boolean } | null>(null);
  const had = current.find(k => k.op === 'values');
  const cond0 = current.find(k => k.op !== 'values');
  const [ticked, setTicked] = useState<Set<string> | null>(had ? new Set((had.values ?? []).map(v => String(v))) : null);
  const [q, setQ] = useState('');
  const [op, setOp] = useState<string>(cond0?.op ?? '');
  const [v1, setV1] = useState(cond0?.value == null ? '' : kind === 'date' && typeof cond0.value === 'number' ? formatValue(cond0.value, 'yyyy-mm-dd').text : String(cond0.value));
  const [v2, setV2] = useState(cond0?.value2 == null ? '' : kind === 'date' && typeof cond0.value2 === 'number' ? formatValue(cond0.value2, 'yyyy-mm-dd').text : String(cond0.value2));
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => { let live = true; void bigDistinct(table, col.name, others).then(l => { if (live) setList(l); }).catch(() => live && setList({ values: [], more: false })); return () => { live = false; }; }, []); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    const down = (e: MouseEvent) => { if (ref.current && !ref.current.contains(e.target as Node)) onClose(); };
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') onClose(); };
    window.addEventListener('mousedown', down); window.addEventListener('keydown', key);
    return () => { window.removeEventListener('mousedown', down); window.removeEventListener('keydown', key); };
  }, [onClose]);
  const keyOf = (v: Raw) => String(v);
  const label = (v: Raw) => (v === null || v === '' ? '(Empty)' : show(v));
  const shownVals = (list?.values ?? []).filter(v => !q || label(v.value).toLowerCase().includes(q.toLowerCase()));
  const isOn = (v: Raw) => !ticked || ticked.has(keyOf(v));
  const flip = (v: Raw) => setTicked(t => { const all = new Set(t ?? (list?.values ?? []).map(x => keyOf(x.value))); if (all.has(keyOf(v))) all.delete(keyOf(v)); else all.add(keyOf(v)); return all; });
  const parse = (t: string): Raw => (kind === 'text' ? t : t.trim() === '' ? null : (parseInput(t, dateOrder).value as Raw));
  const ops = OPS.filter(o => !o.kinds || o.kinds.includes(kind));
  const sel = OPS.find(o => o.op === op);
  const apply = () => {
    const out: BigCriterion[] = [];
    if (ticked && list) {
      const keep = list.values.filter(v => ticked.has(keyOf(v.value))).map(v => v.value);
      if (keep.length < list.values.length || list.more) out.push({ col: col.name, type: col.type, op: 'values', values: keep });
    }
    if (op) out.push({ col: col.name, type: col.type, op, value: op.startsWith('top') || op.startsWith('bottom') ? Number(v1) || 10 : parse(v1), value2: sel?.two ? parse(v2) : undefined });
    onApply(out);
  };
  const left = Math.max(8, Math.min(x, window.innerWidth - 280));
  const top = Math.max(8, Math.min(y, window.innerHeight - 440));
  return (
    <div ref={ref} role="dialog" aria-label={`Filter ${col.name}`} className="fixed z-[900] flex w-[268px] flex-col gap-2 rounded-lg border border-slate-200 bg-white p-2 text-xs text-slate-700 shadow-xl" style={{ left, top }}>
      <div className="flex gap-1">
        <button type="button" onClick={() => onSort(false)} className="flex flex-1 items-center gap-1 rounded px-2 py-1 hover:bg-slate-100"><ArrowUpAZ className="h-3.5 w-3.5" />{kind === 'text' ? 'A to Z' : 'Smallest first'}</button>
        <button type="button" onClick={() => onSort(true)} className="flex flex-1 items-center gap-1 rounded px-2 py-1 hover:bg-slate-100"><ArrowDownAZ className="h-3.5 w-3.5" />{kind === 'text' ? 'Z to A' : 'Largest first'}</button>
      </div>
      <div className="flex flex-col gap-1 border-t border-slate-100 pt-2">
        <select aria-label="Condition" value={op} onChange={e => setOp(e.target.value)} className="h-7 rounded border border-slate-300 px-1">
          <option value="">No condition</option>
          {ops.map(o => <option key={o.op} value={o.op}>{o.label}</option>)}
        </select>
        {op && !sel?.none && <input value={v1} onChange={e => setV1(e.target.value)} placeholder={op.startsWith('top') || op.startsWith('bottom') ? '10' : 'Value'} aria-label="Value" className="h-7 rounded border border-slate-300 px-2" />}
        {sel?.two && <input value={v2} onChange={e => setV2(e.target.value)} placeholder="and" aria-label="And" className="h-7 rounded border border-slate-300 px-2" />}
      </div>
      <div className="flex flex-col gap-1 border-t border-slate-100 pt-2">
        <input value={q} onChange={e => setQ(e.target.value)} placeholder="Search values" aria-label="Search values" className="h-7 rounded border border-slate-300 px-2" />
        <label className="flex items-center gap-1.5 px-1 font-medium"><input type="checkbox" checked={!ticked || (list?.values.every(v => ticked.has(keyOf(v.value))) ?? true)} onChange={e => setTicked(e.target.checked ? null : new Set())} />(Select all)</label>
        <div className="max-h-52 overflow-auto rounded border border-slate-100">
          {!list ? <div className="p-2 text-slate-400">Reading the values…</div> : shownVals.map(v => (
            <label key={keyOf(v.value)} className="flex items-center gap-1.5 px-2 py-0.5 hover:bg-slate-50">
              <input type="checkbox" checked={isOn(v.value)} onChange={() => flip(v.value)} />
              <span className="flex-1 truncate">{label(v.value)}</span><span className="text-slate-400 tabular-nums">{v.n.toLocaleString()}</span>
            </label>
          ))}
          {list?.more && <div className="p-2 text-slate-400">The 500 most common values are listed; use a condition for the rest.</div>}
        </div>
      </div>
      <div className="flex justify-end gap-1">
        {current.length > 0 && <Btn size="sm" onClick={() => onApply([])}>Clear</Btn>}
        <Btn size="sm" onClick={onClose}>Cancel</Btn>
        <Btn size="sm" variant="primary" onClick={apply}>OK</Btn>
      </div>
    </div>
  );
}
