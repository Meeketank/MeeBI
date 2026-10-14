// A big table on screen: the rows stay in DuckDB and only the window being
// looked at is fetched (a few hundred rows at a time), so scrolling through ten
// million rows costs the same as scrolling through a thousand. Opening a big
// file runs in DuckDB's own worker with progress, so the page keeps answering.

import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { ArrowDownAZ, ArrowUpAZ, ChevronDown, Copy, Download, Eraser, Filter, FilterX, HardDrive, Layers, Link2, Pencil, Plus, Search, Sigma, Trash2, X, Zap } from 'lucide-react';
import { useStore, renameFieldRefs } from '../../store/store';
import { useUi } from '../../store/ui';
import { Btn, ContextMenu, cx, type MenuItem } from '../common';
import { askConfirm, askText } from '../ask';
import type { AggregationDef, DateLevel, Raw, Table } from '../../engine/types';
import { newId, colToLetters } from '../../engine/address';
import { duckType } from '../../engine/bigQuery';
import { LEVEL_LABEL } from '../../engine/model';
import { formatValue } from '../../engine/format';
import { addSheet, createTable, createWorkbook } from '../../engine/workbook';
import { BIG_PREVIEW_ROWS, bigPage, bigCount, bigCsv, bigDistinct, formulaType, readyBig, type BigView } from '../../io/bigTables';
import { downloadBlob } from '../../io/exporter';
import { bigVersion, formulaToSql, stepCountSql, typeKind, type BigCriterion } from '../../engine/bigEdits';
import { parseInput } from '../../engine/values';
import { NOT_EDITABLE, changeBig, freeName, misfit, newRowId } from './bigActions';
import { SignatureHint, SuggestionList, useSuggestions, argNamesAt, type Suggestion } from '../grid/autocomplete';
import { CellError, type BigCellChange, type CellStyle } from '../../engine/types';
import { splitDelimited } from '../../io/pasteParser';
import { Matrix } from '../../engine/formula/evaluator';
import { isDateFormat } from '../../engine/format';
import type { BigSource } from '../../io/duck';
import { setBigBridge, type BigBridge, type FindOptions } from '../../store/bigBridge';
import { validationAt, checkValidation, errorStyleOf } from '../../engine/validation';
import { bigRules, bigRuleStats, bigCellFormat, bigFormulaText } from './bigCondFormat';
import { currencyFormat, defaultCurrencyCode } from '../../engine/currency';
import { insertChart } from '../grid/SheetCharts';
import { appShortcut } from '../grid/appKeys';
import { measure } from '../grid/autofit';
import type { BigEdit, CondFormat, CondOp } from '../../engine/types';
import { cfTruthy } from '../grid/condFormat';

const BASE_ROW_H = 24;
const PAGE = 256;
const MAX_PAGES = 48;
/** Browsers cap how tall an element can be, so very long tables scroll on a scaled track. */
const MAX_TRACK = 12_000_000;
/** Empty rows and columns past the data, as on a sheet: typing in one adds a row or a column. */
const SPARE_ROWS = 30;
const SPARE_COLS = 4;
/** The most rows a copy, paste, fill or clear of a block reads at once (whole columns have no limit). */
const BLOCK_ROWS = 200_000;

const qid = (s: string) => '"' + s.replace(/"/g, '""') + '"';
const tsvCell = (t: string) => (/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t);

const qText = (s: string) => '"' + s.replace(/"/g, '""') + '"';

/**
 * A formula typed into one cell of a big table, worked out as a sheet formula: this row's columns
 * ([Units], [@Units], Sales[@Units]) read the row's values, and whole columns such as
 * SUM(Sales[Revenue]) are worked out by DuckDB over every row.
 */
async function workOutCell(formula: string, table: Table, row: Raw[] | null): Promise<Raw | CellError> {
  const cols = table.big!.columns;
  const lit = (name: string): string | null => {
    const i = cols.findIndex(c => c.name.toLowerCase() === name.trim().toLowerCase());
    if (i < 0) return null;
    const v = row?.[i] ?? null;
    if (v === null) return typeKind(cols[i].type) === 'text' ? '""' : '0';
    return typeof v === 'number' ? `(${v})` : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : qText(String(v));
  };
  const tname = table.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // Sales[@Units] or [Units] / [@Units] alone; Sales[Units] is the whole column
  const own = new RegExp(String.raw`(^|[^A-Za-z0-9_.\]])(?:${tname}\[@|\[@?)(?:\[([^\]]+)\]|([^\[\]]+))\]`, 'gi');
  let missing = '';
  // swap this row's columns for their values, outside quoted text
  const text = formula.split('"').map((part, k) => {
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

export function BigTableView({ table }: { table: Table }) {
  const big = table.big!;
  const box = useRef<HTMLDivElement>(null);
  const editBox = useRef<HTMLInputElement>(null);
  const [view, setView] = useState({ top: 0, h: 600 });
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
  useEffect(() => { const up = () => { dragging.current = false; rowDrag.current = false; }; window.addEventListener('mouseup', up); return () => window.removeEventListener('mouseup', up); }, []);
  // typed: started by typing over the cell, so arrow keys finish it and move, as on a sheet
  const [editing, setEditingState] = useState<{ pos: number; col: number; text: string; caret: number; typed?: boolean } | null>(null);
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
    const ro = new ResizeObserver(() => setView(v => ({ ...v, h: el.clientHeight })));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  useEffect(() => { const t = setTimeout(() => setSearch(searchText.trim()), 350); return () => clearTimeout(t); }, [searchText]);

  useEffect(() => { if (editing) editBox.current?.focus(); }, [editing?.pos, editing?.col]); // eslint-disable-line react-hooks/exhaustive-deps

  // scaled scrolling: the track is at most MAX_TRACK pixels and maps onto every row
  // View → Zoom and the gridlines setting apply here as on a sheet
  const zoom = useUi(s => s.zoom);
  const ROW_H = Math.round(BASE_ROW_H * zoom);
  const zs: React.CSSProperties = zoom === 1 ? {} : { fontSize: Math.round(12 * zoom), lineHeight: `${ROW_H}px` };
  const HEAD_H = ROW_H * 2; // the column letters, then the field names (row 1 of the sheet)
  const fullH = span * ROW_H;
  const trackH = Math.min(fullH, MAX_TRACK);
  const visible = Math.ceil(Math.max(0, view.h - HEAD_H) / ROW_H) + 1;
  const maxFirst = Math.max(0, span - visible + 1);
  const first = trackH > view.h ? Math.min(maxFirst, Math.floor((view.top / Math.max(1, trackH - view.h)) * maxFirst)) : 0;

  const fetchPages = useCallback(() => {
    if (!open) return;
    const p1 = Math.floor(first / PAGE), p2 = Math.floor((first + visible) / PAGE);
    for (let p = p1; p <= p2; p++) {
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
          const far = [...pages.current.keys()].sort((a, b) => Math.abs(b - p1) - Math.abs(a - p1)).slice(0, pages.current.size - MAX_PAGES);
          for (const k of far) pages.current.delete(k);
        }
        bump(n => n + 1);
      }).catch(() => asked.current.delete(p));
    }
  }, [first, visible, open, table, version]); // eslint-disable-line react-hooks/exhaustive-deps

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
    const { queryFrame } = await import('../../io/duck');
    const widths: Record<number, number> = {};
    for (const k of cols) {
      const col = big.columns[k], c = qid(col.name), t = qid(big.view);
      const st = styleOf(k);
      const font = `${st?.i ? 'italic ' : ''}${st?.b ? 'bold ' : ''}${st?.fs ? Math.round(st.fs * 1.1) : 12}px ${st?.ff ? `"${st.ff}", ` : ''}"Inter Variable", Inter, system-ui, sans-serif`;
      let w = measure(col.name, 'bold 12px "Inter Variable", Inter, system-ui, sans-serif') + 44;
      try {
        const f = await queryFrame(`SELECT v FROM (SELECT ${c} AS v FROM ${t} WHERE ${c} IS NOT NULL ORDER BY length(CAST(${c} AS VARCHAR)) DESC LIMIT 40) UNION ALL SELECT max(${c}) FROM ${t} UNION ALL SELECT min(${c}) FROM ${t}`);
        for (const row of f.rows) if (row[0] !== null && row[0] !== undefined) w = Math.max(w, measure(show(row[0] as Raw, k), font) + 20);
      } catch { /* keep the heading's width */ }
      widths[table.c1 + k] = Math.min(800, Math.max(48, Math.ceil(w)));
    }
    useStore.getState().commit(cols.length > 1 ? 'AutoFit columns' : 'AutoFit column', wb => ({ ...wb, sheets: wb.sheets.map(sh => (sh.id === table.sheetId ? { ...sh, colWidths: { ...sh.colWidths, ...widths } } : sh)) }));
  };
  const startResize = (e: React.MouseEvent, j: number) => {
    e.preventDefault(); e.stopPropagation();
    const x0 = e.clientX, w0 = widths[j];
    let w = w0;
    const move = (ev: MouseEvent) => { w = Math.max(40, Math.round(w0 + ev.clientX - x0)); setDragW({ col: j, w }); };
    const up = () => {
      window.removeEventListener('mousemove', move); window.removeEventListener('mouseup', up);
      setDragW(null);
      if (w !== w0) useStore.getState().commit('Column width', wb => ({ ...wb, sheets: wb.sheets.map(sh => (sh.id === table.sheetId ? { ...sh, colWidths: { ...sh.colWidths, [table.c1 + j]: Math.round(w / zoom) } } : sh)) }));
    };
    window.addEventListener('mousemove', move); window.addEventListener('mouseup', up);
  };
  const numW = Math.max(56, String(span + table.headerRow + 2).length * 8 + 16);
  /** the sheet's row number of a record: the field names are the header row, records follow it */
  const sheetRow = (pos: number) => table.headerRow + 2 + pos;
  const rowAt = (pos: number) => { const pg = pages.current.get(Math.floor(pos / PAGE)); return pg ? { r: pg.rows[pos % PAGE] ?? null, rid: pg.rids[pos % PAGE] } : null; };
  const rows: { i: number; r: Raw[] | null }[] = [];
  for (let i = first; i < Math.min(span, first + visible); i++) rows.push({ i, r: i < total ? rowAt(i)?.r ?? null : null });
  // a column's look is kept on the table's sheet, so the Home tab's formats, fonts and colours apply here too
  const colStyles = useStore(s => s.wb.sheets.find(x => x.id === table.sheetId)?.colStyles);
  const styleOf = (c: number): CellStyle | undefined => colStyles?.[table.c1 + c];
  const show = (v: Raw, c: number) => {
    if (v === null) return '';
    const nf = styleOf(c)?.nf ?? formats.current[c];
    return typeof v === 'number' ? (nf ? formatValue(v, nf).text : String(Math.round(v * 1e6) / 1e6)) : String(v);
  };
  const cssOf = (c: number, st: CellStyle | undefined = styleOf(c)): React.CSSProperties => {
    if (!st) return {};
    const line = (x?: string) => (x ? `1px solid ${x}` : undefined);
    return {
      fontWeight: st.b ? 600 : undefined, fontStyle: st.i ? 'italic' : undefined,
      textDecoration: [(st.u || st.u2) && 'underline', st.s && 'line-through'].filter(Boolean).join(' ') || undefined, textDecorationStyle: st.u2 ? 'double' : undefined,
      color: st.fc, background: st.bg, textAlign: st.ha === 'center' ? 'center' : st.ha === 'right' ? 'right' : st.ha === 'left' ? 'left' : undefined,
      fontFamily: st.ff, fontSize: st.fs ? Math.min(st.fs, 16) : st.sup || st.sub ? 9 : undefined, verticalAlign: st.sup ? 'super' : st.sub ? 'sub' : undefined,
      paddingLeft: st.indent ? 8 + st.indent * 9 : undefined, whiteSpace: st.wrap ? 'normal' : undefined, lineHeight: st.wrap ? '11px' : undefined,
      borderTop: line(st.bd?.t), borderBottom: line(st.bd?.b), borderLeft: line(st.bd?.l), borderRight: line(st.bd?.r),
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
  const cellLook = (c: number, v: Raw, pos = 0, row: Raw[] | null = null): { css: React.CSSProperties; icon?: { glyph: string; color: string } } => {
    if (c >= big.columns.length) return { css: {} };
    const cf = rules.length ? bigCellFormat(table, rules, ruleStats, c, v, formulaHit(pos, c, row)) : null;
    if (!cf) return { css: cssOf(c) };
    const css = cssOf(c, cf.style ? { ...(styleOf(c) ?? {}), ...cf.style } : styleOf(c));
    if (cf.bar) css.background = `linear-gradient(90deg, ${cf.bar.color}99 ${Math.round(cf.bar.pct * 100)}%, transparent ${Math.round(cf.bar.pct * 100)}%)`;
    return { css, icon: cf.icon };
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
  const scrollTo = (pos: number) => {
    const el = box.current;
    if (!el || pos >= first && pos < first + visible - 1) return;
    const want = pos < first ? pos : pos - visible + 2;
    const top = maxFirst ? (Math.max(0, Math.min(maxFirst, want)) / maxFirst) * Math.max(0, trackH - view.h) : 0;
    el.scrollTop = top;
  };
  const go = (pos: number, col: number) => {
    const p = Math.max(0, Math.min(span - 1, pos)), c = Math.max(0, Math.min(nCols - 1, col));
    setSel({ pos: p, col: c }); setCorner(null); setRowSel(null); scrollTo(p);
  };
  // Shift+arrows and Shift+click grow the block from the active cell
  const extend = (pos: number, col: number) => {
    if (!sel) return go(pos, col);
    const p = Math.max(0, Math.min(span - 1, pos)), c = Math.max(0, Math.min(nCols - 1, col));
    setCorner({ pos: p, col: c }); setRowSel(null); scrollTo(p);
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
    if (!r && !blank) return;
    const t = text ?? (r && col < big.columns.length ? show(r[col] ?? null, col) : '');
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
    const { pos, col, text } = cur;
    setEditing(null);
    box.current?.focus();
    const newRow = pos >= total;
    const newCol = col >= big.columns.length;
    const at = newRow ? null : rowAt(pos);
    if (!newRow && !at?.r) return;
    if (move) go(pos + move, col);
    if ((newRow || newCol) && text.trim() === '') return;
    const toast = useStore.getState().toast;
    const formula = text.startsWith('=') && text.trim().length > 1;
    // a formula typed in the empty column next to the data works for every row, as a table's calculated column does
    if (formula && newCol && !newRow && !('error' in formulaToSql(text, big.columns.map(c => c.name)))) {
      await makeFormulaColumn(freeName(table, 'Column'), text);
      return;
    }
    let value: Raw;
    let parsedDate = false;
    if (formula) {
      const v = await workOutCell(text, table, at?.r ?? null);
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
    if (!newCol && invalid(value, col)) return;
    if (newRow) {
      const t = useStore.getState().wb.tables.find(x => x.id === table.id)!;
      const cols = t.big!.columns;
      await changeBig(table.id, { op: 'append', rid: newRowId(t), values: cols.map(x => (x.name === c.name ? value : null)), cols: cols.map(x => x.name), types: cols.map(x => x.type) }, 'Add a row');
      return;
    }
    const old = newCol ? null : at!.r![col] ?? null;
    if (!newCol && (value === old || show(value, col) === show(old, col) && typeKind(c.type) !== 'text')) return;
    await changeBig(table.id, { op: 'set', rid: at!.rid, col: c.name, type: c.type, value, old }, `Edit ${c.name}`);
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
    if (await changeBig(table.id, { op: 'delete', rids }, rids.length === 1 ? 'Delete a row' : `Delete ${rids.length} rows`)) { setRowSel(null); setSel(s => (s ? { ...s, pos: Math.min(s.pos, Math.max(0, total - rids.length - 1)) } : s)); }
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
    const formula = (await askText(`Formula for ${name}`, `=${example}`, 'Use column names in square brackets, with + - * / & and functions such as IF, ROUND, YEAR, MONTH, LEFT, UPPER. It is worked out for every row, and again for a row when you change a cell it reads.'))?.trim();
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
  const invalid = (v: Raw, j: number): boolean => {
    const st = useStore.getState();
    const sh = st.wb.sheets.find(x => x.id === table.sheetId);
    const r = table.headerRow + 1, c = table.c1 + j;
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
    valueAt: (k: number, j: number, old: Raw, all: Raw[][]) => Raw | CellError | undefined | Promise<Raw | CellError | undefined>) => {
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
          let v = await valueAt(k, j, old, all);
          if (v === undefined) continue;
          if (v instanceof CellError) { toast(`Row ${(r1 + k + 1).toLocaleString()} gives ${v.code}${v.detail ? `: ${v.detail}` : ''}`, 'error'); return; }
          if (typeKind(c.type) === 'text' && v !== null && typeof v !== 'string') v = String(v);
          const why = misfit(v, c);
          if (why) { toast(why, 'error'); return; }
          if (v !== old && invalid(v, j)) return;
          if (v !== old) cells.push({ rid: rids[k], col: c.name, type: c.type, value: v, old });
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
    if (wholeCols && !formula && total > BLOCK_ROWS) {
      for (let j = rect.c1; j <= c2; j++) {
        const c = big.columns[j], v = asValue(text, c);
        const why = misfit(v, c);
        if (why) { useStore.getState().toast(why, 'error'); return; }
        await changeBig(table.id, { op: 'fillColumn', col: c.name, type: c.type, value: v }, `Fill ${c.name}`);
      }
      return;
    }
    await changeBlock(rect.r1, rect.r2, rect.c1, rect.c2, 'Fill cells', async (k, j, _old, all) => (formula ? workOutCell(text, table, all[k]) : asValue(text, big.columns[j])));
  };
  const clearBlock = async () => {
    if (!rect || !canEdit) return;
    const c2 = Math.min(rect.c2, big.columns.length - 1);
    if (wholeCols && total > BLOCK_ROWS) {
      for (let j = rect.c1; j <= c2; j++) { const c = big.columns[j]; await changeBig(table.id, { op: 'fillColumn', col: c.name, type: c.type, value: null }, `Clear ${c.name}`); }
      return;
    }
    await changeBlock(rect.r1, rect.r2, rect.c1, rect.c2, multi ? 'Clear cells' : `Clear ${big.columns[rect.c1]?.name ?? ''}`, () => null);
  };
  /** Ctrl+D copies the block's top row down it; Ctrl+R copies its left column across. */
  const fillFrom = (down: boolean) => {
    if (!rect || !canEdit) return;
    if (down) void changeBlock(rect.r1, rect.r2, rect.c1, rect.c2, 'Fill down', (k, j, _o, all) => (k === 0 ? undefined : all[0][j] ?? null));
    else void changeBlock(rect.r1, rect.r2, rect.c1, rect.c2, 'Fill right', (k, j, _o, all) => (j === rect.c1 ? undefined : all[k][rect.c1] ?? null));
  };
  const blockTsv = async (): Promise<string | null> => {
    if (rowSel) {
      const lo = Math.min(rowSel.a, rowSel.b), hi = Math.min(Math.max(rowSel.a, rowSel.b), total - 1);
      if (tooMany(hi - lo + 1)) return null;
      const { rows: all } = await rowsIn(lo, hi);
      return [big.columns.map(c => c.name).join('\t'), ...all.map(r => r.map((v, c) => tsvCell(show(v, c))).join('\t'))].join('\n');
    }
    if (!rect) return null;
    const r2 = Math.min(rect.r2, total - 1), c2 = Math.min(rect.c2, big.columns.length - 1);
    if (r2 < rect.r1 || c2 < rect.c1) return '';
    if (tooMany(r2 - rect.r1 + 1)) return null;
    const { rows: all } = await rowsIn(rect.r1, r2);
    return all.map(r => r.slice(rect.c1, c2 + 1).map((v, k) => tsvCell(show(v, rect.c1 + k))).join('\t')).join('\n');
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
      for (let p = rect.r1; p <= r2; p++) lines.push(rowAt(p)!.r!.slice(rect.c1, c2 + 1).map((v, k) => tsvCell(show(v, rect.c1 + k))).join('\t'));
      e.clipboardData.setData('text/plain', lines.join('\n'));
      done(lines.join('\n'));
      return;
    }
    void blockTsv().then(async tsv => { if (tsv === null) return; await navigator.clipboard?.writeText(tsv); done(tsv); })
      .catch(err => useStore.getState().toast(`Couldn't copy: ${(err as Error).message}`, 'error'));
  };
  /** Paste a block of text at the active cell: past the last row it adds rows, past the last column it adds columns. */
  const pasteText = async (text: string) => {
    if (!rect || !canEdit) { if (open && !big.inMemory) useStore.getState().toast(NOT_EDITABLE(big.fileName), 'error'); return; }
    const grid = splitDelimited(text.replace(/\r\n?/g, '\n').replace(/\n$/, ''), '\t');
    if (!grid.length) return;
    // one value pasted into a block fills the block, as on a sheet
    if (grid.length === 1 && grid[0].length === 1 && multi) return fillBlock(grid[0][0]);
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
      const bad = (v: Raw, j: number) => { const why = misfit(v, cols[j]); if (why) toast(why, 'error'); return !!why || (j < big.columns.length && invalid(v, j)); };
      const inRows = Math.max(0, Math.min(h, total - r0));
      if (inRows) {
        const { rows: all, rids } = await rowsIn(r0, r0 + inRows - 1);
        const cells: BigCellChange[] = [];
        for (let k = 0; k < all.length; k++) {
          for (let x = 0; x < (grid[k]?.length ?? 0); x++) {
            const j = c0 + x, v = valueOf(grid[k][x], j), old = all[k][j] ?? null;
            if (bad(v, j)) return;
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
          for (let x = 0; x < grid[k].length; x++) { const j = c0 + x, v = valueOf(grid[k][x], j); if (bad(v, j)) return; row[j] = v; }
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
  // while a formula is being typed, clicking a cell puts it into the formula, as on a sheet
  const pointing = () => {
    const e = editingRef.current;
    return !!e && e.text.startsWith('=') && /[=(,+\-*/&^<>:;\s]$/.test(e.text.slice(0, e.caret));
  };
  const insertRef = (ref: string) => {
    const e = editingRef.current!;
    const text = e.text.slice(0, e.caret) + ref + e.text.slice(e.caret);
    setEditing({ ...e, text, caret: e.caret + ref.length });
    caretTo.current = e.caret + ref.length;
    requestAnimationFrame(() => editBox.current?.focus());
  };
  // the column reference the arrow keys last put into a formula, replaced as they move on
  const pointSpan = useRef<{ start: number; end: number; col: number; whole: boolean } | null>(null);
  const colRef = (j: number) => { const n = big.columns[j]?.name ?? ''; return /[^A-Za-z0-9_ ]/.test(n) ? `[${n}]` : n; };

  // the Home tab works on the selected columns: their formats, fonts and colours apply to every row
  useEffect(() => {
    if (!rect || rect.c1 >= big.columns.length) return;
    useStore.getState().select(table.sheetId, { r: 0, c: table.c1 + rect.c1 }, { r: 1_048_575, c: table.c1 + Math.min(rect.c2, big.columns.length - 1) });
  }, [rect?.c1, rect?.c2, table.sheetId, table.c1, big.columns.length]); // eslint-disable-line react-hooks/exhaustive-deps

  // the sum, average and count of the block, as on a sheet's status bar
  const [blockStats, setBlockStats] = useState<{ count: number; nums: number; sum: number } | null>(null);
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
        if (wholeCols) {
          const { queryFrame } = await import('../../io/duck');
          const parts = cols.flatMap(c => [`COUNT(NULLIF(CAST(${qid(c.name)} AS VARCHAR), ''))`, typeKind(c.type) === 'number' ? `COUNT(${qid(c.name)})` : '0', typeKind(c.type) === 'number' ? `COALESCE(SUM(${qid(c.name)}), 0)` : '0']);
          const f = await queryFrame(`SELECT ${parts.join(', ')} FROM ${qid(big.view)}`);
          const r = (f.rows[0] ?? []).map(v => Number(v ?? 0));
          let count = 0, nums = 0, sum = 0;
          for (let k = 0; k < cols.length; k++) { count += r[k * 3]; nums += r[k * 3 + 1]; sum += r[k * 3 + 2]; }
          if (live) setBlockStats({ count, nums, sum });
          return;
        }
        if (r2 - rect.r1 + 1 > BLOCK_ROWS) return;
        const { rows: all } = await rowsIn(rect.r1, r2);
        let count = 0, nums = 0, sum = 0;
        for (const r of all) for (let j = rect.c1; j <= c2; j++) { const v = r[j]; if (v !== null && v !== '' && v !== undefined) count++; if (typeof v === 'number') { nums++; sum += v; } }
        if (live) setBlockStats({ count, nums, sum });
      } catch { /* the bar just stays empty */ }
    }, 200);
    return () => { live = false; clearTimeout(t); };
  }, [rectKey]); // eslint-disable-line react-hooks/exhaustive-deps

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
    if (mod && e.altKey && k === 'v') { e.preventDefault(); void pasteIn(); return; }
    if (mod && e.shiftKey && k === 'l') { e.preventDefault(); toggleFilter(); return; }
    if (mod && !e.shiftKey && k === 'g') { e.preventDefault(); useUi.getState().open('goTo'); return; }
    if (mod && !e.shiftKey && k === 'h') { e.preventDefault(); tools.current!.openFind(true); return; }
    if (mod && !e.shiftKey && k === 'e') { e.preventDefault(); st.flashFill(table.sheetId, 0, 0); return; }
    if (mod && !e.shiftKey && k === 'k') { e.preventDefault(); st.toast('Links go on a sheet cell; a big table keeps its rows as data.', 'info'); return; }
    if (mod && (k === '9' || k === '0') && !e.shiftKey) { e.preventDefault(); if (k === '9') st.hideRows([], true); else if (rect) st.hideCols(Array.from({ length: Math.min(rect.c2, big.columns.length - 1) - rect.c1 + 1 }, (_, i) => table.c1 + rect.c1 + i), true); return; }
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
    if (mod && k === 'd') { e.preventDefault(); fillFrom(true); return; }
    if (mod && k === 'r') { e.preventDefault(); fillFrom(false); return; }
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
    if (mod && e.key === '-') { e.preventDefault(); if (rowSel) void deleteRows(rowSel.a, rowSel.b); else if (rect && !wholeCols) void deleteRows(rect.r1, Math.min(rect.r2, total - 1)); return; }
    if (mod && (e.key === '+' || e.key === '=')) { e.preventDefault(); if (wholeCols) void addColumn('VARCHAR'); else void addRow(); return; }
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
      const p = jumpTo && dr ? (dr > 0 ? (from.pos >= total - 1 ? span - 1 : total - 1) : (from.pos > total ? total - 1 : 0)) : from.pos + dr;
      const c = jumpTo && dc ? (dc > 0 ? (from.col >= big.columns.length - 1 ? nCols - 1 : big.columns.length - 1) : (from.col > big.columns.length ? big.columns.length - 1 : 0)) : from.col + dc;
      if (ext) extend(p, c); else go(p, c);
      return;
    }
    if (e.key === 'Tab') { e.preventDefault(); if (multi) moveInBlock(0, e.shiftKey ? -1 : 1); else go(sel.pos, sel.col + (e.shiftKey ? -1 : 1)); return; }
    // Enter moves down (within a selected block, as on a sheet); F2 edits
    if (e.key === 'Enter') { e.preventDefault(); if (multi) moveInBlock(e.shiftKey ? -1 : 1, 0); else go(sel.pos + (e.shiftKey ? -1 : 1), sel.col); return; }
    if (e.key === ' ' && mod && e.shiftKey) { e.preventDefault(); selectData(); return; }
    if (e.key === ' ' && mod) { e.preventDefault(); selectColumns(rect!.c1, rect!.c2); return; }
    if (e.key === ' ' && e.shiftKey) { e.preventDefault(); setRowSel({ a: rect!.r1, b: rect!.r2 }); setCorner(null); return; }
    if (e.key === 'Home') { e.preventDefault(); if (e.shiftKey || km.extend) extend(mod ? 0 : (corner ?? sel).pos, 0); else go(mod ? 0 : sel.pos, 0); return; }
    if (e.key === 'End') { e.preventDefault(); if (e.shiftKey) extend(mod ? total - 1 : (corner ?? sel).pos, big.columns.length - 1); else go(mod ? total - 1 : sel.pos, big.columns.length - 1); return; }
    if (e.key === 'F2') { e.preventDefault(); startEdit(sel.pos, sel.col, undefined, false); return; }
    if (e.key === 'Delete') { e.preventDefault(); if (rowSel) void deleteRows(rowSel.a, rowSel.b); else if (canEdit) void clearBlock(); return; }
    // Backspace empties the cell and starts typing in it, as on a sheet
    if (e.key === 'Backspace') { e.preventDefault(); if (rowSel) void deleteRows(rowSel.a, rowSel.b); else if (multi) void clearBlock(); else startEdit(sel.pos, sel.col, ''); return; }
    if (e.key === 'ContextMenu' || (e.key === 'F10' && e.shiftKey)) {
      e.preventDefault();
      const el = box.current?.querySelector('[data-active="1"]') as HTMLElement | null;
      const r = el?.getBoundingClientRect() ?? box.current!.getBoundingClientRect();
      cellMenu({ preventDefault() {}, clientX: r.left + 8, clientY: r.bottom } as unknown as React.MouseEvent, sel.pos, sel.col);
      return;
    }
    if (e.key === 'Escape') { setRowSel(null); setCorner(null); return; }
    if (e.key.length === 1 && !mod && !e.altKey) { e.preventDefault(); startEdit(sel.pos, sel.col, e.key); }
  };
  /** The active cell moves through the block (Enter, Tab), wrapping as on a sheet. */
  const moveInBlock = (dr: number, dc: number) => {
    if (!rect || !sel) return;
    let { pos, col } = sel;
    pos += dr; col += dc;
    if (dr) {
      if (pos > rect.r2) { pos = rect.r1; col = col + 1 > rect.c2 ? rect.c1 : col + 1; }
      if (pos < rect.r1) { pos = rect.r2; col = col - 1 < rect.c1 ? rect.c2 : col - 1; }
    } else {
      if (col > rect.c2) { col = rect.c1; pos = pos + 1 > rect.r2 ? rect.r1 : pos + 1; }
      if (col < rect.c1) { col = rect.c2; pos = pos - 1 < rect.r1 ? rect.r2 : pos - 1; }
    }
    setFixed(rect);
    setSel({ pos, col });
    scrollTo(pos);
  };
  /** Ctrl+' : the value from the cell above, ready to change. */
  const copyAbove = () => {
    if (!sel || sel.pos === 0 || sel.col >= big.columns.length) return;
    const r = rowAt(sel.pos - 1)?.r;
    if (r) startEdit(sel.pos, sel.col, show(r[sel.col] ?? null, sel.col));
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
  /** Go to the cell the store has selected (Go To, a match found elsewhere). */
  const reveal = () => {
    const st = useStore.getState();
    if (st.activeSheetId !== table.sheetId) return;
    const rg = st.selectedRange(table.sheetId);
    const col = Math.max(0, Math.min(nCols - 1, rg.c1 - table.c1));
    const pos = rg.r1 - table.headerRow - 1;
    if (rg.r2 - rg.r1 > 1000 && pos <= 0) { selectColumns(col, Math.max(col, Math.min(big.columns.length - 1, rg.c2 - table.c1))); return; }
    go(Math.max(0, pos), col);
    box.current?.focus();
  };
  const tools = useRef<BigBridge | null>(null);
  tools.current = {
    sheetId: table.sheetId,
    sort: keys => {
      const ks = keys.map(k => ({ col: big.columns[k.col - table.c1]?.name, desc: !k.asc })).filter((k): k is { col: string; desc: boolean } => !!k.col);
      setSorts(ks);
      if (ks.length) useStore.getState().toast(`Sorted ${total.toLocaleString()} rows by ${ks.map(k => k.col).join(', then ')}.`, 'success');
    },
    toggleFilter,
    insertRows: () => { if (canEdit) { void addRow(); useStore.getState().toast('New rows of a big table go at the end. Sort it to put them in order.', 'info'); } },
    deleteRows: () => { if (!canEdit) return; if (rowSel) void deleteRows(rowSel.a, rowSel.b); else if (rect && rect.r1 < total) void deleteRows(rect.r1, Math.min(rect.r2, total - 1)); },
    insertCols: () => { if (canEdit) void addColumn('VARCHAR'); },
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
    };
    setBigBridge(b);
    const sum = (e: Event) => { if (useStore.getState().activeSheetId === table.sheetId) tools.current!.autoSum((e as CustomEvent<string | undefined>).detail); };
    const rev = () => tools.current!.reveal();
    const back = () => { if (useStore.getState().activeSheetId === table.sheetId) box.current?.focus(); };
    window.addEventListener('meebi:autosum', sum);
    window.addEventListener('meebi:reveal', rev);
    window.addEventListener('meebi:focus-grid', back);
    return () => { setBigBridge(null, b); window.removeEventListener('meebi:autosum', sum); window.removeEventListener('meebi:reveal', rev); window.removeEventListener('meebi:focus-grid', back); };
  }, [table.sheetId]);

  const cellDown = (e: React.MouseEvent, pos: number, col: number) => {
    if (e.button !== 0) return;
    if (pointing()) {
      e.preventDefault();
      const cur = editingRef.current!;
      if (col < big.columns.length) insertRef(pos === cur.pos ? `[${colRef(col)}]` : `${table.name}[${colRef(col)}]`);
      return;
    }
    if (editingRef.current) void commitEdit(0);
    setRowSel(null);
    if (e.shiftKey && sel) { setCorner({ pos, col }); return; }
    setSel({ pos, col }); setCorner(null);
    dragging.current = true;
  };
  const cellEnter = (pos: number, col: number) => { if (dragging.current && sel) setCorner(c => (c?.pos === pos && c.col === col ? c : { pos, col })); };

  const cellMenu = (ev: React.MouseEvent, pos: number, col: number) => {
    ev.preventDefault();
    if (pos >= total || col >= big.columns.length) { setSel({ pos, col }); setCorner(null); setRowSel(null); return; }
    const inRows = rowSel && pos >= Math.min(rowSel.a, rowSel.b) && pos <= Math.max(rowSel.a, rowSel.b);
    if (!inRows && !inRect(pos, col)) { setSel({ pos, col }); setCorner(null); setRowSel(null); }
    const block = !inRows && inRect(pos, col) && multi;
    const v = rowAt(pos)?.r?.[col] ?? null;
    const c = big.columns[col];
    const n = inRows ? Math.abs(rowSel!.b - rowSel!.a) + 1 : 1;
    const clip = (fn: string) => { document.execCommand(fn); };
    setMenu({ x: ev.clientX, y: ev.clientY, items: [
      { label: 'Copy', icon: <Copy className="h-4 w-4" />, shortcut: 'Ctrl+C', onClick: () => { box.current?.focus(); clip('copy'); } },
      { label: 'Paste', shortcut: 'Ctrl+V', disabled: !canEdit, onClick: () => void navigator.clipboard?.readText().then(t => { if (t) void pasteText(t); }, () => useStore.getState().toast('Press Ctrl+V to paste here.', 'info')) },
      { divider: true },
      { label: 'Edit cell', icon: <Pencil className="h-4 w-4" />, shortcut: 'F2', disabled: !canEdit || !!inRows, onClick: () => startEdit(pos, col) },
      { label: block ? 'Clear these cells' : 'Clear cell', icon: <Eraser className="h-4 w-4" />, shortcut: 'Del', disabled: !canEdit || !!inRows || (!block && v === null), onClick: () => void clearBlock() },
      ...(block ? [
        { label: 'Fill down', shortcut: 'Ctrl+D', disabled: !canEdit, onClick: () => fillFrom(true) },
        { label: 'Fill right', shortcut: 'Ctrl+R', disabled: !canEdit, onClick: () => fillFrom(false) },
      ] : []),
      { label: 'Add a row at the end', icon: <Plus className="h-4 w-4" />, disabled: !canEdit, onClick: () => void addRow() },
      { label: n > 1 ? `Delete ${n.toLocaleString()} rows` : 'Delete this row', icon: <Trash2 className="h-4 w-4" />, danger: true, disabled: !canEdit, onClick: () => void (inRows ? deleteRows(rowSel!.a, rowSel!.b) : block ? deleteRows(rect!.r1, Math.min(rect!.r2, total - 1)) : deleteRows(pos, pos)) },
      { divider: true },
      { label: `Show only ${c.name} = ${v === null ? '(empty)' : show(v, col).slice(0, 30)}`, icon: <Filter className="h-4 w-4" />, onClick: () => { setFilter({ col: c.name, type: c.type, value: v }); setSel(null); setCorner(null); } },
      { label: `Delete every row where ${c.name} = ${v === null ? '(empty)' : show(v, col).slice(0, 24)}`, icon: <Trash2 className="h-4 w-4" />, danger: true, disabled: !canEdit, onClick: () => void deleteWhere(col, v) },
    ] });
  };
  const headMenu = (ev: React.MouseEvent, col: number) => {
    ev.preventDefault();
    ev.stopPropagation();
    const c = big.columns[col];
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
    ] });
  };
  // a heading click selects the column (Shift or a drag: several), as on a sheet; while typing a formula it puts the column in
  const headDown = (e: React.MouseEvent, col: number) => {
    if (e.button !== 0) return;
    if (pointing()) { e.preventDefault(); insertRef(`${table.name}[${colRef(col)}]`); return; }
    if (editingRef.current) void commitEdit(0);
    if (e.shiftKey && rect) selectColumns(Math.min(rect.c1, col), Math.max(rect.c2, col));
    else selectColumns(col, col);
    dragging.current = true;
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
        <Btn size="sm" onClick={() => void download()} title={filter || sort ? 'Download the rows as shown (filtered and sorted) as a CSV file' : 'Download every row, with your changes, as a CSV file'}><Download className="h-3.5 w-3.5" />CSV</Btn>
        <Btn size="sm" onClick={() => setAggOpen(o => !o)} title="Pre-aggregated copies of this table that visuals use automatically when their grain allows"><Layers className="h-3.5 w-3.5" />Summary tables{aggCount ? ` (${aggCount})` : ''}</Btn>
        {open === false && <Btn onClick={() => void reconnect()}><Link2 className="h-3.5 w-3.5" />Open {big.fileName} again to show the rows</Btn>}
      </div>
      {aggOpen && <AggregationsPanel table={table} onClose={() => setAggOpen(false)} />}
      <div ref={box} tabIndex={0} data-big-grid="1" onKeyDown={onKey} onCopy={e => onCopy(e, false)} onCut={e => onCopy(e, true)} onPaste={onPaste} aria-label={`${table.name}: ${total.toLocaleString()} rows. Arrow keys move, Enter edits, right-click for more.`}
        className="relative min-h-0 flex-1 overflow-auto focus:outline-none" onScroll={e => { const t = e.currentTarget.scrollTop; setView(v => (v.top === t ? v : { ...v, top: t })); }}>
        <div style={{ height: trackH + HEAD_H, width: numW + widths.slice(0, nCols).reduce((a, b) => a + b, 0) }} className="relative">
          <div className="sticky top-0 z-10 text-xs font-semibold text-slate-700" style={{ height: HEAD_H }}>
          <div className="flex border-b border-slate-300 bg-slate-100" style={{ height: ROW_H, ...zs }}>
            <div role="button" aria-label="Select everything" title="Select everything (Ctrl+A)" onMouseDown={e => { e.preventDefault(); selectAll(); box.current?.focus(); }}
              className="sticky left-0 z-[13] shrink-0 cursor-pointer bg-slate-100 border-r border-slate-300 hover:bg-slate-200" style={{ width: numW, ...zs }} />
            {big.columns.map((c, j) => (
              <div key={`L${c.name}`} data-col-letter={colToLetters(table.c1 + j)} title={`Column ${colToLetters(table.c1 + j)}. Click to select it, right-click for more, drag the edge to resize, double-click the edge to fit.`} onContextMenu={e => headMenu(e, j)}
                onMouseDown={e => headDown(e, j)} onMouseEnter={() => headEnter(j)}
                className={cx('relative flex shrink-0 cursor-pointer select-none items-center justify-center border-r border-slate-300 hover:bg-slate-200', rect && j >= rect.c1 && j <= rect.c2 && (wholeCols ? 'bg-blue-200 text-blue-900' : 'bg-blue-100/70'))} style={{ ...stick(j, true), width: widths[j], ...zs, display: hiddenCol(j) ? 'none' : undefined }}>
                {colToLetters(table.c1 + j)}
                <span role="separator" aria-label={`Resize column ${colToLetters(table.c1 + j)}`} title="Drag to resize, double-click to fit the longest value" onMouseDown={e => startResize(e, j)} onClick={e => e.stopPropagation()} onDoubleClick={e => { e.stopPropagation(); void autofit(j); }}
                  className="absolute right-0 top-0 h-full w-1.5 cursor-col-resize hover:bg-blue-400" />
              </div>
            ))}
            {Array.from({ length: spareC }, (_, k) => (
              <div key={`LS${k}`} onMouseDown={e => { if (e.button === 0) { e.preventDefault(); selectColumns(big.columns.length + k, big.columns.length + k); box.current?.focus(); } }} className={cx('flex shrink-0 cursor-pointer select-none items-center justify-center border-r border-slate-300 hover:bg-slate-200', sel?.col === big.columns.length + k && 'bg-blue-100/70')} style={{ width: widths[big.columns.length + k], ...zs }}>{colToLetters(table.c1 + big.columns.length + k)}</div>
            ))}
          </div>
          <div className="flex border-b border-slate-300 bg-slate-100" style={{ height: ROW_H, ...zs }}>
            <div className="sticky left-0 z-[13] shrink-0 border-r border-slate-300 bg-slate-100 pr-2 text-right font-normal leading-6 tabular-nums text-slate-400" style={{ width: numW, ...zs }}>{(table.headerRow + 1).toLocaleString()}</div>
            {big.columns.map((c, j) => (
              <div key={c.name} title={`${c.name} (${c.type.toLowerCase()}). Click to select the column; right-click or ▾ to sort, filter, rename or delete.`} onContextMenu={e => headMenu(e, j)}
                onMouseDown={e => headDown(e, j)} onMouseEnter={() => headEnter(j)}
                className={cx('group relative flex shrink-0 cursor-pointer select-none items-center gap-1 truncate border-r border-slate-200 px-2 leading-6 hover:bg-slate-200', rect && j >= rect.c1 && j <= rect.c2 && (wholeCols ? 'bg-blue-200 text-blue-900' : 'bg-blue-100/70'))} style={{ ...stick(j, true), width: widths[j], ...zs, display: hiddenCol(j) ? 'none' : undefined }}>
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
                <span role="separator" aria-label={`Resize ${c.name}`} title="Drag to resize" onMouseDown={e => startResize(e, j)} onClick={e => e.stopPropagation()} onDoubleClick={e => { e.stopPropagation(); void autofit(j); }}
                  className="absolute right-0 top-0 h-full w-1.5 cursor-col-resize hover:bg-blue-400" />
              </div>
            ))}
            {Array.from({ length: spareC }, (_, k) => (
              <div key={`spare${k}`} title="Type in this column to add it to the table" onMouseDown={e => { if (e.button === 0) { e.preventDefault(); selectColumns(big.columns.length + k, big.columns.length + k); box.current?.focus(); } }} className={cx('shrink-0 border-r border-slate-200 px-2 leading-6 font-normal text-slate-400', sel?.col === big.columns.length + k && 'bg-blue-100/70')} style={{ width: widths[big.columns.length + k] }} />
            ))}
          </div>
          </div>
          <div className="absolute left-0" style={{ top: HEAD_H + view.top }}>
            {rows.map(({ i, r }) => (
              <div key={i} className={cx('flex border-b border-slate-100 text-xs', inRowSel(i) && 'bg-blue-50')} style={{ height: ROW_H, ...zs, ...(noGrid ? { borderColor: 'transparent' } : {}) }}>
                <div onMouseDown={e => { if (e.button === 0) { rowHeadClick(e, i); rowDrag.current = true; } }} onMouseEnter={() => { if (rowDrag.current) setRowSel(rs => (rs ? { ...rs, b: i } : rs)); }} onContextMenu={e => cellMenu(e, i, sel?.col ?? 0)}
                  className={cx('sticky left-0 z-[2] shrink-0 cursor-pointer border-r border-slate-200 pr-2 text-right leading-6 tabular-nums hover:bg-slate-200', inRowSel(i) || sel?.pos === i ? 'bg-blue-100 text-blue-800' : 'bg-slate-50 text-slate-400')} style={{ width: numW, ...zs }}>{sheetRow(i).toLocaleString()}</div>
                {widths.slice(0, nCols).map((_, c) => {
                  const v = r ? r[c] ?? null : null;
                  const spare = i >= total || c >= big.columns.length;
                  const here = sel?.pos === i && sel.col === c;
                  if (editing && editing.pos === i && editing.col === c) {
                    return (
                      <div key={c} className="relative shrink-0" style={{ width: widths[c], height: ROW_H }}>
                        <input ref={editBox} value={editing.text} aria-label={`Edit ${big.columns[c]?.name ?? 'a new column'}`} autoComplete="off" spellCheck={false}
                          onChange={e => { if (!editingRef.current) return; pointSpan.current = null; setEditing({ ...editingRef.current, text: e.target.value, caret: e.target.selectionStart ?? e.target.value.length }); setAcIdx(0); setAcOff(false); }}
                          onSelect={e => { const cur = editingRef.current, k = e.currentTarget.selectionStart ?? 0; if (cur && k !== cur.caret) setEditing({ ...cur, caret: k }); }}
                          onBlur={() => void commitEdit(0)}
                          onKeyDown={e => {
                            if (showAc) {
                              if (e.key === 'ArrowDown') { e.preventDefault(); setAcIdx(k => (k + 1) % ac.items.length); return; }
                              if (e.key === 'ArrowUp') { e.preventDefault(); setAcIdx(k => (k - 1 + ac.items.length) % ac.items.length); return; }
                              if (e.key === 'Tab' || e.key === 'Enter') { e.preventDefault(); accept(ac.items[Math.min(acIdx, ac.items.length - 1)]); return; }
                              if (e.key === 'Escape') { e.preventDefault(); setAcOff(true); return; }
                            }
                            // Ctrl+Enter puts what was typed into every selected cell
                            if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && multi) { e.preventDefault(); const t = editing.text; editingRef.current = null; setEditing(null); box.current?.focus(); void fillBlock(t); return; }
                            if (e.key === 'Enter') { e.preventDefault(); void commitEdit(e.shiftKey ? -1 : 1); return; }
                            // typed over the cell: an arrow finishes it and moves on, as on a sheet
                            const arrow: Record<string, [number, number]> = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
                            const ctl = e.ctrlKey || e.metaKey;
                            if (ctl && e.shiftKey && e.key.toLowerCase() === 'a') {
                              // fill in the function's argument names, as Excel does
                              e.preventDefault();
                              const el = e.currentTarget, at = el.selectionStart ?? editing.text.length, add = argNamesAt(editing.text, at);
                              if (add) { const text = editing.text.slice(0, at) + add + editing.text.slice(el.selectionEnd ?? at); setEditing({ ...editing, text, caret: at + add.length }); caretTo.current = at + add.length; }
                              return;
                            }
                            if (ctl && e.key === 'Delete') { e.preventDefault(); const at = e.currentTarget.selectionStart ?? 0; setEditing({ ...editing, text: editing.text.slice(0, at), caret: at }); return; }
                            if (arrow[e.key] && editing.typed && editing.text.startsWith('=')) {
                              // pointing with the arrows: Left and Right pick this row's value of a column, Up and Down
                              // (or Ctrl+Shift) the whole column; the next arrow moves the reference along
                              const cur = editingRef.current!;
                              const ps = pointSpan.current && pointSpan.current.end === cur.caret ? pointSpan.current : null;
                              if (ps || pointing()) {
                                e.preventDefault();
                                const [dr, dc] = arrow[e.key];
                                const col = Math.max(0, Math.min(big.columns.length - 1, (ps ? ps.col : c) + dc));
                                const whole = dr !== 0 || ctl || !!ps?.whole;
                                const ref = whole ? `${table.name}[${colRef(col)}]` : `[${colRef(col)}]`;
                                const start = ps ? ps.start : cur.caret, end = ps ? ps.end : cur.caret;
                                setEditing({ ...cur, text: cur.text.slice(0, start) + ref + cur.text.slice(end), caret: start + ref.length });
                                caretTo.current = start + ref.length;
                                pointSpan.current = { start, end: start + ref.length, col, whole };
                                return;
                              }
                            }
                            // with Ctrl or Shift held, Left and Right move or select through the text
                            if ((e.key === 'ArrowLeft' || e.key === 'ArrowRight') && (ctl || e.shiftKey)) return;
                            if (arrow[e.key] && editing.typed && !pointing()) { e.preventDefault(); const [dr, dc] = arrow[e.key]; void commitEdit(0).then(() => go(i + dr, c + dc)); return; }
                            else if (e.key === 'Tab') { e.preventDefault(); void commitEdit(0).then(() => go(i, c + (e.shiftKey ? -1 : 1))); }
                            else if (e.key === 'Escape') { e.preventDefault(); setEditing(null); box.current?.focus(); }
                          }}
                          className="h-full w-full border-2 border-blue-500 px-1.5 text-xs leading-5 outline-none" />
                        {editing.text.startsWith('=') && (
                          <div className={cx('absolute left-0 z-30 flex flex-col gap-1', i - first > visible / 2 ? 'bottom-full mb-1' : 'top-full mt-1')}>
                            {showAc ? <SuggestionList items={ac.items} active={Math.min(acIdx, ac.items.length - 1)} onPick={accept} /> : <SignatureHint text={editing.text} caret={editing.caret} />}
                          </div>
                        )}
                      </div>
                    );
                  }
                  const look = r && !spare ? cellLook(c, v, i, r) : { css: {} as React.CSSProperties };
                  return (
                    <div key={c} data-active={here ? '1' : undefined} onMouseDown={e => cellDown(e, i, c)} onMouseEnter={() => cellEnter(i, c)} onDoubleClick={() => startEdit(i, c)} onContextMenu={e => cellMenu(e, i, c)}
                      className={cx('shrink-0 cursor-cell select-none truncate border-r border-slate-100 px-2 leading-6', multi && inRect(i, c) && !here && 'bg-blue-100/60', typeof v === 'number' && 'text-right tabular-nums', !r && 'text-slate-300', here && 'outline outline-2 -outline-offset-2 outline-blue-500')} style={{ ...stick(c), width: widths[c], ...zs, ...(noGrid ? { borderRightColor: 'transparent' } : {}), ...look.css, display: hiddenCol(c) ? 'none' : undefined }}>
                      {look.icon && <span className="mr-1" style={{ color: look.icon.color }}>{look.icon.glyph}</span>}
                      {r && c < big.columns.length ? show(v, c) : spare || open === false ? '' : '...'}
                    </div>
                  );
                })}
              </div>
            ))}
          </div>
          {open && total === 0 && <div className="absolute left-0 right-0 text-center text-sm text-slate-500" style={{ top: HEAD_H + ROW_H * 2 }}>{narrowed ? 'No rows match.' : 'This table has no rows.'}</div>}
        </div>
      </div>
      <div className="flex items-center gap-3 border-t border-slate-200 bg-slate-50 px-3 py-1 text-[11px] text-slate-500">
        <span>{sel ? `Row ${sheetRow(sel.pos).toLocaleString()} (record ${(sel.pos + 1).toLocaleString()} of ${total.toLocaleString()}) · ${big.columns[sel.col]?.name ?? ''}` : `${total.toLocaleString()} rows`}</span>
        {multi && rect && <span className="text-slate-600">{`${(Math.min(rect.r2, total - 1) - rect.r1 + 1).toLocaleString()} × ${Math.min(rect.c2, big.columns.length - 1) - rect.c1 + 1} selected`}</span>}
        {blockStats && <span className="font-medium text-slate-700">{blockStats.nums ? `Sum ${formatValue(blockStats.sum, '#,##0.##').text} · Average ${formatValue(blockStats.sum / blockStats.nums, '#,##0.##').text} · ` : ''}Count {blockStats.count.toLocaleString()}</span>}
        <span className="hidden sm:inline">{canEdit ? 'Double-click or type to edit · drag or Shift to select · Ctrl+C, Ctrl+V, Del, Ctrl+D · right-click for more' : big.inMemory ? 'Opening the rows…' : 'Read from the file: click a heading to sort'}</span>
      </div>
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
  const aggs = useStore(s => (s.wb.aggregations ?? []).filter(a => a.tableId === table.id));
  const cols = table.big!.columns;
  const [pick, setPick] = useState<Record<string, DateLevel | '' | undefined>>({});
  const chosen = Object.entries(pick).filter(([, v]) => v !== undefined);
  const save = (next: AggregationDef[]) => useStore.getState().commit('Summary tables', wb => ({ ...wb, aggregations: [...(wb.aggregations ?? []).filter(a => a.tableId !== table.id), ...next] }));
  const add = () => {
    if (!chosen.length) return;
    save([...aggs, { id: newId('agg'), tableId: table.id, groupBy: chosen.map(([column, lv]) => ({ column, ...(lv ? { dateLevel: lv } : {}) })) }]);
    setPick({});
  };
  const describe = (a: AggregationDef) => a.groupBy.map(g => (g.dateLevel ? `${g.column} (${LEVEL_LABEL[g.dateLevel]})` : g.column)).join(', ');
  return (
    <div className="border-b border-slate-200 bg-white px-3 py-2 text-xs text-slate-700">
      <div className="mb-1.5 flex items-center gap-2">
        <span className="font-semibold">Summary tables</span>
        <span className="text-slate-500">A visual whose categories, filters and values all fit a summary reads it instead of every row. Built in DuckDB the first time a visual needs it.</span>
        <div className="flex-1" />
        <button type="button" title="Close" onClick={onClose} className="rounded p-0.5 hover:bg-slate-100"><X className="h-3.5 w-3.5" /></button>
      </div>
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
