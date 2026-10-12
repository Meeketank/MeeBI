// A big table on screen: the rows stay in DuckDB and only the window being
// looked at is fetched (a few hundred rows at a time), so scrolling through ten
// million rows costs the same as scrolling through a thousand. Opening a big
// file runs in DuckDB's own worker with progress, so the page keeps answering.

import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { ArrowDownAZ, ArrowUpAZ, Copy, Download, Eraser, Filter, FilterX, HardDrive, Layers, Link2, Pencil, Plus, Search, Sigma, Trash2, X, Zap } from 'lucide-react';
import { useStore, renameFieldRefs } from '../../store/store';
import { useUi } from '../../store/ui';
import { Btn, ContextMenu, cx, type MenuItem } from '../common';
import { askConfirm, askText } from '../ask';
import type { AggregationDef, DateLevel, Raw, Table } from '../../engine/types';
import { newId } from '../../engine/address';
import { duckType } from '../../engine/bigQuery';
import { LEVEL_LABEL } from '../../engine/model';
import { formatValue } from '../../engine/format';
import { addSheet, createTable, createWorkbook } from '../../engine/workbook';
import { BIG_PREVIEW_ROWS, bigPage, bigCount, bigCsv, formulaType, readyBig, type BigView } from '../../io/bigTables';
import { downloadBlob } from '../../io/exporter';
import { bigVersion, formulaToSql, typeKind } from '../../engine/bigEdits';
import { parseInput } from '../../engine/values';
import { NOT_EDITABLE, changeBig, freeName, misfit, newRowId } from './bigActions';
import { SignatureHint, SuggestionList, useSuggestions, type Suggestion } from '../grid/autocomplete';
import { CellError } from '../../engine/types';
import { Matrix } from '../../engine/formula/evaluator';
import { isDateFormat } from '../../engine/format';
import type { BigSource } from '../../io/duck';

const ROW_H = 24;
const PAGE = 256;
const MAX_PAGES = 48;
/** Browsers cap how tall an element can be, so very long tables scroll on a scaled track. */
const MAX_TRACK = 12_000_000;
/** Empty rows and columns past the data, as on a sheet: typing in one adds a row or a column. */
const SPARE_ROWS = 30;
const SPARE_COLS = 4;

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
  const [sort, setSort] = useState<BigView['sort']>();
  const [filter, setFilter] = useState<BigView['filter']>();
  const [filtered, setFiltered] = useState<number | null>(null);
  const [search, setSearch] = useState('');
  const [searchText, setSearchText] = useState('');
  const [sel, setSel] = useState<{ pos: number; col: number } | null>(null);
  const [rowSel, setRowSel] = useState<{ a: number; b: number } | null>(null);
  const [editing, setEditingState] = useState<{ pos: number; col: number; text: string; caret: number } | null>(null);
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

  const version = `${bigVersion(big)}|${big.columns.map(c => c.name).join('\u0001')}|${JSON.stringify(sort ?? null)}|${JSON.stringify(filter ?? null)}|${search}`;
  const narrowed = !!filter || !!search;
  const total = narrowed ? filtered ?? 0 : big.rows;
  const canEdit = !!big.inMemory && open === true;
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
      if (ok && (filter || search)) { const n = await bigCount(table, { filter, search }); if (live) setFiltered(n); }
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
  const fullH = span * ROW_H;
  const trackH = Math.min(fullH, MAX_TRACK);
  const visible = Math.ceil(Math.max(0, view.h - ROW_H) / ROW_H) + 1;
  const maxFirst = Math.max(0, span - visible + 1);
  const first = trackH > view.h ? Math.min(maxFirst, Math.floor((view.top / Math.max(1, trackH - view.h)) * maxFirst)) : 0;

  const fetchPages = useCallback(() => {
    if (!open) return;
    const p1 = Math.floor(first / PAGE), p2 = Math.floor((first + visible) / PAGE);
    for (let p = p1; p <= p2; p++) {
      if (pages.current.has(p) || asked.current.has(p)) continue;
      asked.current.add(p);
      const g = gen.current;
      void bigPage(table, p * PAGE, PAGE, { sort, filter, search }).then(f => {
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
  }, [first, visible, open, table, sort, filter, search]);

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

  const widths = useMemo(() => [...big.columns.map(c => Math.min(260, Math.max(96, c.name.length * 8 + 40, /^(DATE|TIMESTAMP)/i.test(c.type) ? 110 : 0))), ...Array<number>(SPARE_COLS).fill(96)], [big.columns]);
  const numW = Math.max(56, String(span).length * 8 + 16);
  const rowAt = (pos: number) => { const pg = pages.current.get(Math.floor(pos / PAGE)); return pg ? { r: pg.rows[pos % PAGE] ?? null, rid: pg.rids[pos % PAGE] } : null; };
  const rows: { i: number; r: Raw[] | null }[] = [];
  for (let i = first; i < Math.min(span, first + visible); i++) rows.push({ i, r: i < total ? rowAt(i)?.r ?? null : null });
  const show = (v: Raw, c: number) => (v === null ? '' : typeof v === 'number' ? (formats.current[c] ? formatValue(v, formats.current[c]!).text : String(Math.round(v * 1e6) / 1e6)) : String(v));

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
    setSel({ pos: p, col: c }); setRowSel(null); scrollTo(p);
  };

  // ── changes ──
  const startEdit = (pos: number, col: number, text?: string) => {
    if (!canEdit) { if (open && !big.inMemory) useStore.getState().toast(NOT_EDITABLE(big.fileName), 'error'); return; }
    const blank = pos >= total || col >= big.columns.length;
    const r = pos < total ? rowAt(pos)?.r : null;
    if (!r && !blank) return;
    const t = text ?? (r && col < big.columns.length ? show(r[col] ?? null, col) : '');
    setEditing({ pos, col, text: t, caret: t.length });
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
  const clearCell = (pos: number, col: number) => {
    const at = rowAt(pos);
    const c = big.columns[col];
    if (!at?.r || !c || at.r[col] === null) return;
    void changeBig(table.id, { op: 'set', rid: at.rid, col: c.name, type: c.type, value: null, old: at.r[col] ?? null }, `Clear ${c.name}`);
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
    if (sort?.col === c.name) setSort(undefined);
    if (filter?.col === c.name) setFilter(undefined);
    await changeBig(table.id, { op: 'renameColumn', from: c.name, to: name }, `Rename ${c.name}`, wb => renameFieldRefs(wb, table.id, c.name, name));
  };
  const dropColumn = async (col: number) => {
    const c = big.columns[col];
    if (big.columns.length < 2) return;
    if (!(await askConfirm(`Delete the ${c.name} column?`, 'You can undo this with Ctrl+Z.'))) return;
    if (sort?.col === c.name) setSort(undefined);
    if (filter?.col === c.name) setFilter(undefined);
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
  const copy = () => {
    const lines: string[] = [];
    if (rowSel) {
      const lo = Math.min(rowSel.a, rowSel.b), hi = Math.min(Math.max(rowSel.a, rowSel.b), lo + 9_999);
      lines.push(big.columns.map(c => c.name).join('\t'));
      for (let p = lo; p <= hi; p++) { const r = rowAt(p)?.r; if (r) lines.push(r.map((v, c) => show(v, c)).join('\t')); }
    } else if (sel) { const r = rowAt(sel.pos)?.r; if (r) lines.push(show(r[sel.col] ?? null, sel.col)); }
    if (lines.length) void navigator.clipboard?.writeText(lines.join('\n')).then(() => useStore.getState().toast(rowSel ? `Copied ${lines.length - 1} rows.` : 'Copied.', 'success'), () => undefined);
  };

  const onKey = (e: React.KeyboardEvent) => {
    if (editing) return;
    const mod = e.ctrlKey || e.metaKey;
    if (mod && e.key.toLowerCase() === 'c') { e.preventDefault(); copy(); return; }
    // Ctrl+Z and Ctrl+Y are the app's own undo and redo, which take changes here back too
    if (!sel) { if (e.key.startsWith('Arrow')) { e.preventDefault(); go(0, 0); } return; }
    const step = Math.max(1, visible - 2);
    const moves: Record<string, [number, number]> = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], PageDown: [step, 0], PageUp: [-step, 0], Tab: [0, e.shiftKey ? -1 : 1] };
    if (moves[e.key]) { e.preventDefault(); const [dr, dc] = moves[e.key]; go(mod && dr ? (dr > 0 ? total - 1 : 0) : sel.pos + dr, mod && dc ? (dc > 0 ? big.columns.length - 1 : 0) : sel.col + dc); return; }
    if (e.key === 'Home') { e.preventDefault(); go(mod ? 0 : sel.pos, 0); return; }
    if (e.key === 'End') { e.preventDefault(); go(mod ? total - 1 : sel.pos, big.columns.length - 1); return; }
    if (e.key === 'Enter' || e.key === 'F2') { e.preventDefault(); startEdit(sel.pos, sel.col); return; }
    if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); if (rowSel) void deleteRows(rowSel.a, rowSel.b); else if (canEdit) clearCell(sel.pos, sel.col); return; }
    if (e.key === 'Escape') { setRowSel(null); return; }
    if (e.key.length === 1 && !mod && !e.altKey) { e.preventDefault(); startEdit(sel.pos, sel.col, e.key); }
  };

  const cellMenu = (ev: React.MouseEvent, pos: number, col: number) => {
    ev.preventDefault();
    if (pos >= total || col >= big.columns.length) { setSel({ pos, col }); setRowSel(null); return; }
    const inRows = rowSel && pos >= Math.min(rowSel.a, rowSel.b) && pos <= Math.max(rowSel.a, rowSel.b);
    if (!inRows) { setSel({ pos, col }); setRowSel(null); }
    const v = rowAt(pos)?.r?.[col] ?? null;
    const c = big.columns[col];
    const n = inRows ? Math.abs(rowSel!.b - rowSel!.a) + 1 : 1;
    setMenu({ x: ev.clientX, y: ev.clientY, items: [
      { label: 'Copy', icon: <Copy className="h-4 w-4" />, shortcut: 'Ctrl+C', onClick: copy },
      { divider: true },
      { label: 'Edit cell', icon: <Pencil className="h-4 w-4" />, shortcut: 'F2', disabled: !canEdit || !!inRows, onClick: () => startEdit(pos, col) },
      { label: 'Clear cell', icon: <Eraser className="h-4 w-4" />, shortcut: 'Del', disabled: !canEdit || !!inRows || v === null, onClick: () => clearCell(pos, col) },
      { label: 'Add a row at the end', icon: <Plus className="h-4 w-4" />, disabled: !canEdit, onClick: () => void addRow() },
      { label: n > 1 ? `Delete ${n.toLocaleString()} rows` : 'Delete this row', icon: <Trash2 className="h-4 w-4" />, danger: true, disabled: !canEdit, onClick: () => void (inRows ? deleteRows(rowSel!.a, rowSel!.b) : deleteRows(pos, pos)) },
      { divider: true },
      { label: `Show only ${c.name} = ${v === null ? '(empty)' : show(v, col).slice(0, 30)}`, icon: <Filter className="h-4 w-4" />, onClick: () => { setFilter({ col: c.name, type: c.type, value: v }); setSel(null); } },
      { label: `Delete every row where ${c.name} = ${v === null ? '(empty)' : show(v, col).slice(0, 24)}`, icon: <Trash2 className="h-4 w-4" />, danger: true, disabled: !canEdit, onClick: () => void deleteWhere(col, v) },
    ] });
  };
  const headMenu = (ev: React.MouseEvent, col: number) => {
    ev.preventDefault();
    const c = big.columns[col];
    setMenu({ x: ev.clientX, y: ev.clientY, items: [
      { header: c.name },
      { label: 'Sort smallest to largest', icon: <ArrowUpAZ className="h-4 w-4" />, checked: sort?.col === c.name && !sort.desc, onClick: () => setSort({ col: c.name, desc: false }) },
      { label: 'Sort largest to smallest', icon: <ArrowDownAZ className="h-4 w-4" />, checked: sort?.col === c.name && sort.desc, onClick: () => setSort({ col: c.name, desc: true }) },
      ...(sort ? [{ label: 'Original order', onClick: () => setSort(undefined) }] : []),
      ...(filter ? [{ label: `Show all rows (clear the ${filter.col} filter)`, icon: <FilterX className="h-4 w-4" />, onClick: () => setFilter(undefined) }] : []),
      { divider: true },
      { label: 'Rename column…', icon: <Pencil className="h-4 w-4" />, disabled: !canEdit, onClick: () => void renameColumn(col) },
      { label: 'Add a text column…', icon: <Plus className="h-4 w-4" />, disabled: !canEdit, onClick: () => void addColumn('VARCHAR') },
      { label: 'Add a number column…', icon: <Plus className="h-4 w-4" />, disabled: !canEdit, onClick: () => void addColumn('DOUBLE') },
      { label: 'Add a date column…', icon: <Plus className="h-4 w-4" />, disabled: !canEdit, onClick: () => void addColumn('DATE') },
      { label: 'Add a formula column…', icon: <Sigma className="h-4 w-4" />, disabled: !canEdit, onClick: () => void addFormulaColumn() },
      { label: 'Delete column', icon: <Trash2 className="h-4 w-4" />, danger: true, disabled: !canEdit || big.columns.length < 2, onClick: () => void dropColumn(col) },
    ] });
  };
  const rowHeadClick = (ev: React.MouseEvent, pos: number) => {
    setEditing(null);
    if (ev.shiftKey && (rowSel || sel)) setRowSel({ a: rowSel?.a ?? sel!.pos, b: pos });
    else setRowSel({ a: pos, b: pos });
    setSel({ pos, col: sel?.col ?? 0 });
    box.current?.focus();
  };
  const download = async () => {
    const ui = useUi.getState();
    ui.setLoading({ title: `Writing ${table.name}.csv`, done: 0.3, stage: `${total.toLocaleString()} rows` });
    try {
      const bytes = await bigCsv(table, { sort, filter, search });
      downloadBlob(new Blob([bytes as BlobPart], { type: 'text/csv' }), `${table.name}${filter ? ` (${filter.col} ${String(filter.value ?? 'empty')})` : ''}.csv`);
    } catch (e) { useStore.getState().toast(`The CSV couldn't be written: ${(e as Error).message}`, 'error'); }
    finally { ui.setLoading(null); }
  };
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
          <input value={searchText} onChange={e => setSearchText(e.target.value)} placeholder="Find in every row" aria-label="Find in every row" className="w-32 bg-transparent text-xs focus:outline-none sm:w-40" />
          {searchText && <button type="button" title="Clear" onClick={() => setSearchText('')} className="rounded p-0.5 hover:bg-slate-100"><X className="h-3 w-3" /></button>}
        </label>
        {search && <span className="rounded-full bg-blue-50 px-2 py-0.5 text-blue-700">{filtered === null ? 'Finding…' : `${(filtered ?? 0).toLocaleString()} rows contain "${search}"`}</span>}
        {filter && <span className="flex items-center gap-1 rounded-full bg-blue-50 px-2 py-0.5 text-blue-700"><Filter className="h-3 w-3" />{filter.col} = {filter.value === null ? '(empty)' : String(filter.value)} · {total.toLocaleString()} rows<button type="button" title="Show all rows" onClick={() => setFilter(undefined)} className="rounded p-0.5 hover:bg-blue-100"><X className="h-3 w-3" /></button></span>}
        {sort && <span className="flex items-center gap-1 rounded-full bg-blue-50 px-2 py-0.5 text-blue-700">Sorted by {sort.col}{sort.desc ? ', largest first' : ''}<button type="button" title="Original order" onClick={() => setSort(undefined)} className="rounded p-0.5 hover:bg-blue-100"><X className="h-3 w-3" /></button></span>}
        {canEdit && <Btn size="sm" onClick={() => void addRow()} title="Add an empty row at the end"><Plus className="h-3.5 w-3.5" />Row</Btn>}
        {canEdit && <Btn size="sm" onClick={() => void addColumn('VARCHAR')} title="Add a column at the end"><Plus className="h-3.5 w-3.5" />Column</Btn>}
        {canEdit && <Btn size="sm" onClick={() => void addFormulaColumn()} title="Add a column worked out by a formula for every row, such as =[Units]*[Price]"><Sigma className="h-3.5 w-3.5" />Formula</Btn>}
        <Btn size="sm" onClick={() => void download()} title={filter || sort ? 'Download the rows as shown (filtered and sorted) as a CSV file' : 'Download every row, with your changes, as a CSV file'}><Download className="h-3.5 w-3.5" />CSV</Btn>
        <Btn size="sm" onClick={() => setAggOpen(o => !o)} title="Pre-aggregated copies of this table that visuals use automatically when their grain allows"><Layers className="h-3.5 w-3.5" />Summary tables{aggCount ? ` (${aggCount})` : ''}</Btn>
        {open === false && <Btn onClick={() => void reconnect()}><Link2 className="h-3.5 w-3.5" />Open {big.fileName} again to show the rows</Btn>}
      </div>
      {aggOpen && <AggregationsPanel table={table} onClose={() => setAggOpen(false)} />}
      <div ref={box} tabIndex={0} onKeyDown={onKey} aria-label={`${table.name}: ${total.toLocaleString()} rows. Arrow keys move, Enter edits, right-click for more.`}
        className="relative min-h-0 flex-1 overflow-auto focus:outline-none" onScroll={e => { const t = e.currentTarget.scrollTop; setView(v => (v.top === t ? v : { ...v, top: t })); }}>
        <div style={{ height: trackH + ROW_H, width: numW + widths.slice(0, nCols).reduce((a, b) => a + b, 0) }} className="relative">
          <div className="sticky top-0 z-10 flex border-b border-slate-300 bg-slate-100 text-xs font-semibold text-slate-700" style={{ height: ROW_H }}>
            <div className="shrink-0 border-r border-slate-300" style={{ width: numW }} />
            {big.columns.map((c, j) => (
              <div key={c.name} title={`${c.name} (${c.type.toLowerCase()}). Right-click to sort, filter, rename or delete.`} onContextMenu={e => headMenu(e, j)}
                onClick={e => headMenu(e, j)}
                className={cx('flex shrink-0 cursor-pointer items-center gap-1 truncate border-r border-slate-200 px-2 leading-6 hover:bg-slate-200', sel?.col === j && 'bg-blue-100/70')} style={{ width: widths[j] }}>
                <span className="truncate">{c.name}</span>
                {sort?.col === c.name && (sort.desc ? <ArrowDownAZ className="h-3 w-3 shrink-0 text-blue-600" /> : <ArrowUpAZ className="h-3 w-3 shrink-0 text-blue-600" />)}
                {filter?.col === c.name && <Filter className="h-3 w-3 shrink-0 text-blue-600" />}
              </div>
            ))}
            {Array.from({ length: spareC }, (_, k) => (
              <div key={`spare${k}`} title="Type in this column to add it to the table" className={cx('shrink-0 border-r border-slate-200 px-2 leading-6 font-normal text-slate-400', sel?.col === big.columns.length + k && 'bg-blue-100/70')} style={{ width: widths[big.columns.length + k] }} />
            ))}
          </div>
          <div className="absolute left-0" style={{ top: ROW_H + view.top }}>
            {rows.map(({ i, r }) => (
              <div key={i} className={cx('flex border-b border-slate-100 text-xs', inRowSel(i) && 'bg-blue-50')} style={{ height: ROW_H }}>
                <div onClick={e => rowHeadClick(e, i)} onContextMenu={e => cellMenu(e, i, sel?.col ?? 0)}
                  className={cx('shrink-0 cursor-pointer border-r border-slate-200 pr-2 text-right leading-6 tabular-nums hover:bg-slate-200', inRowSel(i) || sel?.pos === i ? 'bg-blue-100 text-blue-800' : 'bg-slate-50 text-slate-400')} style={{ width: numW }}>{(i + 1).toLocaleString()}</div>
                {widths.slice(0, nCols).map((_, c) => {
                  const v = r ? r[c] ?? null : null;
                  const spare = i >= total || c >= big.columns.length;
                  const here = sel?.pos === i && sel.col === c;
                  if (editing && editing.pos === i && editing.col === c) {
                    return (
                      <div key={c} className="relative shrink-0" style={{ width: widths[c], height: ROW_H }}>
                        <input ref={editBox} value={editing.text} aria-label={`Edit ${big.columns[c]?.name ?? 'a new column'}`} autoComplete="off" spellCheck={false}
                          onChange={e => { if (!editingRef.current) return; setEditing({ ...editingRef.current, text: e.target.value, caret: e.target.selectionStart ?? e.target.value.length }); setAcIdx(0); setAcOff(false); }}
                          onSelect={e => { const cur = editingRef.current, k = e.currentTarget.selectionStart ?? 0; if (cur && k !== cur.caret) setEditing({ ...cur, caret: k }); }}
                          onBlur={() => void commitEdit(0)}
                          onKeyDown={e => {
                            if (showAc) {
                              if (e.key === 'ArrowDown') { e.preventDefault(); setAcIdx(k => (k + 1) % ac.items.length); return; }
                              if (e.key === 'ArrowUp') { e.preventDefault(); setAcIdx(k => (k - 1 + ac.items.length) % ac.items.length); return; }
                              if (e.key === 'Tab' || e.key === 'Enter') { e.preventDefault(); accept(ac.items[Math.min(acIdx, ac.items.length - 1)]); return; }
                              if (e.key === 'Escape') { e.preventDefault(); setAcOff(true); return; }
                            }
                            if (e.key === 'Enter') { e.preventDefault(); void commitEdit(e.shiftKey ? -1 : 1); }
                            else if (e.key === 'Tab') { e.preventDefault(); void commitEdit(0).then(() => go(i, c + (e.shiftKey ? -1 : 1))); }
                            else if (e.key === 'Escape') { e.preventDefault(); setEditing(null); box.current?.focus(); }
                          }}
                          className="h-full w-full border-2 border-blue-500 px-1.5 text-xs leading-5 outline-none" />
                        {editing.text.startsWith('=') && (
                          <div className="absolute left-0 top-full z-30 mt-1 flex flex-col gap-1">
                            {showAc ? <SuggestionList items={ac.items} active={Math.min(acIdx, ac.items.length - 1)} onPick={accept} /> : <SignatureHint text={editing.text} caret={editing.caret} />}
                          </div>
                        )}
                      </div>
                    );
                  }
                  return (
                    <div key={c} onMouseDown={() => { if (editingRef.current) void commitEdit(0); setSel({ pos: i, col: c }); setRowSel(null); }} onDoubleClick={() => startEdit(i, c)} onContextMenu={e => cellMenu(e, i, c)}
                      className={cx('shrink-0 cursor-cell truncate border-r border-slate-100 px-2 leading-6', typeof v === 'number' && 'text-right tabular-nums', !r && 'text-slate-300', here && 'outline outline-2 -outline-offset-2 outline-blue-500')} style={{ width: widths[c] }}>
                      {r && c < big.columns.length ? show(v, c) : spare || open === false ? '' : '...'}
                    </div>
                  );
                })}
              </div>
            ))}
          </div>
          {open && total === 0 && <div className="absolute left-0 right-0 text-center text-sm text-slate-500" style={{ top: ROW_H * 3 }}>{narrowed ? 'No rows match.' : 'This table has no rows.'}</div>}
        </div>
      </div>
      <div className="flex items-center gap-3 border-t border-slate-200 bg-slate-50 px-3 py-1 text-[11px] text-slate-500">
        <span>{sel ? `Row ${(sel.pos + 1).toLocaleString()} of ${total.toLocaleString()} · ${big.columns[sel.col]?.name ?? ''}` : `${total.toLocaleString()} rows`}</span>
        <span className="hidden sm:inline">{canEdit ? 'Double-click or type to edit · Del clears · right-click for rows and columns · click a heading to sort or filter' : big.inMemory ? 'Opening the rows…' : 'Read from the file: click a heading to sort'}</span>
      </div>
      {menu && <ContextMenu x={menu.x} y={menu.y} items={menu.items} onClose={() => setMenu(null)} />}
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
