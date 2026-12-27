import { isIdentifierColumn } from '../../engine/understand';
import { useEffect, useMemo, useRef, useState, useCallback, lazy, Suspense } from 'react';
import { askConfirm, askText } from '../ask';
import { Database, Table2, Link2, Calculator, Plus, Trash2, ExternalLink, LayoutGrid, Wand2, MoreHorizontal, AlertTriangle, CheckCircle2, ArrowRight, Sparkles, Stethoscope, CalendarDays, Layers, Folder, TerminalSquare, Code2, Pencil, Workflow } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { RecipePanel, RefreshButton } from '../insights/Automation';
import { CurrencySelect } from '../grid/CurrencyPicker';
import { formatCurrencyCode, currencyByCode } from '../../engine/currency';
import type { Table, Measure, Relationship, Value } from '../../engine/types';
import { isError } from '../../engine/types';
import { keyOf, sheetRowOf, type ColType } from '../../engine/model';
import { formatValue, describeFormat } from '../../engine/format';
import { rangeToA1 } from '../../engine/address';
import { Btn, EditableText, EmptyState, Select, TextInput, Field, Menu, cx, Checkbox, Modal, ContextMenu, type MenuItem } from '../common';
import { typeIcon } from '../fields';
import { DescribeMeasure, QuickMeasureDialog, WhatIfDialog, DaxSuggest, formatFor } from './MeasureTools';
import { newId } from '../../engine/address';
import { ModelDiagram, RelationshipEditor, uniqueness, CARD_LABEL, relationshipMenu } from './ModelDiagram';
import { CalendarDialog, CalcGroupsPanel, useDataNav } from './ModelTools';
import { DaxEditor, type DaxEditorHandle } from './DaxEditor';
import { daxEnglish } from '../../engine/explainEnglish';
import { DaxQueryView } from './DaxQueryView';
import { CustomFormulaManager } from './CustomFormulaManager';
const LineageView = lazy(() => import('./LineageView').then(m => ({ default: m.LineageView })));
import type { ColumnTransform } from '../../store/store';
import type { Frame } from '../../engine/pipeline';
import { bigVersion, typeKind } from '../../engine/bigEdits';
import { bigColumnStats, bigPage, type BigColumnStats } from '../../io/bigTables';
import { addFormulaColumnBig, changeBig, removeRowsBig, renameColumnBig, transformBig } from './bigActions';
import { suggestRelationships } from '../../engine/autoRelate';

export function DataView() {
  const tables = useStore(s => s.wb.tables);
  const model = useStore(s => s.model);
  const tab = useDataNav(s => s.tab);
  const calendar = useDataNav(s => s.calendar);
  const setTab = (t: typeof tab) => useDataNav.getState().set({ tab: t });
  const [sel, setSel] = useState<string | undefined>(useDataNav.getState().table ?? tables[0]?.id);
  const table = tables.find(t => t.id === sel) ?? tables[0];
  // another view (lineage, Ask, a visual) asked for a table: show it
  const wanted = useDataNav(s => s.table);
  useEffect(() => { if (wanted) { setSel(wanted); useDataNav.getState().set({ table: undefined }); } }, [wanted]);

  if (!tables.length) {
    return (
      <EmptyState icon={<Database className="h-6 w-6" />} title="Your data model is empty"
        action={<div className="flex flex-wrap justify-center gap-2"><Btn variant="primary" onClick={() => useUi.getState().open('getData')}>Get data</Btn><Btn onClick={() => useStore.getState().setView('sheet')}>Go to sheets</Btn></div>}>
        Tables are the building blocks for pivots and reports. Select a range with a header row and press <b>Ctrl+T</b>, import an Excel or CSV file, or use Get data for databases, APIs, folders and big files. Tables are found automatically.
      </EmptyState>
    );
  }

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      {/* the tab strip stays put at the top and only slides sideways; the page under it scrolls on its own */}
      <div className="no-scrollbar flex shrink-0 items-center gap-1 overflow-x-auto overflow-y-hidden overscroll-x-contain border-b border-slate-200 bg-white px-2 sm:px-4" style={{ touchAction: 'pan-x' }}>
        {([
          ['tables', 'Tables & columns', <Table2 key="t" className="h-4 w-4" />],
          ['relationships', 'Model & relationships', <Link2 key="r" className="h-4 w-4" />],
          ['measures', 'Measures', <Calculator key="m" className="h-4 w-4" />],
          ['calcGroups', 'Calculation groups', <Layers key="c" className="h-4 w-4" />],
          ['query', 'DAX query', <TerminalSquare key="q" className="h-4 w-4" />],
          ['customFormula', 'Custom Formulas', <Code2 key="cf" className="h-4 w-4 text-violet-600" />],
          ['lineage', 'Lineage & impact', <Workflow key="l" className="h-4 w-4 text-indigo-600" />],
        ] as const).map(([id, label, icon]) => (
          <button type="button" key={id} onClick={() => setTab(id)} className={cx('-mb-px flex shrink-0 items-center gap-1.5 whitespace-nowrap border-b-2 px-3 py-2.5 text-sm', tab === id ? 'border-blue-600 font-medium text-blue-700' : 'border-transparent text-slate-600 hover:text-slate-900')}>{icon}{label}</button>
        ))}
        <button type="button" onClick={() => useUi.getState().open('definitions')} title="What the data means: grain, keys, units, dates, blanks, metrics and your own words" className="-mb-px flex shrink-0 items-center gap-1.5 whitespace-nowrap border-b-2 border-transparent px-3 py-2.5 text-sm text-slate-600 hover:text-slate-900"><Folder className="h-4 w-4" />Definitions</button>
        <button type="button" onClick={() => useUi.getState().open('modelExtras')} title="Hierarchies, roles (row-level security), field parameters, perspectives and calculated tables" className="-mb-px flex shrink-0 items-center gap-1.5 whitespace-nowrap border-b-2 border-transparent px-3 py-2.5 text-sm text-slate-600 hover:text-slate-900"><Folder className="h-4 w-4" />Model extras</button>
      </div>
      {tab === 'tables' && (
        <div className="flex min-h-0 flex-1 flex-col md:flex-row">
          <aside className="max-h-36 w-full shrink-0 overflow-auto border-b border-slate-200 bg-slate-50 p-2 md:max-h-none md:w-56 md:border-b-0 md:border-r">
            {tables.map(t => (
              <button type="button" key={t.id} onClick={() => setSel(t.id)} className={cx('mb-1 flex w-full items-center gap-2 rounded-md px-2 py-1.5 text-left text-sm', t.id === table?.id ? 'bg-blue-600 text-white' : 'text-slate-700 hover:bg-slate-200/70')}>
                <Table2 className="h-4 w-4 shrink-0" /><span className="flex-1 truncate">{t.name}</span>
                <span className={cx('text-xs', t.id === table?.id ? 'text-white' : 'text-slate-400')}>{t.big ? t.big.rows.toLocaleString() : (model.dataset(t.id)?.rowCount ?? Math.max(0, t.endRow - t.headerRow)).toLocaleString()}</span>
              </button>
            ))}
            <p className="mt-3 px-2 text-[11px] text-slate-500">Add more tables from the Sheets view with Ctrl+T.</p>
            <Btn size="sm" className="mt-2 w-full" onClick={() => useDataNav.getState().set({ calendar: true })}><CalendarDays className="h-3.5 w-3.5" />{tables.some(t => t.dateTable) ? 'Update calendar table' : 'Calendar table'}</Btn>
          </aside>
          {table && <TableDetails key={table.id} table={table} />}
        </div>
      )}
      {tab === 'relationships' && <Relationships />}
      {tab === 'measures' && <Measures />}
      {tab === 'calcGroups' && <CalcGroupsPanel />}
      {tab === 'query' && <DaxQueryView />}
      {tab === 'customFormula' && <CustomFormulaManager />}
      {tab === 'lineage' && <Suspense fallback={<div className="p-6 text-sm text-slate-500">Drawing the lineage…</div>}><LineageView /></Suspense>}
      {calendar && <CalendarDialog onClose={() => useDataNav.getState().set({ calendar: false })} />}
    </div>
  );
}

// ── Tables ────────────────────────────────────────────────────────────────

const COLUMN_FORMATS: { label: string; code: string }[] = [
  { label: 'Whole number', code: '#,##0' }, { label: 'Decimal', code: '#,##0.00' }, { label: 'Currency', code: 'CUR' },
  { label: 'Percentage', code: '0.0%' }, { label: 'Date', code: 'dd-mmm-yyyy' }, { label: 'Date & time', code: 'dd-mmm-yyyy hh:mm' },
  { label: 'Month-year', code: 'mmm yyyy' }, { label: 'Text', code: '@' }, { label: 'General', code: 'General' },
];

const NUMERIC_TEXT = /^[\s₹$€£(-]*[\d,]+(\.\d+)?%?\)?\s*$/;

interface ColStat {
  name: string; type: ColType; fmt?: string;
  /** null while a big table's counts are still being worked out */
  distinct: number | null; blanks: number | null;
  errors: number; min: number | null; max: number | null; samples: string[]; mixed: boolean; numericText: boolean;
}

/**
 * A big table's column counts and first rows, read from DuckDB over every row (the sheet holds only
 * a preview). Worked out again when the rows change.
 */
function useBigDetails(table: Table): { stats?: { rows: number; columns: BigColumnStats[] }; page?: Frame; error?: string } {
  const big = table.big;
  const key = big ? `${table.id}|${bigVersion(big)}|${big.columns.map(c => `${c.name}:${c.type}`).join('\u0001')}` : '';
  const [state, setState] = useState<{ key: string; stats?: { rows: number; columns: BigColumnStats[] }; page?: Frame; error?: string }>({ key: '' });
  useEffect(() => {
    if (!big) return;
    let live = true;
    void (async () => {
      try {
        const page = await bigPage(table, 0, 50);
        if (live) setState(st => ({ ...(st.key === key ? st : {}), key, page }));
        const stats = await bigColumnStats(table);
        if (live) setState(st => ({ ...(st.key === key ? st : {}), key, stats }));
      } catch (e) {
        const msg = (e as Error).message;
        if (live) setState({ key, error: msg === 'closed' ? `Open ${big.fileName} again from the ${table.name} sheet to see its rows here.` : msg });
      }
    })();
    return () => { live = false; };
  }, [key]); // eslint-disable-line react-hooks/exhaustive-deps
  return state.key === key ? state : {};
}

function TableDetails({ table }: { table: Table }) {
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === table.sheetId));
  const allTables = useStore(s => s.wb.tables);
  const allSheets = useStore(s => s.wb.sheets);
  const currency = useStore(s => s.wb.settings.currency);
  const ds = useMemo(() => model.dataset(table.id), [model, table, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  const [calcName, setCalcName] = useState('');
  const [calcFormula, setCalcFormula] = useState('');
  const [replaceFor, setReplaceFor] = useState<string | null>(null);
  const [dataMenu, setDataMenu] = useState<{
    x: number;
    y: number;
    kind: 'column' | 'row';
    colName?: string;
    rowIndex?: number;
  } | null>(null);
  const s = useStore.getState;
  const big = table.big;
  const bd = useBigDetails(table);

  const addCalc = async () => {
    if (big) {
      const err = await addFormulaColumnBig(table.id, calcName, calcFormula);
      if (err) s().toast(err, 'error');
      else if (err === null) { setCalcName(''); setCalcFormula(''); s().toast(`Calculated column added for all ${big.rows.toLocaleString()} rows.`, 'success'); }
      return;
    }
    const err = s().addCalculatedColumn(table.id, calcName || 'New column', calcFormula);
    if (err) s().toast(err, 'error'); else { setCalcName(''); setCalcFormula(''); s().toast('Calculated column added.', 'success'); }
  };

  // ── [@Column] autocomplete state ─────────────────────────────────────────────
  const formulaRef = useRef<HTMLInputElement>(null);
  const [acSuggestions, setAcSuggestions] = useState<Array<{ col: string; tableName: string; tableId: string; sheetName: string | null; isCurrent: boolean }>>([]);
  const [acActive, setAcActive] = useState(-1);
  const [acOpen, setAcOpen] = useState(false);
  const [acBracketPos, setAcBracketPos] = useState(-1);

  /** Build cross-table column suggestions, with current table columns first */
  const buildSuggestions = useCallback((query: string) => {
    const q = query.toLowerCase();
    const suggestions: typeof acSuggestions = [];

    // Current table's columns — always first
    const curHeaders = big ? big.columns.map(c => c.name) : (model.dataset(table.id)?.headers ?? []);
    const curSheet = allSheets.find(sh => sh.id === table.sheetId);
    for (const col of curHeaders) {
      if (!q || col.toLowerCase().includes(q)) {
        suggestions.push({ col, tableName: table.name, tableId: table.id, sheetName: curSheet?.name ?? null, isCurrent: true });
      }
    }

    // Other tables' columns — with sheet name for disambiguation
    for (const t of allTables) {
      if (t.id === table.id) continue;
      const ds2 = model.dataset(t.id);
      const headers = t.big ? t.big.columns.map(c => c.name) : (ds2?.headers ?? []);
      const sheetForTable = allSheets.find(sh => sh.id === t.sheetId);
      for (const col of headers) {
        if (!q || col.toLowerCase().includes(q)) {
          suggestions.push({ col, tableName: t.name, tableId: t.id, sheetName: sheetForTable?.name ?? null, isCurrent: false });
        }
      }
    }

    setAcSuggestions(suggestions.slice(0, 40));
    setAcActive(suggestions.length > 0 ? 0 : -1);
    setAcOpen(suggestions.length > 0);
  }, [table, allTables, allSheets, model, big]); // eslint-disable-line react-hooks/exhaustive-deps

  /** Insert selected suggestion into the formula */
  const insertSuggestion = useCallback((sug: typeof acSuggestions[0]) => {
    const inp = formulaRef.current;
    if (!inp) return;
    const caret = inp.selectionStart ?? calcFormula.length;
    const before = calcFormula.slice(0, acBracketPos);
    const after = calcFormula.slice(caret);
    let insert: string;
    if (sug.isCurrent) {
      // Same table: [@Column]
      insert = `[@${sug.col}]`;
    } else {
      // Other table: TableName[@Column] or TableName[Column] (for lookup-style references)
      insert = `${sug.tableName}[@${sug.col}]`;
    }
    const next = before + insert + after;
    setCalcFormula(next);
    setAcOpen(false);
    setAcSuggestions([]);
    setAcBracketPos(-1);
    // Restore caret after the inserted text
    requestAnimationFrame(() => {
      inp.focus();
      const pos = before.length + insert.length;
      inp.setSelectionRange(pos, pos);
    });
  }, [calcFormula, acBracketPos]); // eslint-disable-line react-hooks/exhaustive-deps

  /** Handle keystrokes inside the formula input */
  const handleFormulaKey = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter' && !acOpen) { void addCalc(); return; }
    if (!acOpen) return;
    if (e.key === 'ArrowDown') { e.preventDefault(); setAcActive(a => Math.min(a + 1, acSuggestions.length - 1)); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); setAcActive(a => Math.max(a - 1, 0)); }
    else if (e.key === 'Enter' || e.key === 'Tab') {
      e.preventDefault();
      if (acActive >= 0 && acSuggestions[acActive]) insertSuggestion(acSuggestions[acActive]);
    } else if (e.key === 'Escape') { setAcOpen(false); }
  };

  /** Track cursor position in formula input to detect [ trigger */
  const handleFormulaChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const val = e.target.value;
    setCalcFormula(val);
    const caret = e.target.selectionStart ?? val.length;
    // Find last [ before caret that isn't closed by ]
    let bracketPos = -1;
    for (let i = caret - 1; i >= 0; i--) {
      if (val[i] === ']') break;
      if (val[i] === '[') { bracketPos = i; break; }
    }
    if (bracketPos >= 0) {
      const query = val.slice(bracketPos + 1, caret);
      // Only trigger if it looks like [@… or just a name (
      const inner = query.startsWith('@') ? query.slice(1) : query;
      setAcBracketPos(bracketPos);
      buildSuggestions(inner);
    } else {
      setAcOpen(false);
      setAcSuggestions([]);
      setAcBracketPos(-1);
    }
  };


  const stats = useMemo((): ColStat[] => {
    if (big) {
      // a big table: counts and ranges from DuckDB over every row, examples from its first rows
      const page = bd.page;
      return big.columns.map((c, i) => {
        const type = typeKind(c.type) as ColType;
        const di = ds ? ds.headers.indexOf(c.name) : -1;
        const fmt = (di >= 0 ? ds!.formats[di] : undefined) ?? page?.formats?.[i];
        const st = bd.stats?.columns[i];
        const vals = page ? page.rows.map(r => r[i] ?? null).filter(v => v !== null && v !== '') : [];
        const num = (v: unknown) => (typeof v === 'number' ? v : null);
        return {
          name: c.name, type, fmt, distinct: st ? st.distinct : null, blanks: st ? st.blanks : null, errors: 0, min: num(st?.min), max: num(st?.max),
          samples: [...new Set(vals.map(v => formatValue(v, fmt).text))].slice(0, 3), mixed: false,
          numericText: type === 'text' && vals.length > 0 && vals.every(v => typeof v === 'string' && NUMERIC_TEXT.test(v)),
        };
      });
    }
    if (!ds) return [];
    return ds.headers.map((h, i) => {
      const col = ds.cols[i];
      const distinct = new Set<string>();
      let blanks = 0, errors = 0, min: number | null = null, max: number | null = null, texts = 0, nums = 0;
      for (const v of col) {
        if (v === null || v === '') { blanks++; continue; }
        if (isError(v)) { errors++; continue; }
        distinct.add(keyOf(v, 'text').key);
        if (typeof v === 'number') { nums++; if (min === null || v < min) min = v; if (max === null || v > max) max = v; } else if (typeof v === 'string') texts++;
      }
      const samples = [...new Set(col.filter(v => v !== null && v !== '' && !isError(v)).slice(0, 50).map(v => formatValue(v, ds.formats[i]).text))].slice(0, 3);
      return { name: h, type: ds.types[i], fmt: ds.formats[i], distinct: distinct.size, blanks, errors, min, max, samples, mixed: nums > 0 && texts > 0, numericText: texts > 0 && nums === 0 && col.filter(v => typeof v === 'string').slice(0, 50).every(v => NUMERIC_TEXT.test(String(v))) };
    });
  }, [ds, big, bd]);

  const handleRenameCol = async (colName: string) => {
    const next = (await askText(`Rename column "${colName}"`, colName))?.trim();
    if (!next || next === colName) return;
    if (stats.some(c => c.name.toLowerCase() === next.toLowerCase() && c.name.toLowerCase() !== colName.toLowerCase())) {
      s().toast(`A column named "${next}" already exists.`, 'error');
      return;
    }
    if (big) {
      void renameColumnBig(table.id, colName, next);
    } else {
      s().renameTableColumn(table.id, colName, next);
    }
    s().toast(`Renamed column "${colName}" to "${next}".`, 'success');
  };

  const handleDeleteCol = async (colName: string) => {
    if (stats.length <= 1) {
      s().toast('Cannot delete the only column in the table.', 'error');
      return;
    }
    if (!(await askConfirm(`Delete column "${colName}"?`, 'This will permanently remove the column and its data.'))) return;
    if (big) {
      void changeBig(table.id, { op: 'dropColumn', name: colName }, `Delete column ${colName}`);
    } else {
      const colIdx = ds?.headers.indexOf(colName) ?? -1;
      if (colIdx >= 0) {
        s().deleteCols(table.c1 + colIdx, 1);
        s().toast(`Deleted column "${colName}".`, 'success');
      }
    }
  };

  const handleDeleteRow = async (rowIdx: number) => {
    if (!(await askConfirm(`Delete row line ${rowIdx + 1}?`, 'This will remove this row line from the table.'))) return;
    if (big) {
      s().toast('Big tables are stored in DuckDB. Filter or clean rows with Transform or Recipe.', 'info');
    } else {
      s().deleteRows(ds ? sheetRowOf(ds, rowIdx) : table.headerRow + 1 + rowIdx, 1);
      s().toast(`Deleted row line ${rowIdx + 1}.`, 'success');
    }
  };

  const contextMenuItems: MenuItem[] = useMemo(() => {
    if (!dataMenu) return [];
    if (dataMenu.kind === 'column' && dataMenu.colName) {
      const name = dataMenu.colName;
      return [
        { header: `Column: ${name}` },
        { label: `Rename column "${name}"…`, icon: <Pencil className="h-4 w-4" />, onClick: () => void handleRenameCol(name) },
        { label: `Delete column "${name}"`, icon: <Trash2 className="h-4 w-4" />, danger: true, onClick: () => void handleDeleteCol(name) },
      ];
    }
    if (dataMenu.kind === 'row' && dataMenu.rowIndex != null) {
      const rIdx = dataMenu.rowIndex;
      return [
        { header: `Row line ${rIdx + 1}` },
        { label: `Delete row line ${rIdx + 1}`, icon: <Trash2 className="h-4 w-4" />, danger: true, onClick: () => void handleDeleteRow(rIdx) },
        ...(!big ? [
          { label: `Insert row line above`, icon: <Plus className="h-4 w-4" />, onClick: () => { s().insertRows(ds ? sheetRowOf(ds, rIdx) : table.headerRow + 1 + rIdx, 1); s().toast(`Inserted row above line ${rIdx + 1}.`, 'success'); } }
        ] : []),
      ];
    }
    return [];
  }, [dataMenu, big, table, ds, stats]); // eslint-disable-line react-hooks/exhaustive-deps

  if (!ds || !sheet) return <div className="p-6 text-sm text-slate-500">Table data not available.</div>;
  const fmtNum = (v: number | null, f?: string) => (v === null ? '' : formatValue(v, f && f !== 'General' ? f : '#,##0.##').text);

  // a big table's clean-ups run in DuckDB on every row; a workbook table's on its cells
  const transform = (column: string, op: ColumnTransform) => {
    if (big) void transformBig(table.id, column, op);
    else report(s().transformColumn(table.id, column, op));
  };
  const rowCount = big ? big.rows : ds.rowCount;
  const previewHeaders = big ? big.columns.map(c => c.name) : ds.headers;
  const previewRows: Value[][] = big ? (bd.page?.rows ?? []).slice(0, 30) : Array.from({ length: Math.min(30, ds.rowCount) }, (_, r) => ds.cols.map(col => col[r]));
  const previewFormats = big ? stats.map(c => c.fmt) : ds.formats;

  return (
    <div className="min-w-0 flex-1 overflow-auto p-3 sm:p-5">
      <div className="mb-4 flex flex-wrap items-center gap-3">
        <EditableText value={table.name} onChange={v => s().renameTable(table.id, v)} className="text-lg font-semibold text-slate-900" inputClassName="text-lg" />
        <span className="text-sm text-slate-500">{rowCount.toLocaleString()} rows · {stats.length} columns · {big ? `${big.fileName}, in DuckDB` : `${sheet.name}!${rangeToA1({ r1: table.headerRow, c1: table.c1, r2: table.endRow, c2: table.c2 })}`}</span>
        <div className="flex-1" />
        <Btn size="sm" onClick={() => { s().setActiveSheet(table.sheetId); s().select(table.sheetId, { r: table.headerRow, c: table.c1 }, { r: table.endRow, c: table.c2 }); }}><ExternalLink className="h-3.5 w-3.5" />Open in sheet</Btn>
        <Btn size="sm" onClick={() => s().addPivot(table.id)}><LayoutGrid className="h-3.5 w-3.5" />New pivot</Btn>
        <Btn size="sm" onClick={() => useDataNav.getState().set({ tab: 'customFormula' })} className="border-violet-300 text-violet-700 hover:bg-violet-50"><Code2 className="h-3.5 w-3.5" />Custom Formula</Btn>
        <Btn size="sm" disabled={!!big} onClick={() => useUi.getState().open('powerQuery', { tableId: table.id })}><Wand2 className="h-3.5 w-3.5" />Transform</Btn>
        <Btn size="sm" disabled={!!big} onClick={() => useUi.getState().open('doctor')}><Stethoscope className="h-3.5 w-3.5" />Data Doctor</Btn>
        {!big && <RefreshButton tableId={table.id} />}
        <Menu align="end" trigger={() => <Btn size="sm" variant="ghost" aria-label="More table actions"><MoreHorizontal className="h-4 w-4" /></Btn>} items={[
          { label: 'Remove blank rows', onClick: () => { if (big) { void removeRowsBig(table.id, 'dropBlankRows'); return; } const n = s().removeBlankRows(table.id); s().toast(n ? `Removed ${n} blank row${n > 1 ? 's' : ''}.` : 'No blank rows.', 'info'); } },
          { label: 'Remove duplicate rows', onClick: () => { if (big) { void removeRowsBig(table.id, 'dedupe'); return; } s().setActiveSheet(table.sheetId); const n = s().removeDuplicates({ r1: table.headerRow, c1: table.c1, r2: table.endRow, c2: table.c2 }, Array.from({ length: table.c2 - table.c1 + 1 }, (_, i) => table.c1 + i), true); s().setView('data'); s().toast(n ? `Removed ${n} duplicate row${n > 1 ? 's' : ''}.` : 'No duplicate rows.', 'info'); } },
          { label: 'Banded rows', checked: table.banded !== false, onClick: () => s().commit('Table style', wb => ({ ...wb, tables: wb.tables.map(t => (t.id === table.id ? { ...t, banded: t.banded === false } : t)) })) },
          { divider: true },
          { label: 'Remove table (keep the data)', danger: true, onClick: async () => { if (await askConfirm(`Remove table ${table.name}? The cells stay on the sheet, but pivots, relationships and report fields that use it will break.`)) s().deleteTable(table.id); } },
        ]} />
      </div>
      {big && (
        <div className="mb-4 rounded-lg border border-blue-200 bg-blue-50/60 px-3 py-2 text-xs text-slate-600">
          All {big.rows.toLocaleString()} rows are in DuckDB, and the counts, column tools, calculated columns and preview on this page use every one of them.
          {' '}Transform, Data Doctor and Refresh from file work on tables held in the sheet, so they are off for this table: clean a column with the wand at the end of its row below.
          {!bd.stats && !bd.error && <span className="ml-1 animate-pulse text-blue-700">Counting every row…</span>}
          {bd.error && <span className="ml-1 text-amber-700">{bd.error}</span>}
        </div>
      )}
      <RecipePanel tableId={table.id} />

      {/* on a phone the columns are wider than the screen: the table slides sideways instead of being cut off */}
      <div className="overflow-x-auto overscroll-x-contain rounded-lg border border-slate-200 bg-white">
        <table className="w-full min-w-[640px] text-sm">
          <thead className="bg-slate-50 text-left text-xs font-semibold uppercase tracking-wide text-slate-500">
            <tr><th className="px-3 py-2">Column</th><th className="px-3 py-2">Type</th><th className="px-3 py-2">Format</th><th className="px-3 py-2 text-right">Distinct</th><th className="px-3 py-2 text-right">Blank</th><th className="px-3 py-2">Range / examples</th><th className="w-10" /></tr>
          </thead>
          <tbody>
            {stats.map(c => (
              <tr
                key={c.name}
                onContextMenu={e => {
                  e.preventDefault();
                  e.stopPropagation();
                  setDataMenu({ x: e.clientX, y: e.clientY, kind: 'column', colName: c.name });
                }}
                className="border-t border-slate-100 hover:bg-slate-50/60 cursor-context-menu"
                title={`${c.name}: Right-click or long-press to rename or delete column`}
              >
                <td
                  className="px-3 py-1.5 font-medium text-slate-800"
                  onContextMenu={e => {
                    e.preventDefault();
                    e.stopPropagation();
                    setDataMenu({ x: e.clientX, y: e.clientY, kind: 'column', colName: c.name });
                  }}
                >
                  <EditableText value={c.name} onChange={v => { if (big) void renameColumnBig(table.id, c.name, v); else s().renameTableColumn(table.id, c.name, v); }} />
                  {table.summarizeBy?.[c.name] === 'none' && <span className="ml-1.5 rounded bg-slate-100 px-1 text-[10px] font-normal text-slate-500" title="Summarize by: Don't summarize">no sum</span>}
                  {table.sortBy?.[c.name] && <span className="ml-1.5 rounded bg-slate-100 px-1 text-[10px] font-normal text-slate-500" title={`Sorted by ${table.sortBy[c.name]}`}>sort: {table.sortBy[c.name]}</span>}
                </td>
                <td className="px-3 py-1.5"><span className="inline-flex items-center gap-1.5 text-slate-600">{typeIcon(c.type)}{typeLabel(c.type)}</span>
                  {c.type === 'number' && (() => { const k = ds?.headers.indexOf(c.name) ?? -1; return k >= 0 && ds && isIdentifierColumn(c.name, ds.cols[k]); })() && <span className="ml-2 rounded bg-violet-50 px-1.5 py-0.5 text-[11px] font-medium text-violet-700" title="A code (SKU, barcode, tariff or catalog number): counted and used to look up, never added up or averaged in dashboards">ID code</span>}
                  {c.mixed && <span className="ml-2 inline-flex items-center gap-1 text-xs text-amber-700" title="This column mixes numbers and text"><AlertTriangle className="h-3 w-3" />mixed</span>}
                  {c.numericText && <button type="button" className="ml-2 text-xs text-blue-600 hover:underline" onClick={() => { if (big) { void transformBig(table.id, c.name, 'toNumber'); return; } const n = s().transformColumn(table.id, c.name, 'toNumber'); s().toast(`Converted ${n} value${n === 1 ? '' : 's'} to numbers.`, 'success'); }}>Convert to numbers</button>}
                  {c.errors > 0 && <span className="ml-2 text-xs text-red-600">{c.errors} error{c.errors > 1 ? 's' : ''}</span>}
                </td>
                <td className="px-3 py-1.5">
                  {c.type === 'text' ? <span className="text-xs text-slate-400" title="Number formats only apply to numbers and dates">Text</span> : (
                  <select aria-label={`Number format for ${c.name}`} className="max-w-[220px] rounded border border-slate-200 bg-white px-1 py-0.5 text-xs" title={c.fmt && c.fmt !== 'General' ? `Excel format code: ${c.fmt}` : undefined} value={COLUMN_FORMATS.find(f => (f.code === 'CUR' ? !!formatCurrencyCode(c.fmt) && !/;/.test(c.fmt ?? '') : f.code === c.fmt))?.code ?? ''} onChange={e => s().setColumnFormat(table.id, c.name, e.target.value === 'CUR' ? `"${currency}"#,##0.00` : e.target.value)}>
                    <option value="">{describeFormat(c.fmt)}</option>
                    {COLUMN_FORMATS.map(f => <option key={f.code} value={f.code}>{f.code === 'CUR' ? `${f.label} (${currencyByCode(formatCurrencyCode(c.fmt) ?? '')?.symbol.trim() ?? currency})` : f.label}</option>)}
                  </select>)}
                  {c.type === 'number' && (
                    <CurrencySelect compact none="No currency" label={`Currency of ${c.name}`} className="ml-1 !h-6 !w-[116px] align-middle" value={formatCurrencyCode(c.fmt) ?? ''}
                      onChange={code => (code ? s().setColumnCurrency(table.id, c.name, code, c.fmt) : s().setColumnFormat(table.id, c.name, '#,##0.00'))} />
                  )}
                </td>
                <td className="px-3 py-1.5 text-right tabular-nums text-slate-600">{c.distinct === null ? <span className="animate-pulse text-slate-300">…</span> : c.distinct.toLocaleString()}</td>
                <td className={cx('px-3 py-1.5 text-right tabular-nums', c.blanks ? 'text-amber-700' : 'text-slate-400')}>{c.blanks === null ? <span className="animate-pulse text-slate-300">…</span> : c.blanks.toLocaleString()}</td>
                <td className="max-w-[280px] truncate px-3 py-1.5 text-xs text-slate-500">
                  {c.type === 'number' || c.type === 'date' ? (c.min === null ? '' : `${fmtNum(c.min, c.fmt)} to ${fmtNum(c.max, c.fmt)}`) : c.samples.join(', ')}
                </td>
                <td className="px-1">
                  <Menu align="end" trigger={() => <button type="button" className="rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700" title={big ? `Transform column (all ${big.rows.toLocaleString()} rows)` : 'Transform column'}><Wand2 className="h-3.5 w-3.5" /></button>} items={[
                    { header: 'Clean up' },
                    { label: 'Trim spaces', onClick: () => transform(c.name, 'trim') },
                    { label: 'Clean (remove non-printing characters)', onClick: () => transform(c.name, 'clean') },
                    { label: 'UPPER CASE', onClick: () => transform(c.name, 'upper') },
                    { label: 'lower case', onClick: () => transform(c.name, 'lower') },
                    { label: 'Proper Case', onClick: () => transform(c.name, 'proper') },
                    { label: 'Fill down blanks', onClick: () => transform(c.name, 'fillDown') },
                    { label: 'Replace values…', onClick: () => setReplaceFor(c.name) },
                    { header: 'Change type' },
                    { label: 'Convert text to numbers', onClick: () => transform(c.name, 'toNumber') },
                    { label: 'Convert text to dates', onClick: () => transform(c.name, 'toDate') },
                    { label: 'Convert to text', onClick: () => transform(c.name, 'toText') },
                    ...(big ? [] : [
                      { header: 'Column properties' },
                      { label: "Don't summarize", checked: table.summarizeBy?.[c.name] === 'none', onClick: () => s().commit('Summarize by', wb => ({ ...wb, tables: wb.tables.map(t => { if (t.id !== table.id) return t; const { [c.name]: _old, ...rest } = t.summarizeBy ?? {}; void _old; return { ...t, summarizeBy: t.summarizeBy?.[c.name] === 'none' ? rest : { ...rest, [c.name]: 'none' as const } }; }) })) },
                      { label: table.sortBy?.[c.name] ? `Sort by column: ${table.sortBy[c.name]}` : 'Sort by column...', onClick: async () => {
                        const by = await askText(`Sort ${c.name} by which column? Leave empty to sort by its own values.`, table.sortBy?.[c.name] ?? '');
                        if (by === null) return;
                        const hit = stats.find(x => x.name.toLowerCase() === by.trim().toLowerCase());
                        if (by.trim() && !hit) { s().toast(`No column called ${by.trim()} in ${table.name}.`, 'error'); return; }
                        s().commit('Sort by column', wb => ({ ...wb, tables: wb.tables.map(t => { if (t.id !== table.id) return t; const { [c.name]: _old, ...rest } = t.sortBy ?? {}; void _old; return { ...t, sortBy: hit ? { ...rest, [c.name]: hit.name } : rest }; }) }));
                      } },
                    ]),
                  ]} />
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

        <div className="mt-5 rounded-lg border border-slate-200 bg-white p-4">
          <h3 className="mb-1 flex items-center gap-2 text-sm font-semibold text-slate-800"><Plus className="h-4 w-4 text-blue-600" />Add a calculated column</h3>
          {big
            ? <p className="mb-3 text-xs text-slate-500">Worked out by DuckDB for all {big.rows.toLocaleString()} rows, like Excel table formulas. Refer to columns of the same row with <code>[@Column]</code>, with + - * / &amp; and more than 100 sheet functions, such as IF, IFS, SWITCH, ROUND, TEXT, FIND, SUBSTITUTE, DATE, EOMONTH, DATEDIF and WEEKDAY. Looking up other tables (XLOOKUP) isn't available on a big table; join them in a pivot or report through a relationship instead.</p>
            : <p className="mb-3 text-xs text-slate-500">Computed for every row, like Excel table formulas. Type <code>[</code> to pick a column. Refer to same-row columns with <code>[@Column]</code>, and look up other tables with XLOOKUP.</p>}
          <div className="flex flex-wrap gap-2">
            <TextInput className="w-44" placeholder="Column name" value={calcName} onChange={e => setCalcName(e.target.value)} />
            <div className="relative min-w-[280px] flex-1">
              <input
                ref={formulaRef}
                className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 font-mono text-sm text-slate-800 outline-none focus:border-blue-400 focus:ring-1 focus:ring-blue-300"
                placeholder={`=[@${stats.find(c => c.type === 'number')?.name ?? 'Units'}] * 2`}
                value={calcFormula}
                onChange={handleFormulaChange}
                onKeyDown={handleFormulaKey}
                onBlur={() => setTimeout(() => setAcOpen(false), 150)}
                autoComplete="off"
                spellCheck={false}
              />
              {acOpen && acSuggestions.length > 0 && (
                <div className="absolute left-0 top-full z-50 mt-1 max-h-64 w-full overflow-auto rounded-lg border border-slate-200 bg-white py-1 shadow-xl">
                  {acSuggestions.map((sug, i) => (
                    <button
                      key={`${sug.tableId}:${sug.col}`}
                      type="button"
                      className={cx(
                        'flex w-full items-center gap-2 px-3 py-1.5 text-left text-sm',
                        i === acActive ? 'bg-blue-600 text-white' : 'hover:bg-slate-50 text-slate-800'
                      )}
                      onMouseDown={e => { e.preventDefault(); insertSuggestion(sug); }}
                      onMouseEnter={() => setAcActive(i)}
                    >
                      <span className="font-mono">
                        {sug.isCurrent ? `[@${sug.col}]` : `${sug.tableName}[@${sug.col}]`}
                      </span>
                      <span className={cx('ml-auto shrink-0 text-xs font-normal', i === acActive ? 'text-blue-200' : 'text-slate-400')}>
                        {sug.tableName}{sug.sheetName && sug.sheetName !== sug.tableName ? ` · ${sug.sheetName}` : ''}{sug.isCurrent ? ' (current table)' : ''}
                      </span>
                    </button>
                  ))}
                </div>
              )}
            </div>
            <Btn variant="primary" onClick={() => void addCalc()} disabled={!calcFormula.trim()}>Add column</Btn>
          </div>
        </div>

      <h3 className="mb-2 mt-6 text-sm font-semibold text-slate-800">Preview</h3>
      <div className="overflow-auto rounded-lg border border-slate-200 bg-white">
        <table className="text-xs">
          <thead className="bg-slate-50">
            <tr>
              {previewHeaders.map(h => (
                <th
                  key={h}
                  onContextMenu={e => {
                    e.preventDefault();
                    e.stopPropagation();
                    setDataMenu({ x: e.clientX, y: e.clientY, kind: 'column', colName: h });
                  }}
                  className="cursor-context-menu select-none whitespace-nowrap border-b border-slate-200 px-3 py-1.5 text-left font-semibold text-slate-600 hover:bg-slate-100"
                  title={`${h}: Right-click or long-press to rename or delete column`}
                >
                  {h}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {previewRows.map((row, r) => (
              <tr
                key={r}
                onContextMenu={e => {
                  e.preventDefault();
                  e.stopPropagation();
                  setDataMenu({ x: e.clientX, y: e.clientY, kind: 'row', rowIndex: r });
                }}
                className="cursor-context-menu border-b border-slate-100 hover:bg-slate-50/70 last:border-0"
                title={`Row ${r + 1}: Right-click or long-press to delete row line`}
              >
                {previewHeaders.map((_, c) => {
                  const v = row[c] ?? null;
                  return (
                    <td key={c} className={cx('whitespace-nowrap px-3 py-1', typeof v === 'number' ? 'text-right tabular-nums' : '', isError(v) && 'text-red-600')}>
                      {formatValue(v, previewFormats[c]).text}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
        {big && !bd.page && <div className="px-3 py-1.5 text-xs text-slate-500">{bd.error ?? <span className="animate-pulse">Reading the first rows…</span>}</div>}
        {rowCount > previewRows.length && previewRows.length > 0 && <div className="border-t border-slate-100 px-3 py-1.5 text-xs text-slate-500">Showing {previewRows.length} of {rowCount.toLocaleString()} rows.</div>}
      </div>
      {replaceFor && <ReplaceDialog table={table} column={replaceFor} onClose={() => setReplaceFor(null)} />}
      {dataMenu && <ContextMenu x={dataMenu.x} y={dataMenu.y} onClose={() => setDataMenu(null)} items={contextMenuItems} />}
    </div>
  );

  function report(n: number) { s().toast(n ? `Updated ${n} value${n === 1 ? '' : 's'}.` : 'Nothing to change.', n ? 'success' : 'info'); }
}

function ReplaceDialog({ table, column, onClose }: { table: Table; column: string; onClose: () => void }) {
  const [find, setFind] = useState('');
  const [rep, setRep] = useState('');
  return (
    <Modal title={`Replace values in ${column}`} onClose={onClose} width={400} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={!find} onClick={() => {
      onClose();
      // a big table's values are replaced in DuckDB, in every row
      if (table.big) { void transformBig(table.id, column, 'replace', { find, replace: rep }); return; }
      const n = useStore.getState().transformColumn(table.id, column, 'replace', { find, replace: rep }); useStore.getState().toast(`Replaced in ${n} cell${n === 1 ? '' : 's'}.`, 'success');
    }}>Replace</Btn></>}>
      <div className="space-y-3">
        <Field label="Find"><TextInput autoFocus value={find} onChange={e => setFind(e.target.value)} /></Field>
        <Field label="Replace with"><TextInput value={rep} onChange={e => setRep(e.target.value)} /></Field>
      </div>
    </Modal>
  );
}

const typeLabel = (t: ColType) => ({ number: 'Number', date: 'Date', text: 'Text', bool: 'True/False' }[t]);

// ── Relationships ────────────────────────────────────────────────────────

function Relationships() {
  const tables = useStore(s => s.wb.tables);
  const rels = useStore(s => s.wb.relationships);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const [fromT, setFromT] = useState(''), [fromC, setFromC] = useState(''), [toT, setToT] = useState(''), [toC, setToC] = useState('');
  const [selRel, setSelRel] = useState<string | undefined>();
  const editing = rels.find(r => r.id === selRel);
  const s = useStore.getState;
  const headers = (tid: string) => model.dataset(tid)?.headers ?? [];
  const tname = (id: string) => tables.find(t => t.id === id)?.name ?? '?';

  // links the data supports: values found in another table's unique column, names that agree
  const suggestions = useMemo(() => suggestRelationships(model, rels), [tables, rels, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps

  const validation = useMemo(() => {
    if (!fromT || !fromC || !toT || !toC) return null;
    if (fromT === toT) return { ok: false, msg: 'Pick two different tables.' };
    const u = uniqueness(model, toT, toC);
    if (u.unique) return { ok: true, msg: `One ${tname(toT)} row per ${toC}; many ${tname(fromT)} rows can point to it.` };
    const uf = uniqueness(model, fromT, fromC);
    if (uf.unique) return { ok: false, swap: true, msg: `${tname(toT)}[${toC}] has duplicate values, but ${tname(fromT)}[${fromC}] is unique. Swap the direction.` };
    return { ok: true, manyToMany: true, msg: `Neither column has unique values, so this will be a many to many relationship (filters match on the shared values).` };
  }, [fromT, fromC, toT, toC, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps

  return (
    <div className="min-h-0 flex-1 overflow-auto p-3 sm:p-5">
      <p className="mb-4 max-w-3xl text-sm text-slate-600">Relationships connect a <b>many</b> side (e.g. Sales, one row per order) to a <b>one</b> side (e.g. Customers, one row per customer). Then filters and categories from Customers apply to Sales in pivots and reports, with no VLOOKUP needed.</p>
      <ModelDiagram selected={selRel} onSelect={setSelRel} onCalendar={() => useDataNav.getState().set({ calendar: true })} />
      {editing && <RelationshipEditor key={editing.id} rel={editing} onClose={() => setSelRel(undefined)} />}
      {suggestions.length > 0 && (
        <div className="mb-4 rounded-lg border border-blue-200 bg-blue-50/60 p-3">
          <div className="mb-2 flex items-center gap-2 text-sm font-semibold text-blue-900"><Sparkles className="h-4 w-4" />Suggested relationships (Autodetect)
            {suggestions.length > 1 && <Btn size="sm" className="ml-auto" onClick={() => {
              // one undo step for all of them; only one active relationship between two tables
              s().commit('Autodetect relationships', wb => {
                const out = [...wb.relationships];
                for (const sg of suggestions) {
                  const pair = [sg.fromTable, sg.toTable].sort().join();
                  const active = sg.active && !out.some(r => r.active && [r.fromTable, r.toTable].sort().join() === pair);
                  out.push({ id: newId('rel'), fromTable: sg.fromTable, fromColumn: sg.fromColumn, toTable: sg.toTable, toColumn: sg.toColumn, active, ...(sg.oneToOne ? { cardinality: 'oneToOne' as const } : {}) });
                }
                return { ...wb, relationships: out };
              });
              s().toast(`Added ${suggestions.length} relationships. Ctrl+Z takes them all back.`, 'success');
            }}>Add all {suggestions.length}</Btn>}
          </div>
          {suggestions.map((sg, i) => (
            <div key={i} className="flex items-center gap-2 py-1 text-sm">
              <span className="font-mono text-xs">{tname(sg.fromTable)}[{sg.fromColumn}]</span><ArrowRight className="h-3.5 w-3.5 text-slate-400" /><span className="font-mono text-xs">{tname(sg.toTable)}[{sg.toColumn}]</span>
              <span className="text-xs text-slate-500">{Math.round(sg.overlap * 100)}% of values match</span>
              <Btn size="sm" className="ml-auto" onClick={() => s().addRelationship({ fromTable: sg.fromTable, fromColumn: sg.fromColumn, toTable: sg.toTable, toColumn: sg.toColumn, active: sg.active, ...(sg.oneToOne ? { cardinality: 'oneToOne' as const } : {}) })}>Add</Btn>
            </div>
          ))}
        </div>
      )}
      <div className="mb-4 overflow-x-auto overscroll-x-contain rounded-lg border border-slate-200 bg-white">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-left text-xs font-semibold uppercase tracking-wide text-slate-500"><tr><th className="px-3 py-2">From (many)</th><th /><th className="px-3 py-2">To (one)</th><th className="hidden px-3 py-2 sm:table-cell">Cardinality</th><th className="hidden px-3 py-2 sm:table-cell">Filters</th><th className="px-3 py-2">Active</th><th /></tr></thead>
          <tbody>
            {rels.map(r => <RelRow key={r.id} r={r} tname={tname} selected={r.id === selRel} onEdit={() => setSelRel(r.id === selRel ? undefined : r.id)} />)}
            {!rels.length && <tr><td colSpan={7} className="px-3 py-4 text-center text-sm text-slate-500">No relationships yet.</td></tr>}
          </tbody>
        </table>
      </div>
      <div className="rounded-lg border border-slate-200 bg-white p-4">
        <h3 className="mb-3 text-sm font-semibold text-slate-800">New relationship</h3>
        <div className="grid items-end gap-2 md:grid-cols-[1fr_1fr_auto_1fr_1fr_auto]">
          <Field label="Many side table"><Select value={fromT} onChange={v => { setFromT(v); setFromC(''); }} placeholder="Table…" options={tables.map(t => ({ value: t.id, label: t.name }))} /></Field>
          <Field label="Column"><Select value={fromC} onChange={v => { setFromC(v); if (!toC && toT) { const m = headers(toT).find(h => h.toLowerCase() === v.toLowerCase()); if (m) setToC(m); } }} placeholder="Column…" options={headers(fromT).map(h => ({ value: h, label: h }))} /></Field>
          <ArrowRight className="mb-2 h-4 w-4 text-slate-400" />
          <Field label="One side table"><Select value={toT} onChange={v => { setToT(v); const m = headers(v).find(h => h.toLowerCase() === fromC.toLowerCase()); setToC(m ?? ''); }} placeholder="Table…" options={tables.filter(t => t.id !== fromT).map(t => ({ value: t.id, label: t.name }))} /></Field>
          <Field label="Column"><Select value={toC} onChange={setToC} placeholder="Column…" options={headers(toT).map(h => ({ value: h, label: h }))} /></Field>
          <Btn variant="primary" disabled={!validation?.ok} onClick={() => { s().addRelationship({ fromTable: fromT, fromColumn: fromC, toTable: toT, toColumn: toC, active: !rels.some(r => r.active && [r.fromTable, r.toTable].sort().join() === [fromT, toT].sort().join()), ...(validation?.manyToMany ? { cardinality: 'manyToMany' as const } : {}) }); setFromC(''); setToC(''); }}>Create</Btn>
        </div>
        {validation && (
          <p className={cx('mt-2 flex items-center gap-1.5 text-xs', validation.ok && !validation.manyToMany ? 'text-emerald-700' : 'text-amber-700')}>
            {validation.ok && !validation.manyToMany ? <CheckCircle2 className="h-3.5 w-3.5" /> : <AlertTriangle className="h-3.5 w-3.5" />}{validation.msg}
            {validation.swap && <button type="button" className="ml-1 text-blue-600 underline" onClick={() => { setFromT(toT); setFromC(toC); setToT(fromT); setToC(fromC); }}>Swap</button>}
          </p>
        )}
      </div>
    </div>
  );
}

function RelRow({ r, tname, selected, onEdit }: { r: Relationship; tname: (id: string) => string; selected: boolean; onEdit: () => void }) {
  const s = useStore.getState;
  const both = r.crossFilter === 'both' || r.cardinality === 'oneToOne';
  const [menu, setMenu] = useState<{ x: number; y: number } | null>(null);
  return (
    <tr className={cx('cursor-default border-t border-slate-100', selected && 'bg-blue-50/60')} title="Double-click to edit, right-click for options"
      onDoubleClick={() => { if (!selected) onEdit(); }} onContextMenu={e => { e.preventDefault(); setMenu({ x: e.clientX, y: e.clientY }); }}>
      {menu && <td className="hidden"><ContextMenu x={menu.x} y={menu.y} items={relationshipMenu(r, () => { if (!selected) onEdit(); }, tname)} onClose={() => setMenu(null)} /></td>}
      <td className="px-3 py-2 font-mono text-xs">{tname(r.fromTable)}[{r.fromColumn}]</td>
      <td className="text-slate-400"><ArrowRight className="h-3.5 w-3.5" /></td>
      <td className="px-3 py-2 font-mono text-xs">{tname(r.toTable)}[{r.toColumn}]</td>
      <td className="hidden px-3 py-2 text-xs text-slate-600 sm:table-cell">{CARD_LABEL[r.cardinality ?? 'manyToOne']}</td>
      <td className="hidden px-3 py-2 text-xs text-slate-600 sm:table-cell">{both ? 'Both ways' : 'Single'}</td>
      <td className="px-3 py-2"><Checkbox checked={r.active} onChange={b => s().updateRelationship(r.id, { active: b })} label="" /></td>
      <td className="whitespace-nowrap px-2 text-right">
        <button type="button" className="rounded px-1.5 py-0.5 text-xs text-blue-700 hover:bg-blue-50" onClick={onEdit}>Edit</button>
        <button type="button" className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600" onClick={() => s().deleteRelationship(r.id)} aria-label="Delete relationship"><Trash2 className="h-4 w-4" /></button>
      </td>
    </tr>
  );
}

// ── Measures ─────────────────────────────────────────────────────────────


function Measures() {
  const measures = useStore(s => s.wb.measures);
  const tables = useStore(s => s.wb.tables);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const [selId, setSelId] = useState<string | 'new' | undefined>(measures[0]?.id ?? 'new');
  const [whatIf, setWhatIf] = useState(false);
  const sel = measures.find(m => m.id === selId);
  const values = useMemo(() => new Map(measures.map(m => [m.id, model.evalMeasure(m, [])])), [measures, model, gen]);
  return (
    <div className="flex min-h-0 flex-1 flex-col md:flex-row">
      <aside className="max-h-48 w-full shrink-0 overflow-auto border-b border-slate-200 bg-slate-50 p-2 md:max-h-none md:w-72 md:border-b-0 md:border-r">
        <Btn size="sm" variant="primary" className="mb-1 w-full" onClick={() => setSelId('new')}><Plus className="h-3.5 w-3.5" />New measure</Btn>
        <Btn size="sm" className="mb-1 w-full border border-violet-200 bg-violet-50 text-violet-700 hover:bg-violet-100" onClick={() => useUi.getState().open('derivedKpi')}><Calculator className="h-3.5 w-3.5 text-violet-600" />+ Create Derived KPI</Btn>
        <Btn size="sm" className="mb-2 w-full" onClick={() => setWhatIf(true)}>What-if parameter</Btn>
        {whatIf && <WhatIfDialog onClose={() => setWhatIf(false)} onMade={id => { setWhatIf(false); setSelId(id); }} />}
        {[...tables.map(t => ({ id: t.id, name: t.name })), { id: '', name: 'Other' }].map(t => {
          const ms = measures.filter(m => (t.id ? m.tableId === t.id : !tables.some(x => x.id === m.tableId)));
          if (!ms.length) return null;
          // display folders nest with backslashes or slashes: Financials \ Margins
          const folders = [...new Set(ms.map(m => folderPath(m.folder)))].sort((a, b) => (a === '' ? -1 : b === '' ? 1 : a.localeCompare(b)));
          return (
            <div key={t.id || 'other'} className="mb-2">
              <div className="px-2 py-1 text-[11px] font-semibold uppercase tracking-wide text-slate-500">{t.name}</div>
              {folders.map(f => (
                <div key={f}>
                  {f && <div className="flex items-center gap-1.5 px-2 pb-0.5 pt-1 text-xs font-medium text-slate-600"><Folder className="h-3.5 w-3.5 shrink-0 text-amber-500" /><span className="truncate">{f}</span></div>}
                  {ms.filter(m => folderPath(m.folder) === f).map(m => {
                    const v = values.get(m.id) ?? null;
                    return (
                      <button type="button" key={m.id} onClick={() => setSelId(m.id)} title={daxEnglish(m.formula, { isMeasure: n => measures.some(x => x.name.toLowerCase() === n.toLowerCase()) }) ?? m.formula} className={cx('mb-0.5 flex w-full items-center gap-2 rounded-md px-2 py-1.5 text-left text-sm', m.id === selId ? 'bg-blue-600 text-white' : 'text-slate-700 hover:bg-slate-200/70')} style={f ? { paddingLeft: 20 } : undefined}>
                        <Calculator className="h-3.5 w-3.5 shrink-0" /><span className="flex-1 truncate">{m.name}</span>
                        <span className={cx('text-xs tabular-nums', m.id === selId ? 'text-white' : isError(v) ? 'text-red-600' : 'text-slate-500')}>{formatValue(v, m.format ?? '#,##0.##').text}</span>
                      </button>
                    );
                  })}
                </div>
              ))}
            </div>
          );
        })}
        {!measures.length && <p className="px-2 text-xs text-slate-500">Measures are reusable calculations, like <code>SUM(Sales[Revenue])</code>, that recalculate for every filter, slicer, row and column they're used in.</p>}
      </aside>
      <MeasureEditor key={selId ?? 'none'} measure={sel} onSaved={id => setSelId(id)} onDeleted={() => setSelId(measures.find(m => m.id !== selId)?.id ?? 'new')} />
    </div>
  );
}

/** A display folder as shown and typed: parts joined with " / " (stored with backslashes, like Power BI). */
const folderPath = (f?: string) => (f ?? '').split(/[\\/]/).map(x => x.trim()).filter(Boolean).join(' / ');

function MeasureEditor({ measure, onSaved, onDeleted }: { measure?: Measure; onSaved: (id: string) => void; onDeleted: () => void }) {
  const tables = useStore(s => s.wb.tables);
  const measures = useStore(s => s.wb.measures);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const currency = useStore(s => s.wb.settings.currency);
  const [name, setName] = useState(measure?.name ?? '');
  const [tableId, setTableId] = useState(measure?.tableId ?? tables[0]?.id ?? '');
  const [formula, setFormula] = useState(measure?.formula ?? '');
  const [format, setFormat] = useState(measure?.format ?? '#,##0.00');
  const [folder, setFolder] = useState(folderPath(measure?.folder));
  const [description, setDescription] = useState(measure?.description ?? '');
  const folders = [...new Set(measures.map(m => folderPath(m.folder)).filter(Boolean))].sort();
  const t = tables.find(x => x.id === tableId);
  const ds = t ? model.dataset(t.id) : null;
  const firstNum = ds?.headers.find((_, i) => ds.types[i] === 'number') ?? ds?.headers[0] ?? 'Column';
  const preview: Value = useMemo(() => (formula.trim() ? model.evalMeasure(formula, []) : null), [formula, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  const nameClash = measures.some(m => m.id !== measure?.id && m.name.toLowerCase() === name.trim().toLowerCase());
  const insert = (text: string) => setFormula(f => (f ? f + (f.endsWith(' ') || f.endsWith('(') ? '' : ' ') : '') + text);
  const area = useRef<DaxEditorHandle>(null);
  const [caret, setCaret] = useState(0);
  const [quick, setQuick] = useState(false);
  const fill = (n: string, f: string, fmt?: string) => { if (!name.trim() || !measure) setName(n); setFormula(f); if (fmt) setFormat(fmt); };
  const pick = (from: number, text: string) => {
    const next = formula.slice(0, from) + text + formula.slice(caret);
    setFormula(next);
    const at = from + text.length;
    requestAnimationFrame(() => { area.current?.setCaret(at); setCaret(at); });
  };
  const save = () => {
    const s = useStore.getState();
    const extra = { folder: folderPath(folder).replace(/ \/ /g, '\\') || undefined, description: description.trim() || undefined };
    if (measure) { s.updateMeasure(measure.id, { name: name.trim(), tableId, formula: formula.replace(/^=/, ''), format, ...extra }); onSaved(measure.id); }
    else { const m = s.addMeasure({ name: name.trim(), tableId, formula: formula.replace(/^=/, ''), format, ...extra }); onSaved(m.id); }
    s.toast(`Measure "${name.trim()}" saved. Use it in pivots and reports.`, 'success');
  };
  return (
    <div className="min-w-0 flex-1 overflow-auto p-3 sm:p-5">
      <h2 className="mb-4 text-lg font-semibold text-slate-900">{measure ? 'Edit measure' : 'New measure'}</h2>
      {!measure && <DescribeMeasure onMade={m => fill(m.name, m.formula, formatFor(m.format))} />}
      {quick && <QuickMeasureDialog onClose={() => setQuick(false)} onUse={(n, f, fmt) => { fill(n, f, fmt); setQuick(false); }} />}
      <div className="grid max-w-3xl gap-3 md:grid-cols-3">
        <Field label="Name"><TextInput value={name} onChange={e => setName(e.target.value)} placeholder="e.g. Total Revenue" autoFocus={!measure} /></Field>
        <Field label="Home table"><Select value={tableId} onChange={setTableId} options={tables.map(x => ({ value: x.id, label: x.name }))} /></Field>
        <Field label="Format">
          <Select value={format} onChange={setFormat} options={[{ value: '#,##0', label: 'Whole number' }, { value: '#,##0.00', label: 'Decimal' }, { value: `"${currency}"#,##0`, label: `Currency (${currency})` }, { value: `"${currency}"#,##0.00`, label: `Currency (${currency}, 2 dp)` }, { value: '0.0%', label: 'Percentage' }, { value: 'General', label: 'General' }].concat(format && ![`#,##0`, '#,##0.00', `"${currency}"#,##0`, `"${currency}"#,##0.00`, '0.0%', 'General'].includes(format) ? [{ value: format, label: format }] : [])} />
        </Field>
      </div>
      <div className="mt-3 grid max-w-3xl gap-3 md:grid-cols-3">
        <Field label="Display folder" hint="Nest with a slash, e.g. Financials / Margins">
          <TextInput value={folder} onChange={e => setFolder(e.target.value)} list="meebi-measure-folders" placeholder="No folder" />
          <datalist id="meebi-measure-folders">{folders.map(f => <option key={f} value={f} />)}</datalist>
        </Field>
        <div className="md:col-span-2"><Field label="Description"><TextInput value={description} onChange={e => setDescription(e.target.value)} placeholder="What this measure means (shown in Power BI too)" /></Field></div>
      </div>
      <div className="mt-3 max-w-3xl">
        <Field group label="Formula (DAX & Cell Expressions)" hint={<>Aggregate columns with <code>SUM(Table[Column])</code>, reuse measures with <code>[Measure]</code>, or compute directly from sheet cells like <code>A1 * B2</code> or <code>SUM(A1:A20)</code>. Cell references adjust automatically when rows or columns are inserted.</>}>
          <DaxEditor ref={area} value={formula} onChange={setFormula} onCaret={setCaret} rows={5} placeholder={`SUM(${t?.name ?? 'Sales'}[${firstNum}])`} />
          <DaxSuggest text={formula} caret={caret} onPick={pick} />
        </Field>
        <div className="mt-2 flex flex-wrap items-center gap-1.5">
          <Btn size="sm" onClick={() => setQuick(true)}>Quick measure</Btn>
          <Menu trigger={() => <Btn size="sm">Insert column</Btn>} items={() => tables.map(x => ({ label: x.name, submenu: (model.dataset(x.id)?.headers ?? []).map(h => ({ label: h, onClick: () => insert(`${x.name}[${h}]`) })) }))} />
          <Menu trigger={() => <Btn size="sm" disabled={!measures.length}>Insert measure</Btn>} items={measures.filter(m => m.id !== measure?.id).map(m => ({ label: m.name, onClick: () => insert(`[${m.name}]`) }))} />
          <button type="button" onClick={() => insert('Sheet1!A1 * Sheet1!B2')} title="Derived cell KPI example: cell A1 multiplied by B2" className="rounded bg-violet-50 px-2 py-1 font-mono text-xs text-violet-700 hover:bg-violet-100">+ Cell A1*B2</button>
          <button type="button" onClick={() => insert('SUM(Sheet1!A1:A20)')} title="Derived range KPI example: sum of cells A1 through A20" className="rounded bg-violet-50 px-2 py-1 font-mono text-xs text-violet-700 hover:bg-violet-100">+ Range SUM(A1:A20)</button>
          {['SUM(', 'COUNTROWS(', 'DISTINCTCOUNT(', 'DIVIDE(', 'CALCULATE(', 'FILTER(', 'ALL(', 'SUMX(', 'RANKX(', 'TOTALYTD('].map(fn => <button type="button" key={fn} onClick={() => insert(fn)} className="rounded bg-slate-100 px-2 py-1 font-mono text-xs text-slate-700 hover:bg-slate-200">{fn.slice(0, -1)}</button>)}
        </div>
        <div className={cx('mt-4 rounded-lg border px-4 py-3', isError(preview) ? 'border-red-200 bg-red-50' : 'border-slate-200 bg-slate-50')}>
          <div className="text-xs font-medium uppercase tracking-wide text-slate-500">Result with no filters</div>
          <div className={cx('mt-0.5 text-2xl font-semibold tabular-nums', isError(preview) ? 'text-red-700' : 'text-slate-900')}>
            {formula.trim() ? formatValue(preview, format).text || '(blank)' : 'Nothing yet'}
          </div>
          {isError(preview) && preview.detail && <div className="mt-1 text-xs text-red-700">{preview.detail}</div>}
        </div>
        <div className="mt-4 flex gap-2">
          <Btn variant="primary" onClick={save} disabled={!name.trim() || !formula.trim() || nameClash}>{measure ? 'Save changes' : 'Create measure'}</Btn>
          {measure && <Btn variant="ghost" className="text-red-600" onClick={async () => { if (await askConfirm(`Delete measure "${measure.name}"?`)) { useStore.getState().deleteMeasure(measure.id); onDeleted(); } }}><Trash2 className="h-4 w-4" />Delete</Btn>}
          {nameClash && <span className="self-center text-xs text-red-600">A measure with this name already exists.</span>}
        </div>
      </div>
    </div>
  );
}
