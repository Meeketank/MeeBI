import { useMemo, useState, useRef, useEffect } from 'react';
import { askConfirm, askText } from '../ask';
import { LayoutGrid, Plus, Trash2, ChevronRight, ChevronDown, FileSpreadsheet, Table2, AlertTriangle, PanelLeft, SlidersHorizontal, BarChart3, Pencil, Copy } from 'lucide-react';
import { useUi } from '../../store/ui';
import { useStore } from '../../store/store';
import type { PivotDef, Value, Raw } from '../../engine/types';
import { isError } from '../../engine/types';
import { runPivot, type PivotHeader } from '../../engine/query';
import { useBigPivot } from './bigPivot';
import { formatValue } from '../../engine/format';
import { FieldList, FieldWell } from '../fields';
import { FilterWell } from '../filters';
import { Btn, EditableText, EmptyState, Select, Checkbox, cx, Field, SidePane, ContextMenu, type MenuItem, SidePaneFoldButton, useIsMobile } from '../common';
import { newId } from '../../engine/address';
import { addSheet, setCells, setStyles, patchStyle } from '../../engine/workbook';
import { valueFormat } from '../../engine/pivotLayout';

/** Right-click menu for a pivot: rename, duplicate, delete. */
function pivotMenu(pivot: PivotDef, extra: MenuItem[] = []): MenuItem[] {
  const s = useStore.getState;
  return [
    { label: 'Rename…', icon: <Pencil className="h-4 w-4" />, onClick: async () => { const v = await askText('Rename pivot', pivot.name); if (v && v.trim()) s().updatePivot(pivot.id, { name: v.trim() }); } },
    { label: 'Duplicate', icon: <Copy className="h-4 w-4" />, onClick: () => {
      const names = new Set(s().wb.pivots.map(p => p.name.toLowerCase()));
      let name = `${pivot.name} (copy)`; for (let i = 2; names.has(name.toLowerCase()); i++) name = `${pivot.name} (copy ${i})`;
      const copy: PivotDef = { ...pivot, id: newId('pv'), name, place: undefined, out: undefined };
      s().commit('Duplicate pivot', wb => ({ ...wb, pivots: [...wb.pivots, copy] }));
      s().setActivePivot(copy.id);
    } },
    ...extra,
    pivot.place
      ? { label: 'Go to its sheet', icon: <FileSpreadsheet className="h-4 w-4" />, onClick: () => { const p = pivot.place!; useStore.setState(st => ({ view: 'sheet', activeSheetId: p.sheetId, selections: { ...st.selections, [p.sheetId]: { anchor: { r: p.r, c: p.c }, focus: { r: p.r, c: p.c } } } })); } }
      : { label: 'Put on a new sheet as a PivotTable', icon: <FileSpreadsheet className="h-4 w-4" />, onClick: () => s().placePivot(pivot.id, 'new') },
    { divider: true },
    { label: 'Delete', icon: <Trash2 className="h-4 w-4" />, danger: true, onClick: async () => { if (await askConfirm(`Delete pivot "${pivot.name}"?`, 'You can undo this with Ctrl+Z.')) s().deletePivot(pivot.id); } },
  ];
}

export function PivotView() {
  const pivots = useStore(s => s.wb.pivots);
  const tables = useStore(s => s.wb.tables);
  const activeId = useStore(s => s.activePivotId);
  const pivot = pivots.find(p => p.id === activeId) ?? pivots[0];
  const [newTable, setNewTable] = useState('');
  const pane = useUi(u => u.pane);
  const s = useStore.getState;
  const [menu, setMenu] = useState<{ x: number; y: number; pivot: PivotDef } | null>(null);

  const [selectedPivotIds, setSelectedPivotIds] = useState<Set<string>>(new Set(pivot?.id ? [pivot.id] : []));
  const lastClickedIndex = useRef<number>(0);

  useEffect(() => {
    if (pivot?.id && !selectedPivotIds.has(pivot.id) && selectedPivotIds.size <= 1) {
      setSelectedPivotIds(new Set([pivot.id]));
    }
  }, [pivot?.id]);

  const handlePivotClick = (p: PivotDef, idx: number, e: React.MouseEvent) => {
    if (e.ctrlKey || e.metaKey) {
      setSelectedPivotIds(prev => {
        const next = new Set(prev);
        if (next.has(p.id)) {
          if (next.size > 1) next.delete(p.id);
        } else {
          next.add(p.id);
        }
        return next;
      });
      s().setActivePivot(p.id);
      lastClickedIndex.current = idx;
    } else if (e.shiftKey) {
      const from = Math.min(lastClickedIndex.current, idx);
      const to = Math.max(lastClickedIndex.current, idx);
      const inRange = pivots.slice(from, to + 1).map(x => x.id);
      setSelectedPivotIds(new Set(inRange));
      s().setActivePivot(p.id);
    } else {
      setSelectedPivotIds(new Set([p.id]));
      s().setActivePivot(p.id);
      lastClickedIndex.current = idx;
    }
  };

  const deleteBatch = async () => {
    if (!selectedPivotIds.size) return;
    if (await askConfirm(`Delete ${selectedPivotIds.size} selected pivot tables?`, 'You can undo this with Ctrl+Z.')) {
      selectedPivotIds.forEach(id => s().deletePivot(id));
      setSelectedPivotIds(new Set());
    }
  };

  if (!tables.length) {
    return (
      <div className="flex min-h-0 flex-1 items-center justify-center bg-white p-6">
        <EmptyState icon={<LayoutGrid className="h-6 w-6" />} title="Pivot tables need a table"
          action={<Btn variant="primary" onClick={() => s().setView('sheet')}>Go to sheets</Btn>}>
          Select your data in a sheet and press <b>Ctrl+T</b> (Insert &gt; Table), or import an Excel/CSV file. Tables are detected automatically.
        </EmptyState>
      </div>
    );
  }

  return (
    <div className="flex min-h-0 flex-1">
      <SidePane side="left" width={240} open={pane === 'left'} onClose={() => useUi.getState().setPane(null)} title="Pivot tables" className="flex flex-col bg-slate-50" foldKey="pivot-left">
        <div className="border-b border-slate-200 p-3">
          <div className="mb-2 text-xs font-semibold uppercase tracking-wide text-slate-500">Pivot tables</div>
          <div className="flex gap-1">
            <Select value={newTable} onChange={setNewTable} placeholder="Source table…" options={tables.map(t => ({ value: t.id, label: t.name }))} className="h-7 text-xs" />
            <Btn size="sm" variant="primary" disabled={!newTable && !tables[0]} onClick={() => s().addPivot(newTable || tables[0].id)} title="New pivot"><Plus className="h-3.5 w-3.5" /></Btn>
          </div>
        </div>
        <div className="flex-1 overflow-auto p-2">
          {pivots.map((p, idx) => {
            const isSelected = selectedPivotIds.has(p.id);
            const isActive = p.id === pivot?.id;
            return (
              <button
                type="button"
                key={p.id}
                title="Ctrl+Click to multi-select, Shift+Click to range select. Right-click for options."
                onClick={e => handlePivotClick(p, idx, e)}
                onContextMenu={e => {
                  e.preventDefault();
                  if (!selectedPivotIds.has(p.id)) {
                    setSelectedPivotIds(new Set([p.id]));
                    s().setActivePivot(p.id);
                  }
                  setMenu({ x: e.clientX, y: e.clientY, pivot: p });
                }}
                className={cx(
                  'mb-1 flex w-full items-center justify-between rounded-md px-2 py-1.5 text-left text-sm transition-colors',
                  isActive
                    ? 'bg-blue-600 text-white font-medium shadow-sm'
                    : isSelected
                    ? 'bg-blue-100 text-blue-900 border border-blue-300 font-medium'
                    : 'text-slate-700 hover:bg-slate-200/70'
                )}
              >
                <div className="flex items-center gap-2 truncate">
                  <LayoutGrid className={cx('h-4 w-4 shrink-0', isActive ? 'text-white' : isSelected ? 'text-blue-600' : 'text-slate-500')} />
                  <span className="truncate">{p.name}</span>
                </div>
                {selectedPivotIds.size > 1 && (
                  <input
                    type="checkbox"
                    checked={isSelected}
                    onChange={() => {}}
                    className="h-3.5 w-3.5 rounded border-slate-300 text-blue-600"
                  />
                )}
              </button>
            );
          })}
          {!pivots.length && <p className="px-2 text-xs text-slate-500">Pick a source table and click + to create a pivot.</p>}
        </div>

        {/* Multi-selection batch action bar */}
        {selectedPivotIds.size > 1 && (
          <div className="border-t border-slate-200 bg-blue-50/80 p-2.5 text-xs animate-in fade-in duration-150">
            <div className="flex items-center justify-between mb-1.5 font-medium text-blue-900">
              <span>{selectedPivotIds.size} pivot tables selected</span>
              <button
                type="button"
                onClick={() => setSelectedPivotIds(new Set([pivot?.id].filter(Boolean) as string[]))}
                className="text-slate-500 hover:text-slate-800 text-[11px] underline"
              >
                Clear
              </button>
            </div>
            <Btn size="sm" variant="danger" className="w-full justify-center gap-1" onClick={deleteBatch}>
              <Trash2 className="h-3.5 w-3.5" />Delete {selectedPivotIds.size} Selected
            </Btn>
          </div>
        )}
      </SidePane>
      {menu && (
        <ContextMenu
          x={menu.x}
          y={menu.y}
          items={[
            ...(selectedPivotIds.size > 1 ? [
              {
                label: `Delete ${selectedPivotIds.size} selected pivots`,
                icon: <Trash2 className="h-4 w-4" />,
                danger: true,
                onClick: deleteBatch,
              },
              { divider: true as const },
            ] : []),
            ...pivotMenu(menu.pivot),
          ]}
          onClose={() => setMenu(null)}
        />
      )}
      {pivot ? <PivotEditor key={pivot.id} pivot={pivot} /> : (
        <div className="flex min-h-0 flex-1 items-center justify-center bg-white p-6">
          <EmptyState icon={<LayoutGrid className="h-6 w-6" />} title="Create your first pivot table" action={<Btn variant="primary" onClick={() => s().addPivot(tables[0].id)}><Plus className="h-4 w-4" />New pivot from {tables[0].name}</Btn>}>
            Summarise thousands of rows by any combination of fields, with subtotals, grand totals and % of total.
          </EmptyState>
        </div>
      )}
    </div>
  );
}

function PivotEditor({ pivot }: { pivot: PivotDef }) {
  const mobile = useIsMobile();
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const tables = useStore(s => s.wb.tables);
  const upd = (p: Partial<PivotDef>) => useStore.getState().updatePivot(pivot.id, p);
  const big = useBigPivot(pivot, JSON.stringify(pivot));
  const memo = useMemo(() => (big.active && big.res ? null : runPivot(model, pivot)), [model, pivot, gen, big.active, big.res]); // eslint-disable-line react-hooks/exhaustive-deps
  const result = big.res ?? memo!;
  const [collapsed, setCollapsed] = useState<Set<string>>(new Set());
  const table = tables.find(t => t.id === pivot.tableId);
  const pane = useUi(u => u.pane);
  const [menu, setMenu] = useState<{ x: number; y: number } | null>(null);

  const fmtFor = (vi: number) => (pivot.values[vi] ? valueFormat(model, pivot, pivot.values[vi]) : '#,##0.##');
  const keyPath = (h: PivotHeader) => h.keys.map(k => k.key).join('\u0001');
  const visibleRows = result.rows.map((h, i) => ({ h, i })).filter(({ h }) => {
    // hidden when any ancestor group is collapsed
    for (let l = 1; l < h.keys.length; l++) if (collapsed.has(h.keys.slice(0, l).map(k => k.key).join('\u0001'))) return false;
    return true;
  });

  const nv = Math.max(1, pivot.values.length);
  const colLabel = (h: PivotHeader) => (h.kind === 'grand' ? (pivot.cols.length ? 'Grand total' : '') : h.keys.map(k => k.label).join(' / ') + (h.kind === 'subtotal' ? ' total' : ''));

  const toSheet = () => {
    const out: Raw[][] = [];
    const header: Raw[] = [pivot.rows.map(r => model.fieldLabel(r)).join(' / ') || ''];
    for (const ch of result.cols) for (let vi = 0; vi < nv; vi++) header.push([colLabel(ch), pivot.values[vi] ? model.fieldLabel(pivot.values[vi]) : ''].filter(Boolean).join(', ') || 'Value');
    out.push(header);
    for (let i = 0; i < result.rows.length; i++) {
      const rh = result.rows[i];
      const row: Raw[] = [rh.kind === 'grand' ? 'Grand total' : '  '.repeat(rh.level) + (rh.keys[rh.keys.length - 1]?.label ?? '')];
      result.cols.forEach((_, j) => { for (let vi = 0; vi < nv; vi++) { const v = result.cells[i][j][vi]; row.push(isError(v) ? v.code : (v as Raw)); } });
      out.push(row);
    }
    const s = useStore.getState();
    let createdId = '';
    s.commit('Pivot to sheet', wb => {
      const r = addSheet(wb, `Pivot ${pivot.name}`.slice(0, 31), []);
      createdId = r.sheet.id;
      let sheet = setCells(r.sheet, out.flatMap((row, i) => row.map((v, j) => ({ r: i, c: j, v }))));
      sheet = setStyles(sheet, { r1: 0, c1: 0, r2: 0, c2: out[0].length - 1 }, patchStyle({ b: true, bg: '#dbe5f5' }));
      sheet = setStyles(sheet, { r1: 1, c1: 1, r2: out.length - 1, c2: out[0].length - 1 }, patchStyle({ nf: fmtFor(0) }));
      result.rows.forEach((h, i) => { if (h.kind !== 'item') sheet = setStyles(sheet, { r1: i + 1, c1: 0, r2: i + 1, c2: out[0].length - 1 }, patchStyle({ b: true })); });
      sheet = { ...sheet, colWidths: { 0: 220 } };
      return { ...r.wb, sheets: r.wb.sheets.map(x => (x.id === sheet.id ? sheet : x)) };
    });
    s.setActiveSheet(createdId);
    s.toast('Pivot copied to a new sheet as values.', 'success');
  };

  const pivotChart = () => {
    const s = useStore.getState();
    if (!s.wb.reports.length) s.addReport(); else if (!s.activeReportId) s.setActiveReport(s.wb.reports[0].id);
    const multiValues = pivot.values.length > 1;
    s.setView('report');
    s.addVisual({
      type: pivot.cols.length && !multiValues ? 'stackedColumn' : 'column',
      title: pivot.name,
      category: pivot.rows.slice(0, 1),
      series: multiValues ? undefined : pivot.cols[0],
      values: multiValues ? pivot.values : pivot.values.slice(0, 1),
      filters: pivot.filters,
      format: { showLegend: true },
    });
    s.toast('Pivot chart added to the report. Click its bars to cross-filter the page.', 'success');
  };

  return (
    <div className="flex min-w-0 flex-1">
      <div className="flex min-w-0 flex-1 flex-col">
        <div className="flex flex-wrap items-center gap-2 border-b border-slate-200 bg-white px-2 py-2 sm:px-4">
          <button type="button" className={cx('rounded p-1.5 text-slate-600 hover:bg-slate-100', !mobile && 'hidden')} aria-label="Pivot tables" onClick={() => useUi.getState().setPane('left')}><PanelLeft className="h-4 w-4" /></button>
          <EditableText value={pivot.name} onChange={v => upd({ name: v })} className="text-base font-semibold text-slate-900" inputClassName="text-base" />
          <span className="flex items-center gap-1 text-xs text-slate-500"><Table2 className="h-3.5 w-3.5" />
            <select aria-label="Source table" value={pivot.tableId} onChange={e => upd({ tableId: e.target.value })} className="rounded border border-transparent bg-transparent py-0.5 text-xs hover:border-slate-300">
              {tables.map(t => <option key={t.id} value={t.id}>{t.name}</option>)}
            </select>
          </span>
          <div className="flex-1" />
          <Btn size="sm" variant="primary" className={mobile ? undefined : 'hidden'} onClick={() => useUi.getState().setPane('right')}><SlidersHorizontal className="h-3.5 w-3.5" />Fields</Btn>
          <Btn size="sm" onClick={pivotChart} disabled={!pivot.values.length} title="Pivot chart: an interactive chart of this pivot in a report"><BarChart3 className="h-3.5 w-3.5" /><span className="hidden sm:inline">Pivot chart</span></Btn>
          <Btn size="sm" onClick={toSheet} disabled={!result.rows.length} title="Copy to new sheet"><FileSpreadsheet className="h-3.5 w-3.5" /><span className="hidden sm:inline">Copy to new sheet</span></Btn>
          <Btn size="sm" variant="ghost" onClick={async () => { if (await askConfirm(`Delete pivot "${pivot.name}"?`)) useStore.getState().deletePivot(pivot.id); }} title="Delete pivot"><Trash2 className="h-3.5 w-3.5" /></Btn>
        </div>
        {menu && <ContextMenu x={menu.x} y={menu.y} onClose={() => setMenu(null)} items={pivotMenu(pivot, [
          { label: 'Copy to new sheet', icon: <FileSpreadsheet className="h-4 w-4" />, onClick: toSheet, disabled: !result.rows.length },
          { label: 'Pivot chart', icon: <BarChart3 className="h-4 w-4" />, onClick: pivotChart, disabled: !pivot.values.length },
        ])} />}
        <div className="flex min-h-0 flex-1 flex-col overflow-auto bg-white" onContextMenu={e => { e.preventDefault(); setMenu({ x: e.clientX, y: e.clientY }); }}>
          {!table && <p className="m-4 text-sm text-red-600">The source table was removed. Pick another source table.</p>}
          {result.error ? (
            <div className="m-4 flex items-start gap-2 rounded-md border border-amber-200 bg-amber-50 p-3 text-sm text-amber-900"><AlertTriangle className="mt-0.5 h-4 w-4" />{result.error}</div>
          ) : !pivot.rows.length && !pivot.cols.length && !pivot.values.length ? (
            <div className="flex min-h-0 flex-1 items-center justify-center p-6">
              <EmptyState icon={<LayoutGrid className="h-6 w-6" />} title="Build your pivot">Drag fields from the right into <b>Rows</b>, <b>Columns</b> and <b>Values</b>. Fields from related tables work too.</EmptyState>
            </div>
          ) : (
            // the table sits flush with the scroll area's edges: the row labels and headings stick to the
            // very edge, so no strip is left beside them for other cells to scroll through. Separate borders
            // (spacing 0) keep each sticky cell's own border on it while it stays put.
            <table className="border-separate border-spacing-0 text-[13px]">
              <thead className="sticky top-0 z-10">
                <tr>
                  <th rowSpan={nv > 1 ? 2 : 1} className="sticky left-0 z-20 min-w-[180px] border-b border-r border-slate-300 bg-slate-100 px-3 py-1.5 text-left font-semibold text-slate-700">
                    {pivot.rows.map(r => model.fieldLabel(r)).join(' / ') || 'Values'}
                  </th>
                  {result.cols.map((ch, j) => (
                    <th key={j} colSpan={nv} className={cx('border-b border-r border-slate-300 px-3 py-1.5 text-center font-semibold', ch.kind === 'grand' ? 'bg-blue-100 text-blue-900' : 'bg-slate-100 text-slate-700')}>{colLabel(ch) || (nv === 1 ? model.fieldLabel(pivot.values[0] ?? {}) : '')}</th>
                  ))}
                </tr>
                {nv > 1 && (
                  <tr>{result.cols.map((_, j) => pivot.values.map((v, vi) => <th key={`${j}-${vi}`} className="border-b border-r border-slate-300 bg-slate-50 px-3 py-1 text-right text-xs font-medium text-slate-600">{model.fieldLabel(v)}</th>))}</tr>
                )}
              </thead>
              <tbody>
                {visibleRows.map(({ h, i }) => {
                  const path = keyPath(h);
                  const isGroup = h.kind === 'subtotal';
                  const isGrand = h.kind === 'grand';
                  return (
                    <tr key={i} className={cx(isGrand ? 'bg-blue-50 font-semibold' : isGroup ? 'bg-slate-50 font-semibold' : 'hover:bg-slate-50')}>
                      <td className={cx('sticky left-0 z-[1] whitespace-nowrap border-b border-r border-slate-300 px-3 py-1', isGrand ? 'bg-blue-50' : isGroup ? 'bg-slate-50' : 'bg-white')} style={{ paddingLeft: 26 + h.level * 18 }}>
                        {isGroup && (
                          <button type="button" aria-label={collapsed.has(path) ? 'Expand' : 'Collapse'} aria-expanded={!collapsed.has(path)} className="-ml-5 mr-1 inline-flex align-middle text-slate-500 hover:text-slate-900" onClick={() => setCollapsed(c => { const n = new Set(c); if (n.has(path)) n.delete(path); else n.add(path); return n; })}>
                            {collapsed.has(path) ? <ChevronRight className="h-3.5 w-3.5" /> : <ChevronDown className="h-3.5 w-3.5" />}
                          </button>
                        )}
                        {isGrand ? 'Grand total' : h.keys[h.keys.length - 1]?.label}
                      </td>
                      {result.cols.map((ch, j) => pivot.values.length ? pivot.values.map((_, vi) => (
                        <td key={`${j}-${vi}`} className={cx('whitespace-nowrap border-b border-r border-slate-200 px-3 py-1 text-right tabular-nums', ch.kind === 'grand' && 'bg-blue-50/60 font-semibold')}>
                          {cellText(result.cells[i][j][vi], fmtFor(vi))}
                        </td>
                      )) : <td key={j} className="border-b border-r border-slate-200 px-3 py-1" />)}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
          {result.truncated && <p className="m-4 mt-2 text-xs text-amber-700">Showing a truncated result: too many combinations. Add filters or fewer fields.</p>}
        </div>
      </div>
      <SidePane side="right" width={288} open={pane === 'right'} onClose={() => useUi.getState().setPane(null)} title="Pivot fields" className="flex flex-col bg-white" foldKey="pivot-right">
        <div className="min-h-0 flex-[1_1_40%] overflow-hidden border-b border-slate-200 p-3">
          <div className="mb-2 flex items-center justify-between text-xs font-semibold uppercase tracking-wide text-slate-500">
            <span>Fields</span>
            <SidePaneFoldButton />
          </div>
          <div className="h-[calc(100%-24px)]"><FieldList /></div>
        </div>
        <div className="min-h-0 flex-[1_1_55%] overflow-auto p-3">
          <FilterWell label="Filters" filters={pivot.filters} onChange={filters => upd({ filters })} />
          <FieldWell label="Rows" role="category" fields={pivot.rows} onChange={rows => upd({ rows })} hint="e.g. Region, Product" />
          <FieldWell label="Columns" role="category" fields={pivot.cols} onChange={cols => upd({ cols })} hint="e.g. Year" />
          <FieldWell label="Values" role="value" fields={pivot.values} onChange={values => upd({ values })} hint="e.g. Sum of Revenue, or a measure" />
          <div className="space-y-2 border-t border-slate-100 pt-3">
            <Field label="Show values as">
              <Select value={pivot.valueDisplay ?? 'raw'} onChange={v => upd({ valueDisplay: v as PivotDef['valueDisplay'] })} options={[{ value: 'raw', label: 'No calculation' }, { value: 'pctGrand', label: '% of grand total' }, { value: 'pctRow', label: '% of row total' }, { value: 'pctCol', label: '% of column total' }]} />
            </Field>
            <Checkbox checked={pivot.showColTotals !== false} onChange={b => upd({ showColTotals: b })} label="Grand total row" />
            <Checkbox checked={pivot.showRowTotals !== false} onChange={b => upd({ showRowTotals: b })} label="Grand total column" />
            <Checkbox checked={pivot.showSubtotals} onChange={b => upd({ showSubtotals: b })} label="Column subtotals" />
          </div>
        </div>
      </SidePane>
    </div>
  );
}

function cellText(v: Value, fmt: string): string {
  if (v === null) return '';
  return formatValue(v, fmt).text;
}
