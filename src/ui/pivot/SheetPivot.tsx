// Excel-style PivotTables on a sheet: the Create PivotTable dialog (Insert > PivotTable) and the
// PivotTable Fields pane that appears on the right while a cell inside a pivot is selected.

import { useEffect, useMemo, useRef, useState } from 'react';
import { LayoutGrid, RefreshCw, SlidersHorizontal, Trash2, X, MoveRight, ExternalLink } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import type { DateLevel, FieldRef, PivotDef, PivotShowAs, ShowAsKind, Range } from '../../engine/types';
import { pivotAt } from '../../engine/pivotLayout';
import { baseFieldKey, SHOW_AS_LABEL } from '../../engine/pivotCalc';
import { distinctValues } from '../../engine/query';
import { currentRegion, usedExtent } from '../../engine/workbook';
import { addrToA1, parseA1, parseRange, rangeToA1 } from '../../engine/address';
import type { ColType } from '../../engine/model';
import { FieldList, FieldWell, defaultFieldFor } from '../fields';
import { FilterWell } from '../filters';
import { Btn, Checkbox, EditableText, Field, Menu, MenuTrigger, Modal, Select, SidePane, TextInput, cx, type MenuItem } from '../common';
import { askConfirm, askText } from '../ask';
import { insertPivotSlicers } from '../grid/SheetObjects';

// ── Create PivotTable ────────────────────────────────────────────────────

/** Open the Create PivotTable dialog (Insert > PivotTable). */
export function openCreatePivot() { window.dispatchEvent(new Event('meebi:create-pivot')); }

/** "Sheet1!B3" or "B3" (on `fallback`) → the sheet and cell, or null. */
function parseLocation(text: string, fallback: string): { sheetId: string; r: number; c: number } | null {
  const wb = useStore.getState().wb;
  const t = text.trim();
  const bang = t.lastIndexOf('!');
  const sheetName = bang >= 0 ? t.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'") : '';
  const sheet = bang >= 0 ? wb.sheets.find(s => s.name.toLowerCase() === sheetName.toLowerCase()) : wb.sheets.find(s => s.id === fallback);
  const cell = parseRange(bang >= 0 ? t.slice(bang + 1) : t);
  return sheet && cell ? { sheetId: sheet.id, r: cell.r1, c: cell.c1 } : null;
}

const quoted = (name: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);

export function CreatePivotHost() {
  const [open, setOpen] = useState(false);
  useEffect(() => {
    const h = () => setOpen(true);
    window.addEventListener('meebi:create-pivot', h);
    return () => window.removeEventListener('meebi:create-pivot', h);
  }, []);
  return open ? <CreatePivotDialog onClose={() => setOpen(false)} /> : null;
}

function CreatePivotDialog({ onClose }: { onClose: () => void }) {
  const s = useStore.getState();
  const sheet = s.wb.sheets.find(x => x.id === s.activeSheetId) ?? s.wb.sheets[0];
  const sel = s.selectedRange(sheet.id);
  const tables = s.wb.tables;
  const inTable = tables.find(t => t.sheetId === sheet.id && sel.r1 >= t.headerRow && sel.r1 <= t.endRow && sel.c1 >= t.c1 && sel.c1 <= t.c2);
  const region = useMemo<Range>(() => {
    const rg = sel.r1 === sel.r2 && sel.c1 === sel.c2 ? currentRegion(sheet, sel.r1, sel.c1) : sel;
    return { ...rg, r2: Math.min(rg.r2, Math.max(rg.r1, usedExtent(sheet).rows - 1)) };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const [kind, setKind] = useState<'table' | 'range'>(inTable || (tables.length && region.r2 <= region.r1) ? 'table' : 'range');
  const [tableId, setTableId] = useState(inTable?.id ?? tables[0]?.id ?? '');
  const [rangeText, setRangeText] = useState(`${quoted(sheet.name)}!${rangeToA1(region)}`);
  const [dest, setDest] = useState<'new' | 'existing'>('new');
  const [loc, setLoc] = useState(`${quoted(sheet.name)}!${addrToA1(sel.r1, sel.c1)}`);
  const [err, setErr] = useState('');

  const ok = async () => {
    let source: { tableId: string } | { sheetId: string; range: Range };
    if (kind === 'table') {
      if (!tableId) { setErr('Pick a table.'); return; }
      source = { tableId };
    } else {
      const bang = rangeText.lastIndexOf('!');
      const name = bang >= 0 ? rangeText.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'") : sheet.name;
      const sh = s.wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase());
      const rg = parseRange(bang >= 0 ? rangeText.slice(bang + 1) : rangeText);
      if (!sh || !rg) { setErr('Type a range such as Sheet1!A1:D20.'); return; }
      if (rg.r2 <= rg.r1) { setErr('The range needs a header row and at least one row of data.'); return; }
      source = { sheetId: sh.id, range: rg };
    }
    let target: 'new' | { sheetId: string; r: number; c: number } = 'new';
    if (dest === 'existing') {
      const at = parseLocation(loc, sheet.id);
      if (!at) { setErr('Type a cell such as Sheet1!H2 for the PivotTable.'); return; }
      const sh = s.wb.sheets.find(x => x.id === at.sheetId)!;
      // overwriting cells asks first, like Excel
      let filled = false;
      for (let r = at.r; r < at.r + 14 && !filled; r++) for (let c = at.c; c < at.c + 3; c++) { const v = sh.rows[r]?.[c]; if (v !== null && v !== undefined && v !== '') { filled = true; break; } }
      if (pivotAt(s.wb, at.sheetId, at.r, at.c)) { setErr('That cell is inside another PivotTable.'); return; }
      if (s.wb.tables.some(t => t.sheetId === at.sheetId && at.r >= t.headerRow && at.r <= t.endRow + 1 && at.c >= t.c1 && at.c <= t.c2)) { setErr('A PivotTable cannot go over a table. Pick a cell outside it.'); return; }
      if (filled && !(await askConfirm('Replace the contents of the destination cells?', 'The PivotTable is drawn over the cells there. You can undo this with Ctrl+Z.'))) return;
      target = at;
    }
    const id = useStore.getState().insertPivotTable(source, target);
    if (id) { useUi.getState().setPane(null); onClose(); }
  };

  return (
    <Modal title="Create PivotTable" onClose={onClose} width={440}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={() => { void ok(); }}>OK</Btn></>}>
      <div className="space-y-4 text-sm">
        <div>
          <div className="mb-1.5 font-medium text-slate-700">Choose the data that you want to analyse</div>
          <label className="mb-1 flex items-center gap-2"><input type="radio" checked={kind === 'table'} disabled={!tables.length} onChange={() => setKind('table')} />Table</label>
          <Select className="mb-2 ml-6 w-[calc(100%-1.5rem)]" value={tableId} onChange={v => { setTableId(v); setKind('table'); }} disabled={!tables.length}
            options={tables.length ? tables.map(t => ({ value: t.id, label: t.name })) : [{ value: '', label: 'No tables yet' }]} />
          <label className="mb-1 flex items-center gap-2"><input type="radio" checked={kind === 'range'} onChange={() => setKind('range')} />Range</label>
          <TextInput className="ml-6 w-[calc(100%-1.5rem)]" value={rangeText} onFocus={() => setKind('range')} onChange={e => setRangeText(e.target.value)} aria-label="Source range" />
          {kind === 'range' && <p className="ml-6 mt-1 text-xs text-slate-500">The range becomes a table, so the PivotTable keeps up when rows are added.</p>}
        </div>
        <div>
          <div className="mb-1.5 font-medium text-slate-700">Choose where you want the PivotTable to be placed</div>
          <label className="mb-1 flex items-center gap-2"><input type="radio" checked={dest === 'new'} onChange={() => setDest('new')} />New worksheet</label>
          <label className="mb-1 flex items-center gap-2"><input type="radio" checked={dest === 'existing'} onChange={() => setDest('existing')} />Existing worksheet</label>
          <TextInput className="ml-6 w-[calc(100%-1.5rem)]" value={loc} onFocus={() => setDest('existing')} onChange={e => setLoc(e.target.value)} aria-label="Location" />
        </div>
        {err && <p className="text-xs text-red-600">{err}</p>}
      </div>
    </Modal>
  );
}

// ── PivotTable Fields pane ───────────────────────────────────────────────

/** The id of the placed pivot under the active cell, if any. */
export function useActivePivotId(): string | undefined {
  // a pivot that shrinks away from the selected cell while its fields are changed keeps its pane
  const last = useRef<{ at: string; id?: string }>({ at: '' });
  const at = useStore(s => (s.view === 'sheet' ? `${s.activeSheetId}:${s.selections[s.activeSheetId]?.anchor.r ?? 0}:${s.selections[s.activeSheetId]?.anchor.c ?? 0}` : ''));
  const hit = useStore(s => {
    if (s.view !== 'sheet') return undefined;
    const a = s.selections[s.activeSheetId]?.anchor ?? { r: 0, c: 0 };
    return pivotAt(s.wb, s.activeSheetId, a.r, a.c)?.id;
  });
  const keep = useStore(s => !!last.current.id && s.wb.pivots.some(p => p.id === last.current.id && p.place?.sheetId === s.activeSheetId));
  const id = hit ?? (at && at === last.current.at && keep ? last.current.id : undefined);
  last.current = { at, id };
  return id;
}

const SIMPLE_SHOW: ShowAsKind[] = ['pctGrand', 'pctCol', 'pctRow', 'pctParentRow', 'pctParentCol'];
const BASED_SHOW: ShowAsKind[] = ['pctParent', 'difference', 'pctDifference', 'runningTotal', 'rank'];

export function PivotFieldsPane({ pivotId }: { pivotId: string }) {
  const pivot = useStore(s => s.wb.pivots.find(p => p.id === pivotId));
  const model = useStore(s => s.model);
  useStore(s => s.gen);
  const pane = useUi(u => u.pane);
  const [hidden, setHidden] = useState(false);
  useEffect(() => setHidden(false), [pivotId]);
  if (!pivot || hidden) return null;
  const s = useStore.getState;
  const upd = (p: Partial<PivotDef>) => s().updatePivot(pivot.id, p);
  const table = model.wb.tables.find(t => t.id === pivot.tableId);

  // clicking a field adds it where Excel would: numbers to Values, the rest to Rows
  const pick = (f: FieldRef, type: ColType | 'measure') => {
    if (type === 'measure' || type === 'number') upd({ values: [...pivot.values, type === 'measure' ? f : defaultFieldFor(f.table!, f.column!, type, 'value')] });
    else upd({ rows: [...pivot.rows, defaultFieldFor(f.table!, f.column!, type, 'category')], collapsed: [] });
  };

  // Show Values As, per value field
  const valueMenu = (i: number): MenuItem[] => {
    const v = pivot.values[i];
    const cur = v.showAs ?? (pivot.valueDisplay && pivot.valueDisplay !== 'raw' ? { kind: pivot.valueDisplay } : undefined);
    const setShow = (showAs?: PivotShowAs) => {
      const g = pivot.valueDisplay && pivot.valueDisplay !== 'raw' ? pivot.valueDisplay : undefined;
      const values = pivot.values.map((x, j) => (j === i ? { ...x, showAs } : !x.showAs && g ? { ...x, showAs: { kind: g } } : x));
      upd({ values, valueDisplay: 'raw' });
    };
    const bases = [...pivot.rows, ...pivot.cols].filter((b, k, all) => all.findIndex(x => baseFieldKey(x) === baseFieldKey(b)) === k);
    const based = (kind: ShowAsKind): MenuItem => ({
      label: SHOW_AS_LABEL[kind] + (bases.length ? '' : ' (add a row or column field)'),
      checked: cur?.kind === kind,
      disabled: !bases.length,
      submenu: bases.map(b => {
        const key = baseFieldKey(b);
        if (kind !== 'difference' && kind !== 'pctDifference') return { label: model.fieldLabel(b), checked: cur?.kind === kind && cur.base === key, onClick: () => setShow({ kind, base: key }) };
        const items = distinctValues(model, b, [], 60);
        return {
          label: model.fieldLabel(b),
          submenu: [
            { label: '(previous)', checked: cur?.kind === kind && cur.base === key && (cur.item ?? '(previous)') === '(previous)', onClick: () => setShow({ kind, base: key, item: '(previous)' }) },
            { label: '(next)', checked: cur?.kind === kind && cur.base === key && cur.item === '(next)', onClick: () => setShow({ kind, base: key, item: '(next)' }) },
            ...items.map(it => ({ label: it.label, checked: cur?.kind === kind && cur.base === key && cur.item === it.key, onClick: () => setShow({ kind, base: key, item: it.key }) })),
          ],
        };
      }),
    });
    return [
      { header: 'Show Values As' },
      { label: 'No Calculation', checked: !cur, onClick: () => setShow(undefined) },
      ...SIMPLE_SHOW.map(kind => ({ label: SHOW_AS_LABEL[kind], checked: cur?.kind === kind, onClick: () => setShow({ kind }) })),
      ...BASED_SHOW.map(based),
    ];
  };

  // Group dates by Years, Quarters and Months
  const groupMenu = (axis: 'rows' | 'cols') => (i: number): MenuItem[] => {
    const list = pivot[axis];
    const f = list[i];
    if (model.columnType(f) !== 'date') return [];
    const same = (x: FieldRef) => x.table === f.table && x.column === f.column;
    const levels = list.filter(same).map(x => x.dateLevel ?? 'day').join(',');
    const regroup = (lv: DateLevel[]) => {
      const first = list.findIndex(same);
      const rest = list.filter(x => !same(x));
      const next = [...rest.slice(0, first), ...lv.map(l => ({ table: f.table, column: f.column, dateLevel: l })), ...rest.slice(first)];
      upd({ [axis]: next, collapsed: [] } as Partial<PivotDef>);
    };
    const opt = (label: string, lv: DateLevel[]): MenuItem => ({ label, checked: levels === lv.join(','), onClick: () => regroup(lv) });
    return [
      { header: 'Group (whole date field)' },
      opt('Years, Quarters, Months', ['year', 'quarter', 'month']),
      opt('Years and Quarters', ['year', 'quarter']),
      opt('Years and Months', ['year', 'month']),
      opt('Years', ['year']),
      opt('Quarters', ['quarter']),
      opt('Months', ['month']),
      opt('Ungroup (each date)', ['day']),
    ];
  };

  const ownFilters = pivot.filters.map((f, k) => ({ f, k })).filter(x => !x.f.slicer);
  const setOwnFilters = (next: PivotDef['filters']) => upd({ filters: [...next, ...pivot.filters.filter(f => f.slicer)] });
  const columns = model.dataset(pivot.tableId)?.headers ?? [];

  const move = async () => {
    const cur = pivot.place ? `${quoted(model.wb.sheets.find(x => x.id === pivot.place!.sheetId)?.name ?? '')}!${addrToA1(pivot.place.r, pivot.place.c)}` : '';
    const t = await askText('Move PivotTable to (a cell such as Sheet2!A3, or "new" for a new sheet)', cur);
    if (!t) return;
    if (/^new$/i.test(t.trim())) { s().placePivot(pivot.id, 'new'); return; }
    const at = parseLocation(t, pivot.place?.sheetId ?? s().activeSheetId);
    if (!at || !parseA1(t.trim().split('!').pop() ?? '')) { s().toast('Type a cell such as Sheet2!A3.', 'error'); return; }
    s().placePivot(pivot.id, at);
  };

  return (
    <SidePane side="right" width={300} open={pane === 'right'} onClose={() => useUi.getState().setPane(null)} title="PivotTable Fields" className="flex min-h-0 flex-col bg-white">
      <div className="flex h-full min-h-0 flex-col">
        <div className="flex items-center gap-1 border-b border-slate-200 px-3 py-2">
          <LayoutGrid className="h-4 w-4 shrink-0 text-blue-600" />
          <div className="min-w-0 flex-1">
            <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">PivotTable Fields</div>
            <EditableText value={pivot.name} onChange={v => upd({ name: v.trim() || pivot.name })} className="truncate text-sm font-semibold text-slate-800" inputClassName="text-sm" />
          </div>
          <button type="button" className="rounded p-1 text-slate-500 hover:bg-slate-100" title="Refresh (Data > Refresh)" onClick={() => { void s().refreshPivots(pivot.id).then(() => s().toast('PivotTable refreshed.', 'success')); }}><RefreshCw className="h-4 w-4" /></button>
          <button type="button" className="rounded p-1 text-slate-500 hover:bg-slate-100" title="Close the pane" onClick={() => setHidden(true)}><X className="h-4 w-4" /></button>
        </div>
        {!table && <p className="m-3 text-xs text-red-600">The source table was removed. The PivotTable keeps its last numbers.</p>}
        <div className="min-h-0 flex-[1_1_38%] overflow-hidden border-b border-slate-200 p-3">
          <div className="mb-1 text-[11px] text-slate-500">Click a field to add it, or drag it to an area below.</div>
          <div className="h-[calc(100%-20px)]"><FieldList onPick={pick} /></div>
        </div>
        <div className="min-h-0 flex-[1_1_62%] overflow-auto p-3">
          <FilterWell label="Filters" filters={ownFilters.map(x => x.f)} onChange={setOwnFilters} />
          <FieldWell label="Columns" role="category" fields={pivot.cols} onChange={cols => upd({ cols })} hint="Drag fields here" extraMenu={groupMenu('cols')} />
          <FieldWell label="Rows" role="category" fields={pivot.rows} onChange={rows => upd({ rows, collapsed: [] })} hint="Drag fields here" extraMenu={groupMenu('rows')} />
          <FieldWell label="Values" role="value" fields={pivot.values} onChange={values => upd({ values })} hint="Drag fields here" extraMenu={valueMenu} />
          <div className="space-y-2 border-t border-slate-100 pt-3">
            <Field label="Report layout">
              <Select value={pivot.layout ?? 'compact'} onChange={v => upd({ layout: v as PivotDef['layout'] })}
                options={[{ value: 'compact', label: 'Compact form' }, { value: 'outline', label: 'Outline form' }, { value: 'tabular', label: 'Tabular form' }]} />
            </Field>
            <div className="flex flex-col gap-1">
              <Checkbox checked={!!pivot.showSubtotals} onChange={b => upd({ showSubtotals: b })} label="Subtotals" />
              <Checkbox checked={pivot.showColTotals !== false} onChange={b => upd({ showColTotals: b })} label="Grand totals for columns (bottom row)" />
              <Checkbox checked={pivot.showRowTotals !== false} onChange={b => upd({ showRowTotals: b })} label="Grand totals for rows (right column)" />
            </div>
            <div className="flex flex-wrap gap-1 pt-1">
              <Menu trigger={o => <MenuTrigger open={o} label="Insert slicer" icon={<SlidersHorizontal className="h-3.5 w-3.5" />} />}
                items={() => columns.map(c => ({ label: c, onClick: () => insertPivotSlicers(pivot.id, [c]) }))} />
              <Btn size="sm" onClick={() => { void move(); }} title="Move the PivotTable"><MoveRight className="h-3.5 w-3.5" />Move</Btn>
              <Btn size="sm" onClick={() => s().setActivePivot(pivot.id)} title="Open it in the Pivot tables view"><ExternalLink className="h-3.5 w-3.5" />Pivot view</Btn>
              <Btn size="sm" variant="ghost" className={cx('text-red-600')} onClick={async () => { if (await askConfirm(`Delete ${pivot.name}?`, 'Its cells are cleared. You can undo this with Ctrl+Z.')) s().deletePivot(pivot.id); }}><Trash2 className="h-3.5 w-3.5" />Delete</Btn>
            </div>
            {ownFilters.length > 0 && <p className="text-[11px] text-slate-500">Report filters show above the PivotTable; pick items with their ▾ button.</p>}
            <p className="text-[11px] text-slate-500">Double-click a number to see the rows behind it.</p>
          </div>
        </div>
      </div>
    </SidePane>
  );
}
