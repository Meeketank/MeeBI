// Data tab wizards: Subtotal (Outline), Consolidate (Data Tools) and Forecast Sheet (Forecast).
// The work is done in engine/subtotals.ts, engine/consolidate.ts and engine/forecastSheet.ts;
// each dialog makes one undoable change.

import { useMemo, useState } from 'react';
import { Plus, Trash2 } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, TextInput, Select, Field, Checkbox } from '../common';
import { currentRegion, setCells, setStyles, patchStyle, addSheet, getStyle, usedExtent, type CellUpdate } from '../../engine/workbook';
import { rangeToA1, quoteSheetName, colToLetters, newId, rangesIntersect } from '../../engine/address';
import { isDateFormat, formatValue } from '../../engine/format';
import { parseInput } from '../../engine/values';
import { isError, type Range, type Sheet, type Value, type SheetChart } from '../../engine/types';
import { registry } from '../../engine/formula/functions';
import { applySubtotals, removeSubtotals, SUBTOTAL_FNS, type SubtotalFn } from '../../engine/subtotals';
import { consolidate, parseReference, CONSOLIDATE_FNS, type ConsolidateFn } from '../../engine/consolidate';
import { planForecast, defaultForecastEnd } from '../../engine/forecastSheet';

const st = () => useStore.getState();
const activeSheet = () => st().wb.sheets.find(x => x.id === st().activeSheetId) ?? st().wb.sheets[0];

/** The selection, or the block of data around the active cell when one cell is selected. */
function dataBlock(sheet: Sheet): Range {
  const rg = st().selectedRange(sheet.id);
  if (rg.r1 === rg.r2 && rg.c1 === rg.c2) return currentRegion(sheet, rg.r1, rg.c1);
  const used = usedExtent(sheet);
  return { ...rg, r2: Math.min(rg.r2, Math.max(rg.r1, used.rows - 1)), c2: Math.min(rg.c2, Math.max(rg.c1, used.cols - 1)) };
}

function headersOf(sheet: Sheet, rg: Range): string[] {
  const e = st().engine;
  return Array.from({ length: rg.c2 - rg.c1 + 1 }, (_, i) => {
    const v = e.getValue(sheet.id, rg.r1, rg.c1 + i);
    return v === null || v === '' || isError(v) ? `Column ${colToLetters(rg.c1 + i)}` : String(v);
  });
}

const isNumberCol = (sheet: Sheet, rg: Range, c: number) => {
  const e = st().engine;
  let nums = 0, filled = 0;
  for (let r = rg.r1 + 1; r <= Math.min(rg.r2, rg.r1 + 50); r++) { const v = e.getValue(sheet.id, r, c); if (v !== null && v !== '') { filled++; if (typeof v === 'number') nums++; } }
  return filled > 0 && nums / filled >= 0.8;
};
const isDateCol = (sheet: Sheet, rg: Range, c: number) => isDateFormat(getStyle(sheet, Math.min(rg.r2, rg.r1 + 1), c)?.nf);

// ── Subtotal ──────────────────────────────────────────────────────────────

export function SubtotalDialog({ onClose }: { onClose: () => void }) {
  const sheet = activeSheet();
  const rg = useMemo(() => dataBlock(sheet), []); // eslint-disable-line react-hooks/exhaustive-deps
  const headers = useMemo(() => headersOf(sheet, rg), [sheet, rg]);
  const cols = headers.map((_, i) => rg.c1 + i);
  const inTable = st().wb.tables.some(t => t.sheetId === sheet.id && rangesIntersect(rg, { r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }));
  const [groupBy, setGroupBy] = useState(rg.c1);
  const [fn, setFn] = useState<SubtotalFn>('sum');
  // like Excel: the last number column is ticked to start with
  const [picked, setPicked] = useState<Set<number>>(() => { const nums = cols.filter(c => c !== rg.c1 && isNumberCol(sheet, rg, c)); return new Set(nums.length ? [nums[nums.length - 1]] : cols.length > 1 ? [rg.c2] : []); });
  const [replace, setReplace] = useState(true);
  const [pageBreaks, setPageBreaks] = useState(false);
  const [below, setBelow] = useState(true);
  const tooSmall = rg.r2 <= rg.r1;
  const done = (range: Range, msg: string) => { st().select(sheet.id, { r: range.r1, c: range.c1 }, { r: range.r2, c: range.c2 }); st().toast(msg, 'success'); onClose(); };
  const run = () => {
    try {
      const s = st();
      const res = applySubtotals(s.wb, sheet.id, rg, { groupBy, fn, cols: [...picked], replace, pageBreaks, summaryBelow: below }, (r, c) => s.engine.getValue(sheet.id, r, c));
      s.commit('Subtotal', () => res.wb);
      done(res.range, `Added ${res.groups} subtotal${res.groups === 1 ? '' : 's'}. Use the outline levels (Data > Outline > Levels) to show totals only.`);
    } catch (e) { st().toast((e as Error).message, 'error'); }
  };
  const removeAll = () => {
    const res = removeSubtotals(st().wb, sheet.id, rg);
    st().commit('Remove subtotals', () => res.wb);
    done(res.range, res.removed ? `Removed ${res.removed} subtotal row${res.removed === 1 ? '' : 's'} and the outline.` : 'Removed the outline. There were no subtotal rows.');
  };
  return (
    <Modal title="Subtotal" onClose={onClose} width={440}
      footer={<><Btn variant="ghost" className="mr-auto" disabled={inTable} onClick={removeAll}>Remove All</Btn><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={!picked.size || tooSmall || inTable} onClick={run}>OK</Btn></>}>
      <div className="space-y-3">
        <p className="text-xs text-slate-500">Data <b className="font-mono">{rangeToA1(rg)}</b>, sorted by the column you group on.</p>
        {inTable && <p className="rounded bg-amber-50 p-2 text-xs text-amber-800">Subtotals can't go inside a table. Use the table's Total Row, or convert the table to a range first.</p>}
        {tooSmall && <p className="rounded bg-amber-50 p-2 text-xs text-amber-800">Select a header row and the rows of data under it.</p>}
        <Field label="At each change in"><Select value={String(groupBy)} onChange={v => setGroupBy(+v)} options={cols.map((c, i) => ({ value: String(c), label: headers[i] }))} /></Field>
        <Field label="Use function"><Select value={fn} onChange={v => setFn(v as SubtotalFn)} options={(Object.keys(SUBTOTAL_FNS) as SubtotalFn[]).map(k => ({ value: k, label: SUBTOTAL_FNS[k].name }))} /></Field>
        <Field group label="Add subtotal to">
          <div className="max-h-40 space-y-1 overflow-auto rounded border border-slate-200 p-2">
            {cols.map((c, i) => <div key={c}><Checkbox checked={picked.has(c) && c !== groupBy} onChange={b => setPicked(p => { const n = new Set(p); if (b) n.add(c); else n.delete(c); return n; })} label={headers[i]} /></div>)}
          </div>
        </Field>
        <div className="flex flex-col gap-1">
          <Checkbox checked={replace} onChange={setReplace} label="Replace current subtotals" />
          <Checkbox checked={pageBreaks} onChange={setPageBreaks} label="Page break between groups" />
          <Checkbox checked={below} onChange={setBelow} label="Summary below data" />
        </div>
      </div>
    </Modal>
  );
}

// ── Consolidate ───────────────────────────────────────────────────────────

// Excel keeps the reference list while the workbook is open
let lastConsolidate: { fn: ConsolidateFn; refs: string[]; top: boolean; left: boolean } = { fn: 'sum', refs: [], top: false, left: false };

export function ConsolidateDialog({ onClose }: { onClose: () => void }) {
  const sheet = activeSheet();
  const sheets = useStore(s => s.wb.sheets);
  const sel = st().selectedRange(sheet.id);
  const selText = `${quoteSheetName(sheet.name)}!${rangeToA1(sel.r1 === sel.r2 && sel.c1 === sel.c2 ? currentRegion(sheet, sel.r1, sel.c1) : sel)}`;
  const [fn, setFn] = useState(lastConsolidate.fn);
  const [refs, setRefs] = useState<string[]>(lastConsolidate.refs);
  const [text, setText] = useState(selText);
  const [pick, setPick] = useState<number | null>(null);
  const [top, setTop] = useState(lastConsolidate.top);
  const [left, setLeft] = useState(lastConsolidate.left);
  const dest = { r: sel.r1, c: sel.c1 };
  const resolve = (ref: string) => {
    const p = parseReference(ref);
    if (!p) return null;
    const sh = p.sheet === undefined ? sheet : sheets.find(x => x.name.toLowerCase() === p.sheet!.toLowerCase());
    return sh ? { sheet: sh, range: p.range } : null;
  };
  const add = () => {
    const r = resolve(text);
    if (!r) { st().toast(`"${text}" is not a reference to a range on a sheet in this workbook.`, 'error'); return; }
    const norm = `${quoteSheetName(r.sheet.name)}!${rangeToA1(r.range)}`;
    if (!refs.includes(norm)) setRefs([...refs, norm]);
  };
  const remember = () => { lastConsolidate = { fn, refs, top, left }; };
  const run = () => {
    const s = st();
    const sources = refs.map(resolve);
    if (sources.some(x => !x)) { s.toast('One of the references no longer points to a sheet in this workbook.', 'error'); return; }
    const blocks = sources.map(x => {
      const { sheet: sh, range } = x!;
      const out: Value[][] = [];
      for (let r = range.r1; r <= range.r2; r++) { const row: Value[] = []; for (let c = range.c1; c <= range.c2; c++) row.push(s.engine.getValue(sh.id, r, c)); out.push(row); }
      return out;
    });
    const grid = consolidate(blocks, { fn, topRow: top, leftCol: left });
    if (!grid.length) { s.toast('There is nothing to consolidate in those ranges.', 'info'); return; }
    const w = Math.max(...grid.map(r => r.length));
    const area = { r1: dest.r, c1: dest.c, r2: dest.r + grid.length - 1, c2: dest.c + w - 1 };
    if (sources.some(x => x!.sheet.id === sheet.id && rangesIntersect(x!.range, area))) { s.toast('The source references overlap the destination. Pick an empty cell away from the data first.', 'error'); return; }
    const updates: CellUpdate[] = [];
    grid.forEach((row, i) => { for (let j = 0; j < w; j++) { const v = row[j] ?? null; updates.push({ r: area.r1 + i, c: area.c1 + j, v: isError(v) ? v.code : v }); } });
    s.updateSheet(sheet.id, sh => {
      let next = setCells(sh, updates);
      if (top) next = setStyles(next, { ...area, r2: area.r1 }, patchStyle({ b: true }));
      if (left) next = setStyles(next, { ...area, c2: area.c1 }, patchStyle({ b: true }));
      return next;
    }, 'Consolidate');
    s.select(sheet.id, { r: area.r1, c: area.c1 }, { r: area.r2, c: area.c2 });
    remember();
    s.toast(`Consolidated ${refs.length} range${refs.length === 1 ? '' : 's'} into ${rangeToA1(area)}.`, 'success');
    onClose();
  };
  return (
    <Modal title="Consolidate" onClose={() => { remember(); onClose(); }} width={500}
      footer={<><Btn onClick={() => { remember(); onClose(); }}>Close</Btn><Btn variant="primary" disabled={!refs.length} onClick={run}>OK</Btn></>}>
      <div className="space-y-3">
        <Field label="Function"><Select value={fn} onChange={v => setFn(v as ConsolidateFn)} options={CONSOLIDATE_FNS} /></Field>
        <Field group label="Reference">
          <div className="flex gap-2">
            <TextInput value={text} onChange={e => setText(e.target.value)} onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') add(); }} className="font-mono" placeholder="Sheet2!A1:D20" aria-label="Reference" />
            <Select value="" onChange={v => { if (v) setText(`${quoteSheetName(v)}!${(parseReference(text)?.range && rangeToA1(parseReference(text)!.range)) || 'A1:A1'}`); }} placeholder="Sheet…" className="w-32" aria-label="Sheet"
              options={sheets.filter(x => !x.hidden).map(x => ({ value: x.name, label: x.name }))} />
            <Btn onClick={add}><Plus className="h-4 w-4" />Add</Btn>
          </div>
        </Field>
        <Field group label="All references">
          <div className="h-32 overflow-auto rounded border border-slate-200">
            {refs.map((r, i) => (
              <button key={r} type="button" onClick={() => { setPick(i); setText(r); }} className={`block w-full px-2 py-1 text-left font-mono text-xs ${pick === i ? 'bg-blue-100' : 'hover:bg-slate-50'}`}>{r}</button>
            ))}
            {!refs.length && <p className="p-2 text-xs text-slate-400">Type or pick a range on any sheet, then Add.</p>}
          </div>
          <div className="mt-1 flex justify-end">
            <Btn size="sm" variant="ghost" disabled={pick === null} onClick={() => { setRefs(refs.filter((_, i) => i !== pick)); setPick(null); }}><Trash2 className="h-3.5 w-3.5" />Delete</Btn>
          </div>
        </Field>
        <Field group label="Use labels in">
          <Checkbox checked={top} onChange={setTop} label="Top row" />
          <Checkbox checked={left} onChange={setLeft} label="Left column" />
        </Field>
        <p className="text-xs text-slate-500">The result goes at the active cell, <b className="font-mono">{quoteSheetName(sheet.name)}!{colToLetters(dest.c)}{dest.r + 1}</b>.{top || left ? ' Rows and columns with the same label are combined.' : ' Cells are combined by their position in each range.'}</p>
      </div>
    </Modal>
  );
}

// ── Forecast Sheet ────────────────────────────────────────────────────────

export function ForecastSheetDialog({ onClose }: { onClose: () => void }) {
  const sheet = activeSheet();
  const settings = useStore(s => s.wb.settings);
  const rg = useMemo(() => dataBlock(sheet), []); // eslint-disable-line react-hooks/exhaustive-deps
  const headers = useMemo(() => headersOf(sheet, rg), [sheet, rg]);
  const cols = headers.map((_, i) => rg.c1 + i);
  const numeric = cols.filter(c => isNumberCol(sheet, rg, c));
  const [tCol, setTCol] = useState(() => cols.find(c => isDateCol(sheet, rg, c) && numeric.includes(c)) ?? numeric[0] ?? rg.c1);
  const [vCol, setVCol] = useState(() => numeric.find(c => c !== tCol) ?? Math.min(rg.c2, tCol + 1));
  const read = (c: number) => { const e = st().engine; const out: Value[] = []; for (let r = rg.r1 + 1; r <= rg.r2; r++) out.push(e.getValue(sheet.id, r, c)); return out; };
  const isDate = isDateCol(sheet, rg, tCol);
  const nf = getStyle(sheet, rg.r1 + 1, tCol)?.nf;
  const times = useMemo(() => read(tCol).filter((v): v is number => typeof v === 'number'), [tCol]); // eslint-disable-line react-hooks/exhaustive-deps
  const [endText, setEndText] = useState('');
  const defaultEnd = times.length >= 2 ? defaultForecastEnd(times, isDate) : null;
  const shownEnd = endText || (defaultEnd === null ? '' : formatValue(defaultEnd, isDate ? nf : undefined).text);
  const [conf, setConf] = useState('95');
  const [season, setSeason] = useState('');
  const hasEts = registry.has('FORECAST.ETS') && registry.has('FORECAST.ETS.CONFINT');
  const create = () => {
    const s = st();
    const endVal = parseInput(shownEnd, settings.dateOrder).value;
    if (typeof endVal !== 'number') { s.toast('Type the forecast end as a date or a number.', 'error'); return; }
    let plan;
    try {
      plan = planForecast({
        timeline: read(tCol), values: read(vCol), timeHeader: headers[tCol - rg.c1], valueHeader: headers[vCol - rg.c1], end: endVal,
        confidence: (+conf || 95) / 100, seasonality: season.trim() === '' ? 'auto' : +season, isDate, hasEts,
      });
    } catch (e) { s.toast((e as Error).message, 'error'); return; }
    const vnf = getStyle(sheet, rg.r1 + 1, vCol)?.nf;
    const last = plan.rows.length - 1;
    let created = '';
    s.commit('Forecast sheet', wb => {
      const r = addSheet(wb, `Forecast ${headers[vCol - rg.c1]}`.slice(0, 31), []);
      created = r.sheet.id;
      let sh: Sheet = setCells(r.sheet, plan.rows.flatMap((row, i) => row.map((v, c) => ({ r: i, c, v }))));
      sh = setStyles(sh, { r1: 0, c1: 0, r2: 0, c2: 4 }, patchStyle({ b: true }));
      if (isDate && nf) sh = setStyles(sh, { r1: 1, c1: 0, r2: last, c2: 0 }, patchStyle({ nf }));
      sh = setStyles(sh, { r1: 1, c1: 1, r2: last, c2: 4 }, patchStyle({ nf: vnf ?? '#,##0.00' }));
      const widths = { 0: 120, 1: 110, 2: 150, 3: 220, 4: 220 };
      // a line chart of the table (the same chart objects Insert > Chart makes), to the right of it
      const chart: SheetChart = {
        id: newId('ch'), type: 'line', source: { sheetId: created, range: { r1: 0, c1: 0, r2: last, c2: 4 } },
        x: Object.values(widths).reduce((a, b) => a + b, 0) + 24, y: 8, w: 620, h: 340,
        title: `Forecast of ${headers[vCol - rg.c1]}`, categoriesFirst: true, legend: 'bottom',
      };
      sh = { ...sh, colWidths: { ...sh.colWidths, ...widths }, freeze: { rows: 1, cols: 0 }, charts: [chart] };
      return { ...r.wb, sheets: r.wb.sheets.map(x => (x.id === created ? sh : x)) };
    });
    s.setActiveSheet(created);
    const stop = plan.stoppedAt !== undefined ? ` It stops at ${plan.future.toLocaleString()} points (the most one forecast makes), at ${isDate && nf ? formatValue(plan.stoppedAt, nf).text : plan.stoppedAt}, before the end you asked for: pick a later start or a coarser timeline to reach it.` : '';
    s.toast(`Forecast of ${plan.future} point${plan.future === 1 ? '' : 's'} using ${plan.method === 'ets' ? 'exponential smoothing (FORECAST.ETS)' : 'a straight-line trend (FORECAST.LINEAR)'}.${stop}`, stop ? 'info' : 'success', undefined, stop ? 12_000 : undefined);
    onClose();
  };
  return (
    <Modal title="Create forecast worksheet" onClose={onClose} width={460}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={tCol === vCol || times.length < 3} onClick={create}>Create</Btn></>}>
      <div className="space-y-3">
        <p className="text-xs text-slate-500">Data <b className="font-mono">{rangeToA1(rg)}</b>. A new sheet gets the history and forecast as a table of formulas, with confidence bounds and a line chart.</p>
        {times.length < 3 && <p className="rounded bg-amber-50 p-2 text-xs text-amber-800">Select a timeline (dates or numbers) and a column of values, with at least three rows.</p>}
        <div className="grid grid-cols-2 gap-3">
          <Field label="Timeline range"><Select value={String(tCol)} onChange={v => { setTCol(+v); setEndText(''); }} options={cols.map((c, i) => ({ value: String(c), label: headers[i] }))} /></Field>
          <Field label="Values range"><Select value={String(vCol)} onChange={v => setVCol(+v)} options={cols.map((c, i) => ({ value: String(c), label: headers[i] }))} /></Field>
        </div>
        <Field label="Forecast end"><TextInput value={shownEnd} onChange={e => setEndText(e.target.value)} onKeyDown={e => e.stopPropagation()} /></Field>
        <div className="grid grid-cols-2 gap-3">
          <Field label="Confidence interval (%)"><TextInput type="number" min={1} max={99} value={conf} onChange={e => setConf(e.target.value)} /></Field>
          <Field label="Seasonality" hint="Blank detects it; 0 for none.">
            <TextInput type="number" min={0} value={season} placeholder="Automatic" onChange={e => setSeason(e.target.value)} disabled={!hasEts} />
          </Field>
        </div>
        {!hasEts && <p className="text-xs text-slate-500">This workbook's formula engine has no FORECAST.ETS, so a straight-line forecast is used.</p>}
      </div>
    </Modal>
  );
}
