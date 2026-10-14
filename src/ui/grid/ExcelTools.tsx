// Ribbon buttons, grid +/- buttons, the Watch Window and the Evaluate Formula
// dialog for the Excel tools in toolActions.ts.

import { useMemo, useState, type ReactNode } from 'react';
import { ListPlus, ListMinus, ChevronsDownUp, ChevronsUpDown, Eraser, Sigma, SigmaSquare, Eye, Footprints, X, Trash2, Layers, AlertTriangle } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Menu, MenuTrigger, Modal, Btn, type MenuItem } from '../common';
import type { Sheet, TotalFn } from '../../engine/types';
import { groupsEndingAt, outlineDepth, type Axis } from '../../engine/outline';
import { TOTAL_LABEL } from '../../engine/tableTotals';
import { evaluateSteps } from '../../engine/evalSteps';
import { isFormula } from '../../engine/formula/parser';
import { formatValue } from '../../engine/format';
import { colToLetters, quoteSheetName } from '../../engine/address';
import { getStyle } from '../../engine/workbook';
import { groupSelection, ungroupSelection, showDetail, outlineLevel, clearAllOutline, toggleGroup, tableFor, totalRow, totalFor, useWatch, addWatch, removeWatch } from './toolActions';

type GroupC = (p: { label: string; children: ReactNode }) => JSX.Element;
type BigC = (p: { icon: ReactNode; label: string; onClick: () => void; active?: boolean; disabled?: boolean; title?: string }) => JSX.Element;

const toast = (m: string) => useStore.getState().toast(m, 'info');

/** Data tab: Outline (Group, Ungroup, Show and Hide detail, levels) and the table Total Row. */
export function OutlineRibbon({ Group, Big }: { Group: GroupC; Big: BigC }) {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId)!);
  useStore(s => s.wb.tables);
  useStore(s => s.selections);
  const depthR = outlineDepth(sheet, 'rows'), depthC = outlineDepth(sheet, 'cols');
  const levels: MenuItem[] = [
    ...(depthR ? [{ header: 'Rows' } as MenuItem, ...Array.from({ length: depthR + 1 }, (_, i) => ({ label: i === depthR ? `Level ${i + 1} (show all)` : `Level ${i + 1}`, onClick: () => outlineLevel(i + 1, 'rows') }))] : []),
    ...(depthC ? [{ header: 'Columns' } as MenuItem, ...Array.from({ length: depthC + 1 }, (_, i) => ({ label: i === depthC ? `Level ${i + 1} (show all)` : `Level ${i + 1}`, onClick: () => outlineLevel(i + 1, 'cols') }))] : []),
  ];
  const t = tableFor();
  const headers = t ? useStore.getState().engine.tableInfo(t)?.headers ?? [] : [];
  const fns: TotalFn[] = ['none', 'sum', 'average', 'count', 'countNums', 'min', 'max', 'stdDev', 'var'];
  const totals: MenuItem[] = t ? [
    { label: 'Total row', checked: !!t.totals, onClick: () => totalRow(t) },
    { divider: true },
    ...headers.map(h => ({ label: h, submenu: fns.map(f => ({ label: TOTAL_LABEL[f], checked: (t.totals?.[h] ?? 'none') === f, onClick: () => totalFor(t, h, f) })) })),
  ] : [{ label: 'Put the cursor in a table first', disabled: true }];
  return (
    <Group label="Outline">
      <Menu trigger={o => <MenuTrigger open={o} label="Group" icon={<ListPlus className="h-4 w-4" />} />} items={[
        { label: 'Group rows', onClick: () => groupSelection('rows') },
        { label: 'Group columns', onClick: () => groupSelection('cols') },
      ]} />
      <Menu trigger={o => <MenuTrigger open={o} label="Ungroup" icon={<ListMinus className="h-4 w-4" />} />} items={[
        { label: 'Ungroup rows', onClick: () => ungroupSelection('rows') },
        { label: 'Ungroup columns', onClick: () => ungroupSelection('cols') },
        { divider: true },
        { label: 'Clear outline', icon: <Eraser className="h-4 w-4" />, disabled: !depthR && !depthC, onClick: () => clearAllOutline() },
      ]} />
      <Big icon={<ChevronsUpDown className="h-4 w-4" />} label="Show detail" disabled={!depthR && !depthC} onClick={() => { if (!showDetail(true)) toast('Select a row inside a group, or its summary row.'); }} />
      <Big icon={<ChevronsDownUp className="h-4 w-4" />} label="Hide detail" disabled={!depthR && !depthC} onClick={() => { if (!showDetail(false)) toast('Select a row inside a group, or its summary row.'); }} />
      {levels.length > 0 && <Menu trigger={o => <MenuTrigger open={o} label="Levels" icon={<Layers className="h-4 w-4" />} />} items={levels} />}
      <Big icon={<SigmaSquare className="h-4 w-4" />} label="Subtotal" title="Total each group of rows with SUBTOTAL formulas and outline them (Data > Outline > Subtotal)" onClick={() => useUi.getState().open('subtotal')} />
      <Menu trigger={o => <MenuTrigger open={o} label="Total row" icon={<Sigma className="h-4 w-4" />} />} items={totals} />
    </Group>
  );
}

/** Formulas tab, Auditing: Evaluate Formula and Watch Window. */
export function AuditingExtras({ Big }: { Big: BigC }) {
  const open = useWatch(s => s.open);
  const checking = useUi(s => s.errorChecking);
  return (
    <>
      <Big icon={<Footprints className="h-4 w-4" />} label="Evaluate formula" title="Work the formula out one step at a time" onClick={() => useUi.getState().open('evaluate')} />
      <Big icon={<Eye className="h-4 w-4" />} label="Watch window" active={open} title="Keep an eye on cells while you work elsewhere" onClick={() => useWatch.getState().set(!open)} />
      <Big icon={<AlertTriangle className="h-4 w-4 text-green-700" />} label="Error checking" active={checking} title="Background error checking: a green triangle marks numbers stored as text and formulas that don't match their neighbours" onClick={() => useUi.getState().setErrorChecking(!checking)} />
    </>
  );
}

/** The +/- button on a group's summary row (or column) header, and the line beside grouped ones. */
export function OutlineMark({ sheet, axis, at }: { sheet: Sheet; axis: Axis; at: number }) {
  const lv = (axis === 'rows' ? sheet.rowLevels : sheet.colLevels)?.[at];
  const gs = (axis === 'rows' ? sheet.rowLevels : sheet.colLevels) ? groupsEndingAt(sheet, axis, at) : [];
  if (!lv && !gs.length) return null;
  const g = gs[gs.length - 1];
  const pos = axis === 'rows' ? 'left-[1px] top-1/2 -translate-y-1/2' : 'top-[1px] left-1/2 -translate-x-1/2';
  return (
    <>
      {lv ? <span className={axis === 'rows' ? 'absolute left-[5px] top-0 h-full w-px bg-slate-500' : 'absolute top-[5px] left-0 h-px w-full bg-slate-500'} /> : null}
      {g && (
        <button type="button" data-noselect title={g.collapsed ? 'Show detail' : 'Hide detail'}
          onMouseDown={e => { e.stopPropagation(); e.preventDefault(); toggleGroup(axis, g); }}
          className={`absolute ${pos} z-20 flex h-[11px] w-[11px] items-center justify-center border border-slate-500 bg-white text-[10px] leading-none text-slate-700 hover:bg-blue-50`}>
          {g.collapsed ? '+' : '-'}
        </button>
      )}
    </>
  );
}

/** Watch Window: a floating list of cells with their current values and formulas. */
export function WatchWindow() {
  const open = useWatch(s => s.open);
  const watches = useStore(s => s.wb.watches);
  const sheets = useStore(s => s.wb.sheets);
  const engine = useStore(s => s.engine);
  useStore(s => s.gen);
  if (!open) return null;
  const list = watches ?? [];
  return (
    <div className="fixed bottom-10 right-4 z-40 w-[min(520px,calc(100vw-32px))] rounded-lg border border-slate-300 bg-white shadow-xl">
      <div className="flex items-center gap-2 border-b border-slate-200 px-3 py-2">
        <Eye className="h-4 w-4 text-slate-500" />
        <span className="text-sm font-semibold text-slate-800">Watch Window</span>
        <div className="flex-1" />
        <Btn size="sm" onClick={() => { const n = addWatch(); if (!n) toast('Those cells are already watched.'); }}>Add watch</Btn>
        <button type="button" className="rounded p-1 text-slate-500 hover:bg-slate-100" title="Close" onClick={() => useWatch.getState().set(false)}><X className="h-4 w-4" /></button>
      </div>
      <div className="max-h-64 overflow-auto">
        {!list.length && <p className="px-3 py-4 text-sm text-slate-500">Select cells and click Add watch. Their values stay here while you work on other sheets.</p>}
        {!!list.length && (
          <table className="w-full text-xs">
            <thead className="bg-slate-50 text-left text-slate-500"><tr><th className="px-2 py-1">Sheet</th><th className="px-2 py-1">Cell</th><th className="px-2 py-1">Value</th><th className="px-2 py-1">Formula</th><th /></tr></thead>
            <tbody>
              {list.map((w, i) => {
                const sh = sheets.find(s => s.id === w.sheetId);
                if (!sh) return null;
                const raw = sh.rows[w.r]?.[w.c] ?? null;
                const v = engine.getValue(sh.id, w.r, w.c);
                const nf = getStyle(sh, w.r, w.c)?.nf;
                return (
                  <tr key={i} className="cursor-pointer border-t border-slate-100 hover:bg-blue-50" onClick={() => { const s = useStore.getState(); s.setActiveSheet(sh.id); s.select(sh.id, { r: w.r, c: w.c }); }}>
                    <td className="px-2 py-1 text-slate-600">{sh.name}</td>
                    <td className="px-2 py-1 font-mono">{colToLetters(w.c)}{w.r + 1}</td>
                    <td className="px-2 py-1 font-medium text-slate-900">{formatValue(v, nf).text}</td>
                    <td className="max-w-[180px] truncate px-2 py-1 font-mono text-slate-500" title={isFormula(raw) ? String(raw) : ''}>{isFormula(raw) ? String(raw) : ''}</td>
                    <td className="px-1"><button type="button" title="Delete watch" className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600" onClick={e => { e.stopPropagation(); removeWatch(i); }}><Trash2 className="h-3.5 w-3.5" /></button></td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}

/**
 * Evaluate Formula: underline the next part, click Evaluate to see its value. When the underlined
 * part is a cell holding a formula, Step In works that formula out first, and Step Out goes back.
 */
export function EvaluateDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const engine = useStore(s => s.engine);
  const start = useMemo(() => { const s = useStore.getState(); const rg = s.selectedRange(); return { sheetId: s.activeSheetId, r: rg.r1, c: rg.c1 }; }, []);
  // the cells being worked out: the selected one first, then each one stepped into
  const [frames, setFrames] = useState<{ sheetId: string; r: number; c: number; i: number }[]>([{ ...start, i: 0 }]);
  const runs = useMemo(() => frames.map(f => {
    const sh = wb.sheets.find(x => x.id === f.sheetId);
    const raw = sh?.rows[f.r]?.[f.c] ?? null;
    return { sheet: sh, raw, run: sh && isFormula(raw) ? evaluateSteps(raw as string, engine, sh.id, f.r, f.c) : null };
  }), [frames, wb, engine]);
  const top = frames.length - 1;
  const { run, sheet } = runs[top];
  const i = frames[top].i;
  const setI = (n: number) => setFrames(fs => fs.map((f, k) => (k === top ? { ...f, i: n } : f)));
  const where = (k: number) => { const f = frames[k], sh = runs[k].sheet; return `${quoteSheetName(sh?.name ?? '')}!${colToLetters(f.c)}${f.r + 1}`; };
  const step = run?.steps[i];
  const finished = !!run && i >= run.steps.length;
  // the underlined cell, when it holds a formula of its own
  const into = useMemo(() => {
    if (!step?.cell || !sheet) return null;
    const sh = step.cell.sheet ? wb.sheets.find(x => x.name.toLowerCase() === step.cell!.sheet!.toLowerCase()) : sheet;
    if (!sh || !isFormula(sh.rows[step.cell.r]?.[step.cell.c] ?? null)) return null;
    if (frames.some(f => f.sheetId === sh.id && f.r === step.cell!.r && f.c === step.cell!.c)) return null; // a circular reference
    return { sheetId: sh.id, r: step.cell.r, c: step.cell.c };
  }, [step, sheet, wb.sheets, frames]);
  const stepIn = () => { if (into) setFrames(fs => [...fs, { ...into, i: 0 }]); };
  const stepOut = () => setFrames(fs => fs.slice(0, -1));
  const shown = (k: number) => {
    const r = runs[k].run, st = r?.steps[frames[k].i];
    if (!r) return <span className="text-slate-500">{String(runs[k].raw ?? '')}</span>;
    return st ? <>{st.text.slice(0, st.start)}<u className="decoration-2 underline-offset-2 text-blue-700">{st.text.slice(st.start, st.end)}</u>{st.text.slice(st.end)}</> : <b>{r.result}</b>;
  };
  return (
    <Modal title="Evaluate formula" onClose={onClose} width={620} footer={
      <>
        <Btn onClick={() => setI(0)} disabled={!run || i === 0}>Restart</Btn>
        <Btn variant="primary" onClick={() => setI(i + 1)} disabled={!run || finished || !!run.error}>Evaluate</Btn>
        <Btn onClick={stepIn} disabled={!into} title={into ? 'Work out the formula in the underlined cell first' : 'The underlined part is not a cell with a formula'}>Step In</Btn>
        <Btn onClick={stepOut} disabled={top === 0} title="Go back to the formula that uses this cell">Step Out</Btn>
        <Btn onClick={onClose}>Close</Btn>
      </>
    }>
      {top > 0 && (
        <div className="mb-2 space-y-1">
          {frames.slice(0, -1).map((_, k) => (
            <div key={k} className="rounded border border-slate-200 bg-white px-3 py-1.5 font-mono text-xs text-slate-500" style={{ marginLeft: k * 12 }}>
              <span className="mr-2 text-[10px] text-slate-400">{where(k)}</span>{shown(k)}
            </div>
          ))}
        </div>
      )}
      <p className="mb-2 text-xs text-slate-500">Reference: <span className="font-mono text-slate-700">{where(top)}</span>{top > 0 && <span className="ml-2 text-blue-700">stepped in {top} level{top > 1 ? 's' : ''}</span>}</p>
      {!run && <p className="text-sm text-slate-600">Select a cell with a formula first.</p>}
      {run?.error && <p className="text-sm text-red-600">This formula cannot be read: {run.error}</p>}
      {run && !run.error && (
        <>
          <div className="min-h-[64px] break-all rounded border border-slate-300 bg-slate-50 p-3 font-mono text-sm text-slate-800" style={{ marginLeft: top * 12 }}>
            {shown(top)}
          </div>
          <p className="mt-2 text-xs text-slate-500">
            {step ? <>Step {i + 1} of {run.steps.length}. The underlined part comes to <span className="font-mono text-slate-700">{step.value}</span>.{into && ' It is a cell with its own formula: Step In to work that out first.'}</> : top > 0 ? 'That is the value of this cell. Step Out to go back.' : 'That is the result.'}
          </p>
        </>
      )}
    </Modal>
  );
}
