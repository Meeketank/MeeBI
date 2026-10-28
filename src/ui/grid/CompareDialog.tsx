// Review > Compare: this workbook against another .xlsx or .meebi file, like Excel's Spreadsheet
// Compare. Lists the cells whose values, formulas or formats differ on each sheet, plus the sheets
// added or removed, with Go To for each cell and a report that can be put on a new sheet.

import { useMemo, useState } from 'react';
import { ArrowRight, FileDiff, FolderOpen, LocateFixed, Sheet as SheetIcon } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, Checkbox, cx } from '../common';
import { compareWorkbooks, describeStyle, type CellDiff, type CellSide, type DiffKind, type WorkbookDiff } from '../../engine/compare';
import { colToLetters } from '../../engine/address';
import { formatValue } from '../../engine/format';
import { addSheet, createWorkbook } from '../../engine/workbook';
import { isFormula } from '../../engine/formula/parser';
import { CalcEngine } from '../../engine/calc';
import type { Raw, Workbook } from '../../engine/types';
import { isError } from '../../engine/types';

const KIND_LABEL: Record<DiffKind, string> = { value: 'Value', formula: 'Formula', format: 'Format' };
const KIND_TONE: Record<DiffKind, string> = { value: 'bg-amber-100 text-amber-800', formula: 'bg-blue-100 text-blue-800', format: 'bg-violet-100 text-violet-800' };
const SHOWN = 300;

/** Read the other file into a workbook (a .meebi file as it is, a spreadsheet through the importer). */
export async function loadWorkbookFile(file: File, dateOrder: 'dmy' | 'mdy' | 'ymd'): Promise<Workbook> {
  if (/\.(meebi|tank|json)$/i.test(file.name)) {
    const { readWorkbookFile } = await import('../shell/fileActions');
    const r = await readWorkbookFile(file);
    if (!r) throw new Error('Cancelled: the workbook is encrypted.');
    return r.wb;
  }
  const { importFile, mergeImport } = await import('../../io/importer');
  const res = await importFile(file, dateOrder);
  return mergeImport(createWorkbook(file.name.replace(/\.[^.]+$/, '')), res, true);
}

/** Compare this workbook with another one already read in. */
export function compareWith(other: Workbook): WorkbookDiff {
  const { wb, engine } = useStore.getState();
  const eo = new CalcEngine(other);
  return compareWorkbooks(wb, (sh, r, c) => engine.getValue(sh.id, r, c), other, (sh, r, c) => eo.getValue(sh.id, r, c));
}

const shown = (side: CellSide, kind: DiffKind): string => {
  if (kind === 'format') return describeStyle(side.style);
  if (kind === 'formula') return isFormula(side.raw) ? String(side.raw) : side.raw === null ? '(empty)' : `${formatValue(side.raw as never, side.style?.nf).text} (no formula)`;
  const v = side.value;
  if (v === null || v === undefined || v === '') return '(empty)';
  return isError(v) ? v.code : formatValue(v, side.style?.nf).text;
};

export function CompareDialog({ onClose }: { onClose: () => void }) {
  const [file, setFile] = useState<string>('');
  const [diff, setDiff] = useState<WorkbookDiff | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const [kinds, setKinds] = useState<Record<DiffKind, boolean>>({ value: true, formula: true, format: true });
  const [more, setMore] = useState<Record<string, boolean>>({});
  const s = useStore.getState;

  const pick = async () => {
    const { pickFile } = await import('../shell/fileActions');
    const f = await pickFile('.xlsx,.xlsm,.xls,.ods,.csv,.meebi,.tank,.json');
    if (!f) return;
    setBusy(true); setError('');
    try {
      const other = await loadWorkbookFile(f, s().wb.settings.dateOrder);
      setDiff(compareWith(other));
      setFile(f.name);
      setMore({});
    } catch (e) { setError(`Couldn't read ${f.name}: ${(e as Error).message}`); }
    finally { setBusy(false); }
  };

  const keep = (d: CellDiff) => d.kinds.some(k => kinds[k]);
  const visible = useMemo(() => diff?.sheets.map(sd => ({ ...sd, list: sd.cells.filter(keep) })) ?? [], [diff, kinds]); // eslint-disable-line react-hooks/exhaustive-deps

  const go = (sheetId: string, r: number, c: number) => {
    const st = s();
    if (st.view !== 'sheet') st.setView('sheet');
    if (st.activeSheetId !== sheetId) st.setActiveSheet(sheetId);
    st.select(sheetId, { r, c });
    requestAnimationFrame(() => window.dispatchEvent(new Event('meebi:reveal')));
  };

  /** The differences as rows on a new sheet (one undo step). */
  const toSheet = () => {
    if (!diff) return;
    const rows: Raw[][] = [['Sheet', 'Cell', 'What changed', `Before (${file})`, 'After (this workbook)']];
    for (const sd of visible) {
      if (sd.status === 'added') rows.push([sd.name, '', 'Sheet added', '', '']);
      else if (sd.status === 'removed') rows.push([sd.name, '', 'Sheet removed', '', '']);
      for (const d of sd.list) for (const k of d.kinds.filter(x => kinds[x])) rows.push([sd.name, `${colToLetters(d.c)}${d.r + 1}`, KIND_LABEL[k], shown(d.before, k), shown(d.after, k)]);
    }
    let made = '';
    s().commit('Compare report', wb => { const r = addSheet(wb, 'Compare', rows); made = r.sheet.id; return r.wb; });
    if (made) { s().setActiveSheet(made); s().toast(`Listed ${rows.length - 1} difference${rows.length === 2 ? '' : 's'} on a new sheet.`, 'success'); }
    onClose();
  };

  const changed = visible.filter(x => x.status !== 'same');
  return (
    <Modal title="Compare workbooks" onClose={onClose} width={780}
      footer={<>{diff && <Btn onClick={toSheet} title="Put the list on a new sheet (undo with Ctrl+Z)"><SheetIcon className="h-3.5 w-3.5" />List on a new sheet</Btn>}<Btn variant="primary" onClick={onClose}>Close</Btn></>}>
      <div className="mb-3 flex flex-wrap items-center gap-2 text-sm">
        <Btn onClick={() => { void pick(); }} disabled={busy}><FolderOpen className="h-3.5 w-3.5" />{diff ? 'Compare with another file…' : 'Pick a file to compare with…'}</Btn>
        {busy && <span className="text-xs text-slate-500">Reading and comparing…</span>}
        {file && !busy && <span className="text-xs text-slate-600">This workbook compared with <b>{file}</b> (the earlier version)</span>}
      </div>
      {error && <p className="mb-2 text-sm text-red-600">{error}</p>}
      {!diff && !busy && <p className="text-sm text-slate-600">Pick an .xlsx or .meebi file. Sheets with the same name are compared cell by cell for values, formulas and formats; sheets in only one of the two are listed as added or removed. Nothing in this workbook changes.</p>}
      {diff && (
        <>
          <div className="mb-2 flex flex-wrap items-center gap-3 text-xs text-slate-600">
            <span className="font-medium text-slate-700">{diff.total ? `${diff.total} difference${diff.total === 1 ? '' : 's'}` : 'The workbooks are the same'}</span>
            <span className="flex-1" />
            {(Object.keys(KIND_LABEL) as DiffKind[]).map(k => <Checkbox key={k} checked={kinds[k]} onChange={b => setKinds(x => ({ ...x, [k]: b }))} label={`${KIND_LABEL[k]}s`} />)}
          </div>
          <div className="max-h-[440px] space-y-2 overflow-auto pr-1">
            {changed.length === 0 && <p className="text-sm text-slate-600">No differences of the kinds picked.</p>}
            {changed.map(sd => (
              <div key={sd.name + sd.status} className="rounded border border-slate-200">
                <div className="flex items-center gap-2 border-b border-slate-100 bg-slate-50 px-2.5 py-1.5 text-xs">
                  <FileDiff className="h-3.5 w-3.5 text-slate-500" />
                  <span className="font-semibold text-slate-800">{sd.name}</span>
                  <span className={cx('rounded px-1.5 py-px text-[10px] font-medium', sd.status === 'added' ? 'bg-green-100 text-green-800' : sd.status === 'removed' ? 'bg-red-100 text-red-700' : 'bg-slate-200 text-slate-700')}>
                    {sd.status === 'added' ? 'Added (only in this workbook)' : sd.status === 'removed' ? 'Removed (only in the other file)' : `${sd.differing} cell${sd.differing === 1 ? '' : 's'} changed`}
                  </span>
                  {sd.status === 'changed' && <span className="text-slate-500">{(Object.keys(KIND_LABEL) as DiffKind[]).filter(k => sd.counts[k]).map(k => `${sd.counts[k]} ${KIND_LABEL[k].toLowerCase()}`).join(', ')}</span>}
                  <span className="flex-1" />
                  {sd.status === 'added' && sd.sheetId && <button type="button" className="text-blue-700 hover:underline" onClick={() => { go(sd.sheetId!, 0, 0); onClose(); }}>Go to sheet</button>}
                </div>
                {sd.list.length > 0 && (
                  <table className="w-full text-xs">
                    <tbody>
                      {(more[sd.name] ? sd.list : sd.list.slice(0, SHOWN)).map(d => (
                        <tr key={d.r + ':' + d.c} className="border-b border-slate-50 align-top last:border-0 hover:bg-blue-50/40">
                          <td className="w-14 px-2.5 py-1 font-mono text-slate-700">{colToLetters(d.c)}{d.r + 1}</td>
                          <td className="py-1">
                            {d.kinds.filter(k => kinds[k]).map(k => (
                              <div key={k} className="flex items-start gap-1.5 py-px">
                                <span className={cx('mt-px shrink-0 rounded px-1 text-[10px] font-medium', KIND_TONE[k])}>{KIND_LABEL[k]}</span>
                                <span className="min-w-0 break-all text-slate-500 line-through decoration-slate-300">{shown(d.before, k)}</span>
                                <ArrowRight className="mt-0.5 h-3 w-3 shrink-0 text-slate-400" />
                                <span className="min-w-0 break-all text-slate-800">{shown(d.after, k)}</span>
                              </div>
                            ))}
                          </td>
                          <td className="w-16 px-2 py-1 text-right">
                            <button type="button" title="Go to this cell" className="inline-flex items-center gap-0.5 text-blue-700 hover:underline" onClick={() => { go(sd.sheetId!, d.r, d.c); onClose(); }}><LocateFixed className="h-3 w-3" />Go To</button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
                {!more[sd.name] && sd.list.length > SHOWN && <button type="button" className="w-full px-2.5 py-1 text-left text-xs text-blue-700 hover:underline" onClick={() => setMore(m => ({ ...m, [sd.name]: true }))}>Show all {sd.list.length}</button>}
                {sd.truncated && <p className="px-2.5 py-1 text-[11px] text-slate-500">Only the first {sd.cells.length} changed cells are listed.</p>}
              </div>
            ))}
          </div>
        </>
      )}
    </Modal>
  );
}
