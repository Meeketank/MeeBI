import { useEffect, useMemo, useState } from 'react';
import { History, RotateCcw, Save, ChevronRight, AlertTriangle, Wrench } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, TextInput, cx, EmptyState } from '../common';
import { listVersions, loadVersion, saveVersion, type VersionEntry } from '../../io/persist';
import { explainFormula, ERROR_HELP, type ExplainNode } from '../../engine/explain';
import { suggestFixes, describeFormula, type FormulaFix } from '../../engine/fixFormula';
import { isFormula } from '../../engine/formula/parser';
import { addrToA1 } from '../../engine/address';
import { askConfirm } from '../ask';

// ── Version history ─────────────────────────────────────────────────────

export function VersionsDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const [list, setList] = useState<VersionEntry[]>([]);
  const [label, setLabel] = useState('');
  const refresh = () => listVersions(wb.id).then(setList);
  useEffect(() => { refresh(); }, [wb.id]); // eslint-disable-line react-hooks/exhaustive-deps
  const restore = async (v: VersionEntry) => {
    if (!(await askConfirm('Restore this version?', `The workbook will go back to how it was on ${new Date(v.at).toLocaleString()}. You can undo this with Ctrl+Z.`, { okLabel: 'Restore' }))) return;
    const old = await loadVersion(v.key);
    if (!old) { useStore.getState().toast('That version could not be loaded.', 'error'); return; }
    await saveVersion(useStore.getState().wb, 'Before restoring an older version');
    useStore.getState().commit('Restore version', () => ({ ...old, id: wb.id }));
    useStore.getState().toast('Version restored.', 'success');
    onClose();
  };
  return (
    <Modal title="Version history" onClose={onClose} width={560}>
      <p className="mb-3 text-sm text-slate-600">Snapshots are taken automatically every 10 minutes while you work, and whenever you save one here. They're stored in this browser.</p>
      <div className="mb-4 flex gap-2">
        <TextInput value={label} onChange={e => setLabel(e.target.value)} placeholder="Name this version (optional)" />
        <Btn variant="primary" onClick={async () => { await saveVersion(wb, label.trim() || 'Saved version'); setLabel(''); refresh(); useStore.getState().toast('Version saved.', 'success'); }}><Save className="h-4 w-4" />Save version</Btn>
      </div>
      {!list.length ? <EmptyState icon={<History className="h-6 w-6" />} title="No versions yet">Save one now, or keep working. A snapshot is taken automatically.</EmptyState> : (
        <div className="max-h-80 overflow-auto rounded-lg border border-slate-200">
          {list.map(v => (
            <div key={v.key} className="flex items-center gap-3 border-b border-slate-100 px-3 py-2 last:border-0">
              <History className="h-4 w-4 text-slate-400" />
              <div className="flex-1">
                <div className="text-sm font-medium text-slate-800">{v.label}</div>
                <div className="text-xs text-slate-500">{new Date(v.at).toLocaleString()} · {v.sheets} sheet{v.sheets === 1 ? '' : 's'} · {v.cells.toLocaleString()} cells</div>
              </div>
              <Btn size="sm" onClick={() => restore(v)}><RotateCcw className="h-3.5 w-3.5" />Restore</Btn>
            </div>
          ))}
        </div>
      )}
    </Modal>
  );
}

// ── Formula explainer ───────────────────────────────────────────────────

function Tree({ n, depth = 0 }: { n: ExplainNode; depth?: number }) {
  const [open, setOpen] = useState(depth < 2);
  return (
    <div className={cx(depth > 0 && 'ml-4 border-l border-slate-200 pl-3')}>
      <button type="button" onClick={() => setOpen(o => !o)} className="flex w-full items-start gap-2 rounded px-1 py-1 text-left hover:bg-slate-50">
        <ChevronRight className={cx('mt-0.5 h-3.5 w-3.5 shrink-0 text-slate-400 transition-transform', open && 'rotate-90', !n.children.length && 'invisible')} />
        <div className="min-w-0 flex-1">
          <code className="break-all text-[12px] text-slate-800">{n.text || '∅'}</code>
          <div className="text-xs text-slate-500">{n.what}</div>
        </div>
        <span className={cx('shrink-0 rounded px-1.5 py-0.5 text-xs font-medium tabular-nums', n.error ? 'bg-red-50 text-red-700' : 'bg-emerald-50 text-emerald-800')}>{n.value}</span>
      </button>
      {open && n.children.map((c, i) => <Tree key={i} n={c} depth={depth + 1} />)}
    </div>
  );
}

/** First (deepest) sub-expression that produces the error — the root cause. */
function rootCause(n: ExplainNode): ExplainNode | null {
  if (!n.error) return null;
  for (const c of n.children) { const r = rootCause(c); if (r) return r; }
  return n;
}

export function ExplainDialog({ onClose }: { onClose: () => void }) {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId)!);
  const engine = useStore(s => s.engine);
  useStore(s => s.gen);
  const rg = useStore.getState().selectedRange();
  const raw = sheet.rows[rg.r1]?.[rg.c1] ?? null;
  const tree = useMemo(() => (isFormula(raw) ? explainFormula(raw as string, engine, sheet.id, rg.r1, rg.c1) : null), [raw, engine, sheet.id, rg.r1, rg.c1]);
  const cause = tree && 'children' in tree ? rootCause(tree) : null;
  const sentence = useMemo(() => (isFormula(raw) ? describeFormula(raw as string) : null), [raw]);
  const fixes = useMemo(() => {
    if (!isFormula(raw) || !cause) return [];
    const s = useStore.getState();
    return suggestFixes(raw as string, engine, sheet.id, rg.r1, rg.c1, {
      sheets: s.wb.sheets.map(x => x.name), names: (s.wb.names ?? []).map(n => n.name),
      tables: s.wb.tables.map(t => ({ name: t.name, columns: s.model.dataset(t.id)?.headers ?? [] })),
    });
  }, [raw, cause, engine, sheet.id, rg.r1, rg.c1]);
  const apply = (f: FormulaFix) => {
    const err = useStore.getState().setCellInput(sheet.id, rg.r1, rg.c1, f.formula);
    if (err) useStore.getState().toast(err, 'error'); else useStore.getState().toast(`${addrToA1(rg.r1, rg.c1)} fixed. Ctrl+Z puts the old formula back.`, 'success');
  };
  return (
    <Modal title={`Explain ${addrToA1(rg.r1, rg.c1)}`} onClose={onClose} width={720}>
      {!isFormula(raw) ? <p className="text-sm text-slate-600">{raw === null ? 'This cell is empty.' : `This cell contains a constant ${typeof raw === 'number' ? 'number' : typeof raw === 'boolean' ? 'logical value' : 'text'}: ${String(raw)}. Select a cell with a formula to see how it's calculated.`}</p>
        : !tree ? null : !('children' in tree) ? <p className="text-sm text-red-700">This formula can't be read: {tree.error}</p> : (
          <>
            {sentence && <p className="mb-3 rounded-lg bg-blue-50 p-3 text-sm leading-6 text-blue-950">{sentence}</p>}
            {cause && (
              <div className="mb-3 flex gap-2 rounded-lg border border-red-200 bg-red-50 p-3 text-sm text-red-900">
                <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0" />
                <div><b>{cause.error}</b> starts at <code className="rounded bg-white px-1">{cause.text}</code> ({cause.what}). {ERROR_HELP[cause.error!] ?? ''}</div>
              </div>
            )}
            {fixes.length > 0 && (
              <div className="mb-3">
                <div className="mb-1 flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-slate-500"><Wrench className="h-3.5 w-3.5" />Fixes that work here</div>
                <ul className="space-y-1.5">
                  {fixes.map(f => (
                    <li key={f.formula} className="flex items-start gap-3 rounded-lg border border-slate-200 bg-white p-2.5">
                      <div className="min-w-0 flex-1">
                        <div className="text-sm font-medium text-slate-900">{f.title}{!f.repair && <span className="ml-2 rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-normal text-slate-500">hides the error</span>}</div>
                        <div className="text-xs text-slate-600">{f.why}</div>
                        <code className="mt-1 block truncate rounded bg-slate-50 px-1.5 py-0.5 font-mono text-[11.5px] text-slate-800" title={f.formula}>{f.formula}</code>
                        <div className="mt-0.5 text-[11px] text-slate-500">Result: {f.value}</div>
                      </div>
                      <Btn size="sm" onClick={() => apply(f)}>Apply</Btn>
                    </li>
                  ))}
                </ul>
              </div>
            )}
            <p className="mb-2 text-xs text-slate-500">Each part of the formula with its current value. Click a row to expand or collapse it.</p>
            <div className="max-h-[40vh] overflow-auto"><Tree n={tree} /></div>
          </>
        )}
    </Modal>
  );
}

// ── Ask your data ──────────────────────────────────────────────────────

export { AskDialog } from './AskChat';

