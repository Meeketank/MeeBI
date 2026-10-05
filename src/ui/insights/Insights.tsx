import { useEffect, useMemo, useState } from 'react';
import { Sparkles, History, RotateCcw, Save, ChevronRight, AlertTriangle, Plus, Wrench } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, TextInput, cx, EmptyState } from '../common';
import { listVersions, loadVersion, saveVersion, type VersionEntry } from '../../io/persist';
import { explainFormula, ERROR_HELP, type ExplainNode } from '../../engine/explain';
import { suggestFixes, describeFormula, type FormulaFix } from '../../engine/fixFormula';
import { loadLocalModel, saveLocalModel, askLocalModel, type LocalModelSettings } from '../../engine/localModel';
import { answer, describeAnswer, type NlqResult } from '../../engine/nlq';
import { readQuestion } from '../../engine/vocabulary';
import { profileWorkbook } from '../../engine/understand';
import { isFormula } from '../../engine/formula/parser';
import { addrToA1 } from '../../engine/address';
import { VisualBody } from '../report/VisualBody';
import type { Visual } from '../../engine/types';
import { askConfirm } from '../ask';
import { analyze, type AnalystResult } from '../../engine/analyst';
import { askAssist } from '../../macros/assist';
import { AnalysisAnswer, LackingNote } from './AnalysisView';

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
            <LocalModelPanel formula={raw as string} error={cause?.error ?? null} />
          </>
        )}
    </Modal>
  );
}

function LocalModelPanel({ formula, error }: { formula: string; error: string | null }) {
  const [cfg, setCfg] = useState(loadLocalModel);
  const [open, setOpen] = useState(false);
  const [state, setState] = useState<{ busy?: boolean; text?: string; fail?: string } | null>(null);
  const update = (patch: Partial<LocalModelSettings>) => { const next = { ...cfg, ...patch }; setCfg(next); saveLocalModel(next); };
  const ask = async () => {
    setState({ busy: true });
    try { setState({ text: await askLocalModel(cfg, formula, error) }); }
    catch (e) { setState({ fail: `Could not reach ${cfg.model} at ${cfg.url} (${(e as Error).message}). Is Ollama running, with OLLAMA_ORIGINS set to allow this app?` }); }
  };
  return (
    <div className="mt-3 rounded-lg border border-slate-200 p-2.5 text-sm">
      <button type="button" className="flex w-full items-center gap-1.5 text-left text-xs font-medium text-slate-600" onClick={() => setOpen(o => !o)}>
        <ChevronRight className={cx('h-3.5 w-3.5 transition-transform', open && 'rotate-90')} />Local model (optional, off unless you turn it on)
      </button>
      {open && (
        <div className="mt-2 space-y-2">
          <label className="flex items-center gap-2 text-xs text-slate-700"><input type="checkbox" checked={cfg.enabled} onChange={e => update({ enabled: e.target.checked })} />Use a model running on this computer (Ollama)</label>
          {cfg.enabled && <>
            <div className="flex gap-2">
              <TextInput value={cfg.url} onChange={e => update({ url: e.target.value })} placeholder="http://localhost:11434" aria-label="Model address" />
              <TextInput value={cfg.model} onChange={e => update({ model: e.target.value })} placeholder="llama3" aria-label="Model name" className="w-36" />
              <Btn size="sm" onClick={ask} disabled={state?.busy}>{state?.busy ? 'Asking' : 'Explain'}</Btn>
            </div>
            <p className="text-[11px] text-slate-500">Only the formula{error ? ' and its error code are' : ' is'} sent, never cell values, and only to this address.</p>
            {state?.text && <p className="whitespace-pre-wrap rounded bg-slate-50 p-2 text-[13px] leading-6 text-slate-800">{state.text}</p>}
            {state?.fail && <p className="text-xs text-red-600">{state.fail}</p>}
          </>}
        </div>
      )}
    </div>
  );
}

// ── Ask your data ──────────────────────────────────────────────────────

export function AskDialog({ onClose, initial }: { onClose: () => void; initial?: string }) {
  const model = useStore(s => s.model);
  const tables = useStore(s => s.wb.tables);
  const measures = useStore(s => s.wb.measures);
  useStore(s => s.gen);
  const [q, setQ] = useState(initial ?? '');
  // the business analyst answers first; a plain chart answer is kept alongside it
  const solve = (text: string) => ({ deep: analyze(text, useStore.getState().model), chart: answer(text, useStore.getState().model) });
  const [state, setState] = useState<{ asked: string; deep: AnalystResult | null; chart: NlqResult | null; busy?: boolean } | null>(() => (initial ? { asked: initial, ...solve(initial) } : null));
  const [tab, setTab] = useState(0);
  const [showChart, setShowChart] = useState(false);
  const res: NlqResult | null | 'none' = !state ? null : state.chart ?? (state.deep || state.busy ? null : 'none');
  const suggestions = useMemo(() => {
    // questions built from what the data is about, so they work on any file
    const out: string[] = [];
    const p = profileWorkbook(model)[0];
    if (!p) return out;
    const sp = (n: string) => n.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_]+/g, ' ').replace(/\s+(cr|inr|usd|rs|lakhs?|pct)$/i, '').trim().toLowerCase();
    const noun = (n: string) => sp(n).replace(/\s*\b(name|title|id|code)\b\s*/g, ' ').trim() || p.subject.one;
    const money = measures[0]?.name ?? (p.money ?? p.sums[0] ?? p.measures[0])?.name;
    const cat = p.categories[0], ent = p.entities[0];
    if (ent && money) out.push(`which ${noun(ent.name)} has the highest ${sp(money)}`);
    if (cat && money) out.push(`which ${sp(cat.name)} has the lowest ${sp(money)}`);
    if (ent && cat && money) out.push(`top 3 ${noun(ent.name)} by ${sp(money)} in each ${sp(cat.name)}`);
    if (cat?.top[0] && p.subject.many !== 'rows') out.push(`how many ${p.subject.many} are in ${cat.top[0].label}`);
    if (money && p.trendDate) out.push(`${sp(money)} by month`);
    if (money) out.push(`what drives ${sp(money)}?`);
    if (!out.length && tables[0]) out.push(`how many ${tables[0].name}`);
    return out.slice(0, 5);
  }, [model, tables, measures]);
  const run = async (text = q) => {
    const asked = text.trim();
    if (!asked) return;
    setQ(text); setTab(0); setShowChart(false);
    // let "Reading your question" show before a big table is worked through
    setState({ asked, deep: null, chart: null, busy: true });
    await new Promise<void>(r => requestAnimationFrame(() => setTimeout(r, 0)));
    const first = solve(asked);
    // a real question that only matched one column ("where is the business creating sales but…") was not understood
    const weak = !first.deep && !!first.chart && first.chart.confidence <= 0.6 && asked.split(/\s+/).length >= 7 && /\?\s*$|^\s*(where|why|which|what|how|is|are|does|do|did|should|can|could|would)\b/i.test(asked);
    if (first.deep || (first.chart && !weak)) { setState({ asked, ...first }); return; }
    // only a finished question the app can't read goes to the helper, with sheet and column names only
    setState({ asked, deep: null, chart: null, busy: true });
    const s = useStore.getState();
    const outline = s.wb.tables.map(t => ({ name: t.name, columns: s.model.dataset(t.id)?.headers ?? [] }));
    const lines = await askAssist(asked, outline, 5000);
    let found: { deep: AnalystResult | null; chart: NlqResult | null } = { deep: null, chart: null };
    for (const line of lines ? lines.split('\n') : []) {
      const r = solve(line);
      if (r.deep || r.chart) { found = r; break; }
    }
    // nothing better from the helper: keep the app's own reading
    if (!found.deep && !found.chart) found = first;
    setState(cur => (cur?.asked === asked ? { asked, ...found } : cur));
  };
  const addToReport = () => {
    if (!res || res === 'none') return;
    const s = useStore.getState();
    if (!s.wb.reports.length) s.addReport(); else if (!s.activeReportId) s.setActiveReport(s.wb.reports[0].id);
    s.setView('report');
    s.addVisual({ ...res.visual });
    s.toast('Added to the report. Change it anytime in the pane on the right.', 'success');
    onClose();
  };
  const preview: Visual | null = res && res !== 'none' ? { ...res.visual, id: 'nlq-preview', layout: { x: 0, y: 0, w: 6, h: 6 } } : null;
  const deep = state?.deep;
  const items = deep ? [...deep.analyses.map(a => ({ kind: 'a' as const, a })), ...deep.lacking.map(l => ({ kind: 'l' as const, l }))] : [];
  const cur = items[Math.min(tab, Math.max(0, items.length - 1))];
  // the chart's answer in words, so a chart is never the whole answer
  const said = useMemo(() => (res && res !== 'none' ? describeAnswer(res, model) : null), [res, model]);
  // misspellings that were put right, shown so the reading can be checked
  const readAs = useMemo(() => (state?.asked ? readQuestion(state.asked, model) : null), [state?.asked, model]);
  const chartBlock = preview && res && res !== 'none' && (
    <div className="mt-4">
      {said && <p className="mb-2 rounded-lg bg-blue-50 p-3 text-sm font-medium leading-6 text-slate-800">{said}</p>}
      <p className="mb-2 text-sm text-slate-600">{res.interpretation}</p>
      <div className="h-72 rounded-lg border border-slate-200 bg-white pt-2">
        <VisualBody visual={preview} filters={preview.filters} onCross={() => undefined} />
      </div>
      <div className="mt-3 flex justify-end"><Btn variant="primary" onClick={addToReport}><Plus className="h-4 w-4" />Add to report</Btn></div>
    </div>
  );
  return (
    <Modal title={<span className="flex items-center gap-2"><Sparkles className="h-4 w-4 text-blue-600" />Ask about your data</span>} onClose={onClose} width={860}>
      {!tables.length ? <p className="text-sm text-slate-600">Create or import a table first, then ask questions like "revenue by region" or "where are we losing money?".</p> : (
        <>
          <form onSubmit={e => { e.preventDefault(); run(); }} className="flex gap-2">
            <TextInput autoFocus value={q} onChange={e => setQ(e.target.value)} placeholder='Ask anything, e.g. "which employees are likely to leave and why?" or "top 10 customers by revenue"' />
            <Btn variant="primary" type="submit" disabled={!q.trim() || !!state?.busy}>Ask</Btn>
          </form>
          {!state && <div className="mt-2 flex flex-wrap gap-1.5">{suggestions.map(sg => <button type="button" key={sg} onClick={() => run(sg)} className="rounded-full bg-slate-100 px-3 py-1 text-xs text-slate-700 hover:bg-blue-50 hover:text-blue-700">{sg}</button>)}</div>}
          {state?.busy && <p className="mt-4 text-sm text-slate-500">Reading your question…</p>}
          {!state?.busy && readAs && readAs.fixes.length > 0 && <p className="mt-2 text-xs text-slate-500">Read as: "{readAs.text}"</p>}
          {res === 'none' && <p className="mt-4 text-sm text-amber-800">I couldn't match that to your data yet. Name a column (e.g. "{measures[0]?.name ?? 'Revenue'}") and what to group by ("by Region", "by month"), or ask a business question such as "what drives {measures[0]?.name ?? 'sales'}?".</p>}
          {items.length > 0 && (
            <div className="mt-4">
              {items.length > 1 && (
                <div className="mb-3 flex flex-wrap gap-1.5" role="tablist" aria-label="Answers">
                  {items.map((it, k) => <button type="button" role="tab" aria-selected={k === tab} key={k} onClick={() => setTab(k)} className={cx('rounded-full px-3 py-1 text-xs', k === tab ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-700 hover:bg-blue-50')}>{it.kind === 'a' ? it.a.title : it.l.title}</button>)}
                </div>
              )}
              <div className="max-h-[62vh] overflow-auto pr-1">
                {cur?.kind === 'a' && <AnalysisAnswer key={tab} a={cur.a} onDone={onClose} />}
                {cur?.kind === 'l' && <LackingNote l={cur.l} />}
                {preview && !showChart && <button type="button" className="mt-3 text-xs text-blue-700 hover:underline" onClick={() => setShowChart(true)}>Just show it as a chart</button>}
                {showChart && chartBlock}
              </div>
            </div>
          )}
          {!items.length && chartBlock}
        </>
      )}
    </Modal>
  );
}

