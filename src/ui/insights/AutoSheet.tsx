// Auto tab > Auto sheet: shows how MeeBI read the sheet (what each column and
// line is, what it assumed), lets the user correct the assumptions, then builds
// everything for that sheet: its figures as plain tables, formatting, a report
// beside it (plan against actual, month by month), pivot tables and a dashboard.

import { useMemo, useState } from 'react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Modal, Btn, Checkbox } from '../common';
import { readWorkbookSheet, buildAutoSheet, figuresPlan, figuresPivots, mainFigure } from '../../engine/autoSheet';
import { recommendDashboards } from '../../engine/recommend';
import { recommendPivots } from '../../engine/autopivot';
import type { SheetReading } from '../../engine/reportReader';

export interface AutoSheetOptions { format: boolean; pivots: boolean; dashboard: boolean }

/** Builds everything for one sheet. Returns a line saying what was made. */
export async function runAutoSheet(sheetId: string, answers: Record<string, number>, opts: AutoSheetOptions = { format: true, pivots: true, dashboard: true }): Promise<string> {
  const s = useStore.getState();
  const sheet = s.wb.sheets.find(x => x.id === sheetId);
  if (!sheet) return 'That sheet is gone.';
  const res = buildAutoSheet(s.wb, sheetId, (sid, r, c) => s.engine.getValue(sid, r, c), answers);
  if (!res || !res.tableIds.length) {
    // a plain list already: work on its own tables
    const own = s.wb.tables.filter(t => t.sheetId === sheetId);
    if (!own.length) return `No table of figures was found on ${sheet.name}.`;
    if (opts.format) s.autoFormat(sheetId);
    let pivots = 0, dash = 0;
    const st = useStore.getState();
    if (opts.pivots) {
      const have = new Set(st.wb.pivots.map(p => p.name.toLowerCase()));
      const defs = recommendPivots(st.wb, st.model, own[0].id).map(p => p.def).filter(d => !have.has(d.name.toLowerCase()));
      if (defs.length) { st.commit('Auto sheet pivots', w => ({ ...w, pivots: [...w.pivots, ...defs] })); pivots = defs.length; }
    }
    if (opts.dashboard) {
      const plan = recommendDashboards(useStore.getState().wb, useStore.getState().model, own[0].id)[0];
      if (plan) { const { applyPlan } = await import('../report/Recommend'); applyPlan({ ...plan, title: `${sheet.name}: ${plan.title}` }, { navigate: false }); dash = 1; }
    }
    useStore.getState().setActiveSheet(sheetId);
    return `${sheet.name} is a plain table already: ${opts.format ? 'formatted it, ' : ''}built ${pivots} pivot table${pivots === 1 ? '' : 's'}${dash ? ' and a dashboard' : ''}.`;
  }
  s.commit(`Auto sheet: ${sheet.name}`, () => res.wb);
  if (opts.format) { useStore.getState().autoFormat(sheetId); if (res.dataSheetId) useStore.getState().autoFormat(res.dataSheetId); }
  const name = sheet.name;
  let pivots = 0;
  if (opts.pivots) {
    const defs = res.tableIds.slice(0, 2).flatMap((id, i) => figuresPivots(id, res.tidy[i], i ? `${name} ${i + 1}` : name));
    if (defs.length) {
      useStore.getState().commit('Auto sheet pivots', w => ({ ...w, pivots: [...w.pivots.filter(p => !defs.some(d => d.name === p.name)), ...defs] }));
      pivots = defs.length;
      // the first one beside the report, the others in the pivot list
      const rep = useStore.getState().wb.sheets.find(x => x.id === res.reportSheetId);
      if (rep) {
        useStore.getState().placePivot(defs[0].id, { sheetId: rep.id, r: 2, c: 7 });
        try { await useStore.getState().refreshPivots(defs[0].id); } catch { /* drawn when the sheet is opened */ }
      }
    }
  }
  let dash = false;
  if (opts.dashboard) {
    const plan = figuresPlan(res.tableIds[0], res.tidy[0], `${name}: ${mainFigure(res.tidy[0]) ?? 'figures'}`);
    if (plan?.visuals.length) { const { applyPlan } = await import('../report/Recommend'); applyPlan(plan, { navigate: false }); dash = true; }
  }
  if (res.reportSheetId) useStore.getState().setActiveSheet(res.reportSheetId);
  useStore.setState({ view: 'sheet' });
  const compared = res.comparisons.length ? ', compared plan with actual' : '';
  return `Auto sheet: read ${name} into ${res.tableIds.length} table${res.tableIds.length > 1 ? 's' : ''}${compared}, wrote the report beside it${pivots ? `, ${pivots} pivot table${pivots > 1 ? 's' : ''}` : ''}${dash ? ' and a dashboard (Report view)' : ''}.`;
}

function describe(reading: SheetReading): string[] {
  const out: string[] = [];
  for (const t of reading.tables) {
    const first = t.kinds.findIndex(k => k === 'number' || k === 'rate');
    const dims = t.headers.slice(0, first).filter(h => h !== 'Month');
    const figs = t.headers.slice(first).map((h, i) => (t.kinds[first + i] === 'rate' ? `${h} (rate, averaged)` : h));
    out.push(`${t.name ? `${t.name}: ` : ''}${t.rows.length} lines by ${dims.join(', ')}. Figures: ${figs.join(', ')}.${t.scenarios.length ? ` Has ${t.scenarios.join(' and ').toLowerCase()} figures.` : ''}`);
  }
  return out;
}

export function AutoSheetDialog({ onClose }: { onClose: () => void }) {
  const sheetId = useStore(s => s.activeSheetId);
  const wb = useStore(s => s.wb);
  const engine = useStore(s => s.engine);
  const sheet = wb.sheets.find(s => s.id === sheetId);
  const [answers, setAnswers] = useState<Record<string, number>>({});
  const [opts, setOpts] = useState<AutoSheetOptions>({ format: true, pivots: true, dashboard: true });
  const [busy, setBusy] = useState(false);
  const reading = useMemo(() => (sheet ? readWorkbookSheet(wb, sheet.id, (sid, r, c) => engine.getValue(sid, r, c), answers) : null), [wb, sheet, engine, answers]);
  const lines = reading ? describe(reading) : [];
  const build = async () => {
    if (!sheet) return;
    setBusy(true);
    try {
      const msg = await runAutoSheet(sheet.id, Object.fromEntries((reading?.questions ?? []).map(q => [q.id, q.answer])), opts);
      useStore.getState().toast(msg, 'success');
      onClose();
    } finally { setBusy(false); }
  };
  return (
    <Modal title={`Auto sheet: ${sheet?.name ?? ''}`} onClose={onClose} width={620}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={busy || !sheet} onClick={() => { void build(); }}>{busy ? 'Building…' : 'Build'}</Btn></>}>
      <div className="space-y-3 text-sm text-slate-700">
        <p>Reads this sheet from its own headings, lines and figures, then builds: the figures as plain tables, formatting, a report beside the sheet (plan against actual, month by month), pivot tables and a dashboard.</p>
        {!reading?.tables.length ? (
          <p className="rounded-md bg-amber-50 p-2 text-amber-800">No report layout was found on this sheet. If it holds a plain table, Build formats it and makes pivot tables and a dashboard from it.</p>
        ) : (
          <div>
            <div className="mb-1 font-semibold">How I read it</div>
            <ul className="list-disc space-y-1 pl-5">{lines.map((l, i) => <li key={i}>{l}</li>)}</ul>
          </div>
        )}
        {!!reading?.questions.length && (
          <div>
            <div className="mb-1 font-semibold">Please check</div>
            {reading.questions.map(q => (
              <div key={q.id} className="mb-2 rounded-md border border-slate-200 p-2">
                <div className="mb-1">{q.text}</div>
                <div className="flex flex-wrap gap-3">
                  {q.options.map((o, i) => (
                    <label key={o} className="inline-flex cursor-pointer items-center gap-1.5">
                      <input type="radio" name={q.id} checked={q.answer === i} onChange={() => setAnswers(a => ({ ...a, [q.id]: i }))} className="accent-blue-600" />{o}
                    </label>
                  ))}
                </div>
              </div>
            ))}
          </div>
        )}
        {!!reading?.notes.length && (
          <details>
            <summary className="cursor-pointer font-semibold">What was left out, and why ({reading.notes.length})</summary>
            <ul className="mt-1 list-disc space-y-1 pl-5 text-slate-600">{reading.notes.map((n, i) => <li key={i}>{n}</li>)}</ul>
          </details>
        )}
        <div className="flex flex-wrap pt-1">
          <Checkbox checked={opts.format} onChange={b => setOpts(o => ({ ...o, format: b }))} label="Format" />
          <Checkbox checked={opts.pivots} onChange={b => setOpts(o => ({ ...o, pivots: b }))} label="Pivot tables" />
          <Checkbox checked={opts.dashboard} onChange={b => setOpts(o => ({ ...o, dashboard: b }))} label="Dashboard" />
        </div>
      </div>
    </Modal>
  );
}

/** Opens Auto sheet for the sheet on screen. */
export function openAutoSheet() { useUi.getState().open('autoSheet'); }
