// Ask: a conversation about the open data. Answers come in plain sentences with the real
// figures, a chart that can go on a report, and questions worth asking next. Follow-ups carry
// on from the last answer, and on a report page Ask reads the charts being looked at.

import { LocalTaskPanel } from './LocalTaskPanel';
import { AskTablePicker } from './AskTablePicker';
import { toolRequest } from './askTools';
import { setPendingImage } from '../tools/ImageTool';
import { useEffect, useMemo, useRef, useState } from 'react';
import { create } from 'zustand';
import { Sparkles, Plus, Send, RotateCcw, BarChart3, ChevronDown, ChevronRight, LayoutDashboard, Play, Database, Copy, Table2, ScanText, Code2 } from 'lucide-react';
import { openCodeStudio } from '../code/nav';
import { useStore } from '../../store/store';
import { newId } from '../../engine/address';
import { applyLearning } from '../../engine/definitions';
import { Modal, Btn, cx } from '../common';
import { converse, starters, type Reply, type Turn, type PageSeen } from '../../engine/assistant';
import type { Verification } from '../../engine/assistant/types';
import { verificationSummary } from '../../engine/interpret/verify';
import { readQuestion } from '../../engine/vocabulary';
import { askAssist } from '../../macros/assist';
import { VisualBody } from '../report/VisualBody';
import { effectiveFilters, visualQueryInput } from '../report/visualData';
import { runQuery } from '../../engine/query';
import { AnalysisAnswer, LackingNote, AnswerChart, ResultGrid, ProofBox } from './AnalysisView';
import { applyBuild, applyRename, summariseItems, type BuildResult } from '../../store/askBuild';
import { offlineStatus, startOfflineSetup, watchOfflineSetup, percent, useOfflineAi } from '../../store/offlineAi';
import { isDesktop } from '../../desktop';
import { understand, runPlan, readerMissed, forget, changesData, MULTI_STEP, MAKE_ASK, answeredLocally, rememberRephrase, recallRephrased, withPlannerAway, type BrainStage } from '../../store/brain';
import { describeStep } from '../../engine/brain/plan';

/** What a build did, from its checked outcomes: never "made" for something that failed or was only attempted. */
function buildSummary(res: BuildResult): string {
  const ok = res.items.filter(i => i.status === 'verified' || i.status === 'updated' || i.status === 'existing').length;
  const bad = res.items.filter(i => i.status === 'failed' || i.status === 'blocked').length;
  const head = bad ? `Done in part: ${ok} item${ok === 1 ? '' : 's'} made or found and checked, ${bad} not made.` : `Added to the report: ${res.visuals.length} visual${res.visuals.length === 1 ? '' : 's'}${res.measures ? `, ${res.measures} new measure${res.measures === 1 ? '' : 's'}` : ''}${res.columns ? `, ${res.columns} new column${res.columns === 1 ? '' : 's'}` : ''}.`;
  return [head, ...summariseItems(res.items)].join(' ');
}
import { Wand2, ListChecks, AlertTriangle, ArrowRight, LayoutGrid } from 'lucide-react';
import type { Visual } from '../../engine/types';
import { useUi } from '../../store/ui';
import { docRequest } from '../../engine/workbookDoc';
import { isPrepBrief, runPrepBrief } from '../../store/prepBrief';
import { PrepReportView, isPrepOutput } from '../data/PrepReportView';
import { isWholeBriefText, runBrief, type BriefRunReport, type BriefProgress } from '../../store/briefRun';
import { BriefReportView, BriefProgressBar } from './BriefReportView';

interface Msg { id: number; question: string; reply: Reply | null; readAs?: string; made?: string; brief?: BriefRunReport; /** how the request was understood when the brain read it */ via?: 'learned' | 'gemini' | 'offline'; learnedId?: string }

/** A sentence that asks for something to be made, not just answered. */
const MAKE = /^\s*(?:please\s+|can\s+you\s+|could\s+you\s+)?(?:make|create|build|add|insert|draw|put|plot|design|set\s+up|generate)\b|^\s*page\s*\d|\b(?:kpi\s+cards?|slicers?)\s*:|^\s*[-*•]?\s*(?:(?:clustered|stacked|100%)\s+)*(?:bar|column|line|area|pie|donut|(?:filled\s+)?map|table|matrix|scatter(?:\s+plot)?|combo|treemap|funnel|gauge|waterfall|ribbon|line\s+(?:and|&)\s+(?:clustered|stacked)\s+column)(?:\s+chart)?\s*:/i;

/** The conversation, kept while the workbook stays open (closing Ask does not lose it), and saved on
 * this device per workbook, so questions and answers are still there after the app is reopened. */
const CHAT_KEY = 'meebi.ask.history.';
const loadChat = (wbId: string): Msg[] => {
  try { const v = JSON.parse(localStorage.getItem(CHAT_KEY + wbId) ?? 'null'); return Array.isArray(v) ? v.filter(m => m && typeof m.question === 'string') : []; } catch { return []; }
};
const useChat = create<{ wbId: string; msgs: Msg[] }>(() => ({ wbId: '', msgs: [] }));
useChat.subscribe((st, prev) => {
  if (!st.wbId || st.msgs === prev.msgs) return;
  try {
    // the newest answers first, and never more than about 400 KB on this device
    let keep = st.msgs.slice(-40), text = JSON.stringify(keep);
    while (text.length > 400_000 && keep.length > 1) { keep = keep.slice(Math.ceil(keep.length / 4)); text = JSON.stringify(keep); }
    localStorage.setItem(CHAT_KEY + st.wbId, text);
  } catch { /* private window or a full store: this visit only */ }
});
/** Brings back the saved conversation when a workbook is opened in Ask. */
function restoreChat(wbId: string) {
  const cur = useChat.getState();
  if (cur.wbId === wbId) return;
  const msgs = loadChat(wbId);
  for (const m of msgs) if (m.id >= seq) seq = m.id + 1;
  useChat.setState({ wbId, msgs });
}
const NONE: Msg[] = [];
let seq = 1;
/** The offline note is shown once a visit. */
let offlineNoted = false;

/** What the person is looking at: the report page, with each chart's numbers for its current filters. */
function pageSeen(): PageSeen | undefined {
  const s = useStore.getState();
  if (s.view !== 'report') return undefined;
  const rep = s.wb.reports.find(r => r.id === s.activeReportId) ?? s.wb.reports[0];
  const page = rep?.pages.find(p => p.id === s.activePageId) ?? rep?.pages[0];
  if (!page) return undefined;
  return {
    name: page.name, selectedId: s.selectedVisualId,
    visuals: page.visuals.map(v => { const filters = effectiveFilters(page, v, undefined, undefined, rep); let res = null; try { const q = visualQueryInput(s.model, v, filters); res = q ? runQuery(s.model, q) : null; } catch { /* a broken visual is left out */ } return { v, res, filters }; }),
  };
}

export function AskDialog({ onClose, initial }: { onClose: () => void; initial?: string }) {
  const [taskMode, setTaskMode] = useState(false);
  const wbId = useStore(s => s.wb.id);
  const tables = useStore(s => s.wb.tables);
  const model = useStore(s => s.model);
  useStore(s => s.gen);
  const msgs = useChat(s => (s.wbId === wbId ? s.msgs : NONE));
  useEffect(() => { restoreChat(wbId); }, [wbId]);
  const [q, setQ] = useState('');
  const [busy, setBusy] = useState(false);
  const [progress, setProgress] = useState<BriefProgress | null>(null);
  const [stage, setStage] = useState<BrainStage | null>(null);
  const [picking, setPicking] = useState(false);
  const end = useRef<HTMLDivElement>(null);
  const input = useRef<HTMLTextAreaElement>(null);
  const page = useMemo(() => pageSeen(), []); // eslint-disable-line react-hooks/exhaustive-deps
  const firstQs = useMemo(() => {
    const base = starters(model);
    if (page?.visuals.some(v => v.v.category.length)) base.unshift('summarise this page', 'what does the first chart show?');
    return [...base.slice(0, 5), 'clean this data', 'check my formulas', 'summarise this sheet'];
  }, [model, page]);

  useEffect(() => { end.current?.scrollIntoView({ block: 'end', behavior: 'smooth' }); }, [msgs.length, busy]);
  const asked = useRef(false);
  useEffect(() => { if (initial && !asked.current) { asked.current = true; void run(initial); } }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const run = async (text = q) => {
    const asked = text.trim();
    if (!asked || busy) return;
    // offline: everything still works on this device; once a visit, say how to get better answers
    if (!offlineNoted) {
      if (isDesktop()) {
        // the desktop app reads requests with its own offline Q&A once it is set up
        const st = await offlineStatus();
        if (st && st.state !== 'ready') {
          offlineNoted = true;
          useStore.getState().toast(st.state === 'downloading' || st.state === 'verifying'
            ? `Offline Q&A is being set up (${percent(st)}%). Until it is ready, Ask uses MeeBI's built-in understanding. Your data is never shared.`
            : 'Ask is using MeeBI\'s built-in understanding. Offline Q&A will be set up in the background for better answers. Your data is never shared.', 'info', undefined, 8000);
          if (st.state === 'absent' || st.state === 'failed') void startOfflineSetup().then(() => watchOfflineSetup());
        }
      } else if (typeof navigator !== 'undefined' && navigator.onLine === false) {
        offlineNoted = true;
        useStore.getState().toast('You are offline, so Ask uses MeeBI\'s built-in understanding. For better answers, connect to the internet. Your data is never shared either way.', 'info', undefined, 8000);
      }
    }
    // "document this workbook", "download all formulas": the documentation download
    const docAsk = docRequest(asked);
    if (docAsk) { setQ(''); useUi.getState().open('workbookDoc', docAsk); return; }
    setQ('');
    // "clean this data", "summarise this sheet", "convert to JSON": the matching Excel tool opens
    const tool = toolRequest(asked);
    if (tool) {
      const cur = useChat.getState(), wid = useStore.getState().wb.id;
      useChat.setState({ wbId: wid, msgs: [...(cur.wbId === wid ? cur.msgs : []), { id: seq++, question: asked, reply: { text: tool.reply, points: [], followUps: [], confidence: 1 } as Reply }].slice(-40) });
      useUi.getState().open('excelTools', { tool: tool.tool });
      return;
    }
    // a whole brief (prep steps, DAX measures and columns, page by page visuals, derived fields,
    // business questions): every part is done for real, with a progress bar, then one summary
    const whole = isWholeBriefText(asked);
    if (whole) {
      setBusy(true);
      setProgress({ done: 0, total: 1, label: 'Reading the brief' });
      await new Promise<void>(r => requestAnimationFrame(() => setTimeout(r, 0)));
      try {
        const rep = await runBrief(asked, p => setProgress(p), whole);
        if (rep) {
          const reply: Reply = { text: rep.headline, points: [], followUps: ['summarise this data', 'what drives profit?', 'which products lose money?'], confidence: 1 };
          const cur = useChat.getState(), wid = useStore.getState().wb.id;
          useChat.setState({ wbId: wid, msgs: [...(cur.wbId === wid ? cur.msgs : []), { id: seq++, question: asked.length > 300 ? `${asked.slice(0, 300)}...` : asked, reply, brief: rep }].slice(-40) });
          useStore.getState().toast(rep.allDone ? 'All changes done.' : rep.failed ? `Partly done: ${rep.failed} step${rep.failed === 1 ? '' : 's'} not done. See the summary in Ask.` : `Done, but ${rep.unchecked} request${rep.unchecked === 1 ? ' was' : 's were'} not checked. See the summary in Ask.`, rep.allDone ? 'success' : 'info');
          setProgress(null);
          setBusy(false);
          requestAnimationFrame(() => input.current?.focus());
          return;
        }
      } catch (e) {
        console.error('Error running the brief:', e);
      }
      setProgress(null);
      setBusy(false);
    }
    // a data preparation brief (Power Query and Data view steps, then DAX definitions): done, and each step reported
    if (isPrepBrief(asked)) {
      setBusy(true);
      await new Promise<void>(r => requestAnimationFrame(() => setTimeout(r, 80)));
      try {
        const rep = runPrepBrief(asked, { addToReport: true, buildDashboard: true });
        if (rep) {
          const reply: Reply = {
            text: rep.lines[0],
            points: rep.lines.slice(1),
            followUps: ['summarise this data', 'what drives profit?', 'which products lose money?'],
            confidence: 1,
          };
          const cur = useChat.getState(), wid = useStore.getState().wb.id;
          useChat.setState({
            wbId: wid,
            msgs: [...(cur.wbId === wid ? cur.msgs : []), {
              id: seq++,
              question: asked.length > 300 ? `${asked.slice(0, 300)}...` : asked,
              reply,
            }].slice(-40),
          });
          setBusy(false);
          requestAnimationFrame(() => input.current?.focus());
          return;
        }
      } catch (e) {
        console.error('Error running prep brief:', e);
      }
      setBusy(false);
    }
    setBusy(true);
    // let the question and the typing dots show before a big table is worked through
    await new Promise<void>(r => requestAnimationFrame(() => setTimeout(r, 0)));
    // statements (line items down, years across) are read as line, period and value first, so "revenue by year" works
    useStore.getState().prepareStatements();
    // tables that share a key but were never linked are linked first, so a question across them works
    const linked = (await import('../../store/askLinks')).linkTablesForAsk();
    const s = useStore.getState();
    const history: Turn[] = (useChat.getState().wbId === s.wb.id ? useChat.getState().msgs : []).filter(m => m.reply).map(m => ({ question: m.question, reply: m.reply! }));
    let reply: Reply | null = null;
    // on a big table the numbers come from DuckDB, so totals cover every row, not the preview
    const { withBigAnswers } = await import('../../io/bigTables');
    // the page's charts are read inside the pass too, so their numbers come from DuckDB as well
    try { reply = await withBigAnswers(s.model, () => converse(asked, s.model, { page: pageSeen(), history })); } catch (e) { console.error(e); }
    // a question of a shape the helper reworded before is reworded from memory, with no wait for the helper
    if (!reply || reply.confidence < 0.5) {
      const again = recallRephrased(asked);
      if (again) {
        try { const r2 = await withBigAnswers(s.model, () => converse(again, s.model, { page: pageSeen(), history })); if (r2 && (!reply || r2.confidence > reply.confidence)) reply = r2; } catch { /* the usual path below */ }
      }
    }
    if (reply && linked) reply = { ...reply, points: [linked, ...reply.points] };
    if (!reply && asked.split(/\s+/).length >= 4) {
      // a finished sentence the app could not read: the helper rewords it, seeing only the sentence and the sheet and column names
      const outline = s.wb.tables.map(t => ({ name: t.name, columns: t.big ? t.big.columns.map(c => c.name) : (s.model.dataset(t.id)?.headers ?? []) }));
      const lines = await askAssist(asked, outline, 5000);
      for (const line of lines ? lines.split('\n') : []) {
        try { reply = await withBigAnswers(s.model, () => converse(line, s.model, { page: pageSeen(), history })); } catch { reply = null; }
        // learned: the next question said this way is answered from memory, without the helper
        if (reply) { rememberRephrase(asked, line); break; }
      }
    }
    // the built-in reader missed it (no answer, a request with several steps, or an answer that left
    // out a column the request named): the brain reads it, from memory first, else Gemini on the
    // server, which sees only the request and the column headings
    let via: Msg['via'], learnedId: string | undefined, brainMade: string | undefined;
    const several = MULTI_STEP.test(asked) && (MAKE_ASK.test(asked) || !!reply?.macro);
    const unsure = !!reply && (reply.confidence < 0.6 || (!!reply.macro && reply.confidence < 0.9) || (!!reply.choices?.length && !reply.visual));
    // a total, count, average or ranking the built-in reader answered and checked is final: no second
    // reading, no planner, no retry (the Sales revenue question answers at once, from the workbook)
    const settled = !!reply && answeredLocally(asked, reply);
    if (!settled && (several || unsure || ((MAKE_ASK.test(asked) || reply?.visual) && readerMissed(asked, reply)) || (!reply && asked.split(/\s+/).length >= 3))) {
      try {
        const u = await understand(asked, st => setStage(st));
        if (u && 'error' in u) {
          // a timeout, a used-up quota, an outage or online Ask switched off: said plainly, never a silent guess
          // MeeBI's own answer stays; with none, the reason and questions that work on the device
          let tips: string[] = [];
          if (!reply) { try { tips = starters(s.model); } catch { tips = []; } }
          reply = withPlannerAway(reply, u, tips);
        }
        if (u && 'plan' in u) {
          if (u.plan.clarify && !u.plan.steps.length) {
            reply = { text: u.plan.clarify, points: [], followUps: [], confidence: 0.4 };
          } else if (u.check.block.length && changesData(u.plan)) {
            // a plan that would change the data runs only once it passed MeeBI's check
            reply = {
              text: `I didn't change anything, because I couldn't confirm I read this right: ${u.check.block[0]}. Could you say it again, naming the columns? I read it as: ${u.plan.understood || u.plan.steps.map(describeStep).join(' ')}`,
              points: u.plan.steps.map((x, i) => `Step ${i + 1}: ${describeStep(x)}`),
              followUps: [], confidence: 0.3,
              verification: { passed: [], failed: u.check.block.map(x => `Plan check: ${x}`), notChecked: [] },
            };
          } else {
            setStage('building');
            const done = await runPlan(u.plan, asked, p => setProgress(p), u.check);
            reply = done.reply; brainMade = done.made;
            if (u.problems.length) reply.caveats = [...(reply.caveats ?? []), ...u.problems.map(x => `Left out: ${x}.`)];
          }
          via = u.source; learnedId = u.entry?.id;
        }
      } catch (e) { console.error('Ask brain:', e); }
      setStage(null); setProgress(null);
    }
    const tidied = readQuestion(asked, s.model);
    // "make a filled map of profit by country", "build page 1 ...": Ask makes it in the report right away
    let made: string | undefined = brainMade;
    if (via) { /* the plan was carried out and checked above */ } else if (reply?.build && (reply.build.visuals.length || reply.build.pages?.length) && MAKE.test(asked)) {
      try {
        const res = applyBuild(reply.build, { pageName: reply.build.page, newPage: reply.build.visuals.length > 2 || !!reply.build.page });
        made = buildSummary(res);
      } catch (e) { made = `Could not build it: ${(e as Error).message}`; }
    } else if (reply?.visual && !reply.build && MAKE.test(asked)) {
      // "make a decomposition tree for location and category": the chart goes on the report too, not only in the answer
      try {
        const st = useStore.getState();
        if (!st.wb.reports.length) st.addReport(); else if (!st.activeReportId) st.setActiveReport(st.wb.reports[0].id);
        const v = useStore.getState().addVisual({ ...reply.visual, title: reply.visual.title || asked.replace(/\?$/, '') });
        if (v) made = 'Made the visual in the report.';
      } catch (e) { made = `Could not build it: ${(e as Error).message}`; }
    }
    // "rename the table to SaaS": done now, then the model is read again to check the new name took
    if (!via && reply?.rename) {
      try { const it = applyRename(reply.rename); made = `${it.status === 'verified' ? 'Done' : it.status === 'updated' ? 'Done, with a change' : 'Not done'}: ${it.detail}.`; } catch (e) { made = `Could not rename: ${(e as Error).message}`; }
    }
    const msg: Msg = { id: seq++, question: asked, reply, readAs: tidied.fixes.length ? tidied.text : undefined, made, ...(via ? { via, learnedId } : {}) };
    const cur = useChat.getState();
    useChat.setState({ wbId: s.wb.id, msgs: [...(cur.wbId === s.wb.id ? cur.msgs : []), msg].slice(-40) });
    setBusy(false);
    requestAnimationFrame(() => input.current?.focus());
  };

  const insertTable = (name: string) => {
    setPicking(false);
    setQ(v => `${v}${v && !/\s$/.test(v) ? ' ' : ''}${name} `);
    requestAnimationFrame(() => input.current?.focus());
  };
  const lastFollow = [...msgs].reverse().find(m => m.reply)?.reply?.followUps ?? [];
  return (
    <Modal title={<span className="flex items-center gap-2"><Sparkles className="h-4 w-4 text-blue-600" />Ask about your data</span>} onClose={onClose} width={900}>
      <div className="mb-3 flex gap-2"><Btn variant={taskMode ? 'ghost' : 'primary'} onClick={() => setTaskMode(false)}>Built-in understanding</Btn><Btn variant={taskMode ? 'primary' : 'ghost'} onClick={() => setTaskMode(true)}>Local task planner</Btn></div>
      {taskMode ? <LocalTaskPanel key={wbId} initial={initial} /> : !tables.length ? (
        <div>
          <p className="mb-3 text-sm text-slate-600">Pick the data to ask about. Cells on a sheet become a table Ask can read, so questions like "sales by region" or "why did profit fall last year?" work.</p>
          <AskTablePicker onPick={() => undefined} onClose={() => useUi.getState().close()} />
          <div className="flex flex-wrap gap-2"><Btn onClick={() => useUi.getState().open('excelTools', { tool: 'image' })}><ScanText className="h-4 w-4" />Read a table from a picture</Btn><Btn onClick={() => useUi.getState().open('pasteData')}>Paste data</Btn></div>
        </div>
      ) : (
        <div className="flex h-[min(72vh,760px)] flex-col">
          <OfflineSetupLine />
          {page && <div className="mb-2 flex items-center gap-1.5 text-xs text-slate-500"><LayoutDashboard className="h-3.5 w-3.5" />Looking at the page "{page.name}" too, so you can ask about its charts.</div>}
          <div className="min-h-0 flex-1 space-y-4 overflow-auto pr-1" aria-live="polite"
            // selected answer text can be copied but not dragged away: a text drag that another button interrupts never ends in some browsers
            onDragStart={e => e.preventDefault()}>
            {!msgs.length && !busy && (
              <div className="rounded-xl border border-slate-200 bg-slate-50 p-4 text-sm text-slate-700">
                <p className="font-medium text-slate-900">Ask anything about this data, the way you would ask a colleague.</p>
                <p className="mt-1 text-slate-600">Totals and averages for any period, rankings, shares, trends, comparisons, why something rose or fell, what a chart shows. Follow up with "what about 2023?" or "why?" and I carry on from my last answer.</p>
                <div className="mt-3 flex flex-wrap gap-1.5">{firstQs.map(sg => <Chip key={sg} onClick={() => run(sg)}>{sg}</Chip>)}</div>
              </div>
            )}
            {msgs.map(m => <Exchange key={m.id} m={m} onClose={onClose} onAsk={run} />)}
            {busy && stage && !progress && <BrainStageNote stage={stage} />}
            {busy && progress && <BriefProgressBar p={progress} />}
            {busy && !progress && !stage && <div className="flex items-center gap-2 text-sm text-slate-500"><span className="flex gap-1">{[0, 1, 2].map(i => <span key={i} className="h-1.5 w-1.5 animate-bounce rounded-full bg-blue-500" style={{ animationDelay: `${i * 120}ms` }} />)}</span>Working it out from your data…</div>}
            <div ref={end} />
          </div>
          {lastFollow.length > 0 && !busy && <div className="mt-2 flex flex-wrap gap-1.5">{lastFollow.slice(0, 4).map(sg => <Chip key={sg} onClick={() => run(sg)}>{sg}</Chip>)}</div>}
          {picking && <div className="mt-3"><AskTablePicker onPick={insertTable} onClose={() => setPicking(false)} /></div>}
          <form className="mt-3 flex items-end gap-2" onSubmit={e => { e.preventDefault(); void run(); }}>
            <textarea ref={input} autoFocus rows={1} value={q} onChange={e => setQ(e.target.value)}
              onPaste={e => { const f = Array.from(e.clipboardData.items).find(i => i.type.startsWith('image/'))?.getAsFile(); if (f) { e.preventDefault(); setPendingImage(f); useUi.getState().open('excelTools', { tool: 'image' }); } }}
              onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); void run(); } }}
              placeholder={msgs.length ? 'Ask a follow-up, e.g. "what about 2024?" or "why?"' : 'e.g. "which month had the highest sales?" or "why is Turkey losing money?"'}
              className="max-h-32 min-h-[40px] min-w-0 flex-1 resize-none rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-blue-500 focus:outline-none focus:ring-2 focus:ring-blue-500/20" aria-label="Your question" />
            <Btn type="button" title="Insert a table: pick one, a sheet, the selected cells or a range" aria-label="Insert a table" onClick={() => setPicking(p => !p)}><Table2 className="h-4 w-4" /><span className="hidden sm:inline">Table</span></Btn>
            {msgs.length > 0 && <Btn type="button" title="Start a new conversation" onClick={() => useChat.setState({ msgs: [] })}><RotateCcw className="h-4 w-4" /></Btn>}
            <Btn variant="primary" type="submit" aria-label="Ask" disabled={!q.trim() || busy}><Send className="h-4 w-4" /><span className="hidden sm:inline">Ask</span></Btn>
          </form>
        </div>
      )}
    </Modal>
  );
}

/** Desktop only: how far the offline Q&A setup has got, while it runs. */
function OfflineSetupLine() {
  const st = useOfflineAi(x => x.status);
  if (!st || (st.state !== 'downloading' && st.state !== 'verifying')) return null;
  return (
    <div className="mb-2 flex items-center gap-2 text-xs text-slate-500" role="status">
      <span className="h-1.5 w-24 overflow-hidden rounded-full bg-slate-200"><span className="block h-full bg-blue-500" style={{ width: `${percent(st)}%` }} /></span>
      Offline Q&A is being set up ({percent(st)}%). Ask works meanwhile.
    </div>
  );
}

const STAGE_TEXT: Record<BrainStage, string> = {
  memory: 'Checking what MeeBI has learned before…',
  local: 'Understanding your request on this computer…',
  gemini: 'Understanding your request (only the column names are read, never your data)…',
  verifying: 'MeeBI is checking the plan matches what you asked…',
  retry: 'The first plan missed part of your request. Reading it again…',
  building: 'Building it…',
  checking: 'Checking the results against your data…',
};

function BrainStageNote({ stage }: { stage: BrainStage }) {
  const steps: BrainStage[] = ['memory', 'gemini', 'verifying', 'building'];
  const at = steps.indexOf(stage === 'local' || stage === 'retry' ? 'gemini' : stage === 'checking' ? 'building' : stage);
  return (
    <div className="rounded-xl border border-blue-100 bg-blue-50/60 px-3 py-2 text-sm text-slate-700" role="status">
      <div className="flex items-center gap-2"><span className="h-3.5 w-3.5 animate-spin rounded-full border-2 border-blue-500 border-t-transparent" />{STAGE_TEXT[stage]}</div>
      <div className="mt-2 flex gap-1">{steps.map((x, i) => <span key={x} className={cx('h-1 flex-1 rounded-full', i < at ? 'bg-blue-500' : i === at ? 'animate-pulse bg-blue-400' : 'bg-slate-200')} />)}</div>
    </div>
  );
}

function Chip({ children, onClick }: { children: string; onClick: () => void }) {
  return <button type="button" onClick={onClick} className="rounded-full bg-slate-100 px-3 py-1 text-xs text-slate-700 hover:bg-blue-50 hover:text-blue-700">{children}</button>;
}

/** Which of the answer's figures passed a check, which failed and which were not checked. */
function VerificationBox({ v }: { v: Verification }) {
  const total = v.passed.length + v.failed.length + v.notChecked.length;
  if (!total) return null;
  const bad = v.failed.length > 0, partial = !bad && v.notChecked.length > 0;
  const group = (label: string, xs: string[], tone: string) => xs.length > 0 && (
    <div className="mt-1.5">
      <p className={cx('text-[11px] font-semibold uppercase tracking-wide', tone)}>{label} ({xs.length})</p>
      <ul className="mt-0.5 space-y-0.5 text-[12px] text-slate-700">{xs.map((x, i) => <li key={i}>{x}</li>)}</ul>
    </div>
  );
  return (
    <details className={cx('mt-2 rounded-lg border px-3 py-2', bad ? 'border-red-200 bg-red-50/60' : partial ? 'border-amber-200 bg-amber-50/50' : 'border-emerald-200 bg-emerald-50/50')} open={bad}>
      <summary className="cursor-pointer text-xs font-semibold uppercase tracking-wide text-slate-700">Checks: {verificationSummary(v)}</summary>
      {group('Failed', v.failed, 'text-red-700')}
      {group('Passed', v.passed, 'text-emerald-700')}
      {group('Not checked', v.notChecked, 'text-slate-500')}
    </details>
  );
}

/** Add the link the answer offered (one Undo away), so the question can be asked again across both tables. */
function linkTables(l: { fromTable: string; fromColumn: string; toTable: string; toColumn: string; label: string }): void {
  const s = useStore.getState();
  if (s.wb.relationships.some(r => r.fromTable === l.fromTable && r.fromColumn === l.fromColumn && r.toTable === l.toTable && r.toColumn === l.toColumn && r.active)) return;
  s.commit('Link tables', w => ({ ...w, relationships: [...w.relationships, { id: newId('rel'), fromTable: l.fromTable, fromColumn: l.fromColumn, toTable: l.toTable, toColumn: l.toColumn, active: true }] }));
  s.toast(`Linked ${l.label}. Undo removes it; see Data > Relationships.`, 'info');
}

function Exchange({ m, onClose, onAsk }: { m: Msg; onClose: () => void; onAsk: (q: string) => void }) {
  const r = m.reply;
  const [chart, setChart] = useState(() => !!r?.visual && r.visual.type !== 'card' && r.visual.type !== 'multiCard');
  const [more, setMore] = useState(false);
  const [showSql, setShowSql] = useState(false);
  const copyAnswer = async () => {
    if (!r) return;
    const lines = [`Question: ${m.question}`, `Answer: ${r.text}`, ...r.points.map(p => `• ${p}`)];
    if (r.actions?.length) lines.push('', 'Next steps:', ...r.actions.map((action, i) => `${i + 1}. ${action}`));
    if (r.caveats?.length) lines.push('', 'Caveats:', ...r.caveats.map(caveat => `• ${caveat}`));
    if (r.evidence?.length) lines.push('', 'How this was worked out:', ...r.evidence.map(e => `• ${e}`));
    if (r.verification) {
      const v = r.verification;
      lines.push('', `Checks: ${verificationSummary(v)}`, ...v.failed.map(x => `• Failed: ${x}`), ...v.passed.map(x => `• Passed: ${x}`), ...v.notChecked.map(x => `• Not checked: ${x}`));
    }
    try {
      await navigator.clipboard.writeText(lines.join('\n'));
      useStore.getState().toast('Answer copied to clipboard.', 'success');
    } catch {
      useStore.getState().toast('Could not copy the answer. Check clipboard access for this app.', 'error');
    }
  };
  const preview: Visual | null = r?.visual ? { ...r.visual, id: `ask-${m.id}`, title: r.visual.title || m.question.replace(/\?$/, ''), layout: { x: 0, y: 0, w: 6, h: 6 } } : null;
  const add = () => {
    if (!preview) return;
    const s = useStore.getState();
    if (!s.wb.reports.length) s.addReport(); else if (!s.activeReportId) s.setActiveReport(s.wb.reports[0].id);
    s.setView('report');
    const { id: _id, layout: _l, ...rest } = preview; void _id; void _l;
    // "top 10" or "bottom 10" becomes a Top N filter on the visual, as in Power BI's Filters pane
    const { topN, ...plain } = rest;
    const asFilter = topN && plain.category[0] && plain.values[0] && !plain.filters.some(f => f.topN)
      ? { ...plain, filters: [...plain.filters, { field: plain.category[0], topN: { n: Math.abs(topN), by: plain.values[0], ...(topN < 0 ? { bottom: true } : {}) } }] }
      : rest;
    s.addVisual(asFilter);
    s.toast('Added to the report. Change it anytime in the pane on the right.', 'success');
    onClose();
  };
  // the same fields as a pivot table: rows from the chart's axis, columns from its legend
  const pivotable = !!preview && preview.values.length > 0 && preview.category.length > 0 && preview.category.every(f => f.table && f.column && f.table === preview.category[0].table) && preview.type !== 'card';
  const toPivot = () => {
    if (!preview || !pivotable) return;
    const s = useStore.getState();
    s.addPivot(preview.category[0].table!);
    const id = useStore.getState().activePivotId;
    if (!id) return;
    const series = preview.series?.table && preview.series.column ? [preview.series] : [];
    s.updatePivot(id, { name: cap((preview.title || m.question).replace(/\?$/, '').replace(/^\s*(?:(?:make|show|draw|build|create)\s+)?(?:an?\s+|the\s+)?(?:chart|graph|plot|visual|pivot(?:\s+table)?)\s+(?:of|for|showing)\s+/i, '')), rows: preview.category, cols: series, values: preview.values, filters: preview.filters });
    s.toast('Made a pivot table from this answer. Drag fields to change it.', 'success');
    onClose();
  };
  const cap = (x: string) => x.charAt(0).toUpperCase() + x.slice(1);
  const openApp = (command: string) => { onClose(); void import('../shell/CommandPalette').then(mod => { if (!mod.runAppCommand(command)) useStore.getState().toast('That part of MeeBI could not be opened here.', 'error'); }); };
  const analyses = r?.analyst?.analyses ?? [];
  const build = r?.build;
  const leadTable = !preview && build ? analyses.flatMap(a => a.tables).find(t => t.rows.length > 1 && t.chart) ?? analyses.flatMap(a => a.tables).find(t => t.rows.length) : undefined;
  const [built, setBuilt] = useState<string | undefined>(m.made);
  // with no chart of its own, the answer shows the analyst's first chart (margin by discount band, …)
  const deepChart = !preview && !build ? analyses.flatMap(a => a.tables).find(t => t.chart && t.rows.length > 1) : undefined;
  const make = (only?: number) => {
    if (!build) return;
    const res = applyBuild(build, only === undefined ? { pageName: build.page, newPage: build.visuals.length > 1 } : { only });
    setBuilt(buildSummary(res));
    if (res.problems.length) useStore.getState().toast(`Added what could be checked; ${res.problems.length} item${res.problems.length === 1 ? '' : 's'} could not be made. See the answer for why.`, 'info');
    else useStore.getState().toast('Added to the report with live measures: slicers and filters work on it.', 'success');
  };
  return (
    <div className="space-y-2">
      <div className="flex justify-end"><div className="max-w-[80%] rounded-2xl rounded-br-md bg-blue-600 px-3.5 py-2 text-sm text-white">{m.question}</div></div>
      {m.readAs && <p className="text-right text-[11px] text-slate-400">Read as: "{m.readAs}"</p>}
      {m.via && <p className="text-right text-[11px] text-slate-400">{m.via === 'learned' ? 'Understood from what MeeBI learned before' : m.via === 'offline' ? 'Understood on this computer (offline Q&A)' : 'Understood by MeeBI\'s planner (only column names were read)'}{m.learnedId && <button type="button" className="ml-2 underline hover:text-slate-600" title="This was the wrong reading: don't reuse it" onClick={() => { forget(m.learnedId!); useStore.getState().toast('Forgotten. Ask it again and it will be worked out fresh.', 'info'); }}>wrong? forget it</button>}</p>}
      <div className="flex gap-2">
        <span className="mt-0.5 flex h-7 w-7 shrink-0 items-center justify-center rounded-full bg-gradient-to-br from-blue-600 to-violet-600 text-white"><Sparkles className="h-3.5 w-3.5" /></span>
        <div className="min-w-0 flex-1 rounded-2xl rounded-tl-md border border-slate-200 bg-white px-4 py-3 text-sm leading-6 text-slate-800">
          {r && <div className="mb-2 flex justify-end"><button type="button" onClick={() => { void copyAnswer(); }}
            className="inline-flex items-center gap-1 rounded-md px-2 py-1 text-xs text-slate-500 hover:bg-slate-100 hover:text-slate-800"
            title="Copy the question, answer, notes, next steps and caveats">
            <Copy className="h-3.5 w-3.5" />Copy answer
          </button></div>}
          {m.brief ? <BriefReportView report={m.brief} /> : !r ? <NotUnderstood onAsk={onAsk} /> : isPrepOutput([r.text, ...r.points]) ? <PrepReportView lines={[r.text, ...r.points]} /> : (
            <>
              <p className="font-medium text-slate-900">{r.text}</p>
              {r.points.length > 0 && <ul className="mt-2 space-y-1.5">{r.points.map((p, i) => <li key={i} className="flex gap-2"><span className="mt-2.5 h-1.5 w-1.5 shrink-0 rounded-full bg-blue-500" /><span>{p}</span></li>)}</ul>}
              {deepChart && <div className="mt-3 rounded-lg border border-slate-200"><p className="border-b border-slate-100 px-3 py-1.5 text-xs font-medium text-slate-600">{deepChart.title}</p><AnswerChart t={deepChart} /></div>}
              {!preview && analyses[0]?.proof && <ProofBox proof={analyses[0].proof} compact />}
              {r.choices && r.choices.length > 0 && (
                <div className="mt-3 flex flex-wrap gap-2" role="group" aria-label="Pick one">
                  {r.choices.map(c => <span key={c.label} className="inline-flex gap-1">
                    <button type="button" onClick={() => onAsk(c.ask)} title={c.ask}
                      className="rounded-lg border border-blue-200 bg-blue-50 px-3 py-1.5 text-sm font-medium text-blue-700 hover:border-blue-400 hover:bg-blue-100">{c.label}</button>
                    {c.learn && <button type="button" title={`Remember: ${c.learn.note} You can change it under Definitions.`}
                      onClick={() => { useStore.getState().commit('Remember definition', wb => applyLearning(wb, c.learn!)); onAsk(c.ask); }}
                      className="rounded-lg border border-slate-200 px-2 py-1.5 text-xs text-slate-600 hover:border-slate-400">and remember</button>}
                  </span>)}
                </div>
              )}
              {r.link && r.link.length > 0 && (
                <div className="mt-3 flex flex-wrap gap-2" role="group" aria-label="Link the tables">
                  {r.link.map((l, i) => <Btn key={l.label} size="sm" variant={i === 0 ? 'primary' : 'ghost'} title={`Link ${l.label}. Undo removes it.`}
                    onClick={() => { linkTables(l); onAsk(m.question); }}>{i === 0 ? 'Link them and answer' : `Link on ${l.label} instead`}<ArrowRight className="h-3.5 w-3.5" /></Btn>)}
                </div>
              )}
              {r.open && r.open.length > 0 && (
                <div className="mt-3 flex flex-wrap gap-2">
                  {r.open.map((o, i) => <Btn key={o.command} size="sm" variant={i === 0 ? 'primary' : 'ghost'} onClick={() => openApp(o.command)}>{o.label}<ArrowRight className="h-3.5 w-3.5" /></Btn>)}
                </div>
              )}
              {r.macro && (
                <div className="mt-3">
                  <Btn size="sm" variant="primary" onClick={() => { onClose(); useUi.getState().open('macros', { english: r.macro }); }}><Play className="h-3.5 w-3.5" />Run in Macros</Btn>
                </div>
              )}
              {r.sql && (
                <div className="mt-2">
                  <button
                    type="button"
                    onClick={() => setShowSql(x => !x)}
                    className="flex items-center gap-1.5 text-[11px] text-slate-400 hover:text-slate-600 transition-colors"
                  >
                    <Database className="h-3 w-3" />
                    {showSql ? 'Hide SQL' : 'View generated SQL'}
                    {showSql ? <ChevronDown className="h-3 w-3" /> : <ChevronRight className="h-3 w-3" />}
                  </button>
                  {showSql && (
                    <div className="mt-1.5 overflow-hidden rounded-lg border border-slate-700 bg-slate-900 text-slate-100 shadow-sm">
                      <div className="flex items-center justify-between border-b border-slate-800 bg-slate-950 px-3 py-1.5 text-[11px]">
                        <span className="flex items-center gap-1.5 font-medium text-emerald-400">
                          <Database className="h-3.5 w-3.5" /> Generated SQL (DuckDB &amp; SQLite)
                        </span>
                        <span className="flex items-center gap-3">
                        <button
                          type="button"
                          onClick={() => {
                            void navigator.clipboard.writeText(r.sql!);
                            useStore.getState().toast('SQL copied to clipboard', 'success');
                          }}
                          className="flex items-center gap-1 text-slate-400 hover:text-white transition-colors"
                          title="Copy SQL"
                        >
                          <Copy className="h-3 w-3" /> Copy
                        </button>
                        <button type="button" onClick={() => { onClose(); openCodeStudio({ lang: 'sql', code: r.sql!, prompt: m.question }); }}
                          className="flex items-center gap-1 text-slate-400 hover:text-white transition-colors" title="Open this SQL in the Code studio to change it, run it on all rows or save it">
                          <Code2 className="h-3 w-3" /> Open in Code studio
                        </button>
                        </span>
                      </div>
                      <pre className="overflow-x-auto p-3 font-mono text-[11.5px] leading-relaxed text-blue-200">{r.sql}</pre>
                    </div>
                  )}
                </div>
              )}
              {preview && (
                <div className="mt-3">
                  {chart ? (
                    <>
                      <div className="h-64 rounded-lg border border-slate-200 bg-white pt-2"><VisualBody visual={preview} filters={preview.filters} onCross={() => undefined} /></div>
                      <div className="mt-2 flex flex-wrap gap-2"><Btn size="sm" variant="primary" onClick={add}><Plus className="h-3.5 w-3.5" />Add to report</Btn>{pivotable && <Btn size="sm" variant="ghost" onClick={toPivot} title="The same fields as a pivot table, with totals and subtotals"><LayoutGrid className="h-3.5 w-3.5" />Make a pivot table</Btn>}<Btn size="sm" variant="ghost" onClick={() => setChart(false)}>Hide chart</Btn></div>
                    </>
                  ) : <div className="flex flex-wrap gap-2"><Btn size="sm" variant="ghost" onClick={() => setChart(true)}><BarChart3 className="h-3.5 w-3.5" />Show as a chart</Btn>{pivotable && <Btn size="sm" variant="ghost" onClick={toPivot} title="The same fields as a pivot table, with totals and subtotals"><LayoutGrid className="h-3.5 w-3.5" />Make a pivot table</Btn>}</div>}
                  {m.made && !build && <p className="mt-1.5 text-xs text-emerald-700">{m.made}</p>}
                </div>
              )}
              {build && (
                <div className="mt-3 rounded-lg border border-slate-200">
                  {leadTable && (leadTable.chart && leadTable.rows.length > 1 ? <AnswerChart t={leadTable} /> : <ResultGrid t={leadTable} />)}
                  <div className="flex flex-wrap items-center gap-2 border-t border-slate-100 px-3 py-2">
                    {(build.visuals.length > 0 || !!build.pages?.length) && <Btn size="sm" variant="primary" onClick={() => make(build.visuals.length > 1 || build.pages?.length ? undefined : 0)}><Wand2 className="h-3.5 w-3.5" />{build.pages?.length ? `Build ${build.pages.length + (build.visuals.length ? 1 : 0)} pages` : build.visuals.length > 1 ? `Build ${build.visuals.length} visuals on a page` : 'Add to report'}</Btn>}
                    {build.visuals.length > 1 && <Btn size="sm" variant="ghost" onClick={() => make(0)}><Plus className="h-3.5 w-3.5" />First chart only</Btn>}
                    {build.measures.length > 0 && <span className="text-[11px] text-slate-500" title={build.measures.map(x => `${x.name} = ${x.formula}`).join('\n')}>Measures: {build.measures.map(x => x.name).join(', ')}</span>}
                  </div>
                  {built && <p className="border-t border-slate-100 px-3 py-1.5 text-xs text-emerald-700">{built}</p>}
                </div>
              )}
              {r.actions && r.actions.length > 0 && (
                <div className="mt-3 rounded-lg border border-emerald-200 bg-emerald-50/60 px-3 py-2">
                  <p className="flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-emerald-800"><ListChecks className="h-3.5 w-3.5" />What to do</p>
                  <ol className="mt-1 list-decimal space-y-1 pl-5 text-[13px] text-slate-800">{r.actions.map((x, i) => <li key={i}>{x}</li>)}</ol>
                </div>
              )}
              {r.caveats && r.caveats.length > 0 && (
                <div className="mt-2 rounded-lg border border-amber-200 bg-amber-50/60 px-3 py-2">
                  <p className="flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-amber-800"><AlertTriangle className="h-3.5 w-3.5" />Caveats</p>
                  <ul className="mt-1 space-y-1 text-[12.5px] text-slate-700">{r.caveats.map((x, i) => <li key={i}>{x}</li>)}</ul>
                </div>
              )}
              {r.evidence && r.evidence.length > 0 && (
                <details className="mt-2 rounded-lg border border-slate-200 bg-slate-50/70 px-3 py-2">
                  <summary className="cursor-pointer text-xs font-semibold uppercase tracking-wide text-slate-600">How this was worked out</summary>
                  <ul className="mt-1 space-y-1 text-[12.5px] text-slate-700">{r.evidence.map((x, i) => <li key={i} className={x.startsWith('Query: ') ? 'font-mono text-[11.5px] break-words' : undefined}>{x}</li>)}</ul>
                </details>
              )}
              {r.verification && <VerificationBox v={r.verification} />}
              {analyses.length > 0 && (
                <div className="mt-3 border-t border-slate-100 pt-2">
                  <button type="button" onClick={() => setMore(x => !x)} className="flex items-center gap-1 text-xs font-medium text-blue-700 hover:underline">{more ? <ChevronDown className="h-3.5 w-3.5" /> : <ChevronRight className="h-3.5 w-3.5" />}{more ? 'Hide the full analysis' : `Full analysis: ${analyses[0].title}`}</button>
                  {more && <div className="mt-2">{analyses.map((a, i) => <div key={i} className={cx(i > 0 && 'mt-4 border-t border-slate-100 pt-3')}><AnalysisAnswer a={a} onDone={onClose} /></div>)}{r.analyst?.lacking.map((l, i) => <LackingNote key={i} l={l} />)}</div>}
                </div>
              )}
            </>
          )}
        </div>
      </div>
    </div>
  );
}

function NotUnderstood({ onAsk }: { onAsk: (q: string) => void }) {
  const model = useStore(s => s.model);
  const qs = useMemo(() => starters(model), [model]);
  return (
    <div>
      <p>I could not tie that to this data. Try naming a column or a value from the sheet, for example:</p>
      <div className="mt-2 flex flex-wrap gap-1.5">{qs.map(q => <Chip key={q} onClick={() => onAsk(q)}>{q}</Chip>)}</div>
    </div>
  );
}

