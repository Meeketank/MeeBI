import { useMemo, useState } from 'react';
import { AlertTriangle, ArrowRightLeft, BarChart3, Bug, Copy, Download, FileDiff, FileOutput, Paintbrush, Sparkles, Wand2 } from 'lucide-react';
import { Btn, Checkbox, Select, TextArea, TextInput, cx } from '../common';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { fixData, describeFix, DEFAULT_FIX, type FixOptions } from '../../engine/tools/dataFixer';
import { englishToFormula, formulaExamples } from '../../engine/tools/englishFormula';
import { summarize, summaryText } from '../../engine/tools/summary';
import { FORMATS, parseData, sniffFormat, writeData, type DataFormat } from '../../engine/tools/formatTranslate';
import { dataSetFromGrid, letters, type Cell, type DataSet } from '../../engine/tools/tableData';
import { AddSources, MiniTable, resolve, SheetSelect, SourceChips, Stat, ToolHead, useSources, type Chosen } from './shared';
import { download, sendSheets } from './output';
import { pickHeader } from '../../io/tableHeader';
import { fixFormula } from '../../engine/formula/intent';
import { describeFormula, suggestFixes, type FormulaFix } from '../../engine/fixFormula';
import { cellIssue, issueText } from '../../engine/errorCheck';
import { isFormula } from '../../engine/formula/parser';
import { isError } from '../../engine/types';
import { usedExtent } from '../../engine/workbook';
import { autoFormatSheet } from '../../engine/autoformat';
import { compareWorkbooks, type WorkbookDiff } from '../../engine/compare';
import { CalcEngine } from '../../engine/calc';
import { loadWorkbookFile } from '../grid/CompareDialog';
import { colToLetters } from '../../engine/address';
import { formatValue } from '../../engine/format';
import { pickFile } from '../shell/fileActions';
import type { Workbook } from '../../engine/types';

const toast = (m: string, k: 'success' | 'info' | 'error' = 'success') => useStore.getState().toast(m, k);

/** One-source picker used by several tools: files, pasted text and (in the app) this workbook. */
function useOneSource() {
  const s = useSources();
  const [chosen, setChosen] = useState<Chosen>({ source: s.sources[0]?.id ?? '', sheet: 0 });
  const ds = resolve(s.sources, chosen);
  const ui = (
    <div className="space-y-2">
      <AddSources onFiles={async f => { const a = await s.addFiles(f); if (a[0]) setChosen({ source: a[0].id, sheet: 0 }); }} onText={(t, h) => { const x = s.addText(t, h); if (x) setChosen({ source: x.id, sheet: 0 }); }} busy={s.busy} multiple label="Choose files" compact />
      {s.error && <div className="rounded-md bg-red-50 px-3 py-2 text-xs text-red-700">{s.error}</div>}
      {s.sources.length > 0 && <><SourceChips sources={s.sources} onRemove={s.remove} /><SheetSelect sources={s.sources} value={chosen} onChange={setChosen} label="Use" /></>}
    </div>
  );
  return { ...s, chosen, ds, ui };
}

// ---------------------------------------------------------------------------
// AI Excel & Data Fixer
// ---------------------------------------------------------------------------

const FIX_LABELS: [keyof FixOptions, string][] = [
  ['trim', 'Remove stray spaces and hidden characters'], ['blankRows', 'Remove empty rows and columns'], ['placeholders', 'Empty out N/A, null, "-" and #N/A style errors'],
  ['numbers', 'Turn numbers stored as text into numbers'], ['dates', 'Write dates one way (yyyy-mm-dd)'], ['casing', 'Fix capitals in names and labels; lower-case e-mails; tidy phone numbers'],
  ['spelling', 'Match misspelt labels to the common spelling (Mumbay → Mumbai)'], ['duplicates', 'Remove duplicate rows'], ['headers', 'Tidy the headings'],
];

export function FixerTool() {
  const src = useOneSource();
  const [opts, setOpts] = useState<FixOptions>(DEFAULT_FIX);
  const [res, setRes] = useState<ReturnType<typeof fixData> | null>(null);
  const [tab, setTab] = useState<'changes' | 'removed' | 'check'>('changes');
  const run = () => src.ds && setRes(fixData(src.ds, opts));
  return (
    <div>
      <ToolHead title="AI Excel & Data Fixer" text="Cleans a messy table, removes duplicates and corrects errors, and lists every change so you can check it." />
      {src.ui}
      {src.ds && (
        <div className="mt-3 space-y-3">
          <div className="grid gap-x-4 gap-y-1 rounded-lg border border-slate-200 p-3 sm:grid-cols-2">
            {FIX_LABELS.map(([k, l]) => <Checkbox key={k} checked={!!opts[k]} onChange={v => setOpts({ ...opts, [k]: v })} label={<span className="text-xs">{l}</span>} />)}
            <label className="flex items-center gap-2 text-xs">Dates like 03/04/2026 are <Select value={opts.dateOrder} onChange={v => setOpts({ ...opts, dateOrder: v as 'dmy' | 'mdy' })} options={[{ value: 'dmy', label: 'day / month' }, { value: 'mdy', label: 'month / day' }]} aria-label="Date order" /></label>
          </div>
          <div className="flex items-center gap-2"><Btn variant="primary" onClick={run}><Wand2 className="h-4 w-4" />Clean this table</Btn><span className="text-xs text-slate-500">{src.ds.rows.length} rows × {src.ds.headers.length} columns</span></div>
        </div>
      )}
      {res && src.ds && (
        <div className="mt-3 space-y-3">
          {Object.keys(res.counts).length === 0 ? <div className="rounded-md bg-emerald-50 px-3 py-2 text-sm text-emerald-800">Nothing needed fixing. This table already looks clean.</div> : (
            <div className="rounded-lg border border-emerald-200 bg-emerald-50/60 p-3 text-sm text-emerald-900"><div className="mb-1 font-semibold">What was fixed</div><ul className="list-disc pl-5 text-xs leading-5">{describeFix(res).map(l => <li key={l}>{l}</li>)}</ul></div>
          )}
          <div className="grid grid-cols-3 gap-2"><Stat label="Rows before → after" value={`${src.ds.rows.length} → ${res.data.rows.length}`} tone="blue" /><Stat label="Cells changed" value={res.changes.length} tone="green" /><Stat label="Rows removed" value={res.removedRows.length} tone={res.removedRows.length ? 'amber' : 'slate'} /></div>
          <div className="flex gap-1" role="tablist">{(['changes', 'removed', 'check'] as const).map(t => <button key={t} role="tab" aria-selected={tab === t} type="button" onClick={() => setTab(t)} className={cx('rounded-md px-2.5 py-1 text-xs font-medium', tab === t ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-700')}>{t === 'changes' ? `Changes (${res.changes.length}${res.unlisted ? ` + ${res.unlisted} not listed` : ''})` : t === 'removed' ? `Removed rows (${res.removedRows.length})` : `To check (${res.suggestions.length})`}</button>)}</div>
          {tab === 'check' ? <MiniTable headers={['Row', 'Column', 'Value', 'Maybe', 'Why it was left']} rows={res.suggestions.map(c => [c.row, c.column, c.before, c.after, c.why])} max={60} /> : tab === 'changes' ? <MiniTable headers={['Row', 'Column', 'Before', 'After', 'Why']} rows={res.changes.map(c => [c.row, c.column, c.before, c.after, c.why])} max={60} /> : <MiniTable headers={['Row', 'Why', 'Row contents']} rows={res.removedRows.map(r => [r.row, r.why, r.cells.join(' | ')])} max={60} />}
          <div className="text-xs font-semibold text-slate-600">Cleaned table</div>
          <MiniTable headers={res.data.headers} rows={res.data.rows} max={10} />
          <div className="flex flex-wrap gap-2">
            <Btn variant="primary" onClick={() => toast(sendSheets([{ ds: { ...res.data, name: `${src.ds!.name} (clean)` } }], 'Data Fixer'))}><FileOutput className="h-4 w-4" />{useStore.getState().started ? 'Add the clean table as a new sheet' : 'Open the clean table as a workbook'}</Btn>
            <Btn onClick={() => download(`${src.ds!.name}-clean.csv`, writeData(res.data, 'csv'), 'text/csv')}><Download className="h-4 w-4" />Download CSV</Btn>
          </div>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Formula Debugger
// ---------------------------------------------------------------------------

interface Found { r: number; c: number; formula: string; problem: string; fixes: FormulaFix[]; sheetId: string }

export function FormulaDebugTool({ onClose }: { onClose?: () => void }) {
  const started = useStore(s => s.started);
  const [text, setText] = useState('');
  const [found, setFound] = useState<Found[] | null>(null);
  const fixes = useMemo(() => (text.trim() ? fixFormula(text.trim().startsWith('=') ? text.trim() : `=${text.trim()}`) : []), [text]);
  const plain = useMemo(() => { try { return text.trim() ? describeFormula(text.trim().startsWith('=') ? text.trim() : `=${text.trim()}`) : null; } catch { return null; } }, [text]);

  const scan = () => {
    const s = useStore.getState();
    const sheet = s.wb.sheets.find(x => x.id === s.activeSheetId);
    if (!sheet) return;
    const ext = usedExtent(sheet);
    const ctx = { sheets: s.wb.sheets.map(x => x.name), names: (s.wb.names ?? []).map(n => n.name), tables: s.wb.tables.map(t => ({ name: t.name, columns: s.model.dataset(t.id)?.headers ?? [] })) };
    const out: Found[] = [];
    for (let r = 0; r < ext.rows && out.length < 300; r++) for (let c = 0; c < ext.cols; c++) {
      const raw = sheet.rows[r]?.[c];
      const v = s.engine.getValue(sheet.id, r, c);
      const issue = cellIssue(sheet, r, c);
      if (isFormula(raw) && isError(v)) {
        let f: FormulaFix[] = [];
        try { f = suggestFixes(raw as string, s.engine, sheet.id, r, c, ctx); } catch { /* leave empty */ }
        out.push({ r, c, formula: raw as string, problem: `${v.code}: ${errorHelp(v.code)}`, fixes: f, sheetId: sheet.id });
      } else if (issue) out.push({ r, c, formula: String(raw ?? ''), problem: issueText(issue), fixes: issue.kind === 'inconsistent' ? [{ formula: issue.formula, title: 'Use the pattern of the neighbouring cells', why: 'Makes this formula match the ones next to it.', value: '', repair: true }] : issue.kind === 'numberAsText' ? [{ formula: String(issue.value), title: 'Convert to a number', why: 'The cell holds a number typed as text, so formulas skip it.', value: String(issue.value), repair: true }] : [], sheetId: sheet.id });
    }
    setFound(out);
  };
  const apply = (f: Found, fx: FormulaFix) => {
    const err = useStore.getState().setCellInput(f.sheetId, f.r, f.c, fx.formula);
    if (err) toast(err, 'error'); else { toast(`${colToLetters(f.c)}${f.r + 1} fixed. Ctrl+Z puts it back.`); scan(); }
  };
  const goTo = (f: Found) => { const s = useStore.getState(); s.setActiveSheet(f.sheetId); s.select(f.sheetId, { r: f.r, c: f.c }); s.setView('sheet'); onClose?.(); };
  const selected = () => { const s = useStore.getState(); const rg = s.selectedRange(); const raw = s.wb.sheets.find(x => x.id === s.activeSheetId)?.rows[rg.r1]?.[rg.c1]; if (isFormula(raw)) setText(String(raw)); else toast('Select a cell with a formula first.', 'info'); };
  return (
    <div>
      <ToolHead title="Formula Debugger" text="Finds formulas that return errors or look wrong, explains why, and offers corrections you can apply." />
      <div className="space-y-3">
        <div className="rounded-lg border border-slate-200 p-3">
          <div className="mb-1 text-xs font-semibold text-slate-700">Check a formula</div>
          <TextArea rows={2} value={text} onChange={e => setText(e.target.value)} placeholder="=SUM(A1:A10" className="font-mono text-xs" aria-label="Formula to check" />
          {started && <button type="button" className="mt-1 text-xs text-blue-600 hover:underline" onClick={selected}>Use the formula in the selected cell</button>}
          {plain && <p className="mt-2 rounded-md bg-blue-50 p-2 text-xs leading-5 text-blue-950">{plain}</p>}
          {text.trim() && !fixes.length && <p className="mt-2 text-xs text-emerald-700">No problems found in how this formula is written.</p>}
          {fixes.map((f, i) => (
            <div key={i} className="mt-2 rounded-md border border-slate-200 p-2 text-xs"><div className="font-medium text-slate-900">{f.title} <span className={cx('ml-1 rounded px-1.5 py-0.5 text-[10px]', f.kind === 'fix' ? 'bg-red-100 text-red-700' : 'bg-slate-100 text-slate-600')}>{f.kind === 'fix' ? 'fix' : 'tip'}</span></div><div className="text-slate-600">{f.detail}</div>
              {f.formula && <div className="mt-1 flex items-center gap-2"><code className="min-w-0 flex-1 truncate rounded bg-slate-50 px-1.5 py-0.5 font-mono">{f.formula}</code><Btn size="sm" onClick={() => { void navigator.clipboard?.writeText(f.formula!); toast('Copied.'); }}><Copy className="h-3.5 w-3.5" />Copy</Btn><Btn size="sm" onClick={() => setText(f.formula!)}>Use</Btn></div>}</div>
          ))}
        </div>
        {started ? (
          <div className="rounded-lg border border-slate-200 p-3">
            <div className="mb-2 flex items-center justify-between"><div className="text-xs font-semibold text-slate-700">Scan this sheet</div><Btn variant="primary" size="sm" onClick={scan}><Bug className="h-3.5 w-3.5" />Find formula problems</Btn></div>
            {found && !found.length && <div className="rounded-md bg-emerald-50 px-3 py-2 text-xs text-emerald-800">No formula errors or suspicious cells were found on this sheet.</div>}
            {found && found.length > 0 && <div className="mb-2 text-xs text-slate-600">{found.length} cell{found.length > 1 ? 's' : ''} to look at.</div>}
            <ul className="space-y-2">
              {found?.map(f => (
                <li key={`${f.r},${f.c}`} className="rounded-md border border-slate-200 p-2 text-xs">
                  <div className="flex flex-wrap items-center gap-2"><button type="button" className="rounded bg-slate-100 px-1.5 py-0.5 font-mono font-semibold text-blue-700 hover:bg-blue-50" onClick={() => goTo(f)}>{colToLetters(f.c)}{f.r + 1}</button><code className="min-w-0 flex-1 truncate font-mono text-slate-700">{f.formula}</code></div>
                  <div className="mt-1 flex items-start gap-1 text-red-700"><AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0" />{f.problem}</div>
                  {f.fixes.slice(0, 3).map((fx, i) => <div key={i} className="mt-1 flex items-center gap-2"><div className="min-w-0 flex-1"><div className="font-medium text-slate-800">{fx.title}</div><code className="block truncate rounded bg-slate-50 px-1 font-mono text-[11px]">{fx.formula}</code></div><Btn size="sm" onClick={() => apply(f, fx)}>Apply</Btn></div>)}
                </li>
              ))}
            </ul>
          </div>
        ) : <p className="text-xs text-slate-500">Open a workbook to scan all of its formulas for errors.</p>}
      </div>
    </div>
  );
}

const errorHelp = (code: string) => ({ '#DIV/0!': 'something is divided by zero or by an empty cell', '#N/A': 'a lookup did not find its value', '#NAME?': 'a function or name is spelt wrongly or does not exist', '#REF!': 'the formula points to a cell that was deleted', '#VALUE!': 'a cell holds text where a number is needed', '#NUM!': 'a number is too large, too small or not valid here', '#NULL!': 'two ranges do not meet', '#SPILL!': 'the results have no empty room to spread into', '#CALC!': 'the calculation could not be done' } as Record<string, string>)[code] ?? 'the formula could not be calculated';

// ---------------------------------------------------------------------------
// English to Excel formula
// ---------------------------------------------------------------------------

/** The table around the selected cell in the open workbook, with its exact place on the sheet. */
function regionOfSelection(): { ds: DataSet; firstRow: number; firstCol: number } | null {
  const s = useStore.getState();
  if (!s.started) return null;
  const sheet = s.wb.sheets.find(x => x.id === s.activeSheetId);
  if (!sheet) return null;
  const ext = usedExtent(sheet);
  if (!ext.rows) return null;
  const grid: Cell[][] = Array.from({ length: ext.rows }, (_, r) => Array.from({ length: ext.cols }, (_, c) => { const v = s.engine.getValue(sheet.id, r, c); return isError(v) ? v.code : (v as Cell); }));
  const pick = pickHeader(grid);
  const h = Math.max(0, pick.header);
  const body = grid.slice(h);
  const ds = dataSetFromGrid(sheet.name, body);
  return { ds, firstRow: h + 2, firstCol: 0 };
}

export function EnglishFormulaTool() {
  const started = useStore(s => s.started);
  const src = useOneSource();
  const [q, setQ] = useState('');
  const region = useMemo(() => (started && !src.sources.some(x => x.id !== 'this-workbook') ? regionOfSelection() : null), [started, src.sources]);
  const useRegion = !!region && src.chosen.source === (src.sources[0]?.id ?? '') && src.sources[0]?.id === 'this-workbook';
  const data = useRegion ? region!.ds : src.ds;
  const ans = useMemo(() => (data && q.trim() ? englishToFormula(q, { data, firstRow: useRegion ? region!.firstRow : 2, firstCol: useRegion ? region!.firstCol : 0 }) : null), [data, q, useRegion, region]);
  const examples = useMemo(() => (data ? formulaExamples(data) : []), [data]);
  const insert = (formula: string, scope: 'total' | 'row') => {
    const s = useStore.getState();
    const rg = s.selectedRange();
    const err = s.setCellInput(s.activeSheetId, rg.r1, rg.c1, formula);
    if (err) { toast(err, 'error'); return; }
    if (scope === 'row' && data) {
      const n = Math.min(data.rows.length, 5000);
      for (let i = 1; i < n; i++) s.setCellInput(s.activeSheetId, rg.r1 + i, rg.c1, formula.replace(/(?<![$A-Z])([A-Z]{1,2})(\d+)(?![\d(])/g, (_m, col: string, row: string) => `${col}${+row + i}`));
    }
    toast(`Put the formula in ${colToLetters(rg.c1)}${rg.r1 + 1}${scope === 'row' ? ' and filled it down' : ''}. Ctrl+Z undoes it.`);
  };
  return (
    <div>
      <ToolHead title="English to Excel Formula" text="Say what you want in plain words, using your column names, and get the formula." />
      {useRegion ? <div className="mb-2 text-xs text-slate-600">Using the columns of <b>{data?.name}</b>: {data?.headers.join(', ')}</div> : src.ui}
      {data && (
        <div className="mt-2 space-y-3">
          <TextInput value={q} onChange={e => setQ(e.target.value)} placeholder="e.g. total sales where region is North" aria-label="What should the formula do?" autoFocus />
          <div className="flex flex-wrap gap-1.5">{examples.map(e => <button key={e} type="button" onClick={() => setQ(e)} className="rounded-full bg-slate-100 px-2.5 py-1 text-xs text-slate-700 hover:bg-blue-50 hover:text-blue-700">{e}</button>)}</div>
          {q.trim() && !ans && <div className="rounded-md bg-amber-50 px-3 py-2 text-xs text-amber-900">That could not be turned into a formula. Name the column you mean (one of: {data.headers.join(', ')}) and say what to do with it: total, average, count, highest, rank, running total, percentage of total, join, if … then …</div>}
          {ans && (
            <div className="rounded-xl border border-emerald-200 bg-emerald-50/50 p-3">
              <code className="block break-all rounded-md bg-white px-3 py-2 font-mono text-sm text-slate-900">{ans.formula}</code>
              <p className="mt-2 text-xs text-slate-700">{ans.explains}</p>
              <div className="mt-2 flex flex-wrap gap-2"><Btn size="sm" onClick={() => { void navigator.clipboard?.writeText(ans.formula); toast('Copied.'); }}><Copy className="h-3.5 w-3.5" />Copy</Btn>{started && useRegion && <Btn size="sm" variant="primary" onClick={() => insert(ans.formula, ans.scope)}>Put it in the selected cell{ans.scope === 'row' ? ' and fill down' : ''}</Btn>}</div>
              {ans.alternatives.length > 0 && <div className="mt-2 text-xs text-slate-600">Other readings: {ans.alternatives.map(a => <span key={a.formula} className="mr-2"><code className="rounded bg-white px-1 font-mono">{a.formula}</code> {a.explains}</span>)}</div>}
            </div>
          )}
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Data Analyzer
// ---------------------------------------------------------------------------

export function AnalyzeTool() {
  const src = useOneSource();
  const sum = useMemo(() => (src.ds ? summarize(src.ds) : null), [src.ds]);
  return (
    <div>
      <ToolHead title="Excel Data Analyzer" text="Upload a spreadsheet and get a plain-English summary: what is in it, what stands out, and what to check." />
      {src.ui}
      {src.ds && sum && (
        <div className="mt-3 space-y-3">
          <div className="rounded-xl border border-blue-200 bg-blue-50/50 p-3"><div className="flex items-center gap-2 text-sm font-semibold text-blue-900"><Sparkles className="h-4 w-4" />{src.ds.name}</div><p className="mt-1 text-sm text-slate-800">{sum.headline}</p></div>
          {sum.points.length > 0 && <div><div className="mb-1 text-xs font-semibold uppercase tracking-wide text-slate-500">What it says</div><ul className="list-disc space-y-1 pl-5 text-sm leading-6 text-slate-800">{sum.points.map((p, i) => <li key={i}>{p}</li>)}</ul></div>}
          {sum.warnings.length > 0 && <div className="rounded-lg border border-amber-200 bg-amber-50 p-3"><div className="mb-1 flex items-center gap-1 text-xs font-semibold uppercase tracking-wide text-amber-800"><AlertTriangle className="h-3.5 w-3.5" />Check these</div><ul className="list-disc space-y-1 pl-5 text-sm text-amber-950">{sum.warnings.map((p, i) => <li key={i}>{p}</li>)}</ul></div>}
          <div><div className="mb-1 text-xs font-semibold uppercase tracking-wide text-slate-500">Columns</div>
            <MiniTable headers={['Column', 'Type', 'Filled', 'Empty', 'Different values', 'Details']} max={40} rows={sum.profiles.map(p => [p.name, p.kind, p.filled, p.missing, p.distinct, p.kind === 'number' ? `${p.min} to ${p.max}, average ${Math.round(p.mean! * 100) / 100}` : p.kind === 'date' ? `${p.from} to ${p.to}` : p.top?.slice(0, 3).map(t => `${t.value} (${t.count})`).join(', ') ?? ''])} /></div>
          <div className="flex flex-wrap gap-2">
            <Btn onClick={() => { void navigator.clipboard?.writeText(summaryText(sum, src.ds!.name)); toast('Summary copied.'); }}><Copy className="h-4 w-4" />Copy the summary</Btn>
            <Btn onClick={() => toast(sendSheets([{ ds: { name: 'Summary', headers: ['Column', 'Type', 'Filled', 'Empty', 'Different values'], rows: sum.profiles.map(p => [p.name, p.kind, p.filled, p.missing, p.distinct]) } }, { ds: { name: 'Findings', headers: ['Finding'], rows: [[sum.headline], ...sum.points.map(p => [p]), ...sum.warnings.map(w => [`Check: ${w}`])] }, table: false }], 'Data summary'))}><FileOutput className="h-4 w-4" />Put the summary in a sheet</Btn>
            {useStore.getState().started && <Btn onClick={() => { useUi.getState().close(); void import('../insights/Automation').then(m => m.autopilot()); }}><BarChart3 className="h-4 w-4" />Build dashboards (Autopilot)</Btn>}
          </div>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Version comparison
// ---------------------------------------------------------------------------

interface Loaded { name: string; wb: Workbook }

export function VersionCompareTool() {
  const started = useStore(s => s.started);
  const [a, setA] = useState<Loaded | null>(null);
  const [b, setB] = useState<Loaded | null>(null);
  const [diff, setDiff] = useState<WorkbookDiff | null>(null);
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const [open, setOpen] = useState<string | null>(null);
  const load = async (which: 'a' | 'b') => {
    const f = await pickFile('.xlsx,.xlsm,.xls,.ods,.csv,.tsv,.meebi');
    if (!f) return;
    setBusy(true); setError('');
    try { const wb = await loadWorkbookFile(f, 'dmy'); (which === 'a' ? setA : setB)({ name: f.name, wb }); setDiff(null); } catch (e) { setError((e as Error).message); } finally { setBusy(false); }
  };
  const useCurrent = () => { setA({ name: 'This workbook', wb: useStore.getState().wb }); setDiff(null); };
  const run = () => {
    if (!a || !b) return;
    const ea = new CalcEngine(a.wb), eb = new CalcEngine(b.wb);
    setDiff(compareWorkbooks(a.wb, (sh, r, c) => ea.getValue(sh.id, r, c), b.wb, (sh, r, c) => eb.getValue(sh.id, r, c), 2000));
  };
  const show = (side: { raw: unknown; value: unknown; style?: { nf?: string } }) => (side.value === null || side.value === undefined || side.value === '' ? (typeof side.raw === 'string' && side.raw.startsWith('=') ? side.raw : '(empty)') : isError(side.value as never) ? (side.value as { code: string }).code : formatValue(side.value as never, side.style?.nf).text);
  const report = (): DataSet[] => diff ? [{ name: 'Version changes', headers: ['Sheet', 'Cell', 'Kind', 'Version 1', 'Version 2'], rows: diff.sheets.flatMap(s => s.cells.map(c => [s.name, `${colToLetters(c.c)}${c.r + 1}`, c.kinds.join(', '), show(c.before), show(c.after)] as Cell[])) }, { name: 'Sheets', headers: ['Sheet', 'Status', 'Cells that differ'], rows: diff.sheets.map(s => [s.name, s.status === 'added' ? 'only in version 1' : s.status === 'removed' ? 'only in version 2' : s.status, s.differing]) }] : [];
  return (
    <div>
      <ToolHead title="Version Comparison" text="Compare two versions of a workbook: which sheets were added or removed, and which cell values, formulas and formats changed." />
      <div className="grid gap-3 sm:grid-cols-2">
        {([['Version 1 (older / base)', a, 'a'], ['Version 2 (newer)', b, 'b']] as const).map(([label, cur, k]) => (
          <div key={k} className="rounded-xl border border-slate-200 p-3"><div className="text-sm font-semibold text-slate-800">{label}</div><div className="mt-1 min-h-[1.5rem] truncate text-xs text-slate-600">{cur ? cur.name : 'Not chosen'}</div>
            <div className="mt-2 flex gap-2"><Btn size="sm" onClick={() => void load(k)} disabled={busy}>Choose a file</Btn>{started && k === 'a' && <Btn size="sm" onClick={useCurrent}>Use this workbook</Btn>}</div></div>
        ))}
      </div>
      {error && <div className="mt-2 rounded-md bg-red-50 px-3 py-2 text-xs text-red-700">{error}</div>}
      <div className="mt-3"><Btn variant="primary" disabled={!a || !b} onClick={run}><FileDiff className="h-4 w-4" />Find the changes</Btn></div>
      {diff && (
        <div className="mt-3 space-y-2">
          <div className="grid grid-cols-3 gap-2"><Stat label="Cells that differ" value={diff.total} tone={diff.total ? 'amber' : 'green'} /><Stat label="Sheets changed" value={diff.sheets.filter(s => s.status === 'changed').length} /><Stat label="Sheets added / removed" value={diff.sheets.filter(s => s.status === 'added' || s.status === 'removed').length} /></div>
          {diff.total === 0 && !diff.sheets.some(s => s.status !== 'same') && <div className="rounded-md bg-emerald-50 px-3 py-2 text-sm text-emerald-800">The two versions are identical.</div>}
          {diff.sheets.filter(s => s.status !== 'same').map(s => (
            <div key={s.name} className="rounded-lg border border-slate-200">
              <button type="button" onClick={() => setOpen(open === s.name ? null : s.name)} className="flex w-full items-center justify-between px-3 py-2 text-left text-sm"><span className="font-medium text-slate-800">{s.name}</span><span className="text-xs text-slate-500">{s.status === 'added' ? 'only in version 1' : s.status === 'removed' ? 'only in version 2' : `${s.differing} cells differ`}</span></button>
              {open === s.name && s.cells.length > 0 && <div className="border-t border-slate-100 p-2"><MiniTable headers={['Cell', 'Kind', 'Version 1', 'Version 2']} rows={s.cells.map(c => [`${colToLetters(c.c)}${c.r + 1}`, c.kinds.join(', '), show(c.before), show(c.after)])} max={100} />{s.truncated && <div className="mt-1 text-[11px] text-slate-500">More cells differ than are listed.</div>}</div>}
            </div>
          ))}
          <Btn onClick={() => toast(sendSheets(report().map(ds => ({ ds })), 'Version comparison'))}><FileOutput className="h-4 w-4" />Put the changes in a sheet</Btn>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Universal Data Format Translator
// ---------------------------------------------------------------------------

export function TranslateTool() {
  const src = useOneSource();
  const [text, setText] = useState('');
  const [from, setFrom] = useState<DataFormat | 'auto'>('auto');
  const [to, setTo] = useState<DataFormat>('json');
  const [error, setError] = useState('');
  const fromText = useMemo(() => { if (!text.trim()) return null; try { setError(''); return parseData(text, from === 'auto' ? undefined : from); } catch (e) { setError((e as Error).message); return null; } }, [text, from]);
  const ds = fromText ?? src.ds;
  const out = useMemo(() => { if (!ds) return ''; try { return writeData(ds, to); } catch (e) { return `Could not convert: ${(e as Error).message}`; } }, [ds, to]);
  const fmt = FORMATS.find(f => f.id === to)!;
  const detected = text.trim() ? sniffFormat(text) : null;
  return (
    <div>
      <ToolHead title="Universal Data Format Translator" text="Convert tables between CSV, TSV, JSON, JSON Lines, XML, HTML, Markdown, SQL INSERTs, YAML and fixed-width text, so different business systems can read each other's data." />
      <div className="grid gap-3 lg:grid-cols-2">
        <div className="space-y-2">
          <div className="flex flex-wrap items-center gap-2 text-xs"><span className="font-semibold text-slate-700">From</span><Select value={from} onChange={v => setFrom(v as DataFormat | 'auto')} options={[{ value: 'auto', label: `Detect${detected ? ` (${FORMATS.find(f => f.id === detected)?.label})` : ''}` }, ...FORMATS.map(f => ({ value: f.id, label: f.label }))]} aria-label="Input format" /></div>
          <TextArea rows={10} value={text} onChange={e => setText(e.target.value)} placeholder="Paste CSV, JSON, XML, a Markdown or HTML table, SQL INSERTs …" className="font-mono text-xs" aria-label="Input data" />
          <div className="text-xs text-slate-500">or use a file / this workbook:</div>
          {src.ui}
        </div>
        <div className="space-y-2">
          <div className="flex flex-wrap items-center gap-2 text-xs"><span className="font-semibold text-slate-700">To</span><Select value={to} onChange={v => setTo(v as DataFormat)} options={FORMATS.map(f => ({ value: f.id, label: f.label }))} aria-label="Output format" /><ArrowRightLeft className="h-3.5 w-3.5 text-slate-400" /></div>
          {error && <div className="rounded-md bg-red-50 px-3 py-2 text-xs text-red-700">{error}</div>}
          <TextArea rows={10} readOnly value={out} className="font-mono text-xs" aria-label="Converted data" />
          <div className="flex flex-wrap gap-2">
            <Btn size="sm" disabled={!out} onClick={() => { void navigator.clipboard?.writeText(out); toast('Copied.'); }}><Copy className="h-3.5 w-3.5" />Copy</Btn>
            <Btn size="sm" disabled={!out} onClick={() => download(`data.${fmt.ext}`, out, fmt.mime)}><Download className="h-3.5 w-3.5" />Download .{fmt.ext}</Btn>
            <Btn size="sm" disabled={!ds} onClick={() => ds && toast(sendSheets([{ ds }], 'Converted data'))}><FileOutput className="h-3.5 w-3.5" />Open as a sheet</Btn>
          </div>
          {ds && <div className="text-xs text-slate-500">{ds.rows.length} rows × {ds.headers.length} columns read.</div>}
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Automatic formatting
// ---------------------------------------------------------------------------

export function FormatTool({ onClose }: { onClose?: () => void }) {
  const started = useStore(s => s.started);
  const [sheetId, setSheetId] = useState(() => useStore.getState().activeSheetId);
  const [changes, setChanges] = useState<string[] | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const run = (apply: boolean) => {
    const s = useStore.getState();
    const { wb, changes: ch } = autoFormatSheet(s.wb, sheetId, (sid, r, c) => s.engine.getValue(sid, r, c));
    setChanges(ch);
    if (apply) { s.commit('Automatic formatting', () => wb); toast(ch.length ? 'Formatted. Ctrl+Z undoes it.' : 'The sheet already looks organised.'); }
  };
  const openFile = async () => {
    const f = await pickFile('.xlsx,.xlsm,.xls,.ods,.csv,.tsv');
    if (!f) return;
    setBusy(true); setError('');
    try {
      let wb = await loadWorkbookFile(f, 'dmy');
      const eng = new CalcEngine(wb);
      const all: string[] = [];
      for (const sh of wb.sheets) { const r = autoFormatSheet(wb, sh.id, (sid, rr, c) => eng.getValue(sid, rr, c)); wb = r.wb; all.push(...r.changes.map(x => `${sh.name}: ${x}`)); }
      setChanges(all);
      useStore.getState().openWorkbook(wb, `${f.name}: formatted automatically`);
      useStore.getState().setView('sheet');
      onClose?.();
    } catch (e) { setError((e as Error).message); } finally { setBusy(false); }
  };
  return (
    <div>
      <ToolHead title="Automatic Formatting" text="Organises a sheet: removes empty rows and columns above the data, styles headings, sets number, date and currency formats, aligns and fits columns." />
      {started ? (
        <div className="space-y-3">
          <div className="flex flex-wrap items-center gap-2 text-xs"><span className="font-semibold text-slate-700">Sheet</span><Select value={sheetId} onChange={setSheetId} options={useStore.getState().wb.sheets.map(s => ({ value: s.id, label: s.name }))} aria-label="Sheet to format" /></div>
          <div className="flex gap-2"><Btn onClick={() => run(false)}>Preview what will change</Btn><Btn variant="primary" onClick={() => run(true)}><Paintbrush className="h-4 w-4" />Format this sheet</Btn></div>
        </div>
      ) : <Btn variant="primary" onClick={() => void openFile()} disabled={busy}><Paintbrush className="h-4 w-4" />{busy ? 'Working…' : 'Choose a file to format and open'}</Btn>}
      {error && <div className="mt-2 rounded-md bg-red-50 px-3 py-2 text-xs text-red-700">{error}</div>}
      {changes && <div className="mt-3 rounded-lg border border-slate-200 p-3 text-xs">{changes.length ? <><div className="mb-1 font-semibold text-slate-700">Changes</div><ul className="list-disc space-y-0.5 pl-5 text-slate-700">{changes.map((c, i) => <li key={i}>{c}</li>)}</ul></> : <span className="text-emerald-700">Nothing to change: the sheet is already organised.</span>}</div>}
    </div>
  );
}

void letters; void cx;
