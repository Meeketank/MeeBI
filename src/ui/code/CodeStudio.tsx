// The Code studio: one place to write, run and save DAX, Power Query M, SQL and
// Python against the open data. Describe what you want in English (one line,
// or a long prompt in bullets and paragraphs) and the code is written in the
// language picked, with a full written answer. Any code can be run, read back
// in English, improved, turned into another language, and saved by name.

import { useEffect, useMemo, useRef, useState } from 'react';
import {
  Play, Save, Sparkles, BookOpenText, Wand2, Copy, Plus, Trash2, FileCode2, Loader2, Table2, Languages, CheckCircle2, AlertTriangle, ChevronDown, PanelLeftClose, PanelLeftOpen, Calculator, Columns, Database, Sheet as SheetIcon, Search, Download,
} from 'lucide-react';
import { useStore } from '../../store/store';
import { Btn, cx, Menu, MenuTrigger } from '../common';
import { LANGS, langLabel, langAskedFor, type CodeLang } from '../../engine/code/common';
import { generateCode, taskMenu } from '../../engine/code/generate';
import { explainCode, askFromCode } from '../../engine/code/explain';
import { improveCode, type Suggestion } from '../../engine/code/improve';
import { readResult } from '../../engine/code/readResult';
import { formatDax } from '../../engine/dax';
import { formatValue } from '../../engine/format';
import { addSheet } from '../../engine/workbook';
import { newId } from '../../engine/address';
import type { CodeScript, Value } from '../../engine/types';
import { runCode, resultGrid, fullResult, type RunTable } from './runCode';
import { useCodeNav, useDraft, type CodePanel } from './nav';
import { downloadBlob } from '../../io/exporter';
import { exportPowerBiFile, exportXlsxFile } from '../shell/fileActions';

type Panel = CodePanel;
const SHOWN = 300;

const PLACEHOLDER: Record<CodeLang, string> = {
  dax: 'Write DAX here: a measure (Total Sales = SUM(Sales[Sales])), or a query starting with EVALUATE.',
  m: 'Write Power Query M here: let … in …. Tables of this workbook are read with Excel.CurrentWorkbook(){[Name = "Sales"]}[Content].',
  sql: 'Write SQL here. Workbook tables are tables by their names: SELECT * FROM "Sales" LIMIT 10;',
  python: 'Write Python here. meebi.table("Sales") gives a pandas DataFrame; the last line is shown below.',
};

const FILE_EXT: Record<CodeLang, string> = { dax: 'dax', m: 'pq', sql: 'sql', python: 'py' };

function examples(): string[] {
  const s = useStore.getState();
  const t = s.wb.tables[0];
  const ds = t ? s.model.dataset(t.id) : null;
  if (!ds) return ['Create a 10% service charge code valid from 1 April 2027, posted to GL 410000'];
  const nums = ds.headers.filter((_, i) => ds.types[i] === 'number');
  const texts = ds.headers.filter((_, i) => ds.types[i] === 'text');
  const dates = ds.headers.filter((_, i) => ds.types[i] === 'date');
  const v = (nums.find(h => /sales|revenue|amount|profit/i.test(h)) ?? nums[0] ?? ds.headers[0]).toLowerCase();
  const g = (texts.find(h => /region|category|segment|product|country|city|department|market/i.test(h)) ?? texts[0] ?? ds.headers[0]).toLowerCase();
  const out = [`total ${v} by ${g}`, `top 5 ${g} by ${v}`];
  if (dates.length) out.push(`running total of ${v} by month`, `${v} growth year over year`);
  if (nums.length > 1) out.push(`${nums[1].toLowerCase()} as a % of ${v} by ${g}`);
  out.push(`rank ${g} by ${v}`, 'remove duplicate rows', 'profile the data: blanks and distinct values per column');
  out.push('Set up a 12% GST code split into CGST/SGST, valid from 1 April 2027, GL account 220010');
  return out;
}

function cell(v: Value, isDate: boolean): string {
  if (v === null || v === undefined || v === '') return '';
  if (typeof v === 'number') return isDate ? formatValue(v, 'yyyy-mm-dd').text : formatValue(v, Number.isInteger(v) ? '#,##0' : Math.abs(v) < 1 ? '0.0####' : '#,##0.00').text;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
}

function ResultTable({ t, onSheet }: { t: RunTable; onSheet: () => void }) {
  const read = useMemo(() => readResult(t.headers, t.rows, { dateCols: t.dateCols }), [t]);
  return (
    <section className="rounded-lg border border-slate-200 bg-white">
      <header className="flex flex-wrap items-center gap-2 border-b border-slate-100 px-3 py-2 text-xs">
        <Table2 className="h-4 w-4 text-blue-600" />
        <span className="min-w-0 flex-1 truncate font-medium text-slate-700">{t.title}</span>
        <span className="text-slate-500">{(t.total ?? t.rows.length).toLocaleString()} row{(t.total ?? t.rows.length) === 1 ? '' : 's'}</span>
        {t.headers.length > 0 && <Btn size="sm" onClick={onSheet}><SheetIcon className="h-3.5 w-3.5" />To a new sheet</Btn>}
      </header>
      {read.length > 0 && <ul className="space-y-0.5 border-b border-slate-100 bg-blue-50/40 px-3 py-2 text-[13px] text-slate-700">{read.map((l, i) => <li key={i} className="flex gap-2"><span className="mt-[7px] h-1.5 w-1.5 shrink-0 rounded-full bg-blue-500" />{l}</li>)}</ul>}
      <div className="max-h-[46vh] overflow-auto">
        <table className="min-w-full text-sm">
          <thead className="sticky top-0 bg-slate-50"><tr>{t.headers.map((h, j) => <th key={j} className="whitespace-nowrap border-b border-slate-200 px-3 py-1.5 text-left font-medium text-slate-700">{h}</th>)}</tr></thead>
          <tbody>{t.rows.slice(0, SHOWN).map((row, i) => (
            <tr key={i} className="odd:bg-white even:bg-slate-50/60">{row.map((v, j) => <td key={j} className={cx('whitespace-nowrap px-3 py-1', typeof v === 'number' && !t.dateCols?.has(j) && 'text-right tabular-nums')}>{cell(v, !!t.dateCols?.has(j))}</td>)}</tr>
          ))}</tbody>
        </table>
        {t.rows.length > SHOWN && <p className="px-3 py-2 text-xs text-slate-500">Showing the first {SHOWN} rows. Send it to a new sheet to keep them all.</p>}
      </div>
    </section>
  );
}

export function CodeStudio() {
  const saved = useStore(s => s.wb.codeScripts);
  const scripts = useMemo(() => saved ?? [], [saved]);
  const tables = useStore(s => s.wb.tables);
  // the work in progress lives outside the page, so it is still here after visiting another page
  const [lang, setLang] = useDraft('lang');
  const [codes, setCodes] = useDraft('codes');
  const [prompt, setPrompt] = useDraft('prompt');
  /** the prompt each language's code was last written from (switching tabs writes it again when the code is new) */
  const [madeFrom, setMadeFrom] = useDraft('madeFrom');
  const [answers, setAnswers] = useDraft('answers');
  const [results, setResults] = useDraft('results');
  const [running, setRunning] = useState(false);
  const [panel, setPanel] = useDraft('panel');
  const [scriptId, setScriptId] = useDraft('scriptId');
  const [name, setName] = useDraft('name');
  const [side, setSide] = useState(() => typeof window === 'undefined' || window.innerWidth >= 1024);
  const [filter, setFilter] = useState('');
  const area = useRef<HTMLTextAreaElement>(null);
  const code = codes[lang];
  const setCode = (c: string, l = lang) => setCodes(x => ({ ...x, [l]: c }));
  /** Typing in the editor: clearing the code also clears its answer and result, so nothing stale is left beside an empty editor. */
  const editCode = (c: string) => {
    setCode(c);
    if (c.trim()) return;
    setAnswers(x => ({ ...x, [lang]: undefined }));
    setResults(x => ({ ...x, [lang]: undefined }));
    setMadeFrom(x => ({ ...x, [lang]: undefined }));
    setPanel('answer');
  };
  const answer = answers[lang];
  const result = results[lang];
  const tableNames = useMemo(() => tables.map(t => t.name), [tables]);

  const columnsOf = (table: string) => {
    const s = useStore.getState();
    const t = s.wb.tables.find(x => x.name.toLowerCase() === table.toLowerCase());
    const ds = t ? s.model.dataset(t.id) : null;
    return ds ? ds.headers.map((h, i) => ({ name: h, type: ds.types[i] })) : null;
  };
  const english = useMemo(() => explainCode(lang, code, tableNames), [lang, code, tableNames]);
  const ideas = useMemo<Suggestion[]>(() => improveCode(lang, code, { columns: columnsOf, tables: tableNames }), [lang, code, tableNames]); // eslint-disable-line react-hooks/exhaustive-deps

  /** Write code for the prompt in a language. */
  const write = (text = prompt, l = lang, show: Panel = 'answer') => {
    const p = text.trim();
    if (!p) return;
    const s = useStore.getState();
    const g = generateCode(s.wb.tables.length ? s.model : null, p, l);
    setCodes(x => ({ ...x, [l]: g.code }));
    setAnswers(x => ({ ...x, [l]: g }));
    setMadeFrom(x => ({ ...x, [l]: p }));
    setResults(x => ({ ...x, [l]: undefined }));
    if (!scriptId && (name === 'New script' || !name.trim())) setName(g.title);
    setPanel(show);
    return g;
  };

  const run = async (l = lang, c = codes[l]) => {
    setRunning(true);
    setPanel('result');
    try {
      const r = await runCode(l, c, name);
      setResults(x => ({ ...x, [l]: r }));
    } finally { setRunning(false); }
  };

  // opened with a prompt or code from elsewhere (the search box, the Data view)
  const pending = useCodeNav(s => s.pending);
  useEffect(() => {
    if (!pending) return;
    useCodeNav.setState({ pending: null });
    if (pending.scriptId) { const sc = useStore.getState().wb.codeScripts?.find(x => x.id === pending.scriptId); if (sc) { openScript(sc); return; } }
    const l = pending.lang ?? (pending.prompt ? langAskedFor(pending.prompt) : null) ?? lang;
    setLang(l);
    if (pending.code !== undefined) { setCode(pending.code, l); setPanel('english'); if (pending.prompt) setPrompt(pending.prompt); return; }
    if (pending.prompt) {
      setPrompt(pending.prompt);
      setScriptId(null); setName('New script');
      const g = write(pending.prompt, l);
      // a question about the data runs straight away, so the answer comes with its numbers
      if (g && g.mode !== 'none' && g.runs !== false) void run(l, g.code);
    }
  }, [pending]); // eslint-disable-line react-hooks/exhaustive-deps

  // switching language: the same request in the new language
  const switchLang = (l: CodeLang) => {
    if (l === lang) return;
    const from = lang;
    setLang(l);
    if (codes[l].trim()) return;
    const p = madeFrom[from] && codes[from] === answers[from]?.code ? madeFrom[from] : askFromCode(from, codes[from]) ?? (prompt.trim() || null);
    if (p) write(p, l);
  };

  const translateTo = (l: CodeLang) => {
    const p = madeFrom[lang] && codes[lang] === answers[lang]?.code ? madeFrom[lang]! : askFromCode(lang, code);
    if (!p) { useStore.getState().toast(`This ${langLabel(lang)} is not a summary MeeBI can read back yet. Describe it in English in the box above and press Write.`, 'info'); return; }
    setLang(l);
    write(p, l);
    useStore.getState().toast(`Written in ${langLabel(l)} from: ${p.length > 80 ? p.slice(0, 80) + '…' : p}`, 'success');
  };

  function openScript(sc: CodeScript) {
    setLang(sc.lang);
    setCode(sc.code, sc.lang);
    setScriptId(sc.id);
    setName(sc.name);
    if (sc.prompt) { setPrompt(sc.prompt); setMadeFrom(x => ({ ...x, [sc.lang]: sc.prompt })); }
    setAnswers(x => ({ ...x, [sc.lang]: undefined }));
    setResults(x => ({ ...x, [sc.lang]: undefined }));
    setPanel('english');
  }

  const save = (asNew = false) => {
    if (!code.trim()) { useStore.getState().toast('There is no code to save yet.', 'info'); return; }
    const id = !asNew && scriptId ? scriptId : newId('code');
    const nm = (name.trim() || 'Script').slice(0, 80);
    const sc: CodeScript = { id, name: nm, lang, code, prompt: madeFrom[lang] ?? (prompt.trim() || undefined), updated: Date.now() };
    useStore.getState().commit(`Save ${langLabel(lang)} script`, w => {
      const list = w.codeScripts ?? [];
      return { ...w, codeScripts: list.some(x => x.id === id) ? list.map(x => (x.id === id ? sc : x)) : [...list, sc] };
    });
    setScriptId(id);
    useStore.getState().toast(`Saved "${nm}". It is kept with the workbook and goes into the .meebi file, Excel exports (a MeeBI Code sheet) and Power BI exports.`, 'success');
  };

  const remove = (sc: CodeScript) => {
    useStore.getState().commit('Delete script', w => ({ ...w, codeScripts: (w.codeScripts ?? []).filter(x => x.id !== sc.id) }));
    if (scriptId === sc.id) { setScriptId(null); setName('New script'); }
  };

  const newScript = () => { setScriptId(null); setName('New script'); setCode(''); setPrompt(''); setAnswers(x => ({ ...x, [lang]: undefined })); setResults(x => ({ ...x, [lang]: undefined })); setMadeFrom(x => ({ ...x, [lang]: undefined })); area.current?.focus(); };

  const toSheet = async (shown: RunTable) => {
    // a SQL result cut to 1,000 rows on screen goes to the sheet in full
    const t = shown.fullSql ? await fullResult(shown).catch(() => shown) : shown;
    if (t.total && t.total > t.rows.length) useStore.getState().toast(`The sheet gets the first ${t.rows.length.toLocaleString()} of ${t.total.toLocaleString()} rows (a sheet holds up to 1,048,575).`, 'info');
    let id = '';
    useStore.getState().commit('Code result to a sheet', w => { const made = addSheet(w, (name || 'Result').slice(0, 28), resultGrid(t)); id = made.sheet.id; return made.wb; });
    const st = useStore.getState().wb.sheets.find(x => x.id === id);
    if (st && t.dateCols?.size) useStore.getState().updateSheet(id, x => ({ ...x, colStyles: { ...x.colStyles, ...Object.fromEntries([...t.dateCols!].map(c => [c, { ...(x.colStyles?.[c] ?? {}), nf: 'dd-mmm-yyyy' }])) } }), 'Date format');
    useStore.getState().setActiveSheet(id);
    useStore.getState().setView('sheet');
  };

  // DAX: keep the measures, or the new column, in the model
  const daxMeasures = useMemo(() => {
    if (lang !== 'dax') return [];
    const out: { table: string; name: string; formula: string }[] = [];
    for (const m of code.matchAll(/MEASURE\s+('[^']+'|[A-Za-z_][\w ]*?)?\s*\[([^\]]+)\]\s*=\s*([\s\S]*?)(?=\n\s*(?:MEASURE|EVALUATE|VAR\s+\w+\s*=\s*DATATABLE|COLUMN|TABLE)\b|$)/gi)) out.push({ table: (m[1] ?? '').replace(/^'|'$/g, '').trim(), name: m[2].trim(), formula: m[3].trim() });
    if (!out.length && !/\bEVALUATE\b/i.test(code)) {
      const m = /^\s*(?:('[^']+'|[A-Za-z_][\w ]*?)?\s*\[([^\]]+)\]|([A-Za-z_][\w %]*?))\s*:?=\s*([\s\S]+)$/.exec(code.replace(/^\s*\/\/.*$/gm, '').trim());
      if (m) out.push({ table: (m[1] ?? '').replace(/^'|'$/g, '').trim(), name: (m[2] ?? m[3]).trim(), formula: m[4].trim() });
    }
    return out;
  }, [lang, code]);
  const daxColumn = useMemo(() => {
    if (lang !== 'dax') return null;
    const m = /ADDCOLUMNS\(\s*(?:CALCULATETABLE\(\s*)?('[^']+'|[A-Za-z_][\w ]*?)\s*[,)][\s\S]*?"([^"]+)"\s*,\s*([^\n]+?)\)\s*\)?\s*$/m.exec(code.replace(/\/\/.*$/gm, ''));
    return m && /\/\/\s*New column/i.test(code) ? { table: m[1].replace(/^'|'$/g, '').trim(), name: m[2], dax: m[3].trim() } : null;
  }, [lang, code]);
  const saveMeasures = () => {
    const s = useStore.getState();
    const own = daxMeasures.filter(m => !/^\d+(\.\d+)?$/.test(m.formula) || daxMeasures.length === 1);
    for (const m of own) {
      const t = s.wb.tables.find(x => x.name.toLowerCase() === m.table.toLowerCase()) ?? s.wb.tables[0];
      const was = useStore.getState().wb.measures.find(x => x.name.toLowerCase() === m.name.toLowerCase());
      if (was) useStore.getState().commit('Update measure', w => ({ ...w, measures: w.measures.map(x => (x.id === was.id ? { ...x, formula: m.formula } : x)) }));
      else useStore.getState().addMeasure({ name: m.name, tableId: t?.id ?? '', formula: m.formula });
    }
    s.toast(`${own.length === 1 ? `Measure "${own[0].name}"` : `${own.length} measures`} saved to the model. Use them in pivots, visuals and the Data view.`, 'success');
  };
  const saveColumn = () => {
    if (!daxColumn) return;
    const s = useStore.getState();
    const t = s.wb.tables.find(x => x.name.toLowerCase() === daxColumn.table.toLowerCase());
    if (!t) { s.toast(`Table ${daxColumn.table} was not found.`, 'error'); return; }
    const formula = daxColumn.dax.replace(/(?:'[^']+'|[A-Za-z_][\w ]*?)?\[([^\]]+)\]/g, '[@$1]').replace(/\bDIVIDE\(([^,]+),\s*([^)]+)\)/g, 'IFERROR($1/$2, "")');
    const err = s.addCalculatedColumn(t.id, daxColumn.name, formula);
    if (err) s.toast(err, 'error'); else s.toast(`Column "${daxColumn.name}" added to every row of ${t.name}.`, 'success');
  };
  const saveQuery = async () => {
    const { newQuery, loadQuery } = await import('../data/queryRuntime');
    const q = newQuery(name || 'M query', { kind: 'm', code });
    try { await loadQuery(q); useStore.getState().toast(`Query "${q.name}" saved and loaded into a table. Refresh it from Data > Queries.`, 'success'); }
    catch (e) { useStore.getState().toast((e as Error).message, 'error'); }
  };
  const pyToSheet = () => {
    const nm = (name || 'Result').replace(/"/g, '').slice(0, 28);
    if (!/^\s*result\s*=/m.test(code)) { useStore.getState().toast('Give the table you want on a sheet the name result (result = …) and run again.', 'info'); return; }
    void run('python', `${code}\nmeebi.set_table("${nm}", result)`);
  };

  const onKey = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    e.stopPropagation();
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); void run(); return; }
    if (e.key === 'Tab' && !e.shiftKey) {
      e.preventDefault();
      const a = e.currentTarget, s0 = a.selectionStart, en = a.selectionEnd;
      setCode(code.slice(0, s0) + '    ' + code.slice(en));
      requestAnimationFrame(() => a.setSelectionRange(s0 + 4, s0 + 4));
    }
  };
  const lines = Math.max(code.split('\n').length, 14);
  const shownScripts = scripts.filter(s => !filter || `${s.name} ${s.prompt ?? ''}`.toLowerCase().includes(filter.toLowerCase())).sort((a, b) => b.updated - a.updated);

  return (
    <div className="flex min-h-0 flex-1">
      {side && (
        <aside className="hidden w-60 shrink-0 flex-col border-r border-slate-200 bg-slate-50 md:flex" aria-label="Saved scripts">
          <div className="flex items-center gap-2 border-b border-slate-200 px-3 py-2">
            <FileCode2 className="h-4 w-4 text-blue-600" /><span className="flex-1 text-sm font-semibold text-slate-800">Saved scripts</span>
            <button type="button" title="New script" onClick={newScript} className="rounded p-1 text-slate-500 hover:bg-slate-200 hover:text-slate-800"><Plus className="h-4 w-4" /></button>
          </div>
          <div className="relative px-2 pt-2"><Search className="absolute left-4 top-[15px] h-3.5 w-3.5 text-slate-400" /><input value={filter} onChange={e => setFilter(e.target.value)} placeholder="Find a script" className="h-7 w-full rounded-md border border-slate-200 bg-white pl-7 pr-2 text-xs focus:border-blue-400 focus:outline-none" /></div>
          <div className="min-h-0 flex-1 overflow-auto p-2">
            {!shownScripts.length && <p className="px-1 py-2 text-xs text-slate-500">{scripts.length ? 'No script matches.' : 'Scripts you save appear here, for every language. They are kept with the workbook.'}</p>}
            {LANGS.map(L => {
              const mine = shownScripts.filter(s => s.lang === L.id);
              if (!mine.length) return null;
              return (
                <div key={L.id} className="mb-2">
                  <div className="px-1 pb-1 text-[11px] font-semibold uppercase tracking-wide text-slate-400">{L.label}</div>
                  {mine.map(s => (
                    <div key={s.id} className={cx('group flex items-center gap-1 rounded-md px-2 py-1.5 text-sm', s.id === scriptId ? 'bg-blue-600 text-white' : 'text-slate-700 hover:bg-slate-200/70')}>
                      <button type="button" onClick={() => openScript(s)} className="min-w-0 flex-1 truncate text-left" title={s.prompt ?? s.name}>{s.name}</button>
                      <button type="button" onClick={() => remove(s)} title="Delete" className={cx('hidden rounded p-0.5 group-hover:block', s.id === scriptId ? 'hover:bg-blue-500' : 'hover:bg-slate-300')}><Trash2 className="h-3.5 w-3.5" /></button>
                    </div>
                  ))}
                </div>
              );
            })}
          </div>
        </aside>
      )}
      <div className="flex min-h-0 min-w-0 flex-1 flex-col overflow-auto">
        {/* language tabs */}
        <div className="no-scrollbar flex shrink-0 items-center gap-1 overflow-x-auto overscroll-x-contain border-b border-slate-200 bg-white px-2 sm:px-3">
          <button type="button" title={side ? 'Hide saved scripts' : 'Show saved scripts'} onClick={() => setSide(v => !v)} className="mr-1 hidden rounded p-1.5 text-slate-500 hover:bg-slate-100 md:block">{side ? <PanelLeftClose className="h-4 w-4" /> : <PanelLeftOpen className="h-4 w-4" />}</button>
          {LANGS.map(L => (
            <button type="button" key={L.id} onClick={() => switchLang(L.id)} className={cx('-mb-px shrink-0 whitespace-nowrap border-b-2 px-3 py-2.5 text-sm', lang === L.id ? 'border-blue-600 font-semibold text-blue-700' : 'border-transparent text-slate-600 hover:text-slate-900')}>
              {L.label}{codes[L.id].trim() && lang !== L.id && <span className="ml-1.5 inline-block h-1.5 w-1.5 rounded-full bg-blue-400 align-middle" title="Has code" />}
            </button>
          ))}
          <span className="flex-1" />
          <input value={name} onChange={e => setName(e.target.value)} aria-label="Script name" className="hidden h-7 w-48 rounded-md border border-transparent bg-transparent px-2 text-sm text-slate-700 hover:border-slate-200 focus:border-blue-400 focus:outline-none sm:block" />
        </div>

        <div className="flex flex-col gap-3 p-3 sm:p-4">
          {/* English in */}
          <section className="rounded-xl border border-violet-200 bg-gradient-to-br from-violet-50/70 to-blue-50/60 p-3">
            <div className="mb-2 flex items-center gap-2 text-sm font-medium text-slate-800"><Sparkles className="h-4 w-4 text-violet-600" />Describe it in English, and get {langLabel(lang)}</div>
            <textarea value={prompt} onChange={e => setPrompt(e.target.value)} rows={Math.min(10, Math.max(2, prompt.split('\n').length + Math.floor(prompt.length / 110)))} aria-label="Describe what you want"
              onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); write(); } }}
              placeholder={'One line ("total sales by region for 2025"), or a full brief in bullets or paragraphs: rates, dates, accounts, rules. Ctrl+Enter writes the code.'}
              className="w-full resize-y rounded-lg border border-slate-300 bg-white p-2.5 text-sm text-slate-800 placeholder:text-slate-400 focus:border-violet-500 focus:outline-none focus:ring-2 focus:ring-violet-500/20" />
            <div className="mt-2 flex flex-wrap items-center gap-2">
              <Btn variant="primary" onClick={() => write()} disabled={!prompt.trim()} className="bg-violet-600 hover:bg-violet-700"><Wand2 className="h-4 w-4" />Write {LANGS.find(x => x.id === lang)!.short}</Btn>
              <Btn onClick={() => { const g = write(); if (g && g.mode !== 'none' && g.runs !== false) void run(lang, g.code); }} disabled={!prompt.trim()}><Play className="h-4 w-4" />Write and run</Btn>
              <span className="text-xs text-slate-500">Try:</span>
              {examples().map((x, i) => <button key={i} type="button" onClick={() => { setPrompt(x); write(x); }} className="max-w-[18rem] truncate rounded-full bg-white/80 px-2.5 py-1 text-[11px] text-slate-700 ring-1 ring-slate-200 hover:bg-violet-50 hover:text-violet-700" title={x}>{x}</button>)}
            </div>
          </section>

          <div className="grid min-h-0 gap-3 xl:grid-cols-2">
            {/* the editor */}
            <section className="flex min-w-0 flex-col rounded-xl border border-slate-200 bg-white">
              <div className="flex flex-wrap items-center gap-1.5 border-b border-slate-100 px-2 py-1.5">
                <Btn variant="primary" size="sm" onClick={() => void run()} disabled={running || !code.trim()} title="Run (Ctrl+Enter)">{running ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Play className="h-3.5 w-3.5" />}Run</Btn>
                <Btn size="sm" onClick={() => setPanel('english')} disabled={!code.trim()}><BookOpenText className="h-3.5 w-3.5" />In English</Btn>
                <Btn size="sm" onClick={() => setPanel('improve')} disabled={!code.trim()}><Sparkles className="h-3.5 w-3.5" />Improve{ideas.length ? ` (${ideas.length})` : ''}</Btn>
                <Menu trigger={o => <MenuTrigger open={o} icon={<Languages className="h-3.5 w-3.5" />} label="Convert to" className="h-7 rounded-md border border-slate-300 px-2 text-xs" />} items={LANGS.filter(L => L.id !== lang).map(L => ({ label: L.label, onClick: () => translateTo(L.id) }))} />
                <Btn size="sm" onClick={() => save()}><Save className="h-3.5 w-3.5" />{scriptId ? 'Save' : 'Save script'}</Btn>
                <Menu trigger={o => <MenuTrigger open={o} icon={<ChevronDown className="h-3.5 w-3.5" />} label="More" className="h-7 rounded-md border border-slate-300 px-2 text-xs" />} items={[
                  { label: 'Save as a new script', icon: <Save className="h-4 w-4" />, onClick: () => save(true) },
                  ...(lang === 'dax' ? [
                    { label: daxMeasures.length > 1 ? `Save ${daxMeasures.length} measures to the model` : 'Save as measure', icon: <Calculator className="h-4 w-4" />, disabled: !daxMeasures.length, onClick: saveMeasures },
                    { label: 'Save as a column of the table', icon: <Columns className="h-4 w-4" />, disabled: !daxColumn, onClick: saveColumn },
                    { label: 'Format the DAX', icon: <Wand2 className="h-4 w-4" />, onClick: () => setCode(/\bEVALUATE\b/i.test(code) ? code : formatDax(code)) },
                  ] : []),
                  ...(lang === 'm' ? [{ label: 'Save as a query and load it to a table', icon: <Database className="h-4 w-4" />, onClick: () => void saveQuery() }] : []),
                  ...(lang === 'python' ? [{ label: 'Run and put result on a sheet', icon: <SheetIcon className="h-4 w-4" />, onClick: pyToSheet }] : []),
                  { label: 'Copy code', icon: <Copy className="h-4 w-4" />, onClick: () => { void navigator.clipboard?.writeText(code); useStore.getState().toast('Code copied.', 'success'); } },
                  { label: `Download as a .${FILE_EXT[lang]} file`, icon: <Download className="h-4 w-4" />, disabled: !code.trim(), onClick: () => downloadBlob(new Blob([code], { type: 'text/plain;charset=utf-8' }), `${(name.trim() || 'Script').replace(/[\\/:*?"<>|]+/g, '-')}.${FILE_EXT[lang]}`) },
                  { label: 'Export saved scripts with the Power BI project (.pbip)', icon: <Download className="h-4 w-4" />, onClick: () => { if (code.trim()) save(); exportPowerBiFile(undefined, 'project'); } },
                  { label: 'Export saved scripts with Excel (.xlsx)', icon: <Download className="h-4 w-4" />, onClick: () => { if (code.trim()) save(); void exportXlsxFile(); } },
                  { label: 'New script', icon: <Plus className="h-4 w-4" />, onClick: newScript },
                ]} />
                <span className="ml-auto hidden text-[11px] text-slate-400 sm:inline">Ctrl+Enter runs</span>
              </div>
              <div className="flex min-h-[300px] flex-1 overflow-auto bg-white font-mono text-[13px] leading-5">
                <div aria-hidden className="select-none border-r border-slate-100 bg-slate-50 px-2 py-2 text-right text-slate-400">{Array.from({ length: lines }, (_, i) => <div key={i}>{i + 1}</div>)}</div>
                <textarea ref={area} value={code} onChange={e => editCode(e.target.value)} onKeyDown={onKey} spellCheck={false} autoCapitalize="off" autoCorrect="off" wrap="off" aria-label={`${langLabel(lang)} code`}
                  placeholder={PLACEHOLDER[lang]} className="min-h-full flex-1 resize-none whitespace-pre bg-transparent px-3 py-2 text-slate-800 outline-none placeholder:font-sans placeholder:text-slate-400" style={{ height: `${lines * 20 + 16}px` }} />
              </div>
            </section>

            {/* answer, result, English, ideas */}
            <section className="flex min-w-0 flex-col rounded-xl border border-slate-200 bg-white">
              <div className="no-scrollbar flex shrink-0 items-center gap-1 overflow-x-auto border-b border-slate-100 px-2">
                {([['answer', 'Answer'], ['result', 'Result'], ['english', 'In English'], ['improve', `Improve${ideas.length ? ` (${ideas.length})` : ''}`]] as const).map(([id, label]) => (
                  <button type="button" key={id} onClick={() => setPanel(id)} className={cx('-mb-px shrink-0 border-b-2 px-3 py-2 text-sm', panel === id ? 'border-blue-600 font-medium text-blue-700' : 'border-transparent text-slate-600 hover:text-slate-900')}>{label}</button>
                ))}
              </div>
              <div className="min-h-[300px] flex-1 overflow-auto p-3 text-sm text-slate-700">
                {panel === 'answer' && (answer ? (
                  <div className="space-y-3">
                    <p className="text-[15px] font-semibold text-slate-900">{answer.headline}</p>
                    {answer.sections.map((s, i) => (
                      <div key={i}>
                        <h3 className="mb-1 text-xs font-semibold uppercase tracking-wide text-slate-500">{s.heading}</h3>
                        <ul className="space-y-1">{s.lines.map((l, j) => <li key={j} className="flex gap-2"><span className="mt-[7px] h-1.5 w-1.5 shrink-0 rounded-full bg-violet-400" /><span>{l}</span></li>)}</ul>
                      </div>
                    ))}
                  </div>
                ) : (
                  <div className="space-y-3 text-slate-600">
                    <p>Describe what you want in the box above, in any words, and press <b>Write</b>. The answer explains what was understood, how the code works step by step, what to check and what to try next. Code you type yourself is read back under <b>In English</b>.</p>
                    <div>
                      <h3 className="mb-1 text-xs font-semibold uppercase tracking-wide text-slate-500">What it can write, in all four languages</h3>
                      <ul className="grid gap-1 sm:grid-cols-2">
                        {taskMenu(useStore.getState().wb.tables.length ? useStore.getState().model : null).map(t => (
                          <li key={t.name}><button type="button" onClick={() => { setPrompt(t.example); write(t.example); }} className="w-full rounded-md px-2 py-1 text-left hover:bg-violet-50" title={`Try: ${t.example}`}><span className="font-medium text-slate-800">{t.name}</span><span className="block truncate text-xs text-slate-500">“{t.example}”</span></button></li>
                        ))}
                      </ul>
                    </div>
                    <p className="text-xs text-slate-500">Also: any question about the data (“total sales by region where year is 2025”), a list of questions in bullets, or a long set-up prompt (a tax code, a discount, a rule) with its rates, dates and accounts.</p>
                  </div>
                ))}
                {panel === 'result' && (running ? <p className="flex items-center gap-2 text-slate-500"><Loader2 className="h-4 w-4 animate-spin" />Running{lang === 'python' ? ' (the first Python run takes a few seconds to start)' : lang === 'sql' ? ' (the first SQL run loads the engine)' : ''}…</p> : result ? (
                  <div className="space-y-3">
                    {result.error ? <p className="flex items-start gap-2 rounded-md bg-red-50 px-3 py-2 text-red-700"><AlertTriangle className="mt-0.5 h-4 w-4 shrink-0" /><span className="whitespace-pre-wrap">{result.error}</span></p>
                      : <p className="flex items-center gap-2 text-xs text-emerald-700"><CheckCircle2 className="h-4 w-4" />Ran in {Math.max(1, Math.round(result.ms)).toLocaleString()} ms</p>}
                    {result.output.length > 0 && <pre className="max-h-[40vh] overflow-auto rounded-md bg-slate-900 p-3 font-mono text-xs text-slate-100">{result.output.join('\n')}</pre>}
                    {result.tables.map((t, i) => <ResultTable key={i} t={t} onSheet={() => toSheet(t)} />)}
                  </div>
                ) : <p className="text-slate-500">Press <b>Run</b> (Ctrl+Enter) to run the code on your data.</p>)}
                {panel === 'english' && (code.trim() ? (
                  <div className="space-y-2">
                    <p className="font-medium text-slate-900">{english.summary.replace(/^\d+\.\s+/, '')}</p>
                    {english.lines.some(l => /^\d+\.\s/.test(l))
                      // several statements: each numbered statement leads, its details sit under it
                      ? <ul className="space-y-1">{english.lines.map((l, i) => /^\d+\.\s/.test(l)
                        ? <li key={i} className="pt-1 font-medium text-slate-800">{l}</li>
                        : <li key={i} className="flex gap-2 pl-5"><span className="mt-[7px] h-1.5 w-1.5 shrink-0 rounded-full bg-slate-400" />{l}</li>)}</ul>
                      : <ol className="list-decimal space-y-1 pl-5">{english.lines.map((l, i) => <li key={i}>{l}</li>)}</ol>}
                    {(() => { const ask = askFromCode(lang, code); return ask ? <p className="rounded-md bg-slate-50 px-3 py-2 text-xs text-slate-600">In one line: <b>{ask}</b>. Use <b>Convert to</b> to write the same thing in another language.</p> : null; })()}
                  </div>
                ) : <p className="text-slate-500">Type or paste code in the editor and it is read back here in plain English.</p>)}
                {panel === 'improve' && (ideas.length ? (
                  <ul className="space-y-2">{ideas.map(s => (
                    <li key={s.id} className="rounded-lg border border-slate-200 p-2.5">
                      <div className="flex items-start gap-2">
                        <Sparkles className="mt-0.5 h-4 w-4 shrink-0 text-amber-500" />
                        <div className="min-w-0 flex-1"><p className="font-medium text-slate-900">{s.title}</p><p className="text-[13px] text-slate-600">{s.why}</p></div>
                        {s.fix && <Btn size="sm" onClick={() => { const next = s.fix!(code); if (next !== code) { setCode(next); useStore.getState().toast(`Applied: ${s.title}.`, 'success'); } }}>Apply</Btn>}
                      </div>
                    </li>
                  ))}</ul>
                ) : <p className="text-slate-500">{code.trim() ? 'Nothing to improve that MeeBI can spot. Run it and check the result.' : 'Suggestions for the code appear here.'}</p>)}
              </div>
            </section>
          </div>
        </div>
      </div>
    </div>
  );
}
