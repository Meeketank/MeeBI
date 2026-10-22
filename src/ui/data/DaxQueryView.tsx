// DAX query view, as in Power BI Desktop: write DEFINE / EVALUATE / ORDER BY and see the tables.
// Query measures exist for the query only; "Copy to a new sheet" keeps a result.

import { useEffect, useMemo, useState } from 'react';
import { Play, Copy, TerminalSquare, Code2 } from 'lucide-react';
import { openCodeStudio } from '../code/nav';
import { useStore } from '../../store/store';
import { addSheet } from '../../engine/workbook';
import { runDaxQuery, type DaxQueryResult } from '../../engine/daxQuery';
import { formatValue } from '../../engine/format';
import { isIdName } from '../../engine/understand';
import { Btn } from '../common';
import type { Raw } from '../../engine/types';

/** Rows shown per result; the full result goes to the sheet. */
const SHOWN = 500;

function examples(tableName: string, column: string, numeric?: string): string[] {
  const t = /^[A-Za-z_]\w*$/.test(tableName) ? tableName : `'${tableName}'`;
  return [
    `EVALUATE TOPN(10, ${t})`,
    numeric
      ? `EVALUATE\n  SUMMARIZECOLUMNS(${t}[${column}], "Total", SUM(${t}[${numeric}]))\nORDER BY [Total] DESC`
      : `EVALUATE VALUES(${t}[${column}])`,
    numeric
      ? `DEFINE\n  MEASURE ${t}[Share] = DIVIDE(SUM(${t}[${numeric}]), CALCULATE(SUM(${t}[${numeric}]), ALL(${t})))\nEVALUATE\n  SUMMARIZECOLUMNS(${t}[${column}], "Share", [Share])\nORDER BY [Share] DESC`
      : `EVALUATE ROW("Rows", COUNTROWS(${t}))`,
  ];
}

let pending: string | null = null;
/** Open the DAX query view with this query, and run it. */
export function openDaxQuery(q: string) {
  pending = q;
  window.dispatchEvent(new CustomEvent('meebi:dax-query-here', { detail: q }));
}

export function DaxQueryView() {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const first = wb.tables[0];
  const ds = first ? model.dataset(first.id) : undefined;
  const samples = useMemo(() => {
    if (!first || !ds) return [];
    // a column to group by: text with a handful of values (Product, Region), not an ID
    const few = (i: number) => { const seen = new Set<unknown>(); for (const v of ds.cols[i].slice(0, 5000)) { seen.add(v); if (seen.size > 60) break; } return seen.size; };
    const texts = ds.headers.map((h, i) => ({ h, i })).filter(({ h, i }) => ds.types[i] === 'text' && !isIdName(h));
    const text = texts.map(x => ({ ...x, n: few(x.i) })).filter(x => x.n >= 2 && x.n <= 60).sort((a, b) => a.n - b.n)[0]?.h ?? texts[0]?.h ?? ds.headers[0];
    const nums = ds.headers.filter((h, i) => ds.types[i] === 'number' && !isIdName(h));
    const num = nums.find(h => /revenue|sales|amount|profit|value|price|cost/i.test(h)) ?? nums[0];
    return examples(first.name, text, num);
  }, [first, ds]);
  const [text, setText] = useState(() => pending ?? samples[1] ?? 'EVALUATE ');
  const [results, setResults] = useState<DaxQueryResult[] | null>(() => { if (!pending) return null; const s = useStore.getState(); const r = runDaxQuery(s.wb, s.engine, pending); pending = null; return r; });
  const run = (q = text) => {
    const s = useStore.getState();
    setResults(runDaxQuery(s.wb, s.engine, q));
  };
  // a query written from English arrives here to be run and changed
  useEffect(() => {
    const h = (e: Event) => { const q = (e as CustomEvent<string>).detail; pending = null; setText(q); run(q); };
    window.addEventListener('meebi:dax-query-here', h);
    return () => window.removeEventListener('meebi:dax-query-here', h);
  });
  const toSheet = (r: DaxQueryResult) => {
    const grid: Raw[][] = [r.headers, ...r.rows.map(row => row.map(v => v as Raw))];
    let id = '';
    useStore.getState().commit('DAX query results to a sheet', w => { const made = addSheet(w, 'Query result', grid); id = made.sheet.id; return made.wb; });
    useStore.getState().setActiveSheet(id);
    useStore.getState().setView('sheet');
  };
  return (
    <div className="flex min-h-0 flex-1 flex-col gap-3 overflow-auto p-3 sm:p-4">
      <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500">
        <TerminalSquare className="h-4 w-4 text-blue-600" />
        <span>Write a DAX query and press <b>Run</b> (Ctrl+Enter). Measures after DEFINE are for this query only; the model is not changed.</span>
        <button type="button" onClick={() => openCodeStudio({ lang: 'dax', code: text })} className="ml-auto inline-flex items-center gap-1 rounded-md px-2 py-1 font-medium text-blue-700 hover:bg-blue-50" title="Write, run, save and explain DAX, Power Query, SQL and Python, from English and back">
          <Code2 className="h-3.5 w-3.5" />Open in the Code studio
        </button>
      </div>
      <textarea value={text} onChange={e => setText(e.target.value)} spellCheck={false} aria-label="DAX query"
        onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); run(); } }}
        className="min-h-[140px] w-full resize-y rounded-lg border border-slate-300 bg-slate-50 p-3 font-mono text-sm text-slate-800 focus:border-blue-500 focus:outline-none focus:ring-2 focus:ring-blue-500/20" />
      <div className="flex flex-wrap items-center gap-2">
        <Btn variant="primary" onClick={() => run()}><Play className="h-4 w-4" />Run</Btn>
        <span className="ml-2 text-xs text-slate-500">Examples:</span>
        {samples.map((q, i) => <button key={i} type="button" onClick={() => setText(q)} title={q} className="max-w-[16rem] truncate rounded-full bg-slate-100 px-3 py-1 font-mono text-[11px] text-slate-700 hover:bg-blue-50 hover:text-blue-700">{q.replace(/\s+/g, ' ')}</button>)}
      </div>
      {results?.map((r, k) => (
        <section key={k} className="rounded-lg border border-slate-200 bg-white">
          <header className="flex flex-wrap items-center gap-2 border-b border-slate-100 px-3 py-2 text-xs">
            <span className="min-w-0 flex-1 truncate font-mono text-slate-600" title={r.query}>{r.query ? `EVALUATE ${r.query.replace(/\s+/g, ' ')}` : 'Query'}</span>
            {!r.error && <span className="text-slate-500">{r.rows.length.toLocaleString()} row{r.rows.length === 1 ? '' : 's'} · {Math.max(1, Math.round(r.ms))} ms</span>}
            {!r.error && r.headers.length > 0 && <Btn size="sm" onClick={() => toSheet(r)}><Copy className="h-3.5 w-3.5" />Copy to a new sheet</Btn>}
          </header>
          {r.error ? <p className="px-3 py-2 text-sm text-red-600">{r.error}</p> : (
            <div className="max-h-[50vh] overflow-auto">
              <table className="min-w-full text-sm">
                <thead className="sticky top-0 bg-slate-50"><tr>{r.headers.map((h, j) => <th key={j} className="whitespace-nowrap border-b border-slate-200 px-3 py-1.5 text-left font-medium text-slate-700">{h}</th>)}</tr></thead>
                <tbody>{r.rows.slice(0, SHOWN).map((row, i) => (
                  <tr key={i} className="odd:bg-white even:bg-slate-50/60">{row.map((v, j) => <td key={j} className={`whitespace-nowrap px-3 py-1 ${typeof v === 'number' ? 'text-right tabular-nums' : ''}`}>{typeof v === 'number' ? formatValue(v, Number.isInteger(v) ? '#,##0' : '#,##0.00').text : v === null || v === undefined ? '' : String(v)}</td>)}</tr>
                ))}</tbody>
              </table>
              {r.rows.length > SHOWN && <p className="px-3 py-2 text-xs text-slate-500">Showing the first {SHOWN} rows. Copy to a new sheet to keep them all.</p>}
            </div>
          )}
        </section>
      ))}
    </div>
  );
}
