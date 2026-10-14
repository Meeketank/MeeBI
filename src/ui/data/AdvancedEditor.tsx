// The Advanced Editor: the whole query as Power Query M, to read, edit, or
// replace with M pasted from Excel or Power BI. On Done the M is run by
// MeeBI's M interpreter; the steps MeeBI knows become ordinary applied steps.

import { useMemo, useRef, useState } from 'react';
import { AlertTriangle, CheckCircle2, Code2 } from 'lucide-react';
import { Btn } from '../common';
import type { SavedQuery } from '../../engine/queries';
import { queryToM, mName } from '../../engine/powerQueryM';
import { parseM, MSyntaxError } from '../../engine/mLang';
import { mToQuery } from '../../engine/mSteps';
import { unknownFunctions } from '../../engine/mEval';

export function AdvancedEditor({ query, tables, onCancel, onDone }: { query: SavedQuery; tables: string[]; onCancel: () => void; onDone: (q: SavedQuery, note: string) => void }) {
  const initial = useMemo(() => queryToM(query, { tableRef: n => mName(n) }).expression, [query]);
  const [code, setCode] = useState(initial);
  const area = useRef<HTMLTextAreaElement>(null);

  const check = useMemo((): { ok: true } | { ok: false; message: string; pos: number } => {
    try { parseM(code); return { ok: true }; } catch (e) { return { ok: false, message: (e as Error).message, pos: e instanceof MSyntaxError ? e.pos : 0 }; }
  }, [code]);
  const unknown = useMemo(() => (check.ok ? unknownFunctions(code) : []), [code, check.ok]);

  const jump = (pos: number) => { const a = area.current; if (!a) return; a.focus(); a.setSelectionRange(pos, pos); };
  const done = () => {
    const m = mToQuery(code, { tables, current: query.source });
    const note = m.source.kind === 'm'
      ? m.mapped ? `${m.kept} step${m.kept === 1 ? '' : 's'} run as M, ${m.mapped} became editable steps.` : 'The query runs as M.'
      : `All ${m.mapped} step${m.mapped === 1 ? '' : 's'} became editable steps.`;
    onDone({ ...query, source: m.source, steps: m.steps }, note);
  };
  const onKey = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === 'Tab' && !e.shiftKey) {
      e.preventDefault();
      const a = e.currentTarget, s = a.selectionStart, en = a.selectionEnd;
      setCode(c => c.slice(0, s) + '    ' + c.slice(en));
      requestAnimationFrame(() => a.setSelectionRange(s + 4, s + 4));
    }
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && check.ok) { e.preventDefault(); done(); }
    e.stopPropagation();
  };
  const lines = code.split('\n').length;

  return (
    <div className="space-y-2">
      <div className="flex items-center gap-2 text-sm text-slate-600">
        <Code2 className="h-4 w-4 text-blue-600" />
        <span>Type or paste Power Query M (from Excel's or Power BI's Advanced Editor). Tables in this workbook are read with <code className="rounded bg-slate-100 px-1">Excel.CurrentWorkbook()</code> or by name.</span>
      </div>
      <div className="flex max-h-[460px] min-h-[360px] overflow-auto rounded-lg border border-slate-300 bg-white font-mono text-[13px] leading-5 focus-within:border-blue-500">
        <div aria-hidden className="select-none border-r border-slate-200 bg-slate-50 px-2 py-2 text-right text-slate-400">
          {Array.from({ length: lines }, (_, i) => <div key={i}>{i + 1}</div>)}
        </div>
        <textarea ref={area} aria-label="M code" value={code} onChange={e => setCode(e.target.value)} onKeyDown={onKey} spellCheck={false} autoCapitalize="off" autoCorrect="off"
          className="min-h-full flex-1 resize-none whitespace-pre bg-transparent px-3 py-2 outline-none" style={{ height: `${Math.max(lines, 18) * 20 + 16}px` }} wrap="off" />
      </div>
      <div className="flex flex-wrap items-center gap-2 text-sm">
        {check.ok
          ? <span className="flex items-center gap-1.5 text-emerald-700"><CheckCircle2 className="h-4 w-4" />No syntax errors have been detected.</span>
          : <button type="button" onClick={() => jump(check.pos)} className="flex items-center gap-1.5 text-left text-amber-700 hover:underline"><AlertTriangle className="h-4 w-4 shrink-0" />{check.message}</button>}
        {unknown.length > 0 && <span className="flex items-center gap-1.5 text-amber-700"><AlertTriangle className="h-4 w-4 shrink-0" />Not supported in MeeBI yet: {unknown.join(', ')}</span>}
        <span className="flex-1" />
        <Btn onClick={onCancel}>Cancel</Btn>
        <Btn variant="primary" disabled={!check.ok} onClick={done}>Done</Btn>
      </div>
    </div>
  );
}
