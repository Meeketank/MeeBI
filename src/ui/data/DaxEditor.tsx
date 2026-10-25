// A DAX formula editor: syntax colours, rainbow brackets with the pair at the
// cursor marked, line numbers, Tab to indent and a one-click layout.

import { forwardRef, useImperativeHandle, useMemo, useRef, useState } from 'react';
import { daxTokens, formatDax, type DaxToken } from '../../engine/dax';
import { cx } from '../common';
import { daxEnglish } from '../../engine/explainEnglish';
import { useStore } from '../../store/store';

const KIND_CLASS: Record<DaxToken['k'], string> = {
  comment: 'text-emerald-700 italic', string: 'text-rose-700', number: 'text-teal-700', keyword: 'font-semibold text-purple-700',
  function: 'font-semibold text-blue-700', table: 'text-amber-800', column: 'text-amber-700', measure: 'text-indigo-700',
  paren: '', op: 'text-slate-500', ws: '', text: 'text-slate-900',
};
const BRACKET_COLORS = ['text-blue-600', 'text-fuchsia-600', 'text-amber-600', 'text-emerald-600', 'text-sky-600'];

export interface DaxEditorHandle { focus(): void; setCaret(at: number): void }

interface Props {
  value: string;
  onChange: (v: string) => void;
  onCaret?: (at: number) => void;
  rows?: number;
  placeholder?: string;
  label?: string;
  autoFocus?: boolean;
}

export const DaxEditor = forwardRef<DaxEditorHandle, Props>(function DaxEditor({ value, onChange, onCaret, rows = 5, placeholder, label = 'DAX formula', autoFocus }, ref) {
  const area = useRef<HTMLTextAreaElement>(null);
  const back = useRef<HTMLPreElement>(null);
  const gutter = useRef<HTMLDivElement>(null);
  const [caret, setCaretState] = useState(0);
  useImperativeHandle(ref, () => ({
    focus: () => area.current?.focus(),
    setCaret: at => { area.current?.focus(); area.current?.setSelectionRange(at, at); setCaretState(at); },
  }));
  const toks = useMemo(() => daxTokens(value), [value]);
  // the bracket next to the cursor and its partner
  const pair = useMemo(() => {
    const i = toks.findIndex(t => t.k === 'paren' && (t.at === caret || t.at === caret - 1));
    return i < 0 ? null : new Set([i, toks[i].mate ?? -1]);
  }, [toks, caret]);
  const unbalanced = toks.some(t => t.bad);
  const measures = useStore(s => s.wb.measures);
  const measureNames = useMemo(() => new Set(measures.map(m => m.name.toLowerCase())), [measures]);
  // what the formula does, read from its syntax tree
  const meaning = useMemo(() => (value.trim() && !unbalanced ? daxEnglish(value, { isMeasure: n => measureNames.has(n.toLowerCase()) }) : null), [value, unbalanced, measureNames]);
  const lines = Math.max(rows, value.split('\n').length);
  const track = (el: HTMLTextAreaElement) => { setCaretState(el.selectionStart); onCaret?.(el.selectionStart); };
  const sync = () => {
    const a = area.current;
    if (!a) return;
    if (back.current) { back.current.scrollTop = a.scrollTop; back.current.scrollLeft = a.scrollLeft; }
    if (gutter.current) gutter.current.scrollTop = a.scrollTop;
  };
  const layout = () => { const f = formatDax(value); if (f !== value) onChange(f); };
  const shared = 'm-0 whitespace-pre-wrap break-words p-2 font-mono text-[13px] leading-5';
  return (
    <div>
      <div className={cx('relative flex overflow-hidden rounded-md border bg-white focus-within:ring-2', unbalanced ? 'border-amber-400 focus-within:ring-amber-500/20' : 'border-slate-300 focus-within:border-blue-500 focus-within:ring-blue-500/20')}>
        <div ref={gutter} aria-hidden className="w-8 shrink-0 select-none overflow-hidden border-r border-slate-100 bg-slate-50 py-2 pr-1.5 text-right font-mono text-[11px] leading-5 text-slate-400" style={{ height: lines * 20 + 16 }}>
          {Array.from({ length: lines }, (_, i) => <div key={i}>{i + 1}</div>)}
        </div>
        <div className="relative min-w-0 flex-1">
          <pre ref={back} aria-hidden className={cx(shared, 'pointer-events-none absolute inset-0 overflow-hidden')}>
            {toks.map((t, i) => (
              <span key={i} className={cx(t.k === 'paren' ? (t.bad ? 'rounded bg-red-100 text-red-600' : BRACKET_COLORS[(t.depth ?? 0) % BRACKET_COLORS.length]) : KIND_CLASS[t.k], pair?.has(i) && 'rounded bg-blue-100 font-bold')}>{t.s}</span>
            ))}
            {value.endsWith('\n') ? ' ' : ''}
          </pre>
          <textarea ref={area} value={value} aria-label={label} spellCheck={false} autoFocus={autoFocus} placeholder={placeholder}
            onChange={e => { onChange(e.target.value); track(e.target); }}
            onSelect={e => track(e.currentTarget)} onKeyUp={e => track(e.currentTarget)} onClick={e => track(e.currentTarget)} onScroll={sync}
            onKeyDown={e => {
              if (e.key === 'Tab' && !e.shiftKey) {
                e.preventDefault();
                const el = e.currentTarget, a = el.selectionStart, b = el.selectionEnd;
                const next = value.slice(0, a) + '    ' + value.slice(b);
                onChange(next);
                requestAnimationFrame(() => { el.setSelectionRange(a + 4, a + 4); track(el); });
              } else if (e.key === 'Enter') {
                // keep the indent of the current line
                const el = e.currentTarget, a = el.selectionStart;
                const ind = /^[ \t]*/.exec(value.slice(value.lastIndexOf('\n', a - 1) + 1))?.[0] ?? '';
                const extra = /\(\s*$/.test(value.slice(0, a)) ? '    ' : '';
                if (!ind && !extra) return;
                e.preventDefault();
                const next = value.slice(0, a) + '\n' + ind + extra + value.slice(el.selectionEnd);
                onChange(next);
                const at = a + 1 + ind.length + extra.length;
                requestAnimationFrame(() => { el.setSelectionRange(at, at); track(el); });
              }
            }}
            style={{ height: lines * 20 + 16, caretColor: '#0f172a' }}
            className={cx(shared, 'relative block w-full resize-none bg-transparent text-transparent placeholder:text-slate-400 focus:outline-none')} />
        </div>
      </div>
      <div className="mt-1 flex items-center gap-3 text-[11px] text-slate-500">
        <button type="button" onClick={layout} disabled={!value.trim()} className="rounded px-1.5 py-0.5 font-medium text-blue-700 hover:bg-blue-50 disabled:text-slate-300">Format formula</button>
        <span className="flex flex-wrap gap-x-2">
          <span className="text-blue-700">functions</span><span className="text-amber-800">tables</span><span className="text-amber-700">[columns]</span><span className="text-indigo-700">[measures]</span><span className="text-purple-700">keywords</span>
        </span>
        {unbalanced && <span className="ml-auto text-amber-700">A bracket is not closed (shown in red)</span>}
      </div>
      {meaning && <p className="mt-1 rounded bg-slate-50 px-2 py-1 text-[12px] leading-5 text-slate-700" aria-label="Formula in plain English"><span className="font-medium text-slate-500">In plain English: </span>{meaning}</p>}
    </div>
  );
});
