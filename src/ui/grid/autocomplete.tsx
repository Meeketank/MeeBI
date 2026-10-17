import { useMemo } from 'react';
import { allFunctionNames } from '../../engine/formula/functions';
import { FUNCTION_HELP } from '../../engine/formula/help';
import { suggestFunctions } from '../../engine/formula/intent';
import { useStore } from '../../store/store';
import { cx } from '../common';

let NAMES: string[] | null = null;
const names = () => (NAMES ??= allFunctionNames());

export interface Suggestion { text: string; insert: string; kind: 'fn' | 'table' | 'column' | 'idea'; hint?: string; example?: string }

/** Function ideas for plain-English words ("biggest value" → MAX), skipping names already listed. */
function ideasFor(words: string, skip: Set<string>, max = 4): Suggestion[] {
  return suggestFunctions(words, 8).filter(i => i.score >= 66 && !skip.has(i.fn)).slice(0, max)
    .map(i => ({ text: i.fn, insert: i.insert, kind: 'idea' as const, hint: i.why, example: i.example }));
}

/** Token being typed at the caret, and matching suggestions. */
export function useSuggestions(text: string, caret: number): { start: number; items: Suggestion[] } {
  const wb = useStore(s => s.wb);
  const engine = useStore(s => s.engine);
  return useMemo(() => {
    if (!text.startsWith('=')) return { start: caret, items: [] };
    const before = text.slice(0, caret);
    let q = false;
    for (const ch of before) if (ch === '"') q = !q;
    if (q) return { start: caret, items: [] };
    // structured reference column: Table[Col…
    const sm = /([A-Za-z_][A-Za-z0-9_.]*)\[([^\]]*)$/.exec(before);
    if (sm) {
      const t = wb.tables.find(x => x.name.toLowerCase() === sm[1].toLowerCase());
      const info = t ? engine.tableInfo(t) : null;
      if (info) {
        const pref = sm[2].replace(/^@/, '').toLowerCase();
        const items = info.headers.filter(h => h.toLowerCase().startsWith(pref)).slice(0, 12)
          .map(h => ({ text: h, insert: (sm[2].startsWith('@') ? '@' : '') + (/[^A-Za-z0-9_]/.test(h) ? `[${h}]` : h) + ']', kind: 'column' as const }));
        return { start: caret - sm[2].length, items };
      }
    }
    // several plain-English words after "=": =weighted average, =count blank cells
    const phrase = /^=(\s*)([A-Za-z][A-Za-z0-9.']*(?:\s+[A-Za-z0-9.']+)+)\s*$/.exec(before);
    if (phrase && !/[(),:!]/.test(text.slice(caret))) {
      const items = ideasFor(phrase[2], new Set(), 6);
      if (items.length) return { start: 1 + phrase[1].length, items };
    }
    const m = /[A-Za-z_][A-Za-z0-9_.]*$/.exec(before);
    if (!m || m[0].length < 1) return { start: caret, items: [] };
    const prev = before[m.index - 1];
    if (prev && /[A-Za-z0-9_$!\]]/.test(prev)) return { start: caret, items: [] };
    if (/^[A-Za-z]{1,7}\d+$/.test(m[0])) return { start: caret, items: [] }; // looks like a cell ref
    const up = m[0].toUpperCase();
    const fnItems: Suggestion[] = names().filter(n => n.startsWith(up)).sort((a, b) => (FUNCTION_HELP[b] ? 1 : 0) - (FUNCTION_HELP[a] ? 1 : 0) || a.length - b.length || a.localeCompare(b))
      .slice(0, 10).map(n => ({ text: n, insert: n + '(', kind: 'fn', hint: FUNCTION_HELP[n]?.desc }));
    const tItems: Suggestion[] = wb.tables.filter(t => t.name.toUpperCase().startsWith(up)).slice(0, 5).map(t => ({ text: t.name, insert: t.name + '[', kind: 'table', hint: 'Table' }));
    // plain English or a misspelling: =biggestvalue → MAX, =vlokup → VLOOKUP
    const exact = fnItems.some(f => f.text === up);
    const ideas = m[0].length >= 3 && !exact ? ideasFor(m[0], new Set(fnItems.map(f => f.text)), fnItems.length >= 6 ? 2 : 4) : [];
    const items = [...tItems, ...fnItems.slice(0, 10 - ideas.length), ...ideas];
    if (items.length === 1 && items[0].text.toUpperCase() === up && items[0].kind === 'fn' && text[caret] === '(') return { start: caret, items: [] };
    return { start: m.index, items };
  }, [text, caret, wb.tables, engine]);
}

/** Innermost function call around the caret, for the signature tooltip. */
/** Excel's Ctrl+Shift+A: after a function name, the text that fills in its argument names and parentheses. */
export function argNamesAt(text: string, caret: number): string | null {
  const m = /([A-Za-z][A-Za-z0-9._]*)(\(?)$/.exec(text.slice(0, caret));
  const help = m ? FUNCTION_HELP[m[1].toUpperCase()] : undefined;
  const sig = help && /\((.*)\)$/.exec(help.sig);
  if (!m || !sig) return null;
  return (m[2] ? '' : '(') + sig[1].split(/,\s*/).join(',') + ')';
}

export function fnAtCaret(text: string, caret: number): { name: string; argIndex: number } | null {
  if (!text.startsWith('=')) return null;
  const stack: { name: string; args: number }[] = [];
  let q = false;
  for (let i = 1; i < caret; i++) {
    const ch = text[i];
    if (ch === '"') { q = !q; continue; }
    if (q) continue;
    if (ch === '(') {
      const m = /([A-Za-z_][A-Za-z0-9_.]*)$/.exec(text.slice(0, i));
      stack.push({ name: m ? m[1].toUpperCase() : '', args: 0 });
    } else if (ch === ')') stack.pop();
    else if (ch === ',' && stack.length) stack[stack.length - 1].args++;
  }
  const top = stack[stack.length - 1];
  return top && top.name ? { name: top.name, argIndex: top.args } : null;
}

export function SignatureHint({ text, caret }: { text: string; caret: number }) {
  const at = fnAtCaret(text, caret);
  const help = at ? FUNCTION_HELP[at.name] : undefined;
  if (!at || !help) return null;
  const m = /^([^(]+)\((.*)\)$/.exec(help.sig);
  const args = m ? m[2].split(/,\s*/) : [];
  return (
    <div className="max-w-[460px] select-none rounded-md border border-slate-200/90 bg-white/95 px-2.5 py-1.5 text-xs text-slate-600 shadow-lg backdrop-blur-sm transition-transform">
      <span className="font-semibold text-slate-800">{m?.[1] ?? at.name}</span>(
      {args.map((a, i) => (
        <span key={i}>{i > 0 && ', '}<span className={cx(i === Math.min(at.argIndex, args.length - 1) && 'font-semibold text-blue-700')}>{a}</span></span>
      ))})
      <div className="mt-0.5 text-slate-500">{help.desc}</div>
    </div>
  );
}

export function SuggestionList({ items, active, onPick }: { items: Suggestion[]; active: number; onPick: (s: Suggestion) => void }) {
  if (!items.length) return null;
  const onlyIdeas = items.every(s => s.kind === 'idea');
  return (
    <div className="w-80 overflow-hidden rounded-md border border-slate-200 bg-white py-1 text-xs shadow-xl">
      {onlyIdeas && <div className="px-2.5 pb-1 pt-0.5 text-[10px] font-semibold uppercase tracking-wide text-violet-600">Functions that do this</div>}
      {items.map((s, i) => (
        <button type="button" key={s.kind + s.text} onMouseDown={e => { e.preventDefault(); onPick(s); }}
          className={cx('flex w-full flex-col items-start px-2.5 py-1 text-left', i === active ? 'bg-blue-600 text-white' : 'hover:bg-slate-100')}>
          <span className="flex w-full items-center gap-1 font-medium">
            {s.kind === 'fn' ? 'ƒ ' : s.kind === 'table' ? '▦ ' : s.kind === 'idea' ? '✦ ' : '[ ] '}{s.text}
            {s.kind === 'idea' && i !== active && <span className="ml-auto min-w-0 truncate pl-2 text-[10px] font-normal text-violet-600">{s.hint}</span>}
          </span>
          {s.hint && i === active && <span className="text-[11px] text-blue-100">{s.hint}</span>}
          {s.example && i === active && <span className="font-mono text-[11px] text-blue-100">e.g. {s.example}</span>}
        </button>
      ))}
    </div>
  );
}
