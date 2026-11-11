import { useMemo } from 'react';
import { allFunctionNames, functionsVersion } from '../../engine/formula/functions';
import { FUNCTION_HELP } from '../../engine/formula/help';
import { suggestFunctions } from '../../engine/formula/intent';
import { useStore } from '../../store/store';
import { cx } from '../common';

let NAMES: string[] | null = null, namesAt = -1;
// a plug-in switched on or off changes the list, so it is read again when that happens
const names = () => { if (!NAMES || namesAt !== functionsVersion) { NAMES = allFunctionNames(); namesAt = functionsVersion; } return NAMES; };

export interface Suggestion { text: string; insert: string; kind: 'fn' | 'table' | 'column' | 'idea' | 'name'; hint?: string; example?: string }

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
        const items: Suggestion[] = info.headers.filter(h => h.toLowerCase().startsWith(pref)).slice(0, 12)
          .map(h => ({ text: h, insert: (sm[2].startsWith('@') ? '@' : '') + (/[^A-Za-z0-9_]/.test(h) ? `[${h}]` : h) + ']', kind: 'column' as const }));
        // the special items of a structured reference: Sales[#Totals], Sales[#Headers]…
        if (!sm[2].startsWith('@')) for (const [sp, hint] of [['#All', 'Headers, data and totals'], ['#Data', 'The data rows'], ['#Headers', 'The heading row'], ['#Totals', 'The total row']] as const)
          if (sp.toLowerCase().startsWith(pref) && (pref.startsWith('#') || !pref)) items.push({ text: sp, insert: sp + ']', kind: 'column', hint });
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
      .slice(0, 10).map(n => ({
        text: n,
        insert: n + '(',
        kind: 'fn',
        hint: FUNCTION_HELP[n]?.desc,
        example: n === 'EXCHANGERATE' ? '=EXCHANGERATE(Rupee, Dollar)' : undefined
      }));
    const tItems: Suggestion[] = wb.tables.filter(t => t.name.toUpperCase().startsWith(up)).slice(0, 5).map(t => ({ text: t.name, insert: t.name + '[', kind: 'table', hint: 'Table' }));
    // defined names (Formulas > Name manager): a LAMBDA name is called like a function
    const nItems: Suggestion[] = (wb.names ?? []).filter(n => n.name.toUpperCase().startsWith(up)).slice(0, 5)
      .map(n => { const fn = /^=?\s*LAMBDA\s*\(/i.test(n.ref); return { text: n.name, insert: n.name + (fn ? '(' : ''), kind: 'name' as const, hint: n.comment || (fn ? 'Your function' : `= ${n.ref}`) }; });
    // plain English or a misspelling: =biggestvalue → MAX, =vlokup → VLOOKUP, =exhcange rate → EXCHANGERATE
    const exact = fnItems.some(f => f.text === up);
    const ideas = m[0].length >= 3 && !exact ? ideasFor(m[0], new Set(fnItems.map(f => f.text)), fnItems.length >= 6 ? 2 : 4) : [];
    const items = [...nItems, ...tItems, ...fnItems.slice(0, 10 - ideas.length), ...ideas];
    if (items.length === 1 && items[0].text.toUpperCase() === up && items[0].kind === 'fn' && text[caret] === '(') return { start: caret, items: [] };
    return { start: m.index, items };
  }, [text, caret, wb.tables, wb.names, engine]);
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

const CURRENCY_SUGGESTIONS = [
  { label: '₹ Rupee', code: 'Rupee' },
  { label: '$ Dollar', code: 'Dollar' },
  { label: '€ Euro', code: 'Euro' },
  { label: '£ Pound', code: 'Pound' },
  { label: 'AED Dirham', code: 'AED' },
  { label: '¥ Yen', code: 'Yen' },
];

export const FORMULA_RECOMMENDATIONS: Record<string, string> = {
  WEIGHTEDAVG: 'e.g. =WEIGHTEDAVG(G2:G100, I2:I100) (supply ranges/columns, not single cells)',
  WAVG: 'e.g. =WAVG(G2:G100, I2:I100) (supply ranges/columns, not single cells)',
  SUM: 'e.g. =SUM(A1:A10) or =SUM(Sales[Amount])',
  AVERAGE: 'e.g. =AVERAGE(A1:A10)',
  SUMPRODUCT: 'e.g. =SUMPRODUCT(A1:A10, B1:B10)',
  SUMIF: 'e.g. =SUMIF(Category, "Sales", Amount)',
  SUMIFS: 'e.g. =SUMIFS(Amount, Category, "Sales", Year, 2024)',
  XLOOKUP: 'e.g. =XLOOKUP(A2, Products[ID], Products[Price])',
  VLOOKUP: 'e.g. =VLOOKUP(A2, Table1, 2, FALSE)',
  HLOOKUP: 'e.g. =HLOOKUP(A2, Table1, 2, FALSE)',
  INDEX: 'e.g. =INDEX(C2:C100, MATCH(A2, B2:B100, 0))',
  MATCH: 'e.g. =MATCH(lookup_val, lookup_range, 0)',
  COUNTIF: 'e.g. =COUNTIF(A2:A100, ">100")',
  COUNTIFS: 'e.g. =COUNTIFS(A2:A100, ">100", B2:B100, "Yes")',
  IF: 'e.g. =IF(A1 > 0, "Positive", "Negative")',
  IFS: 'e.g. =IFS(A1 > 90, "A", A1 > 80, "B", TRUE, "C")',
  SWITCH: 'e.g. =SWITCH(A1, 1, "One", 2, "Two", "Other")',
  IFERROR: 'e.g. =IFERROR(A1 / B1, 0)',
  EXCHANGERATE: 'e.g. =EXCHANGERATE(Rupee, Dollar) or =EXCHANGERATE(C1, Dollar, Rupee)',
  CURRENCYRATE: 'e.g. =CURRENCYRATE(from, to)',
  FXRATE: 'e.g. =FXRATE(Rupee, Dollar)',
  FXCONVERT: 'e.g. =FXCONVERT(amount, from, to)',
  CAGR: 'e.g. =CAGR(start_val, end_val, years)',
  PCTCHANGE: 'e.g. =PCTCHANGE(old_val, new_val)',
  MARGIN: 'e.g. =MARGIN(revenue, cost)',
  MARKUP: 'e.g. =MARKUP(revenue, cost)',
  PMT: 'e.g. =PMT(rate/12, nper, -loan_amount)',
  NPV: 'e.g. =NPV(rate, cashflow1, cashflow2, ...)',
  IRR: 'e.g. =IRR(cashflow_range)',
  DIVIDE: 'e.g. =DIVIDE(numerator, denominator, 0)',
  SAFE_DIVIDE: 'e.g. =SAFE_DIVIDE(numerator, denominator, 0)',
  TEXTJOIN: 'e.g. =TEXTJOIN(", ", TRUE, A1:A5)',
  CONCAT: 'e.g. =CONCAT(A1, " ", B1)',
};

export function SignatureHint({
  text,
  caret,
  onInsert,
}: {
  text: string;
  caret: number;
  onInsert?: (snippet: string) => void;
}) {
  const at = fnAtCaret(text, caret);
  const help = at ? FUNCTION_HELP[at.name] : undefined;
  if (!at || !help) return null;
  const m = /^([^(]+)\((.*)\)$/.exec(help.sig);
  const args = m ? m[2].split(/,\s*/) : [];
  const activeArgIdx = Math.min(at.argIndex, Math.max(0, args.length - 1));

  const isCurrencyFn = ['EXCHANGERATE', 'CURRENCYRATE', 'FXRATE', 'FXCONVERT', 'CONVERTCURRENCY', 'CURRENCYCONVERT'].includes(at.name);
  const rec = FORMULA_RECOMMENDATIONS[at.name];

  return (
    <div className="w-max min-w-[260px] max-w-[420px] select-none rounded-lg border border-slate-200/90 bg-white/95 px-3 py-2 text-xs text-slate-700 shadow-lg backdrop-blur-md transition-all">
      {/* Signature line: clean, compact, and inline as in Image 2 */}
      <div className="font-mono text-[12px] leading-tight text-slate-900">
        <span className="font-bold">{m?.[1] ?? at.name}</span>
        <span className="text-slate-400">(</span>
        {args.map((a, i) => {
          const isActive = i === activeArgIdx;
          return (
            <span key={i}>
              {i > 0 && <span className="text-slate-400">, </span>}
              <span
                className={cx(
                  'rounded px-1 py-0.5 transition-colors inline-block',
                  isActive
                    ? 'font-bold text-blue-600 bg-blue-50 ring-1 ring-blue-200'
                    : 'text-slate-600 font-normal'
                )}
              >
                {a}
              </span>
            </span>
          );
        })}
        <span className="text-slate-400">)</span>
      </div>

      {/* Description */}
      <div className="mt-1 text-[11px] text-slate-500 leading-snug">
        {help.desc}
      </div>

      {/* Recommended usage / example */}
      {rec && (
        <div className="mt-1.5 font-mono text-[10.5px] text-emerald-700 bg-emerald-50/80 border border-emerald-200/60 rounded px-1.5 py-0.5">
          {rec}
        </div>
      )}

      {/* Currency quick suggestion chips */}
      {isCurrencyFn && (
        <div className="mt-1.5 pt-1.5 border-t border-slate-100 flex items-center gap-1 flex-wrap">
          <span className="text-[10px] text-slate-400 font-medium">Quick insert:</span>
          {CURRENCY_SUGGESTIONS.map(c => (
            <button
              key={c.code}
              type="button"
              onMouseDown={e => {
                e.preventDefault();
                e.stopPropagation();
                if (onInsert) {
                  onInsert(c.code);
                }
              }}
              className="rounded border border-slate-200 bg-slate-50 hover:bg-blue-50 hover:border-blue-300 hover:text-blue-700 px-1.5 py-0.5 text-[10px] font-medium text-slate-700 shadow-2xs transition-all active:scale-95 cursor-pointer"
            >
              {c.label}
            </button>
          ))}
        </div>
      )}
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
            {s.kind === 'fn' ? 'ƒ ' : s.kind === 'table' ? '▦ ' : s.kind === 'name' ? '≡ ' : s.kind === 'idea' ? '✦ ' : '[ ] '}{s.text}
            {s.kind === 'idea' && i !== active && <span className="ml-auto min-w-0 truncate pl-2 text-[10px] font-normal text-violet-600">{s.hint}</span>}
          </span>
          {s.hint && i === active && <span className="text-[11px] text-blue-100">{s.hint}</span>}
          {s.example && i === active && <span className="font-mono text-[11px] text-blue-100">e.g. {s.example}</span>}
        </button>
      ))}
    </div>
  );
}
