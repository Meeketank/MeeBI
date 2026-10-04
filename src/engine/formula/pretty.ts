// Formula bar helpers: coloured tokens with matching bracket pairs, and laying a long
// formula out over several indented lines (or back onto one).

import { tokenize, type Token } from './parser';

export type SpanKind = 'fn' | 'ref' | 'str' | 'num' | 'bool' | 'err' | 'op' | 'paren' | 'sep' | 'name' | 'struct' | 'ws' | 'plain';
export interface Span { text: string; kind: SpanKind; start: number; depth?: number; refIndex?: number; pair?: number }

/** Bracket colours by nesting depth (the same pair always has the same colour). */
export const BRACKET_COLORS = ['#2563eb', '#16a34a', '#c026d3', '#ea580c', '#0891b2', '#ca8a04'];

function safeTokens(body: string): { toks: Token[]; rest: string } {
  try { return { toks: tokenize(body), rest: '' }; } catch { /* half-typed: colour what can be read */ }
  // an unclosed string: read up to it and leave the tail plain
  for (let cut = body.length - 1; cut > 0; cut--) {
    try { return { toks: tokenize(body.slice(0, cut)), rest: body.slice(cut) }; } catch { /* keep trimming */ }
  }
  return { toks: [], rest: body };
}

/** Coloured pieces of a formula (text starting with "="); plain text comes back as one piece. */
export function formulaSpans(text: string): Span[] {
  if (!text.startsWith('=')) return [{ text, kind: 'plain', start: 0 }];
  const { toks, rest } = safeTokens(text.slice(1));
  const out: Span[] = [{ text: '=', kind: 'op', start: 0 }];
  let pos = 1, depth = 0, refs = 0;
  const open: number[] = [];   // indexes in `out` of unmatched "(" pieces
  const refKeys = new Map<string, number>();
  for (const t of toks) {
    const start = pos;
    pos += t.s.length;
    switch (t.t) {
      case 'func': {
        const name = t.s.slice(0, -1);
        out.push({ text: name, kind: 'fn', start });
        open.push(out.length);
        out.push({ text: '(', kind: 'paren', start: start + name.length, depth: depth++ });
        break;
      }
      case '(': open.push(out.length); out.push({ text: '(', kind: 'paren', start, depth: depth++ }); break;
      case ')': {
        const o = open.pop();
        depth = Math.max(0, depth - 1);
        const span: Span = { text: ')', kind: 'paren', start, depth: o === undefined ? -1 : depth };
        if (o !== undefined) { span.pair = out[o].start; out[o].pair = start; }
        out.push(span);
        break;
      }
      case '{': case '}': out.push({ text: t.s, kind: 'paren', start, depth }); break;
      case ',': case ';': out.push({ text: t.s, kind: 'sep', start }); break;
      case 'ref': {
        const key = t.s.replace(/\$/g, '').toUpperCase();
        let idx = refKeys.get(key);
        if (idx === undefined) { idx = refs++; refKeys.set(key, idx); }
        out.push({ text: t.s, kind: 'ref', start, refIndex: idx });
        break;
      }
      case 'struct': out.push({ text: t.s, kind: 'struct', start }); break;
      case 'str': out.push({ text: t.s, kind: 'str', start }); break;
      case 'num': out.push({ text: t.s, kind: 'num', start }); break;
      case 'bool': out.push({ text: t.s, kind: 'bool', start }); break;
      case 'err': out.push({ text: t.s, kind: 'err', start }); break;
      case 'op': out.push({ text: t.s, kind: 'op', start }); break;
      case 'name': out.push({ text: t.s, kind: 'name', start }); break;
      case 'ws': out.push({ text: t.s, kind: 'ws', start }); break;
    }
  }
  // brackets left open are marked so the bar can show them as unmatched
  for (const o of open) out[o].depth = -1;
  if (rest) out.push({ text: rest, kind: 'plain', start: pos });
  return out;
}

/** The position of the bracket matching the one at or just before the caret, with that bracket's own position. */
export function matchingBracket(spans: Span[], caret: number): [number, number] | null {
  for (const s of spans) {
    if (s.kind !== 'paren' || s.pair === undefined) continue;
    if (s.start === caret || s.start === caret - 1) return [s.start, s.pair];
  }
  return null;
}

const FLAT_LIMIT = 48;

/**
 * Lay a formula out over indented lines: a function call longer than a short line puts each
 * argument on its own line. Calculations are unchanged (whitespace between tokens is ignored).
 */
export function prettyFormula(text: string, indent = '  '): string {
  if (!text.startsWith('=')) return text;
  let toks: Token[];
  try { toks = tokenize(text.slice(1)).filter(t => t.t !== 'ws'); } catch { return text; }
  // flat text of each bracket group, to decide which ones need breaking
  const close = new Map<number, number>();
  const stack: number[] = [];
  toks.forEach((t, i) => {
    if (t.t === 'func' || t.t === '(') stack.push(i);
    else if (t.t === ')') { const o = stack.pop(); if (o !== undefined) close.set(o, i); }
  });
  const flat = (a: number, b: number) => toks.slice(a, b + 1).map(t => (t.t === ',' ? ', ' : t.s)).join('');
  let out = '=';
  let level = 0;
  const breaks: boolean[] = [];   // per open group: is it broken over lines?
  const nl = () => '\n' + indent.repeat(level);
  toks.forEach((t, i) => {
    if (t.t === 'func' || t.t === '(') {
      const end = close.get(i);
      const hasComma = end !== undefined && toks.slice(i + 1, end).some(x => x.t === ',' || x.t === ';');
      const brk = end !== undefined && hasComma && flat(i, end).length > FLAT_LIMIT;
      breaks.push(brk);
      out += t.s;
      if (brk) { level++; out += nl(); }
      return;
    }
    if (t.t === ')') {
      const brk = breaks.pop();
      if (brk) { level = Math.max(0, level - 1); out += nl(); }
      out += ')';
      return;
    }
    if (t.t === ',' || t.t === ';') {
      out += t.s + (breaks[breaks.length - 1] ? nl() : ' ');
      return;
    }
    out += t.s;
  });
  return out.replace(/ +\n/g, '\n');
}

/** Put a formula back on one line with no extra spaces. */
export function compactFormula(text: string): string {
  if (!text.startsWith('=')) return text;
  try { return '=' + tokenize(text.slice(1)).filter(t => t.t !== 'ws').map(t => t.s).join(''); } catch { return text; }
}
