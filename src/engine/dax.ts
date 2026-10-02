// DAX syntax that the formula parser does not read directly: comments and
// VAR … RETURN blocks. VAR/RETURN becomes LET, which already evaluates each
// variable once, in the context where it is defined (like DAX).

import { tokenize, type Token } from './formula/parser';

/** Remove line comments (// and -- at the start of a line) and block comments. Strings are kept as is. */
export function stripDaxComments(src: string): string {
  return src.replace(/("(?:[^"]|"")*")|\/\/[^\n]*|\/\*[\s\S]*?\*\/|^[ \t]*--[^\n]*/gm, (m, str) => (str ? str : ''));
}

const isKw = (t: Token | undefined, kw: string) => !!t && t.t === 'name' && t.v.toUpperCase() === kw;

/** Rewrite a DAX measure body into the engine's formula syntax (no leading =). */
export function daxToFormula(src: string): string {
  const text = stripDaxComments(src).trim().replace(/^=/, '').trim();
  if (!/\bVAR\b/i.test(text)) return text;
  let toks: Token[];
  try { toks = tokenize(text).filter(t => t.t !== 'ws'); } catch { return text; }
  let p = 0;

  // Read one expression up to a separator at this level (or a VAR/RETURN keyword when `stopKw`).
  function read(stopKw: boolean): string {
    if (isKw(toks[p], 'VAR')) {
      const pairs: string[] = [];
      while (isKw(toks[p], 'VAR')) {
        p++;
        const name = toks[p++];
        if (!name || name.t !== 'name') throw new Error('VAR needs a name');
        const eq = toks[p++];
        if (!eq || eq.t !== 'op' || eq.v !== '=') throw new Error(`VAR ${name.s} needs =`);
        pairs.push(name.s, read(true));
      }
      if (!isKw(toks[p], 'RETURN')) throw new Error('VAR needs a RETURN');
      p++;
      return `LET(${pairs.join(', ')}, ${read(stopKw)})`;
    }
    const parts: string[] = [];
    for (;;) {
      const t = toks[p];
      if (!t || t.t === ',' || t.t === ';' || t.t === ')' || t.t === '}') break;
      if (stopKw && (isKw(t, 'VAR') || isKw(t, 'RETURN'))) break;
      p++;
      if (t.t === 'func' || t.t === '(' || t.t === '{') {
        const close = t.t === '{' ? '}' : ')';
        let inner = t.s;
        if (toks[p]?.t === close) { p++; parts.push(inner + close); continue; }
        for (;;) {
          inner += read(false);
          const s = toks[p++];
          if (!s) throw new Error(`Missing ${close}`);
          inner += s.t === ',' || s.t === ';' ? s.s + ' ' : s.s;
          if (s.t === close) break;
        }
        parts.push(inner);
        continue;
      }
      parts.push(t.s);
    }
    return parts.join(' ');
  }

  try {
    const out = read(false);
    return p < toks.length ? text : out;
  } catch {
    return text;
  }
}
