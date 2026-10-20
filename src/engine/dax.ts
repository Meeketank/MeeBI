// DAX syntax that the formula parser does not read directly: comments and
// VAR … RETURN blocks. VAR/RETURN becomes LET, which already evaluates each
// variable once, in the context where it is defined (like DAX).

import { tokenize, type Token } from './formula/parser';

/** Remove line comments (// and -- at the start of a line) and block comments. Strings are kept as is. */
export function stripDaxComments(src: string): string {
  return src.replace(/("(?:[^"]|"")*")|\/\/[^\n]*|\/\*[\s\S]*?\*\/|^[ \t]*--[^\n]*/gm, (m, str) => (str ? str : ''));
}

const isKw = (t: Token | undefined, kw: string) => !!t && t.t === 'name' && t.v.toUpperCase() === kw;

/** DAX table constructors {{1, "a"}, {2, "b"}} as the engine's array syntax {1, "a"; 2, "b"}. */
function flattenRows(src: string): string {
  if (!/\{\s*\{/.test(src)) return src;
  return src.replace(/("(?:[^"]|"")*")|\{\s*\{|\}\s*,\s*\{|\}\s*\}/g, (m, str) => (str ? str : m.startsWith('{') ? '{' : m.includes(',') ? ';' : '}'));
}

/**
 * Rewrite custom KPI syntax like {SheetName[ColumnName(optional)]} into valid formula / DAX syntax:
 * - {SheetName[ColumnName(SumAll)]} -> SUM('SheetName'[ColumnName])
 * - {SheetName[ColumnName(Sum(A1:A17))]} -> SUM('SheetName'!A1:A17)
 * - {SheetName[ColumnName(A2)]} -> 'SheetName'!A2
 * - {SheetName[ColumnName]} -> SUM('SheetName'[ColumnName]) or 'SheetName'[ColumnName]
 */
export function rewriteCustomKpiSyntax(src: string): string {
  if (!src || !src.includes('{')) return src;
  return src.replace(/\{([^{}\[\]]+)\[([^{}\[\]()]+)(?:\((.*?)\))?\]\}/g, (match, rawSheet, rawCol, rawArg, offset, fullStr) => {
    const sheet = rawSheet.trim().replace(/^['"]|['"]$/g, '');
    const col = rawCol.trim();
    const arg = rawArg ? rawArg.trim() : '';

    // Check if preceded by an aggregate or array function (e.g. WEIGHTEDAVG(, SUM(, AVERAGE()
    const prefix = fullStr.slice(0, offset).trim();
    const isInsideArrayFunc = /(?:WEIGHTEDAVG|WEIGHTED\.AVERAGE|WAVG|SUM|AVERAGE|MIN|MAX|COUNT|COUNTA|MEDIAN|SUMPRODUCT|STDEV|STDEV\.P)\s*\(\s*[^)]*$/i.test(prefix);

    // Case 1: Sum(A1:A17)
    const sumMatch = arg.match(/^sum\s*\(\s*([A-Za-z0-9_:$]+)\s*\)$/i);
    if (sumMatch) {
      return `SUM('${sheet}'!${sumMatch[1]})`;
    }

    // Case 2: SumAll
    if (/^sumall$/i.test(arg)) {
      return `SUM('${sheet}'[${col}])`;
    }

    // Case 3: Cell reference e.g. A2, $B$10
    if (arg) {
      if (/^\$?[A-Za-z]+\$?\d+$/i.test(arg)) {
        return `'${sheet}'!${arg}`;
      }
      if (/^\$?[A-Za-z]+\$?\d+:\$?[A-Za-z]+\$?\d+$/i.test(arg)) {
        return `SUM('${sheet}'!${arg})`;
      }
      return `'${sheet}'!${arg}`;
    }

    // Case 4: No arg specified: {Sheet[Col]}
    if (isInsideArrayFunc) {
      return `'${sheet}'[${col}]`;
    }
    return `SUM('${sheet}'[${col}])`;
  });
}

const NOT_A_FUNCTION = new Set(['RETURN', 'VAR', 'IN', 'DEFINE', 'EVALUATE', 'MEASURE', 'ORDER', 'BY', 'ASC', 'DESC', 'START', 'AT', 'TABLE', 'COLUMN']);

/** "DIVIDE ( [A], [B] )", the way Power BI formats DAX, as "DIVIDE( [A], [B] )": a space before the bracket of a call is allowed in DAX. */
export function joinCallSpaces(src: string): string {
  return src.replace(/("(?:[^"]|"")*")|('(?:[^']|'')*')|(\[(?:[^\]]|\]\])*\])|\b([A-Za-z_][A-Za-z0-9_.]*)\s+\(/g, (m, str, quoted, bracket, name) => (str || quoted || bracket ? m : NOT_A_FUNCTION.has(name.toUpperCase()) ? m : `${name}(`));
}

/** Rewrite a DAX measure body into the engine's formula syntax (no leading =). */
export function daxToFormula(src: string): string {
  const transformed = rewriteCustomKpiSyntax(src);
  const text = flattenRows(joinCallSpaces(stripDaxComments(transformed).trim().replace(/^=/, '').trim()));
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

// ── Highlighting and formatting for the DAX editor ─────────────────────────

export type DaxTokenKind = 'comment' | 'string' | 'number' | 'keyword' | 'function' | 'table' | 'column' | 'measure' | 'paren' | 'op' | 'ws' | 'text';
export interface DaxToken { k: DaxTokenKind; s: string; at: number; depth?: number; bad?: boolean; mate?: number }

const DAX_WORDS = new Set(['VAR', 'RETURN', 'IN', 'ASC', 'DESC', 'TRUE', 'FALSE', 'DAY', 'MONTH', 'QUARTER', 'YEAR', 'BOTH', 'NONE', 'ONEWAY', 'DENSE', 'SKIP', 'NOT', 'AND', 'OR', 'DEFINE', 'MEASURE', 'EVALUATE']);
const TOKEN_RE = /(\/\/[^\n]*|--[^\n]*|\/\*[\s\S]*?(?:\*\/|$))|("(?:[^"]|"")*"?)|('(?:[^']|'')*'?)(?=\s*\[)|(\[(?:[^\]]|\]\])*\]?)|(\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)|([A-Za-z_][A-Za-z0-9_.]*)(?=\s*\()|([A-Za-z_][A-Za-z0-9_.]*)|([()])|(\s+)|(&&|\|\||<=|>=|<>|[-+*/^&=<>,;{}])|(.)/g;

/** Tokens of a DAX formula for colouring: brackets carry their depth and the index of their partner. */
export function daxTokens(src: string): DaxToken[] {
  const out: DaxToken[] = [];
  const stack: number[] = [];
  let m: RegExpExecArray | null;
  TOKEN_RE.lastIndex = 0;
  while ((m = TOKEN_RE.exec(src))) {
    const s = m[0], at = m.index;
    let k: DaxTokenKind = 'text';
    if (m[1]) k = 'comment';
    else if (m[2]) k = 'string';
    else if (m[3]) k = 'table';
    else if (m[4]) k = out.length && (out[out.length - 1].k === 'table' || (out[out.length - 1].k === 'ws' && out[out.length - 2]?.k === 'table')) ? 'column' : 'measure';
    else if (m[5]) k = 'number';
    else if (m[6]) k = 'function';
    else if (m[7]) {
      const next = src.slice(at + s.length).match(/^\s*\[/);
      k = next ? 'table' : DAX_WORDS.has(s.toUpperCase()) ? 'keyword' : 'text';
    } else if (m[8]) {
      k = 'paren';
      if (s === '(') { out.push({ k, s, at, depth: stack.length }); stack.push(out.length - 1); continue; }
      const open = stack.pop();
      if (open === undefined) { out.push({ k, s, at, depth: 0, bad: true }); continue; }
      out[open].mate = out.length;
      out.push({ k, s, at, depth: out[open].depth, mate: open });
      continue;
    } else if (m[9]) k = 'ws';
    else if (m[10]) k = 'op';
    out.push({ k, s, at });
  }
  for (const i of stack) out[i].bad = true;
  return out;
}

type Seq = (DaxToken | Group)[];
interface Group { open: DaxToken; args: Seq[]; close?: DaxToken }
const isGroup = (x: DaxToken | Group): x is Group => 'args' in x;

/** Lay out a DAX formula: long function calls get one argument per line, VAR and RETURN start new lines. */
export function formatDax(src: string, width = 60): string {
  const toks = daxTokens(src.trim()).map(t => (t.k === 'ws' ? { ...t, s: ' ' } : t));
  let p = 0;
  function seq(inGroup: boolean): Seq[] {
    const args: Seq[] = [[]];
    while (p < toks.length) {
      const t = toks[p];
      if (t.k === 'paren' && t.s === ')' && !t.bad) { if (inGroup) return args; p++; continue; }
      p++;
      if (t.k === 'paren' && t.s === '(') {
        const g: Group = { open: t, args: seq(true) };
        if (p < toks.length) g.close = toks[p++];
        args[args.length - 1].push(g);
        continue;
      }
      if (inGroup && t.k === 'op' && (t.s === ',' || t.s === ';')) { args.push([]); continue; }
      args[args.length - 1].push(t);
    }
    return args;
  }
  const flat = (q: Seq): string => q.map(x => (isGroup(x) ? `(${x.args.map(a => flat(a).trim()).join(', ')})` : x.k === 'ws' ? ' ' : x.s)).join('').replace(/ {2,}/g, ' ');
  const render = (q: Seq, ind: string): string => {
    let out = '';
    q.forEach((x, i) => {
      if (isGroup(x)) {
        const one = flat([x]);
        const hasComment = JSON.stringify(x).includes('"comment"');
        if (out.length + one.length <= width && !hasComment && !one.includes('VAR ')) { out += one; return; }
        const inner = ind + '    ';
        out += '(\n' + x.args.map(a => inner + render(a.filter((t, j) => !(j === 0 && !isGroup(t) && t.k === 'ws')), inner).trim()).join(',\n') + '\n' + ind + ')';
        return;
      }
      if (x.k === 'keyword' && (x.s.toUpperCase() === 'VAR' || x.s.toUpperCase() === 'RETURN') && out.trim()) { out = out.trimEnd() + '\n' + ind + x.s.toUpperCase(); return; }
      if (x.k === 'comment') { out += x.s + (x.s.startsWith('/*') ? '' : '\n' + ind); return; }
      if (x.k === 'ws') { if (!out.endsWith(' ') && !out.endsWith('\n' + ind) && i > 0) out += ' '; return; }
      out += x.k === 'function' || x.k === 'keyword' ? x.s.toUpperCase() : x.s;
    });
    return out;
  };
  return render(seq(false).flat(), '').trim();
}
