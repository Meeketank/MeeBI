// Excel formula tokenizer + Pratt parser.
//
// Tokens keep their source text so references can be rewritten in place
// (relative fill, row/column insertion) without re-serialising the whole AST.

import { lettersToCol, colToLetters, quoteSheetName } from '../address';

export interface RefPart { row?: number; col?: number; rowAbs: boolean; colAbs: boolean }
/** `spill`: A1# — the whole dynamic array that spills from A1. */
/** `sheetTo`: the last sheet of a 3-D reference (Sheet1:Sheet3!A1 covers every sheet from Sheet1 to Sheet3). */
export interface RefInfo { sheet?: string; sheetTo?: string; a: RefPart; b?: RefPart; spill?: boolean }

export interface StructInfo {
  table?: string;                 // undefined → table containing the formula cell
  cols?: [string, string?];       // column or column span; undefined → whole table
  thisRow: boolean;               // [@Col]
  spec: 'data' | 'all' | 'headers' | 'totals';
}

export type Token =
  | { t: 'num'; v: number; s: string }
  | { t: 'str'; v: string; s: string }
  | { t: 'bool'; v: boolean; s: string }
  | { t: 'err'; v: string; s: string }
  | { t: 'ref'; ref: RefInfo; s: string }
  | { t: 'struct'; st: StructInfo; s: string }
  | { t: 'name'; v: string; s: string }
  | { t: 'func'; v: string; s: string }       // includes the "("
  | { t: 'op'; v: string; s: string }
  | { t: '('; s: string } | { t: ')'; s: string }
  | { t: ','; s: string } | { t: ';'; s: string }
  | { t: '{'; s: string } | { t: '}'; s: string }
  | { t: 'ws'; s: string };

export class FormulaSyntaxError extends Error {}

const ERRORS = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#GETTING_DATA', '#BUSY!', '#PYTHON!'];

const CELL_STD_RE = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)/;
const CELL_LONG_RE = /^(\$?)([A-Za-z]{1,7})(\$?)(\d+)/;
const COLRANGE_RE = /^(\$?)([A-Za-z]{1,7}):(\$?)([A-Za-z]{1,7})(?![A-Za-z0-9_(])/;
const ROWRANGE_RE = /^(\$?)(\d+):(\$?)(\d+)(?![0-9])/;
const NAME_RE = /^[A-Za-z_\\][A-Za-z0-9_.]*/;
const NUM_RE = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/;

function parseCellPart(m: RegExpExecArray): RefPart {
  return { colAbs: m[1] === '$', col: lettersToCol(m[2]), rowAbs: m[3] === '$', row: parseInt(m[4], 10) - 1 };
}

/** Try to read a reference (optionally sheet-qualified) at src[i]. */
const SHEET_SPAN_RE = /^([A-Za-z_][A-Za-z0-9_.]*):([A-Za-z_][A-Za-z0-9_.]*)!/;

function readRef(src: string, i: number, sheet?: string): { ref: RefInfo; len: number } | null {
  const rest = src.slice(i);
  let m = CELL_STD_RE.exec(rest);
  if (!m) {
    const mLong = CELL_LONG_RE.exec(rest);
    if (mLong && (sheet !== undefined || mLong[1] === '$' || mLong[3] === '$' || rest[mLong[0].length] === ':')) {
      m = mLong;
    }
  }
  if (m) {
    const after = rest[m[0].length];
    if (after && /[A-Za-z0-9_(\[!.]/.test(after)) {
      // e.g. LOG10( is a function, A1B is a name, Q1!A1 is a sheet prefix
    } else {
      const a = parseCellPart(m);
      let len = m[0].length;
      if (rest[len] === ':') {
        const m2 = CELL_STD_RE.exec(rest.slice(len + 1)) ?? CELL_LONG_RE.exec(rest.slice(len + 1));
        if (m2 && !/[A-Za-z0-9_(\[!.]/.test(rest[len + 1 + m2[0].length] || '')) {
          return { ref: { sheet, a, b: parseCellPart(m2) }, len: len + 1 + m2[0].length };
        }
      }
      // A1# is the spill range of the dynamic array in A1 (an error literal never follows a reference)
      if (rest[len] === '#' && !ERRORS.some(x => rest.slice(len, len + x.length).toUpperCase() === x)) return { ref: { sheet, a, spill: true }, len: len + 1 };
      return { ref: { sheet, a }, len };
    }
  }
  m = COLRANGE_RE.exec(rest);
  if (m) {
    return {
      ref: { sheet, a: { colAbs: m[1] === '$', col: lettersToCol(m[2]), rowAbs: false }, b: { colAbs: m[3] === '$', col: lettersToCol(m[4]), rowAbs: false } },
      len: m[0].length,
    };
  }
  m = ROWRANGE_RE.exec(rest);
  if (m) {
    return {
      ref: { sheet, a: { rowAbs: m[1] === '$', row: parseInt(m[2], 10) - 1, colAbs: false }, b: { rowAbs: m[3] === '$', row: parseInt(m[4], 10) - 1, colAbs: false } },
      len: m[0].length,
    };
  }
  return null;
}

function readBracket(src: string, i: number): number {
  // returns index just after the matching ']' for a '[' at src[i]
  let depth = 0;
  for (let j = i; j < src.length; j++) {
    const ch = src[j];
    if (ch === "'" && j + 1 < src.length) { j++; continue; } // escape
    if (ch === '[') depth++;
    else if (ch === ']') { depth--; if (depth === 0) return j + 1; }
  }
  throw new FormulaSyntaxError('Unclosed [ in structured reference');
}

const unesc = (s: string) => s.replace(/'(.)/g, '$1').trim();

export function parseStructInner(table: string | undefined, inner: string): StructInfo {
  // inner excludes the outer brackets
  const st: StructInfo = { table, thisRow: false, spec: 'data' };
  let body = inner.trim();
  if (body === '') return st;
  if (body.startsWith('@')) {
    st.thisRow = true;
    body = body.slice(1).trim();
    if (body.startsWith('[') && body.endsWith(']')) body = body.slice(1, -1);
    if (body) st.cols = [unesc(body)];
    return st;
  }
  if (!body.startsWith('[')) {
    if (body.startsWith('#')) { applySpec(st, body); return st; }
    st.cols = [unesc(body)];
    return st;
  }
  // list of [..] items separated by , or :
  const items: string[] = [];
  const seps: string[] = [];
  let j = 0;
  while (j < body.length) {
    if (body[j] === '[') {
      const end = readBracket(body, j);
      items.push(body.slice(j + 1, end - 1));
      j = end;
    } else if (body[j] === ',' || body[j] === ':') { seps.push(body[j]); j++; }
    else j++;
  }
  const colItems: string[] = [];
  items.forEach(it => {
    const v = it.trim();
    if (v.startsWith('#')) applySpec(st, v);
    else if (v.startsWith('@')) { st.thisRow = true; if (v.length > 1) colItems.push(unesc(v.slice(1))); }
    else colItems.push(unesc(v));
  });
  if (colItems.length === 1) st.cols = [colItems[0]];
  else if (colItems.length >= 2) st.cols = [colItems[0], colItems[colItems.length - 1]];
  return st;
}

function applySpec(st: StructInfo, spec: string) {
  const s = spec.toLowerCase().replace(/\s+/g, ' ');
  if (s === '#all') st.spec = 'all';
  else if (s === '#headers') st.spec = 'headers';
  else if (s === '#totals') st.spec = 'totals';
  else if (s === '#this row') st.thisRow = true;
  else st.spec = 'data';
}

export function tokenize(src: string): Token[] {
  const out: Token[] = [];
  let i = 0;
  const n = src.length;
  while (i < n) {
    const ch = src[i];
    if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') {
      let j = i; while (j < n && /\s/.test(src[j])) j++;
      out.push({ t: 'ws', s: src.slice(i, j) }); i = j; continue;
    }
    if (ch === '"') {
      let j = i + 1, v = '';
      while (j < n) {
        if (src[j] === '"') { if (src[j + 1] === '"') { v += '"'; j += 2; continue; } break; }
        v += src[j++];
      }
      if (j >= n) throw new FormulaSyntaxError('Unclosed string');
      out.push({ t: 'str', v, s: src.slice(i, j + 1) }); i = j + 1; continue;
    }
    if (ch === '#') {
      const e = ERRORS.find(x => src.slice(i, i + x.length).toUpperCase() === x);
      if (e) { out.push({ t: 'err', v: e, s: src.slice(i, i + e.length) }); i += e.length; continue; }
      throw new FormulaSyntaxError(`Unknown error literal at ${i}`);
    }
    if (ch === "'") {
      // quoted sheet name
      let j = i + 1, name = '';
      while (j < n) {
        if (src[j] === "'") { if (src[j + 1] === "'") { name += "'"; j += 2; continue; } break; }
        name += src[j++];
      }
      if (src[j + 1] === '[') {
        // DAX style quoted table name: 'Sales Data'[Amount]
        const end = readBracket(src, j + 1);
        out.push({ t: 'struct', st: parseStructInner(name, src.slice(j + 2, end - 1)), s: src.slice(i, end) });
        i = end; continue;
      }
      if (src[j + 1] !== '!') {
        if (src[j] === "'") { out.push({ t: 'name', v: name, s: src.slice(i, j + 1) }); i = j + 1; continue; }
        throw new FormulaSyntaxError('Expected ! after sheet name');
      }
      const r = readRef(src, j + 2, name);
      if (!r) throw new FormulaSyntaxError('Bad reference after sheet name');
      // a sheet name can't hold a colon, so 'Jan 2026:Mar 2026'!A1 is a 3-D reference
      const span = name.indexOf(':');
      if (span > 0 && span < name.length - 1) { r.ref.sheet = name.slice(0, span); r.ref.sheetTo = name.slice(span + 1); }
      out.push({ t: 'ref', ref: r.ref, s: src.slice(i, j + 2 + r.len) }); i = j + 2 + r.len; continue;
    }
    if (ch === '[') {
      const end = readBracket(src, i);
      out.push({ t: 'struct', st: parseStructInner(undefined, src.slice(i + 1, end - 1)), s: src.slice(i, end) });
      i = end; continue;
    }
    if (/[0-9.]/.test(ch)) {
      // could be a row range like 3:5
      const rr = ROWRANGE_RE.exec(src.slice(i));
      if (rr) {
        const r = readRef(src, i);
        if (r) { out.push({ t: 'ref', ref: r.ref, s: src.slice(i, i + r.len) }); i += r.len; continue; }
      }
      const m = NUM_RE.exec(src.slice(i));
      if (m) { out.push({ t: 'num', v: parseFloat(m[0]), s: m[0] }); i += m[0].length; continue; }
    }
    if (ch === '$' || /[A-Za-z_\\]/.test(ch)) {
      // a 3-D reference: Sheet1:Sheet3!A1 (the same cells on every sheet from Sheet1 to Sheet3)
      const d3 = SHEET_SPAN_RE.exec(src.slice(i));
      if (d3) {
        const rf = readRef(src, i + d3[0].length, d3[1]);
        if (rf) { rf.ref.sheetTo = d3[2]; out.push({ t: 'ref', ref: rf.ref, s: src.slice(i, i + d3[0].length + rf.len) }); i += d3[0].length + rf.len; continue; }
      }
      const r = readRef(src, i);
      if (r) { out.push({ t: 'ref', ref: r.ref, s: src.slice(i, i + r.len) }); i += r.len; continue; }
      const m = NAME_RE.exec(src.slice(i));
      if (m) {
        const name = m[0];
        let j = i + name.length;
        if (src[j] === '!') {
          const rf = readRef(src, j + 1, name);
          if (!rf) throw new FormulaSyntaxError('Bad reference after sheet name');
          out.push({ t: 'ref', ref: rf.ref, s: src.slice(i, j + 1 + rf.len) }); i = j + 1 + rf.len; continue;
        }
        if (src[j] === '(') { out.push({ t: 'func', v: name.toUpperCase(), s: src.slice(i, j + 1) }); i = j + 1; continue; }
        if (src[j] === '[') {
          const end = readBracket(src, j);
          out.push({ t: 'struct', st: parseStructInner(name, src.slice(j + 1, end - 1)), s: src.slice(i, end) });
          i = end; continue;
        }
        const up = name.toUpperCase();
        if (up === 'TRUE' || up === 'FALSE') out.push({ t: 'bool', v: up === 'TRUE', s: name });
        else out.push({ t: 'name', v: name, s: name });
        i = j; continue;
      }
    }
    const two = src.slice(i, i + 2);
    if (two === '<=' || two === '>=' || two === '<>' || two === '&&' || two === '||') { out.push({ t: 'op', v: two, s: two }); i += 2; continue; }
    if ('+-*/^&=<>%@'.includes(ch)) { out.push({ t: 'op', v: ch, s: ch }); i++; continue; }
    if (ch === '(' || ch === ')' || ch === ',' || ch === ';' || ch === '{' || ch === '}') {
      out.push({ t: ch, s: ch } as Token); i++; continue;
    }
    throw new FormulaSyntaxError(`Unexpected character "${ch}"`);
  }
  return out;
}

// ── AST ────────────────────────────────────────────────────────────────────

export type Node =
  | { k: 'num'; v: number }
  | { k: 'str'; v: string }
  | { k: 'bool'; v: boolean }
  | { k: 'err'; v: string }
  | { k: 'ref'; ref: RefInfo }
  | { k: 'struct'; st: StructInfo }
  | { k: 'name'; v: string }
  | { k: 'call'; name: string; args: Node[] }
  | { k: 'bin'; op: string; l: Node; r: Node }
  | { k: 'un'; op: string; e: Node; legacy?: boolean }
  | { k: 'pct'; e: Node }
  | { k: 'arr'; rows: Node[][] }
  | { k: 'empty' };

// || and && (and IN) come from DAX, so measures can use them; Excel formulas never produce them.
const BIN_PREC: Record<string, number> = {
  '||': 1,
  '&&': 2,
  '=': 3, '<>': 3, '<': 3, '>': 3, '<=': 3, '>=': 3, IN: 3,
  '&': 4,
  '+': 5, '-': 5,
  '*': 6, '/': 6,
  '^': 7,
};
const PREFIX_PREC = 8;   // Excel: unary minus binds tighter than ^
const PERCENT_PREC = 9;

export function parse(src: string): Node {
  const toks = tokenize(src).filter(t => t.t !== 'ws');
  let p = 0;
  const peek = () => toks[p];
  const next = () => toks[p++];

  function expr(minPrec: number): Node {
    let left = prefix();
    for (;;) {
      const t = peek();
      if (!t) break;
      if (t.t === 'op' && t.v === '%') {
        if (PERCENT_PREC < minPrec) break;
        next(); left = { k: 'pct', e: left }; continue;
      }
      if (t.t === 'name' && t.v.toUpperCase() === 'IN') {
        if (BIN_PREC.IN < minPrec) break;
        next(); left = { k: 'bin', op: 'IN', l: left, r: expr(BIN_PREC.IN + 1) }; continue;
      }
      if (t.t !== 'op') break;
      const prec = BIN_PREC[t.v];
      if (prec === undefined || prec < minPrec) break;
      next();
      // ^ is left-associative in Excel as well
      const right = expr(prec + 1);
      left = { k: 'bin', op: t.v, l: left, r: right };
    }
    return left;
  }

  function prefix(): Node {
    const t = next();
    if (!t) throw new FormulaSyntaxError('Unexpected end of formula');
    switch (t.t) {
      case 'num': return { k: 'num', v: t.v };
      case 'str': return { k: 'str', v: t.v };
      case 'bool': return { k: 'bool', v: t.v };
      case 'err': return { k: 'err', v: t.v };
      case 'ref': return { k: 'ref', ref: t.ref };
      case 'struct': return { k: 'struct', st: t.st };
      case 'name': return { k: 'name', v: t.v };
      case 'op':
        if (t.v === '-' || t.v === '+') return { k: 'un', op: t.v, e: expr(PREFIX_PREC) };
        // @ is implicit intersection: one value from a range, in the formula's own row or column
        // "@(" around a whole formula marks one from an older Excel file (see evaluator's cellEval.legacyAt)
        if (t.v === '@') { const legacy = peek()?.t === '('; return { k: 'un', op: '@', e: expr(PERCENT_PREC + 1), ...(legacy ? { legacy: true } : {}) }; }
        throw new FormulaSyntaxError(`Unexpected operator ${t.v}`);
      case '(': {
        const e = expr(0);
        if (next()?.t !== ')') throw new FormulaSyntaxError('Missing )');
        return e;
      }
      case '{': {
        const rows: Node[][] = [[]];
        for (;;) {
          rows[rows.length - 1].push(expr(0));
          const s = next();
          if (!s) throw new FormulaSyntaxError('Unclosed {');
          if (s.t === '}') break;
          if (s.t === ';') rows.push([]);
          else if (s.t !== ',') throw new FormulaSyntaxError('Bad array literal');
        }
        return { k: 'arr', rows };
      }
      case 'func': {
        const args: Node[] = [];
        if (peek()?.t === ')') { next(); return { k: 'call', name: t.v, args }; }
        for (;;) {
          const pk = peek();
          if (pk && (pk.t === ',' || pk.t === ')')) args.push({ k: 'empty' });
          else args.push(expr(0));
          const s = next();
          if (!s) throw new FormulaSyntaxError(`Missing ) for ${t.v}`);
          if (s.t === ')') break;
          if (s.t !== ',' && s.t !== ';') throw new FormulaSyntaxError(`Unexpected ${s.s} in ${t.v}()`);
        }
        let call: Node = { k: 'call', name: t.v.replace(/^_XLFN\./, ''), args };
        // immediately invoked LAMBDA: =LAMBDA(x, x*2)(5)
        while (call.k === 'call' && (call.name === 'LAMBDA' || call.name === '#INVOKE') && peek()?.t === '(') {
          next();
          const more: Node[] = [];
          if (peek()?.t === ')') next();
          else for (;;) {
            more.push(expr(0));
            const s = next();
            if (!s) throw new FormulaSyntaxError('Missing ) for LAMBDA call');
            if (s.t === ')') break;
            if (s.t !== ',' && s.t !== ';') throw new FormulaSyntaxError(`Unexpected ${s.s} in LAMBDA call`);
          }
          call = { k: 'call', name: '#INVOKE', args: [call, ...more] };
        }
        return call;
      }
      default:
        throw new FormulaSyntaxError(`Unexpected "${t.s}"`);
    }
  }

  const ast = expr(0);
  if (p < toks.length) throw new FormulaSyntaxError(`Unexpected "${toks[p].s}"`);
  return ast;
}

// ── Reference serialisation / rewriting ───────────────────────────────────

function partToString(p: RefPart, kind: 'cell' | 'col' | 'row'): string {
  const col = p.col !== undefined ? (p.colAbs ? '$' : '') + colToLetters(p.col) : '';
  const row = p.row !== undefined ? (p.rowAbs ? '$' : '') + (p.row + 1) : '';
  if (kind === 'col') return col;
  if (kind === 'row') return row;
  return col + row;
}

export function refToString(ref: RefInfo): string {
  const kind = ref.a.row === undefined ? 'col' : ref.a.col === undefined ? 'row' : 'cell';
  let s = partToString(ref.a, kind);
  if (ref.b) s += ':' + partToString(ref.b, kind);
  else if (ref.spill) s += '#';
  if (ref.sheet !== undefined && ref.sheetTo !== undefined) {
    const span = `${ref.sheet}:${ref.sheetTo}`;
    return `${quoteSheetName(ref.sheet) === ref.sheet && quoteSheetName(ref.sheetTo) === ref.sheetTo ? span : `'${span.replace(/'/g, "''")}'`}!${s}`;
  }
  return ref.sheet !== undefined ? `${quoteSheetName(ref.sheet)}!${s}` : s;
}

/**
 * Rewrites every reference token in a formula. `fn` receives each ref and
 * returns a replacement ref, or null to turn it into #REF!.
 */
export function mapRefs(formula: string, fn: (ref: RefInfo) => RefInfo | null, structFn?: (st: StructInfo, s: string) => string): string {
  if (!formula.startsWith('=')) return formula;
  let toks: Token[];
  try { toks = tokenize(formula.slice(1)); } catch { return formula; }
  let out = '=';
  for (const t of toks) {
    if (t.t === 'ref') {
      const r = fn(t.ref);
      out += r ? refToString(r) : '#REF!';
    } else if (t.t === 'struct' && structFn) {
      out += structFn(t.st, t.s);
    } else out += t.s;
  }
  return out;
}

/** Shift relative references by (dr, dc) — used for fill and copy/paste. */
export function shiftFormula(formula: string, dr: number, dc: number): string {
  if (dr === 0 && dc === 0) return formula;
  return mapRefs(formula, ref => {
    const mv = (p: RefPart): RefPart | null => {
      const q = { ...p };
      if (q.row !== undefined && !q.rowAbs) q.row += dr;
      if (q.col !== undefined && !q.colAbs) q.col += dc;
      if ((q.row !== undefined && q.row < 0) || (q.col !== undefined && q.col < 0)) return null;
      return q;
    };
    const a = mv(ref.a);
    const b = ref.b ? mv(ref.b) : undefined;
    if (!a || b === null) return null;
    return { ...ref, a, b };
  });
}

export const isFormula = (v: unknown): boolean => typeof v === 'string' && v.length > 1 && v[0] === '=';

const escCol = (n: string) => n.replace(/[[\]#'@]/g, "'$&");

export function structToString(st: StructInfo): string {
  const t = st.table ?? '';
  const spec = st.spec === 'all' ? '[#All]' : st.spec === 'headers' ? '[#Headers]' : st.spec === 'totals' ? '[#Totals]' : '';
  const cols = st.cols ? (st.cols[1] ? `[${escCol(st.cols[0])}]:[${escCol(st.cols[1])}]` : `[${escCol(st.cols[0])}]`) : '';
  if (st.thisRow) {
    if (!st.cols) return `${t}[@]`;
    if (st.cols[1]) return `${t}[@${cols}]`;
    const simple = /^[A-Za-z0-9_ ]+$/.test(st.cols[0]) && !st.cols[0].includes(' ');
    return simple ? `${t}[@${st.cols[0]}]` : `${t}[@[${escCol(st.cols[0])}]]`;
  }
  if (!spec) {
    if (!st.cols) return `${t}[]`;
    if (!st.cols[1]) return `${t}[${escCol(st.cols[0])}]`;
    return `${t}[${cols}]`;
  }
  return `${t}[${[spec, cols].filter(Boolean).join(',')}]`;
}
