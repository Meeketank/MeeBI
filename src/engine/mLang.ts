// The Power Query M language: tokens and the syntax tree. M is the language
// Excel's and Power BI's Power Query write for every query, so a query typed
// or pasted into the Advanced Editor is read here and run by mEval.ts.

export type TokKind = 'id' | 'qid' | 'num' | 'text' | 'kw' | 'op' | 'eof';
export interface Tok { k: TokKind; v: string; pos: number; end: number }

/** A mistake in how the M is written, with where it is. */
export class MSyntaxError extends Error {
  constructor(message: string, public pos: number, public line: number, public col: number) { super(message); this.name = 'MSyntaxError'; }
}

const KEYWORDS = new Set(['and', 'as', 'each', 'else', 'error', 'false', 'if', 'in', 'is', 'let', 'meta', 'not', 'null', 'or', 'otherwise', 'section', 'shared', 'then', 'true', 'try', 'type', 'catch']);
const OPS = ['...', '..', '=>', '<=', '>=', '<>', '??', '=', '<', '>', '+', '-', '*', '/', '&', '(', ')', '[', ']', '{', '}', ',', ';', '?', '@', '!'];

export function lineCol(src: string, pos: number): { line: number; col: number } {
  const before = src.slice(0, pos).split('\n');
  return { line: before.length, col: before[before.length - 1].length + 1 };
}

function fail(src: string, pos: number, msg: string): never {
  const { line, col } = lineCol(src, pos);
  throw new MSyntaxError(`${msg} (line ${line}, column ${col})`, pos, line, col);
}

/** M text escapes: #(lf), #(cr), #(tab), #(#), #(000D) and "" for a quote. */
function unescapeText(body: string): string {
  return body.replace(/""/g, '"').replace(/#\(([^)]*)\)/g, (m, inner: string) => {
    const out = inner.split(',').map(x => {
      const k = x.trim().toLowerCase();
      if (k === 'lf') return '\n';
      if (k === 'cr') return '\r';
      if (k === 'tab') return '\t';
      if (k === '#') return '#';
      return /^[0-9a-f]{4}$|^[0-9a-f]{8}$/.test(k) ? String.fromCodePoint(parseInt(k, 16)) : null;
    });
    return out.every(c => c !== null) ? out.join('') : m;
  });
}

const ID_START = /[\p{L}_]/u;
const ID_PART = /[\p{L}\p{N}_]/u;

export function tokenize(src: string): Tok[] {
  const toks: Tok[] = [];
  let i = 0;
  const n = src.length;
  while (i < n) {
    const c = src[i];
    if (/\s/.test(c) || c === '﻿') { i++; continue; }
    if (c === '/' && src[i + 1] === '/') { while (i < n && src[i] !== '\n') i++; continue; }
    if (c === '/' && src[i + 1] === '*') { const e = src.indexOf('*/', i + 2); if (e < 0) fail(src, i, 'A /* comment is never closed'); i = e + 2; continue; }
    const start = i;
    if (c === '"' || (c === '#' && src[i + 1] === '"')) {
      const quoted = c === '#';
      let j = quoted ? i + 2 : i + 1, body = '';
      for (;;) {
        if (j >= n) fail(src, start, 'A text in quotes is never closed');
        if (src[j] === '"') { if (src[j + 1] === '"') { body += '""'; j += 2; continue; } break; }
        body += src[j++];
      }
      toks.push({ k: quoted ? 'qid' : 'text', v: unescapeText(body), pos: start, end: j + 1 });
      i = j + 1;
      continue;
    }
    if (c === '#' && /[a-z]/i.test(src[i + 1] ?? '')) {
      let j = i + 1;
      while (j < n && /[a-z]/i.test(src[j])) j++;
      toks.push({ k: 'id', v: src.slice(i, j), pos: start, end: j });
      i = j;
      continue;
    }
    if (/[0-9]/.test(c) || (c === '.' && /[0-9]/.test(src[i + 1] ?? ''))) {
      const m = /^0[xX][0-9a-fA-F]+/.exec(src.slice(i)) ?? /^(\d+(\.\d+)?|\.\d+)([eE][+-]?\d+)?/.exec(src.slice(i))!;
      toks.push({ k: 'num', v: m[0], pos: start, end: i + m[0].length });
      i += m[0].length;
      continue;
    }
    if (ID_START.test(c)) {
      let j = i + 1;
      for (;;) {
        while (j < n && ID_PART.test(src[j])) j++;
        // dotted names such as Table.SelectRows are one identifier
        if (src[j] === '.' && j + 1 < n && ID_START.test(src[j + 1])) { j++; continue; }
        break;
      }
      const v = src.slice(i, j);
      toks.push({ k: KEYWORDS.has(v) ? 'kw' : 'id', v, pos: start, end: j });
      i = j;
      continue;
    }
    const op = OPS.find(o => src.startsWith(o, i));
    if (!op) fail(src, i, `The character ${JSON.stringify(c)} is not part of M`);
    toks.push({ k: 'op', v: op, pos: start, end: i + op.length });
    i += op.length;
  }
  toks.push({ k: 'eof', v: '', pos: n, end: n });
  return toks;
}

// ── Syntax tree ───────────────────────────────────────────────────────────

export interface TypeSpec { name: string; nullable?: boolean; columns?: { name: string; type: TypeSpec }[]; item?: TypeSpec }
export interface Param { name: string; optional: boolean; type?: TypeSpec }
export interface Binding { name: string; e: Node; s: number; en: number }
export type ListItem = Node | { range: [Node, Node] };

type N<T> = T & { s: number; en: number };
export type Node =
  | N<{ t: 'lit'; v: null | number | string | boolean }>
  | N<{ t: 'id'; name: string }>
  | N<{ t: 'let'; binds: Binding[]; body: Node }>
  | N<{ t: 'if'; c: Node; a: Node; b: Node }>
  | N<{ t: 'fn'; params: Param[]; body: Node; each?: boolean }>
  | N<{ t: 'try'; e: Node; otherwise?: Node; catchFn?: Node }>
  | N<{ t: 'error'; e: Node }>
  | N<{ t: 'bin'; op: string; a: Node; b: Node }>
  | N<{ t: 'un'; op: string; e: Node }>
  | N<{ t: 'list'; items: ListItem[] }>
  | N<{ t: 'rec'; fields: { name: string; e: Node }[] }>
  | N<{ t: 'field'; e: Node | null; name: string; opt: boolean }>
  | N<{ t: 'proj'; e: Node | null; names: string[]; opt: boolean }>
  | N<{ t: 'item'; e: Node; key: Node; opt: boolean }>
  | N<{ t: 'call'; f: Node; args: Node[] }>
  | N<{ t: 'type'; ty: TypeSpec }>
  | N<{ t: 'is' | 'as'; e: Node; ty: TypeSpec }>
  | N<{ t: 'notimpl' }>;

const PRIMITIVE_TYPES = new Set(['any', 'anynonnull', 'binary', 'date', 'datetime', 'datetimezone', 'duration', 'function', 'list', 'logical', 'none', 'null', 'number', 'record', 'table', 'text', 'time', 'type']);

export function parseM(src: string): Node {
  const toks = tokenize(src);
  let p = 0;
  const peek = (o = 0) => toks[Math.min(p + o, toks.length - 1)];
  const next = () => toks[p++];
  const isOp = (v: string, o = 0) => peek(o).k === 'op' && peek(o).v === v;
  const isKw = (v: string, o = 0) => peek(o).k === 'kw' && peek(o).v === v;
  const describe = (t: Tok) => (t.k === 'eof' ? 'the end of the code' : t.k === 'text' ? `"${t.v}"` : t.k === 'qid' ? `#"${t.v}"` : `'${t.v}'`);
  const expectOp = (v: string, what?: string): Tok => {
    if (!isOp(v)) fail(src, peek().pos, `Expected '${v}'${what ? ` ${what}` : ''} but found ${describe(peek())}`);
    return next();
  };
  const expectKw = (v: string, what?: string): Tok => {
    if (!isKw(v)) fail(src, peek().pos, `Expected '${v}'${what ? ` ${what}` : ''} but found ${describe(peek())}`);
    return next();
  };
  const prevEnd = () => toks[p - 1]?.end ?? 0;
  const mk = <T extends object>(start: number, node: T): T & { s: number; en: number } => ({ ...node, s: start, en: prevEnd() });

  const name = (what: string): string => {
    const t = peek();
    if (t.k === 'id' || t.k === 'qid' || t.k === 'kw') { p++; return t.v; }
    fail(src, t.pos, `Expected ${what} but found ${describe(t)}`);
  };

  /** A field name inside [ ]: a quoted name, or everything up to ] = or , (names may hold spaces). */
  const fieldName = (): string => {
    const t = peek();
    if (t.k === 'qid') { p++; return t.v; }
    if (t.k === 'eof' || (t.k === 'op' && (t.v === ']' || t.v === ','))) fail(src, t.pos, 'Expected a field name');
    let j = t.pos;
    while (j < src.length && !']=,'.includes(src[j])) {
      if (src[j] === '"') fail(src, j, 'A field name can\'t hold a quote; write it as #"name"');
      j++;
    }
    const nm = src.slice(t.pos, j).trim();
    while (peek().k !== 'eof' && peek().pos < j) p++;
    return nm;
  };

  function typeSpec(): TypeSpec {
    const t = peek();
    if (t.k === 'id' && t.v === 'nullable') { p++; return { ...typeSpec(), nullable: true }; }
    if (t.k === 'kw' && (t.v === 'null' || t.v === 'type')) { p++; return { name: t.v }; }
    if (isOp('[')) return { name: 'record', columns: recordType() };
    if (isOp('{')) { p++; const item = typeSpec(); expectOp('}'); return { name: 'list', item }; }
    if (t.k === 'id') {
      p++;
      if (t.v === 'table' && isOp('[')) return { name: 'table', columns: recordType() };
      if (t.v === 'function' && isOp('(')) { // function (x as number) as text: skip the signature
        let depth = 0;
        do { if (isOp('(')) depth++; if (isOp(')')) depth--; p++; } while (depth > 0 && peek().k !== 'eof');
        if (isKw('as')) { p++; typeSpec(); }
        return { name: 'function' };
      }
      return { name: t.v };
    }
    fail(src, t.pos, `Expected a type but found ${describe(t)}`);
  }
  function recordType(): { name: string; type: TypeSpec }[] {
    expectOp('[');
    const cols: { name: string; type: TypeSpec }[] = [];
    while (!isOp(']')) {
      if (isOp('...')) { p++; continue; }
      if (peek().k === 'id' && peek().v === 'optional' && !isOp('=', 1) && !isOp(',', 1) && !isOp(']', 1)) p++;
      const nm = fieldName();
      let ty: TypeSpec = { name: 'any' };
      if (isOp('=')) { p++; ty = typeSpec(); }
      cols.push({ name: nm, type: ty });
      if (!isOp(']')) expectOp(',', 'between the fields of a record type');
    }
    p++;
    return cols;
  }

  function expr(): Node {
    const t = peek();
    const start = t.pos;
    if (isKw('let')) {
      p++;
      const binds: Binding[] = [];
      for (;;) {
        const bs = peek().pos;
        const nm = name('a step name');
        expectOp('=', `after the step name ${nm}`);
        const e = expr();
        binds.push({ name: nm, e, s: bs, en: prevEnd() });
        if (isOp(',')) { p++; if (isKw('in')) break; continue; }
        break;
      }
      expectKw('in', 'after the last step (is a comma missing between two steps?)');
      return mk(start, { t: 'let', binds, body: expr() });
    }
    if (isKw('if')) {
      p++;
      const c = expr();
      expectKw('then', 'after the condition of if');
      const a = expr();
      expectKw('else', 'in if … then … else');
      return mk(start, { t: 'if', c, a, b: expr() });
    }
    if (isKw('each')) { p++; const body = expr(); return mk(start, { t: 'fn', params: [{ name: '_', optional: false }], body, each: true }); }
    if (isKw('try')) {
      p++;
      const e = expr();
      if (isKw('otherwise')) { p++; return mk(start, { t: 'try', e, otherwise: expr() }); }
      if (isKw('catch')) { p++; return mk(start, { t: 'try', e, catchFn: expr() }); }
      return mk(start, { t: 'try', e });
    }
    if (isKw('error')) { p++; return mk(start, { t: 'error', e: expr() }); }
    if (isOp('(')) { const f = tryFunction(); if (f) return f; }
    return coalesce();
  }

  function tryFunction(): Node | null {
    const save = p;
    const start = peek().pos;
    p++;
    const params: Param[] = [];
    const ok = (() => {
      if (isOp(')')) { p++; } else {
        for (;;) {
          let optional = false;
          if (peek().k === 'id' && peek().v === 'optional' && (peek(1).k === 'id' || peek(1).k === 'qid')) { optional = true; p++; }
          const t = peek();
          if (t.k !== 'id' && t.k !== 'qid') return false;
          p++;
          let type: TypeSpec | undefined;
          if (isKw('as')) { p++; try { type = typeSpec(); } catch { return false; } }
          params.push({ name: t.v, optional, type });
          if (isOp(',')) { p++; continue; }
          if (isOp(')')) { p++; break; }
          return false;
        }
      }
      if (isKw('as')) { p++; try { typeSpec(); } catch { return false; } }
      return isOp('=>');
    })();
    if (!ok) { p = save; return null; }
    p++;
    const body = expr();
    return mk(start, { t: 'fn' as const, params, body });
  }

  const binary = (nextLevel: () => Node, ops: string[], kw = false) => (): Node => {
    const start = peek().pos;
    let a = nextLevel();
    while (kw ? ops.some(o => isKw(o)) : ops.some(o => isOp(o))) {
      const op = next().v;
      const b = nextLevel();
      a = mk(start, { t: 'bin', op, a, b });
    }
    return a;
  };

  function isAs(): Node {
    const start = peek().pos;
    let e = equality();
    while (isKw('as') || isKw('is')) {
      const op = next().v as 'as' | 'is';
      const ty = typeSpec();
      e = mk(start, { t: op, e, ty });
    }
    return e;
  }

  function unary(): Node {
    const start = peek().pos;
    if (isOp('-') || isOp('+')) { const op = next().v; return mk(start, { t: 'un', op, e: unary() }); }
    if (isKw('not')) { p++; return mk(start, { t: 'un', op: 'not', e: unary() }); }
    if (isKw('type')) { p++; return mk(start, { t: 'type', ty: typeSpec() }); }
    const e = postfix();
    if (isKw('meta')) { p++; unary(); }
    return e;
  }

  function postfix(): Node {
    const start = peek().pos;
    let e = primary();
    for (;;) {
      if (isOp('(')) {
        p++;
        const args: Node[] = [];
        while (!isOp(')')) {
          args.push(expr());
          if (!isOp(')')) expectOp(',', 'between arguments');
        }
        p++;
        e = mk(start, { t: 'call', f: e, args });
      } else if (isOp('{')) {
        p++;
        const key = expr();
        expectOp('}', 'after the row number or row match');
        const opt = isOp('?') ? (p++, true) : false;
        e = mk(start, { t: 'item', e, key, opt });
      } else if (isOp('[')) {
        p++;
        if (isOp('[')) {
          const names = projection();
          const opt = isOp('?') ? (p++, true) : false;
          e = mk(start, { t: 'proj', e, names, opt });
        } else {
          const nm = fieldName();
          expectOp(']', `after the field name ${nm}`);
          const opt = isOp('?') ? (p++, true) : false;
          e = mk(start, { t: 'field', e, name: nm, opt });
        }
      } else break;
    }
    return e;
  }

  /** [[a], [b]] after the first [ */
  function projection(): string[] {
    const names: string[] = [];
    while (!isOp(']')) {
      expectOp('[');
      names.push(fieldName());
      expectOp(']');
      if (!isOp(']')) expectOp(',');
    }
    p++;
    return names;
  }

  function primary(): Node {
    const t = peek();
    const start = t.pos;
    if (t.k === 'num') { p++; return mk(start, { t: 'lit', v: /^0x/i.test(t.v) ? parseInt(t.v, 16) : Number(t.v) }); }
    if (t.k === 'text') { p++; return mk(start, { t: 'lit', v: t.v }); }
    if (t.k === 'kw' && (t.v === 'true' || t.v === 'false')) { p++; return mk(start, { t: 'lit', v: t.v === 'true' }); }
    if (t.k === 'kw' && t.v === 'null') { p++; return mk(start, { t: 'lit', v: null }); }
    if (t.k === 'id' || t.k === 'qid') { p++; return mk(start, { t: 'id', name: t.v }); }
    if (isOp('@')) { p++; const nm = name('a name after @'); return mk(start, { t: 'id', name: nm }); }
    if (isOp('...')) { p++; return mk(start, { t: 'notimpl' }); }
    if (isOp('(')) {
      p++;
      const e = expr();
      expectOp(')', 'to close the bracket');
      return e;
    }
    if (isOp('{')) {
      p++;
      const items: ListItem[] = [];
      while (!isOp('}')) {
        const a = expr();
        if (isOp('..')) { p++; items.push({ range: [a, expr()] }); } else items.push(a);
        if (!isOp('}')) expectOp(',', 'between list items');
      }
      p++;
      return mk(start, { t: 'list', items });
    }
    if (isOp('[')) {
      p++;
      if (isOp(']')) { p++; return mk(start, { t: 'rec', fields: [] }); }
      if (isOp('[')) {
        const names = projection();
        const opt = isOp('?') ? (p++, true) : false;
        return mk(start, { t: 'proj', e: null, names, opt });
      }
      const first = fieldName();
      if (isOp(']')) {
        p++;
        const opt = isOp('?') ? (p++, true) : false;
        return mk(start, { t: 'field', e: null, name: first, opt });
      }
      const fields: { name: string; e: Node }[] = [];
      let nm = first;
      for (;;) {
        expectOp('=', `after the field name ${nm}`);
        fields.push({ name: nm, e: expr() });
        if (isOp(']')) { p++; break; }
        expectOp(',', 'between the fields of a record');
        if (isOp(']')) { p++; break; }
        nm = fieldName();
      }
      return mk(start, { t: 'rec', fields });
    }
    if (t.k === 'kw' && t.v === 'section') fail(src, t.pos, 'A section document is not supported; paste the query itself (the let … in part)');
    fail(src, t.pos, `Expected a value but found ${describe(t)}`);
  }

  const multiplicative = binary(unary, ['*', '/']);
  const additive = binary(multiplicative, ['+', '-', '&']);
  const relational = binary(additive, ['<', '>', '<=', '>=']);
  const equality = binary(relational, ['=', '<>']);
  const and = binary(isAs, ['and'], true);
  const or = binary(and, ['or'], true);
  const coalesce = binary(or, ['??']);

  const root = expr();
  if (peek().k !== 'eof') fail(src, peek().pos, `Unexpected ${describe(peek())} after the end of the expression (is a comma or bracket missing?)`);
  return root;
}

export const isPrimitiveType = (n: string) => PRIMITIVE_TYPES.has(n);
