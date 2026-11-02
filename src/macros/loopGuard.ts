/**
 * Macros run on the page itself, so `while (true) {}` would freeze the tab and lose unsaved work.
 * guardLoops() adds a check to every while / do-while / for(;;) loop and to the list a for…of walks
 * (a generator can go on for ever); the check stops the macro once it has run longer than the time
 * limit. Strings, comments and regular expressions are left exactly as they are, and the code inside
 * a template's ${…} is guarded like any other code.
 */

export const GUARD = '__meebiLoop';
export const MACRO_TIME_LIMIT_MS = 30_000;

/** Words after which a `/` starts a regular expression rather than dividing. */
const BEFORE_REGEX = new Set(['return', 'typeof', 'instanceof', 'in', 'of', 'new', 'delete', 'void', 'throw', 'case', 'do', 'else', 'yield', 'await']);

/** Does a `/` at i start a regular expression? Looks back to the last thing that isn't space or a comment. */
function regexStarts(code: string, i: number): boolean {
  let j = i - 1;
  while (j >= 0) {
    if (/\s/.test(code[j])) { j--; continue; }
    // a block comment just before
    if (code[j] === '/' && code[j - 1] === '*') { const s = code.lastIndexOf('/*', j - 2); if (s < 0) break; j = s - 1; continue; }
    break;
  }
  if (j < 0) return true;
  const ch = code[j];
  if (/[\w$]/.test(ch)) {
    let k = j;
    while (k > 0 && /[\w$]/.test(code[k - 1])) k--;
    return BEFORE_REGEX.has(code.slice(k, j + 1));
  }
  // after a value (a closing bracket, a string, ++/--) it divides; after an operator or opening bracket it is a regex
  if (ch === ')' || ch === ']' || ch === '}' || ch === '"' || ch === "'" || ch === '`') return false;
  if ((ch === '+' || ch === '-') && code[j - 1] === ch) return false;
  return true;
}

/** Index just after a regular expression literal starting at i (with its flags). */
function regexEnd(code: string, i: number): number {
  let inClass = false;
  for (let j = i + 1; j < code.length; j++) {
    const ch = code[j];
    if (ch === '\\') { j++; continue; }
    if (ch === '\n') return j;               // not a regex after all: stop at the line end
    if (inClass) { if (ch === ']') inClass = false; continue; }
    if (ch === '[') { inClass = true; continue; }
    if (ch === '/') { let k = j + 1; while (k < code.length && /[a-z]/i.test(code[k])) k++; return k; }
  }
  return code.length;
}

/** Index just after the `}` closing a template's `${` at i (the `$`), skipping nested code properly. */
function templateExprEnd(code: string, i: number): number {
  let depth = 0;
  for (let j = i + 1; j < code.length; j++) {
    const skip = skipQuoted(code, j);
    if (skip > j) { j = skip - 1; continue; }
    if (code[j] === '{') depth++;
    else if (code[j] === '}') { depth--; if (depth === 0) return j + 1; }
  }
  return code.length;
}

/** Index just after a template literal starting at i (the backtick). */
function templateEnd(code: string, i: number): number {
  for (let j = i + 1; j < code.length; j++) {
    if (code[j] === '\\') { j++; continue; }
    if (code[j] === '`') return j + 1;
    if (code[j] === '$' && code[j + 1] === '{') j = templateExprEnd(code, j) - 1;
  }
  return code.length;
}

/** When a string, template, comment or regular expression starts at i, the index just after it; otherwise i. */
function skipQuoted(code: string, i: number): number {
  const ch = code[i], next = code[i + 1];
  if (ch === '/' && next === '/') { const e = code.indexOf('\n', i); return e < 0 ? code.length : e; }
  if (ch === '/' && next === '*') { const e = code.indexOf('*/', i + 2); return e < 0 ? code.length : e + 2; }
  if (ch === '/' && regexStarts(code, i)) return regexEnd(code, i);
  if (ch === '`') return templateEnd(code, i);
  if (ch === '"' || ch === "'") {
    for (let j = i + 1; j < code.length; j++) {
      if (code[j] === '\\') { j++; continue; }
      if (code[j] === ch) return j + 1;
    }
    return code.length;
  }
  return i;
}

/** Index just past the bracket that closes the one at `open`, skipping strings, comments and regexes. */
function closing(code: string, open: number): number {
  let depth = 0;
  for (let i = open; i < code.length; i++) {
    const skip = skipQuoted(code, i);
    if (skip > i) { i = skip - 1; continue; }
    const ch = code[i];
    if (ch === '(') depth++;
    else if (ch === ')') { depth--; if (depth === 0) return i + 1; }
  }
  return -1;
}

/** Splits a for(...) head at its top-level semicolons. */
function headParts(head: string): string[] | null {
  const parts: string[] = []; let depth = 0, from = 0;
  for (let i = 0; i < head.length; i++) {
    const skip = skipQuoted(head, i);
    if (skip > i) { i = skip - 1; continue; }
    const ch = head[i];
    if ('([{'.includes(ch)) depth++;
    else if (')]}'.includes(ch)) depth--;
    else if (ch === ';' && depth === 0) { parts.push(head.slice(from, i)); from = i + 1; }
  }
  parts.push(head.slice(from));
  return parts.length === 3 ? parts : null;
}

/** Where the top-level ` of ` of a for…of head is (the start of "of"), or -1. */
function ofAt(head: string): number {
  let depth = 0;
  for (let i = 0; i < head.length; i++) {
    const skip = skipQuoted(head, i);
    if (skip > i) { i = skip - 1; continue; }
    const ch = head[i];
    if ('([{'.includes(ch)) depth++;
    else if (')]}'.includes(ch)) depth--;
    else if (depth === 0 && head.startsWith('of', i) && !/[\w$]/.test(head[i - 1] ?? ' ') && !/[\w$]/.test(head[i + 2] ?? ' ') && i > 0) return i;
  }
  return -1;
}

/** `while`, `for` or `for await`, then any spaces or comments, then the opening bracket. */
const LOOP = /(while|for)((?:\s|\/\*[\s\S]*?\*\/|\/\/[^\n]*\n)*)(await(?:\s|\/\*[\s\S]*?\*\/)*)?\(/y;

export function guardLoops(code: string): string {
  let out = '';
  let i = 0;
  while (i < code.length) {
    if (code[i] === '`') {
      // a template's text stays as it is; the code in its ${…} parts is guarded too
      const end = templateEnd(code, i);
      let j = i + 1;
      out += '`';
      while (j < end) {
        if (code[j] === '\\') { out += code.slice(j, j + 2); j += 2; continue; }
        if (code[j] === '$' && code[j + 1] === '{') { const e = templateExprEnd(code, j); out += '${' + guardLoops(code.slice(j + 2, e - 1)) + '}'; j = e; continue; }
        out += code[j++];
      }
      i = end;
      continue;
    }
    const skip = skipQuoted(code, i);
    if (skip > i) { out += code.slice(i, skip); i = skip; continue; }
    LOOP.lastIndex = i;
    const m = /[\w$.]/.test(i ? code[i - 1] : ' ') ? null : LOOP.exec(code);
    if (m) {
      const open = i + m[0].length - 1, end = closing(code, open);
      if (end < 0) { out += code.slice(i); break; }
      const head = code.slice(open + 1, end - 1);
      if (m[1] === 'while') {
        out += `while (${GUARD}() && (${guardLoops(head)}))`;
      } else {
        const parts = headParts(head);
        const of = parts ? -1 : ofAt(head);
        const kw = `for${m[3] ? ' await' : ''}`;
        if (parts) out += `${kw} (${guardLoops(parts[0])}; ${GUARD}() && (${parts[1].trim() ? guardLoops(parts[1]) : 'true'}); ${guardLoops(parts[2])})`;
        // for…of walks what it is given, which a generator can make endless: each item is checked
        else if (of >= 0) out += `${kw} (${guardLoops(head.slice(0, of))}of ${GUARD}.${m[3] ? 'ofAsync' : 'of'}(${guardLoops(head.slice(of + 2))}))`;
        else out += `${kw} (${guardLoops(head)})`;   // for…in: the keys of an object, always finite
      }
      i = end;
      continue;
    }
    out += code[i++];
  }
  return out;
}

export interface Guard { (): true; of<T>(items: Iterable<T>): Iterable<T>; ofAsync<T>(items: AsyncIterable<T> | Iterable<T>): AsyncIterable<T> }

/** The check the guarded loops call: true until the macro has run too long. */
export function loopGuard(limitMs = MACRO_TIME_LIMIT_MS, now: () => number = () => performance.now()): Guard {
  const start = now();
  let n = 0;
  const check = (() => {
    if ((++n & 1023) === 0 && now() - start > limitMs) {
      throw new Error(`Macro stopped: it ran for more than ${Math.round(limitMs / 1000)} seconds, which usually means a loop that never ends. Nothing after that point was run; Undo puts back what it changed.`);
    }
    return true;
  }) as Guard;
  check.of = function* <T>(items: Iterable<T>) { for (const x of items) { check(); yield x; } };
  check.ofAsync = async function* <T>(items: AsyncIterable<T> | Iterable<T>) { for await (const x of items as AsyncIterable<T>) { check(); yield x; } };
  return check;
}
