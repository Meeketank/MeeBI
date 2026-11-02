/**
 * Macros run on the page itself, so `while (true) {}` would freeze the tab and lose unsaved work.
 * guardLoops() adds a check to the condition of every while / do-while / for(;;) loop; the check
 * stops the macro once it has run longer than the time limit. Text in strings and comments is
 * left alone.
 */

export const GUARD = '__meebiLoop';
export const MACRO_TIME_LIMIT_MS = 30_000;

/** Index just past the bracket that closes the one at `open`, skipping strings and comments. */
function closing(code: string, open: number): number {
  let depth = 0;
  for (let i = open; i < code.length; i++) {
    const ch = code[i];
    const skip = skipQuoted(code, i);
    if (skip > i) { i = skip - 1; continue; }
    if (ch === '(') depth++;
    else if (ch === ')') { depth--; if (depth === 0) return i + 1; }
  }
  return -1;
}

/** When a string, template or comment starts at i, the index just after it; otherwise i. */
function skipQuoted(code: string, i: number): number {
  const ch = code[i], next = code[i + 1];
  if (ch === '/' && next === '/') { const e = code.indexOf('\n', i); return e < 0 ? code.length : e; }
  if (ch === '/' && next === '*') { const e = code.indexOf('*/', i + 2); return e < 0 ? code.length : e + 2; }
  if (ch === '"' || ch === "'" || ch === '`') {
    for (let j = i + 1; j < code.length; j++) {
      if (code[j] === '\\') { j++; continue; }
      if (code[j] === ch) return j + 1;
    }
    return code.length;
  }
  return i;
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

export function guardLoops(code: string): string {
  let out = '';
  let i = 0;
  while (i < code.length) {
    const skip = skipQuoted(code, i);
    if (skip > i) { out += code.slice(i, skip); i = skip; continue; }
    const m = /^(while|for)\s*\(/.exec(code.slice(i, i + 12));
    const before = i ? code[i - 1] : ' ';
    if (m && !/[\w$.]/.test(before)) {
      const open = i + m[0].length - 1, end = closing(code, open);
      if (end < 0) { out += code.slice(i); break; }
      const head = code.slice(open + 1, end - 1);
      if (m[1] === 'while') {
        out += `while (${GUARD}() && (${guardLoops(head)}))`;
      } else {
        const parts = headParts(head);
        // for…of and for…in walk a finished list; only for(;;) can run forever
        out += parts ? `for (${guardLoops(parts[0])}; ${GUARD}() && (${parts[1].trim() ? guardLoops(parts[1]) : 'true'}); ${guardLoops(parts[2])})` : `for (${guardLoops(head)})`;
      }
      i = end;
      continue;
    }
    out += code[i++];
  }
  return out;
}

/** The check the guarded loops call: true until the macro has run too long. */
export function loopGuard(limitMs = MACRO_TIME_LIMIT_MS, now: () => number = () => performance.now()): () => true {
  const start = now();
  let n = 0;
  return () => {
    if ((++n & 1023) === 0 && now() - start > limitMs) {
      throw new Error(`Macro stopped: it ran for more than ${Math.round(limitMs / 1000)} seconds, which usually means a loop that never ends. Nothing after that point was run; Undo puts back what it changed.`);
    }
    return true;
  };
}
