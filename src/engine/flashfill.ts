// Flash Fill: learn a string transformation from a few examples and apply it
// to the remaining rows. A program is a sequence of pieces, each either a
// literal or a word taken from one of the source columns (with a case change or
// just its first letter).

export type CaseMode = 'same' | 'upper' | 'lower' | 'proper';
export type Piece =
  | { kind: 'lit'; text: string }
  | { kind: 'word'; col: number; idx: number; fromEnd: boolean; mode: CaseMode; initial: boolean; rest?: boolean };

const WORD_RE = /[A-Za-z0-9À-ɏ]+/g;

export function words(s: string): string[] { return s.match(WORD_RE) ?? []; }

const applyCase = (w: string, m: CaseMode) =>
  m === 'upper' ? w.toUpperCase() : m === 'lower' ? w.toLowerCase() : m === 'proper' ? w.charAt(0).toUpperCase() + w.slice(1).toLowerCase() : w;

function pieceText(p: Piece, sources: string[]): string | null {
  if (p.kind === 'lit') return p.text;
  const ws = words(sources[p.col] ?? '');
  const i = p.fromEnd ? ws.length - 1 - p.idx : p.idx;
  if (i < 0 || i >= ws.length) return null;
  if (p.rest) {
    // the remainder of the source text from this word on
    const src = sources[p.col];
    let pos = 0;
    for (let k = 0; k < i; k++) pos = src.indexOf(ws[k], pos) + ws[k].length;
    return applyCase(src.slice(src.indexOf(ws[i], pos)), p.mode);
  }
  const w = applyCase(ws[i], p.mode);
  return p.initial ? w.charAt(0) : w;
}

export function runProgram(prog: Piece[], sources: string[]): string | null {
  let out = '';
  for (const p of prog) { const t = pieceText(p, sources); if (t === null) return null; out += t; }
  return out;
}

/** Candidate programs that produce `target` from `sources` (greedy parse, several word choices). */
function candidates(target: string, sources: string[]): Piece[][] {
  const opts: { piece: Piece; text: string }[] = [];
  sources.forEach((src, col) => {
    const ws = words(src);
    ws.forEach((w, idx) => {
      for (const mode of ['same', 'upper', 'lower', 'proper'] as CaseMode[]) {
        for (const fromEnd of [false, true]) {
          const i = fromEnd ? ws.length - 1 - idx : idx;
          opts.push({ piece: { kind: 'word', col, idx: i, fromEnd, mode, initial: false }, text: applyCase(w, mode) });
          opts.push({ piece: { kind: 'word', col, idx: i, fromEnd, mode, initial: true }, text: applyCase(w, mode).charAt(0) });
          if (idx < ws.length - 1) {
            const p: Piece = { kind: 'word', col, idx: i, fromEnd, mode, initial: false, rest: true };
            const t = pieceText(p, sources);
            if (t) opts.push({ piece: p, text: t });
          }
        }
      }
    });
  });
  const results: Piece[][] = [];
  const walk = (pos: number, acc: Piece[], depth: number) => {
    if (results.length > 400 || depth > 12) return;
    if (pos === target.length) { results.push(acc); return; }
    const matches = opts.filter(o => o.text.length > 0 && target.startsWith(o.text, pos)).sort((a, b) => b.text.length - a.text.length);
    const longest = matches[0]?.text.length ?? 0;
    for (const m of matches.filter(x => x.text.length === longest || x.text.length === 1).slice(0, 24)) walk(pos + m.text.length, [...acc, m.piece], depth + 1);
    // literal character
    const last = acc[acc.length - 1];
    const lit: Piece[] = last?.kind === 'lit' ? [...acc.slice(0, -1), { kind: 'lit', text: last.text + target[pos] }] : [...acc, { kind: 'lit', text: target[pos] }];
    if (!matches.length || /[^A-Za-z0-9]/.test(target[pos])) walk(pos + 1, lit, depth + (last?.kind === 'lit' ? 0 : 1));
  };
  walk(0, [], 0);
  return results;
}

/**
 * Learn from examples. `examples` pair source strings with the typed output.
 * Returns a program consistent with all examples, preferring the simplest.
 */
export function learn(examples: { sources: string[]; output: string }[]): Piece[] | null {
  if (!examples.length) return null;
  const first = examples[0];
  const cands = candidates(first.output, first.sources)
    .filter(p => p.some(x => x.kind === 'word'))
    .sort((a, b) => score(a) - score(b));
  for (const prog of cands) if (examples.every(ex => runProgram(prog, ex.sources) === ex.output)) return prog;
  return null;
}

const score = (p: Piece[]) => p.reduce((s, x) => s + (x.kind === 'word' ? 3 + (x.fromEnd ? 0.5 : 0) + (x.mode === 'same' ? 0 : 0.3) + (x.rest ? 0.5 : 0) + (x.initial ? 0.4 : 0) : 3 + x.text.length * 2), 0);
