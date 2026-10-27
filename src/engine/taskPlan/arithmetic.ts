import type { Arithmetic } from './contracts';
/** No eval or code generation. Missing, text and invalid arithmetic remain missing. */
export function evaluateArithmetic(expr: Arithmetic, read: (column: string) => unknown): number | null {
  if ('number' in expr) return Number.isFinite(expr.number) ? expr.number : null;
  if ('column' in expr) { const v = read(expr.column); return typeof v === 'number' && Number.isFinite(v) ? v : null; }
  const a = evaluateArithmetic(expr.left, read), b = evaluateArithmetic(expr.right, read);
  if (a === null || b === null || (expr.op === 'divide' && b === 0)) return null;
  const result = expr.op === 'add' ? a + b : expr.op === 'subtract' ? a - b : expr.op === 'multiply' ? a * b : a / b;
  return Number.isFinite(result) ? result : null;
}

/** Parse arithmetic with workbook column names, without evaluating JavaScript or DAX. */
export function parseArithmetic(text: string, columns: string[]): Arithmetic {
  const names = [...columns].sort((a, b) => b.length - a.length);
  let pos = 0;
  const space = () => { while (/\s/.test(text[pos] ?? '') && pos < text.length) pos++; };
  const atom = (): Arithmetic => {
    space();
    if (text[pos] === '(') { pos++; const value = expr(); space(); if (text[pos++] !== ')') throw new Error('Missing closing parenthesis.'); return value; }
    if (text[pos] === '-' || text[pos] === '−') { pos++; return { op: 'subtract', left: { number: 0 }, right: atom() }; }
    for (const name of names) {
      const literal = text.slice(pos, pos + name.length);
      const next = text[pos + name.length];
      if (literal.toLowerCase() === name.toLowerCase() && (!next || /[\s+*/()−×÷-]/.test(next))) { pos += name.length; return { column: name }; }
      if (text.slice(pos, pos + name.length + 2).toLowerCase() === `[${name}]`.toLowerCase()) { pos += name.length + 2; return { column: name }; }
    }
    const number = /^(?:\d+(?:\.\d*)?|\.\d+)/.exec(text.slice(pos));
    if (number) { pos += number[0].length; return { number: Number(number[0]) }; }
    throw new Error(`Unknown column or arithmetic near "${text.slice(pos, pos + 50)}".`);
  };
  const product = (): Arithmetic => {
    let left = atom(); space();
    while (/[*/×÷]/.test(text[pos] ?? '') && pos < text.length) { const op = text[pos++]; left = { op: op === '*' || op === '×' ? 'multiply' : 'divide', left, right: atom() }; space(); }
    return left;
  };
  const expr = (): Arithmetic => {
    let left = product(); space();
    while (/[+−-]/.test(text[pos] ?? '') && pos < text.length) { const op = text[pos++]; left = { op: op === '+' ? 'add' : 'subtract', left, right: product() }; space(); }
    return left;
  };
  const result = expr(); space(); if (pos !== text.length) throw new Error(`Unsupported arithmetic near "${text.slice(pos)}".`); return result;
}
