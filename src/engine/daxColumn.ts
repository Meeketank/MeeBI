// A DAX calculated column ("Days to Ship = DATEDIFF ( Orders[Order Date], Orders[Ship Date], DAY )")
// as the table formula MeeBI keeps in the sheet, worked out on every row:
//   Orders[Order Date]          -> [@[Order Date]]   (a column of the same row)
//   DATEDIFF ( a, b, DAY )      -> whole days, months, quarters or years between a and b, as DAX counts them
//   RELATED ( Calendar[Year] )  -> XLOOKUP over the relationship to the other table
// Everything else (IF, SWITCH, TRUE (), DIVIDE, &&, ||, YEAR, FORMAT, BLANK ...) is read by the
// formula engine as it is.

import { stripDaxComments, joinCallSpaces } from './dax';

export interface Lookup { table: string; key: string; otherKey: string }
export interface ColumnContext {
  /** the table the column goes on */
  table: string;
  headers: string[];
  /** how to reach another table's column from a row of this one (for RELATED) */
  lookup?: (otherTable: string) => Lookup | null;
}

/** The text of the call starting at `open` (the bracket), its arguments split at top-level commas, and where it ends. */
function callArgs(s: string, open: number): { args: string[]; end: number } | null {
  let depth = 0, at = open + 1;
  const args: string[] = [];
  for (let i = open; i < s.length; i++) {
    const ch = s[i];
    if (ch === '"') { const q = /^"(?:[^"]|"")*"/.exec(s.slice(i)); i += (q ? q[0].length : 1) - 1; continue; }
    if (ch === '\'') { const q = /^'(?:[^']|'')*'/.exec(s.slice(i)); i += (q ? q[0].length : 1) - 1; continue; }
    if (ch === '[') { const j = s.indexOf(']', i); if (j > i) { i = j; continue; } }
    if (ch === '(') depth++;
    else if (ch === ')') { depth--; if (depth === 0) { args.push(s.slice(at, i).trim()); return { args, end: i + 1 }; } }
    else if (ch === ',' && depth === 1) { args.push(s.slice(at, i).trim()); at = i + 1; }
  }
  return null;
}

/** Rewrite every call of `fn` with `rewrite(args)`; innermost calls are rewritten as part of their arguments. */
function rewriteCalls(s: string, fn: string, rewrite: (args: string[]) => string): string {
  const re = new RegExp(`\\b${fn}\\s*\\(`, 'i');
  let out = s, guard = 0;
  for (let m = re.exec(out); m && guard < 200; m = re.exec(out), guard++) {
    const open = m.index + m[0].length - 1;
    const call = callArgs(out, open);
    if (!call) break;
    out = out.slice(0, m.index) + rewrite(call.args.map(a => rewriteCalls(a, fn, rewrite))) + out.slice(call.end);
  }
  return out;
}

const UNIT: Record<string, (a: string, b: string) => string> = {
  SECOND: (a, b) => `ROUND((${b}-${a})*86400,0)`,
  MINUTE: (a, b) => `ROUND((${b}-${a})*1440,0)`,
  HOUR: (a, b) => `ROUND((${b}-${a})*24,0)`,
  DAY: (a, b) => `(INT(${b})-INT(${a}))`,
  WEEK: (a, b) => `INT((INT(${b})-WEEKDAY(${b})-INT(${a})+WEEKDAY(${a}))/7)`,
  MONTH: (a, b) => `((YEAR(${b})-YEAR(${a}))*12+MONTH(${b})-MONTH(${a}))`,
  QUARTER: (a, b) => `((YEAR(${b})-YEAR(${a}))*4+INT((MONTH(${b})-1)/3)-INT((MONTH(${a})-1)/3))`,
  YEAR: (a, b) => `(YEAR(${b})-YEAR(${a}))`,
};

/** The sheet formula (with a leading =) for a DAX calculated column, or why it cannot be made. */
export function daxColumnToFormula(dax: string, ctx: ColumnContext): { formula: string } | { error: string } {
  let s = joinCallSpaces(stripDaxComments(dax).trim().replace(/^=/, '').trim()).replace(/\s+/g, ' ');
  const own = ctx.table.toLowerCase();
  const header = (name: string) => ctx.headers.find(h => h.toLowerCase() === name.trim().toLowerCase());
  const problems: string[] = [];
  // RELATED ( Other[Col] ): look it up over the relationship
  s = rewriteCalls(s, 'RELATED', ([arg]) => {
    const m = /^'?([^'[]+?)'?\s*\[([^\]]+)\]$/.exec(arg ?? '');
    if (!m) { problems.push(`RELATED needs one column, such as RELATED ( Calendar[Year] )`); return arg ?? ''; }
    const lk = ctx.lookup?.(m[1].trim());
    if (!lk) { problems.push(`there is no relationship from ${ctx.table} to ${m[1].trim()}, so RELATED ( ${arg} ) has nothing to follow`); return arg; }
    return `XLOOKUP([@[${lk.key}]],\u0001${lk.table}\u0002[${lk.otherKey}],\u0001${lk.table}\u0002[${m[2]}])`;
  });
  // columns: Orders[Order Date] and [Order Date] are this row's value
  s = s.replace(/("(?:[^"]|"")*")|(?:'([^']+)'|\b([A-Za-z_][\w]*))\s*\[([^\]]+)\]|(?<![\w\]'@[\u0002])\[([^\]@]+)\]/g, (m, str, qt, bare, col, alone) => {
    if (str) return str;
    if (alone !== undefined) {
      const h = header(alone);
      if (!h) { problems.push(`[${alone}] is not a column of ${ctx.table}`); return m; }
      return `[@[${h}]]`;
    }
    const t = (qt ?? bare) as string;
    if (t.toLowerCase() === own) {
      const h = header(col);
      if (!h) { problems.push(`${ctx.table} has no column ${col}`); return m; }
      return `[@[${h}]]`;
    }
    problems.push(`${t}[${col}] is in another table: write RELATED ( ${t}[${col}] ) to use it on each row of ${ctx.table}`);
    return m;
  });
  // DATEDIFF ( a, b, DAY ): whole periods between two dates, counted the way DAX counts them
  s = rewriteCalls(s, 'DATEDIFF', args => {
    const [a, b, u] = args;
    const unit = (u ?? 'DAY').replace(/["']/g, '').trim().toUpperCase();
    const f = UNIT[unit];
    if (!a || !b || !f) { problems.push(`DATEDIFF needs a start date, an end date and a unit (DAY, WEEK, MONTH, QUARTER or YEAR)`); return 'DATEDIFF(' + args.join(',') + ')'; }
    return f(a, b);
  });
  if (problems.length) return { error: [...new Set(problems)].join('; ') };
  return { formula: `=${s.replace(/[\u0001\u0002]/g, "'")}` };
}
