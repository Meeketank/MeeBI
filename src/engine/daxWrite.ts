// MeeBI measures and calculated columns written out as DAX that Power BI
// accepts. MeeBI reads measures with its Excel formula parser, so a measure
// can use Excel functions (SUMIFS, XLOOKUP, IFS, TEXT) and structured
// references ([@Units]). Here the parsed formula is written back as DAX:
// Excel-only functions become their DAX equivalents, LET becomes VAR and
// RETURN, table names are quoted the DAX way, and anything that has no DAX
// form (a cell reference, say) is listed as a problem so it can be fixed by hand.

import { parse, type Node } from './formula/parser';
import { daxToFormula } from './dax';
import { DAX_HELP } from './formula/help-dax';

/** DAX reference to a table: bare when it is a plain identifier, quoted otherwise. */
export const daxTable = (name: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);
export const daxColumn = (table: string, col: string) => `${daxTable(table)}[${col.replace(/\]/g, ']]')}]`;
const daxStr = (s: string) => `"${s.replace(/"/g, '""')}"`;

export interface DaxWriteContext {
  /** the exported name of a MeeBI table (null when there is no such table) */
  table(name: string): string | null;
  /** the exported name of a measure; undefined when the name is not a measure */
  measure?(name: string): string | undefined;
  /** the exported column name, when it had to change */
  column?(table: string, col: string): string;
  /** columns of a table in order, for VLOOKUP's column number */
  columns?(table: string): string[];
  /** calculated columns: the MeeBI name of the table whose row is being worked out ([@Units] means Home[Units]) */
  home?: string;
}

export interface DaxResult { dax: string; problems: string[] }

/** Functions Power BI's DAX has (beyond the ones in MeeBI's DAX help). */
const DAX_EXTRA = `ABS ACOS ACOSH ACOT ACOTH AND ASIN ASINH ATAN ATANH AVERAGEA BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CEILING COMBIN COMBINA CONCATENATE CONTAINS CONTAINSROW
CONTAINSSTRING CONTAINSSTRINGEXACT CONVERT COS COSH COT COTH COUNTBLANK CROSSJOIN CURRENCY DATE DATEDIFF DATEVALUE DAY DEGREES EDATE EOMONTH ERROR EVEN EXACT EXCEPT EXP
EXPON.DIST FACT FALSE FIND FIXED FLOOR GCD GENERATE GENERATEALL HOUR IF IF.EAGER IFERROR INT INTERSECT ISBLANK ISERROR ISEVEN ISEMPTY ISLOGICAL ISNONTEXT ISNUMBER ISODD
ISONORAFTER ISTEXT ISO.CEILING LCM LEFT LEN LN LOG LOG10 LOOKUPVALUE LOWER MAXA MID MINA MINUTE MOD MONTH MROUND NATURALINNERJOIN NATURALLEFTOUTERJOIN NETWORKDAYS NONVISUAL
NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NOT NOW ODD OR PATH PATHCONTAINS PATHITEM PATHITEMREVERSE PATHLENGTH PERMUT PI POISSON.DIST POWER QUARTER QUOTIENT RADIANS RAND
RANDBETWEEN RANK.EQ REPLACE REPT RIGHT ROLLUP ROLLUPGROUP ROLLUPISSUBTOTAL ROUND ROUNDDOWN ROUNDUP ROW SAMPLE SEARCH SECOND SIGN SIN SINH SQRT SQRTPI STDEV.P STDEV.S
SUBSTITUTE SUMMARIZECOLUMNS TAN TANH TIME TIMEVALUE TODAY TRIM TRUE TRUNC UNICHAR UNICODE UNION UPPER USERELATIONSHIP USERNAME USERPRINCIPALNAME USEROBJECTID UTCNOW
UTCTODAY VALUE VAR.P VAR.S WEEKDAY WEEKNUM XIRR XNPV YEAR YEARFRAC CHISQ.DIST CHISQ.INV CONFIDENCE.NORM CONFIDENCE.T BETA.DIST BETA.INV GEOMEAN MEDIAN PERCENTILE.EXC
PERCENTILE.INC PMT PV FV NPER RATE IPMT PPMT SLN SYD DB DDB EFFECT NOMINAL ISINSCOPE ISSUBTOTAL FIRSTNONBLANK LASTNONBLANK FIRSTNONBLANKVALUE LASTNONBLANKVALUE
WINDOW OFFSET INDEX RANK ROWNUMBER ORDERBY PARTITIONBY MATCHBY EVALUATEANDLOG TOCSV TOJSON CONCATENATEX COUNTROWS DISTINCTCOUNT`.split(/\s+/);
export const DAX_FUNCTIONS: ReadonlySet<string> = new Set([...DAX_HELP.map(d => d[0]), ...DAX_EXTRA].filter(n => n !== 'VAR'));

const PREC: Record<string, number> = { '||': 1, '&&': 2, '=': 3, '<>': 3, '<': 3, '>': 3, '<=': 3, '>=': 3, IN: 3, '&': 4, '+': 5, '-': 5, '*': 6, '/': 6, '^': 7 };
const RENAME: Record<string, string> = { STDEV: 'STDEV.S', STDEVP: 'STDEV.P', VAR: 'VAR.S', VARP: 'VAR.P', 'MODE.SNGL': 'MODE', TEXT: 'FORMAT', CONCAT: 'CONCATENATE', 'CEILING.MATH': 'CEILING', 'FLOOR.MATH': 'FLOOR', 'RANK.EQ': 'RANK.EQ' };

/** Write a MeeBI measure (or calculated column) as DAX. */
export function toDax(formula: string, ctx: DaxWriteContext): DaxResult {
  const problems: string[] = [];
  let ast: Node;
  try { ast = parse(daxToFormula(formula.replace(/^\s*=/, ''))); } catch (e) { return { dax: formula.replace(/^\s*=/, '').trim(), problems: [`could not be read: ${(e as Error).message}`] }; }
  const vars = new Set<string>();

  const tableOf = (name: string | undefined): string => {
    if (!name) return ctx.home ? (ctx.table(ctx.home) ?? ctx.home) : '';
    const t = ctx.table(name);
    if (t === null) { problems.push(`table ${name} is not in the model`); return name; }
    return t;
  };
  const col = (table: string | undefined, c: string) => {
    const t = tableOf(table);
    return daxColumn(t, ctx.column ? ctx.column(t, c) : c);
  };
  /** A column node as Table[Column], or null. */
  const colRef = (n: Node): { table: string; col: string } | null => {
    if (n.k !== 'struct' || !n.st.cols) return null;
    if (!n.st.table && !n.st.thisRow) return null;
    const t = tableOf(n.st.table);
    return t ? { table: t, col: ctx.column ? ctx.column(t, n.st.cols[0]) : n.st.cols[0] } : null;
  };

  const w = (n: Node, parent = 0, right = false): string => {
    switch (n.k) {
      case 'num': return Number.isFinite(n.v) ? String(n.v) : '0';
      case 'str': return daxStr(n.v);
      case 'bool': return n.v ? 'TRUE()' : 'FALSE()';
      case 'err': problems.push(`the error value ${n.v} has no DAX form, BLANK() is used`); return 'BLANK()';
      case 'empty': return '';
      case 'ref': problems.push('a cell reference cannot be used in a measure; replace it with a column or a value'); return 'BLANK()';
      case 'arr': return n.rows.length === 1 ? `{${n.rows[0].map(x => w(x)).join(', ')}}` : `{${n.rows.map(r => `(${r.map(x => w(x)).join(', ')})`).join(', ')}}`;
      case 'pct': return n.e.k === 'num' ? String(n.e.v / 100) : `(${w(n.e, 6)} / 100)`;
      case 'un': return n.op === '-' ? `-${w(n.e, 8)}` : w(n.e, parent);
      case 'name': {
        if (vars.has(n.v.toLowerCase())) return n.v;
        const up = n.v.toUpperCase();
        if (['ASC', 'DESC', 'SKIP', 'DENSE', 'DAY', 'MONTH', 'QUARTER', 'YEAR', 'BOTH', 'NONE', 'ONEWAY', 'TRUE', 'FALSE'].includes(up)) return up === 'TRUE' || up === 'FALSE' ? `${up}()` : up;
        const t = ctx.table(n.v);
        if (t !== null) return daxTable(t);
        problems.push(`the name ${n.v} is not a table, measure or variable`);
        return n.v;
      }
      case 'struct': {
        const st = n.st;
        if (!st.cols) return daxTable(tableOf(st.table));
        if (st.cols[1]) problems.push(`the column span ${st.cols[0]} to ${st.cols[1]} was cut to ${st.cols[0]}`);
        if (st.thisRow) return col(st.table ?? ctx.home, st.cols[0]);
        if (!st.table) {
          const m = ctx.measure?.(st.cols[0]);
          if (m === undefined && ctx.home) return col(ctx.home, st.cols[0]);
          return `[${(m ?? st.cols[0]).replace(/\]/g, ']]')}]`;
        }
        return col(st.table, st.cols[0]);
      }
      case 'bin': {
        const p = PREC[n.op] ?? 9;
        const op = n.op === 'IN' ? ' IN ' : ` ${n.op} `;
        const s = `${w(n.l, p)}${op}${w(n.r, p, true)}`;
        return p < parent || (right && p === parent) ? `(${s})` : s;
      }
      case 'call': return call(n.name.toUpperCase(), n.args, n.name);
    }
  };

  /** One Excel criterion against a column, as a DAX condition. */
  const cond = (range: Node, crit: Node): string => {
    const c = colRef(range);
    if (!c) { problems.push('a criteria range must be a table column to become DAX'); return 'TRUE()'; }
    const target = daxColumn(c.table, c.col);
    if (crit.k === 'str') {
      const m = /^(>=|<=|<>|>|<|=)?(.*)$/.exec(crit.v)!;
      const op = m[1] ?? '=', val = m[2];
      if (/[*?]/.test(val) && op === '=') {
        const inner = val.replace(/^\*|\*$/g, '');
        if (/^[^*?]*$/.test(inner)) return val.startsWith('*') && val.endsWith('*') ? `CONTAINSSTRING(${target}, ${daxStr(inner)})` : val.endsWith('*') ? `LEFT(${target}, ${inner.length}) = ${daxStr(inner)}` : `RIGHT(${target}, ${inner.length}) = ${daxStr(inner)}`;
        return `SEARCH(${daxStr(val)}, ${target}, 1, 0) > 0`;
      }
      if (val === '') return op === '<>' ? `NOT ISBLANK(${target})` : `ISBLANK(${target})`;
      const numeric = /^-?\d+(\.\d+)?$/.test(val.trim());
      return `${target} ${op} ${numeric ? val.trim() : daxStr(val)}`;
    }
    if (crit.k === 'bin' && crit.op === '&' && crit.l.k === 'str' && /^(>=|<=|<>|>|<|=)$/.test(crit.l.v)) return `${target} ${crit.l.v} ${w(crit.r, 4)}`;
    return `${target} = ${w(crit, 4)}`;
  };
  const tableOfCol = (n: Node) => colRef(n)?.table;

  const call = (name: string, a: Node[], raw: string): string => {
    const args = () => a.map(x => w(x)).join(', ');
    switch (name) {
      case 'LET': {
        const lines: string[] = [];
        for (let i = 0; i + 1 < a.length; i += 2) {
          const v = a[i].k === 'name' ? (a[i] as { v: string }).v : `_v${i}`;
          lines.push(`VAR ${v} = ${w(a[i + 1])}`);
          vars.add(v.toLowerCase());
        }
        return `${lines.join('\n')}\nRETURN ${w(a[a.length - 1])}`;
      }
      case 'TRUE': case 'FALSE': return `${name}()`;
      case 'SUMIF': case 'AVERAGEIF': {
        const target = a[2] ?? a[0];
        return `CALCULATE(${name === 'SUMIF' ? 'SUM' : 'AVERAGE'}(${w(target)}), ${cond(a[0], a[1])})`;
      }
      case 'COUNTIF': return `CALCULATE(COUNTROWS(${daxTable(tableOfCol(a[0]) ?? '')}), ${cond(a[0], a[1])})`;
      case 'SUMIFS': case 'AVERAGEIFS': case 'MAXIFS': case 'MINIFS': {
        const fn = { SUMIFS: 'SUM', AVERAGEIFS: 'AVERAGE', MAXIFS: 'MAX', MINIFS: 'MIN' }[name];
        const cs: string[] = [];
        for (let i = 1; i + 1 < a.length; i += 2) cs.push(cond(a[i], a[i + 1]));
        return `CALCULATE(${fn}(${w(a[0])}), ${cs.join(', ')})`;
      }
      case 'COUNTIFS': {
        const cs: string[] = [];
        for (let i = 0; i + 1 < a.length; i += 2) cs.push(cond(a[i], a[i + 1]));
        return `CALCULATE(COUNTROWS(${daxTable(tableOfCol(a[0]) ?? '')}), ${cs.join(', ')})`;
      }
      case 'IFS': {
        const parts: string[] = [];
        let other = '';
        for (let i = 0; i + 1 < a.length; i += 2) {
          if (a[i].k === 'bool' && (a[i] as { v: boolean }).v) other = w(a[i + 1]);
          else parts.push(`${w(a[i])}, ${w(a[i + 1])}`);
        }
        return `SWITCH(TRUE(), ${parts.join(', ')}${other ? `, ${other}` : ''})`;
      }
      case 'AND': case 'OR':
        if (a.length === 2) return `${name}(${args()})`;
        return `(${a.map(x => w(x, 3)).join(name === 'AND' ? ' && ' : ' || ')})`;
      case 'CONCAT': case 'CONCATENATE':
        if (a.length === 2) return `CONCATENATE(${args()})`;
        return a.map(x => w(x, 4)).join(' & ');
      case 'TEXTJOIN': {
        const parts = a.slice(2);
        if (parts.length === 1 && colRef(parts[0])) return `CONCATENATEX(VALUES(${w(parts[0])}), ${w(parts[0])}, ${w(a[0])})`;
        return parts.map(x => w(x, 4)).join(` & ${w(a[0], 4)} & `);
      }
      case 'XLOOKUP': {
        const k = colRef(a[1]), v = colRef(a[2]);
        if (!k || !v) { problems.push('XLOOKUP needs table columns to become LOOKUPVALUE'); break; }
        return `LOOKUPVALUE(${w(a[2])}, ${w(a[1])}, ${w(a[0])}${a[3] && a[3].k !== 'empty' ? `, ${w(a[3])}` : ''})`;
      }
      case 'VLOOKUP': {
        const t = a[1] && (a[1].k === 'name' ? (a[1] as { v: string }).v : a[1].k === 'struct' && !a[1].st.cols ? a[1].st.table : undefined);
        const n = a[2] && a[2].k === 'num' ? a[2].v : NaN;
        const exported = t ? ctx.table(t) : null;
        const cols = exported && ctx.columns ? ctx.columns(exported) : [];
        if (!exported || !cols.length || !(n >= 1 && n <= cols.length)) { problems.push('VLOOKUP needs a table and a column number to become LOOKUPVALUE'); break; }
        return `LOOKUPVALUE(${daxColumn(exported, cols[n - 1])}, ${daxColumn(exported, cols[0])}, ${w(a[0])})`;
      }
      case 'DATEDIF': {
        const unit = a[2] && a[2].k === 'str' ? ({ d: 'DAY', m: 'MONTH', y: 'YEAR' } as Record<string, string>)[a[2].v.toLowerCase()] : undefined;
        if (!unit) { problems.push('DATEDIF with this unit has no DAX form'); break; }
        return `DATEDIFF(${w(a[0])}, ${w(a[1])}, ${unit})`;
      }
      case 'SUM': case 'AVERAGE': case 'MIN': case 'MAX': case 'COUNT': case 'COUNTA':
        if (a.length > 1 && a.every(x => colRef(x))) {
          const parts = a.map(x => `${name}(${w(x)})`);
          if (name === 'MIN' || name === 'MAX') return parts.reduce((acc, x) => `${name}(${acc}, ${x})`);
          if (name === 'AVERAGE') return `DIVIDE(${a.map(x => `SUM(${w(x)})`).join(' + ')}, ${a.map(x => `COUNT(${w(x)})`).join(' + ')})`;
          return `(${parts.join(' + ')})`;
        }
        if (name === 'SUM' && a.length > 1) return `(${a.map(x => w(x, 5)).join(' + ')})`;
        break;
      case 'SUMPRODUCT': {
        const cs = a.map(colRef);
        if (cs.length && cs.every(c => c && c.table === cs[0]!.table)) return `SUMX(${daxTable(cs[0]!.table)}, ${a.map(x => w(x, 6)).join(' * ')})`;
        problems.push('SUMPRODUCT needs columns of one table to become SUMX');
        break;
      }
      case 'INDEX': case 'MATCH': case 'OFFSET': case 'INDIRECT':
        if (name === 'INDEX' || name === 'OFFSET') break;   // DAX has window functions with these names, used differently
        problems.push(`${name} works on cell ranges, which DAX does not have`);
        break;
    }
    const out = RENAME[name] ?? name;
    if (!DAX_FUNCTIONS.has(out) && !vars.has(name.toLowerCase())) problems.push(`${raw} is not a DAX function`);
    return `${out}(${args()})`;
  };

  const dax = w(ast);
  return { dax, problems: [...new Set(problems)] };
}
