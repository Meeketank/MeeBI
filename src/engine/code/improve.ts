// Suggestions to make code better: safer (no divide-by-zero errors, no
// surprise rows), faster (filter columns not whole tables, vectorised pandas),
// clearer (comments, names, layout). Each says why, and most come with a fix
// that is applied with one click.

import { formatDax, stripDaxComments } from '../dax';
import { explainCode } from './explain';
import { splitSqlStatements, stripSqlComments, type CodeLang } from './common';

export interface ColInfo { name: string; type: string }

export interface Suggestion {
  id: string;
  title: string;
  why: string;
  /** the code with the suggestion applied (none when it needs a person to decide) */
  fix?: (code: string) => string;
}

const commentMark: Record<CodeLang, string> = { dax: '//', sql: '--', m: '//', python: '#' };

/** Put the English reading of the code at the top as comments. */
function withComments(lang: CodeLang, code: string, tables: string[]): string {
  const e = explainCode(lang, code, tables);
  const mark = commentMark[lang];
  const head = [`${mark} What this does:`, ...e.lines.slice(0, 12).map(l => `${mark}   ${l.replace(/\n/g, ' ')}`)];
  return `${head.join('\n')}\n${code}`;
}
const hasHeader = (lang: CodeLang, code: string) => new RegExp(`^\\s*${commentMark[lang].replace(/[/]/g, '\\/')}`).test(code);

function daxRules(code: string): Suggestion[] {
  const out: Suggestion[] = [];
  const body = stripDaxComments(code);
  // a / b between two values: DIVIDE gives a blank instead of an error when b is 0
  const DIV = /(\[[^\]]+\]|\b[A-Z]+\((?:[^()]|\([^()]*\))*\))\s*\/\s*(\[[^\]]+\]|\b[A-Z]+\((?:[^()]|\([^()]*\))*\))/g;
  if (DIV.test(body)) out.push({
    id: 'dax-divide', title: 'Use DIVIDE instead of /',
    why: 'a / b fails with an error when b is 0 (or blank); DIVIDE(a, b) returns a blank instead, so a visual does not break for one empty group.',
    fix: c => c.replace(DIV, 'DIVIDE($1, $2)'),
  });
  // CALCULATE(…, FILTER(Table, Table[Col] = x)): filter the column, not the whole table
  const FT = /FILTER\(\s*('[^']+'|[A-Za-z_]\w*)\s*,\s*(\1\[[^\]]+\]\s*(?:=|<>|>=|<=|>|<)\s*[^,()]+?)\s*\)/g;
  if (/CALCULATE(?:TABLE)?\s*\(/i.test(body) && FT.test(body)) out.push({
    id: 'dax-filter-column', title: 'Filter the column, not the whole table',
    why: 'FILTER(Sales, Sales[Region] = "East") inside CALCULATE scans every column of every row. Sales[Region] = "East" filters just that column: faster, and other filters on the table are kept.',
    fix: c => c.replace(FT, '$2'),
  });
  // COUNTROWS(FILTER(T, cond)) → CALCULATE(COUNTROWS(T), cond)
  const CF = /COUNTROWS\(\s*FILTER\(\s*('[^']+'|[A-Za-z_]\w*)\s*,\s*([^()]+?)\s*\)\s*\)/g;
  if (CF.test(body)) out.push({
    id: 'dax-countrows-filter', title: 'Count with CALCULATE instead of FILTER',
    why: 'CALCULATE(COUNTROWS(T), condition) lets the engine use its column indexes; COUNTROWS(FILTER(T, …)) walks the table row by row.',
    fix: c => c.replace(CF, 'CALCULATE(COUNTROWS($1), $2)'),
  });
  // SUMX(T, T[c]) is just SUM(T[c])
  const SX = /SUMX\(\s*('[^']+'|[A-Za-z_]\w*)\s*,\s*(\1\[[^\]]+\])\s*\)/g;
  if (SX.test(body)) out.push({ id: 'dax-sumx', title: 'SUMX over one column is SUM', why: 'SUMX(Sales, Sales[Amount]) does the same as SUM(Sales[Amount]) but reads as if it worked something out per row.', fix: c => c.replace(SX, 'SUM($2)') });
  if (/\bIFERROR\s*\(/i.test(body)) out.push({ id: 'dax-iferror', title: 'Avoid IFERROR', why: 'IFERROR hides every error, including real mistakes, and is slow. Use DIVIDE for division and check for blanks with ISBLANK or COALESCE.' });
  // the same piece worked out more than once: a VAR keeps it in one place
  const calls = [...body.matchAll(/\b(?:CALCULATE|SUM|SUMX|AVERAGE|COUNTROWS|DISTINCTCOUNT|IF)\((?:[^()]|\([^()]*\))*\)/g)].map(m => m[0]).filter(x => x.length > 18);
  const twice = calls.find((x, i) => calls.indexOf(x) !== i);
  if (twice) out.push({
    id: 'dax-var', title: 'Work out a repeated part once, in a VAR',
    why: `${twice.slice(0, 60)}${twice.length > 60 ? '…' : ''} appears more than once. A VAR works it out once and gives it a name, so the code is faster and changes in one place.`,
    fix: /\bEVALUATE\b/i.test(body) ? undefined : c => { const parts = c.split(twice); return parts.length > 2 ? `VAR _Part = ${twice}\nRETURN\n    ${parts.join('_Part').trim()}` : c; },
  });
  // the same number typed in many times (a rate): one measure
  const nums = [...body.matchAll(/(?<![\w.])(0\.\d{2,})(?![\w.])/g)].map(m => m[1]);
  const rep = nums.find((x, i) => nums.indexOf(x) !== i);
  if (rep) out.push({ id: 'dax-constant', title: `Keep ${rep} in one place`, why: `${rep} is typed ${nums.filter(x => x === rep).length} times. Put it in a measure (or a what-if parameter) and refer to it, so a new rate is changed once.` });
  if (/\bEVALUATE\b/i.test(body) && /SUMMARIZECOLUMNS|ADDCOLUMNS|SELECTCOLUMNS|FILTER/i.test(body) && !/ORDER\s+BY/i.test(body)) out.push({
    id: 'dax-order', title: 'Add ORDER BY', why: 'Without ORDER BY the rows come back in no set order; sort them so the result reads the same every time.',
    fix: c => { const first = /SUMMARIZECOLUMNS\(\s*((?:'[^']+'|[A-Za-z_]\w*)\[[^\]]+\])/i.exec(c)?.[1]; return first ? `${c.trimEnd()}\nORDER BY ${first}` : c; },
  });
  if (code.split('\n').some(l => l.length > 140)) out.push({ id: 'dax-format', title: 'Lay the DAX out over several lines', why: 'One long line is hard to read and to check. Formatting puts each argument on its own line.', fix: c => /\bEVALUATE\b/i.test(c) ? c.split('\n').map(l => (l.length > 140 ? formatDax(l) : l)).join('\n') : formatDax(c) });
  return out;
}

function sqlRules(code: string, columns: (table: string) => ColInfo[] | null): Suggestion[] {
  const out: Suggestion[] = [];
  const stmts = splitSqlStatements(code).map(stripSqlComments);
  const sel = stmts.filter(s => /^\s*(SELECT|WITH)\b/i.test(s));
  // SELECT * → named columns
  const star = /SELECT\s+\*\s+FROM\s+("?)([\w ]+)\1/i;
  const sm = sel.map(s => star.exec(s)).find(Boolean);
  if (sm) {
    const cols = columns(sm[2]);
    out.push({
      id: 'sql-star', title: 'Name the columns instead of SELECT *',
      why: 'SELECT * brings every column, so the query gets slower as the table grows and breaks quietly when a column is added or renamed.',
      fix: cols ? c => c.replace(star, m => m.replace(/\*/, cols.map(x => (/^[a-z_][a-z0-9_]*$/.test(x.name) ? x.name : `"${x.name}"`)).join(', '))) : undefined,
    });
  }
  // a / b without NULLIF
  const DIV = /((?:SUM|AVG|COUNT|MAX|MIN)\([^()]*\)|"[^"]+"|\b[a-z_][a-z0-9_]*\b)\s*\/\s*((?:SUM|AVG|COUNT|MAX|MIN)\([^()]*\)|"[^"]+"|\b[a-z_][a-z0-9_]*\b)(?!\s*,\s*0\))/gi;
  if (sel.some(s => { DIV.lastIndex = 0; return DIV.test(s) && !/NULLIF/i.test(s); })) out.push({
    id: 'sql-nullif', title: 'Guard divisions with NULLIF', why: 'Dividing by 0 stops the whole query with an error in most databases. a / NULLIF(b, 0) gives NULL for that row instead.',
    fix: c => c.replace(DIV, (all, a, b) => (/^NULLIF/i.test(b) ? all : `${a} / NULLIF(${b}, 0)`)),
  });
  if (sel.some(s => /\bLIMIT\b/i.test(s) && !/\bORDER\s+BY\b/i.test(s))) out.push({ id: 'sql-limit-order', title: 'Sort before LIMIT', why: 'LIMIT without ORDER BY returns whichever rows come first, which can change from run to run. Add ORDER BY so "the top 10" means something.' });
  if (sel.some(s => !/\bLIMIT\b/i.test(s) && !/\bGROUP\s+BY\b|\b(?:SUM|AVG|COUNT|MIN|MAX)\s*\(/i.test(s))) out.push({
    id: 'sql-limit', title: 'Add a LIMIT while exploring', why: 'A plain SELECT on a big table returns every row. LIMIT 1000 keeps it quick while you check the result; take it off when you are happy.',
    fix: c => { const parts = splitSqlStatements(c); return parts.map(p => (/^\s*(?:--[^\n]*\n\s*)*(SELECT|WITH)\b/i.test(p) && !/\bLIMIT\b/i.test(p) && !/\bGROUP\s+BY\b|\b(?:SUM|AVG|COUNT|MIN|MAX)\s*\(/i.test(p) ? `${p}\nLIMIT 1000` : p)).join(';\n\n') + ';'; },
  });
  // year(col) = 2025 in WHERE: a date range lets the engine skip data
  const YR = /\byear\(\s*("?[\w ]+"?)\s*\)\s*=\s*(\d{4})/gi;
  if (sel.some(s => /\bWHERE\b[\s\S]*\byear\(/i.test(s))) out.push({
    id: 'sql-sargable', title: 'Compare dates directly, not year(date)', why: 'year(OrderDate) = 2025 has to work out the year on every row. OrderDate >= DATE \'2025-01-01\' AND OrderDate < DATE \'2026-01-01\' says the same and lets the engine skip whole blocks of data.',
    fix: c => c.replace(YR, (_, col, y) => `${col} >= DATE '${y}-01-01' AND ${col} < DATE '${Number(y) + 1}-01-01'`),
  });
  if (sel.some(s => /\bWHERE\b[^;]*\b(?:SUM|AVG|COUNT|MIN|MAX)\s*\(/i.test(s.split(/\bGROUP\s+BY\b/i)[0]))) out.push({ id: 'sql-having', title: 'Use HAVING for conditions on totals', why: 'WHERE runs before grouping, so it cannot test SUM(…) or COUNT(…). Put conditions on totals in HAVING after GROUP BY.' });
  if (/!=/.test(code)) out.push({ id: 'sql-ne', title: 'Write <> for "not equal"', why: '<> is standard SQL and works in every database; != does not work in all of them.', fix: c => c.replace(/!=/g, '<>') });
  if (stmts.some(s => /\b(select|from|where|group by|order by)\b/.test(s) && !/\b(SELECT|FROM)\b/.test(s))) out.push({
    id: 'sql-case', title: 'Write SQL keywords in capitals', why: 'Capital keywords make the clauses easy to see at a glance.',
    fix: c => c.replace(/\b(select|from|where|group by|order by|having|limit|join|left join|inner join|on|and|or|as|desc|asc|with|case|when|then|else|end|distinct|in|not|null|is|between|like)\b(?=(?:[^']*'[^']*')*[^']*$)/g, m => m.toUpperCase()),
  });
  if (stmts.some(s => /\bDELETE\b|\bUPDATE\b/i.test(s) && !/\bWHERE\b/i.test(s))) out.push({ id: 'sql-where', title: 'This changes every row', why: 'An UPDATE or DELETE without WHERE touches the whole table. Add WHERE, or run a SELECT with the same condition first to see what it would change.' });
  return out;
}

function mRules(code: string, columns: (table: string) => ColInfo[] | null): Suggestion[] {
  const out: Suggestion[] = [];
  const src = /(\s*)(Source\s*=\s*Excel\.CurrentWorkbook\(\)\{\[Name\s*=\s*"([^"]+)"\]\}\[Content\])(,?)/.exec(code);
  if (src && !/Table\.TransformColumnTypes/.test(code)) {
    const cols = columns(src[3]);
    out.push({
      id: 'm-types', title: 'Set the column types after Source', why: 'Without a Changed Type step every column is "any": totals can come out as text and dates do not sort. Power BI adds this step for you; here it is missing.',
      fix: cols ? c => {
        const m = src[2];
        const at = c.indexOf(m) + m.length;
        const T: Record<string, string> = { number: 'type number', date: 'type date', text: 'type text', bool: 'type logical' };
        const step = `,\n    #"Changed Type" = Table.TransformColumnTypes(Source, {${cols.map(x => `{${JSON.stringify(x.name)}, ${T[x.type] ?? 'type any'}}`).join(', ')}})`;
        // the step after Source now reads from Changed Type
        const rest = c.slice(at).replace(/\bSource\b/, '#"Changed Type"');
        return c.slice(0, at) + step + rest;
      } : undefined,
    });
  }
  if (/\b(?:Step|Custom)\d+\s*=/.test(code)) out.push({ id: 'm-names', title: 'Give the steps names that say what they do', why: 'Step1 and Custom1 tell the next person nothing. Names like #"Filtered East" or #"Added Margin" make Applied Steps read like a recipe.' });
  const addNoType = /Table\.AddColumn\(([^()]|\([^()]*\))*?each[^,]+\)(?!\s*,\s*type)/;
  if (/Table\.AddColumn\([^)]*each[^)]*\)\s*(?:,\s*\n|\n)/.test(code) && addNoType.test(code)) out.push({ id: 'm-addtype', title: 'Give new columns a type', why: 'Table.AddColumn without a type makes the column "any". Add , type number (or text, date) as the last argument so it loads with the right type.' });
  const steps = [...code.matchAll(/=\s*(Table\.\w+)\(/g)].map(m => m[1]);
  const firstShape = steps.findIndex(s => /AddColumn|Group|NestedJoin|ExpandTableColumn/.test(s));
  const lateFilter = steps.findIndex((s, i) => s === 'Table.SelectRows' && firstShape >= 0 && i > firstShape);
  if (lateFilter > 0 && !/Table\.Group[\s\S]*Table\.SelectRows/.test(code)) out.push({ id: 'm-filter-early', title: 'Filter rows as early as you can', why: 'Rows removed first are not carried through the later steps, so the query is quicker (and a database source can do the filter itself).' });
  if (/\/\s*\[/.test(code) && !/=\s*0\s+(?:or|then)/.test(code)) out.push({ id: 'm-divide', title: 'Check for zero before dividing', why: 'In M, x / 0 is infinity, which then shows as a strange number. Write if [b] = 0 or [b] = null then null else [a] / [b].' });
  if (/"[A-Z]:\\|"\/(?:Users|home)\//.test(code)) out.push({ id: 'm-path', title: 'Make the file path a parameter', why: 'A path typed into the query breaks on anyone else\'s computer. A parameter can be changed in one place.' });
  if (/(Number|Date)\.From(?:Text)?\(/.test(code) && !/\btry\b/.test(code)) out.push({ id: 'm-try', title: 'Catch values that do not convert', why: 'One bad value stops Number.From or Date.From with an error. try Number.From([x]) otherwise null keeps the row and leaves that cell blank.' });
  return out;
}

function pyRules(code: string): Suggestion[] {
  const out: Suggestion[] = [];
  if (/\.iterrows\(\)|for\s+\w+\s+in\s+range\(len\(/.test(code)) out.push({ id: 'py-vector', title: 'Work on whole columns instead of looping', why: 'A for loop over rows runs Python once per row. Column arithmetic (df["Tax"] = df["Amount"] * rate) or .loc with a condition does it in one go, often 100 times faster.' });
  const filt = /^(\s*)(\w+)\s*=\s*(\w+)\[([^\n]*(?:==|!=|>|<|isin|between)[^\n]*)\](\s*)$/m;
  const fm = filt.exec(code);
  if (fm && new RegExp(`\\b${fm[2]}\\[["'][^"']+["']\\]\\s*=`).test(code.slice(fm.index + fm[0].length))) out.push({
    id: 'py-copy', title: 'Add .copy() after filtering', why: 'Adding a column to a filtered DataFrame raises SettingWithCopyWarning and may not change what you expect. .copy() makes the filtered rows their own table.',
    fix: c => c.replace(filt, (_, ind, a, b, cond, tail) => `${ind}${a} = ${b}[${cond}].copy()${tail}`),
  });
  if (/\]\[["'][^"']+["']\]\s*=(?!=)/.test(code)) out.push({ id: 'py-loc', title: 'Use .loc to change values', why: 'df[cond]["col"] = x changes a copy, not df. df.loc[cond, "col"] = x changes df itself.', fix: c => c.replace(/(\w+)\[([^\]\n]+)\]\[(["'][^"']+["'])\]\s*=(?!=)/g, '$1.loc[$2, $3] =') });
  const div = /(df\[["'][^"']+["']\])\s*\/\s*(df\[["'][^"']+["']\])(?!\.replace)/g;
  if (div.test(code)) out.push({ id: 'py-div', title: 'Stop divide-by-zero turning into inf', why: 'pandas gives inf (not an error) when dividing by 0, and inf then spoils totals and charts. .replace(0, pd.NA) on the bottom gives a blank instead.', fix: c => c.replace(div, '$1 / $2.replace(0, pd.NA)') });
  if (/\.apply\(\s*lambda\s+\w+\s*:\s*\w+\s*[*+/-]/.test(code)) out.push({ id: 'py-apply', title: 'Replace apply(lambda) with column arithmetic', why: 'df["c"].apply(lambda x: x * 2) calls Python per row; df["c"] * 2 does the same on the whole column at once.' });
  if (/^from\s+\S+\s+import\s+\*/m.test(code)) out.push({ id: 'py-star', title: 'Import names, not *', why: 'import * hides where each name comes from and can quietly replace one of yours.' });
  if (/meebi\.table\(/.test(code) && !/isna\(|dropna\(|fillna\(/.test(code)) out.push({
    id: 'py-blanks', title: 'Check for blanks first', why: 'Blank cells come in as NaN. Totals skip them, but counts, means and filters can surprise you. Printing df.isna().sum() shows how many each column has.',
    fix: c => c.replace(/^(\s*(\w+)\s*=\s*meebi\.table\([^)]*\)\s*)$/m, '$1\nprint("Blanks per column:", $2.isna().sum()[lambda s: s > 0].to_dict())'),
  });
  const nums = [...code.matchAll(/(?<![\w."'])(0\.\d{2,})(?![\w.])/g)].map(m => m[1]);
  const rep = nums.find((x, i) => nums.indexOf(x) !== i);
  if (rep) out.push({ id: 'py-constant', title: `Name the number ${rep}`, why: `${rep} is typed more than once. RATE = ${rep} at the top, then RATE below, means a new rate is changed in one place.`, fix: c => `RATE = ${rep}\n${c.replace(new RegExp(`(?<![\\w."'])${rep.replace('.', '\\.')}(?![\\w.])`, 'g'), 'RATE')}` });
  return out;
}

/** Ways to make this code better. `columns` gives a table's column names (for fixes that list them). */
export function improveCode(lang: CodeLang, code: string, opts: { columns?: (table: string) => ColInfo[] | null; tables?: string[] } = {}): Suggestion[] {
  if (!code.trim()) return [];
  const columns = opts.columns ?? (() => null);
  const out = lang === 'dax' ? daxRules(code) : lang === 'sql' ? sqlRules(code, columns) : lang === 'm' ? mRules(code, columns) : pyRules(code);
  if (!hasHeader(lang, code)) out.push({ id: 'comments', title: 'Add comments that say what it does', why: 'A short note at the top, in plain English, helps the next person (and you, in three months) see what the code is for before reading it.', fix: c => withComments(lang, c, opts.tables ?? []) });
  return out;
}
