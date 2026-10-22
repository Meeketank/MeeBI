// Shared pieces of the Code studio: the four languages, how each one names a
// table and a column, and the plain-data shapes the readers and writers pass around.

export type CodeLang = 'dax' | 'm' | 'sql' | 'python';

export const LANGS: { id: CodeLang; label: string; short: string }[] = [
  { id: 'dax', label: 'DAX', short: 'DAX' },
  { id: 'm', label: 'Power Query (M)', short: 'M' },
  { id: 'sql', label: 'SQL', short: 'SQL' },
  { id: 'python', label: 'Python', short: 'Python' },
];

export const langLabel = (l: CodeLang) => LANGS.find(x => x.id === l)!.label;

/** The language a prompt asks for ("write it in SQL", "as a pandas script", "power query"), if it names one. */
export function langAskedFor(text: string): CodeLang | null {
  const t = ` ${text.toLowerCase()} `;
  const hits: [CodeLang, number][] = [];
  const at = (re: RegExp) => { const m = re.exec(t); return m ? m.index : -1; };
  const add = (l: CodeLang, i: number) => { if (i >= 0) hits.push([l, i]); };
  add('dax', at(/\bdax\b|\bmeasure in power bi\b/));
  add('m', at(/\bpower\s*query\b|\bm\s+(?:code|query|language|script)\b|\bin\s+m\b|\bas\s+m\b|\bm\s+formula/));
  add('sql', at(/\bsql\b|\bduckdb\b|\bpostgres\w*\b|\bmysql\b|\bsqlite\b|\bt-?sql\b|\bselect\s+statement\b/));
  add('python', at(/\bpython\b|\bpandas\b|\bnumpy\b|\bdataframe\b|\bpy\s+script\b/));
  if (!hits.length) return null;
  // "convert this DAX to SQL": the language after "to"/"into"/"as"/"in" is the one wanted
  const target = /\b(?:to|into|as|in|using|with)\s+(dax|power\s*query|m|sql|python|pandas)\b/.exec(t);
  if (target) {
    const w = target[1];
    return /dax/.test(w) ? 'dax' : /power|^m$/.test(w) ? 'm' : /sql/.test(w) ? 'sql' : 'python';
  }
  return hits.sort((a, b) => a[1] - b[1])[0][0];
}

// ── names, each language its own way ──────────────────────────────────────

export const daxTableName = (t: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(t) ? t : `'${t.replace(/'/g, "''")}'`);
export const daxCol = (t: string, c: string) => `${daxTableName(t)}[${c.replace(/\]/g, ']]')}]`;
export const daxText = (s: string) => `"${s.replace(/"/g, '""')}"`;

export const sqlId = (s: string) => (/^[a-z_][a-z0-9_]*$/.test(s) ? s : `"${s.replace(/"/g, '""')}"`);
export const sqlText = (s: string) => `'${s.replace(/'/g, "''")}'`;

export const mText = (s: string) => `"${s.replace(/"/g, '""')}"`;
const M_KW = new Set(['and', 'as', 'each', 'else', 'error', 'false', 'if', 'in', 'is', 'let', 'meta', 'not', 'null', 'or', 'otherwise', 'section', 'shared', 'then', 'true', 'try', 'type']);
/** A name in M: plain when it can be, #"quoted" otherwise. */
export const mName = (s: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(s) && !M_KW.has(s) ? s : `#${mText(s)}`);
/** A field inside [ ]: spaces are fine there, other symbols need #"…". */
export const mField = (s: string) => (/^[A-Za-z_][A-Za-z0-9_ ]*$/.test(s) && !s.endsWith(' ') && !M_KW.has(s) ? s : `#${mText(s)}`);

export const pyText = (s: string) => JSON.stringify(s);
/** A Python variable from any words: "Order Date" → order_date. */
export const pyVar = (s: string) => {
  const v = s.toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '');
  return !v ? 'value' : /^\d/.test(v) ? `v_${v}` : v;
};
/** A snake_case column name for a new table (SQL and Python): "GL Account" → gl_account. */
export const snake = pyVar;

/** Split SQL into statements on semicolons outside strings and comments. */
export function splitSqlStatements(sql: string): string[] {
  const out: string[] = [];
  let cur = '';
  for (let i = 0; i < sql.length; i++) {
    const ch = sql[i];
    if (ch === "'" || ch === '"') {
      let j = i + 1;
      while (j < sql.length && !(sql[j] === ch && sql[j + 1] !== ch)) j += sql[j] === ch ? 2 : 1;
      cur += sql.slice(i, j + 1); i = j; continue;
    }
    if (ch === '-' && sql[i + 1] === '-') { const j = sql.indexOf('\n', i); const end = j < 0 ? sql.length : j; cur += sql.slice(i, end); i = end - 1; continue; }
    if (ch === '/' && sql[i + 1] === '*') { const j = sql.indexOf('*/', i + 2); const end = j < 0 ? sql.length : j + 2; cur += sql.slice(i, end); i = end - 1; continue; }
    if (ch === ';') { if (stripSqlComments(cur).trim()) out.push(cur.trim()); cur = ''; continue; }
    cur += ch;
  }
  if (stripSqlComments(cur).trim()) out.push(cur.trim());
  return out;
}

export const stripSqlComments = (s: string) => s.replace(/--[^\n]*/g, '').replace(/\/\*[\s\S]*?\*\//g, '');

/** "1,234.5" with at most `dp` decimals. */
export const num = (n: number, dp = 2) => (Number.isFinite(n) ? n.toLocaleString('en-US', { maximumFractionDigits: dp }) : String(n));

/** A rate as a decimal literal without float noise: 9.25% → 0.0925. */
export const rateLiteral = (pct: number) => String(Number((pct / 100).toPrecision(12)));

export function list(parts: string[], last = 'and'): string {
  const p = parts.filter(Boolean);
  return p.length <= 1 ? (p[0] ?? '') : `${p.slice(0, -1).join(', ')} ${last} ${p[p.length - 1]}`;
}
