// Saved Code studio scripts (DAX, Power Query M, SQL, Python) in exported files:
// a "MeeBI Code" sheet in Excel files (read back in on import), and in a Power BI
// project the DAX queries in the DAX query view, the M as Power Query queries, and
// every script as a file under Code\.

import type { CodeScript, Raw, Sheet, Workbook } from '../engine/types';

export const CODE_SHEET = 'MeeBI Code';
const HEAD = ['Name', 'Language', 'Code', 'Asked in English', 'Saved'];
const LANG_NAME: Record<CodeScript['lang'], string> = { dax: 'DAX', m: 'Power Query (M)', sql: 'SQL', python: 'Python' };
const EXT: Record<CodeScript['lang'], string> = { dax: 'dax', m: 'pq', sql: 'sql', python: 'py' };

/** The rows of the code sheet: one script per row, the code in one cell with its line breaks. */
export function codeSheetRows(scripts: CodeScript[]): Raw[][] {
  return [HEAD, ...scripts.map(s => [s.name, LANG_NAME[s.lang], s.code, s.prompt ?? '', new Date(s.updated).toISOString().slice(0, 16).replace('T', ' ')])];
}

/** Scripts from a sheet written by codeSheetRows, or null when the sheet is something else. */
export function scriptsFromRows(rows: Raw[][]): CodeScript[] | null {
  const head = (rows[0] ?? []).map(v => String(v ?? '').trim().toLowerCase());
  if (head[0] !== 'name' || head[1] !== 'language' || head[2] !== 'code') return null;
  const byName = (v: string): CodeScript['lang'] | null => { const t = v.toLowerCase(); return /dax/.test(t) ? 'dax' : /power query|\bm\b/.test(t) ? 'm' : /sql/.test(t) ? 'sql' : /python|pandas/.test(t) ? 'python' : null; };
  const out: CodeScript[] = [];
  rows.slice(1).forEach((r, i) => {
    const lang = byName(String(r?.[1] ?? '')), code = String(r?.[2] ?? '');
    if (!lang || !code.trim()) return;
    const when = Date.parse(String(r[4] ?? '').replace(' ', 'T'));
    out.push({ id: `code-import-${Date.now().toString(36)}-${i}`, name: String(r[0] ?? '').trim() || `Script ${i + 1}`, lang, code: code.replace(/\r\n/g, '\n'), ...(r[3] ? { prompt: String(r[3]) } : {}), updated: Number.isFinite(when) ? when : Date.now() });
  });
  return out;
}

/** Take the code sheet out of imported sheets: its scripts, and the sheets without it. */
export function takeCodeSheet(sheets: Sheet[]): { sheets: Sheet[]; scripts: CodeScript[] } {
  const i = sheets.findIndex(s => s.name === CODE_SHEET);
  if (i < 0) return { sheets, scripts: [] };
  const scripts = scriptsFromRows(sheets[i].rows as Raw[][]);
  return scripts ? { sheets: sheets.filter((_, j) => j !== i), scripts } : { sheets, scripts: [] };
}

/** Add scripts to a workbook, replacing ones with the same name and language. */
export function mergeScripts(wb: Workbook, scripts: CodeScript[]): Workbook {
  if (!scripts.length) return wb;
  const key = (s: CodeScript) => `${s.lang}:${s.name.toLowerCase()}`;
  const fresh = new Set(scripts.map(key));
  return { ...wb, codeScripts: [...(wb.codeScripts ?? []).filter(s => !fresh.has(key(s))), ...scripts] };
}

const fileSafe = (s: string) => s.replace(/[\\/:*?"<>|]+/g, '-').replace(/\s+/g, ' ').trim().slice(0, 80) || 'Script';
const daxName = (t: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(t) ? t : `'${t.replace(/'/g, "''")}'`);

/** DAX as a query Power BI's DAX query view can run: a lone measure becomes DEFINE … EVALUATE ROW. */
export function daxAsQueryText(code: string, homeTable: string): string {
  if (/\bEVALUATE\b/i.test(code)) return code;
  const m = /^\s*(?:('[^']+'|[A-Za-z_][\w ]*?)?\s*\[([^\]]+)\]|([A-Za-z_][\w %]*?))\s*:?=\s*([\s\S]+)$/.exec(code.replace(/^\s*\/\/.*$/gm, '').trim());
  if (m) {
    const name = (m[2] ?? m[3]).trim();
    return `DEFINE\n    MEASURE ${m[1] ?? daxName(homeTable)}[${name}] =\n        ${m[4].trim().replace(/\n/g, '\n        ')}\nEVALUATE\n    ROW("${name.replace(/"/g, '""')}", [${name}])\n`;
  }
  return `EVALUATE\n    ${/^\s*(SUMMARIZECOLUMNS|FILTER|TOPN|VALUES|ADDCOLUMNS|SELECTCOLUMNS|CALCULATETABLE|DATATABLE|ROW|UNION|CALENDAR|GENERATE)\s*\(/i.test(code) ? code.trim() : `ROW("Value", ${code.trim()})`}\n`;
}

/** M written for MeeBI reads workbook tables with Excel.CurrentWorkbook; in Power BI the table is a query of the same name. */
export function mForPowerBi(code: string): string {
  return code.replace(/Excel\.CurrentWorkbook\(\)\s*\{\s*\[\s*Name\s*=\s*"((?:[^"]|"")*)"\s*\]\s*\}\s*\[\s*Content\s*\]/g, (_, n: string) => `#"${n}"`);
}

/** Power BI project files for the saved scripts. */
export function pbipCodeEntries(wb: Workbook, semanticModelDir: string, root: string): { entries: { path: string; data: string }[]; expressions: { name: string; m: string }[]; notes: string[] } {
  const scripts = wb.codeScripts ?? [];
  const entries: { path: string; data: string }[] = [];
  const expressions: { name: string; m: string }[] = [];
  const notes: string[] = [];
  if (!scripts.length) return { entries, expressions, notes };
  const home = wb.tables[0]?.name ?? 'Table';
  const taken = new Set<string>();
  const unique = (base: string, ext: string) => { let n = `${fileSafe(base)}.${ext}`, k = 2; while (taken.has(n.toLowerCase())) n = `${fileSafe(base)} (${k++}).${ext}`; taken.add(n.toLowerCase()); return n; };
  const daxQueries: string[] = [];
  for (const s of scripts) {
    const file = unique(s.name, EXT[s.lang]);
    const header = s.prompt ? `${s.lang === 'python' ? '#' : s.lang === 'sql' ? '--' : '//'} Asked: ${s.prompt.replace(/\s*\n\s*/g, ' ').slice(0, 300)}\n` : '';
    entries.push({ path: `${root}/Code/${file}`, data: header + s.code + (s.code.endsWith('\n') ? '' : '\n') });
    if (s.lang === 'dax') {
      const q = `${fileSafe(s.name)}.dax`;
      entries.push({ path: `${semanticModelDir}/DAXQueries/${q}`, data: daxAsQueryText(s.code, home) });
      daxQueries.push(q.replace(/\.dax$/, ''));
    }
    if (s.lang === 'm') expressions.push({ name: s.name, m: mForPowerBi(s.code) });
  }
  if (daxQueries.length) {
    notes.push(`DAX QUERIES\r\n  ${daxQueries.length} saved DAX ${daxQueries.length === 1 ? 'query is' : 'queries are'} in the DAX query view (the fourth icon on the left in Power BI Desktop): ${daxQueries.join(', ')}.`);
  }
  if (expressions.length) notes.push(`POWER QUERY\r\n  ${expressions.length} saved Power Query ${expressions.length === 1 ? 'script is a query' : 'scripts are queries'} (connection only, not loaded): ${expressions.map(e => e.name).join(', ')}.\r\n  In Transform data, right-click one and tick Enable load to load it as a table.`);
  const other = scripts.filter(s => s.lang === 'sql' || s.lang === 'python');
  if (other.length) notes.push(`SQL AND PYTHON\r\n  ${other.map(s => `${s.name} (${s.lang === 'sql' ? 'SQL' : 'Python'})`).join(', ')} ${other.length === 1 ? 'is' : 'are'} in the Code folder. Power BI runs Python in a Python visual or Get data > Python script; SQL runs in the database it was written for.`);
  notes.push('CODE\r\n  Every saved script, in every language, is also a file in the Code folder.');
  return { entries, expressions, notes };
}
