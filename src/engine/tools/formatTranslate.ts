// Universal data format translator: read a table out of CSV, TSV, JSON, NDJSON, XML, an HTML table,
// Markdown, SQL INSERT statements or pipe/semicolon text, and write it back as any of those.

import { splitDelimited } from '../../io/pasteParser';
import { htmlTableGrid } from '../../io/htmlTable';
import { cellText, dataSetFromGrid, type Cell, type DataSet } from './tableData';

export type DataFormat = 'csv' | 'tsv' | 'semicolon' | 'pipe' | 'json' | 'ndjson' | 'xml' | 'html' | 'markdown' | 'sql' | 'yaml' | 'fixed';

export const FORMATS: { id: DataFormat; label: string; ext: string; mime: string }[] = [
  { id: 'csv', label: 'CSV (comma)', ext: 'csv', mime: 'text/csv' },
  { id: 'tsv', label: 'TSV (tab)', ext: 'tsv', mime: 'text/tab-separated-values' },
  { id: 'semicolon', label: 'CSV (semicolon, European)', ext: 'csv', mime: 'text/csv' },
  { id: 'pipe', label: 'Pipe separated', ext: 'txt', mime: 'text/plain' },
  { id: 'json', label: 'JSON (list of records)', ext: 'json', mime: 'application/json' },
  { id: 'ndjson', label: 'JSON Lines (one record per line)', ext: 'jsonl', mime: 'application/x-ndjson' },
  { id: 'xml', label: 'XML', ext: 'xml', mime: 'application/xml' },
  { id: 'html', label: 'HTML table', ext: 'html', mime: 'text/html' },
  { id: 'markdown', label: 'Markdown table', ext: 'md', mime: 'text/markdown' },
  { id: 'sql', label: 'SQL INSERT statements', ext: 'sql', mime: 'application/sql' },
  { id: 'yaml', label: 'YAML', ext: 'yaml', mime: 'application/yaml' },
  { id: 'fixed', label: 'Fixed-width text', ext: 'txt', mime: 'text/plain' },
];

/** Best guess at the format of `text` (and of a file named `name`). */
export function sniffFormat(text: string, name = ''): DataFormat {
  const t = text.trim();
  const ext = /\.([a-z0-9]+)$/i.exec(name)?.[1]?.toLowerCase();
  if (ext === 'tsv') return 'tsv';
  if (ext === 'jsonl' || ext === 'ndjson') return 'ndjson';
  if (/^\s*[\[{]/.test(t)) {
    try { JSON.parse(t); return 'json'; } catch { if (t.split('\n').every(l => !l.trim() || /^\s*\{.*\}\s*,?\s*$/.test(l))) return 'ndjson'; }
  }
  if (/^<\?xml|^<[a-z][\w:-]*[\s>]/i.test(t)) return /<table\b/i.test(t) ? 'html' : 'xml';
  if (/^\s*insert\s+into\b/im.test(t)) return 'sql';
  if (/^\|.*\|\s*$/m.test(t) && /^\|?\s*:?-{2,}/m.test(t)) return 'markdown';
  if (/^- \w[\w ]*:/m.test(t) || /^-\s*$/m.test(t)) return 'yaml';
  const first = t.split('\n').slice(0, 5);
  const count = (re: RegExp) => first.map(l => (l.match(re) || []).length);
  const consistent = (n: number[]) => n[0] > 0 && n.every(x => x === n[0]);
  if (consistent(count(/\t/g))) return 'tsv';
  if (consistent(count(/\|/g))) return 'pipe';
  if (consistent(count(/;/g))) return 'semicolon';
  return 'csv';
}

function flatten(o: unknown, prefix = '', out: Record<string, Cell> = {}): Record<string, Cell> {
  if (o === null || typeof o !== 'object') { out[prefix || 'value'] = o as Cell; return out; }
  if (Array.isArray(o)) {
    if (o.every(x => x === null || typeof x !== 'object')) { out[prefix || 'value'] = o.join('; '); return out; }
    o.forEach((x, i) => flatten(x, prefix ? `${prefix}.${i + 1}` : String(i + 1), out));
    return out;
  }
  for (const [k, v] of Object.entries(o as Record<string, unknown>)) flatten(v, prefix ? `${prefix}.${k}` : k, out);
  return out;
}

function fromRecords(name: string, recs: unknown[]): DataSet {
  const flat = recs.map(r => flatten(r));
  const headers: string[] = [];
  flat.forEach(r => Object.keys(r).forEach(k => { if (!headers.includes(k)) headers.push(k); }));
  return { name, headers, rows: flat.map(r => headers.map(h => (r[h] === undefined ? null : r[h]))) };
}

/** Find the array of records inside a JSON value (the value itself, or the first array of objects inside it). */
function recordsIn(v: unknown): unknown[] | null {
  if (Array.isArray(v)) return v;
  if (v && typeof v === 'object') {
    for (const x of Object.values(v as Record<string, unknown>)) { const r = Array.isArray(x) && x.length && typeof x[0] === 'object' ? x : null; if (r) return r; }
    for (const x of Object.values(v as Record<string, unknown>)) { const r = recordsIn(x); if (r) return r; }
    return [v];
  }
  return null;
}

function parseXml(text: string): DataSet {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  if (doc.querySelector('parsererror')) throw new Error('This is not well-formed XML.');
  // the repeating element: the deepest element name that occurs most as siblings
  let best: Element[] = [];
  const walk = (el: Element) => {
    const groups = new Map<string, Element[]>();
    for (const ch of Array.from(el.children)) (groups.get(ch.tagName) ?? groups.set(ch.tagName, []).get(ch.tagName)!).push(ch);
    for (const g of groups.values()) if (g.length > best.length || (g.length === best.length && g.length > 1)) best = g;
    for (const ch of Array.from(el.children)) walk(ch);
  };
  walk(doc.documentElement);
  if (best.length < 2) best = [doc.documentElement];
  const recs = best.map(el => {
    const o: Record<string, Cell> = {};
    for (const a of Array.from(el.attributes)) o[`@${a.name}`] = a.value;
    const kids = Array.from(el.children);
    if (!kids.length) o[el.tagName] = el.textContent?.trim() ?? '';
    const seen = new Map<string, number>();
    for (const k of kids) {
      const n = (seen.get(k.tagName) ?? 0) + 1; seen.set(k.tagName, n);
      const key = n > 1 ? `${k.tagName}_${n}` : k.tagName;
      if (k.children.length) Object.assign(o, Object.fromEntries(Object.entries(flatten(Object.fromEntries(Array.from(k.children).map(c => [c.tagName, c.textContent?.trim() ?? ''])), key))));
      else o[key] = k.textContent?.trim() ?? '';
      for (const a of Array.from(k.attributes)) o[`${key}@${a.name}`] = a.value;
    }
    return o;
  });
  return fromRecords('XML', recs);
}

function parseSql(text: string): DataSet {
  const rows: Cell[][] = [];
  let headers: string[] = [];
  const re = /insert\s+into\s+[`"\[]?([\w.]+)[`"\]]?\s*(?:\(([^)]*)\))?\s*values\s*([\s\S]*?);/gi;
  let m: RegExpExecArray | null;
  let name = 'SQL';
  while ((m = re.exec(text))) {
    name = m[1];
    if (m[2] && !headers.length) headers = m[2].split(',').map(h => h.trim().replace(/^[`"\[]|[`"\]]$/g, ''));
    const tuples = m[3].match(/\((?:[^()']|'(?:[^']|'')*')*\)/g) || [];
    for (const t of tuples) {
      const inner = t.slice(1, -1);
      const cells: Cell[] = [];
      const cre = /\s*(?:'((?:[^']|'')*)'|([^,]+?))\s*(?:,|$)/g;
      let c: RegExpExecArray | null;
      while ((c = cre.exec(inner)) && c[0] !== '') {
        if (c[1] !== undefined) cells.push(c[1].replace(/''/g, "'"));
        else { const v = c[2].trim(); cells.push(/^null$/i.test(v) ? null : /^[-+]?\d+(?:\.\d+)?$/.test(v) ? Number(v) : v); }
        if (cre.lastIndex >= inner.length) break;
      }
      rows.push(cells);
    }
  }
  if (!rows.length) throw new Error('No INSERT … VALUES statements were found.');
  const w = Math.max(...rows.map(r => r.length));
  if (!headers.length) headers = Array.from({ length: w }, (_, i) => `Column ${i + 1}`);
  return { name, headers, rows: rows.map(r => Array.from({ length: headers.length }, (_, i) => r[i] ?? null)) };
}

function parseYaml(text: string): DataSet {
  const recs: Record<string, Cell>[] = [];
  let cur: Record<string, Cell> | null = null;
  for (const raw of text.split('\n')) {
    if (!raw.trim() || raw.trim().startsWith('#')) continue;
    const m = /^(\s*)(-\s+)?([\w .-]+):\s*(.*)$/.exec(raw);
    if (!m) continue;
    if (m[2]) { cur = {}; recs.push(cur); }
    if (!cur) { cur = {}; recs.push(cur); }
    let v = m[4].trim();
    if (v.startsWith('"')) { try { v = JSON.parse(v); } catch { v = v.replace(/^"|"$/g, ''); } } else v = v.replace(/^'|'$/g, '');
    const quoted = m[4].trim().startsWith('"') || m[4].trim().startsWith("'");
    cur[m[3].trim()] = !quoted && (v === '' || v === 'null' || v === '~') ? null : !quoted && /^[-+]?\d+(?:\.\d+)?$/.test(v) ? Number(v) : v;
  }
  if (!recs.length) throw new Error('No list of records was found in the YAML.');
  return fromRecords('YAML', recs);
}

function parseFixed(text: string): DataSet {
  const lines = text.split(/\r?\n/).filter(l => l.trim());
  if (lines.length < 2) throw new Error('Need at least a header line and one row.');
  const w = Math.max(...lines.map(l => l.length));
  // a column boundary is a character position that is blank on every line
  const blank = Array.from({ length: w }, (_, i) => lines.every(l => (l[i] ?? ' ') === ' '));
  const cuts: number[] = [0];
  for (let i = 1; i < w; i++) if (!blank[i] && blank[i - 1]) cuts.push(i);
  const grid = lines.map(l => cuts.map((c, k) => l.slice(c, cuts[k + 1] ?? w).trim()));
  return dataSetFromGrid('Fixed width', grid);
}

/** Read `text` as a table. `format` defaults to a guess from the text. */
export function parseData(text: string, format?: DataFormat, name = 'Data'): DataSet {
  const t = text.replace(/^﻿/, '');
  const f = format ?? sniffFormat(t);
  const guessNumbers = (ds: DataSet): DataSet => ({ ...ds, rows: ds.rows.map(r => r.map(c => (typeof c === 'string' && /^[-+]?\d+(?:\.\d+)?$/.test(c.trim()) && !/^[-+]?0\d/.test(c.trim()) && c.trim().length < 16 ? Number(c) : c))) });
  switch (f) {
    case 'csv': case 'tsv': case 'semicolon': case 'pipe': {
      const d = f === 'csv' ? ',' : f === 'tsv' ? '\t' : f === 'semicolon' ? ';' : '|';
      const grid = splitDelimited(t, d).filter(r => r.some(c => c.trim() !== ''));
      return guessNumbers(dataSetFromGrid(name, grid));
    }
    case 'json': {
      const recs = recordsIn(JSON.parse(t));
      if (!recs) throw new Error('That JSON does not hold a list of records.');
      if (recs.every(r => Array.isArray(r))) return dataSetFromGrid(name, recs as unknown[][]);
      return fromRecords(name, recs);
    }
    case 'ndjson': return fromRecords(name, t.split(/\r?\n/).map(l => l.trim().replace(/,$/, '')).filter(Boolean).map(l => JSON.parse(l)));
    case 'xml': return { ...parseXml(t), name };
    case 'html': {
      const g = htmlTableGrid(t);
      if (!g) throw new Error('No <table> was found in that HTML.');
      return guessNumbers(dataSetFromGrid(name, g.cells));
    }
    case 'markdown': {
      const rows = t.split(/\r?\n/).map(l => l.trim()).filter(l => l.startsWith('|')).map(l => l.replace(/^\||\|$/g, '').split('|').map(c => c.trim())).filter(r => !r.every(c => /^:?-{2,}:?$/.test(c)));
      return guessNumbers(dataSetFromGrid(name, rows));
    }
    case 'sql': return parseSql(t);
    case 'yaml': return { ...parseYaml(t), name };
    case 'fixed': return guessNumbers(parseFixed(t));
  }
}

const xmlName = (h: string, i: number) => { const n = h.trim().replace(/[^\w.-]+/g, '_').replace(/^([^A-Za-z_])/, '_$1'); return n || `col${i + 1}`; };
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const sqlId = (s: string) => `"${s.replace(/"/g, '""')}"`;
const delim = (cells: Cell[][], d: string, quoteAll = false) => cells.map(r => r.map(c => {
  const t = cellText(c);
  return quoteAll || t.includes(d) || /["\n\r]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t;
}).join(d)).join('\n');

/** Write `ds` in `format`. */
export function writeData(ds: DataSet, format: DataFormat, opts: { table?: string; decimalComma?: boolean } = {}): string {
  const { headers, rows } = ds;
  const table = opts.table || ds.name.replace(/\W+/g, '_') || 'data';
  switch (format) {
    case 'csv': return delim([headers, ...rows], ',');
    case 'tsv': return delim([headers, ...rows].map(r => r.map(c => cellText(c).replace(/[\t\n\r]+/g, ' '))), '\t');
    case 'semicolon': return delim([headers, ...rows].map(r => r.map(c => (typeof c === 'number' ? String(c).replace('.', ',') : c))), ';');
    case 'pipe': return delim([headers, ...rows], '|');
    case 'json': return JSON.stringify(rows.map(r => Object.fromEntries(headers.map((h, i) => [h, r[i] ?? null]))), null, 2);
    case 'ndjson': return rows.map(r => JSON.stringify(Object.fromEntries(headers.map((h, i) => [h, r[i] ?? null])))).join('\n');
    case 'xml': return `<?xml version="1.0" encoding="UTF-8"?>\n<rows>\n${rows.map(r => `  <row>\n${headers.map((h, i) => `    <${xmlName(h, i)}>${esc(cellText(r[i]))}</${xmlName(h, i)}>`).join('\n')}\n  </row>`).join('\n')}\n</rows>`;
    case 'html': return `<table>\n  <thead>\n    <tr>${headers.map(h => `<th>${esc(h)}</th>`).join('')}</tr>\n  </thead>\n  <tbody>\n${rows.map(r => `    <tr>${headers.map((_, i) => `<td>${esc(cellText(r[i]))}</td>`).join('')}</tr>`).join('\n')}\n  </tbody>\n</table>`;
    case 'markdown': {
      const w = headers.map((h, i) => Math.max(h.length, 3, ...rows.map(r => cellText(r[i]).length)));
      const line = (cs: string[]) => `| ${cs.map((c, i) => c.replace(/\|/g, '\\|').padEnd(w[i])).join(' | ')} |`;
      return [line(headers), `| ${w.map(x => '-'.repeat(x)).join(' | ')} |`, ...rows.map(r => line(headers.map((_, i) => cellText(r[i]))))].join('\n');
    }
    case 'sql': {
      const cols = headers.map(sqlId).join(', ');
      const lit = (c: Cell) => (c === null || c === '' ? 'NULL' : typeof c === 'number' ? String(c) : typeof c === 'boolean' ? (c ? '1' : '0') : `'${String(c).replace(/'/g, "''")}'`);
      return rows.map(r => `INSERT INTO ${sqlId(table)} (${cols}) VALUES (${headers.map((_, i) => lit(r[i] ?? null)).join(', ')});`).join('\n');
    }
    case 'yaml': {
      const q = (c: Cell) => (c === null || c === '' ? 'null' : typeof c === 'number' ? String(c) : /^[\w .@/-]+$/.test(String(c)) && !/^(true|false|null|yes|no|\d)/i.test(String(c)) ? String(c) : JSON.stringify(String(c)));
      return rows.map(r => headers.map((h, i) => `${i === 0 ? '- ' : '  '}${h}: ${q(r[i] ?? null)}`).join('\n')).join('\n');
    }
    case 'fixed': {
      const w = headers.map((h, i) => Math.max(h.length, ...rows.map(r => cellText(r[i]).length)));
      return [headers, ...rows].map(r => r.map((c, i) => cellText(c).padEnd(w[i])).join('  ').trimEnd()).join('\n');
    }
  }
}
