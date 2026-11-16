// Parsing for the connectors that run in the page: nested JSON, XML, OData feeds and the share
// links of Excel online and Google Sheets. Everything here is plain functions on text and values,
// so it works the same in the browser, the desktop app and the tests.

import { getPath } from './rest';
import { normalizeWebUrl } from './web';

import type { DataFormat } from '../engine/queries';
export type { DataFormat };

export const FORMAT_LABEL: Record<DataFormat, string> = { csv: 'CSV or text', json: 'JSON', xml: 'XML', parquet: 'Parquet', excel: 'Excel', sqlite: 'SQLite', pdf: 'PDF' };

// ── Nested JSON ───────────────────────────────────────────────────────────

type Rec = Record<string, unknown>;
const isObj = (v: unknown): v is Rec => !!v && typeof v === 'object' && !Array.isArray(v);
const isObjList = (v: unknown): v is unknown[] => Array.isArray(v) && v.length > 0 && v.some(isObj);
const MAX_DEPTH = 8;
const MAX_ROWS = 2_000_000;

function scalarText(v: unknown): unknown {
  if (v === null || v === undefined) return null;
  if (Array.isArray(v)) return v.every(x => x === null || typeof x !== 'object') ? v.filter(x => x !== null && x !== undefined).join(', ') : JSON.stringify(v);
  if (typeof v === 'object') return JSON.stringify(v);
  return v;
}

/** Paths ("a.b") of lists of records inside one record, without going into those lists. */
function listPaths(r: Rec, prefix = '', depth = 0, out: Map<string, number> = new Map()): Map<string, number> {
  for (const [k, v] of Object.entries(r)) {
    const key = prefix ? `${prefix}.${k}` : k;
    if (isObjList(v)) out.set(key, (out.get(key) ?? 0) + v.length);
    else if (isObj(v) && depth < MAX_DEPTH) listPaths(v, key, depth + 1, out);
  }
  return out;
}

/** The list worth turning into rows: found in the most records, then the longest. */
function pickList(recs: Rec[]): string | null {
  const seen = new Map<string, { n: number; len: number }>();
  for (const r of recs.slice(0, 5000)) for (const [p, len] of listPaths(r)) { const s = seen.get(p) ?? { n: 0, len: 0 }; s.n++; s.len += len; seen.set(p, s); }
  let best: string | null = null;
  let bs = { n: 0, len: 0 };
  for (const [p, s] of seen) if (s.n > bs.n || (s.n === bs.n && s.len > bs.len)) { best = p; bs = s; }
  return best;
}

/** A column name not yet used in this row: a field literally called "a.b" and a nested a → b both keep their value. */
function freeKey(out: Rec, key: string): string {
  if (!(key in out)) return key;
  let i = 2;
  while (`${key} (${i})` in out) i++;
  return `${key} (${i})`;
}

function flatOne(r: Rec, skip: string | null, prefix = '', out: Rec = {}, depth = 0): Rec {
  for (const [k, v] of Object.entries(r)) {
    const key = prefix ? `${prefix}.${k}` : k;
    if (key === skip) continue;
    if (isObj(v) && depth < MAX_DEPTH && Object.keys(v).length) flatOne(v, skip, key, out, depth + 1);
    else out[freeKey(out, key)] = scalarText(v);
  }
  return out;
}

/**
 * Records with nested objects and lists, as flat rows: { customer: { name } } becomes a
 * "customer.name" column, and one list of records (say each order's lines) becomes one row per
 * item with the parent's columns repeated, the way Power Query's Expand works. Lists of plain
 * values are joined with commas; other lists stay as JSON text.
 */
export function flattenRecords(input: unknown[], opts: { expand?: boolean } = {}): Rec[] & { partial?: string } {
  const out: Rec[] & { partial?: string } = flattenInto(input, opts);
  // the rows stop at the cap: say so, with the records that were left out
  const upstream = (input as { partial?: string }).partial;
  if (out.length >= MAX_ROWS) out.partial = `Expanding the nested lists made more than ${MAX_ROWS.toLocaleString()} rows, so only the first ${MAX_ROWS.toLocaleString()} were kept. Turn off Expand nested lists, or pick a smaller records path.`;
  if (upstream) out.partial = out.partial ? `${upstream} ${out.partial}` : upstream;
  return out;
}

/** Rows over this many are not made by expanding nested lists. */
export const MAX_EXPANDED_ROWS = MAX_ROWS;

function flattenInto(input: unknown[], opts: { expand?: boolean }): Rec[] {
  const recs = input.map(r => (isObj(r) ? r : { value: r }));
  const list = opts.expand === false ? null : pickList(recs);
  const out: Rec[] = [];
  for (const r of recs) {
    const base = flatOne(r, list);
    const items = list ? getPath(r, list) : undefined;
    if (!list || !Array.isArray(items) || !items.length) { out.push(base); }
    else {
      // items can hold lists of their own: expand those one level down the same way
      for (const child of flattenInto(items, opts)) {
        const row: Rec = { ...base };
        for (const [k, v] of Object.entries(child)) row[freeKey(row, `${list}.${k}`)] = v;
        out.push(row);
        if (out.length >= MAX_ROWS) return out;
      }
    }
    if (out.length >= MAX_ROWS) break;
  }
  return out;
}

/** Flat rows as a text grid, header row first (columns in the order they first appear). */
export function recordsToGrid(rows: Rec[]): string[][] {
  const headers: string[] = [];
  const seen = new Set<string>();
  for (const r of rows) for (const k of Object.keys(r)) if (!seen.has(k)) { seen.add(k); headers.push(k); }
  const cell = (v: unknown) => (v === null || v === undefined ? '' : typeof v === 'object' ? JSON.stringify(v) : String(v));
  return [headers, ...rows.map(r => headers.map(h => cell(r[h])))];
}

/** The list of records in a JSON document: at `path` when given, else the biggest list (or the document itself). */
export function jsonRecords(j: unknown, path?: string): unknown[] {
  const at = path?.trim() ? getPath(j, path.trim()) : j;
  if (path?.trim() && at === undefined) throw new Error(`"${path}" was not found in the file.`);
  if (Array.isArray(at)) return at;
  if (isObj(at)) {
    let best: unknown[] | null = null;
    const walk = (v: unknown, depth: number) => {
      if (Array.isArray(v)) { if (!best || v.length > best.length) best = v; return; }
      if (isObj(v) && depth < MAX_DEPTH) for (const x of Object.values(v)) walk(x, depth + 1);
    };
    for (const v of Object.values(at)) walk(v, 0);
    const found = best as unknown[] | null;
    return found && found.length > 1 ? found : [at];
  }
  if (at === null || at === undefined) return [];
  return [at];
}

/** JSON text, or JSON Lines (one record per line). */
export function parseJsonText(text: string): unknown {
  const t = text.replace(/^﻿/, '').trim();
  try { return JSON.parse(t); }
  catch (e) {
    const lines = t.split(/\r?\n/).filter(l => l.trim());
    if (lines.length > 1 && lines.every(l => /^\s*[[{]/.test(l))) {
      try { return lines.map(l => JSON.parse(l)); } catch { /* fall through to the first error */ }
    }
    throw new Error(`The file is not valid JSON: ${(e as Error).message}`);
  }
}

// ── XML ───────────────────────────────────────────────────────────────────

export interface XmlNode { name: string; attrs: Record<string, string>; children: XmlNode[]; text: string }

const ENTITY: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
const decodeEntities = (s: string) => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e: string) => {
  if (e[0] === '#') { const n = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10); return Number.isFinite(n) ? String.fromCodePoint(n) : m; }
  return ENTITY[e] ?? m;
});
const localName = (n: string) => n.slice(n.indexOf(':') + 1);

/** A small XML reader: elements, attributes, text and CDATA (namespace prefixes dropped). */
export function parseXml(text: string): XmlNode {
  const s = text.replace(/^﻿/, '');
  const root: XmlNode = { name: '#document', attrs: {}, children: [], text: '' };
  const stack: XmlNode[] = [root];
  let i = 0;
  const fail = (msg: string): never => { throw new Error(`The XML could not be read: ${msg} (near character ${i}).`); };
  while (i < s.length) {
    const lt = s.indexOf('<', i);
    const top = stack[stack.length - 1];
    if (lt < 0) { top.text += decodeEntities(s.slice(i)); break; }
    if (lt > i) top.text += decodeEntities(s.slice(i, lt));
    i = lt;
    if (s.startsWith('<!--', i)) { const e = s.indexOf('-->', i + 4); if (e < 0) fail('a comment is not closed'); i = e + 3; continue; }
    if (s.startsWith('<![CDATA[', i)) { const e = s.indexOf(']]>', i + 9); if (e < 0) fail('a CDATA section is not closed'); top.text += s.slice(i + 9, e); i = e + 3; continue; }
    if (s.startsWith('<?', i)) { const e = s.indexOf('?>', i + 2); if (e < 0) fail('a declaration is not closed'); i = e + 2; continue; }
    if (s.startsWith('<!', i)) {
      // DOCTYPE, possibly with an internal subset in [ ]
      let depth = 0, j = i + 2;
      for (; j < s.length; j++) { const c = s[j]; if (c === '[') depth++; else if (c === ']') depth--; else if (c === '>' && depth <= 0) break; }
      i = j + 1; continue;
    }
    if (s[i + 1] === '/') {
      const e = s.indexOf('>', i);
      if (e < 0) fail('a closing tag is not finished');
      const name = localName(s.slice(i + 2, e).trim());
      if (stack.length < 2 || stack[stack.length - 1].name !== name) fail(`</${name}> does not match an open tag`);
      stack.pop();
      i = e + 1; continue;
    }
    // start tag
    const m = /^<([^\s/>]+)/.exec(s.slice(i, i + 300));
    if (!m) fail('a tag has no name');
    const node: XmlNode = { name: localName(m![1]), attrs: {}, children: [], text: '' };
    let j = i + m![0].length;
    for (;;) {
      while (j < s.length && /\s/.test(s[j])) j++;
      if (j >= s.length) fail('a tag is not closed');
      if (s[j] === '>' || (s[j] === '/' && s[j + 1] === '>')) break;
      const a = /^([^\s=/>]+)\s*(?:=\s*("([^"]*)"|'([^']*)'|([^\s>]+)))?/.exec(s.slice(j, j + 10000));
      if (!a) fail('an attribute could not be read');
      const an = a![1];
      if (an !== 'xmlns' && !an.startsWith('xmlns:')) node.attrs[localName(an)] = decodeEntities(a![3] ?? a![4] ?? a![5] ?? '');
      j += a![0].length;
    }
    top.children.push(node);
    if (s[j] === '/') { i = j + 2; continue; }
    stack.push(node);
    i = j + 1;
  }
  if (stack.length > 1) throw new Error(`The XML could not be read: <${stack[stack.length - 1].name}> is never closed.`);
  if (!root.children.length) throw new Error('The XML has no elements.');
  return root;
}

/** An element as a JSON-like value: plain text, or an object of attributes and child elements (repeated ones as a list). */
export function xmlToValue(n: XmlNode): unknown {
  const text = n.text.trim();
  if (!n.children.length && !Object.keys(n.attrs).length) return text;
  const o: Rec = { ...n.attrs };
  const groups = new Map<string, unknown[]>();
  for (const c of n.children) { const g = groups.get(c.name) ?? []; g.push(xmlToValue(c)); groups.set(c.name, g); }
  for (const [name, vs] of groups) o[name] = vs.length > 1 ? vs : vs[0];
  if (text) o[n.children.length ? 'text' : 'value'] = text;
  return o;
}

function* walkXml(n: XmlNode): Generator<XmlNode> { yield n; for (const c of n.children) yield* walkXml(c); }

/** The repeating elements that make the rows: by name when given, else the most repeated child element. */
export function xmlRecords(doc: XmlNode, path?: string): unknown[] {
  const want = path?.trim().split(/[/.]/).filter(Boolean).pop();
  if (want) {
    const found = [...walkXml(doc)].filter(n => n.name === want && n !== doc);
    if (!found.length) throw new Error(`No <${want}> elements were found in the XML.`);
    return found.map(xmlToValue);
  }
  let best: { parent: XmlNode; name: string; n: number; depth: number } | null = null;
  const visit = (p: XmlNode, depth: number) => {
    const counts = new Map<string, number>();
    for (const c of p.children) counts.set(c.name, (counts.get(c.name) ?? 0) + 1);
    for (const [name, n] of counts) if (n >= 2 && (!best || n > best.n || (n === best.n && depth > best.depth))) best = { parent: p, name, n, depth };
    for (const c of p.children) visit(c, depth + 1);
  };
  visit(doc, 0);
  const b = best as { parent: XmlNode; name: string } | null;
  if (!b) { const top = doc.children[0]; return [xmlToValue(top)].map(v => (isObj(v) ? v : { [top.name]: v })); }
  return b.parent.children.filter(c => c.name === b.name).map(c => { const v = xmlToValue(c); return isObj(v) ? v : { [b.name]: v }; });
}

// ── OData ─────────────────────────────────────────────────────────────────

const MS_DATE = /^\/Date\((-?\d+)(?:[+-]\d{4})?\)\/$/;

/** One OData record as plain values: no metadata, no links to other tables, /Date(ms)/ as ISO text. */
export function cleanODataRecord(r: Rec): Rec {
  const o: Rec = {};
  for (const [k, v] of Object.entries(r)) {
    if (k === '__metadata' || k.startsWith('@odata.') || k.startsWith('odata.') || k.includes('@odata.')) continue;
    if (isObj(v) && '__deferred' in v) continue;
    if (typeof v === 'string' && MS_DATE.test(v)) { o[k] = new Date(Number(MS_DATE.exec(v)![1])).toISOString().replace(/\.000Z$|Z$/, ''); continue; }
    if (isObj(v) && Array.isArray((v as { results?: unknown }).results)) { o[k] = ((v as { results: unknown[] }).results).map(x => (isObj(x) ? cleanODataRecord(x) : x)); continue; }
    o[k] = isObj(v) ? cleanODataRecord(v) : v;
  }
  return o;
}

/** Records and the next page link from one OData response (v4, v3 JSON light or v2 verbose). */
export function odataPage(j: unknown): { records: Rec[]; next: string | null } {
  if (!isObj(j)) throw new Error('The feed did not return OData JSON.');
  const d = j.d;
  let recs: unknown[];
  let next: unknown = j['@odata.nextLink'] ?? j['odata.nextLink'];
  if (Array.isArray(j.value)) recs = j.value;
  else if (isObj(d) && Array.isArray(d.results)) { recs = d.results; next = d.__next ?? next; }
  else if (Array.isArray(d)) recs = d;
  else if (isObj(d)) recs = [d];
  else if (isObj(j.error)) { const m = j.error.message; throw new Error(`The feed said: ${isObj(m) ? String(m.value) : String(m)}`); }
  else recs = [j];
  return { records: recs.filter(isObj).map(cleanODataRecord), next: typeof next === 'string' && next ? next : null };
}

/** A service document lists the feed's tables (entity sets) instead of records. */
export function odataEntitySets(j: unknown): string[] | null {
  if (!isObj(j)) return null;
  if (Array.isArray(j.value) && typeof j['@odata.context'] === 'string' && /\$metadata$/.test(j['@odata.context'] as string)) {
    return (j.value as Rec[]).filter(v => isObj(v) && (v.kind === undefined || v.kind === 'EntitySet')).map(v => String(v.url ?? v.name));
  }
  if (isObj(j.d) && Array.isArray((j.d as Rec).EntitySets)) return ((j.d as Rec).EntitySets as unknown[]).map(String);
  return null;
}

// ── Links ─────────────────────────────────────────────────────────────────

const b64url = (s: string) => btoa(String.fromCharCode(...new TextEncoder().encode(s))).replace(/=+$/, '').replace(/\+/g, '-').replace(/\//g, '_');

/**
 * Turn share links into links that return the file: Google Sheets published to the web (as CSV),
 * Excel online on OneDrive and SharePoint (as the .xlsx file), and everything normalizeWebUrl knows.
 */
export function dataLinkUrl(input: string): string {
  let url = input.trim();
  if (!/^https?:\/\//i.test(url)) url = 'https://' + url;
  // Google Sheets "Publish to web": /spreadsheets/d/e/<id>/pubhtml (or /pub) gives CSV with output=csv
  const pub = /^https:\/\/docs\.google\.com\/spreadsheets\/d\/e\/([\w-]+)\/pub(?:html)?(?:\?([^#]*))?/i.exec(url);
  if (pub) {
    const q = new URLSearchParams(pub[2] ?? '');
    q.delete('output'); q.set('output', 'csv');
    if (q.get('gid') && !q.get('single')) q.set('single', 'true');
    return `https://docs.google.com/spreadsheets/d/e/${pub[1]}/pub?${q.toString()}`;
  }
  // OneDrive personal short links (1drv.ms) and file pages go through the sharing API, which returns the file
  if (/^https:\/\/1drv\.ms\//i.test(url) || (/^https:\/\/onedrive\.live\.com\//i.test(url) && !/\/download/i.test(url))) {
    return `https://api.onedrive.com/v1.0/shares/u!${b64url(url)}/root/content`;
  }
  // SharePoint and OneDrive for work: a sharing link downloads with download=1
  if (/^https:\/\/[^/]+\.sharepoint\.com\//i.test(url)) {
    const u = new URL(url);
    if (/\/:[a-z]:\//i.test(u.pathname) || /\/_layouts\/15\/(Doc|download)\.aspx/i.test(u.pathname)) {
      if (/\/_layouts\/15\/Doc\.aspx/i.test(u.pathname)) { u.pathname = u.pathname.replace(/Doc\.aspx$/i, 'download.aspx'); u.searchParams.delete('action'); }
      else u.searchParams.set('download', '1');
      return u.toString();
    }
  }
  return normalizeWebUrl(url);
}

/** Which kind of data a link or file holds: from its first bytes, then its type and name. */
export function sniffFormat(bytes: Uint8Array, contentType = '', name = ''): DataFormat {
  const head = String.fromCharCode(...bytes.subarray(0, 16));
  if (head.startsWith('PAR1')) return 'parquet';
  if (head.startsWith('%PDF')) return 'pdf';
  if (head.startsWith('SQLite format 3')) return 'sqlite';
  if (head.startsWith('PK\u0003\u0004') || (bytes[0] === 0xd0 && bytes[1] === 0xcf)) return 'excel';
  const ct = contentType.toLowerCase();
  const n = name.toLowerCase().replace(/[?#].*$/, '');
  if (/json/.test(ct) || /\.(json|jsonl|ndjson)$/.test(n)) return 'json';
  if (/xml|atom/.test(ct) || /\.xml$/.test(n)) return 'xml';
  if (/\.parquet$/.test(n)) return 'parquet';
  if (/\.(xlsx|xlsm|xlsb|xls|xltx|xltm|xlt|xlam|ods|ots|fods|numbers|dbf|slk|sylk|dif|wk[1-4]|wks|wq[12]|qpw|eth)$/.test(n)) return 'excel';
  if (/\.(sqlite|sqlite3|db|db3)$/.test(n)) return 'sqlite';
  const text = new TextDecoder().decode(bytes.subarray(0, 2000)).replace(/^﻿/, '').trimStart();
  if (/^[[{]/.test(text)) return 'json';
  if (/^<\?xml|^<[A-Za-z]/.test(text) && !/^<(!doctype|html)/i.test(text)) return 'xml';
  return 'csv';
}

export function formatFromName(name: string): DataFormat | null {
  const n = name.toLowerCase();
  if (/\.(json|jsonl|ndjson)$/.test(n)) return 'json';
  if (/\.xml$/.test(n)) return 'xml';
  if (/\.(parquet|pq)$/.test(n)) return 'parquet';
  if (/\.(sqlite|sqlite3|db|db3|s3db|sl3)$/.test(n)) return 'sqlite';
  if (/\.(xlsx|xlsm|xlsb|xls|xltx|xltm|xlt|xlam|ods|ots|fods|numbers|dbf|slk|sylk|dif|wk[1-4]|wks|wq[12]|qpw|eth)$/.test(n)) return 'excel';
  if (/\.(csv|tsv|txt|prn)$/.test(n)) return 'csv';
  if (/\.pdf$/.test(n)) return 'pdf';
  return null;
}
