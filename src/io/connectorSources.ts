// Reading the page-side connectors for a query: files picked on this computer, files at a link,
// and OData feeds. Each read happens only when the user previews, loads or clicks Refresh.

import type { Frame } from '../engine/pipeline';
import type { DataFormat, QuerySource } from '../engine/queries';
import { dataLinkUrl, flattenRecords, jsonRecords, odataEntitySets, odataPage, parseJsonText, parseXml, recordsToGrid, sniffFormat, xmlRecords } from './connectors';
import { gridToFrame, http, resolveHeaders, headersForPage, appendAll } from './rest';
import { parseWebPayload } from './web';
import { dbResultToFrame, httpBridge } from './databases';
import { SqliteFile } from './sqliteFile';
import { readPdfText } from './pdfRead';
import { findPdfTables, pickPdfTable, type PdfTable } from '../engine/pdfTables';

const MAX_ROWS = 1_048_575;

/** Files picked this session, by the key their query names them by (a browser can only read a file the user picked). */
const picked = new Map<string, File>();
const sameFile = (a: File, b: File) => a.name === b.name && a.size === b.size && a.lastModified === b.lastModified;

/**
 * Remember a picked file and return the key a query should keep for it: its name, or, when another
 * file of the same name (from another folder) is already in use, the name with a number, so a
 * refresh never reads the wrong sales.csv.
 */
export function rememberFile(f: File, prefer?: string): string {
  let key = prefer ?? f.name;
  const have = picked.get(key);
  if (have && !sameFile(have, f) && !prefer) {
    let i = 2;
    while (picked.has(`${f.name}#${i}`) && !sameFile(picked.get(`${f.name}#${i}`)!, f)) i++;
    key = `${f.name}#${i}`;
  }
  picked.set(key, f);
  void import('./localFiles').then(m => m.keepFileHandle(f, key)).catch(() => undefined);
  return key;
}
export const fileAvailable = (key: string) => picked.has(key);
/** The key a file source is kept under. */
export const fileKeyOf = (src: { fileName: string; fileKey?: string }) => src.fileKey ?? src.fileName;

export interface ParseOptions { recordsPath?: string; table?: string; expand?: boolean; name?: string; contentType?: string }

/** Bytes of any supported kind into a typed Frame. */
export async function bytesToFrame(bytes: Uint8Array, format: DataFormat, o: ParseOptions, dateOrder: 'dmy' | 'mdy'): Promise<Frame> {
  const text = () => new TextDecoder().decode(bytes);
  switch (format) {
    case 'csv': return gridToFrame(parseWebPayload(text(), o.contentType ?? '', o.name ?? ''), dateOrder);
    case 'json': return recsToFrame(flattenRecords(jsonRecords(parseJsonText(text()), o.recordsPath), { expand: o.expand }), dateOrder);
    case 'xml': return recsToFrame(flattenRecords(xmlRecords(parseXml(text()), o.recordsPath), { expand: o.expand }), dateOrder);
    case 'sqlite': {
      const db = new SqliteFile(bytes);
      const table = o.table || db.tables()[0]?.name;
      if (!table) throw new Error('This database has no tables.');
      return dbResultToFrame(db.read(table, MAX_ROWS));
    }
    case 'parquet': {
      const { parquetBytesToFrame } = await import('./duck');
      const r = await parquetBytesToFrame(bytes, MAX_ROWS);
      // the row cap is said, not hidden: the file has more rows than a sheet holds
      return r.truncated ? { ...r.frame, partial: `Only the first ${r.frame.rows.length.toLocaleString()} of ${r.total.toLocaleString()} rows were read (the most a sheet holds). Open the file as Big Data to work with every row.` } : r.frame;
    }
    case 'pdf': {
      const { tables, notes } = pdfTables(bytes);
      const t = pickPdfTable(tables, o.table);
      if (!t) throw new Error(tables.length ? `This PDF has no ${o.table}. It has ${tables.map(x => x.name).join(', ')}.` : 'No tables were found in this PDF\'s text. A scanned PDF holds pictures of pages, which have no text to read.');
      // pages past the page limit were not read: the table may go on there
      const cut = notes.find(n => /^Only the first/.test(n));
      const f = gridToFrame(t.rows, dateOrder);
      return cut ? { ...f, partial: `${cut} The table may continue on the pages that were not read.` } : f;
    }
    case 'excel': {
      const { fileToFrame } = await import('./sources');
      const name = /\.(xlsx|xlsm|xls|ods)$/i.test(o.name ?? '') ? o.name! : 'download.xlsx';
      return fileToFrame(new File([bytes.slice()], name), dateOrder);
    }
  }
}

function recsToFrame(rows: Record<string, unknown>[] & { partial?: string }, dateOrder: 'dmy' | 'mdy'): Frame {
  if (!rows.length) return rows.partial ? { headers: [], rows: [], partial: rows.partial } : { headers: [], rows: [] };
  const f = gridToFrame(recordsToGrid(rows), dateOrder);
  return rows.partial ? { ...f, partial: rows.partial } : f;
}

/** Tables found in a PDF's text layer, with notes on anything that couldn't be read. */
export function pdfTables(bytes: Uint8Array): { tables: PdfTable[]; pages: number; notes: string[] } {
  const text = readPdfText(bytes);
  return { tables: findPdfTables(text.items), pages: text.pages, notes: text.notes };
}

/** Table names in a SQLite file, for the picker. */
export const sqliteTables = (bytes: Uint8Array) => new SqliteFile(bytes).tables().map(t => t.name);

// ── Links ─────────────────────────────────────────────────────────────────

export interface Download { bytes: Uint8Array; contentType: string; url: string }

/** Download a link. A browser can only read sites that allow it; the desktop app reads text from any site. */
export async function download(input: string): Promise<Download> {
  const url = dataLinkUrl(input);
  let res: Response | null = null;
  try { res = await fetch(url, { cache: 'no-store', redirect: 'follow' }); }
  catch { /* blocked by the site's CORS rules, or offline */ }
  if (res) {
    if (!res.ok) throw new Error(`The site answered ${res.status}${res.statusText ? ` ${res.statusText}` : ''}.${res.status === 401 || res.status === 403 ? ' The link may need a sign-in; use a public or "anyone with the link" share.' : ''}`);
    return { bytes: new Uint8Array(await res.arrayBuffer()), contentType: res.headers.get('content-type') ?? '', url };
  }
  const bridge = httpBridge();
  if (!bridge) throw new Error("The site didn't let MeeBI read it from the browser. Try a public link, or use the MeeBI desktop app, which can read it directly.");
  const r = await bridge.fetch(url, { method: 'GET', headers: {} });
  if (r.status >= 400) throw new Error(`The site answered ${r.status}${r.statusText ? ` ${r.statusText}` : ''}.`);
  return { bytes: new TextEncoder().encode(r.text), contentType: r.headers['content-type'] ?? '', url };
}

export async function linkToFrame(src: Extract<QuerySource, { kind: 'link' }>, dateOrder: 'dmy' | 'mdy', got?: Download): Promise<Frame> {
  const d = got ?? await download(src.url);
  const format = src.format === 'auto' ? sniffFormat(d.bytes, d.contentType, d.url) : src.format;
  if (/^\s*<(!doctype|html)/i.test(new TextDecoder().decode(d.bytes.subarray(0, 200))) && format !== 'xml') {
    throw new Error('The link returned a web page, not data. For Google Sheets use File > Share > Publish to web; for Excel online use a share link that anyone can open.');
  }
  return bytesToFrame(d.bytes, format, { recordsPath: src.recordsPath, table: src.table, expand: src.expand, name: d.url, contentType: d.contentType }, dateOrder);
}

// ── OData ─────────────────────────────────────────────────────────────────

async function odataGet(url: string, headers: Record<string, string>): Promise<unknown> {
  const h = { Accept: 'application/json;odata.metadata=minimal, application/json;q=0.9', ...headers };
  let r = await http(url, 'GET', h);
  if (r.status < 400 && /^\s*</.test(r.text)) {
    // older feeds answer in XML unless asked for JSON
    const u = new URL(url);
    u.searchParams.set('$format', 'json');
    r = await http(u.toString(), 'GET', h);
  }
  if (r.status >= 400) {
    let msg = '';
    try { odataPage(JSON.parse(r.text)); } catch (e) { msg = (e as Error).message; }
    throw new Error(msg.startsWith('The feed said') ? msg : `The feed answered ${r.status}${r.statusText ? ` ${r.statusText}` : ''}${r.status === 401 || r.status === 403 ? '. Check the sign-in header.' : '.'}`);
  }
  try { return JSON.parse(r.text.replace(/^﻿/, '')); }
  catch { throw new Error('The feed did not return OData JSON.'); }
}

/** First page of a feed: its records, or the list of tables when the link is the service root. */
export async function probeOData(src: Extract<QuerySource, { kind: 'odata' }>): Promise<{ sets: string[] } | { count: number; more: boolean; sample: string }> {
  const j = await odataGet(src.url, resolveHeaders(src.url, src.headers));
  const sets = odataEntitySets(j);
  if (sets) return { sets };
  const p = odataPage(j);
  return { count: p.records.length, more: !!p.next, sample: p.records[0] ? JSON.stringify(p.records[0]).slice(0, 200) : '' };
}

export async function fetchODataRecords(src: Extract<QuerySource, { kind: 'odata' }>): Promise<Record<string, unknown>[] & { partial?: string }> {
  const headers = resolveHeaders(src.url, src.headers);
  const out: Record<string, unknown>[] & { partial?: string } = [];
  let url: string | null = src.url;
  const max = Math.max(1, Math.min(100_000, src.maxPages || 1000));
  const asked = new Set<string>();
  let page = 0;
  for (; url && page < max && out.length < MAX_ROWS; page++) {
    if (asked.has(url)) { out.partial = 'The feed sent the same next page twice, so paging stopped there to avoid repeating records. The list may not be complete.'; return out; }
    asked.add(url);
    // keys and tokens go only to the feed's own site, not to a next link on another one
    const j = await odataGet(url, headersForPage(src.url, url, headers));
    if (page === 0 && odataEntitySets(j)) throw new Error('This link is the feed itself. Pick one of its tables.');
    const p = odataPage(j);
    appendAll(out, p.records);
    url = p.next ? new URL(p.next, url).toString() : null;
  }
  if (url) out.partial = out.length >= MAX_ROWS
    ? `Stopped at ${out.length.toLocaleString()} records (the most one load brings in); the feed has more. Add a $filter or $select to the link to bring in less.`
    : `Stopped after ${max.toLocaleString()} pages (the Max pages setting) with ${out.length.toLocaleString()} records; the feed has more. Raise Max pages to bring in the rest.`;
  return out;
}

// ── For readSource ────────────────────────────────────────────────────────

export async function readConnectorSource(src: Extract<QuerySource, { kind: 'file' | 'link' | 'odata' }>, dateOrder: 'dmy' | 'mdy'): Promise<Frame> {
  switch (src.kind) {
    case 'file': {
      // the file as it is on disk now when a handle was kept, else the copy picked this session
      const { reopenLocalFile } = await import('./localFiles');
      const key = fileKeyOf(src);
      const f = (await reopenLocalFile(key).catch(e => { if (picked.has(key)) return null; throw e; })) ?? picked.get(key);
      if (!f) throw new Error(`Pick ${src.fileName} again to refresh: use Locate file in the query editor. A browser can only read a file you pick.`);
      return bytesToFrame(new Uint8Array(await f.arrayBuffer()), src.format, { recordsPath: src.recordsPath, table: src.table, expand: src.expand, name: src.fileName }, dateOrder);
    }
    case 'link': return linkToFrame(src, dateOrder);
    case 'odata': return recsToFrame(flattenRecords(await fetchODataRecords(src), { expand: src.expand }), dateOrder);
  }
}
