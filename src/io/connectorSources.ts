// Reading the page-side connectors for a query: files picked on this computer, files at a link,
// and OData feeds. Each read happens only when the user previews, loads or clicks Refresh.

import type { Frame } from '../engine/pipeline';
import type { DataFormat, QuerySource } from '../engine/queries';
import { dataLinkUrl, flattenRecords, jsonRecords, odataEntitySets, odataPage, parseJsonText, parseXml, recordsToGrid, sniffFormat, xmlRecords } from './connectors';
import { gridToFrame, http, resolveHeaders } from './rest';
import { parseWebPayload } from './web';
import { dbResultToFrame, httpBridge } from './databases';
import { SqliteFile } from './sqliteFile';
import { readPdfText } from './pdfRead';
import { findPdfTables, pickPdfTable, type PdfTable } from '../engine/pdfTables';

const MAX_ROWS = 1_048_575;

/** Files picked this session, by name (a browser can only read a file the user picked). */
const picked = new Map<string, File>();
export const rememberFile = (f: File) => picked.set(f.name, f);
export const fileAvailable = (name: string) => picked.has(name);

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
      return (await parquetBytesToFrame(bytes, MAX_ROWS)).frame;
    }
    case 'pdf': {
      const { tables } = pdfTables(bytes);
      const t = pickPdfTable(tables, o.table);
      if (!t) throw new Error(tables.length ? `This PDF has no ${o.table}. It has ${tables.map(x => x.name).join(', ')}.` : 'No tables were found in this PDF\'s text. A scanned PDF holds pictures of pages, which have no text to read.');
      return gridToFrame(t.rows, dateOrder);
    }
    case 'excel': {
      const { fileToFrame } = await import('./sources');
      const name = /\.(xlsx|xlsm|xls|ods)$/i.test(o.name ?? '') ? o.name! : 'download.xlsx';
      return fileToFrame(new File([bytes.slice()], name), dateOrder);
    }
  }
}

function recsToFrame(rows: Record<string, unknown>[], dateOrder: 'dmy' | 'mdy'): Frame {
  if (!rows.length) return { headers: [], rows: [] };
  return gridToFrame(recordsToGrid(rows), dateOrder);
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

export async function fetchODataRecords(src: Extract<QuerySource, { kind: 'odata' }>): Promise<Record<string, unknown>[]> {
  const headers = resolveHeaders(src.url, src.headers);
  const out: Record<string, unknown>[] = [];
  let url: string | null = src.url;
  const max = Math.max(1, Math.min(100_000, src.maxPages || 1000));
  for (let page = 0; url && page < max && out.length < MAX_ROWS; page++) {
    const j = await odataGet(url, headers);
    if (page === 0 && odataEntitySets(j)) throw new Error('This link is the feed itself. Pick one of its tables.');
    const p = odataPage(j);
    out.push(...p.records);
    url = p.next ? new URL(p.next, url).toString() : null;
  }
  return out;
}

// ── For readSource ────────────────────────────────────────────────────────

export async function readConnectorSource(src: Extract<QuerySource, { kind: 'file' | 'link' | 'odata' }>, dateOrder: 'dmy' | 'mdy'): Promise<Frame> {
  switch (src.kind) {
    case 'file': {
      // the file as it is on disk now when a handle was kept, else the copy picked this session
      const { reopenLocalFile } = await import('./localFiles');
      const f = (await reopenLocalFile(src.fileName).catch(e => { if (picked.has(src.fileName)) return null; throw e; })) ?? picked.get(src.fileName);
      if (!f) throw new Error(`Pick ${src.fileName} again to refresh: use Locate file in the query editor. A browser can only read a file you pick.`);
      return bytesToFrame(new Uint8Array(await f.arrayBuffer()), src.format, { recordsPath: src.recordsPath, table: src.table, expand: src.expand, name: src.fileName }, dateOrder);
    }
    case 'link': return linkToFrame(src, dateOrder);
    case 'odata': return recsToFrame(flattenRecords(await fetchODataRecords(src), { expand: src.expand }), dateOrder);
  }
}
