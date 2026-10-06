// REST and GraphQL connectors: any JSON API, with headers (API keys, tokens),
// POST bodies, a path to the list of records, and automatic paging (page
// numbers, offsets, cursors or "next" links). Pages are fetched only when the
// user previews, loads or clicks Refresh; nothing refreshes on its own.

import type { QuerySource, HttpHeader, Paging } from '../engine/queries';
import type { Frame } from '../engine/pipeline';
import { flatten, findRows } from './web';
import { typeGrid, detectDateOrder } from './csv';
import { httpBridge } from './databases';

/** API keys typed this session. Keyed by host + header name; never saved in the file. */
const secrets = new Map<string, string>();
const secretKey = (url: string, header: string) => { try { return `${new URL(url).host}|${header.toLowerCase()}`; } catch { return `${url}|${header.toLowerCase()}`; } };

export function rememberSecret(url: string, h: HttpHeader) { if (h.secret && h.value) secrets.set(secretKey(url, h.name), h.value); }
export const hasSecret = (url: string, name: string) => secrets.has(secretKey(url, name));

/** Headers as they are saved: secret values blanked. */
export function headersForSaving(url: string, hs: HttpHeader[]): HttpHeader[] {
  return hs.filter(h => h.name.trim()).map(h => { rememberSecret(url, h); return h.secret ? { name: h.name.trim(), value: '', secret: true } : { name: h.name.trim(), value: h.value }; });
}

export function resolveHeaders(url: string, hs: HttpHeader[]): Record<string, string> {
  const out: Record<string, string> = {};
  for (const h of hs) {
    if (!h.name.trim()) continue;
    const v = h.value || (h.secret ? secrets.get(secretKey(url, h.name)) : '') || '';
    if (h.secret && !v) throw new Error(`Enter the value for the ${h.name} header again. Secret values are kept only until MeeBI is closed and are not saved in the file.`);
    out[h.name.trim()] = v;
  }
  return out;
}

/** Read "data.items", "data.items[0].rows" or "results" from a JSON value. */
export function getPath(obj: unknown, path: string): unknown {
  let cur: unknown = obj;
  for (const part of path.replace(/\[(\d+)\]/g, '.$1').split('.').map(p => p.trim()).filter(Boolean)) {
    if (cur === null || cur === undefined || typeof cur !== 'object') return undefined;
    cur = (cur as Record<string, unknown>)[part];
  }
  return cur;
}

export interface HttpResult { status: number; statusText: string; headers: Record<string, string>; text: string }

export async function http(url: string, method: string, headers: Record<string, string>, body?: string): Promise<HttpResult> {
  const bridge = httpBridge();
  if (bridge) return bridge.fetch(url, { method, headers, body });
  let res: Response;
  try { res = await fetch(url, { method, headers, body: method === 'GET' ? undefined : body, cache: 'no-store', redirect: 'follow' }); }
  catch { throw new Error("The API didn't allow MeeBI to read it from the browser (it may not allow other websites). It will work in the MeeBI desktop app, or use a public link."); }
  const h: Record<string, string> = {};
  res.headers.forEach((v, k) => { h[k.toLowerCase()] = v; });
  return { status: res.status, statusText: res.statusText, headers: h, text: await res.text() };
}

function parseJson(r: HttpResult): unknown {
  if (r.status >= 400) throw new Error(`The API answered ${r.status}${r.statusText ? ` ${r.statusText}` : ''}${r.status === 401 || r.status === 403 ? '. Check the API key or token in the headers.' : '.'}`);
  try { return JSON.parse(r.text.replace(/^﻿/, '')); }
  catch { throw new Error('The API did not return JSON.'); }
}

function records(j: unknown, path?: string): unknown[] {
  const at = path?.trim() ? getPath(j, path) : j;
  if (path?.trim() && at === undefined) throw new Error(`"${path}" was not found in the response.`);
  if (Array.isArray(at)) return at;
  const found = findRows(at);
  if (found) return found;
  if (at && typeof at === 'object') return [at];     // a single record
  throw new Error('The response has no list of records.');
}

function withParams(url: string, params: Record<string, string | number>): string {
  const u = new URL(url);
  for (const [k, v] of Object.entries(params)) u.searchParams.set(k, String(v));
  return u.toString();
}

function nextFromLinkHeader(h: string | undefined): string | null {
  if (!h) return null;
  const m = /<([^>]+)>\s*;\s*rel="?next"?/i.exec(h);
  return m ? m[1] : null;
}

/** Fetch every page and return the records. */
export async function fetchRestRecords(src: Extract<QuerySource, { kind: 'rest' }>, maxRecords = 2_000_000): Promise<unknown[]> {
  const headers: Record<string, string> = { Accept: 'application/json', ...resolveHeaders(src.url, src.headers) };
  if (src.method === 'POST' && src.body && !Object.keys(headers).some(k => k.toLowerCase() === 'content-type')) headers['Content-Type'] = 'application/json';
  const paging: Paging = src.paging ?? { kind: 'none' };
  const out: unknown[] = [];
  const get = async (url: string) => { const r = await http(url, src.method, headers, src.body); return { r, j: parseJson(r) }; };
  if (paging.kind === 'none') { const { j } = await get(src.url); return records(j, src.recordsPath); }
  const max = Math.max(1, Math.min(10_000, paging.maxPages || 50));
  let url: string | null = src.url;
  let cursor: string | null = null;
  for (let page = 0; page < max && url && out.length < maxRecords; page++) {
    let reqUrl: string = url;
    if (paging.kind === 'page') reqUrl = withParams(src.url, { [paging.param]: paging.start + page, ...(paging.sizeParam && paging.size ? { [paging.sizeParam]: paging.size } : {}) });
    else if (paging.kind === 'offset') reqUrl = withParams(src.url, { [paging.param]: page * paging.size, [paging.sizeParam]: paging.size });
    else if (paging.kind === 'cursor' && cursor) reqUrl = withParams(src.url, { [paging.param]: cursor });
    const { r, j } = await get(reqUrl);
    const recs = records(j, src.recordsPath);
    out.push(...recs);
    if (!recs.length) break;
    if (paging.kind === 'page' && paging.size && recs.length < paging.size) break;
    if (paging.kind === 'offset' && recs.length < paging.size) break;
    if (paging.kind === 'cursor') { const c = getPath(j, paging.cursorPath); if (c === null || c === undefined || c === '' || c === false) break; cursor = String(c); }
    if (paging.kind === 'link') {
      const next = paging.nextPath ? getPath(j, paging.nextPath) : nextFromLinkHeader(r.headers.link);
      url = typeof next === 'string' && next ? new URL(next, reqUrl).toString() : null;
    }
  }
  return out;
}

export async function fetchGraphqlRecords(src: Extract<QuerySource, { kind: 'graphql' }>): Promise<unknown[]> {
  const headers = { Accept: 'application/json', 'Content-Type': 'application/json', ...resolveHeaders(src.url, src.headers) };
  let variables: unknown = undefined;
  if (src.variables?.trim()) { try { variables = JSON.parse(src.variables); } catch { throw new Error('The variables are not valid JSON.'); } }
  const j = parseJson(await http(src.url, 'POST', headers, JSON.stringify({ query: src.query, variables })));
  const errs = (j as { errors?: { message?: string }[] })?.errors;
  if (errs?.length && !(j as { data?: unknown }).data) throw new Error(`The API said: ${errs.map(e => e.message).filter(Boolean).join('; ')}`);
  return records((j as { data?: unknown }).data ?? j, src.recordsPath);
}

const cell = (v: unknown) => (v === null || v === undefined ? '' : typeof v === 'object' ? JSON.stringify(v) : String(v));

/** Records → typed Frame (nested objects become "parent.child" columns). */
export function recordsToFrame(recs: unknown[], dateOrder: 'dmy' | 'mdy' = 'dmy'): Frame {
  if (!recs.length) return { headers: [], rows: [] };
  let grid: string[][];
  if (Array.isArray(recs[0])) grid = (recs as unknown[][]).map(r => r.map(cell));
  else {
    const flat = recs.map(r => (r && typeof r === 'object' ? flatten(r as Record<string, unknown>) : { value: r }));
    const headers: string[] = [];
    const seen = new Set<string>();
    for (const r of flat) for (const k of Object.keys(r)) if (!seen.has(k)) { seen.add(k); headers.push(k); }
    grid = [headers, ...flat.map(r => headers.map(h => cell(r[h])))];
  }
  return gridToFrame(grid, dateOrder);
}

/** Text grid (header row first) → typed Frame. */
export function gridToFrame(grid: string[][], pref: 'dmy' | 'mdy' = 'dmy'): Frame {
  const sample: string[] = [];
  for (let r = 1; r < Math.min(grid.length, 2000); r++) for (const c of grid[r]) sample.push(c);
  const { rows, colFormats } = typeGrid(grid, detectDateOrder(sample, pref), 1);
  const width = grid[0]?.length ?? 0;
  const headers = (rows[0] ?? []).map((h, i) => String(h ?? `Column${i + 1}`));
  while (headers.length < width) headers.push(`Column${headers.length + 1}`);
  return { headers, rows: rows.slice(1), formats: headers.map((_, i) => colFormats[i]) };
}
