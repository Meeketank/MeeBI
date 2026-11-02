// REST and GraphQL connectors: any JSON API, with headers (API keys, tokens),
// POST bodies, a path to the list of records, and automatic paging (page
// numbers, offsets, cursors or "next" links). Pages are fetched only when the
// user previews, loads or clicks Refresh; nothing refreshes on its own.

import type { QuerySource, HttpHeader, Paging } from '../engine/queries';
import type { Frame } from '../engine/pipeline';
import { flatten, findRows } from './web';
import { typeGrid, detectDateOrder } from './csv';
import { httpBridge } from './databases';

/** API keys typed this session. Keyed by the connection's address (host and path) + header name, so two
 *  connections to the same host with different keys keep both; never saved in the file. */
const secrets = new Map<string, string>();
const secretKey = (url: string, header: string) => { try { const u = new URL(url); return `${u.host}${u.pathname.replace(/\/+$/, '')}|${header.toLowerCase()}`; } catch { return `${url}|${header.toLowerCase()}`; } };

/** Records from an API, with a note when they are not all there (a page limit, a failed field). */
export type Records = unknown[] & { partial?: string };
const withPartial = <T extends unknown[]>(recs: T, partial: string | undefined): T & { partial?: string } => { if (partial) (recs as T & { partial?: string }).partial = partial; return recs; };

/** Append without spreading: one page of 200,000 records would overflow the call stack as push(...recs). */
export function appendAll<T>(out: T[], more: readonly T[]): void { for (let i = 0; i < more.length; i++) out.push(more[i]); }

/** Headers that are safe to send to any site; every other header (keys, tokens, cookies) goes only to the connection's own site. */
const SAFE_HEADERS = new Set(['accept', 'content-type', 'accept-language']);

/** The headers for a request to `url` on a connection made for `home`: a next-page link on another site
 *  gets no API keys or tokens, as a browser drops them on a redirect to another site. */
export function headersForPage(home: string, url: string, headers: Record<string, string>): Record<string, string> {
  let same = false;
  try { same = new URL(home).origin === new URL(url).origin; } catch { same = false; }
  if (same) return headers;
  return Object.fromEntries(Object.entries(headers).filter(([k]) => SAFE_HEADERS.has(k.toLowerCase())));
}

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

/** How long one request may take before it is given up (a hung connection would otherwise wait for ever). */
export const HTTP_TIMEOUT_MS = 120_000;

export async function http(url: string, method: string, headers: Record<string, string>, body?: string, timeoutMs = HTTP_TIMEOUT_MS): Promise<HttpResult> {
  const bridge = httpBridge();
  const timedOut = () => new Error(`The API didn't answer within ${Math.round(timeoutMs / 1000)} seconds, so the load stopped (nothing was loaded from it). Try again, or ask for fewer records per page.`);
  if (bridge) {
    let timer: ReturnType<typeof setTimeout> | undefined;
    try { return await Promise.race([bridge.fetch(url, { method, headers, body }), new Promise<never>((_, rej) => { timer = setTimeout(() => rej(timedOut()), timeoutMs); })]); }
    finally { clearTimeout(timer); }
  }
  const ctl = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = ctl ? setTimeout(() => ctl.abort(), timeoutMs) : undefined;
  try {
    let res: Response;
    try { res = await fetch(url, { method, headers, body: method === 'GET' ? undefined : body, cache: 'no-store', redirect: 'follow', ...(ctl ? { signal: ctl.signal } : {}) }); }
    catch (e) {
      if ((e as Error)?.name === 'AbortError') throw timedOut();
      throw new Error("The API didn't allow MeeBI to read it from the browser (it may not allow other websites). It will work in the MeeBI desktop app, or use a public link.");
    }
    const h: Record<string, string> = {};
    res.headers.forEach((v, k) => { h[k.toLowerCase()] = v; });
    let text: string;
    try { text = await res.text(); } catch (e) { if ((e as Error)?.name === 'AbortError') throw timedOut(); throw new Error('The connection was cut while the answer was coming in, so nothing was loaded from it. Try again.'); }
    return { status: res.status, statusText: res.statusText, headers: h, text };
  } finally { clearTimeout(timer); }
}

function parseJson(r: HttpResult): unknown {
  if (r.status >= 400) throw new Error(`The API answered ${r.status}${r.statusText ? ` ${r.statusText}` : ''}${r.status === 401 || r.status === 403 ? '. Check the API key or token in the headers (it may have expired).' : r.status === 429 ? `: too many requests${r.headers['retry-after'] ? `; it asks to wait ${r.headers['retry-after']} seconds` : ''}. Nothing was loaded; try again later or with fewer pages.` : '.'}`);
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

/** Fetch every page and return the records; `partial` says when they stop short of the whole list. */
export async function fetchRestRecords(src: Extract<QuerySource, { kind: 'rest' }>, maxRecords = 2_000_000): Promise<Records> {
  const headers: Record<string, string> = { Accept: 'application/json', ...resolveHeaders(src.url, src.headers) };
  if (src.method === 'POST' && src.body && !Object.keys(headers).some(k => k.toLowerCase() === 'content-type')) headers['Content-Type'] = 'application/json';
  const paging: Paging = src.paging ?? { kind: 'none' };
  const out: unknown[] = [];
  const get = async (url: string) => { const r = await http(url, src.method, headersForPage(src.url, url, headers), src.body); return { r, j: parseJson(r) }; };
  if (paging.kind === 'none') { const { j } = await get(src.url); return records(j, src.recordsPath); }
  const max = Math.max(1, Math.min(10_000, paging.maxPages || 50));
  let url: string | null = src.url;
  let cursor: string | null = null;
  let ended = false, why: string | undefined;
  const asked = new Set<string>();
  let page = 0;
  for (; page < max && url && out.length < maxRecords; page++) {
    let reqUrl: string = url;
    if (paging.kind === 'page') reqUrl = withParams(src.url, { [paging.param]: paging.start + page, ...(paging.sizeParam && paging.size ? { [paging.sizeParam]: paging.size } : {}) });
    else if (paging.kind === 'offset') reqUrl = withParams(src.url, { [paging.param]: page * paging.size, [paging.sizeParam]: paging.size });
    else if (paging.kind === 'cursor' && cursor) reqUrl = withParams(src.url, { [paging.param]: cursor });
    // the same page asked for twice means the API's cursor or link went round: stop rather than repeat records
    if (asked.has(reqUrl)) { why = `The API sent the same next page twice (${paging.kind === 'cursor' ? `cursor ${cursor}` : reqUrl}), so paging stopped there to avoid repeating records. The list may not be complete.`; break; }
    asked.add(reqUrl);
    const { r, j } = await get(reqUrl);
    const recs = records(j, src.recordsPath);
    appendAll(out, recs);
    if (!recs.length) { ended = true; break; }
    if (paging.kind === 'page' && paging.size && recs.length < paging.size) { ended = true; break; }
    if (paging.kind === 'offset' && recs.length < paging.size) { ended = true; break; }
    if (paging.kind === 'cursor') { const c = getPath(j, paging.cursorPath); if (c === null || c === undefined || c === '' || c === false) { ended = true; break; } cursor = String(c); }
    if (paging.kind === 'link') {
      const next = paging.nextPath ? getPath(j, paging.nextPath) : nextFromLinkHeader(r.headers.link);
      url = typeof next === 'string' && next ? new URL(next, reqUrl).toString() : null;
      if (!url) ended = true;
    }
  }
  if (!ended && !why) {
    if (out.length >= maxRecords) why = `Stopped at ${out.length.toLocaleString()} records (the most one load brings in); the API may have more.`;
    else if (page >= max) why = `Stopped after ${max.toLocaleString()} page${max === 1 ? '' : 's'} (the Max pages setting) with ${out.length.toLocaleString()} records; the API has more. Raise Max pages to bring in the rest.`;
  }
  return withPartial(out, why);
}

export async function fetchGraphqlRecords(src: Extract<QuerySource, { kind: 'graphql' }>): Promise<Records> {
  const headers = { Accept: 'application/json', 'Content-Type': 'application/json', ...resolveHeaders(src.url, src.headers) };
  let variables: unknown = undefined;
  if (src.variables?.trim()) { try { variables = JSON.parse(src.variables); } catch { throw new Error('The variables are not valid JSON.'); } }
  const j = parseJson(await http(src.url, 'POST', headers, JSON.stringify({ query: src.query, variables })));
  const errs = (j as { errors?: { message?: string; path?: unknown[] }[] })?.errors;
  const data = (j as { data?: unknown }).data;
  if (errs?.length && (data === null || data === undefined)) throw new Error(`The API said: ${errs.map(e => e.message).filter(Boolean).join('; ')}`);
  const recs = records(data ?? j, src.recordsPath);
  // data and errors together: some fields failed and came back empty, which must not look like real blanks
  if (errs?.length) {
    const where = errs.map(e => `${e.message ?? 'error'}${Array.isArray(e.path) && e.path.length ? ` (at ${e.path.join('.')})` : ''}`).slice(0, 3).join('; ');
    return withPartial(recs.slice(), `The API answered with ${errs.length} error${errs.length === 1 ? '' : 's'} alongside the data, so some fields may be missing or empty: ${where}${errs.length > 3 ? '; …' : ''}`);
  }
  return recs;
}

const cell = (v: unknown) => (v === null || v === undefined ? '' : typeof v === 'object' ? JSON.stringify(v) : String(v));

/**
 * Is the first of a list of arrays its headings? JSON keeps types, so a first row with a number,
 * true/false or null in it is a record ([[1,100],[2,200]]); one of text only, over rows with other
 * kinds of values, is headings ([["id","amount"],[1,100]]).
 */
export function firstRowIsHeadings(rows: unknown[][]): boolean {
  const first = rows[0];
  if (!first?.length || !first.every(v => typeof v === 'string' && v.trim() !== '')) return false;
  if (rows.length < 2) return true;
  // text all the way down: the first row counts as headings only when its words don't repeat below
  const below = new Set(rows.slice(1, 200).flatMap(r => r.map(v => (typeof v === 'string' ? v.trim().toLowerCase() : null))));
  return !first.some(v => below.has(String(v).trim().toLowerCase())) || rows.slice(1).some(r => r.some(v => typeof v !== 'string'));
}

/** Records → typed Frame (nested objects become "parent.child" columns). A `partial` note on the records goes onto the frame. */
export function recordsToFrame(recs: unknown[], dateOrder: 'dmy' | 'mdy' = 'dmy'): Frame {
  const partial = (recs as Records).partial;
  const f = recordsToFrameOnly(recs, dateOrder);
  return partial ? { ...f, partial } : f;
}

function recordsToFrameOnly(recs: unknown[], dateOrder: 'dmy' | 'mdy'): Frame {
  if (!recs.length) return { headers: [], rows: [] };
  let grid: string[][];
  if (Array.isArray(recs[0])) {
    const arrays = recs.map(r => (Array.isArray(r) ? r : [r]));
    const width = Math.max(...arrays.slice(0, 5000).map(r => r.length));
    // a list of plain arrays may have no heading row: then every array is a record
    grid = firstRowIsHeadings(arrays) ? arrays.map(r => r.map(cell)) : [Array.from({ length: width }, (_, i) => `Column${i + 1}`), ...arrays.map(r => r.map(cell))];
  } else {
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
