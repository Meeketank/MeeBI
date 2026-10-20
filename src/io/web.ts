// Web data connector: loads a CSV, TSV or JSON table from a URL (published
// Google Sheets, GitHub files, open-data portals, any API that returns rows)
// so a table can be refreshed from its source on demand or on a timer.

import { parseCsvText } from './csv';

/** Turn common "share" links into links that return the raw data. */
export function normalizeWebUrl(input: string): string {
  let url = input.trim();
  if (!/^https?:\/\//i.test(url)) url = 'https://' + url;
  // Google Sheets: /spreadsheets/d/<id>/edit#gid=<n> → CSV export of that tab
  const gs = url.match(/^https:\/\/docs\.google\.com\/spreadsheets\/d\/([\w-]+)(?:\/[^?#]*)?(?:\?[^#]*)?(?:#gid=(\d+))?/i);
  if (gs && !/\/export\?|\/pub\?|output=csv/i.test(url)) {
    const gid = gs[2] ?? url.match(/[?&]gid=(\d+)/)?.[1];
    return `https://docs.google.com/spreadsheets/d/${gs[1]}/export?format=csv${gid ? `&gid=${gid}` : ''}`;
  }
  // GitHub file page → raw file
  const gh = url.match(/^https:\/\/github\.com\/([^/]+)\/([^/]+)\/blob\/(.+)$/i);
  if (gh) return `https://raw.githubusercontent.com/${gh[1]}/${gh[2]}/${gh[3]}`;
  // Dropbox share → direct download
  if (/^https:\/\/(www\.)?dropbox\.com\//i.test(url)) { const u = new URL(url); u.searchParams.set('dl', '1'); return u.toString(); }
  return url;
}

function cellText(v: unknown): string {
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') return JSON.stringify(v);
  return String(v);
}

/** Flatten one level of nested objects: { user: { name } } → "user.name". */
export function flatten(o: Record<string, unknown>, prefix = '', out: Record<string, unknown> = {}, depth = 0) {
  for (const [k, v] of Object.entries(o)) {
    const key = prefix ? `${prefix}.${k}` : k;
    if (v && typeof v === 'object' && !Array.isArray(v) && depth < 2) flatten(v as Record<string, unknown>, key, out, depth + 1);
    else out[key] = v;
  }
  return out;
}

/** Find the list of records in a JSON response: the array itself, or the largest array inside it. */
export function findRows(j: unknown): unknown[] | null {
  if (Array.isArray(j)) return j;
  if (!j || typeof j !== 'object') return null;
  let best: unknown[] | null = null;
  for (const v of Object.values(j as Record<string, unknown>)) {
    const a = Array.isArray(v) ? v : findRows(v);
    if (a && (!best || a.length > best.length)) best = a;
  }
  return best;
}

export function jsonToGrid(j: unknown): string[][] {
  const rows = findRows(j);
  if (!rows || !rows.length) throw new Error('The response has no list of rows.');
  if (Array.isArray(rows[0])) return (rows as unknown[][]).map(r => r.map(cellText));   // already a grid
  const recs = rows.map(r => (r && typeof r === 'object' ? flatten(r as Record<string, unknown>) : { value: r }));
  const headers: string[] = [];
  const seen = new Set<string>();
  for (const r of recs) for (const k of Object.keys(r)) if (!seen.has(k)) { seen.add(k); headers.push(k); }
  return [headers, ...recs.map(r => headers.map(h => cellText(r[h])))];
}

/** Parse a web response into a grid of text cells (header row first). */
export function parseWebPayload(text: string, contentType = '', url = ''): string[][] {
  const t = text.replace(/^﻿/, '');
  const looksJson = /json/i.test(contentType) || /\.json(\?|$)/i.test(url) || /^\s*[[{]/.test(t);
  if (looksJson) {
    try { return jsonToGrid(JSON.parse(t)); } catch (e) { if (/json/i.test(contentType)) throw e; }
  }
  if (/^\s*<(!doctype|html)/i.test(t)) throw new Error('The link returned a web page, not data. Use a link to a CSV or JSON file (for Google Sheets: File › Share › Publish to web › CSV).');
  const delim = /\.tsv(\?|$)/i.test(url) || /tab-separated/i.test(contentType) ? '\t' : undefined;
  const grid = parseCsvText(t, delim).filter(r => r.some(c => c.trim() !== ''));
  if (grid.length < 2) throw new Error('No rows found at that link.');
  return grid;
}

export async function fetchWebGrid(input: string): Promise<{ grid: string[][]; url: string }> {
  const url = normalizeWebUrl(input);
  let res: Response;
  try { res = await fetch(url, { cache: 'no-store', redirect: 'follow' }); }
  catch { throw new Error("The site didn't allow MeeBI to read it (it may block other apps or need a login). Try a public or \"published\" link."); }
  if (!res.ok) throw new Error(`The site answered ${res.status}${res.statusText ? ` ${res.statusText}` : ''}.`);
  const text = await res.text();
  return { grid: parseWebPayload(text, res.headers.get('content-type') ?? '', url), url };
}

/** A friendly table name from a URL: last path segment without extension. */
export function nameFromUrl(url: string): string {
  try {
    const u = new URL(url);
    if (/docs\.google\.com/.test(u.hostname)) return 'Sheet data';
    const seg = u.pathname.split('/').filter(Boolean).pop() ?? u.hostname;
    const n = decodeURIComponent(seg).replace(/\.[a-z0-9]+$/i, '').replace(/[^A-Za-z0-9]+/g, ' ').trim();
    return n ? n.replace(/\b\w/g, c => c.toUpperCase()) : 'Web data';
  } catch { return 'Web data'; }
}
