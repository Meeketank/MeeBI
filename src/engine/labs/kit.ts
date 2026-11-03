// MeeKit: small everyday tools that spreadsheet add-in packs sell. MeeTwins finds near-duplicate
// text (typos, spacing, word order), MeeMerge fills a letter template once per row.

import { LabError } from './quant';

// Short forms that mean the same as the long word in names and addresses.
const SHORT: Record<string, string> = {
  ltd: 'limited', corp: 'corporation', inc: 'incorporated', co: 'company', intl: 'international', mfg: 'manufacturing', svcs: 'services', dept: 'department',
  st: 'street', rd: 'road', ave: 'avenue', blvd: 'boulevard', pvt: 'private', bros: 'brothers', assoc: 'associates',
};

/** Lower case, accents and punctuation removed, short forms written out, spaces collapsed. */
export function normalizeText(s: string): string {
  return s.normalize('NFKD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/&/g, ' and ').replace(/[^\p{L}\p{N}]+/gu, ' ').trim()
    .split(' ').map(w => SHORT[w] ?? w).join(' ');
}

/** Edit distance (insert, delete, change, swap neighbours), stopping early past `max`. */
export function editDistance(a: string, b: string, max = Infinity): number {
  if (a === b) return 0;
  if (Math.abs(a.length - b.length) > max) return max + 1;
  const m = a.length, n = b.length;
  let prev2 = new Array(n + 1).fill(0), prev = Array.from({ length: n + 1 }, (_, j) => j), cur = new Array(n + 1).fill(0);
  for (let i = 1; i <= m; i++) {
    cur[0] = i;
    let rowMin = cur[0];
    for (let j = 1; j <= n; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost);
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) cur[j] = Math.min(cur[j], prev2[j - 2] + 1);
      if (cur[j] < rowMin) rowMin = cur[j];
    }
    if (rowMin > max) return max + 1;
    [prev2, prev, cur] = [prev, cur, prev2];
  }
  return prev[n];
}

/** How alike two texts are, 0 to 1: the better of letter-by-letter and word-order-free comparison. */
export function similarity(a: string, b: string): number {
  const x = normalizeText(a), y = normalizeText(b);
  if (!x && !y) return 1;
  if (!x || !y) return 0;
  if (x === y) return 1;
  const len = Math.max(x.length, y.length);
  const direct = 1 - editDistance(x, y) / len;
  const sx = x.split(' ').sort().join(' '), sy = y.split(' ').sort().join(' ');
  const sorted = sx === sy ? 1 : 1 - editDistance(sx, sy) / Math.max(sx.length, sy.length);
  return Math.max(direct, sorted);
}

export interface TwinGroup { keep: string; members: { value: string; count: number; score: number }[]; rows: number }

/** Groups of values that are probably the same thing written differently. Each group's most common spelling is suggested as the one to keep. */
export function fuzzyGroups(values: (string | null | undefined)[], threshold = 0.85, limit = 4000): { groups: TwinGroup[]; checked: number; truncated: boolean } {
  if (!(threshold > 0 && threshold <= 1)) throw new LabError('The match level must be between 0 and 100%.');
  const counts = new Map<string, number>();
  for (const v of values) { const s = (v ?? '').toString().trim(); if (s) counts.set(s, (counts.get(s) ?? 0) + 1); }
  let uniq = [...counts.keys()];
  const truncated = uniq.length > limit;
  if (truncated) uniq = uniq.sort((a, b) => counts.get(b)! - counts.get(a)!).slice(0, limit);
  const norm = uniq.map(normalizeText);
  const parent = uniq.map((_, i) => i);
  const find = (i: number): number => { while (parent[i] !== i) { parent[i] = parent[parent[i]]; i = parent[i]; } return i; };
  // compare within blocks that share a first letter or a word, so big lists stay quick
  const blocks = new Map<string, number[]>();
  norm.forEach((s, i) => {
    const keys = new Set<string>([s.slice(0, 1), ...s.split(' ').filter(w => w.length > 2)]);
    for (const k of keys) { const arr = blocks.get(k) ?? []; arr.push(i); blocks.set(k, arr); }
  });
  for (const ids of blocks.values()) {
    if (ids.length > 600) continue;
    for (let a = 0; a < ids.length; a++) for (let b = a + 1; b < ids.length; b++) {
      const i = ids[a], j = ids[b];
      if (find(i) === find(j)) continue;
      const sc = similarity(uniq[i], uniq[j]);
      if (sc >= threshold) parent[find(i)] = find(j);
    }
  }
  const byRoot = new Map<number, number[]>();
  uniq.forEach((_, i) => { const r = find(i); const arr = byRoot.get(r) ?? []; arr.push(i); byRoot.set(r, arr); });
  const groups: TwinGroup[] = [];
  for (const ids of byRoot.values()) {
    if (ids.length < 2) continue;
    // keep the most used spelling; on a tie, the one most like the rest of its group
    const central = new Map(ids.map(i => [i, ids.reduce((s, j) => s + (i === j ? 0 : similarity(uniq[i], uniq[j])), 0)]));
    ids.sort((a, b) => counts.get(uniq[b])! - counts.get(uniq[a])! || central.get(b)! - central.get(a)! || a - b);
    const keep = uniq[ids[0]];
    groups.push({ keep, members: ids.map(i => ({ value: uniq[i], count: counts.get(uniq[i])!, score: Math.round(similarity(keep, uniq[i]) * 100) / 100 })), rows: ids.reduce((s, i) => s + counts.get(uniq[i])!, 0) });
  }
  groups.sort((a, b) => b.rows - a.rows);
  return { groups, checked: uniq.length, truncated };
}

/** Field names used in a template: {{Name}} or «Name». */
export function templateFields(template: string): string[] {
  const out = new Set<string>();
  for (const m of template.matchAll(/\{\{\s*([^{}]+?)\s*\}\}|«\s*([^«»]+?)\s*»/g)) out.add((m[1] ?? m[2]).trim());
  return [...out];
}

/** One filled copy of the template per row. Unknown fields are listed, never silently dropped. */
export function mailMerge(template: string, headers: string[], rows: unknown[][], fmt: (v: unknown) => string = v => (v === null || v === undefined ? '' : String(v))): { docs: string[]; missing: string[] } {
  const idx = new Map(headers.map((h, i) => [h.trim().toLowerCase(), i]));
  const fields = templateFields(template);
  const missing = fields.filter(f => !idx.has(f.toLowerCase()));
  const docs = rows.map(r => template.replace(/\{\{\s*([^{}]+?)\s*\}\}|«\s*([^«»]+?)\s*»/g, (all, a, b) => {
    const k = idx.get(String(a ?? b).trim().toLowerCase());
    return k === undefined ? all : fmt(r[k]);
  }));
  return { docs, missing };
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** The letters as one printable web page, one letter per printed page. */
export function mergeToHtml(docs: string[], title = 'Letters'): string {
  return `<!doctype html><html><head><meta charset="utf-8"><title>${esc(title)}</title><style>body{font:14px/1.55 system-ui,sans-serif;margin:0}section{white-space:pre-wrap;padding:48px;max-width:720px;margin:0 auto;page-break-after:always;break-after:page}section:last-child{page-break-after:auto;break-after:auto}</style></head><body>${docs.map(d => `<section>${esc(d)}</section>`).join('')}</body></html>`;
}
