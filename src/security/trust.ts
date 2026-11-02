// Workbook trust mode. A workbook that came from a file (opened, or restored from a backup)
// may carry code and connections someone else wrote: macros, Python (macros, =PY() cells,
// Python visuals, Code studio scripts), automations, data queries that call web addresses,
// and pictures loaded from the web. Until the person trusts the workbook, none of these
// run or connect by themselves.
//
// Trust is remembered on this device for the workbook *and its exact code*: the fingerprint
// covers every script and connection, so a changed file with the same name or id is asked
// about again.

import { create } from 'zustand';
import type { Workbook } from '../engine/types';
import { sha512 } from '../engine/protection';

/** What a script can do, as far as reading its code tells. */
export type Capability = 'read' | 'change' | 'network' | 'files' | 'storage' | 'page';

export const CAPABILITY_LABEL: Record<Capability, string> = {
  read: 'Read the workbook\'s data',
  change: 'Change the workbook',
  network: 'Contact web addresses',
  files: 'Save or export files',
  storage: 'Read other data this browser keeps for MeeBI',
  page: 'Reach the page itself (anything MeeBI can do)',
};

export interface ActiveItem {
  kind: 'macro' | 'python-macro' | 'python-cells' | 'python-visual' | 'python-script' | 'automation' | 'query' | 'web-table' | 'web-images';
  name: string;
  /** what it can do, from reading its code (not a sandbox: see SCRIPT_ISOLATION) */
  can: Capability[];
  /** web hosts it contacts, when known */
  hosts?: string[];
}

/** How isolated each kind of code really is. Shown in the trust panel; keep it honest. */
export const SCRIPT_ISOLATION = {
  js: 'JavaScript macros run inside the MeeBI page with the same access as MeeBI itself. The list of what a macro can do comes from reading its code; a macro written to hide what it does can still do anything MeeBI can, so only trust macros from people you trust.',
  python: 'Python runs in a separate background worker. It cannot see the page, other workbooks or browser storage, and can only fetch MeeBI\'s own files. This lowers the risk but has not been independently reviewed, so treat it as a safety net, not a guarantee.',
} as const;

const hostOf = (url: string) => { try { return new URL(url).host; } catch { return url.split('/')[2] ?? url; } };

/** Read a script's code and say what it reaches for. */
export function scriptCapabilities(code: string, lang: 'js' | 'python' = 'js'): Capability[] {
  const can = new Set<Capability>(['read']);
  // the whole code is read, comments included: stripping them by pattern let a '#' or '//' inside a
  // string hide the rest of a line. Saying a little too much is the safe side.
  const c = code;
  // names built from pieces or decoded at run time ("fe" + "tch", atob, fromCharCode) can reach anything
  if (lang === 'js' && (/\[[^\]\n]*(?:['"`][^\]\n]*\+|\+[^\]\n]*['"`])[^\]\n]*\]/.test(c) || /\b(?:atob|fromCharCode|fromCodePoint|unescape|decodeURI(?:Component)?)\b|\\u\{?[0-9a-f]{2,}|\\x[0-9a-f]{2}/i.test(c))) can.add('page');
  if (lang === 'python' && /\b(?:getattr|__import__|importlib|globals|locals|compile|base64|codecs|chr)\s*\(/.test(c)) can.add('page');
  if (lang === 'python') {
    if (/\b(set_value|set_values|set_table|set_cell|write|add_sheet|delete|clear|sort|format)\s*\(/.test(c) || /meebi\.\w+\s*\(/.test(c)) can.add('change');
    if (/\b(pyfetch|open_url|urllib|requests|http\.client|socket|js\.fetch|XMLHttpRequest)\b/.test(c)) can.add('network');
    if (/\bimport\s+js\b|from\s+js\s+import|pyodide\.code|\beval\s*\(|\bexec\s*\(/.test(c)) can.add('page');
    return [...can];
  }
  if (/\.(set\w*|format\w*|clear|sort\w*|insert\w*|delete\w*|remove\w*|add\w*|copyRows\w*|highlight\w*|freeze|hide\w*|rename\w*|prepare|recalculate|fill\w*|group|ungroup)\s*\(/.test(c)) can.add('change');
  if (/\b(fetch|XMLHttpRequest|WebSocket|EventSource|sendBeacon|importScripts)\b|\bimport\s*\(|https?:\/\//.test(c)) can.add('network');
  if (/\b(download|export\w*|saveAs|showSaveFilePicker|createObjectURL)\b/.test(c)) can.add('files');
  if (/\b(localStorage|sessionStorage|indexedDB|caches|cookie)\b/.test(c)) can.add('storage');
  if (/\b(window|document|globalThis|self|top|parent|opener|Function|eval|constructor|__proto__|prototype|Reflect|Proxy|postMessage|navigator|location)\b/.test(c)) can.add('page');
  return [...can];
}

const PY_CELL = /^=.*\bPY\s*\(/i;

/** Everything in a workbook that runs code or connects to something by itself. */
export function activeContent(wb: Workbook): ActiveItem[] {
  const out: ActiveItem[] = [];
  for (const m of wb.macros ?? []) {
    const lang = m.lang === 'python' ? 'python' : 'js';
    out.push({ kind: lang === 'python' ? 'python-macro' : 'macro', name: m.name, can: scriptCapabilities(m.code, lang) });
  }
  let pyCells = 0, remoteImages = 0;
  for (const sh of wb.sheets) {
    for (const row of sh.rows ?? []) {
      if (!row) continue;
      for (const v of row) {
        if (typeof v !== 'string' || v.charCodeAt(0) !== 61) continue;   // '='
        if (PY_CELL.test(v)) pyCells++;
        else if (/\bIMAGE\s*\(/i.test(v) && !/\bIMAGE\s*\(\s*"data:/i.test(v)) remoteImages++;
      }
    }
  }
  if (pyCells) out.push({ kind: 'python-cells', name: `${pyCells} Python cell${pyCells === 1 ? '' : 's'} (=PY)`, can: ['read'] });
  for (const r of wb.reports ?? []) for (const p of r.pages) for (const v of p.visuals) {
    const script = (v.format as { script?: string } | undefined)?.script;
    if (script) out.push({ kind: 'python-visual', name: v.title || 'Python visual', can: scriptCapabilities(script, 'python').filter(x => x !== 'change') });
  }
  for (const c of wb.codeScripts ?? []) if (c.lang === 'python') out.push({ kind: 'python-script', name: c.name, can: scriptCapabilities(c.code, 'python') });
  for (const a of wb.automations ?? []) {
    const can = new Set<Capability>(['read']);
    const hosts: string[] = [];
    for (const x of a.actions) {
      if (x.kind === 'refresh') can.add('network');
      else if (x.kind === 'export') can.add('files');
      else if (x.kind === 'macro') { const m = wb.macros?.find(y => y.name === x.macro || y.id === x.macro); for (const k of m ? scriptCapabilities(m.code, m.lang === 'python' ? 'python' : 'js') : ['change' as Capability]) can.add(k); }
      else if (x.kind !== 'notify') can.add('change');
    }
    out.push({ kind: 'automation', name: a.name, can: [...can], hosts });
  }
  for (const q of wb.queries ?? []) {
    const s = q.source as { kind: string; url?: string; conn?: { host?: string } };
    if (s.url) out.push({ kind: 'query', name: q.name, can: ['network'], hosts: [hostOf(s.url)] });
    else if (s.kind === 'database') out.push({ kind: 'query', name: q.name, can: ['network'], hosts: s.conn?.host ? [s.conn.host] : [] });
    else if (s.kind === 'm' && /Web\.Contents|OData\.Feed|https?:\/\//.test((q.source as { code?: string }).code ?? '')) out.push({ kind: 'query', name: q.name, can: ['network'], hosts: [...new Set(((q.source as { code?: string }).code!.match(/https?:\/\/[^\s"/]+/g) ?? []).map(hostOf))] });
  }
  for (const t of wb.tables) if (t.web?.url) out.push({ kind: 'web-table', name: t.name, can: ['network'], hosts: [hostOf(t.web.url)] });
  if (remoteImages) out.push({ kind: 'web-images', name: `${remoteImages} picture${remoteImages === 1 ? '' : 's'} loaded from the web (=IMAGE)`, can: ['network'] });
  return out;
}

const hex = (b: Uint8Array) => Array.from(b.subarray(0, 32), x => x.toString(16).padStart(2, '0')).join('');

/** A fingerprint of every script and connection in the workbook (SHA-512, first 256 bits). */
export function contentFingerprint(wb: Workbook): string {
  const parts: unknown[] = [
    (wb.macros ?? []).map(m => [m.name, m.lang ?? 'js', m.code]),
    (wb.automations ?? []).map(a => [a.name, a.trigger, a.actions]),
    (wb.queries ?? []).map(q => [q.name, q.source]),
    (wb.codeScripts ?? []).filter(c => c.lang === 'python').map(c => [c.name, c.code]),
    wb.tables.filter(t => t.web).map(t => [t.name, t.web]),
    (wb.reports ?? []).flatMap(r => r.pages.flatMap(p => p.visuals.map(v => (v.format as { script?: string } | undefined)?.script).filter(Boolean))),
  ];
  const py: string[] = [];
  for (const sh of wb.sheets) for (const row of sh.rows ?? []) if (row) for (const v of row) if (typeof v === 'string' && v.charCodeAt(0) === 61 && (PY_CELL.test(v) || /\bIMAGE\s*\(/i.test(v))) py.push(v);
  parts.push(py);
  return hex(sha512(new TextEncoder().encode(JSON.stringify(parts))));
}

// ── What this device remembers ─────────────────────────────────────────
const TRUSTED_KEY = 'meebi.trust.v2';      // "workbookId:fingerprint" the person trusted
const UNTRUSTED_KEY = 'meebi.untrusted.v1'; // workbook ids that came from a file and are not trusted yet
const LIMIT = 500;

function load(key: string): string[] {
  try { const v = JSON.parse(localStorage.getItem(key) ?? '[]'); return Array.isArray(v) ? v.filter((x): x is string => typeof x === 'string') : []; } catch { return []; }
}
function store(key: string, list: string[]) {
  try { localStorage.setItem(key, JSON.stringify(list.slice(-LIMIT))); } catch { /* storage blocked: remembered until MeeBI closes */ }
}
// kept in memory too, so a browser that blocks storage still behaves for this visit
let trusted = new Set<string>(), untrusted = new Set<string>(), loaded = false;
const ensure = () => { if (loaded) return; loaded = true; trusted = new Set(load(TRUSTED_KEY)); untrusted = new Set(load(UNTRUSTED_KEY)); };

export interface TrustState {
  /** the open workbook's code and connections are off until trusted */
  restricted: boolean;
  wbId?: string;
  fingerprint?: string;
  items: ActiveItem[];
}

export const useTrust = create<TrustState>(() => ({ restricted: false, items: [] }));

/** Is the open workbook restricted? Code and connections check this before they run. */
export const isRestricted = () => useTrust.getState().restricted;

/** Work out the trust state for a workbook that is about to open. */
export function syncTrust(wb: Workbook): TrustState {
  ensure();
  const items = activeContent(wb);
  if (!items.length || !untrusted.has(wb.id)) {
    const st: TrustState = { restricted: false, wbId: wb.id, items };
    useTrust.setState(st, true);
    return st;
  }
  const fp = contentFingerprint(wb);
  const st: TrustState = { restricted: !trusted.has(`${wb.id}:${fp}`), wbId: wb.id, fingerprint: fp, items };
  useTrust.setState(st, true);
  return st;
}

/**
 * A workbook arrived from outside this device (a file, a backup): it opens restricted unless
 * the person already trusted exactly this code. Call before the workbook opens.
 */
/** Did adding content to a workbook (Import into workbook, a paste of sheets) bring active content with it? */
export function importedActiveContent(fingerprintBefore: string, after: Workbook): boolean {
  return activeContent(after).length > 0 && contentFingerprint(after) !== fingerprintBefore;
}

/** Mark a workbook as from a file: its active content waits for trust (unless this exact content was trusted). */
export function markFromFile(wb: Workbook) {
  ensure();
  if (!activeContent(wb).length) return;
  if (trusted.has(`${wb.id}:${contentFingerprint(wb)}`)) return;
  untrusted.add(wb.id);
  store(UNTRUSTED_KEY, [...untrusted]);
}

const listeners = new Set<() => void>();
/** Run when the person trusts the open workbook (re-run Python cells, start automations). */
export function onTrusted(fn: () => void): () => void { listeners.add(fn); return () => listeners.delete(fn); }

/** Trust the open workbook's current code and connections on this device. */
export function trustWorkbook(wb: Workbook) {
  ensure();
  const fp = contentFingerprint(wb);
  trusted.add(`${wb.id}:${fp}`);
  untrusted.delete(wb.id);
  store(TRUSTED_KEY, [...trusted]);
  store(UNTRUSTED_KEY, [...untrusted]);
  useTrust.setState({ restricted: false, wbId: wb.id, fingerprint: fp, items: activeContent(wb) }, true);
  for (const fn of listeners) { try { fn(); } catch { /* one listener failing does not stop the rest */ } }
}

/** Turn the open workbook's code and connections off again, until it is trusted. */
export function distrustWorkbook(wb: Workbook) {
  ensure();
  for (const k of [...trusted]) if (k.startsWith(`${wb.id}:`)) trusted.delete(k);
  untrusted.add(wb.id);
  store(TRUSTED_KEY, [...trusted]);
  store(UNTRUSTED_KEY, [...untrusted]);
  syncTrust(wb);
}

/** Forget every trust decision on this device: files opened later are asked about again. */
export function forgetAllTrust() {
  ensure();
  trusted.clear();
  store(TRUSTED_KEY, []);
}

/** How many workbooks this device trusts. */
export function trustedCount(): number { ensure(); return trusted.size; }

/** One line for a prompt: what the workbook's code can do and which hosts it contacts. */
export function describeItems(items: ActiveItem[]): string {
  const caps = new Set(items.flatMap(i => i.can));
  const hosts = [...new Set(items.flatMap(i => i.hosts ?? []))];
  const what = (['change', 'network', 'files', 'storage', 'page'] as Capability[]).filter(c => caps.has(c)).map(c => CAPABILITY_LABEL[c].toLowerCase());
  return `${what.length ? `It can ${what.join(', ')}` : 'It reads the workbook\'s data'}${hosts.length ? ` (web: ${hosts.slice(0, 4).join(', ')}${hosts.length > 4 ? '…' : ''})` : ''}.`;
}

/** For tests: start from an empty memory. */
export function resetTrustForTests() { trusted = new Set(); untrusted = new Set(); loaded = true; useTrust.setState({ restricted: false, items: [] }, true); }
