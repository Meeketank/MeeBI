// Sheet and workbook protection, the way Excel does it.
//
// - Passwords are never stored: only a hash. New passwords use Excel's own
//   SHA-512 hash with a random salt and 100,000 spins (what Excel 2013+
//   writes); files from older Excel carry the 16-bit legacy hash, which is
//   read and checked too.
// - Protect Sheet keeps Excel's list of things people may still do (select
//   locked cells, format cells, insert rows, sort, use AutoFilter, …).
// - Allow Edit Ranges: ranges people may change on a protected sheet,
//   optionally behind their own password.
// - Protect Workbook (structure): no adding, deleting, renaming, moving or
//   hiding sheets.
// - checkSheetChange compares a sheet before and after a change and says why
//   the change is not allowed; the store runs it for every commit, so every
//   way of changing cells (typing, paste, delete, fill, macros…) is covered.

import type { Range, Sheet, Workbook } from './types';
import { inRange } from './address';

// ── types ────────────────────────────────────────────────────────────────

/** A password hash as Excel stores it: SHA-512 with salt and spin count, or the legacy 16-bit hash (hex). */
export interface ProtectionHash {
  algorithm: 'SHA-512' | 'legacy';
  /** base64 for SHA-512, 4 hex digits for legacy */
  hash: string;
  salt?: string;
  spinCount?: number;
}

/** What people may still do on a protected sheet (Excel's Protect Sheet list). */
export interface SheetProtectionOptions {
  selectLockedCells: boolean;
  selectUnlockedCells: boolean;
  formatCells: boolean;
  formatColumns: boolean;
  formatRows: boolean;
  insertColumns: boolean;
  insertRows: boolean;
  insertHyperlinks: boolean;
  deleteColumns: boolean;
  deleteRows: boolean;
  sort: boolean;
  autoFilter: boolean;
  pivotTables: boolean;
  editObjects: boolean;
  editScenarios: boolean;
}

export interface SheetProtection {
  password?: ProtectionHash;
  allow: SheetProtectionOptions;
}

/** Review → Allow Edit Ranges: cells people may change while the sheet is protected. */
export interface AllowEditRange {
  id: string;
  name: string;
  range: Range;
  password?: ProtectionHash;
}

export interface WorkbookProtection {
  /** sheets can't be added, deleted, renamed, moved or hidden */
  structure: boolean;
  windows?: boolean;
  password?: ProtectionHash;
}

/** Excel's defaults: only selecting cells is allowed. */
export const DEFAULT_PROTECTION_OPTIONS: SheetProtectionOptions = {
  selectLockedCells: true, selectUnlockedCells: true,
  formatCells: false, formatColumns: false, formatRows: false,
  insertColumns: false, insertRows: false, insertHyperlinks: false,
  deleteColumns: false, deleteRows: false,
  sort: false, autoFilter: false, pivotTables: false,
  editObjects: false, editScenarios: false,
};

/** The Protect Sheet list, in Excel's order and wording. */
export const PROTECTION_OPTION_LABELS: { key: keyof SheetProtectionOptions; label: string }[] = [
  { key: 'selectLockedCells', label: 'Select locked cells' },
  { key: 'selectUnlockedCells', label: 'Select unlocked cells' },
  { key: 'formatCells', label: 'Format cells' },
  { key: 'formatColumns', label: 'Format columns' },
  { key: 'formatRows', label: 'Format rows' },
  { key: 'insertColumns', label: 'Insert columns' },
  { key: 'insertRows', label: 'Insert rows' },
  { key: 'insertHyperlinks', label: 'Insert hyperlinks' },
  { key: 'deleteColumns', label: 'Delete columns' },
  { key: 'deleteRows', label: 'Delete rows' },
  { key: 'sort', label: 'Sort' },
  { key: 'autoFilter', label: 'Use AutoFilter' },
  { key: 'pivotTables', label: 'Use PivotTable & PivotChart' },
  { key: 'editObjects', label: 'Edit objects' },
  { key: 'editScenarios', label: 'Edit scenarios' },
];

/** Excel's message for a change to a protected sheet. */
export const PROTECTED_MESSAGE = "The cell or chart you're trying to change is on a protected sheet. To make a change, unprotect the sheet (Review > Unprotect Sheet). You might be asked for a password.";
export const STRUCTURE_MESSAGE = 'The workbook structure is protected: sheets can\'t be added, deleted, renamed, moved or hidden. Unprotect it first (Review > Protect Workbook).';

export function protectionOptions(sheet: Sheet): SheetProtectionOptions {
  return { ...DEFAULT_PROTECTION_OPTIONS, ...(sheet.protection?.allow ?? {}) };
}

// ── hashing ──────────────────────────────────────────────────────────────

/** Excel's legacy 16-bit password hash (as 4 upper-case hex digits), used by files from Excel 2010 and earlier. */
export function legacyPasswordHash(password: string): string {
  let h = 0;
  for (let i = 0; i < password.length; i++) {
    const v = (password.charCodeAt(i) & 0xffff) << (i + 1);
    h ^= (v & 0x7fff) | (v >>> 15);
  }
  h ^= password.length;
  h ^= 0xce4b;
  return (h & 0xffff).toString(16).toUpperCase().padStart(4, '0');
}

const K512 = [
  '428a2f98d728ae22', '7137449123ef65cd', 'b5c0fbcfec4d3b2f', 'e9b5dba58189dbbc', '3956c25bf348b538', '59f111f1b605d019', '923f82a4af194f9b', 'ab1c5ed5da6d8118',
  'd807aa98a3030242', '12835b0145706fbe', '243185be4ee4b28c', '550c7dc3d5ffb4e2', '72be5d74f27b896f', '80deb1fe3b1696b1', '9bdc06a725c71235', 'c19bf174cf692694',
  'e49b69c19ef14ad2', 'efbe4786384f25e3', '0fc19dc68b8cd5b5', '240ca1cc77ac9c65', '2de92c6f592b0275', '4a7484aa6ea6e483', '5cb0a9dcbd41fbd4', '76f988da831153b5',
  '983e5152ee66dfab', 'a831c66d2db43210', 'b00327c898fb213f', 'bf597fc7beef0ee4', 'c6e00bf33da88fc2', 'd5a79147930aa725', '06ca6351e003826f', '142929670a0e6e70',
  '27b70a8546d22ffc', '2e1b21385c26c926', '4d2c6dfc5ac42aed', '53380d139d95b3df', '650a73548baf63de', '766a0abb3c77b2a8', '81c2c92e47edaee6', '92722c851482353b',
  'a2bfe8a14cf10364', 'a81a664bbc423001', 'c24b8b70d0f89791', 'c76c51a30654be30', 'd192e819d6ef5218', 'd69906245565a910', 'f40e35855771202a', '106aa07032bbd1b8',
  '19a4c116b8d2d0c8', '1e376c085141ab53', '2748774cdf8eeb99', '34b0bcb5e19b48a8', '391c0cb3c5c95a63', '4ed8aa4ae3418acb', '5b9cca4f7763e373', '682e6ff3d6b2b8a3',
  '748f82ee5defb2fc', '78a5636f43172f60', '84c87814a1f0ab72', '8cc702081a6439ec', '90befffa23631e28', 'a4506cebde82bde9', 'bef9a3f7b2c67915', 'c67178f2e372532b',
  'ca273eceea26619c', 'd186b8c721c0c207', 'eada7dd6cde0eb1e', 'f57d4f7fee6ed178', '06f067aa72176fba', '0a637dc5a2c898a6', '113f9804bef90dae', '1b710b35131c471b',
  '28db77f523047d84', '32caab7b40c72493', '3c9ebe0a15c9bebc', '431d67c49c100d4c', '4cc5d4becb3e42b6', '597f299cfc657e2a', '5fcb6fab3ad6faec', '6c44198c4a475817',
];
const KH = new Int32Array(80), KL = new Int32Array(80);
K512.forEach((k, i) => { KH[i] = parseInt(k.slice(0, 8), 16) | 0; KL[i] = parseInt(k.slice(8), 16) | 0; });
const IV = ['6a09e667f3bcc908', 'bb67ae8584caa73b', '3c6ef372fe94f82b', 'a54ff53a5f1d36f1', '510e527fade682d1', '9b05688c2b3e6c1f', '1f83d9abfb41bd6b', '5be0cd19137e2179'];

/**
 * SHA-512 of some bytes. Written out here (instead of crypto.subtle) because it
 * has to run 100,000 times in a row, synchronously, for one Excel password.
 */
export function sha512(data: Uint8Array): Uint8Array {
  const hh = new Int32Array(8), hl = new Int32Array(8);
  IV.forEach((v, i) => { hh[i] = parseInt(v.slice(0, 8), 16) | 0; hl[i] = parseInt(v.slice(8), 16) | 0; });
  const len = data.length;
  const blocks = Math.ceil((len + 17) / 128);
  const buf = new Uint8Array(blocks * 128);
  buf.set(data);
  buf[len] = 0x80;
  const bits = len * 8;
  const dv = new DataView(buf.buffer);
  dv.setUint32(buf.length - 8, Math.floor(bits / 0x100000000));
  dv.setUint32(buf.length - 4, bits >>> 0);
  const wh = new Int32Array(80), wl = new Int32Array(80);
  for (let b = 0; b < blocks; b++) {
    for (let i = 0; i < 16; i++) { wh[i] = dv.getInt32(b * 128 + i * 8); wl[i] = dv.getInt32(b * 128 + i * 8 + 4); }
    for (let i = 16; i < 80; i++) {
      // σ0 = rotr1 ^ rotr8 ^ shr7 of w[i-15]; σ1 = rotr19 ^ rotr61 ^ shr6 of w[i-2]
      const xh = wh[i - 15], xl = wl[i - 15];
      const s0h = ((xh >>> 1) | (xl << 31)) ^ ((xh >>> 8) | (xl << 24)) ^ (xh >>> 7);
      const s0l = ((xl >>> 1) | (xh << 31)) ^ ((xl >>> 8) | (xh << 24)) ^ ((xl >>> 7) | (xh << 25));
      const yh = wh[i - 2], yl = wl[i - 2];
      const s1h = ((yh >>> 19) | (yl << 13)) ^ ((yl >>> 29) | (yh << 3)) ^ (yh >>> 6);
      const s1l = ((yl >>> 19) | (yh << 13)) ^ ((yh >>> 29) | (yl << 3)) ^ ((yl >>> 6) | (yh << 26));
      const lo = (s0l >>> 0) + (s1l >>> 0) + (wl[i - 7] >>> 0) + (wl[i - 16] >>> 0);
      wh[i] = (s0h + s1h + wh[i - 7] + wh[i - 16] + Math.floor(lo / 0x100000000)) | 0;
      wl[i] = lo | 0;
    }
    let ah = hh[0], al = hl[0], bh = hh[1], bl = hl[1], ch = hh[2], cl = hl[2], dh = hh[3], dl = hl[3];
    let eh = hh[4], el = hl[4], fh = hh[5], fl = hl[5], gh = hh[6], gl = hl[6], h7h = hh[7], h7l = hl[7];
    for (let i = 0; i < 80; i++) {
      // Σ1(e) = rotr14 ^ rotr18 ^ rotr41
      const S1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23));
      const S1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));
      const chh = (eh & fh) ^ (~eh & gh), chl = (el & fl) ^ (~el & gl);
      const t1lo = (h7l >>> 0) + (S1l >>> 0) + (chl >>> 0) + (KL[i] >>> 0) + (wl[i] >>> 0);
      const t1h = (h7h + S1h + chh + KH[i] + wh[i] + Math.floor(t1lo / 0x100000000)) | 0, t1l = t1lo | 0;
      // Σ0(a) = rotr28 ^ rotr34 ^ rotr39
      const S0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25));
      const S0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));
      const mjh = (ah & bh) ^ (ah & ch) ^ (bh & ch), mjl = (al & bl) ^ (al & cl) ^ (bl & cl);
      const t2lo = (S0l >>> 0) + (mjl >>> 0);
      const t2h = (S0h + mjh + Math.floor(t2lo / 0x100000000)) | 0, t2l = t2lo | 0;
      h7h = gh; h7l = gl; gh = fh; gl = fl; fh = eh; fl = el;
      const elo = (dl >>> 0) + (t1l >>> 0);
      eh = (dh + t1h + Math.floor(elo / 0x100000000)) | 0; el = elo | 0;
      dh = ch; dl = cl; ch = bh; cl = bl; bh = ah; bl = al;
      const alo = (t1l >>> 0) + (t2l >>> 0);
      ah = (t1h + t2h + Math.floor(alo / 0x100000000)) | 0; al = alo | 0;
    }
    const add = (i: number, xh: number, xl: number) => {
      const lo = (hl[i] >>> 0) + (xl >>> 0);
      hh[i] = (hh[i] + xh + Math.floor(lo / 0x100000000)) | 0; hl[i] = lo | 0;
    };
    add(0, ah, al); add(1, bh, bl); add(2, ch, cl); add(3, dh, dl); add(4, eh, el); add(5, fh, fl); add(6, gh, gl); add(7, h7h, h7l);
  }
  const out = new Uint8Array(64);
  const ov = new DataView(out.buffer);
  for (let i = 0; i < 8; i++) { ov.setInt32(i * 8, hh[i]); ov.setInt32(i * 8 + 4, hl[i]); }
  return out;
}

const utf16le = (s: string) => { const b = new Uint8Array(s.length * 2); for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); b[i * 2] = c & 0xff; b[i * 2 + 1] = c >>> 8; } return b; };
export function toBase64(b: Uint8Array): string { let s = ''; for (const x of b) s += String.fromCharCode(x); return btoa(s); }
export function fromBase64(s: string): Uint8Array { const bin = atob(s); const b = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) b[i] = bin.charCodeAt(i); return b; }

/** Excel's SHA-512 password hash: H(salt + UTF-16LE password), then H(hash + iteration) spinCount times. Base64. */
export function excelSha512Hash(password: string, saltB64: string, spinCount: number): string {
  const salt = fromBase64(saltB64), pw = utf16le(password);
  const first = new Uint8Array(salt.length + pw.length);
  first.set(salt); first.set(pw, salt.length);
  let h = sha512(first);
  const step = new Uint8Array(68);
  const sv = new DataView(step.buffer);
  for (let i = 0; i < spinCount; i++) {
    step.set(h);
    sv.setUint32(64, i, true);
    h = sha512(step);
  }
  return toBase64(h);
}

function randomSalt(): Uint8Array {
  const b = new Uint8Array(16);
  const c = (globalThis as { crypto?: { getRandomValues?(a: Uint8Array): Uint8Array } }).crypto;
  if (c?.getRandomValues) c.getRandomValues(b); else for (let i = 0; i < 16; i++) b[i] = Math.floor(Math.random() * 256);
  return b;
}

/** Hash a new password the way Excel does (SHA-512, random salt, 100,000 spins). An empty password gives no hash. */
export function hashPassword(password: string, opts: { spinCount?: number; salt?: Uint8Array } = {}): ProtectionHash | undefined {
  if (!password) return undefined;
  const spinCount = opts.spinCount ?? 100_000;
  const salt = toBase64(opts.salt ?? randomSalt());
  return { algorithm: 'SHA-512', hash: excelSha512Hash(password, salt, spinCount), salt, spinCount };
}

/** Does this password open the protection? No hash means no password is needed. */
export function checkPassword(password: string, h: ProtectionHash | undefined): boolean {
  if (!h) return true;
  if (h.algorithm === 'legacy') return legacyPasswordHash(password) === h.hash.toUpperCase();
  if (!h.salt) return false;
  return excelSha512Hash(password, h.salt, h.spinCount ?? 100_000) === h.hash;
}

// ── allow edit ranges ────────────────────────────────────────────────────

/** Ranges with a password that were opened with it in this session (not saved). */
const openedRanges = new Set<string>();
export function openAllowRange(id: string) { openedRanges.add(id); }
export function closeAllowRanges() { openedRanges.clear(); }

/** The allow-edit range holding a cell, if any (one with a password counts only once it's opened). */
export function allowRangeAt(sheet: Sheet, r: number, c: number, needOpen = true): AllowEditRange | undefined {
  return sheet.allowRanges?.find(a => inRange(a.range, r, c) && (!needOpen || !a.password || openedRanges.has(a.id)));
}

/** A cell on a protected sheet that can't be changed: locked, and not in an open allow-edit range. */
export function cellIsLocked(sheet: Sheet, r: number, c: number): boolean {
  if (!sheet.protected) return false;
  if (sheet.unlocked?.[`${r}:${c}`]) return false;
  return !allowRangeAt(sheet, r, c);
}

/** May the person select this cell (Select locked / unlocked cells)? */
export function canSelectCell(sheet: Sheet, r: number, c: number): boolean {
  if (!sheet.protected) return true;
  const o = protectionOptions(sheet);
  return cellIsLocked(sheet, r, c) ? o.selectLockedCells && o.selectUnlockedCells : o.selectUnlockedCells;
}

export function rangeHasLocked(sheet: Sheet, range: Range, maxRow = Infinity, maxCol = Infinity): boolean {
  const r2 = Math.min(range.r2, maxRow), c2 = Math.min(range.c2, maxCol);
  for (let r = range.r1; r <= r2; r++) for (let c = range.c1; c <= c2; c++) if (cellIsLocked(sheet, r, c)) return true;
  return false;
}

// ── checks ───────────────────────────────────────────────────────────────

export type ProtectedOp = 'insertRows' | 'insertColumns' | 'deleteRows' | 'deleteColumns' | 'sort' | 'filter' | 'toggleFilter';

/**
 * Can this structural change go ahead on the sheet? Like Excel: inserting needs
 * its option; deleting rows/columns and sorting also need every cell they move
 * to be unlocked; filters can be used (not added or removed) with Use AutoFilter.
 */
export function checkOp(sheet: Sheet, op: ProtectedOp, range?: Range, extent?: { rows: number; cols: number }): string | null {
  if (!sheet.protected) return null;
  const o = protectionOptions(sheet);
  const maxR = extent ? extent.rows - 1 : 2000, maxC = extent ? extent.cols - 1 : 200;
  switch (op) {
    case 'insertRows': return o.insertRows ? null : PROTECTED_MESSAGE;
    case 'insertColumns': return o.insertColumns ? null : PROTECTED_MESSAGE;
    case 'deleteRows': return o.deleteRows && (!range || !rangeHasLocked(sheet, { r1: range.r1, r2: range.r2, c1: 0, c2: maxC }, Infinity, maxC)) ? null : PROTECTED_MESSAGE;
    case 'deleteColumns': return o.deleteColumns && (!range || !rangeHasLocked(sheet, { r1: 0, r2: maxR, c1: range.c1, c2: range.c2 }, maxR)) ? null : PROTECTED_MESSAGE;
    case 'sort': return o.sort && (!range || !rangeHasLocked(sheet, range, maxR, maxC)) ? null : PROTECTED_MESSAGE;
    case 'filter': return o.autoFilter ? null : PROTECTED_MESSAGE;
    case 'toggleFilter': return PROTECTED_MESSAGE;
  }
}

const same = (a: unknown, b: unknown) => a === b || JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

/** What a trusted change may skip in checkSheetChange: an operation already checked with checkOp. */
export interface ChangeAllowance { cells?: boolean; filter?: boolean; layout?: boolean }

/**
 * Why `next` is not an allowed change of the protected sheet `prev` (null when
 * it is). Cell values and formats of locked cells, column and row sizes,
 * merges, rules, filters, objects and links are each checked against the
 * sheet's options.
 */
export function checkSheetChange(prev: Sheet, next: Sheet, allowance: ChangeAllowance = {}): string | null {
  if (prev === next || !prev.protected || !next.protected) return null;
  const o = protectionOptions(prev);
  // protection itself can only change by unprotecting first
  // (inserting or deleting rows moves the unlocked cells and edit ranges with them)
  if (!same(prev.protection, next.protection) || (!allowance.layout && (!same(prev.unlocked, next.unlocked) || !same(prev.allowRanges, next.allowRanges)))) return 'Locked cells and edit ranges can\'t change while the sheet is protected. Unprotect the sheet first.';
  if (!allowance.cells) {
    if (prev.rows !== next.rows) {
      const n = Math.max(prev.rows.length, next.rows.length);
      for (let r = 0; r < n; r++) {
        const a = prev.rows[r], b = next.rows[r];
        if (a === b) continue;
        const w = Math.max(a?.length ?? 0, b?.length ?? 0);
        for (let c = 0; c < w; c++) if ((a?.[c] ?? null) !== (b?.[c] ?? null) && cellIsLocked(prev, r, c)) return PROTECTED_MESSAGE;
      }
    }
    if (prev.merges !== next.merges && !same(prev.merges, next.merges)) return PROTECTED_MESSAGE;
  }
  if (!o.formatCells && !allowance.cells) {
    if (prev.styles !== next.styles) {
      for (const k of new Set([...Object.keys(prev.styles), ...Object.keys(next.styles)])) {
        if (prev.styles[k] === next.styles[k] || same(prev.styles[k], next.styles[k])) continue;
        const [r, c] = k.split(':').map(Number);
        if (cellIsLocked(prev, r, c)) return PROTECTED_MESSAGE;
      }
    }
    if (prev.colStyles !== next.colStyles && !same(prev.colStyles, next.colStyles)) return PROTECTED_MESSAGE;
    if (prev.condFormats !== next.condFormats && !same(prev.condFormats, next.condFormats)) return PROTECTED_MESSAGE;
  }
  if (!allowance.layout) {
    if (!o.formatColumns && (!same(prev.colWidths, next.colWidths) || !same(prev.hiddenCols, next.hiddenCols) || !same(prev.colLevels, next.colLevels))) return PROTECTED_MESSAGE;
    if (!o.formatRows && (!same(prev.rowHeights, next.rowHeights) || !same(prev.hiddenRows, next.hiddenRows) || !same(prev.rowLevels, next.rowLevels))) return PROTECTED_MESSAGE;
  }
  if (!allowance.filter && prev.filter !== next.filter) {
    // a filter can be used but not added, removed or moved
    if (!prev.filter || !next.filter || !same(prev.filter.range, next.filter.range)) return PROTECTED_MESSAGE;
    if (!o.autoFilter && !same(prev.filter.criteria, next.filter.criteria)) return PROTECTED_MESSAGE;
  }
  if (!o.editObjects && (!same(prev.charts, next.charts) || !same(prev.objects, next.objects) || !same(prev.sparklines, next.sparklines) || !same(prev.notes, next.notes))) return PROTECTED_MESSAGE;
  if (!o.insertHyperlinks && !same(prev.links, next.links)) return PROTECTED_MESSAGE;
  if (!same(prev.validations, next.validations)) return PROTECTED_MESSAGE;
  return null;
}

/** Why `next` breaks the workbook's structure protection (null when it doesn't). */
export function checkStructureChange(prev: Workbook, next: Workbook): string | null {
  if (!prev.protection?.structure || !next.protection?.structure) return null;
  if (prev.sheets === next.sheets) return null;
  if (prev.sheets.length !== next.sheets.length) return STRUCTURE_MESSAGE;
  for (let i = 0; i < prev.sheets.length; i++) {
    const a = prev.sheets[i], b = next.sheets[i];
    if (a.id !== b.id || a.name !== b.name || !!a.hidden !== !!b.hidden) return STRUCTURE_MESSAGE;
  }
  return null;
}

/** Every reason a commit is not allowed: the workbook structure, then each protected sheet that changed. */
export function checkWorkbookChange(prev: Workbook, next: Workbook, allowance: ChangeAllowance = {}): string | null {
  const s = checkStructureChange(prev, next);
  if (s) return s;
  if (prev.sheets === next.sheets) return null;
  for (const b of next.sheets) {
    const a = prev.sheets.find(x => x.id === b.id);
    if (!a || a === b) continue;
    const why = checkSheetChange(a, b, allowance);
    if (why) return why;
  }
  return null;
}
