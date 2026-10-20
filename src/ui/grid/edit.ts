// Cell editing state shared by the in-cell editor and the formula bar,
// including Excel's "point mode" (click or arrow-key to insert references).

import { create } from 'zustand';
import type { Range, Raw, Sheet, Value } from '../../engine/types';
import { isError } from '../../engine/types';
import { useStore, isLocked, PIVOT_READ_ONLY } from '../../store/store';
import { PROTECTED_MESSAGE, allowRangeAt } from '../../engine/protection';
import { useUi } from '../../store/ui';
import { pivotAt } from '../../engine/pivotLayout';
import { getRaw, getStyle } from '../../engine/workbook';
import { isFormula, tokenize, refToString } from '../../engine/formula/parser';
import { formatValue, isDateFormat } from '../../engine/format';
import { rangeToA1, quoteSheetName } from '../../engine/address';

/** Cycle $ anchoring of the reference at the caret (Excel's F4). */
export function toggleAbsolute(text: string, caret: number): { text: string; caret: number } | null {
  if (!text.startsWith('=')) return null;
  let toks;
  try { toks = tokenize(text.slice(1)); } catch { return null; }
  let pos = 1;
  for (const t of toks) {
    const start = pos, end = pos + t.s.length;
    pos = end;
    if (t.t !== 'ref' || caret < start || caret > end) continue;
    const cyc = (p: typeof t.ref.a) => {
      const state = (p.colAbs ? 2 : 0) + (p.rowAbs ? 1 : 0); // 0 A1, 3 $A$1, 1 A$1, 2 $A1
      const next = { 0: 3, 3: 1, 1: 2, 2: 0 }[state as 0 | 1 | 2 | 3];
      return { ...p, colAbs: next >= 2, rowAbs: next % 2 === 1 };
    };
    const ref = { ...t.ref, a: cyc(t.ref.a), b: t.ref.b ? cyc(t.ref.b) : undefined };
    const s = refToString(ref);
    return { text: text.slice(0, start) + s + text.slice(end), caret: start + s.length };
  }
  return null;
}

export interface EditState {
  active: boolean;
  sheetId: string;
  r: number;
  c: number;
  text: string;
  caret: number;
  origin: 'cell' | 'bar';
  /** 'enter': started by typing — arrows commit/point. 'edit': F2/double-click — arrows move the caret. */
  mode: 'enter' | 'edit';
  /** Span of the reference most recently inserted by pointing, so it can be replaced as the pointer moves. */
  refSpan?: { start: number; end: number; anchor: { r: number; c: number }; focus: { r: number; c: number }; sheetId: string };
  error?: string;
  start(sheetId: string, r: number, c: number, text: string, mode: 'enter' | 'edit', origin?: 'cell' | 'bar'): void;
  setText(text: string, caret?: number): void;
  setCaret(caret: number): void;
  cancel(): void;
  commit(move?: 'down' | 'up' | 'right' | 'left' | 'none'): boolean;
  insertRef(sheetId: string, anchor: { r: number; c: number }, focus: { r: number; c: number }, extend?: boolean): void;
}

/** Text shown in the formula bar / editor for a cell (Excel-like). */
export function editTextFor(sheet: Sheet, r: number, c: number, value?: Value): string {
  const raw: Raw = getRaw(sheet, r, c);
  if (raw === null) return '';
  if (isFormula(raw)) return raw as string;
  if (typeof raw === 'boolean') return raw ? 'TRUE' : 'FALSE';
  if (typeof raw === 'number') {
    const nf = getStyle(sheet, r, c)?.nf;
    if (isDateFormat(nf)) return formatValue(raw, /[hs]/i.test(nf!) && raw % 1 !== 0 ? (Math.floor(raw) ? 'yyyy-mm-dd hh:mm' : 'hh:mm') : 'yyyy-mm-dd').text;
    if (nf && nf.includes('%')) return `${parseFloat((raw * 100).toPrecision(15))}%`;
    return String(parseFloat(raw.toPrecision(15)));
  }
  const s = String(raw);
  // text that would otherwise be read as a number/date/formula keeps a leading apostrophe
  if (/^[=+\-]/.test(s) || (value !== undefined && typeof value === 'string' && /^[\d.,%$₹()-]+$/.test(s.trim()) && s.trim() !== '')) return "'" + s;
  return s;
}

// Excel returns to the column where a run of Tab entries started when Enter is pressed.
let tabStartCol: number | null = null;
/** Excel: after typing across a row with Tab, Enter returns to the column the row started in. */
export const tabStart = {
  note(c: number) { tabStartCol ??= c; },
  take(): number | null { const c = tabStartCol; tabStartCol = null; return c; },
  clear() { tabStartCol = null; },
};

const REF_ALLOWED_BEFORE = new Set(['=', '(', ',', ';', '+', '-', '*', '/', '^', '&', '<', '>', ':', '{']);

/** Can a reference be inserted at the caret (Excel point mode)? */
export function canInsertRef(text: string, caret: number, refSpan?: { end: number }): boolean {
  if (!text.startsWith('=')) return false;
  if (refSpan && refSpan.end === caret) return true;
  let i = caret - 1;
  while (i >= 0 && text[i] === ' ') i--;
  if (i < 0) return false;
  // not inside a string
  let q = false;
  for (let k = 0; k < caret; k++) if (text[k] === '"') q = !q;
  if (q) return false;
  if (caret < text.length && /[A-Za-z0-9_$]/.test(text[caret])) return false;
  return REF_ALLOWED_BEFORE.has(text[i]);
}

/** A cell reference typed just before the caret and followed by a colon ("=SUM(N5:"), so pointing extends from it. */
export function typedRangeStart(text: string, caret: number): { start: number; cell: { r: number; c: number } } | null {
  const m = /(\$?([A-Za-z]{1,7})\$?(\d+)):$/.exec(text.slice(0, caret));
  if (!m) return null;
  const before = text[m.index - 1];
  if (before !== undefined && /[A-Za-z0-9_.!]/.test(before)) return null;
  const c = m[2].toUpperCase().split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  return { start: m.index, cell: { r: parseInt(m[3], 10) - 1, c } };
}

/** A cell or range reference typed or present just before the caret ("=SMALL(I159" or "=SUM(I1:I159"), so Shift+click pointing extends it into a full range. */
export function typedCellOrRangeRef(text: string, caret: number): { start: number; end: number; cell: { r: number; c: number } } | null {
  const mr = /(\$?([A-Za-z]{1,7})\$?(\d+)):(\$?([A-Za-z]{1,7})\$?(\d+))$/.exec(text.slice(0, caret));
  if (mr) {
    const before = text[mr.index - 1];
    if (before === undefined || !/[A-Za-z0-9_.!]/.test(before)) {
      const c = mr[2].toUpperCase().split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
      const r = parseInt(mr[3], 10) - 1;
      return { start: mr.index, end: caret, cell: { r, c } };
    }
  }
  const mc = /(\$?([A-Za-z]{1,7})\$?(\d+))$/.exec(text.slice(0, caret));
  if (mc) {
    const before = text[mc.index - 1];
    if (before === undefined || !/[A-Za-z0-9_.!]/.test(before)) {
      const c = mc[2].toUpperCase().split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
      const r = parseInt(mc[3], 10) - 1;
      return { start: mc.index, end: caret, cell: { r, c } };
    }
  }
  return null;
}

export const useEdit = create<EditState>((set, get) => ({
  active: false, sheetId: '', r: 0, c: 0, text: '', caret: 0, origin: 'cell', mode: 'enter',
  start(sheetId, r, c, text, mode, origin = 'cell') {
    const sh = useStore.getState().wb.sheets.find(x => x.id === sheetId);
    if (sh && isLocked(sh, r, c)) {
      const er = allowRangeAt(sh, r, c, false);
      if (er?.password) { useUi.getState().open('unlockRange', { rangeId: er.id }); return; }
      useStore.getState().toast(PROTECTED_MESSAGE, 'error');
      return;
    }
    if (pivotAt(useStore.getState().wb, sheetId, r, c)) { useStore.getState().toast(PIVOT_READ_ONLY, 'error'); return; }
    set({ active: true, sheetId, r, c, text, caret: text.length, mode, origin, refSpan: undefined, error: undefined });
    useStore.getState().setEditing(true);
  },
  setText(text, caret) {
    const st = get();
    // typing anything other than extending the pointed ref ends that ref
    const keep = st.refSpan && caret !== undefined && caret === st.refSpan.end && text.length === st.text.length;
    set({ text, caret: caret ?? text.length, refSpan: keep ? st.refSpan : undefined, error: undefined });
  },
  setCaret(caret) {
    const st = get();
    if (caret === st.caret) return;
    set({ caret, refSpan: st.refSpan && st.refSpan.end === caret ? st.refSpan : undefined });
  },
  cancel() {
    set({ active: false, refSpan: undefined, error: undefined });
    useStore.getState().setEditing(false);
  },
  commit(move = 'down') {
    const st = get();
    if (!st.active) return true;
    const store = useStore.getState();
    const sh = store.wb.sheets.find(x => x.id === st.sheetId);
    const rowCount = sh?.rows?.length ?? 0;
    const isBig = rowCount > 15000;
    if (isBig) {
      useUi.getState().setLoading({
        title: 'Applying edit...',
        stage: `Updating ${rowCount.toLocaleString()} rows and recalculating...`,
        done: 0.5,
      });
    }
    const err = store.setCellInput(st.sheetId, st.r, st.c, st.text);
    if (isBig) {
      setTimeout(() => useUi.getState().setLoading(null), 100);
    }
    if (err) { set({ error: err }); store.toast(st.text.startsWith('=') ? `There's a problem with this formula: ${err}` : err, 'error'); return false; }
    set({ active: false, refSpan: undefined });
    store.setEditing(false);
    if (store.activeSheetId !== st.sheetId) store.setActiveSheet(st.sheetId);
    const d = { down: [1, 0], up: [-1, 0], right: [0, 1], left: [0, -1], none: [0, 0] }[move];
    let c = Math.max(0, st.c + d[1]);
    const r = Math.max(0, st.r + d[0]);
    if (move === 'right') tabStartCol ??= st.c;
    else if (move === 'down' && tabStartCol !== null) { c = tabStartCol; tabStartCol = null; }
    else tabStartCol = null;
    store.select(st.sheetId, { r, c });
    return true;
  },
  insertRef(sheetId, anchor, focus, extend) {
    const st = get();
    const range: Range = { r1: Math.min(anchor.r, focus.r), c1: Math.min(anchor.c, focus.c), r2: Math.max(anchor.r, focus.r), c2: Math.max(anchor.c, focus.c) };
    const wb = useStore.getState().wb;
    const sheetName = wb.sheets.find(s => s.id === sheetId)?.name ?? '';
    const activeId = useStore.getState().activeSheetId;
    const editingSheetId = st.sheetId || activeId;
    const targetSheetId = sheetId || activeId;
    const isDifferentSheet = targetSheetId !== editingSheetId;
    const ref = (isDifferentSheet ? quoteSheetName(sheetName) + '!' : '') + rangeToA1(range);
    let start = st.caret, end = st.caret;
    if (st.refSpan && (extend || st.refSpan.end === st.caret)) { start = st.refSpan.start; end = st.refSpan.end; }
    const text = st.text.slice(0, start) + ref + st.text.slice(end);
    set({ text, caret: start + ref.length, refSpan: { start, end: start + ref.length, anchor, focus, sheetId: targetSheetId } });
  },
}));

export const REF_COLORS = ['#2563eb', '#dc2626', '#7c3aed', '#059669', '#d97706', '#db2777', '#0891b2'];

/** References in the formula being edited, for coloured highlighting. */
export function formulaRefs(text: string, currentSheetName: string): { range: Range; sheet?: string; color: string; start: number; end: number }[] {
  if (!text.startsWith('=')) return [];
  const out: { range: Range; sheet?: string; color: string; start: number; end: number }[] = [];
  let toks;
  try { toks = tokenize(text.slice(1)); } catch { return out; }
  let pos = 1, i = 0;
  const seen = new Map<string, string>();
  for (const t of toks) {
    const start = pos;
    pos += t.s.length;
    if (t.t !== 'ref') continue;
    const a = t.ref.a, b = t.ref.b ?? t.ref.a;
    if (a.row === undefined || a.col === undefined || b.row === undefined || b.col === undefined) continue;
    const range = { r1: Math.min(a.row, b.row), c1: Math.min(a.col, b.col), r2: Math.max(a.row, b.row), c2: Math.max(a.col, b.col) };
    const key = (t.ref.sheet ?? currentSheetName).toLowerCase() + rangeToA1(range);
    let color = seen.get(key);
    if (!color) { color = REF_COLORS[i++ % REF_COLORS.length]; seen.set(key, color); }
    out.push({ range, sheet: t.ref.sheet, color, start, end: pos });
  }
  return out;
}

export function valueTitle(v: Value): string | undefined {
  if (isError(v)) {
    const help: Record<string, string> = {
      '#DIV/0!': 'Division by zero.', '#N/A': 'Value not available (lookup found no match).', '#NAME?': 'Unknown function or name, or a formula syntax problem.',
      '#REF!': 'Invalid cell reference.', '#VALUE!': 'Wrong type of argument.', '#NUM!': 'Invalid number.', '#SPILL!': 'The result needs empty cells to spill into.',
      '#CIRC!': 'Circular reference: the formula refers to its own result.', '#CALC!': 'Calculation problem (empty array or chain too deep).',
      '#BUSY!': 'The answer is still being worked out.', '#PYTHON!': 'The Python code failed.',
    };
    return `${v.code}: ${v.detail ? v.detail + '. ' : ''}${help[v.code] ?? ''}`;
  }
  return undefined;
}
