import { useStore } from '../../store/store';
import { formatValue } from '../../engine/format';
import { getStyle, usedExtent } from '../../engine/workbook';
import { bigBridge } from '../../store/bigBridge';

let last = '';
export const lastTsv = () => last;

/** Displayed values of the current selection as TSV (what Excel puts on the clipboard). */
export function selectionTsv(): string {
  const s = useStore.getState();
  const sheet = s.wb.sheets.find(x => x.id === s.activeSheetId)!;
  const rg = s.selectedRange();
  const ext = usedExtent(sheet);
  const r2 = Math.min(rg.r2, Math.max(rg.r1, ext.rows - 1)), c2 = Math.min(rg.c2, Math.max(rg.c1, ext.cols - 1));
  const lines: string[] = [];
  for (let r = rg.r1; r <= r2; r++) {
    const cells: string[] = [];
    for (let c = rg.c1; c <= c2; c++) {
      const t = formatValue(s.engine.getValue(sheet.id, r, c), getStyle(sheet, r, c)?.nf).text;
      cells.push(/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t);
    }
    lines.push(cells.join('\t'));
  }
  return lines.join('\n');
}

export function rememberCopied(tsv: string) { last = tsv; }

export async function copyToSystem(cut: boolean) {
  const bb = bigBridge(useStore.getState().activeSheetId);
  if (bb) return bb.copy(cut);
  const tsv = selectionTsv();
  last = tsv;
  useStore.getState().copy(cut);
  try { await navigator.clipboard.writeText(tsv); } catch { /* clipboard permission denied: internal clipboard still works */ }
}

export async function pasteFromSystem(mode: 'all' | 'values' | 'formats' | 'formulas' | 'transpose' = 'all') {
  const s = useStore.getState();
  const bb = bigBridge(s.activeSheetId);
  if (bb) {
    if (mode === 'all') return bb.paste();
    let t = '';
    try { t = await navigator.clipboard.readText(); } catch { /* use what was copied here */ }
    return bb.pasteSpecial(t || last, { what: mode === 'transpose' ? 'all' : mode, op: 'none', skipBlanks: false, transpose: mode === 'transpose' });
  }
  const target = s.selectedRange();
  let text = '';
  try { text = await navigator.clipboard.readText(); } catch { /* fall back to the internal clipboard */ }
  const cb = s.clipboard;
  if (cb && (!text || text === last)) s.pasteInternal({ r: target.r1, c: target.c1 }, cb, mode);
  else if (text) s.pasteText({ r: target.r1, c: target.c1 }, text);
  else s.toast('Nothing to paste. Use Ctrl+V to paste from other apps.', 'info');
}
