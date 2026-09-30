// Sheet actions shared by the ribbon, context menu and keyboard shortcuts.

import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';

export function outlineBorder() {
  const s = useStore.getState();
  const rg = s.selectedRange();
  s.updateSheet(s.activeSheetId, sh => {
    const styles = { ...sh.styles };
    const put = (r: number, c: number, side: 't' | 'b' | 'l' | 'r') => {
      const k = `${r}:${c}`; const cur = styles[k] ?? sh.colStyles[c] ?? {};
      styles[k] = { ...cur, bd: { ...(cur.bd || {}), [side]: '#000000' } };
    };
    const r2 = Math.min(rg.r2, rg.r1 + 5000);
    for (let c = rg.c1; c <= rg.c2; c++) { put(rg.r1, c, 't'); put(r2, c, 'b'); }
    for (let r = rg.r1; r <= r2; r++) { put(r, rg.c1, 'l'); put(r, rg.c2, 'r'); }
    return { ...sh, styles };
  }, 'Borders');
}

export function trace(kind: 'pre' | 'dep') {
  const s = useStore.getState();
  const { r1: r, c1: c } = s.selectedRange();
  const sid = s.activeSheetId;
  const cells = kind === 'pre'
    ? (() => {
      const p = s.engine.precedentsOf(sid, r, c);
      const out = [...p.cells];
      p.ranges.forEach(x => { for (let rr = x.range.r1; rr <= Math.min(x.range.r2, x.range.r1 + 200); rr++) for (let cc = x.range.c1; cc <= Math.min(x.range.c2, x.range.c1 + 50); cc++) out.push({ sid: x.sid, r: rr, c: cc }); });
      return out;
    })()
    : s.engine.dependentsOf(sid, r, c);
  useUi.getState().setTrace(cells.length ? cells : null);
  if (!cells.length) s.toast(kind === 'pre' ? 'The active cell has no precedents.' : 'No formulas refer to the active cell.', 'info');
}
