// Sheet actions shared by the ribbon, context menu and keyboard shortcuts.

import { useStore } from '../../store/store';
import { useUi, type TraceArrow } from '../../store/ui';
import { isFormula } from '../../engine/formula/parser';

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

/** The last trace, so pressing the same command again adds the next level of arrows (like Excel). */
let lastTrace: { kind: 'pre' | 'dep'; sid: string; r: number; c: number; level: number; frontier: { sid: string; r: number; c: number }[]; arrows: TraceArrow[]; cells: { sid: string; r: number; c: number }[] } | null = null;

/** Trace precedents (Ctrl+[) or dependents (Ctrl+]) of the active cell with arrows; again for one more level. */
export function trace(kind: 'pre' | 'dep') {
  const s = useStore.getState();
  const ui = useUi.getState();
  const { r1: r, c1: c } = s.selectedRange();
  const sid = s.activeSheetId;
  const again = lastTrace && ui.arrows && lastTrace.kind === kind && lastTrace.sid === sid && lastTrace.r === r && lastTrace.c === c;
  const state = again ? lastTrace! : { kind, sid, r, c, level: 0, frontier: [{ sid, r, c }], arrows: [] as TraceArrow[], cells: [] as { sid: string; r: number; c: number }[] };
  const seen = new Set(state.cells.map(x => `${x.sid}|${x.r}|${x.c}`));
  const arrows = [...state.arrows], cells = [...state.cells];
  const next: { sid: string; r: number; c: number }[] = [];
  const isF = (x: { sid: string; r: number; c: number }) => isFormula(s.wb.sheets.find(q => q.id === x.sid)?.rows[x.r]?.[x.c]);
  for (const at of state.frontier) {
    if (kind === 'pre') {
      const p = s.engine.precedentsOf(at.sid, at.r, at.c);
      for (const x of p.cells) {
        arrows.push({ from: { sid: x.sid, r1: x.r, c1: x.c, r2: x.r, c2: x.c }, to: at });
        if (!seen.has(`${x.sid}|${x.r}|${x.c}`)) { seen.add(`${x.sid}|${x.r}|${x.c}`); cells.push(x); if (isF(x)) next.push(x); }
      }
      for (const x of p.ranges) {
        arrows.push({ from: { sid: x.sid, ...x.range }, to: at });
        for (let rr = x.range.r1; rr <= Math.min(x.range.r2, x.range.r1 + 200); rr++) for (let cc = x.range.c1; cc <= Math.min(x.range.c2, x.range.c1 + 50); cc++) {
          const k = `${x.sid}|${rr}|${cc}`;
          if (seen.has(k)) continue;
          seen.add(k); cells.push({ sid: x.sid, r: rr, c: cc });
          if (isF({ sid: x.sid, r: rr, c: cc }) && next.length < 400) next.push({ sid: x.sid, r: rr, c: cc });
        }
      }
    } else {
      for (const x of s.engine.dependentsOf(at.sid, at.r, at.c)) {
        arrows.push({ from: { sid: at.sid, r1: at.r, c1: at.c, r2: at.r, c2: at.c }, to: x });
        const k = `${x.sid}|${x.r}|${x.c}`;
        if (!seen.has(k)) { seen.add(k); cells.push(x); next.push(x); }
      }
    }
  }
  if (!cells.length) {
    lastTrace = null;
    ui.setTrace(null);
    s.toast(kind === 'pre' ? 'The active cell has no precedents.' : 'No formulas refer to the active cell.', 'info');
    return;
  }
  if (again && cells.length === state.cells.length) { s.toast(`No more ${kind === 'pre' ? 'precedents' : 'dependents'} to trace.`, 'info'); return; }
  lastTrace = { kind, sid, r, c, level: state.level + 1, frontier: next, arrows, cells };
  ui.setTrace(cells, arrows.slice(0, 2000));
  if (state.level === 0 && next.length) s.toast(`Press ${kind === 'pre' ? 'Ctrl+[' : 'Ctrl+]'} or the button again to trace the next level. Esc clears the arrows.`, 'info');
}
