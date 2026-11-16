// Formulas from files made before dynamic arrays. Excel stores a formula either as an array
// formula (it spills, or was entered with Ctrl+Shift+Enter) or as a plain formula, and it works a
// plain one out with implicit intersection: =A:A*2 in row 5 means =A5*2, =ABS(G7:G12) in row 9
// means =ABS(G9). Here formulas spill by default, so a plain formula that would spill is marked
// =@( … ), which works it out the old way. Excel 365 does the same when it opens such a file
// (it shows =@A:A*2). The mark comes off again when the file is saved (toFileFormula).

import type { Workbook } from '../engine/types';
import type { CalcEngine } from '../engine/calc';
import { isError } from '../engine/types';

export function applyImplicitIntersection(wb: Workbook, engine: CalcEngine, cells: { sheet: string; r: number; c: number }[] | undefined): { wb: Workbook; changed: number } {
  if (!cells?.length) return { wb, changed: 0 };
  const bySheet = new Map<string, { r: number; c: number }[]>();
  for (const x of cells) {
    const sh = wb.sheets.find(s => s.name === x.sheet);
    if (!sh) continue;
    const raw = sh.rows[x.r]?.[x.c];
    if (typeof raw !== 'string' || !raw.startsWith('=') || raw.startsWith('=@(')) continue;
    const spill = engine.spillRangeAt(sh.id, x.r, x.c);
    const v = engine.getValue(sh.id, x.r, x.c);
    const spills = (spill && spill.r1 === x.r && spill.c1 === x.c && (spill.r2 > x.r || spill.c2 > x.c)) || (isError(v) && v.code === '#SPILL!');
    if (!spills) continue;
    let list = bySheet.get(sh.id); if (!list) bySheet.set(sh.id, list = []);
    list.push(x);
  }
  if (!bySheet.size) return { wb, changed: 0 };
  let changed = 0;
  const sheets = wb.sheets.map(sh => {
    const list = bySheet.get(sh.id);
    if (!list) return sh;
    const rows = sh.rows.slice();
    for (const { r, c } of list) {
      const row = rows[r] = rows[r].slice();
      row[c] = '=@(' + (row[c] as string).slice(1) + ')';
      changed++;
    }
    return { ...sh, rows };
  });
  return { wb: { ...wb, sheets }, changed };
}
