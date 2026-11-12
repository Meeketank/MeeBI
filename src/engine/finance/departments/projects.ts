// Department add-on. Projects (PMO): the earned value tracker.
// Loaded only once the add-on is installed; it registers its sheets with the add-on registry.

import type { Sheet } from '../../types';
import { newId } from '../../address';
import { Builder, A, pick, TITLE, NOTE, SUBTOTAL, NUM, PCT, DATE } from '../builder';
import { BAD, range, head, results } from './shared';
import type { ProjectTrackerOptions } from './shared';
import { registerBuilders } from '../addonRegistry';

// ── Projects: earned value tracker ──────────────────────────────────────

export function projectTrackerTemplate(o: ProjectTrackerOptions = {}, name = 'Project Tracker'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Project tracker with earned value', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Planned value assumes each task\'s budget is spent evenly from start to finish; earned value is budget times % complete.', NOTE);
  b.put(3, 0, 'Project'); b.input(3, 1, o.example ? 'Warehouse automation' : null);
  b.put(4, 0, 'Status date'); b.input(4, 1, pick(o.statusDate, 46330, o), DATE);
  const SD = '$B$5';
  const H = 22, first = 23, rows = 40, last = first + rows - 1;
  head(b, H, ['Task', 'Owner', 'Start', 'Finish', 'Working days', 'Budget', '% complete', 'Actual cost', 'Planned %', 'Planned value (PV)', 'Earned value (EV)', 'Schedule variance', 'Cost variance', 'SPI', 'CPI', 'Status'], [0, 1, 15]);
  const ex: [string, string, number, number, number, number, number][] = [
    ['Requirements', 'Meera', 46204, 46225, 300000, 1, 320000],
    ['Design', 'Vikram', 46226, 46265, 600000, 1, 560000],
    ['Build', 'Rohan', 46266, 46355, 2_400_000, 0.55, 1_500_000],
    ['Testing', 'Asha', 46330, 46385, 500000, 0.1, 40000],
    ['Go-live and training', 'Meera', 46386, 46400, 200000, 0, 0],
  ];
  for (let r = first; r <= last; r++) {
    const e = o.example ? ex[r - first] : undefined;
    b.input(r, 0, e?.[0] ?? null); b.input(r, 1, e?.[1] ?? null); b.input(r, 2, e?.[2] ?? null, DATE); b.input(r, 3, e?.[3] ?? null, DATE);
    b.input(r, 5, e?.[4] ?? null, NUM); b.input(r, 6, e?.[5] ?? null, '0%'); b.input(r, 7, e?.[6] ?? null, NUM);
    const [st, fi, bud, pc, ac, pp, pv, ev, spi] = [2, 3, 5, 6, 7, 8, 9, 10, 13].map(c => A(r, c));
    b.put(r, 4, `=IF(OR(${st}="",${fi}=""),"",NETWORKDAYS(${st},${fi}))`, { nf: '0' });
    b.put(r, 8, `=IF(OR(${st}="",${fi}="",${SD}=""),"",IF(${SD}<${st},0,IF(${SD}>=${fi},1,(${SD}-${st})/(${fi}-${st}))))`, { nf: '0%' });
    b.put(r, 9, `=IF(OR(${pp}="",${bud}=""),"",${bud}*${pp})`, { nf: NUM });
    b.put(r, 10, `=IF(${bud}="","",${bud}*N(${pc}))`, { nf: NUM });
    b.put(r, 11, `=IF(OR(${ev}="",${pv}=""),"",${ev}-${pv})`, { nf: NUM });
    b.put(r, 12, `=IF(OR(${ev}="",${ac}=""),"",${ev}-${ac})`, { nf: NUM });
    b.put(r, 13, `=IF(OR(${ev}="",N(${pv})=0),"",${ev}/${pv})`, { nf: '0.00' });
    b.put(r, 14, `=IF(OR(${ev}="",N(${ac})=0),"",${ev}/${ac})`, { nf: '0.00' });
    b.put(r, 15, `=IF(${A(r, 0)}="","",IF(N(${pc})>=1,"Done",IF(AND(${fi}<>"",${SD}<>"",${SD}>${fi}),"Overdue",IF(AND(${spi}<>"",N(${spi})<0.9),"Behind",IF(N(${pp})=0,"Not started","On track")))))`);
  }
  b.validations.push({ id: newId('dv'), range: { r1: first, c1: 6, r2: last, c2: 6 }, rule: { kind: 'decimal', op: 'between', v1: '0', v2: '1' }, allowBlank: true, strict: true, inputMessage: '0% to 100%', errorMessage: '% complete runs from 0% to 100%.' });
  const rng = range(first, last);
  b.section(6, 'Earned value summary', 2);
  const s = (c: number) => `SUM(${rng(c)})`;
  results(b, 7, [
    ['Budget at completion (BAC)', `=${s(5)}`, NUM, { b: true }],
    ['Planned value to date (PV)', `=${s(9)}`, NUM],
    ['Earned value to date (EV)', `=${s(10)}`, NUM],
    ['Actual cost to date (AC)', `=${s(7)}`, NUM],
    ['Schedule variance (EV less PV)', '=B10-B9', NUM],
    ['Cost variance (EV less AC)', '=B10-B11', NUM],
    ['Schedule performance index (SPI)', '=IF(B9=0,"",B10/B9)', '0.00', { b: true }],
    ['Cost performance index (CPI)', '=IF(B11=0,"",B10/B11)', '0.00', { b: true }],
    ['Estimate at completion (EAC = BAC / CPI)', '=IF(OR(B15="",N(B15)=0),"",B8/B15)', NUM, SUBTOTAL],
    ['Estimate to complete (EAC less AC)', '=IF(B16="","",B16-B11)', NUM],
    ['Variance at completion (BAC less EAC)', '=IF(B16="","",B8-B16)', NUM],
    ['Cost efficiency needed for the rest (TCPI)', '=IF(OR(B8=0,B8-B11=0),"",(B8-B10)/(B8-B11))', '0.00'],
    ['Overall % complete', '=IF(B8=0,"",B10/B8)', PCT],
    ['Tasks overdue or behind', `=COUNTIF(${rng(15)},"Overdue")+COUNTIF(${rng(15)},"Behind")`, '0', BAD],
  ]);
  b.put(13, 2, 'Below 1: behind schedule', NOTE); b.put(14, 2, 'Below 1: over budget', NOTE);
  return b.sheet(name, { 0: 300, 1: 110, 2: 100, 3: 100, 4: 90, 5: 110, 6: 90, 7: 110, 8: 80, 9: 120, 10: 120, 11: 110, 12: 110, 13: 70, 14: 70, 15: 100 });
}

registerBuilders({ projectTracker: projectTrackerTemplate } as never);
