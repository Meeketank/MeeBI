// wb.finance in macros: what-if analysis, statement formats, auditing, settings and templates.

import { useStore } from '../store/store';
import { useUi } from '../store/ui';
import { parseRange } from '../engine/address';
import type { Raw } from '../engine/types';
import type { ScaleUnit, NegativeStyle } from '../engine/finance/formats';
import type { SolverSpec, DataTableSpec } from '../engine/finance/whatif';
import type { TemplateKind, TemplateOptions } from '../engine/finance/templates';
import { trace } from '../ui/grid/actions';
import { goalSeekAndKeep, solve, keepSolution, createDataTable, saveScenario, showScenario, scenarioSummarySheet, applyScale, applyNegatives, applyAccounting, statementLine, setIterative, setFiscalYear, insertTemplate } from '../ui/finance/actions';

/** Select a range on the active sheet ("B2:D9", or a row like "20:20") before acting on it. */
function select(a1?: string) {
  if (!a1) return;
  const s = useStore.getState();
  const rg = parseRange(a1);
  if (!rg) throw new Error(`Bad range "${a1}"`);
  const sh = s.wb.sheets.find(x => x.id === s.activeSheetId)!;
  let c2 = rg.c2;
  if (c2 - rg.c1 > 1000) { let w = 0; for (const row of sh.rows) if (row && row.length > w) w = row.length; c2 = Math.max(rg.c1, w - 1); }
  s.select(sh.id, { r: rg.r1, c: rg.c1 }, { r: rg.r2, c: c2 });
}

export function financeApi() {
  const st = () => useStore.getState();
  return {
    goalSeek(setCell: string, target: number, byChanging: string): string {
      const r = goalSeekAndKeep(setCell, target, byChanging);
      if (!r.ok) throw new Error(r.message);
      st().toast(`Goal Seek: ${r.message}`, 'success');
      return r.message;
    },
    solve(spec: Partial<SolverSpec> & Pick<SolverSpec, 'objective' | 'vars'>): string {
      const r = solve({ goal: 'max', constraints: [], nonNegative: true, method: 'auto', ...spec });
      if (typeof r === 'string') throw new Error(r);
      if (r.status !== 'optimal' && r.status !== 'stopped') throw new Error(r.message);
      keepSolution(r.values);
      st().toast(`Solver: ${r.message.split('.')[0]}. ${spec.objective} = ${r.objective}.`, 'success');
      return r.message;
    },
    dataTable(spec: DataTableSpec, where: 'new' | 'here' = 'new') {
      const e = createDataTable(spec, where);
      if (e) throw new Error(e);
    },
    addScenario(name: string, cells: string, values?: Raw[]) {
      const e = saveScenario(name, cells, values);
      if (e) throw new Error(e);
      st().toast(`Scenario "${name}" saved. Show it from Finance, Scenarios.`, 'success');
    },
    showScenario(name: string) { if (!showScenario(name)) throw new Error(`There is no scenario called "${name}".`); },
    scenarioSummary(results: string) { const e = scenarioSummarySheet(results); if (e) throw new Error(e); },
    scale(unit: ScaleUnit, range?: string) { select(range); applyScale(unit, !range); },
    negatives(style: NegativeStyle = 'parens', zeroDash = false, range?: string) { select(range); applyNegatives(style, zeroDash, !range); },
    accounting(range?: string) { select(range); applyAccounting(2, !range); },
    line(kind: 'top' | 'double' | 'total' | 'none', range?: string) { select(range); statementLine(kind); },
    trace(kind: 'pre' | 'dep', cell?: string) { select(cell); trace(kind); },
    clearArrows() { useUi.getState().setTrace(null); },
    iterative(on: boolean, maxIterations = 100, maxChange = 0.001) { setIterative(on, maxIterations, maxChange); },
    fiscalYear(startMonth: number) { setFiscalYear(startMonth); },
    template(kind: TemplateKind, options: TemplateOptions = {}): string { return insertTemplate(kind, options); },
  };
}
