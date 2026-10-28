import { useStore } from '../../store/store';
import { runPreparedPlan } from '../../store/prepBrief';
import { describeAction, type PrepAction } from '../prepBrief';
import { runQuery, distinctValues, type QueryInput } from '../query';
import { isError, type FieldRef, type Workbook } from '../types';
import { evaluateArithmetic } from './arithmetic';
import { workbookContext } from './context';
import { validateTaskPlan } from './validate';
import type { TaskPlan, TaskQuery, TaskRun, StepOutcome, WorkbookContext } from './contracts';

function requireTable(name: string) {
  const ts = useStore.getState().wb.tables.filter(t => t.name.toLowerCase() === name.toLowerCase());
  if (ts.length !== 1) throw new Error(`Table ${name} is missing or ambiguous.`);
  return ts[0];
}
export function queryInput(q: TaskQuery): QueryInput {
  const s = useStore.getState(), t = requireTable(q.table);
  const ds = s.model.dataset(t.id);
  const col = (name: string) => {
    const hits = (t.big?.columns.map(c => c.name) ?? ds?.headers ?? []).filter(h => h.toLowerCase() === name.toLowerCase());
    if (hits.length !== 1) throw new Error(`Column ${name} is missing or ambiguous.`);
    return { table: t.id, column: hits[0] };
  };
  const values: FieldRef[] = q.metrics.map(m => {
    if (m.rows) {
      // every row: counted on a column that is filled on every row
      const headers = t.big?.columns.map(c => c.name) ?? ds?.headers ?? [];
      const full = ds ? headers.find((_, i) => ds.cols[i]?.every(v => v !== null && v !== undefined && v !== '')) : undefined;
      return { table: t.id, column: full ?? headers[0], agg: 'count' as const, label: 'Rows' };
    }
    if (m.measure) {
      const hits = s.wb.measures.filter(x => x.name.toLowerCase() === m.measure!.toLowerCase());
      if (hits.length !== 1) throw new Error(`Measure ${m.measure} is missing or ambiguous.`);
      return { measure: hits[0].id };
    }
    return { ...col(m.column!), agg: m.aggregation };
  });
  const filters = q.filters.map(f => {
    const field = col(f.column);
    if (f.op !== 'in') return { field, op: f.op, value: f.value, value2: f.value2 };
    // values as said ("west") → the column's own keys
    const known = distinctValues(s.model, field, [], 5000);
    const keys = (f.values ?? []).map(v => known.find(k => k.label.toLowerCase() === v.toLowerCase())?.key ?? v);
    return { field, values: keys };
  });
  return {
    category: q.groupBy.map(c => ({ ...col(c), ...(q.levels?.[c] ? { dateLevel: q.levels[c] } : {}) })), values, filters, topN: q.topN, maxGroups: 500,
    ...(q.sort ? { sort: { by: 'value' as const, dir: q.sort } } : q.groupBy.some(c => q.levels?.[c]) ? { sort: { by: 'category' as const, dir: 'asc' as const } } : {}),
  };
}
function show(v: unknown) { return v === null || v === undefined ? '(Blank)' : typeof v === 'number' ? v.toLocaleString('en-US', { maximumFractionDigits: 6 }) : String(v); }

/** Only validated tool calls reach the calculation/store APIs. Model prose is never an answer value. */
async function executeTaskPlanInner(plan: TaskPlan, proposedContext: WorkbookContext, options: { workbook?: Workbook; signal?: AbortSignal; onStep?: (id: string) => void } = {}): Promise<TaskRun> {
  const s = useStore.getState(), before = s.wb, undo = s.undoStack, redo = s.redoStack;
  if (options.workbook && options.workbook !== before) throw new Error('Workbook data changed since planning. Generate a new plan.');
  const current = workbookContext(s.model);
  if (JSON.stringify(current) !== JSON.stringify(proposedContext)) throw new Error('Workbook schema changed since this plan was proposed. Generate a new plan.');
  const check = validateTaskPlan(plan, current);
  if (!check.plan) throw new Error(check.problems.map(p => p.message).join(' '));
  if (plan.clarifications.length) throw new Error('Answer the clarification questions before applying the plan.');
  const outcomes: StepOutcome[] = [];
  let subject: string | undefined;
  let expectedWorkbook = before;
  let concurrent = false;
  const ensureExclusive = () => { if (useStore.getState().wb !== expectedWorkbook) { concurrent = true; throw new Error("Workbook changed during execution. Remaining tasks were stopped; undo the completed tasks manually if needed."); } };
  try {
    for (const step of plan.steps) {
      ensureExclusive();
      if (options.signal?.aborted) throw new Error('Execution cancelled.');
      if (useStore.getState().wb.id !== before.id) throw new Error('The open workbook changed.');
      options.onStep?.(step.id);
      // Yield for progress/cancellation without holding a transaction across a network request.
      await new Promise<void>(resolve => setTimeout(resolve, 0));
      ensureExclusive();
      if (options.signal?.aborted) throw new Error('Execution cancelled.');
      if (step.kind === 'prepare') {
        const a = step.action;
        const contextual = ['types', 'summarize', 'column', 'measure', 'text', 'hierarchy'].includes(a.kind);
        const actions: PrepAction[] = contextual && subject ? [{ kind: 'load', source: subject }, a] : [a];
        const report = runPreparedPlan({ steps: actions.map(action => ({ action, said: describeAction(action) })), definitions: actions.filter(x => ['table', 'measure', 'column'].includes(x.kind)).length }, { addToReport: false, buildDashboard: false });
        if (!report || report.failed) throw new Error(report?.items.filter(i => ['failed', 'blocked', 'ask'].includes(i.status)).map(i => i.text).join(' ') || 'Preparation step produced no result.');
        if (a.kind === 'load') subject = requireTable(a.source).name;
        if (a.kind === 'rename' && subject?.toLowerCase() === a.from?.toLowerCase()) subject = a.to;
        if (a.kind === 'table') {
          const table = requireTable(a.name), ds = useStore.getState().model.dataset(table.id);
          if (!step.outputColumns?.every(c => ds?.headers.some(h => h.toLowerCase() === c.toLowerCase()))) throw new Error('Calculated table output did not match its declared schema.');
        }
        if (a.kind === 'measure') {
          const state = useStore.getState(), m = state.wb.measures.find(m => m.name === a.name);
          if (!m || isError(state.model.evalMeasure(m, []))) throw new Error(`Measure ${a.name} failed evaluation.`);
        }
        outcomes.push({ id: step.id, status: 'done', detail: describeAction(a), evidence: report.items.map(i => i.text) });
      } else if (step.kind === 'verify') {
        const state = useStore.getState(), table = requireTable(step.table), ds = state.model.dataset(table.id);
        if (!ds || table.big) throw new Error('Arithmetic verification currently requires a fully loaded in-memory table, not a large-table preview.');
        const index = new Map(ds.headers.map((h, i) => [h.toLowerCase(), i]));
        const actual = index.get(step.actual.toLowerCase());
        if (actual === undefined) throw new Error('Verification target is missing.');
        let checked = 0, skipped = 0, mismatches = 0;
        const examples: string[] = [];
        for (let r = 0; r < ds.rowCount; r++) {
          const expected = evaluateArithmetic(step.expected, name => ds.cols[index.get(name.toLowerCase()) ?? -1]?.[r]);
          const value = ds.cols[actual][r];
          if (expected === null || typeof value !== 'number' || !Number.isFinite(value)) { skipped++; continue; }
          checked++;
          if (Math.abs(value - expected) > step.tolerance + Number.EPSILON * Math.max(1, Math.abs(value), Math.abs(expected)) * 8) {
            mismatches++; if (examples.length < 5) examples.push(`Data row ${r + 1}: actual ${show(value)}, expected ${show(expected)}.`);
          }
        }
        outcomes.push({ id: step.id, status: 'done', detail: `${step.actual}: ${mismatches} mismatches among ${checked} numeric rows; ${skipped} rows could not be evaluated. Absolute tolerance ${step.tolerance}.`, evidence: examples });
      } else if (step.kind === 'profile') {
        const state = useStore.getState(), table = requireTable(step.table), ds = state.model.dataset(table.id);
        if (!ds) throw new Error('No dataset is available for profiling.');
        const rows = Math.min(ds.rowCount, 100000);
        const evidence = step.columns.map(name => {
          const i = ds.headers.findIndex(h => h.toLowerCase() === name.toLowerCase());
          if (i < 0) throw new Error(`Column ${name} has no preview data.`);
          let blanks = 0;
          for (let r = 0; r < rows; r++) { const v = ds.cols[i]?.[r]; if (v === null || v === undefined || v === '') blanks++; }
          return `${name}: ${blanks} blank of ${rows} examined. Blanks were preserved; they do not establish a zero or an entity status.`;
        });
        const unique = new Set<string>();
        for (let r = 0; r < rows; r++) unique.add(JSON.stringify(ds.cols.map(c => c[r] ?? null)));
        evidence.push(`${rows - unique.size} duplicate full rows among ${rows} examined. This does not establish the business grain or a candidate key.`);
        const scope = table.big || rows < ds.rowCount ? `Preview only: examined ${rows} of ${table.big?.rows ?? ds.rowCount} rows.` : `Examined all ${rows} table rows.`;
        outcomes.push({ id: step.id, status: 'done', detail: scope, evidence });
      } else {
        const input = queryInput(step.query);
        const { withBigAnswers } = await import('../../io/bigTables');
        const result = await withBigAnswers(useStore.getState().model, () => runQuery(useStore.getState().model, input));
        ensureExclusive();
        if (result.error) throw new Error(result.error);
        if (result.totals.some(isError) || result.rows.some(r => r.values.some(isError))) throw new Error('The calculation returned an error value.');
        const evidence = [
          `Source: ${step.query.table}. Grouping: ${step.query.groupBy.join(', ') || 'none'}. Filters: ${JSON.stringify(step.query.filters)}.`,
          `Totals: ${result.totals.map(show).join(' | ')}`,
          ...result.rows.slice(0, 30).map(r => `${r.keys.map(k => k.label).join(' / ') || 'All rows'}: ${r.values.map(show).join(' | ')}`),
          ...(result.rows.length > 30 || result.truncated ? ['Displayed result is truncated; it is not a complete row listing.'] : []),
        ];
        if (step.kind === 'chart') {
          const state = useStore.getState();
          if (!state.wb.reports.length) state.addReport();
          else if (!state.activeReportId) state.setActiveReport(state.wb.reports[0].id);
          const visual = useStore.getState().addVisual({ type: step.chartType!, title: step.title, category: input.category, values: input.values, filters: input.filters, format: {} });
          if (!visual) throw new Error('The report visual could not be created.');
        }
        outcomes.push({ id: step.id, status: 'done', detail: step.kind === 'chart' ? `Created ${step.title}` : 'Calculated answer from workbook data', evidence });
      }
      expectedWorkbook = useStore.getState().wb;
    }
    const changed = useStore.getState().wb !== before;
    if (changed) useStore.setState({ undoStack: [...undo, { wb: before, label: 'Run local task plan' }], redoStack: [] });
    return { outcomes, changed };
  } catch (err) {
    const state = useStore.getState();
    if (!concurrent && state.wb.id === before.id && state.wb !== before) {
      state.commit('Roll back local task plan', () => before);
      useStore.setState({ undoStack: undo, redoStack: redo });
    }
    const done = new Set(outcomes.map(o => o.id));
    return { changed: concurrent && state.wb !== before, outcomes: [
      ...outcomes.map(o => concurrent ? o : ({ ...o, status: 'blocked' as const, detail: o.detail + ' (plan rolled back)', evidence: undefined })),
      ...plan.steps.filter(st => !done.has(st.id)).map((st, i) => ({ id: st.id, status: i === 0 ? 'failed' as const : 'blocked' as const, detail: i === 0 ? String((err as Error).message ?? err) : 'Prerequisite plan failed; not executed.' })),
    ] };
  }
}

let executing = false;
export async function executeTaskPlan(...args: Parameters<typeof executeTaskPlanInner>): Promise<TaskRun> {
  if (executing) throw new Error('Another task plan is already running.');
  executing = true;
  try { return await executeTaskPlanInner(...args); } finally { executing = false; }
}
