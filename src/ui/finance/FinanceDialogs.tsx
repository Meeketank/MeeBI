// Dialogs for the Finance tab: Solver, Data table, Scenario manager, Iterative
// calculation, Fiscal year and Templates.

import { useMemo, useState } from 'react';
import { Plus, Trash2, Eye, Pencil } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Modal, Btn, TextInput, Select, Field, Checkbox, cx } from '../common';
import { colToLetters } from '../../engine/address';
import { getRaw } from '../../engine/workbook';
import { isFormula } from '../../engine/formula/parser';
import { formatValue } from '../../engine/format';
import { parseDateString, serialToParts, todaySerial } from '../../engine/values';
import { parseSeries, type ConstraintOp, type SolverConstraint, type SolverSpec, type SolverOutcome } from '../../engine/finance/whatif';
import { TEMPLATES, TEMPLATE_GROUPS, type TemplateKind, type TemplateOptions } from '../../engine/finance/templates';
import { fiscalYear } from '../../engine/formula/functions-finance';
import { PluginManager } from '../labs/PluginManager';
import { useAddons, groupAvailable } from '../../store/addons';
import type { AddonId } from '../../engine/finance/addonRegistry';
import { solve, keepSolution, createDataTable, scenariosOf, saveScenario, deleteScenario, showScenario, scenarioSummarySheet, setIterative, setFiscalYear, insertTemplate, MONTHS, suggestInputs, cellLabel } from './actions';

export function FinanceDialogs() {
  const dialog = useUi(s => s.dialog);
  if (!dialog) return null;
  const close = () => useUi.getState().close();
  switch (dialog.kind) {
    case 'solver': return <SolverDialog onClose={close} />;
    case 'dataTable': return <DataTableDialog onClose={close} />;
    case 'scenarios': return <ScenarioDialog onClose={close} />;
    case 'iterative': return <IterativeDialog onClose={close} />;
    case 'fiscalYear': return <FiscalYearDialog onClose={close} />;
    // departments are installed in the Plug-ins panel; an older "addons" link opens it there
    case 'addons': return <PluginManager onClose={close} focus={(dialog.payload as { focus?: AddonId } | undefined)?.focus} />;
    case 'templates': return <TemplatesDialog onClose={close} initial={(dialog.payload as { kind?: TemplateKind } | undefined)?.kind} />;
    default: return null;
  }
}

const activeCell = () => { const a = useStore.getState().selectedRange(); return `${colToLetters(a.c1)}${a.r1 + 1}`; };
const Msg = ({ tone, children }: { tone: 'ok' | 'bad' | 'info'; children: React.ReactNode }) => (
  <p className={cx('rounded px-3 py-2 text-sm', tone === 'ok' ? 'bg-emerald-50 text-emerald-800' : tone === 'bad' ? 'bg-red-50 text-red-700' : 'bg-slate-50 text-slate-700')}>{children}</p>
);

// ── Solver ──────────────────────────────────────────────────────────────

/** The last model set up on each sheet, so reopening Solver keeps it (like Excel). */
const lastSolver = new Map<string, SolverSpec>();

const OPS: { value: ConstraintOp; label: string }[] = [
  { value: '<=', label: '<=' }, { value: '>=', label: '>=' }, { value: '=', label: '=' }, { value: 'int', label: 'whole number' }, { value: 'bin', label: 'binary (0 or 1)' },
];

function SolverDialog({ onClose }: { onClose: () => void }) {
  const sid = useStore(s => s.activeSheetId);
  const saved = lastSolver.get(sid);
  const [spec, setSpec] = useState<SolverSpec>(saved ?? { objective: activeCell(), goal: 'max', vars: '', constraints: [], nonNegative: true, method: 'auto' });
  const [target, setTarget] = useState(saved?.target !== undefined ? String(saved.target) : '0');
  const [result, setResult] = useState<SolverOutcome | string | null>(null);
  const [busy, setBusy] = useState(false);
  const patch = (p: Partial<SolverSpec>) => setSpec(x => ({ ...x, ...p }));
  const setK = (i: number, p: Partial<SolverConstraint>) => patch({ constraints: spec.constraints.map((k, j) => (j === i ? { ...k, ...p } : k)) });
  const run = () => {
    const full: SolverSpec = { ...spec, target: spec.goal === 'value' ? Number(target) : undefined, constraints: spec.constraints.filter(k => k.lhs.trim()) };
    lastSolver.set(sid, full);
    setBusy(true);
    // let the button show its busy state before the work starts
    setTimeout(() => { setResult(solve(full)); setBusy(false); }, 10);
  };
  const s = useStore.getState();
  const fmtCell = (sidX: string, r: number, c: number, v: number) => formatValue(v, s.wb.sheets.find(x => x.id === sidX)?.styles[`${r}:${c}`]?.nf).text;
  return (
    <Modal title="Solver" onClose={onClose} width={640} footer={<>
      <Btn onClick={onClose}>Close</Btn>
      {result && typeof result === 'object' && (result.status === 'optimal' || result.status === 'stopped') && <Btn onClick={() => { keepSolution(result.values); s.toast('Solver solution kept. Undo puts the old values back.', 'success'); onClose(); }} variant="primary">Keep solution</Btn>}
      <Btn variant={result && typeof result === 'object' && result.status === 'optimal' ? 'secondary' : 'primary'} disabled={busy} onClick={run}>{busy ? 'Solving…' : 'Solve'}</Btn>
    </>}>
      <div className="space-y-3">
        <p className="text-sm text-slate-600">Find the values of the variable cells that make the objective as big or small as possible, or reach a value, while meeting the constraints. Nothing on the sheet changes until you keep the solution.</p>
        <div className="grid gap-3 sm:grid-cols-[1fr_auto]">
          <Field label="Objective (a formula cell)"><TextInput value={spec.objective} onChange={e => patch({ objective: e.target.value.toUpperCase() })} className="font-mono" placeholder="e.g. B20" /></Field>
          <Field label="To" group>
            <div className="flex h-8 items-center gap-1">
              {(['max', 'min', 'value'] as const).map(g => <button key={g} type="button" onClick={() => patch({ goal: g })} className={cx('h-8 rounded-md border px-2.5 text-sm', spec.goal === g ? 'border-blue-600 bg-blue-50 text-blue-700' : 'border-slate-300 text-slate-700 hover:bg-slate-50')}>{g === 'max' ? 'Max' : g === 'min' ? 'Min' : 'Value of'}</button>)}
              {spec.goal === 'value' && <TextInput value={target} onChange={e => setTarget(e.target.value)} className="w-24" inputMode="decimal" aria-label="Target value" />}
            </div>
          </Field>
        </div>
        <Field label="By changing variable cells"><TextInput value={spec.vars} onChange={e => patch({ vars: e.target.value.toUpperCase() })} className="font-mono" placeholder="e.g. B2:B5, D2" /></Field>
        <div>
          <div className="mb-1 flex items-center justify-between"><span className="text-xs font-medium text-slate-600">Subject to the constraints</span><Btn size="sm" variant="ghost" onClick={() => patch({ constraints: [...spec.constraints, { lhs: '', op: '<=', rhs: '' }] })}><Plus className="h-3.5 w-3.5" />Add</Btn></div>
          {!spec.constraints.length && <p className="text-xs text-slate-400">No constraints yet. Add limits such as B10 &lt;= 100 or B2:B5 whole number.</p>}
          <div className="space-y-1.5">
            {spec.constraints.map((k, i) => (
              <div key={i} className="flex items-center gap-1.5">
                <TextInput value={k.lhs} onChange={e => setK(i, { lhs: e.target.value.toUpperCase() })} className="font-mono" placeholder="Cell or range" aria-label="Constraint cell" />
                <Select value={k.op} onChange={v => setK(i, { op: v as ConstraintOp })} options={OPS} className="!w-40 shrink-0" aria-label="Constraint type" />
                {k.op !== 'int' && k.op !== 'bin' ? <TextInput value={k.rhs ?? ''} onChange={e => setK(i, { rhs: e.target.value.toUpperCase() })} className="font-mono" placeholder="Number or cell" aria-label="Constraint limit" /> : <span className="w-full" />}
                <button type="button" aria-label="Remove constraint" className="shrink-0 rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-red-600" onClick={() => patch({ constraints: spec.constraints.filter((_, j) => j !== i) })}><Trash2 className="h-4 w-4" /></button>
              </div>
            ))}
          </div>
        </div>
        <div className="flex flex-wrap items-center gap-3">
          <Checkbox checked={spec.nonNegative} onChange={b => patch({ nonNegative: b })} label="Make variables with no limit non-negative" />
          <label className="flex items-center gap-2 text-sm text-slate-700">Method
            <Select value={spec.method} onChange={v => patch({ method: v as SolverSpec['method'] })} className="!w-48" options={[{ value: 'auto', label: 'Automatic' }, { value: 'simplex', label: 'Simplex LP (linear)' }, { value: 'smooth', label: 'GRG nonlinear (smooth)' }]} />
          </label>
        </div>
        {typeof result === 'string' && <Msg tone="bad">{result}</Msg>}
        {result && typeof result === 'object' && (
          <div className="space-y-2">
            <Msg tone={result.status === 'optimal' ? 'ok' : result.status === 'stopped' ? 'info' : 'bad'}>{result.message} <span className="text-slate-500">Method: {result.method === 'simplex' ? 'Simplex LP' : 'GRG nonlinear'}.</span></Msg>
            {(result.status === 'optimal' || result.status === 'stopped') && (
              <table className="w-full text-sm">
                <tbody>
                  <tr className="border-b border-slate-200"><td className="py-1 font-medium">Objective {spec.objective}</td><td className="py-1 text-right font-mono">{formatValue(result.objective).text}</td></tr>
                  {result.values.slice(0, 40).map(v => <tr key={`${v.sid}${v.r}:${v.c}`}><td className="py-0.5 text-slate-600">{cellLabel(s.wb, v, sid)}</td><td className="py-0.5 text-right font-mono">{fmtCell(v.sid, v.r, v.c, v.v)}</td></tr>)}
                </tbody>
              </table>
            )}
          </div>
        )}
      </div>
    </Modal>
  );
}

// ── Data table ──────────────────────────────────────────────────────────

function DataTableDialog({ onClose }: { onClose: () => void }) {
  const s = useStore.getState();
  const sheet = s.wb.sheets.find(x => x.id === s.activeSheetId)!;
  const a = s.selectedRange();
  const [outputs, setOutputs] = useState(isFormula(getRaw(sheet, a.r1, a.c1)) ? activeCell() : '');
  const [rowIn, setRowIn] = useState('');
  const [rowVals, setRowVals] = useState('');
  const [colIn, setColIn] = useState('');
  const [colVals, setColVals] = useState('');
  const [where, setWhere] = useState<'new' | 'here'>('new');
  const [err, setErr] = useState<string | null>(null);
  const rv = rowIn.trim() ? parseSeries(rowVals) : null, cv = colIn.trim() ? parseSeries(colVals) : null;
  const create = () => {
    const outs = outputs.split(/[,;]+/).map(x => x.trim()).filter(Boolean);
    if (!outs.length) { setErr('Pick the formula cell to work out.'); return; }
    if (rowIn.trim() && !rv) { setErr('Type the row input values, e.g. 3%, 4%, 5% or 3% to 5% step 0.5%.'); return; }
    if (colIn.trim() && !cv) { setErr('Type the column input values, e.g. 8% to 12% step 1%.'); return; }
    if (rowIn.trim() && colIn.trim() && outs.length > 1) { setErr('A table with two inputs works out one formula.'); return; }
    const e = createDataTable({ outputs: outs, rowInput: rowIn.trim() || undefined, rowValues: rv ?? undefined, colInput: colIn.trim() || undefined, colValues: cv ?? undefined }, where);
    if (e) { setErr(e); return; }
    s.toast('Data table made. It recalculates whenever the model changes.', 'success');
    onClose();
  };
  return (
    <Modal title="Data table (sensitivity)" onClose={onClose} width={560} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={create}>Create table</Btn></>}>
      <div className="space-y-3">
        <p className="text-sm text-slate-600">Work out a formula for a list of input values, or for every pair of two inputs (for example value per share by WACC and growth). The table is a live =TABLE() formula.</p>
        <Field label="Formula cell(s) to work out" hint="Several cells (B20, B21) are allowed with one input."><TextInput value={outputs} onChange={e => setOutputs(e.target.value.toUpperCase())} className="font-mono" placeholder="e.g. B20" /></Field>
        <div className="grid gap-3 sm:grid-cols-2">
          <Field label="Row input cell (values go across)"><TextInput value={rowIn} onChange={e => setRowIn(e.target.value.toUpperCase())} className="font-mono" placeholder="optional, e.g. B5" /></Field>
          <Field label="Row values"><TextInput value={rowVals} onChange={e => setRowVals(e.target.value)} disabled={!rowIn.trim()} placeholder="3% to 5% step 0.5%" /></Field>
          <Field label="Column input cell (values go down)"><TextInput value={colIn} onChange={e => setColIn(e.target.value.toUpperCase())} className="font-mono" placeholder="optional, e.g. B4" /></Field>
          <Field label="Column values"><TextInput value={colVals} onChange={e => setColVals(e.target.value)} disabled={!colIn.trim()} placeholder="8%, 9%, 10%, 11%, 12%" /></Field>
        </div>
        {(rv || cv) && <p className="text-xs text-slate-500">{[rv && `${rv.length} values across`, cv && `${cv.length} values down`].filter(Boolean).join(', ')}.</p>}
        <Field label="Put the table" group>
          <div className="flex gap-3">
            <label className="flex items-center gap-1.5 text-sm"><input type="radio" checked={where === 'new'} onChange={() => setWhere('new')} />On a new sheet</label>
            <label className="flex items-center gap-1.5 text-sm"><input type="radio" checked={where === 'here'} onChange={() => setWhere('here')} />Here, starting at {activeCell()}</label>
          </div>
        </Field>
        {err && <Msg tone="bad">{err}</Msg>}
      </div>
    </Modal>
  );
}

// ── Scenario manager ────────────────────────────────────────────────────

function ScenarioDialog({ onClose }: { onClose: () => void }) {
  const sid = useStore(s => s.activeSheetId);
  const wb = useStore(s => s.wb);
  const list = useMemo(() => scenariosOf(sid), [sid, wb]);
  const [editing, setEditing] = useState<string | null>(null);
  const [name, setName] = useState('');
  const [cells, setCells] = useState(suggestInputs());
  const [values, setValues] = useState('');
  const [results, setResults] = useState('');
  const [msg, setMsg] = useState<{ tone: 'ok' | 'bad'; text: string } | null>(null);
  const sheet = wb.sheets.find(x => x.id === sid)!;
  const edit = (id: string) => {
    const sc = list.find(x => x.id === id)!;
    setEditing(id); setName(sc.name);
    setCells(sc.cells.map(c => `${colToLetters(c.c)}${c.r + 1}`).join(', '));
    setValues(sc.cells.map(c => String(c.v ?? '')).join(', '));
  };
  const save = () => {
    const vals = values.trim() ? values.split(',').map(v => { const t = v.trim(); const pct = /^(-?[\d.]+)%$/.exec(t); return pct ? +pct[1] / 100 : t !== '' && !isNaN(Number(t)) ? Number(t) : t; }) : undefined;
    const e = saveScenario(name, cells, vals, undefined, editing ?? undefined);
    if (e) { setMsg({ tone: 'bad', text: e }); return; }
    setMsg({ tone: 'ok', text: `Scenario "${name.trim()}" saved${vals ? '' : ' with the values in the cells now'}.` });
    setEditing(null); setName(''); setValues('');
  };
  const summary = () => {
    const e = scenarioSummarySheet(results);
    if (e) { setMsg({ tone: 'bad', text: e }); return; }
    onClose();
  };
  return (
    <Modal title="Scenario manager" onClose={onClose} width={620} footer={<Btn onClick={onClose}>Close</Btn>}>
      <div className="space-y-4">
        <p className="text-sm text-slate-600">Save named sets of input values (Worst case, Base case, Aggressive growth and so on) for this sheet and switch between them with one click. Showing a scenario writes its values into the cells; Undo puts the old values back.</p>
        <div>
          <div className="mb-1 text-xs font-medium text-slate-600">Scenarios on {sheet.name}</div>
          {!list.length && <p className="text-xs text-slate-400">None yet.</p>}
          <ul className="divide-y divide-slate-100 rounded-md border border-slate-200">
            {list.map(sc => (
              <li key={sc.id} className="flex items-center gap-2 px-3 py-1.5 text-sm">
                <span className="font-medium text-slate-800">{sc.name}</span>
                <span className="truncate text-xs text-slate-500">{sc.cells.map(c => `${colToLetters(c.c)}${c.r + 1} = ${c.v ?? ''}`).join(', ')}</span>
                <span className="ml-auto flex shrink-0 gap-1">
                  <Btn size="sm" onClick={() => showScenario(sc.id)}><Eye className="h-3.5 w-3.5" />Show</Btn>
                  <Btn size="sm" variant="ghost" onClick={() => edit(sc.id)} aria-label={`Edit ${sc.name}`}><Pencil className="h-3.5 w-3.5" /></Btn>
                  <Btn size="sm" variant="ghost" onClick={() => deleteScenario(sc.id)} aria-label={`Delete ${sc.name}`}><Trash2 className="h-3.5 w-3.5" /></Btn>
                </span>
              </li>
            ))}
          </ul>
        </div>
        <div className="rounded-md border border-slate-200 p-3">
          <div className="mb-2 text-sm font-medium text-slate-800">{editing ? 'Edit scenario' : 'Add a scenario'}</div>
          <div className="grid gap-3 sm:grid-cols-2">
            <Field label="Name"><TextInput value={name} onChange={e => setName(e.target.value)} placeholder="e.g. Bull case" /></Field>
            <Field label="Changing cells"><TextInput value={cells} onChange={e => setCells(e.target.value.toUpperCase())} className="font-mono" placeholder="e.g. B3:B5" /></Field>
          </div>
          <div className="mt-3"><Field label="Values, one per cell, separated by commas" hint="Leave empty to save the values the cells hold now."><TextInput value={values} onChange={e => setValues(e.target.value)} placeholder="e.g. 12%, 25%, 1500" /></Field></div>
          <div className="mt-3 flex justify-end gap-2">{editing && <Btn onClick={() => { setEditing(null); setName(''); setValues(''); }}>Cancel</Btn>}<Btn variant="primary" onClick={save}>{editing ? 'Save changes' : 'Add scenario'}</Btn></div>
        </div>
        <div className="flex items-end gap-2">
          <Field label="Summary: result cells to compare"><TextInput value={results} onChange={e => setResults(e.target.value.toUpperCase())} className="font-mono" placeholder="e.g. B20, B24" /></Field>
          <Btn onClick={summary} disabled={!list.length}>Summary sheet</Btn>
        </div>
        {msg && <Msg tone={msg.tone}>{msg.text}</Msg>}
      </div>
    </Modal>
  );
}

// ── Iterative calculation ───────────────────────────────────────────────

function IterativeDialog({ onClose }: { onClose: () => void }) {
  const calc = useStore(s => s.wb.settings.calc);
  const engine = useStore(s => s.engine);
  const [on, setOn] = useState(calc?.iterate ?? true);
  const [max, setMax] = useState(String(calc?.maxIterations ?? 100));
  const [change, setChange] = useState(String(calc?.maxChange ?? 0.001));
  const loops = engine.circularCells.length;
  return (
    <Modal title="Iterative calculation" onClose={onClose} width={460} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={() => { setIterative(on, Number(max) || 100, Number(change) >= 0 ? Number(change) : 0.001); onClose(); }}>Apply</Btn></>}>
      <div className="space-y-3">
        <p className="text-sm text-slate-600">Financial models sometimes refer to themselves on purpose, such as interest worked out on the average of opening and closing debt. With iterative calculation on, those circular formulas are worked out again and again until they settle.</p>
        <Checkbox checked={on} onChange={setOn} label="Enable iterative calculation" />
        <div className="grid grid-cols-2 gap-3">
          <Field label="Maximum iterations"><TextInput value={max} onChange={e => setMax(e.target.value)} inputMode="numeric" disabled={!on} /></Field>
          <Field label="Maximum change"><TextInput value={change} onChange={e => setChange(e.target.value)} inputMode="decimal" disabled={!on} /></Field>
        </div>
        {calc?.iterate && <p className="text-xs text-slate-500">{loops ? `${loops} cell${loops === 1 ? '' : 's'} take part in circular references. The last calculation took ${engine.lastIterations} iteration${engine.lastIterations === 1 ? '' : 's'}.` : 'No circular references right now.'}</p>}
      </div>
    </Modal>
  );
}

// ── Fiscal year ─────────────────────────────────────────────────────────

function FiscalYearDialog({ onClose }: { onClose: () => void }) {
  const cur = useStore(s => s.wb.settings.fiscalYearStart ?? 1);
  const [m, setM] = useState(cur);
  const today = todaySerial();
  const fy = fiscalYear(today, m);
  const label = m === 1 ? `${fy}` : `FY${fy} (${MONTHS[m - 1].slice(0, 3)} ${m === 1 ? fy : fy - 1} to ${MONTHS[(m + 10) % 12].slice(0, 3)} ${fy})`;
  const presets: [string, number][] = [['Calendar year', 1], ['India and UK (April)', 4], ['Australia (July)', 7], ['US federal (October)', 10]];
  return (
    <Modal title="Fiscal year" onClose={onClose} width={460} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={() => { setFiscalYear(m); onClose(); }}>Apply</Btn></>}>
      <div className="space-y-3">
        <p className="text-sm text-slate-600">The month your fiscal year starts. FISCALYEAR, FISCALQUARTER, FISCALMONTH, FISCALSTART and FISCALEND use it, and a fiscal year is named by the calendar year it ends in.</p>
        <div className="flex flex-wrap gap-1.5">{presets.map(([l, v]) => <Btn key={v} size="sm" variant={m === v ? 'primary' : 'secondary'} onClick={() => setM(v)}>{l}</Btn>)}</div>
        <Field label="Fiscal year starts in"><Select value={String(m)} onChange={v => setM(+v)} options={MONTHS.map((x, i) => ({ value: String(i + 1), label: x }))} /></Field>
        <p className="text-xs text-slate-500">Today ({formatValue(today, 'dd-mm-yyyy').text}) falls in {label}, quarter {Math.ceil((((serialToParts(today).m - m + 12) % 12) + 1) / 3)}.</p>
      </div>
    </Modal>
  );
}

// ── Templates ───────────────────────────────────────────────────────────

const FIELDS: Record<TemplateKind, { key: keyof TemplateOptions; label: string; hint: string; kind?: 'pct' | 'date' }[]> = {
  loan: [{ key: 'amount', label: 'Loan amount', hint: '5000000' }, { key: 'rate', label: 'Annual interest rate', hint: '8.5%', kind: 'pct' }, { key: 'years', label: 'Term (years)', hint: '20' }, { key: 'perYear', label: 'Payments per year', hint: '12' }, { key: 'start', label: 'First payment date', hint: '01-04-2026', kind: 'date' }, { key: 'extra', label: 'Extra payment each period', hint: '0' }],
  dcf: [{ key: 'revenue', label: 'Base year revenue', hint: '1000' }, { key: 'growth', label: 'Revenue growth (base case)', hint: '8%', kind: 'pct' }, { key: 'margin', label: 'EBITDA margin (base case)', hint: '22%', kind: 'pct' }, { key: 'terminalGrowth', label: 'Terminal growth', hint: '4%', kind: 'pct' }, { key: 'netDebt', label: 'Net debt', hint: '300' }, { key: 'shares', label: 'Shares outstanding', hint: '100' }],
  depreciation: [{ key: 'cost', label: 'Asset cost', hint: '100000' }, { key: 'salvage', label: 'Salvage value', hint: '10000' }, { key: 'life', label: 'Useful life (years)', hint: '5' }, { key: 'macrsClass', label: 'MACRS class (3, 5, 7, 10, 15, 20)', hint: '5' }],
  threeStatement: [{ key: 'revenue', label: 'Revenue this year', hint: '1000' }, { key: 'growth', label: 'Revenue growth', hint: '10%', kind: 'pct' }],
  capTable: [{ key: 'exit', label: 'Exit value', hint: '30000000' }],
  ratioAnalysis: [],
  breakEven: [{ key: 'price', label: 'Selling price per unit', hint: '500' }, { key: 'variableCost', label: 'Variable cost per unit', hint: '300' }, { key: 'fixedCosts', label: 'Fixed costs', hint: '200000' }, { key: 'targetProfit', label: 'Target profit', hint: '100000' }, { key: 'units', label: 'Expected sales (units)', hint: '1500' }],
  budgetVariance: [],
  gstSummary: [],
  receivablesAgeing: [{ key: 'asOf', label: 'Ageing as of', hint: '30-09-2026', kind: 'date' }],
  capitalBudgeting: [{ key: 'investment', label: 'Initial investment', hint: '1000000' }, { key: 'discountRate', label: 'Discount rate', hint: '10%', kind: 'pct' }, { key: 'reinvestRate', label: 'Reinvestment rate (MIRR)', hint: '8%', kind: 'pct' }],
  cashFlow13: [{ key: 'start', label: 'First week starting', hint: '02-11-2026', kind: 'date' }, { key: 'opening', label: 'Opening cash balance', hint: '250000' }, { key: 'buffer', label: 'Minimum cash buffer', hint: '100000' }],
  bankReconciliation: [],
  payablesAgeing: [{ key: 'asOf', label: 'Ageing as of', hint: '30-09-2026', kind: 'date' }],
  leaseSchedule: [{ key: 'start', label: 'Commencement date', hint: '01-04-2026', kind: 'date' }, { key: 'termMonths', label: 'Lease term (months)', hint: '60' }, { key: 'payment', label: 'Monthly payment', hint: '50000' }, { key: 'rate', label: 'Discount rate', hint: '9%', kind: 'pct' }],
  monthEndClose: [{ key: 'monthEnd', label: 'Month end being closed', hint: '31-10-2026', kind: 'date' }],
  headcount: [{ key: 'opening', label: 'Opening headcount', hint: '240' }, { key: 'start', label: 'First month', hint: '01-04-2026', kind: 'date' }],
  payroll: [],
  salesPipeline: [{ key: 'quota', label: 'Quota for the period', hint: '5000000' }],
  commission: [],
  saasMetrics: [{ key: 'mrr', label: 'Opening MRR', hint: '1000000' }, { key: 'customers', label: 'Opening customers', hint: '400' }, { key: 'start', label: 'First month', hint: '01-04-2026', kind: 'date' }],
  marketingRoi: [],
  inventoryPlanning: [{ key: 'serviceLevel', label: 'Service level', hint: '95%', kind: 'pct' }],
  vendorScorecard: [],
  projectTracker: [{ key: 'statusDate', label: 'Status date', hint: '04-11-2026', kind: 'date' }],
};

function TemplatesDialog({ onClose, initial }: { onClose: () => void; initial?: TemplateKind }) {
  // the core finance sheets, and those of the add-ons this person installed
  const installed = useAddons(s => s.installed);
  const list = TEMPLATES.filter(t => groupAvailable(t.group, installed));
  const [kind, setKind] = useState<TemplateKind>(initial && list.some(t => t.kind === initial) ? initial : 'threeStatement');
  const [vals, setVals] = useState<Record<string, string>>({});
  const [err, setErr] = useState<string | null>(null);
  const order = useStore(s => s.wb.settings.dateOrder);
  const create = () => {
    const o: TemplateOptions = {};
    for (const f of FIELDS[kind]) {
      const raw = (vals[`${kind}.${f.key}`] ?? '').trim();
      if (!raw) continue;   // left blank on the sheet for the person to fill in
      let v: number;
      if (f.kind === 'date') { const d = parseDateString(raw, order); if (!d) { setErr(`${f.label}: type a date like 01-04-2026.`); return; } v = d.serial; }
      else { const t = raw.replace(/,/g, ''); v = /%$/.test(t) ? parseFloat(t) / 100 : parseFloat(t); }
      if (!Number.isFinite(v)) { setErr(`${f.label} must be a number.`); return; }
      (o as Record<string, number>)[f.key] = v;
    }
    if (kind === 'depreciation' && o.macrsClass !== undefined && ![3, 5, 7, 10, 15, 20].includes(o.macrsClass)) { setErr('The MACRS class must be 3, 5, 7, 10, 15 or 20.'); return; }
    try { insertTemplate(kind, o); } catch (e) { setErr((e as Error).message); return; }
    onClose();
  };
  return (
    <Modal title="Finance and department toolkits" onClose={onClose} width={720} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={create}>Create on a new sheet</Btn></>}>
      <div className="grid gap-4 sm:grid-cols-[230px_1fr]">
        <ul className="max-h-[60vh] space-y-1 overflow-y-auto pr-1">
          {list.map((t, i) => (
            <li key={t.kind}>{(i === 0 || list[i - 1].group !== t.group) && <div className={cx('mb-1 px-3 text-xs font-semibold uppercase tracking-wide text-slate-400', i > 0 && 'mt-3')}>{TEMPLATE_GROUPS.find(g => g.group === t.group)?.label}</div>}<button type="button" onClick={() => { setKind(t.kind); setErr(null); }} className={cx('w-full rounded-md px-3 py-2 text-left text-sm', kind === t.kind ? 'bg-blue-50 font-medium text-blue-800 ring-1 ring-blue-200' : 'text-slate-700 hover:bg-slate-50')}>{t.title}</button></li>
          ))}
          <li className="pt-3"><button type="button" onClick={() => useUi.getState().open('plugins')} className="w-full rounded-md px-3 py-2 text-left text-sm text-blue-700 hover:bg-blue-50">+ More departments in Plug-ins…</button></li>
        </ul>
        <div className="space-y-3">
          <p className="text-sm text-slate-600">{TEMPLATES.find(t => t.kind === kind)!.about} The sheet is built from live formulas with blank blue input cells. Type what you know here; anything left empty stays blank for you to fill in on the sheet.</p>
          <div className="grid gap-3 sm:grid-cols-2">
            {FIELDS[kind].map(f => <Field key={f.key} label={f.label}><TextInput value={vals[`${kind}.${f.key}`] ?? ''} placeholder={`e.g. ${f.hint}`} onChange={e => setVals(v => ({ ...v, [`${kind}.${f.key}`]: e.target.value }))} /></Field>)}
          </div>
          {err && <Msg tone="bad">{err}</Msg>}
        </div>
      </div>
    </Modal>
  );
}
