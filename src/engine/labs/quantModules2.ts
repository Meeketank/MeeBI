// The second set of MeeQuant Lab add-ins, plus three MeeStats Pack tests: what each asks for,
// a worked example, and the answer in words.

import type { Op } from '../finance/solve';
import { abcAnalysis, aggregatePlan, breakEven, goalProgram, investments, lotSize, mrp, mText, processLayout, productivity, simplexSteps, timeStudy, workSampling, type AggInput, type AggPlan, type AggStrategy, type Goal, type LotRule, type MrpItem } from './quant2';
import { anovaTwoWay, jarqueBera, kruskalWallis, mannWhitney, signTest, spearman, wilcoxonSigned, type RankTest } from './statsPack2';
import { LabError } from './quant';
import { columnNumbers, grid, isBlank, liveRows, matrix, maybe, mk, need, rowNames, str, toNumber } from './grid';
import { fmt } from './quantModules';
import { pText } from '../analyst/stats';
import type { GridValue, LabCell, LabModule, LabTable, LabValues } from './types';

const pct = (x: number, dp = 1) => (Number.isFinite(x) ? `${Number((x * 100).toFixed(dp))}%` : 'n/a');
const r4 = (x: number): LabCell => (Number.isFinite(x) ? Number(x.toFixed(4)) : null);
/** a big-M number as a cell: a plain number when it has no M part */
const mCell = (x: { a: number; m: number }): LabCell => (Math.abs(x.m) < 1e-12 ? r4(x.a) : mText(x));
const is = (k: string, ...vals: string[]) => (v: LabValues) => vals.includes(str(v, k));
/** "80" or "80%" or "0.8" → 0.8 */
const share = (s: string, what: string, dflt?: number) => { const n = isBlank(s) && dflt !== undefined ? dflt : need(s, what); return n > 1 ? n / 100 : n; };
const opOf = (s: string, what: string): Op => {
  const t = (s ?? '').replace(/\s/g, '').replace('≤', '<=').replace('≥', '>=');
  if (t === '<=' || t === '<') return '<=';
  if (t === '>=' || t === '>') return '>=';
  if (t === '=' || t === '==') return '=';
  throw new LabError(`The sign for ${what} should be <=, >= or =.`);
};
/** a row of a table found by its name (case and spaces ignored) */
const rowByName = (g: GridValue, ...names: string[]) => g.rows.find(r => names.some(n => r.label.trim().toLowerCase().startsWith(n)));

/** The objective, constraints, signs and right-hand sides of an LP typed in the MeeOptima layout. */
function readLp(v: LabValues) {
  const g = grid(v, 'model');
  const k = g.cols.length;
  if (!k) throw new LabError('Add at least one variable.');
  const c = g.cols.map((name, j) => need(g.top?.[j], `the objective value for ${name}`));
  const rows = liveRows(g), names = rowNames(g, 'Constraint');
  const A = matrix(g, 'the constraints');
  const ops = rows.map((r, i) => opOf(r.cells[k], `"${names[i]}"`));
  const b = rows.map((r, i) => need(r.cells[k + 1], `the right-hand side of "${names[i]}"`));
  return { g, c, A, ops, b, names };
}

// ── MeeSimplex ──────────────────────────────────────────────────────────

const simplexMod: LabModule = {
  id: 'simplex', name: 'MeeSimplex', classic: 'Simplex method, step by step', group: 'quant',
  blurb: 'Every simplex tableau of a linear program, with Cj − Zj, the pivot, the ratio test and the dual values, as worked in class.',
  words: 'simplex tableau iterations step by step big m method cj zj pivot ratio test entering leaving basic variable dual shadow price degenerate alternate optima teaching',
  inputs: [
    { kind: 'select', key: 'goal', label: 'Goal', options: [{ value: 'max', label: 'Maximise' }, { value: 'min', label: 'Minimise' }] },
    { kind: 'grid', key: 'model', label: 'Model', rowLabel: 'Constraint', rowNoun: 'constraint', colNoun: 'variable', top: 'Objective', extraCols: ['Sign', 'Right-hand side'], textCols: ['Sign'], hint: 'Sign is <=, >= or =. Every variable is 0 or more. >= and = rows get an artificial variable with a big-M cost.' },
  ],
  example: () => ({ goal: 'max', model: mk(['X1', 'X2'], [['Carpentry hours', 2, 4, '<=', 100], ['Painting hours', 3, 2, '<=', 90]], { labels: true, top: [45, 80] }) }),
  run: v => {
    const { g, c, A, ops, b, names } = readLp(v);
    const max = str(v, 'goal') !== 'min';
    const out = simplexSteps({ maximize: max, c, A, ops, b, names: g.cols });
    const tables: LabTable[] = out.tableaux.map((t, it) => {
      const W = t.cols.length;
      const body: LabCell[][] = [
        ['', 'Cj', '', ...t.cj.map(mCell), ...(t.enter !== undefined ? [''] : [])],
        ...t.rows.map((r, i) => [mCell(t.cj[t.basis[i]]), t.cols[t.basis[i]], r4(r[W]), ...r.slice(0, W).map(r4), ...(t.enter !== undefined ? [t.ratios?.[i] ?? '-'] : [])] as LabCell[]),
        ['', 'Zj', mCell(t.zValue), ...t.zj.map(mCell), ...(t.enter !== undefined ? [''] : [])],
        ['', 'Cj − Zj', '', ...t.net.map(mCell), ...(t.enter !== undefined ? [''] : [])],
      ];
      const note = t.enter === undefined ? (it === out.tableaux.length - 1 && out.status === 'optimal' ? `No Cj − Zj is ${max ? 'positive' : 'negative'}, so this tableau is optimal.` : undefined)
        : t.leave === undefined ? `${t.cols[t.enter]} would enter, but no ratio is positive: the model is unbounded.`
          : `Pivot: ${t.cols[t.enter]} enters (${max ? 'largest positive' : 'most negative'} Cj − Zj), ${t.cols[t.basis[t.leave]]} leaves (smallest ratio ${fmt(t.ratios![t.leave]!)}). Pivot element ${fmt(t.rows[t.leave][t.enter])}.`;
      return { title: it === 0 ? 'Initial tableau' : `Iteration ${it}`, headers: ['Cj', 'Basic', 'Quantity', ...t.cols, ...(t.enter !== undefined ? ['Ratio'] : [])], rows: body, note };
    });
    if (out.status === 'infeasible') return { headline: 'No plan meets every constraint: an artificial variable is still above zero in the final tableau.', notes: ['Look for constraints that contradict each other.'], tables };
    if (out.status === 'unbounded') return { headline: 'The goal can grow without limit.', notes: ['The entering column has no positive entry, so nothing stops it growing. Add a constraint that caps it.'], tables };
    if (out.status === 'stopped') return { headline: 'The method stopped after 40 iterations without finishing.', notes: ['This can happen when a degenerate model cycles. MeeOptima uses a rule that never cycles.'], tables };
    return {
      headline: `${max ? 'Highest' : 'Lowest'} value ${fmt(out.value)} after ${out.tableaux.length - 1} iteration${out.tableaux.length === 2 ? '' : 's'}, with ${g.cols.map((n, j) => `${n} = ${fmt(out.x[j])}`).join(', ')}.`,
      notes: [
        ...(out.alternate ? ['A non-basic variable has Cj − Zj of zero in the final tableau, so another plan gives the same best value (alternate optima).'] : []),
        ...(out.degenerate ? ['A basic variable is zero in at least one tableau (degeneracy). An iteration can then change the basis without improving the value.'] : []),
        'Dual value: how much the best value changes for one more unit on that right-hand side. Read from Zj under each slack or surplus column of the final tableau.',
      ],
      tables: [
        ...tables,
        { title: 'Solution', headers: ['Variable', 'Value'], rows: g.cols.map((n, j) => [n, r4(out.x[j])]) },
        { title: 'Dual values (shadow prices)', headers: ['Constraint', 'Dual value'], rows: names.map((n, i) => [n, r4(out.dual[i])]) },
      ],
    };
  },
};

// ── MeePlan ─────────────────────────────────────────────────────────────

const STRATS: { value: AggStrategy; label: string }[] = [{ value: 'level', label: 'Level output' }, { value: 'chase', label: 'Chase demand' }, { value: 'optimal', label: 'Lowest cost (linear programming)' }];
const planMod: LabModule = {
  id: 'aggregate', name: 'MeePlan', classic: 'Aggregate planning', group: 'quant',
  blurb: 'Plan output over the coming months: level, chase or lowest cost, with overtime, subcontracting, inventory, backorders and rate changes priced in.',
  words: 'aggregate planning production planning sales and operations s&op level strategy chase strategy mixed hiring firing layoff overtime subcontract backorder transportation method capacity',
  inputs: [
    { kind: 'select', key: 'strategy', label: 'Plan', options: [{ value: 'compare', label: 'Compare all three' }, ...STRATS] },
    { kind: 'grid', key: 'periods', label: 'Demand and capacity by period', rowLabel: 'Row', rowNoun: 'row', colNoun: 'period', hint: 'Rows named Demand, Regular capacity, Overtime capacity and Subcontract capacity. Leave a capacity row blank for no limit.' },
    { kind: 'number', key: 'regCost', label: 'Regular time cost per unit' },
    { kind: 'number', key: 'otCost', label: 'Overtime cost per unit' },
    { kind: 'number', key: 'subCost', label: 'Subcontract cost per unit' },
    { kind: 'number', key: 'holdCost', label: 'Holding cost per unit per period' },
    { kind: 'number', key: 'backCost', label: 'Backorder cost per unit per period' },
    { kind: 'number', key: 'hireCost', label: 'Cost to raise the output rate by one unit', hint: 'Hiring cost per worker ÷ units per worker.' },
    { kind: 'number', key: 'fireCost', label: 'Cost to lower the output rate by one unit', hint: 'Layoff cost per worker ÷ units per worker.' },
    { kind: 'number', key: 'startInv', label: 'Starting inventory' },
    { kind: 'number', key: 'startRate', label: 'Output rate before period 1 (optional)' },
    { kind: 'number', key: 'endInv', label: 'Inventory wanted at the end' },
  ],
  example: () => ({
    strategy: 'compare',
    periods: mk(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'], [['Demand', 900, 700, 800, 1200, 1500, 1100], ['Regular capacity', 1000, 1000, 1000, 1000, 1000, 1000], ['Overtime capacity', 200, 200, 200, 200, 200, 200], ['Subcontract capacity', '', '', '', '', '', '']], { labels: true }),
    regCost: '40', otCost: '50', subCost: '60', holdCost: '5', backCost: '20', hireCost: '10', fireCost: '15', startInv: '0', startRate: '1000', endInv: '0',
  }),
  run: v => {
    const g = grid(v, 'periods');
    const T = g.cols.length;
    if (!T) throw new LabError('Add at least one period.');
    const line = (row: GridValue['rows'][number] | undefined, what: string, required: boolean) => {
      if (!row || row.cells.every(isBlank)) { if (required) throw new LabError(`Add a row called ${what}.`); return undefined; }
      return g.cols.map((c, t) => (isBlank(row.cells[t]) ? Infinity : need(row.cells[t], `${what} in ${c}`)));
    };
    const demand = line(rowByName(g, 'demand', 'forecast'), 'Demand', true)!.map((d, t) => (Number.isFinite(d) ? d : need('', `demand in ${g.cols[t]}`)));
    const num = (k: string, what: string, d = 0) => maybe(str(v, k), what) ?? d;
    const inp: AggInput = {
      demand, regCap: line(rowByName(g, 'regular'), 'Regular capacity', false), otCap: line(rowByName(g, 'overtime'), 'Overtime capacity', false) ?? demand.map(() => 0), subCap: line(rowByName(g, 'subcontract', 'outsourc'), 'Subcontract capacity', false),
      regCost: num('regCost', 'the regular cost'), otCost: num('otCost', 'the overtime cost'), subCost: num('subCost', 'the subcontract cost'),
      holdCost: num('holdCost', 'the holding cost'), backCost: num('backCost', 'the backorder cost', 1e6), hireCost: num('hireCost', 'the rate-raising cost'), fireCost: num('fireCost', 'the rate-lowering cost'),
      startInv: num('startInv', 'the starting inventory'), startRate: maybe(str(v, 'startRate'), 'the starting rate') ?? NaN, endInv: num('endInv', 'the ending inventory'),
    };
    // a blank overtime row means no overtime only when the row is missing; a row of blanks means no limit
    if (rowByName(g, 'overtime')?.cells.every(isBlank)) inp.otCap = undefined;
    const planTable = (title: string, p: AggPlan): LabTable => ({
      title, headers: ['', ...g.cols, 'Total'],
      rows: ([['Demand', 'demand'], ['Regular', 'regular'], ['Overtime', 'overtime'], ['Subcontract', 'subcontract'], ['Rate raised', 'hire'], ['Rate lowered', 'fire'], ['Ending inventory', 'inventory'], ['Backorders', 'backorder']] as const)
        .map(([n, k]) => [n, ...p.periods.map(q => r4(q[k])), r4(p.periods.reduce((s, q) => s + q[k], 0))] as LabCell[]),
    });
    const costRows = (p: AggPlan): LabCell[] => [p.cost.regular, p.cost.overtime, p.cost.subcontract, p.cost.holding, p.cost.backorder, p.cost.hiring, p.cost.firing, p.cost.total].map(r4);
    const costHead = ['Regular', 'Overtime', 'Subcontract', 'Holding', 'Backorders', 'Raising rate', 'Lowering rate', 'Total'];
    const strat = str(v, 'strategy') || 'compare';
    const chartOf = (plans: { name: string; p: AggPlan }[]) => ({ kind: 'line' as const, title: 'Output against demand', labels: g.cols, series: [{ name: 'Demand', values: demand, dashed: true }, ...plans.map(x => ({ name: x.name, values: x.p.periods.map(q => r4(q.regular + q.overtime + q.subcontract) as number) }))] });
    if (strat === 'compare') {
      const all = STRATS.map(s => ({ name: s.label, p: aggregatePlan({ ...inp }, s.value) }));
      const best = all.reduce((a, b) => (b.p.cost.total < a.p.cost.total ? b : a));
      return {
        headline: `Cheapest plan: ${best.name}, at ${fmt(best.p.cost.total, 2)} in total.`,
        notes: all.map(x => `${x.name}: ${fmt(x.p.cost.total, 2)}${x.p.feasible ? '' : ' (ends with demand unmet or short of the ending inventory)'}.`),
        tables: [{ title: 'Cost of each plan', headers: ['Plan', ...costHead], rows: all.map(x => [x.name, ...costRows(x.p)]) }, ...all.map(x => planTable(x.name, x.p))],
        chart: chartOf(all),
      };
    }
    const p = aggregatePlan(inp, strat as AggStrategy);
    const name = STRATS.find(s => s.value === strat)!.label;
    return {
      headline: `${name}: total cost ${fmt(p.cost.total, 2)}.`,
      notes: p.feasible ? [] : ['The plan ends with demand unmet or below the ending inventory. Raise a capacity or allow subcontracting.'],
      tables: [planTable('Plan', p), { title: 'Costs', headers: costHead, rows: [costRows(p)] }],
      chart: chartOf([{ name, p }]),
    };
  },
};

// ── MeeMRP ──────────────────────────────────────────────────────────────

const MRP_COLS = ['Used in (parent × qty)', 'Lead time', 'On hand', 'Safety stock', 'Lot size', 'Scheduled receipts'];
const mrpMod: LabModule = {
  id: 'mrp', name: 'MeeMRP', classic: 'Material requirements planning (MRP)', group: 'quant',
  blurb: 'Explode a master schedule through the bill of materials: gross and net requirements, planned order receipts and releases for every part.',
  words: 'mrp material requirements planning bill of materials bom explosion master production schedule mps gross net requirements planned order release receipt lead time offset low level code lot for lot',
  inputs: [
    { kind: 'grid', key: 'items', label: 'Items and bill of materials', rowLabel: 'Item', rowNoun: 'item', fixedCols: MRP_COLS, textCols: ['Used in (parent × qty)', 'Lot size', 'Scheduled receipts'], hint: 'Used in: "A 2" means 2 per A; separate several parents with ";". Lot size: L4L, FOQ 50, POQ 3 or MIN 20. Scheduled receipts: "2:100" means 100 arrive in period 2.' },
    { kind: 'grid', key: 'master', label: 'Master schedule (end items)', rowLabel: 'Item', rowNoun: 'item', colNoun: 'period' },
  ],
  example: () => ({
    items: mk(MRP_COLS, [['Table', '', 1, 20, 0, 'L4L', ''], ['Top', 'Table 1', 2, 10, 0, 'L4L', ''], ['Leg', 'Table 4', 1, 60, 0, 'FOQ 200', '2:40'], ['Bolt', 'Leg 2; Top 4', 1, 300, 50, 'POQ 2', '']], { labels: true }),
    master: mk(['W1', 'W2', 'W3', 'W4', 'W5', 'W6', 'W7', 'W8'], [['Table', 0, 0, 0, 50, 0, 60, 0, 80]], { labels: true }),
  }),
  run: v => {
    const g = grid(v, 'items'), m = grid(v, 'master');
    const names = rowNames(g, 'Item');
    const T = m.cols.length;
    if (!T) throw new LabError('Add at least one period to the master schedule.');
    const items: MrpItem[] = liveRows(g).map((r, i) => {
      const nm = names[i];
      const parents = (r.cells[0] ?? '').split(/[;\n]/).map(s => s.trim()).filter(Boolean).map(s => {
        const mm = s.match(/^(.*?)[\s×x*]+(\d+(?:\.\d+)?)$/i);
        return mm ? { name: mm[1].trim(), qty: Number(mm[2]) } : { name: s, qty: 1 };
      });
      const receipts: Record<number, number> = {};
      (r.cells[5] ?? '').split(/[;,]/).map(s => s.trim()).filter(Boolean).forEach(s => {
        const mm = s.match(/^(\d+)\s*[:=]\s*(\d+(?:\.\d+)?)$/);
        if (!mm) throw new LabError(`Scheduled receipts for ${nm} should look like "2:100", not "${s}".`);
        receipts[Number(mm[1])] = (receipts[Number(mm[1])] ?? 0) + Number(mm[2]);
      });
      return { name: nm, parents, lead: maybe(r.cells[1], `the lead time of ${nm}`) ?? 0, onHand: maybe(r.cells[2], `the on-hand of ${nm}`) ?? 0, safety: maybe(r.cells[3], `the safety stock of ${nm}`) ?? 0, lot: r.cells[4] || 'L4L', receipts };
    });
    const master: Record<string, number[]> = {};
    liveRows(m).forEach(r => { master[r.label.trim()] = m.cols.map((c, t) => maybe(r.cells[t], `the master schedule for ${r.label} in ${c}`) ?? 0); });
    for (const k of Object.keys(master)) if (!items.some(i => i.name === k)) throw new LabError(`The master schedule names "${k}", which is not in the item list.`);
    const out = mrp(items, master, T);
    const late = out.filter(r => r.pastDue > 0);
    return {
      headline: `Planned order releases for ${out.length} item${out.length === 1 ? '' : 's'} over ${T} periods.${late.length ? ` ${late.length} item${late.length === 1 ? ' needs' : 's need'} an order that should already have gone out.` : ''}`,
      notes: [
        ...late.map(r => `${r.name}: ${fmt(r.pastDue)} units should have been ordered before period 1 (the lead time reaches back past the start). Expedite them.`),
        'Items are planned top-down by low-level code, so a part used in several places is planned once with all its requirements.',
      ],
      tables: [
        { title: 'Planned order releases', headers: ['Item', 'Level', ...m.cols], rows: out.map(r => [r.name, r.level, ...r.plannedReleases.map(q => (q ? r4(q) : null))]) },
        ...out.map(r => ({
          title: `${r.name} (level ${r.level})`, headers: ['', ...m.cols],
          rows: [['Gross requirements', ...r.gross], ['Scheduled receipts', ...r.receipts], ['Projected on hand', ...r.onHand], ['Net requirements', ...r.net], ['Planned order receipts', ...r.plannedReceipts], ['Planned order releases', ...r.plannedReleases]].map(row => row.map(x => (x === 0 ? null : (x as LabCell)))) as LabCell[][],
        })),
      ],
    };
  },
};

// ── MeeLot ──────────────────────────────────────────────────────────────

const LOT_RULES: { value: LotRule; label: string }[] = [
  { value: 'l4l', label: 'Lot for lot' }, { value: 'eoq', label: 'Economic order quantity' }, { value: 'poq', label: 'Periodic order quantity' },
  { value: 'ppb', label: 'Part-period balancing' }, { value: 'luc', label: 'Least unit cost' }, { value: 'silverMeal', label: 'Silver-Meal' }, { value: 'wagnerWhitin', label: 'Wagner-Whitin (lowest cost)' },
];
const lotMod: LabModule = {
  id: 'lot', name: 'MeeLot', classic: 'Lot sizing', group: 'quant',
  blurb: 'How much to order each period when demand changes: compare lot for lot, EOQ, POQ, part-period balancing, least unit cost, Silver-Meal and the optimal Wagner-Whitin plan.',
  words: 'lot sizing lot for lot l4l eoq poq periodic order quantity part period balancing ppb least unit cost silver meal wagner whitin dynamic lot size setup holding',
  inputs: [
    { kind: 'select', key: 'rule', label: 'Rule', options: [{ value: 'compare', label: 'Compare every rule' }, ...LOT_RULES] },
    { kind: 'grid', key: 'demand', label: 'Net requirements by period', rowLabel: 'Row', rowNoun: 'row', colNoun: 'period' },
    { kind: 'number', key: 'setup', label: 'Setup or ordering cost' },
    { kind: 'number', key: 'hold', label: 'Holding cost per unit per period' },
  ],
  example: () => ({ rule: 'compare', setup: '100', hold: '1', demand: mk(['1', '2', '3', '4', '5', '6', '7', '8', '9', '10'], [['Demand', 35, 30, 40, 0, 10, 40, 30, 0, 30, 55]], { labels: true }) }),
  run: v => {
    const g = grid(v, 'demand');
    const row = liveRows(g)[0];
    if (!row) throw new LabError('Fill in the requirements.');
    const d = g.cols.map((c, t) => maybe(row.cells[t], `the requirement in period ${c}`) ?? 0);
    const setup = need(str(v, 'setup'), 'the setup cost'), hold = need(str(v, 'hold'), 'the holding cost');
    const rule = str(v, 'rule') || 'compare';
    const planTable = (title: string, p: ReturnType<typeof lotSize>): LabTable => ({ title, headers: ['', ...g.cols, 'Total'], rows: [['Requirement', ...d, d.reduce((a, b) => a + b, 0)], ['Order', ...p.orders.map(q => q || null), p.orders.reduce((a, b) => a + b, 0)], ['Ending inventory', ...p.inventory, p.inventory.reduce((a, b) => a + b, 0)]] });
    const label = (r: LotRule) => LOT_RULES.find(x => x.value === r)!.label;
    if (rule === 'compare') {
      const all = LOT_RULES.map(r => lotSize(d, setup, hold, r.value));
      const best = all.reduce((a, b) => (b.total < a.total - 1e-9 ? b : a));
      return {
        headline: `Lowest cost: ${label(best.rule)}, at ${fmt(best.total, 2)} (${best.setups} orders).`,
        notes: ['Wagner-Whitin always finds the lowest total of setup and holding cost; the other rules are quicker rules of thumb.'],
        tables: [{ title: 'Rules compared', headers: ['Rule', 'Orders', 'Setup cost', 'Holding cost', 'Total cost'], rows: all.map(p => [label(p.rule), p.setups, p.setupCost, p.holdingCost, p.total]) }, planTable(`Plan: ${label(best.rule)}`, best)],
      };
    }
    const p = lotSize(d, setup, hold, rule as LotRule);
    return { headline: `${label(p.rule)}: ${p.setups} orders, total cost ${fmt(p.total, 2)} (setup ${fmt(p.setupCost, 2)} + holding ${fmt(p.holdingCost, 2)}).`, notes: [], tables: [planTable('Plan', p)] };
  },
};

// ── MeeGoal ─────────────────────────────────────────────────────────────

const goalMod: LabModule = {
  id: 'goal', name: 'MeeGoal', classic: 'Goal programming', group: 'quant',
  blurb: 'Several targets that cannot all be met: rank them (preemptive) or weigh them, and see how far each one is missed.',
  words: 'goal programming multiple objectives preemptive priorities weighted deviation variables underachievement overachievement targets multi criteria',
  inputs: [
    { kind: 'select', key: 'mode', label: 'How goals are ranked', options: [{ value: 'preemptive', label: 'By priority (1 first, then 2…)' }, { value: 'weighted', label: 'By weight (one combined score)' }] },
    { kind: 'grid', key: 'model', label: 'Goals and constraints', rowLabel: 'Goal', rowNoun: 'goal', colNoun: 'variable', extraCols: ['Sign', 'Target', 'Priority', 'Weight'], textCols: ['Sign', 'Priority'], hint: '>= goals are missed by falling short, <= by going over, = either way. Priority "hard" makes a row a constraint that must hold.' },
  ],
  example: () => ({
    mode: 'preemptive',
    model: mk(['Chairs', 'Tables'], [['Carpentry hours', 2, 4, '<=', 100, 'hard', ''], ['Profit', 45, 80, '>=', 2400, 1, 1], ['Painting hours (no overtime)', 3, 2, '<=', 90, 2, 1], ['Table orders', 0, 1, '>=', 10, 3, 1]], { labels: true }),
  }),
  run: v => {
    const g = grid(v, 'model');
    const k = g.cols.length;
    if (!k) throw new LabError('Add at least one variable.');
    const names = rowNames(g, 'Goal');
    const A = matrix(g, 'the goals');
    const goals: Goal[] = liveRows(g).map((r, i) => {
      const pr = (r.cells[k + 2] ?? '').trim().toLowerCase();
      const priority: Goal['priority'] = !pr || /hard|constraint|must/.test(pr) ? 'hard' : need(pr.replace(/^p/, ''), `the priority of "${names[i]}"`);
      return { name: names[i], coef: A[i], sign: opOf(r.cells[k], `"${names[i]}"`), target: need(r.cells[k + 1], `the target of "${names[i]}"`), priority, weight: maybe(r.cells[k + 3], `the weight of "${names[i]}"`) ?? 1 };
    });
    const out = goalProgram(goals, k, (str(v, 'mode') || 'preemptive') as 'preemptive' | 'weighted');
    if (out.status === 'infeasible') return { headline: 'The hard constraints contradict each other, so no plan is possible.', notes: [], tables: [] };
    const soft = out.goals.filter(x => x.priority !== 'hard');
    const met = soft.filter(x => x.met).length;
    return {
      headline: `${met} of ${soft.length} goals met with ${g.cols.map((n, j) => `${n} = ${fmt(out.x[j])}`).join(', ')}.`,
      notes: soft.filter(x => !x.met).map(x => `"${x.name}" is missed by ${fmt(x.under || x.over)} (${x.under ? 'short of' : 'over'} the target of ${fmt(x.target)}).`),
      tables: [
        { title: 'Variables', headers: ['Variable', 'Value'], rows: g.cols.map((n, j) => [n, r4(out.x[j])]) },
        { title: 'Goals', headers: ['Goal', 'Priority', 'Target', 'Achieved', 'Under (d−)', 'Over (d+)', 'Met'], rows: out.goals.map(x => [x.name, x.priority === 'hard' ? 'Hard' : x.priority, x.target, x.achieved, x.under, x.over, x.met ? 'Yes' : 'No']) },
        ...(out.byPriority.length ? [{ title: 'Unwanted deviation by priority', headers: ['Priority', 'Weighted deviation'], rows: out.byPriority.map(p => [p.priority, p.deviation] as LabCell[]) }] : []),
      ],
    };
  },
};

// ── MeeLayout ───────────────────────────────────────────────────────────

const layoutMod: LabModule = {
  id: 'layout', name: 'MeeLayout', classic: 'Process layout', group: 'quant',
  blurb: 'Put departments in rooms so that the busiest pairs sit closest: the least trips × distance.',
  words: 'layout process layout facility layout departments rooms load distance trips flow matrix from to chart craft quadratic assignment',
  inputs: [
    { kind: 'grid', key: 'flow', label: 'Trips between departments', rowLabel: 'Department', rowNoun: 'department', square: true },
    { kind: 'grid', key: 'dist', label: 'Distance between rooms', rowLabel: 'Room', rowNoun: 'room', square: true, hint: 'Department 1 starts in room 1, department 2 in room 2, and so on; the cost of that starting layout is shown too.' },
  ],
  example: () => ({
    flow: mk(['Receiving', 'Cutting', 'Welding', 'Paint', 'Shipping'], [['Receiving', 0, 50, 10, 0, 0], ['Cutting', 0, 0, 80, 20, 0], ['Welding', 0, 0, 0, 90, 10], ['Paint', 0, 0, 0, 0, 100], ['Shipping', 0, 0, 0, 0, 0]], { labels: true }),
    dist: mk(['R1', 'R2', 'R3', 'R4', 'R5'], [['R1', 0, 10, 20, 10, 14], ['R2', 10, 0, 10, 14, 10], ['R3', 20, 10, 0, 22, 14], ['R4', 10, 14, 22, 0, 10], ['R5', 14, 10, 14, 10, 0]], { labels: true }),
  }),
  run: v => {
    const fg = grid(v, 'flow'), dg = grid(v, 'dist');
    const depts = rowNames(fg, 'Department'), rooms = rowNames(dg, 'Room');
    const flow = matrix(fg, 'the trips'), dist = matrix(dg, 'the distances');
    const out = processLayout(flow, dist);
    return {
      headline: `Best layout: trips × distance ${fmt(out.cost)}, down from ${fmt(out.startCost)} (${pct(out.startCost > 0 ? 1 - out.cost / out.startCost : 0)} less).`,
      notes: [out.exact ? `Every one of the ${out.checked.toLocaleString('en-US')} layouts was checked, so this is the best possible.` : `Found by swapping pairs of departments until no swap helps (${out.checked.toLocaleString('en-US')} swaps tried). It is very good but may not be the best possible.`],
      tables: [{ title: 'Placement', headers: ['Department', 'Room'], rows: depts.map((d, i) => [d, rooms[out.place[i]]]) }],
    };
  },
};

// ── MeeTime ─────────────────────────────────────────────────────────────

const timeMod: LabModule = {
  id: 'worktime', name: 'MeeTime', classic: 'Work measurement', group: 'quant',
  blurb: 'Standard time from a stopwatch study with performance ratings and allowances, or how many observations a work-sampling study needs.',
  words: 'work measurement time study standard time normal time performance rating allowance pfd stopwatch work sampling sample size observations labor standards',
  inputs: [
    { kind: 'select', key: 'mode', label: 'Study', options: [{ value: 'study', label: 'Time study' }, { value: 'sampling', label: 'Work sampling' }] },
    { kind: 'grid', key: 'elements', label: 'Timings by element', rowLabel: 'Element', rowNoun: 'element', colNoun: 'observation', extraCols: ['Rating %'], showIf: is('mode', 'study'), hint: 'Rating 110% means the worker was 10% faster than normal.' },
    { kind: 'number', key: 'allowance', label: 'Allowance (%)', showIf: is('mode', 'study'), hint: 'Personal, fatigue and delay allowance, as a share of the job time.' },
    { kind: 'number', key: 'share', label: 'Share of time in the activity, from a pilot study (%)', showIf: is('mode', 'sampling') },
    { kind: 'number', key: 'accuracy', label: 'Accuracy wanted (%)', hint: 'Time study: within this % of the true mean. Work sampling: within this many percentage points.' },
    { kind: 'number', key: 'confidence', label: 'Confidence (%)' },
  ],
  example: () => ({ mode: 'study', allowance: '15', accuracy: '5', confidence: '95', share: '20', elements: mk(['1', '2', '3', '4', '5'], [['Pick up part', 0.48, 0.52, 0.5, 0.47, 0.53, 110], ['Drill hole', 1.2, 1.1, 1.3, 1.15, 1.25, 100], ['Inspect and stack', 0.3, 0.35, 0.28, 0.32, 0.3, 95]], { labels: true }) }),
  run: v => {
    const conf = share(str(v, 'confidence'), 'the confidence', 95), acc = share(str(v, 'accuracy'), 'the accuracy', 5);
    if (str(v, 'mode') === 'sampling') {
      const p = share(str(v, 'share'), 'the share of time');
      const out = workSampling(p, acc, conf);
      return { headline: `Take ${out.n.toLocaleString('en-US')} random observations.`, notes: [`That estimates a share of about ${pct(p)} to within ±${pct(acc)} with ${pct(conf, 0)} confidence (z = ${fmt(out.z, 3)}).`], tables: [{ title: 'Work sampling', headers: ['Measure', 'Value'], rows: [['Share from the pilot study', p], ['Accuracy (±)', acc], ['z', out.z], ['Observations needed', out.n]] }] };
    }
    const g = grid(v, 'elements');
    const k = g.cols.length, names = rowNames(g, 'Element');
    const els = liveRows(g).map((r, i) => ({ name: names[i], times: r.cells.slice(0, k).filter(c => !isBlank(c)).map((c, j) => need(c, `timing ${j + 1} of ${names[i]}`)), rating: share(r.cells[k] ?? '', `the rating of ${names[i]}`, 100) }));
    const out = timeStudy(els, share(str(v, 'allowance'), 'the allowance', 0), acc, conf);
    return {
      headline: `Standard time ${fmt(out.standard, 3)} per unit (normal time ${fmt(out.normal, 3)} plus allowances).`,
      notes: [`For ±${pct(acc)} accuracy with ${pct(conf, 0)} confidence, the study needs ${out.sampleSize} cycles${out.sampleSize > Math.min(...out.rows.map(r => r.n)) ? '; time more cycles' : '; the cycles timed are enough'}.`, `At this standard, one worker makes ${fmt(60 / out.standard, 1)} units an hour if the times are in minutes.`],
      tables: [{ title: 'Elements', headers: ['Element', 'Cycles', 'Average time', 'Standard deviation', 'Rating', 'Normal time', 'Cycles needed'], rows: out.rows.map(r => [r.name, r.n, r.avg, r.sd, pct(r.rating, 0), r.normal, r.needN]) }],
    };
  },
};

// ── MeeProductivity ─────────────────────────────────────────────────────

const prodMod: LabModule = {
  id: 'productivity', name: 'MeeProductivity', classic: 'Productivity measures', group: 'quant',
  blurb: 'Output per input: single-factor and multifactor productivity for each period, and how much it changed.',
  words: 'productivity single factor multifactor total factor labor productivity output per input efficiency change',
  inputs: [{ kind: 'grid', key: 'data', label: 'Output, then each input, by period', rowLabel: 'Period', rowNoun: 'period', colNoun: 'column', hint: 'The first column is output. For multifactor productivity, give every input in the same unit (usually money).', fromSheet: true }],
  example: () => ({ data: mk(['Output', 'Labour', 'Materials', 'Energy', 'Capital'], [['Last year', 375000, 120000, 160000, 15000, 25000], ['This year', 410000, 125000, 170000, 16500, 25000]], { labels: true }) }),
  run: v => {
    const g = grid(v, 'data');
    if (g.cols.length < 2) throw new LabError('Add an output column and at least one input column.');
    const names = rowNames(g, 'Period');
    const m = matrix(g, 'the table');
    const out = productivity(names, m.map(r => r[0]), g.cols.slice(1).map((n, j) => ({ name: n, values: m.map(r => r[j + 1]) })));
    return {
      headline: out.rows.length > 1 ? `Multifactor productivity ${Number.isFinite(out.change) && out.change >= 0 ? 'rose' : 'fell'} ${pct(Math.abs(out.change))}, from ${fmt(out.rows[0].multi, 4)} to ${fmt(out.rows[out.rows.length - 1].multi, 4)}.` : `Multifactor productivity is ${fmt(out.rows[0].multi, 4)}.`,
      notes: g.cols.slice(1).map((n, j) => (out.rows.length > 1 ? `${n} productivity: ${fmt(out.rows[0].single[j], 3)} → ${fmt(out.rows[out.rows.length - 1].single[j], 3)}.` : '')).filter(Boolean),
      tables: [{ title: 'Productivity', headers: ['Period', 'Output', ...g.cols.slice(1).map(n => `Per unit of ${n}`), 'Multifactor'], rows: out.rows.map(r => [r.period, r.output, ...r.single, r.multi]) }],
    };
  },
};

// ── MeeBreakEven ────────────────────────────────────────────────────────

const beMod: LabModule = {
  id: 'breakeven', name: 'MeeBreakEven', classic: 'Break-even and crossover analysis', group: 'quant',
  blurb: 'The volume where revenue covers cost, and the volumes where one process option becomes cheaper than another.',
  words: 'break even breakeven cost volume profit cvp crossover chart fixed cost variable cost contribution margin make or buy process selection',
  inputs: [
    { kind: 'grid', key: 'options', label: 'Options', rowLabel: 'Option', rowNoun: 'option', fixedCols: ['Fixed cost', 'Variable cost per unit'] },
    { kind: 'number', key: 'price', label: 'Selling price per unit (optional)' },
    { kind: 'number', key: 'volume', label: 'Expected volume (optional)' },
  ],
  example: () => ({ price: '30', volume: '12000', options: mk(['Fixed cost', 'Variable cost per unit'], [['Manual', 50000, 18], ['Semi-automatic', 120000, 10], ['Robotic', 250000, 4]], { labels: true }) }),
  run: v => {
    const g = grid(v, 'options');
    const names = rowNames(g, 'Option');
    const m = matrix(g, 'the options');
    const price = maybe(str(v, 'price'), 'the price'), volume = maybe(str(v, 'volume'), 'the volume');
    const out = breakEven(names.map((n, i) => ({ name: n, fixed: m[i][0], variable: m[i][1] })), price);
    const atVol = volume !== undefined ? out.options.map(o => ({ o, cost: o.fixed + o.variable * volume })) : [];
    const best = atVol.length ? atVol.reduce((a, b) => (b.cost < a.cost ? b : a)) : null;
    const top = Math.max(volume ?? 0, ...out.crossovers.map(c => c.volume), ...out.options.map(o => (Number.isFinite(o.units) ? o.units : 0))) * 1.3 || 100;
    const xs = Array.from({ length: 11 }, (_, i) => Math.round((top * i) / 10));
    return {
      headline: best ? `At ${fmt(volume!)} units, ${best.o.name} is cheapest (${fmt(best.cost, 2)}).` : out.options.length === 1 && price !== undefined ? `Break-even at ${fmt(out.options[0].units, 1)} units (${fmt(out.options[0].revenue, 2)} of sales).` : `${out.crossovers.length} crossover point${out.crossovers.length === 1 ? '' : 's'} found.`,
      notes: [
        ...out.crossovers.map(c => `${c.a} and ${c.b} cost the same (${fmt(c.cost, 2)}) at ${fmt(c.volume, 1)} units.`),
        ...(price !== undefined ? out.options.map(o => (Number.isFinite(o.units) ? `${o.name} breaks even at ${fmt(o.units, 1)} units.` : `${o.name} never breaks even: its variable cost is at or above the price.`)) : []),
        ...(best && price !== undefined ? [`Profit at ${fmt(volume!)} units with ${best.o.name}: ${fmt(price * volume! - best.cost, 2)}.`] : []),
      ],
      tables: [{ title: 'Options', headers: ['Option', 'Fixed cost', 'Variable cost', 'Break-even units', 'Break-even sales', ...(volume !== undefined ? ['Total cost at volume'] : [])], rows: out.options.map((o, i) => [o.name, o.fixed, o.variable, r4(o.units), r4(o.revenue), ...(volume !== undefined ? [r4(atVol[i].cost)] : [])]) }],
      chart: { kind: 'line', title: 'Total cost by volume', labels: xs.map(String), series: [...out.options.map(o => ({ name: o.name, values: xs.map(x => o.fixed + o.variable * x) })), ...(price !== undefined ? [{ name: 'Revenue', values: xs.map(x => price * x), dashed: true }] : [])] },
    };
  },
};

// ── MeeABC ──────────────────────────────────────────────────────────────

const abcMod: LabModule = {
  id: 'abc', name: 'MeeABC', classic: 'ABC inventory analysis', group: 'quant',
  blurb: 'Sort stock by yearly value into A (the few that matter most), B and C, to decide where to spend counting and control effort.',
  words: 'abc analysis inventory classification pareto 80 20 annual dollar volume cycle counting',
  inputs: [
    { kind: 'grid', key: 'items', label: 'Items', rowLabel: 'Item', rowNoun: 'item', fixedCols: ['Units per year', 'Unit cost'], fromSheet: true },
    { kind: 'number', key: 'a', label: 'A items: first share of value (%)' },
    { kind: 'number', key: 'b', label: 'A and B items together (%)' },
  ],
  example: () => ({ a: '80', b: '95', items: mk(['Units per year', 'Unit cost'], [['#10286', 1000, 90], ['#11526', 500, 154], ['#12760', 1550, 17], ['#10867', 350, 42.86], ['#10500', 1000, 12.5], ['#12572', 600, 14.17], ['#14075', 2000, 0.6], ['#01036', 100, 8.5], ['#01307', 1200, 0.42], ['#10572', 250, 0.6]], { labels: true }) }),
  run: v => {
    const g = grid(v, 'items');
    const names = rowNames(g, 'Item'), m = matrix(g, 'the items');
    const out = abcAnalysis(names.map((n, i) => ({ name: n, units: m[i][0], cost: m[i][1] })), share(str(v, 'a'), 'the A share', 80), share(str(v, 'b'), 'the B share', 95));
    const A = out.summary[0];
    return {
      headline: `${A.items} A item${A.items === 1 ? '' : 's'} (${pct(A.itemShare)} of items) hold ${pct(A.valueShare)} of the ${fmt(out.total, 2)} yearly value.`,
      notes: ['Count A items most often and control them most tightly; C items can be ordered in bulk with simple rules.'],
      tables: [
        { title: 'Classes', headers: ['Class', 'Items', 'Share of items', 'Value', 'Share of value'], rows: out.summary.map(s => [s.cls, s.items, pct(s.itemShare), s.value, pct(s.valueShare)]) },
        { title: 'Items by value', headers: ['Item', 'Units', 'Unit cost', 'Yearly value', 'Share', 'Cumulative', 'Class'], rows: out.rows.map(r => [r.name, r.units, r.cost, r.value, pct(r.share), pct(r.cumulative), r.cls]) },
      ],
      chart: { kind: 'bar', title: 'Yearly value by item', labels: out.rows.map(r => r.name), series: [{ name: 'Yearly value', values: out.rows.map(r => r.value) }] },
    };
  },
};

// ── MeeInvest ───────────────────────────────────────────────────────────

const investMod: LabModule = {
  id: 'invest', name: 'MeeInvest', classic: 'Capital investment', group: 'quant',
  blurb: 'Compare projects by net present value, internal rate of return, payback and profitability index.',
  words: 'capital investment budgeting npv net present value irr internal rate of return payback period discounted payback profitability index cash flows discount rate',
  inputs: [
    { kind: 'number', key: 'rate', label: 'Discount rate (%)' },
    { kind: 'grid', key: 'flows', label: 'Cash flow by year (year 0 is the outlay, as a negative)', rowLabel: 'Year', rowNoun: 'year', colNoun: 'project', fromSheet: true },
  ],
  example: () => ({ rate: '10', flows: mk(['Machine A', 'Machine B'], [['0', -50000, -60000], ['1', 15000, 25000], ['2', 15000, 25000], ['3', 15000, 20000], ['4', 15000, 10000], ['5', 15000, 5000]], { labels: true }) }),
  run: v => {
    const g = grid(v, 'flows');
    if (!g.cols.length) throw new LabError('Add at least one project.');
    const rate = share(str(v, 'rate'), 'the discount rate');
    const rows = liveRows(g);
    const projects = g.cols.map((n, j) => ({ name: n || `Project ${j + 1}`, flows: rows.map((r, t) => { const x = toNumber(r.cells[j]); return Number.isFinite(x) ? x : isBlank(r.cells[j]) ? 0 : need(r.cells[j], `year ${t} of ${n}`); }) }));
    const out = investments(projects, rate);
    const best = out.reduce((a, b) => (b.npv > a.npv ? b : a));
    const yrs = (x: number) => (Number.isFinite(x) ? `${fmt(x, 2)} years` : 'never');
    return {
      headline: `${best.name} has the highest NPV: ${fmt(best.npv, 2)} at ${pct(rate)}.`,
      notes: out.map(p => `${p.name}: ${p.npv >= 0 ? 'worth doing' : 'loses value'} at this rate; IRR ${pct(p.irr, 2)}, pays back in ${yrs(p.payback)}.`),
      tables: [{ title: 'Projects', headers: ['Project', 'NPV', 'IRR', 'Payback', 'Discounted payback', 'Profitability index'], rows: out.map(p => [p.name, p.npv, Number.isFinite(p.irr) ? pct(p.irr, 2) : 'n/a', r4(p.payback), r4(p.discountedPayback), r4(p.index)]) }],
    };
  },
};

// ── MeeStats Pack: two-way ANOVA, rank tests, normality ─────────────────

const anova2Mod: LabModule = {
  id: 'anova2', name: 'Two-factor ANOVA', classic: 'Two-way ANOVA (with or without replication)', group: 'stats',
  blurb: 'Do two factors, and the two together, change the average?',
  words: 'anova two way two factor with replication without replication interaction randomized block design f test',
  inputs: [{ kind: 'grid', key: 'data', label: 'One column per level of factor B; rows named by factor A (repeat a name for replicates)', rowLabel: 'Factor A', rowNoun: 'row', colNoun: 'level', fromSheet: true }],
  example: () => ({ data: mk(['Fertiliser 1', 'Fertiliser 2', 'Fertiliser 3'], [['Soil A', 12, 14, 19], ['Soil A', 13, 15, 18], ['Soil A', 11, 16, 20], ['Soil B', 15, 13, 17], ['Soil B', 16, 12, 18], ['Soil B', 14, 14, 16]], { labels: true }) }),
  run: v => {
    const g = grid(v, 'data');
    const rows = liveRows(g);
    const levels: string[] = [];
    rows.forEach((r, i) => { const l = r.label.trim() || `Row ${i + 1}`; if (!levels.includes(l)) levels.push(l); });
    const cells = levels.map(l => g.cols.map((c, j) => rows.filter((r, i) => (r.label.trim() || `Row ${i + 1}`) === l).map(r => need(r.cells[j], `${l}, ${c}`))));
    const out = anovaTwoWay(cells);
    const sigs = out.rows.filter(r => r.p !== null && r.p < 0.05).map(r => r.source.toLowerCase());
    return {
      headline: sigs.length ? `Significant at 0.05: ${sigs.join(', ')}.` : 'Neither factor clearly changes the average at 0.05.',
      notes: [out.replicated ? `${out.r} values per cell, so the interaction (whether factor B's effect depends on factor A) is tested too.` : 'One value per cell, so there is no interaction term (two-factor without replication).'],
      tables: [{ title: 'ANOVA', headers: ['Source of variation', 'SS', 'df', 'MS', 'F', 'P-value'], rows: out.rows.map(r => [r.source, r.ss, r.df, r.ms, r.F, r.p]) }],
    };
  },
};

const RANK_TESTS = [
  { value: 'mann', label: 'Two independent samples (Mann-Whitney U)' }, { value: 'wilcoxon', label: 'Paired samples (Wilcoxon signed-rank)' },
  { value: 'sign', label: 'Paired samples (sign test)' }, { value: 'kruskal', label: 'Three or more groups (Kruskal-Wallis)' }, { value: 'spearman', label: 'Rank correlation (Spearman)' },
];
const rankMod: LabModule = {
  id: 'nonparametric', name: 'Rank tests', classic: 'Nonparametric tests', group: 'stats',
  blurb: 'Tests that do not assume a normal distribution: Mann-Whitney, Wilcoxon, sign test, Kruskal-Wallis and Spearman.',
  words: 'nonparametric non parametric distribution free mann whitney u wilcoxon rank sum signed rank sign test kruskal wallis spearman rho rank correlation median',
  inputs: [
    { kind: 'select', key: 'test', label: 'Test', options: RANK_TESTS },
    { kind: 'grid', key: 'data', label: 'One column per sample or group', rowNoun: 'row', colNoun: 'column', fromSheet: true },
  ],
  example: () => ({ test: 'wilcoxon', data: mk(['Before', 'After'], [[72, 68], [80, 75], [65, 66], [90, 82], [77, 71], [84, 80], [69, 70], [75, 69], [88, 83], [71, 66]]) }),
  run: v => {
    const g = grid(v, 'data');
    const idx = g.cols.map((_, j) => j).filter(j => g.rows.some(r => !isBlank(r.cells[j])));
    const test = str(v, 'test') || 'mann';
    const need2 = () => { if (idx.length < 2) throw new LabError('Fill in two columns of numbers.'); };
    const paired = () => {
      need2();
      const rows = g.rows.filter(r => !isBlank(r.cells[idx[0]]) && !isBlank(r.cells[idx[1]]));
      return [rows.map(r => need(r.cells[idx[0]], g.cols[idx[0]])), rows.map(r => need(r.cells[idx[1]], g.cols[idx[1]]))];
    };
    let out: RankTest;
    if (test === 'mann') { need2(); out = mannWhitney(columnNumbers(g, idx[0]), columnNumbers(g, idx[1])); }
    else if (test === 'wilcoxon') { const [a, b] = paired(); out = wilcoxonSigned(a, b); }
    else if (test === 'sign') { const [a, b] = paired(); out = signTest(a, b); }
    else if (test === 'spearman') { const [a, b] = paired(); out = spearman(a, b); }
    else out = kruskalWallis(idx.map(j => columnNumbers(g, j)));
    const what = test === 'spearman' ? (out.p < 0.05 ? 'The ranks move together' : 'No clear rank relationship') : out.p < 0.05 ? 'The samples differ' : 'The samples do not clearly differ';
    return {
      headline: `${what} (${out.name}, ${out.statName} = ${fmt(out.stat, 4)}, ${pText(out.p)}).`,
      notes: [out.z !== undefined ? 'The p-value uses the normal approximation with a correction for ties and continuity.' : out.df !== undefined && test === 'kruskal' ? 'The p-value uses the chi-square approximation with a correction for ties.' : ''].filter(Boolean),
      tables: [{ title: out.name, headers: ['Measure', 'Value'], rows: [[out.statName, out.stat], ...(out.z !== undefined ? [['z', out.z] as LabCell[]] : []), ...(out.df !== undefined ? [['df', out.df] as LabCell[]] : []), ['p-value (two-tailed)', out.p], ...out.detail.map(d => [d[0], d[1]] as LabCell[])] }],
    };
  },
};

const normalMod: LabModule = {
  id: 'normality', name: 'Normality check', classic: 'Normality test (Jarque-Bera)', group: 'stats',
  blurb: 'Is each column close enough to a bell curve for t-tests and ANOVA?',
  words: 'normality test normal distribution jarque bera skewness kurtosis bell curve assumption',
  inputs: [{ kind: 'grid', key: 'data', label: 'One column per variable', rowNoun: 'row', colNoun: 'column', fromSheet: true }],
  example: () => ({ data: mk(['Delivery days'], [[3], [4], [4], [5], [5], [5], [6], [6], [6], [6], [7], [7], [7], [8], [8], [9], [12], [15]]) }),
  run: v => {
    const g = grid(v, 'data');
    const idx = g.cols.map((_, j) => j).filter(j => g.rows.some(r => !isBlank(r.cells[j])));
    if (!idx.length) throw new LabError('Fill in at least one column of numbers.');
    const res = idx.map(j => ({ name: g.cols[j] || `Column ${j + 1}`, r: jarqueBera(columnNumbers(g, j)) }));
    const bad = res.filter(x => x.r.p < 0.05);
    return {
      headline: bad.length ? `${bad.map(x => x.name).join(', ')} ${bad.length === 1 ? 'is' : 'are'} not normal at 0.05; use a rank test instead.` : 'Every column looks close to normal at 0.05.',
      notes: ['Jarque-Bera combines skewness and kurtosis. With fewer than about 30 values it has little power, so a pass is weak evidence.'],
      tables: [{ title: 'Normality', headers: ['Column', 'JB', 'p-value', 'Skewness', 'Excess kurtosis', 'Values'], rows: res.map(x => [x.name, x.r.stat, x.r.p, x.r.detail[0][1], x.r.detail[1][1], x.r.detail[2][1]]) }],
    };
  },
};

export const QUANT_MODULES_2: LabModule[] = [simplexMod, planMod, mrpMod, lotMod, goalMod, layoutMod, timeMod, prodMod, beMod, abcMod, investMod];
export const STATS_MODULES_2: LabModule[] = [anova2Mod, rankMod, normalMod];
