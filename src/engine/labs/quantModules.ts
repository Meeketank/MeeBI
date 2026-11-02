// The MeeQuant Lab add-ins: inputs, a worked example and the answer in words for each model.

import type { Op } from '../finance/solve';
import { assignment, cChart, centreOfGravity, decisionTable, eoq, factorRating, forecastSeries, johnson, LabError, learningCurve, lineBalance, linearProgram, markov, maxFlow, monteCarlo, pChart, project, quantityDiscount, queue, reliability, reorderPoint, sequenceJobs, shortestPath, spanningTree, transportation, xbarR, zeroSumGame, type BalanceRule, type ForecastMethod, type QueueModel, type SeqRule, type StartMethod } from './quant';
import { grid, isBlank, liveRows, matrix, maybe, mk, need, rowNames, str, toNumber } from './grid';
import type { LabCell, LabModule, LabResult, LabValues } from './types';

export const fmt = (x: number, dp = 4) => (Number.isFinite(x) ? Number(x.toFixed(dp)).toLocaleString('en-US', { maximumFractionDigits: dp }) : 'n/a');
const pct = (x: number, dp = 1) => (Number.isFinite(x) ? `${Number((x * 100).toFixed(dp))}%` : 'n/a');
const r4 = (x: number): LabCell => (Number.isFinite(x) ? Number(x.toFixed(4)) : null);
const listOf = (s: string) => s.split(/[,;\s]+/).map(x => x.trim()).filter(Boolean);
const is = (k: string, ...vals: string[]) => (v: LabValues) => vals.includes(str(v, k));

// ── MeeOptima ───────────────────────────────────────────────────────────

const optima: LabModule = {
  id: 'optima', name: 'MeeOptima', classic: 'Linear and integer programming', group: 'quant',
  blurb: 'Find the best mix: the most profit or the least cost within limits on time, material or budget.',
  words: 'linear programming lp integer mixed simplex optimise optimize maximise minimise product mix constraints shadow price',
  inputs: [
    { kind: 'select', key: 'goal', label: 'Goal', options: [{ value: 'max', label: 'Maximise (profit, output)' }, { value: 'min', label: 'Minimise (cost, time)' }] },
    { kind: 'select', key: 'whole', label: 'Variables', options: [{ value: 'no', label: 'Any value (linear)' }, { value: 'yes', label: 'Whole numbers only (integer)' }] },
    { kind: 'grid', key: 'model', label: 'Model', rowLabel: 'Constraint', rowNoun: 'constraint', colNoun: 'variable', top: 'Objective', extraCols: ['Sign', 'Right-hand side'], textCols: ['Sign'], hint: 'Sign is <=, >= or =. Every variable is 0 or more.' },
  ],
  example: () => ({
    goal: 'max', whole: 'no',
    model: mk(['Chairs', 'Tables'], [['Carpentry hours', 2, 4, '<=', 100], ['Painting hours', 3, 2, '<=', 90], ['Table orders', 0, 1, '>=', 10]], { labels: true, top: [45, 80] }),
  }),
  run: v => {
    const g = grid(v, 'model');
    const k = g.cols.length;
    if (!k) throw new LabError('Add at least one variable.');
    const c = g.cols.map((name, j) => need(g.top?.[j], `the objective value for ${name}`));
    const rows = liveRows(g);
    const names = rowNames(g, 'Constraint');
    const A = matrix(g, 'the constraints');
    const ops = rows.map((r, i) => {
      const s = (r.cells[k] ?? '').replace(/\s/g, '').replace('≤', '<=').replace('≥', '>=');
      if (s === '<=' || s === '<') return '<=' as Op;
      if (s === '>=' || s === '>') return '>=' as Op;
      if (s === '=' || s === '==') return '=' as Op;
      throw new LabError(`The sign for "${names[i]}" should be <=, >= or =.`);
    });
    const b = rows.map((r, i) => need(r.cells[k + 1], `the right-hand side of "${names[i]}"`));
    const out = linearProgram({ maximize: str(v, 'goal') !== 'min', c, A, ops, b, int: str(v, 'whole') === 'yes' ? c.map(() => true) : undefined });
    if (out.status === 'infeasible') return { headline: 'No plan meets every constraint.', notes: ['Check for limits that contradict each other, such as needing at least 50 of something with room for only 40.'], tables: [] };
    if (out.status === 'unbounded') return { headline: 'The goal can grow without limit.', notes: ['Add a constraint that caps at least one variable.'], tables: [] };
    const goalWord = str(v, 'goal') === 'min' ? 'Lowest' : 'Highest';
    return {
      headline: `${goalWord} value: ${fmt(out.value)}, with ${g.cols.map((n, j) => `${n} = ${fmt(out.x[j])}`).join(', ')}.`,
      notes: [
        out.message,
        ...rows.map((_, i) => (Math.abs(out.slack[i]) < 1e-9 ? `"${names[i]}" is fully used (binding).` : '')).filter(Boolean),
        ...(out.shadow.some(s => s !== null && s !== 0) ? ['Shadow price: how much the best value changes for one more unit on the right-hand side of that constraint.'] : []),
      ],
      tables: [
        { title: 'Variables', headers: ['Variable', 'Value', 'Objective value each', 'Contribution'], rows: g.cols.map((n, j) => [n, r4(out.x[j]), c[j], r4(out.x[j] * c[j])]) },
        { title: 'Constraints', headers: ['Constraint', 'Used', 'Sign', 'Limit', 'Slack or surplus', 'Shadow price'], rows: rows.map((_, i) => [names[i], r4(A[i].reduce((s, a, j) => s + a * out.x[j], 0)), ops[i], b[i], r4(out.slack[i]), out.shadow[i] === null ? '' : r4(out.shadow[i]!)]) },
      ],
    };
  },
};

// ── MeeRoute ────────────────────────────────────────────────────────────

const route: LabModule = {
  id: 'route', name: 'MeeRoute', classic: 'Transportation model', group: 'quant',
  blurb: 'Ship from plants or warehouses to customers at the lowest total cost.',
  words: 'transportation shipping distribution logistics northwest corner least cost vogel modi stepping stone supply demand',
  inputs: [
    { kind: 'select', key: 'goal', label: 'The table holds', options: [{ value: 'min', label: 'Costs (find the lowest)' }, { value: 'max', label: 'Profits (find the highest)' }] },
    { kind: 'select', key: 'start', label: 'Starting plan', options: [{ value: 'vogel', label: "Vogel's approximation" }, { value: 'leastCost', label: 'Least cost' }, { value: 'northwest', label: 'Northwest corner' }] },
    { kind: 'grid', key: 'costs', label: 'Cost per unit', rowLabel: 'Source', rowNoun: 'source', colNoun: 'destination', extraCols: ['Supply'], bottom: 'Demand', hint: 'When supply and demand differ, a dummy row or column takes the difference at zero cost.' },
  ],
  example: () => ({ goal: 'min', start: 'vogel', costs: mk(['Pune', 'Delhi', 'Chennai'], [['Plant A', 6, 9, 4, 120], ['Plant B', 5, 7, 8, 150], ['Plant C', 9, 3, 6, 90]], { labels: true, bottom: [140, 130, 90] }) }),
  run: v => {
    const g = grid(v, 'costs');
    const k = g.cols.length;
    if (!k) throw new LabError('Add at least one destination.');
    const rows = liveRows(g), names = rowNames(g, 'Source');
    const costs = matrix(g, 'the costs');
    const supply = rows.map((r, i) => need(r.cells[k], `the supply of ${names[i]}`));
    const demand = g.cols.map((n, j) => need(g.bottom?.[j], `the demand at ${n}`));
    const max = str(v, 'goal') === 'max';
    const out = transportation(costs, supply, demand, (str(v, 'start') || 'vogel') as StartMethod, max);
    const rn = out.dummy === 'source' ? [...names, 'Dummy source'] : names;
    const cn = out.dummy === 'destination' ? [...g.cols, 'Dummy'] : g.cols;
    const planTable = (title: string, plan: number[][]) => ({ title, headers: ['', ...cn, 'Supply'], rows: [...plan.map((r, i) => [rn[i], ...r.map(q => (q ? r4(q) : null)), out.supply[i]] as LabCell[]), ['Demand', ...out.demand, null]] });
    const start = { vogel: "Vogel's approximation", leastCost: 'least cost', northwest: 'northwest corner' }[out.start.method];
    return {
      headline: `${max ? 'Highest total profit' : 'Lowest total cost'}: ${fmt(out.cost)}.`,
      notes: [
        `The ${start} starting plan ${max ? 'earns' : 'costs'} ${fmt(out.start.cost)}; the best plan ${out.start.cost === out.cost ? 'is the same' : `${max ? 'earns' : 'saves'} ${fmt(Math.abs(out.start.cost - out.cost))} more`}.`,
        ...(out.dummy === 'destination' ? [`Supply is more than demand by ${fmt(out.demand[out.demand.length - 1])}. The Dummy column holds what stays unshipped.`] : []),
        ...(out.dummy === 'source' ? [`Demand is more than supply by ${fmt(out.supply[out.supply.length - 1])}. The Dummy source row shows the demand left unmet.`] : []),
      ],
      tables: [planTable('Best shipping plan', out.plan), planTable(`Starting plan (${start})`, out.start.plan)],
    };
  },
};

// ── MeeMatch ────────────────────────────────────────────────────────────

const match: LabModule = {
  id: 'match', name: 'MeeMatch', classic: 'Assignment model', group: 'quant',
  blurb: 'Give each person one job (or each machine one task) for the lowest total cost or time.',
  words: 'assignment hungarian method jobs workers tasks machines matching allocate',
  inputs: [
    { kind: 'select', key: 'goal', label: 'The table holds', options: [{ value: 'min', label: 'Costs or times (find the lowest)' }, { value: 'max', label: 'Profits or scores (find the highest)' }] },
    { kind: 'grid', key: 'table', label: 'Cost of each pairing', rowLabel: 'Person', rowNoun: 'person', colNoun: 'job', hint: 'Rows and columns can differ in number; the extra ones go unassigned.' },
  ],
  example: () => ({ goal: 'min', table: mk(['Audit', 'Payroll', 'Tax', 'Training'], [['Asha', 14, 5, 8, 7], ['Ben', 2, 12, 6, 5], ['Chen', 7, 8, 3, 9], ['Divya', 2, 4, 6, 10]], { labels: true }) }),
  run: v => {
    const g = grid(v, 'table');
    const names = rowNames(g, 'Person'), m = matrix(g, 'the table');
    const out = assignment(m, str(v, 'goal') === 'max');
    const rows: LabCell[][] = names.map((n, i) => [n, out.pick[i] >= 0 ? g.cols[out.pick[i]] : '(none)', out.pick[i] >= 0 ? m[i][out.pick[i]] : null]);
    const unused = g.cols.filter((_, j) => !out.pick.includes(j));
    return {
      headline: `${str(v, 'goal') === 'max' ? 'Highest' : 'Lowest'} total: ${fmt(out.total)}. ${rows.filter(r => r[1] !== '(none)').map(r => `${r[0]} → ${r[1]}`).join(', ')}.`,
      notes: [...(unused.length ? [`Left without anyone: ${unused.join(', ')}.`] : []), ...(names.length > g.cols.length ? ['Some rows have no job because there are more rows than columns.'] : [])],
      tables: [{ title: 'Assignments', headers: ['Row', 'Assigned to', 'Value'], rows }],
    };
  },
};

// ── MeeQueue ────────────────────────────────────────────────────────────

const QUEUE_MODELS = [
  { value: 'MM1', label: 'One server, random service (M/M/1)' }, { value: 'MMs', label: 'Several servers (M/M/s)' },
  { value: 'MD1', label: 'One server, fixed service time (M/D/1)' }, { value: 'MG1', label: 'One server, any service spread (M/G/1)' },
  { value: 'MM1K', label: 'Limited waiting room (M/M/1/K)' }, { value: 'MM1N', label: 'Small group of customers (finite population)' },
];
const queueMod: LabModule = {
  id: 'queue', name: 'MeeQueue', classic: 'Waiting lines (queuing)', group: 'quant',
  blurb: 'How long people wait, how long the line gets, and how many counters it is worth opening.',
  words: 'queue queuing queueing waiting line servers counters service rate arrival rate mm1 mms md1 mg1 little',
  inputs: [
    { kind: 'select', key: 'model', label: 'Model', options: QUEUE_MODELS },
    { kind: 'number', key: 'lambda', label: 'Arrivals per hour (λ)', hint: 'Use any time unit, the same for both rates.' },
    { kind: 'number', key: 'mu', label: 'Served per hour by one server (μ)' },
    { kind: 'number', key: 'servers', label: 'Servers', showIf: is('model', 'MMs') },
    { kind: 'number', key: 'sigma', label: 'Spread of service time (standard deviation, hours)', showIf: is('model', 'MG1') },
    { kind: 'number', key: 'capacity', label: 'Most people allowed in the system', showIf: is('model', 'MM1K') },
    { kind: 'number', key: 'population', label: 'Customers in the group', showIf: is('model', 'MM1N') },
    { kind: 'number', key: 'serverCost', label: 'Cost per server per hour (optional)' },
    { kind: 'number', key: 'waitCost', label: 'Cost of one customer waiting an hour (optional)' },
  ],
  example: () => ({ model: 'MMs', lambda: '20', mu: '8', servers: '3', sigma: '0.05', capacity: '6', population: '10', serverCost: '15', waitCost: '30' }),
  run: v => {
    const model = (str(v, 'model') || 'MM1') as QueueModel;
    const q = queue({
      model, lambda: need(str(v, 'lambda'), 'the arrival rate'), mu: need(str(v, 'mu'), 'the service rate'),
      servers: model === 'MMs' ? need(str(v, 'servers'), 'the number of servers') : 1,
      sigma: model === 'MG1' ? need(str(v, 'sigma'), 'the spread of service time') : undefined,
      capacity: model === 'MM1K' ? need(str(v, 'capacity'), 'the most people allowed') : undefined,
      population: model === 'MM1N' ? need(str(v, 'population'), 'the number of customers') : undefined,
      serverCost: maybe(str(v, 'serverCost'), 'the server cost'), waitCost: maybe(str(v, 'waitCost'), 'the waiting cost'),
    });
    const mins = (h: number) => `${fmt(h)} hours (${fmt(h * 60, 1)} minutes)`;
    const rows: LabCell[][] = [
      ['Server busy (utilisation)', r4(q.rho), pct(q.rho)], ['Chance the system is empty (P0)', r4(q.P0), pct(q.P0)], ['Chance a customer has to wait', r4(q.Pwait), pct(q.Pwait)],
      ['Average in the line (Lq)', r4(q.Lq), ''], ['Average in the system (L)', r4(q.L), ''], ['Average wait in line (Wq)', r4(q.Wq), mins(q.Wq)], ['Average time in the system (W)', r4(q.W), mins(q.W)],
      ...(model === 'MM1K' || model === 'MM1N' ? [['Arrivals that get in (effective λ)', r4(q.lambdaEff), ''] as LabCell[]] : []),
      ...(q.cost ? [['Server cost per hour', r4(q.cost.servers), ''], ['Waiting cost per hour', r4(q.cost.waiting), ''], ['Total cost per hour', r4(q.cost.total), ''] as LabCell[]] : []),
    ];
    return {
      headline: `Customers wait ${mins(q.Wq)} on average, with ${fmt(q.Lq, 2)} in line; servers are busy ${pct(q.rho)} of the time.`,
      notes: q.cost ? [`Total cost: ${fmt(q.cost.total, 2)} per hour (servers ${fmt(q.cost.servers, 2)} + waiting ${fmt(q.cost.waiting, 2)}). Try another number of servers to compare.`] : [],
      tables: [{ title: 'Results', headers: ['Measure', 'Value', 'In words'], rows }, ...(q.probs.length > 1 ? [{ title: 'Chance of n customers in the system', headers: ['n', 'Probability', 'n or fewer'], rows: q.probs.map((p, n) => [n, r4(p), r4(q.probs.slice(0, n + 1).reduce((a, b) => a + b, 0))]) }] : [])],
      ...(q.probs.length > 1 ? { chart: { kind: 'bar' as const, title: 'Chance of n customers in the system', labels: q.probs.map((_, n) => String(n)), series: [{ name: 'Probability', values: q.probs }] } } : {}),
    };
  },
};

// ── MeeStock ────────────────────────────────────────────────────────────

const stock: LabModule = {
  id: 'stock', name: 'MeeStock', classic: 'Inventory models', group: 'quant',
  blurb: 'How much to order, how often, and when to reorder so you rarely run out.',
  words: 'inventory eoq economic order quantity production order quantity poq quantity discount reorder point safety stock service level',
  inputs: [
    { kind: 'select', key: 'model', label: 'Model', options: [{ value: 'eoq', label: 'Order quantity (EOQ)' }, { value: 'poq', label: 'Production run (made in-house)' }, { value: 'discount', label: 'Quantity discounts' }, { value: 'rop', label: 'Reorder point and safety stock' }] },
    { kind: 'number', key: 'demand', label: 'Yearly demand (units)', showIf: is('model', 'eoq', 'poq', 'discount') },
    { kind: 'number', key: 'orderCost', label: 'Cost per order or set-up', showIf: is('model', 'eoq', 'poq', 'discount') },
    { kind: 'number', key: 'holdCost', label: 'Holding cost per unit per year', showIf: is('model', 'eoq', 'poq') },
    { kind: 'number', key: 'prodRate', label: 'Production rate (units per day)', showIf: is('model', 'poq') },
    { kind: 'number', key: 'days', label: 'Working days per year', showIf: is('model', 'eoq', 'poq') },
    { kind: 'number', key: 'leadDays', label: 'Lead time (days)', showIf: is('model', 'eoq', 'poq', 'rop') },
    { kind: 'number', key: 'holdRate', label: 'Holding cost as % of price per year', showIf: is('model', 'discount') },
    { kind: 'grid', key: 'tiers', label: 'Price breaks', rowNoun: 'price break', fixedCols: ['From quantity', 'Unit price'], showIf: is('model', 'discount') },
    { kind: 'number', key: 'daily', label: 'Average daily demand', showIf: is('model', 'rop') },
    { kind: 'number', key: 'dailySd', label: 'Spread of daily demand (standard deviation)', showIf: is('model', 'rop') },
    { kind: 'number', key: 'service', label: 'Service level (%)', showIf: is('model', 'rop') },
  ],
  example: () => ({ model: 'eoq', demand: '12000', orderCost: '400', holdCost: '6', prodRate: '120', days: '250', leadDays: '5', holdRate: '20%', tiers: mk(['From quantity', 'Unit price'], [[0, 25], [1000, 24], [2500, 23.5]]), daily: '48', dailySd: '9', service: '95' }),
  run: v => {
    const model = str(v, 'model') || 'eoq';
    if (model === 'rop') {
      const r = reorderPoint({ dailyDemand: need(str(v, 'daily'), 'daily demand'), demandSd: need(str(v, 'dailySd'), 'the spread of daily demand'), leadDays: need(str(v, 'leadDays'), 'the lead time'), serviceLevel: need(str(v, 'service'), 'the service level') });
      return {
        headline: `Reorder when stock falls to ${fmt(Math.ceil(r.reorderPoint - 1e-9), 0)} units, which includes ${fmt(Math.ceil(r.safetyStock - 1e-9), 0)} units of safety stock.`,
        notes: [`Lead-time demand averages ${fmt(r.leadDemand)} with a spread of ${fmt(r.leadSd)}. A ${str(v, 'service')}% service level needs z = ${r.z}.`],
        tables: [{ title: 'Reorder point', headers: ['Measure', 'Value'], rows: [['Demand during lead time', r4(r.leadDemand)], ['Spread during lead time', r4(r.leadSd)], ['z for the service level', r.z], ['Safety stock', r4(r.safetyStock)], ['Reorder point', r4(r.reorderPoint)]] }],
      };
    }
    const D = need(str(v, 'demand'), 'yearly demand'), S = need(str(v, 'orderCost'), 'the cost per order');
    if (model === 'discount') {
      const t = grid(v, 'tiers');
      const tiers = liveRows(t).map((r, i) => ({ minQty: need(r.cells[0], `the quantity of price break ${i + 1}`), price: need(r.cells[1], `the price of price break ${i + 1}`) }));
      const hr = toNumber(str(v, 'holdRate'));
      const out = quantityDiscount({ demand: D, orderCost: S, tiers, holdRate: hr > 1 ? hr / 100 : hr });
      return {
        headline: `Order ${fmt(out.best.orderQty, 0)} units at a time at ${fmt(out.best.price)} each, for a yearly total of ${fmt(out.best.total, 2)}.`,
        notes: ['Where the best order size for a price is below its break, the order is raised to the break.', 'Rows marked "no" cannot use that price at their best size.'],
        tables: [{ title: 'Each price break', headers: ['From quantity', 'Unit price', 'Best order size', 'Order this many', 'Usable', 'Purchase cost', 'Ordering cost', 'Holding cost', 'Total cost'], rows: out.rows.map(r => [r.minQty, r.price, r4(r.eoq), r4(r.orderQty), r.feasible ? 'yes' : 'no', r4(r.purchase), r4(r.ordering), r4(r.holding), r4(r.total)]) }],
      };
    }
    const days = maybe(str(v, 'days'), 'working days') ?? 365;
    const out = eoq({ demand: D, orderCost: S, holdCost: need(str(v, 'holdCost'), 'the holding cost'), productionRate: model === 'poq' ? need(str(v, 'prodRate'), 'the production rate') : undefined, days, leadDays: maybe(str(v, 'leadDays'), 'the lead time') ?? 0 });
    return {
      headline: `${model === 'poq' ? 'Make' : 'Order'} ${fmt(out.Q, 0)} units at a time, ${fmt(out.orders, 1)} times a year, for ${fmt(out.total, 2)} a year in ${model === 'poq' ? 'set-up' : 'ordering'} and holding costs.`,
      notes: [`At the best size ${model === 'poq' ? 'set-up' : 'ordering'} and holding costs are equal (${fmt(out.orderingCost, 2)} each).`, ...(out.reorderPoint ? [`Reorder when stock falls to ${fmt(out.reorderPoint, 1)} units.`] : [])],
      tables: [{ title: 'Results', headers: ['Measure', 'Value'], rows: [['Best quantity', r4(out.Q)], ['Orders or runs per year', r4(out.orders)], ['Days between orders', r4(out.cycleDays)], ['Highest stock level', r4(out.maxInventory)], ['Ordering or set-up cost', r4(out.orderingCost)], ['Holding cost', r4(out.holdingCost)], ['Total cost', r4(out.total)], ['Reorder point', r4(out.reorderPoint)]] }],
    };
  },
};

// ── MeePath ─────────────────────────────────────────────────────────────

const path: LabModule = {
  id: 'path', name: 'MeePath', classic: 'Project management (CPM and PERT)', group: 'quant',
  blurb: 'The critical path, the slack in every task, and the chance of finishing by a date.',
  words: 'project management cpm pert critical path slack float earliest latest start finish activity network schedule',
  inputs: [
    { kind: 'grid', key: 'acts', label: 'Activities', rowLabel: 'Activity', rowNoun: 'activity', fixedCols: ['Comes after', 'Optimistic', 'Most likely', 'Pessimistic'], textCols: ['Comes after'], hint: 'List the activities each one follows, separated by commas. Leave optimistic and pessimistic blank to use one time (CPM).' },
    { kind: 'number', key: 'finishBy', label: 'Chance of finishing by (optional)' },
  ],
  example: () => ({ acts: mk(['Comes after', 'Optimistic', 'Most likely', 'Pessimistic'], [['A', '', 2, 3, 4], ['B', '', 1, 2, 3], ['C', 'A', 3, 4, 8], ['D', 'A', 2, 4, 6], ['E', 'B', 1, 4, 7], ['F', 'C, D', 2, 3, 4], ['G', 'E, F', 1, 2, 3]], { labels: true }), finishBy: '14' }),
  run: v => {
    const g = grid(v, 'acts');
    const names = rowNames(g, 'Activity');
    const acts = liveRows(g).map((r, i) => {
      const m = need(r.cells[2], `the most likely time of ${names[i]}`);
      const a = maybe(r.cells[1], `the optimistic time of ${names[i]}`), b = maybe(r.cells[3], `the pessimistic time of ${names[i]}`);
      return { id: names[i], preds: listOf(r.cells[0] ?? ''), m, ...(a !== undefined && b !== undefined ? { a, b } : {}) };
    });
    const out = project(acts, maybe(str(v, 'finishBy'), 'the finish date'));
    return {
      headline: `The project takes ${fmt(out.duration)}. Critical path: ${out.criticalPath.join(' → ')}.`,
      notes: [
        ...(out.variance > 0 ? [`Spread of the finish time: ${fmt(out.sd)} (variance ${fmt(out.variance)}).`] : []),
        ...(out.chance ? [`Chance of finishing by ${fmt(out.chance.by)}: ${pct(out.chance.p)}.`] : []),
        'Activities with no slack are critical: any delay to them delays the whole project.',
      ],
      tables: [{ title: 'Schedule', headers: ['Activity', 'Time', 'Variance', 'Earliest start', 'Earliest finish', 'Latest start', 'Latest finish', 'Slack', 'Critical'], rows: out.activities.map(a => [a.id, r4(a.time), r4(a.variance), r4(a.ES), r4(a.EF), r4(a.LS), r4(a.LF), r4(a.slack), a.critical ? 'yes' : '']) }],
      chart: { kind: 'bar', title: 'Slack by activity', labels: out.activities.map(a => a.id), series: [{ name: 'Slack', values: out.activities.map(a => a.slack) }] },
    };
  },
};

// ── MeeDecide ───────────────────────────────────────────────────────────

const decide: LabModule = {
  id: 'decide', name: 'MeeDecide', classic: 'Decision analysis', group: 'quant',
  blurb: 'Compare choices under uncertainty: optimist, pessimist, regret and expected value, with the value of perfect information.',
  words: 'decision analysis decision table maximax maximin hurwicz laplace equally likely minimax regret expected monetary value emv evpi uncertainty risk',
  inputs: [
    { kind: 'select', key: 'kind', label: 'The table holds', options: [{ value: 'profit', label: 'Profits (bigger is better)' }, { value: 'cost', label: 'Costs (smaller is better)' }] },
    { kind: 'number', key: 'alpha', label: 'Hurwicz optimism (0 to 1)' },
    { kind: 'grid', key: 'table', label: 'Payoffs', rowLabel: 'Choice', rowNoun: 'choice', colNoun: 'outcome', bottom: 'Probability', hint: 'Leave the probabilities blank if they are not known.' },
  ],
  example: () => ({ kind: 'profit', alpha: '0.6', table: mk(['Strong market', 'Fair market', 'Weak market'], [['Large plant', 200000, 60000, -150000], ['Small plant', 110000, 45000, -20000], ['Do nothing', 0, 0, 0]], { labels: true, bottom: ['0.3', '0.5', '0.2'] }) }),
  run: v => {
    const g = grid(v, 'table');
    const names = rowNames(g, 'Choice'), m = matrix(g, 'the payoffs');
    const probs = g.bottom && g.bottom.some(p => !isBlank(p)) ? g.cols.map((c, j) => need(g.bottom![j], `the probability of ${c}`)) : null;
    const alpha = maybe(str(v, 'alpha'), 'the Hurwicz optimism') ?? 0.5;
    const cost = str(v, 'kind') === 'cost';
    const out = decisionTable(names, m, probs, alpha, cost);
    const ch = out.choice;
    return {
      headline: ch.emv ? `Best by expected value: ${ch.emv} (${fmt(out.rows.find(r => r.name === ch.emv)!.emv!)}). Perfect information would be worth ${fmt(out.evpi!)}.` : `Optimist picks ${ch.maximax}; pessimist picks ${ch.maximin}; least regret: ${ch.regret}.`,
      notes: [`Optimist (${cost ? 'minimin' : 'maximax'}): ${ch.maximax}.`, `Pessimist (${cost ? 'minimax' : 'maximin'}): ${ch.maximin}.`, `Hurwicz at ${alpha}: ${ch.hurwicz}.`, `Equally likely: ${ch.equal}.`, `Least regret (minimax regret): ${ch.regret}.`, ...(out.evwpi !== null ? [`Expected value with perfect information: ${fmt(out.evwpi)}.`] : [])],
      tables: [
        { title: 'Each choice', headers: ['Choice', 'Best case', 'Worst case', `Hurwicz (${alpha})`, 'Average', 'Biggest regret', ...(probs ? ['Expected value'] : [])], rows: out.rows.map(r => [r.name, r.best, r.worst, r4(r.hurwicz), r4(r.average), r4(r.maxRegret), ...(probs ? [r4(r.emv!)] : [])]) },
        { title: 'Regret (opportunity loss)', headers: ['Choice', ...g.cols], rows: out.regret.map((r, i) => [names[i], ...r.map(r4)]) },
      ],
    };
  },
};

// ── MeeChain ────────────────────────────────────────────────────────────

const chain: LabModule = {
  id: 'chain', name: 'MeeChain', classic: 'Markov analysis', group: 'quant',
  blurb: 'Where customers, machines or accounts will be after n periods, and where they settle in the long run.',
  words: 'markov chain transition matrix steady state equilibrium market share brand switching absorbing states fundamental matrix',
  inputs: [
    { kind: 'grid', key: 'P', label: 'Chance of moving from each state (row) to each state (column)', rowLabel: 'From', rowNoun: 'state', square: true, bottom: 'Share now', hint: 'Each row must add up to 1. A state that keeps everything (1 on its own column) is absorbing.' },
    { kind: 'number', key: 'steps', label: 'Periods ahead' },
  ],
  example: () => ({ steps: '3', P: mk(['Brand A', 'Brand B', 'Brand C'], [['Brand A', 0.8, 0.1, 0.1], ['Brand B', 0.1, 0.7, 0.2], ['Brand C', 0.15, 0.15, 0.7]], { labels: true, bottom: [0.4, 0.35, 0.25] }) }),
  run: v => {
    const g = grid(v, 'P');
    const names = rowNames(g, 'State');
    const P = matrix(g, 'the transition table');
    if (P.length !== g.cols.length) throw new LabError('The table needs one row and one column per state.');
    const start = g.bottom && g.bottom.some(s => !isBlank(s)) ? g.cols.map((c, j) => need(g.bottom![j], `the share now in ${c}`)) : names.map((_, i) => (i === 0 ? 1 : 0));
    const steps = Math.round(maybe(str(v, 'steps'), 'the number of periods') ?? 3);
    const out = markov(P, start, steps);
    const tables = [{ title: 'Share after each period', headers: ['Period', ...names], rows: out.steps.map((s, i) => [i, ...s.map(r4)]) }];
    if (out.steady) tables.push({ title: 'Long run (steady state)', headers: ['', ...names], rows: [['Share', ...out.steady.map(r4)]] });
    if (out.absorb) {
      const ab = out.absorbing.map(i => names[i]), tr = out.absorb.transient.map(i => names[i]);
      tables.push({ title: 'Where each state ends up', headers: ['From', ...ab, 'Periods until absorbed'], rows: out.absorb.B.map((r, i) => [tr[i], ...r.map(r4), r4(out.absorb!.stepsToAbsorb[i])]) });
    }
    const last = out.steps[out.steps.length - 1];
    return {
      headline: out.steady ? `In the long run: ${names.map((n, i) => `${n} ${pct(out.steady![i])}`).join(', ')}.` : out.absorb ? `Absorbing states: ${out.absorbing.map(i => names[i]).join(', ')}. Everything ends up there.` : `After ${steps} periods: ${names.map((n, i) => `${n} ${pct(last[i])}`).join(', ')}.`,
      notes: [`After ${steps} period${steps === 1 ? '' : 's'}: ${names.map((n, i) => `${n} ${pct(last[i])}`).join(', ')}.`],
      tables,
      chart: { kind: 'line', title: 'Share over time', labels: out.steps.map((_, i) => String(i)), series: names.map((n, j) => ({ name: n, values: out.steps.map(s => s[j]) })) },
    };
  },
};

// ── MeeDuel ─────────────────────────────────────────────────────────────

const duel: LabModule = {
  id: 'duel', name: 'MeeDuel', classic: 'Game theory', group: 'quant',
  blurb: 'Two competitors, one gains what the other loses: the best strategy for each and the value of the game.',
  words: 'game theory zero sum two person saddle point mixed strategy minimax competitor pricing strategy',
  inputs: [{ kind: 'grid', key: 'A', label: 'What you win for each pair of moves', rowLabel: 'Your move', rowNoun: 'move', colNoun: 'their move' }],
  example: () => ({ A: mk(['They cut price', 'They advertise', 'They wait'], [['We cut price', 2, -3, 4], ['We advertise', -1, 3, -2], ['We wait', -4, -1, 1]], { labels: true }) }),
  run: v => {
    const g = grid(v, 'A');
    const names = rowNames(g, 'Move'), A = matrix(g, 'the payoffs');
    const out = zeroSumGame(A);
    return {
      headline: out.saddle ? `Saddle point: you play ${names[out.saddle.row]}, they play ${g.cols[out.saddle.col]}. Value of the game: ${fmt(out.value)}.` : `No saddle point, so both sides should mix their moves. Value of the game: ${fmt(out.value)}.`,
      notes: [`Your guaranteed floor (maximin) is ${fmt(out.lowerValue)}; their ceiling (minimax) is ${fmt(out.upperValue)}.`, 'A positive value favours you; a negative value favours them.'],
      tables: [
        { title: 'Your best mix', headers: ['Your move', 'Play this share of the time'], rows: names.map((n, i) => [n, r4(out.rowMix[i])]) },
        { title: 'Their best mix', headers: ['Their move', 'Share of the time'], rows: g.cols.map((n, j) => [n, r4(out.colMix[j])]) },
      ],
    };
  },
};

// ── MeeNet ──────────────────────────────────────────────────────────────

const net: LabModule = {
  id: 'net', name: 'MeeNet', classic: 'Network models', group: 'quant',
  blurb: 'Shortest route between two places, the cheapest way to connect every site, and the most a network can carry.',
  words: 'network shortest path route dijkstra minimal minimum spanning tree kruskal maximal maximum flow capacity pipeline cable',
  inputs: [
    { kind: 'select', key: 'problem', label: 'Question', options: [{ value: 'shortest', label: 'Shortest route' }, { value: 'tree', label: 'Connect every point cheaply (spanning tree)' }, { value: 'flow', label: 'Most that can flow (maximum flow)' }] },
    { kind: 'text', key: 'from', label: 'Start', showIf: is('problem', 'shortest', 'flow') },
    { kind: 'text', key: 'to', label: 'End', showIf: is('problem', 'shortest', 'flow') },
    { kind: 'select', key: 'oneWay', label: 'Links are', options: [{ value: 'no', label: 'Two-way' }, { value: 'yes', label: 'One-way (from → to)' }], showIf: is('problem', 'shortest') },
    { kind: 'grid', key: 'edges', label: 'Links', rowNoun: 'link', fixedCols: ['From', 'To', 'Distance, cost or capacity'], textCols: ['From', 'To'] },
  ],
  example: () => ({ problem: 'shortest', from: 'Depot', to: 'F', oneWay: 'no', edges: mk(['From', 'To', 'Distance, cost or capacity'], [['Depot', 'B', 4], ['Depot', 'C', 2], ['B', 'C', 1], ['B', 'D', 5], ['C', 'D', 8], ['C', 'E', 10], ['D', 'E', 2], ['D', 'F', 6], ['E', 'F', 2]]) }),
  run: v => {
    const g = grid(v, 'edges');
    const edges = liveRows(g).map((r, i) => {
      const from = (r.cells[0] ?? '').trim(), to = (r.cells[1] ?? '').trim();
      if (!from || !to) throw new LabError(`Link ${i + 1} needs both ends.`);
      return { from, to, w: need(r.cells[2], `the value of link ${from} → ${to}`) };
    });
    const problem = str(v, 'problem') || 'shortest';
    if (problem === 'tree') {
      const out = spanningTree(edges);
      return {
        headline: `Connect every point for a total of ${fmt(out.total)} using ${out.edges.length} links.`,
        notes: out.connected ? [] : ['Some points cannot be reached from the others, so this joins each separate group on its own.'],
        tables: [{ title: 'Links to build', headers: ['From', 'To', 'Value'], rows: out.edges.map(e => [e.from, e.to, e.w]) }],
      };
    }
    const from = str(v, 'from').trim(), to = str(v, 'to').trim();
    if (!from) throw new LabError('Fill in the start.');
    if (problem === 'flow') {
      if (!to) throw new LabError('Fill in the end.');
      const out = maxFlow(edges, from, to);
      return {
        headline: `At most ${fmt(out.value)} can flow from ${from} to ${to}.`,
        notes: [`The bottleneck links (minimum cut): ${out.cut.join(', ') || 'none'}. Adding capacity anywhere else will not raise the flow.`],
        tables: [{ title: 'Flow on each link', headers: ['From', 'To', 'Capacity', 'Flow', 'Spare'], rows: out.flows.map(e => [e.from, e.to, e.w, e.flow, r4(e.w - e.flow)]) }],
      };
    }
    const out = shortestPath(edges, from, to || undefined, str(v, 'oneWay') === 'yes');
    return {
      headline: to ? (out.length === null ? `There is no route from ${from} to ${to}.` : `Shortest route from ${from} to ${to}: ${out.path.join(' → ')} (${fmt(out.length)}).`) : `Shortest distances from ${from} to every point.`,
      notes: [],
      tables: [{ title: `Shortest distance from ${from}`, headers: ['To', 'Distance', 'Arrive from'], rows: out.table.map(t => [t.node, Number.isFinite(t.dist) ? t.dist : 'unreachable', t.via]) }],
    };
  },
};

// ── MeeTrend ────────────────────────────────────────────────────────────

const trend: LabModule = {
  id: 'trend', name: 'MeeTrend', classic: 'Forecasting', group: 'quant',
  blurb: 'Forecast next period with moving averages, smoothing or a trend line, and see how accurate each method has been.',
  words: 'forecasting forecast moving average weighted exponential smoothing alpha beta trend adjusted holt trend line regression mad mse mape tracking signal demand',
  inputs: [
    { kind: 'select', key: 'method', label: 'Method', options: [{ value: 'moving', label: 'Moving average' }, { value: 'weighted', label: 'Weighted moving average' }, { value: 'smoothing', label: 'Exponential smoothing' }, { value: 'trendSmoothing', label: 'Smoothing with trend' }, { value: 'trendLine', label: 'Trend line' }, { value: 'naive', label: 'Last period (naive)' }] },
    { kind: 'number', key: 'n', label: 'Periods in the average', showIf: is('method', 'moving') },
    { kind: 'text', key: 'weights', label: 'Weights, newest first (e.g. 3, 2, 1)', showIf: is('method', 'weighted') },
    { kind: 'number', key: 'alpha', label: 'Smoothing (alpha, 0 to 1)', showIf: is('method', 'smoothing', 'trendSmoothing') },
    { kind: 'number', key: 'beta', label: 'Trend smoothing (beta, 0 to 1)', showIf: is('method', 'trendSmoothing') },
    { kind: 'grid', key: 'data', label: 'History', rowNoun: 'period', fixedCols: ['Period', 'Actual'], textCols: ['Period'], fromSheet: true },
  ],
  example: () => ({ method: 'smoothing', n: '3', weights: '3, 2, 1', alpha: '0.3', beta: '0.2', data: mk(['Period', 'Actual'], [['Jan', 420], ['Feb', 445], ['Mar', 430], ['Apr', 470], ['May', 490], ['Jun', 480], ['Jul', 515], ['Aug', 530]]) }),
  run: v => {
    const g = grid(v, 'data');
    const rows = liveRows(g).filter(r => !isBlank(r.cells[1]));
    const labels = rows.map((r, i) => (r.cells[0] ?? '').trim() || String(i + 1));
    const y = rows.map((r, i) => need(r.cells[1], `the actual for ${labels[i]}`));
    const method = (str(v, 'method') || 'moving') as ForecastMethod;
    const out = forecastSeries(y, method, { n: maybe(str(v, 'n'), 'the number of periods'), weights: str(v, 'weights').split(/[,;\s]+/).filter(Boolean).map(toNumber), alpha: maybe(str(v, 'alpha'), 'alpha'), beta: maybe(str(v, 'beta'), 'beta') });
    return {
      headline: `Forecast for the next period: ${fmt(out.next, 2)}.`,
      notes: [`Average error (MAD) ${fmt(out.error.mad, 2)}; average % error (MAPE) ${fmt(out.error.mape, 1)}%.`, `Tracking signal ${fmt(out.error.trackingSignal, 2)}${Math.abs(out.error.trackingSignal) > 4 ? ': the forecast is consistently off in one direction.' : '.'}`, ...(out.slope !== undefined ? [`Trend line: ${fmt(out.intercept!, 2)} + ${fmt(out.slope, 2)} × period.`] : [])],
      tables: [
        { title: 'Forecast', headers: ['Period', 'Actual', 'Forecast', 'Error', 'Absolute error'], rows: [...y.map((a, i) => [labels[i], a, out.forecast[i] === null ? null : r4(out.forecast[i]!), out.forecast[i] === null ? null : r4(a - out.forecast[i]!), out.forecast[i] === null ? null : r4(Math.abs(a - out.forecast[i]!))] as LabCell[]), ['Next', null, r4(out.next), null, null]] },
        { title: 'Accuracy', headers: ['Measure', 'Value'], rows: [['MAD (mean absolute deviation)', r4(out.error.mad)], ['MSE (mean squared error)', r4(out.error.mse)], ['MAPE (mean absolute % error)', r4(out.error.mape)], ['Bias (sum of errors)', r4(out.error.bias)], ['Tracking signal', r4(out.error.trackingSignal)]] },
      ],
      chart: { kind: 'line', title: 'Actual and forecast', labels: [...labels, 'Next'], series: [{ name: 'Actual', values: [...y, null] }, { name: 'Forecast', values: [...out.forecast, out.next], dashed: true }] },
    };
  },
};

// ── MeeLearn ────────────────────────────────────────────────────────────

const learn: LabModule = {
  id: 'learn', name: 'MeeLearn', classic: 'Learning curves', group: 'quant',
  blurb: 'How much faster each unit gets as a team repeats the work.',
  words: 'learning curve experience curve learning rate unit time cumulative average labour hours',
  inputs: [
    { kind: 'number', key: 'first', label: 'Time for the first unit' },
    { kind: 'number', key: 'rate', label: 'Learning rate (%)', hint: '80% means each doubling of output takes 80% of the time per unit.' },
    { kind: 'number', key: 'units', label: 'Units' },
  ],
  example: () => ({ first: '100', rate: '80', units: '16' }),
  run: v => {
    const out = learningCurve(need(str(v, 'first'), 'the first unit time'), need(str(v, 'rate'), 'the learning rate'), need(str(v, 'units'), 'the number of units'));
    const last = out.rows[out.rows.length - 1];
    return {
      headline: `Unit ${last.unit} takes ${fmt(last.time, 2)}; all ${last.unit} units take ${fmt(last.total, 2)} in total.`,
      notes: [`Learning exponent b = ${fmt(out.b)}. Time for unit n = first unit × n^b.`],
      tables: [{ title: 'Time per unit', headers: ['Unit', 'Time for this unit', 'Total so far', 'Average per unit'], rows: out.rows.slice(0, 2000).map(r => [r.unit, r4(r.time), r4(r.total), r4(r.average)]) }],
      chart: { kind: 'line', title: 'Time per unit', labels: out.rows.slice(0, 200).map(r => String(r.unit)), series: [{ name: 'Time for this unit', values: out.rows.slice(0, 200).map(r => r.time) }] },
    };
  },
};

// ── MeeQuality ──────────────────────────────────────────────────────────

const quality: LabModule = {
  id: 'quality', name: 'MeeQuality', classic: 'Statistical quality control', group: 'quant',
  blurb: 'Control limits for averages, ranges, defect rates and defect counts, with the samples that fall outside them.',
  words: 'quality control spc statistical process control chart x bar r chart p chart c chart ucl lcl control limits defects six sigma',
  inputs: [
    { kind: 'select', key: 'chart', label: 'Chart', options: [{ value: 'xbar', label: 'Averages and ranges (x-bar and R)' }, { value: 'p', label: 'Share defective (p chart)' }, { value: 'c', label: 'Defects per unit (c chart)' }] },
    { kind: 'number', key: 'n', label: 'Items checked per sample', showIf: is('chart', 'p') },
    { kind: 'number', key: 'z', label: 'Limits at how many standard deviations', showIf: is('chart', 'p', 'c') },
    { kind: 'grid', key: 'xs', label: 'Measurements', rowLabel: 'Sample', rowNoun: 'sample', colNoun: 'measurement', showIf: is('chart', 'xbar'), fromSheet: true },
    { kind: 'grid', key: 'counts', label: 'Counts', rowLabel: 'Sample', rowNoun: 'sample', fixedCols: ['Count'], showIf: is('chart', 'p', 'c'), fromSheet: true },
  ],
  example: () => ({
    chart: 'xbar', n: '100', z: '3',
    xs: mk(['1', '2', '3', '4'], [['S1', 10.2, 9.9, 10.1, 10.0], ['S2', 10.1, 10.3, 9.8, 10.0], ['S3', 9.7, 10.0, 10.2, 9.9], ['S4', 10.4, 10.6, 10.5, 10.3], ['S5', 10.0, 9.9, 10.1, 10.2], ['S6', 9.8, 10.1, 10.0, 9.9]], { labels: true }),
    counts: mk(['Count'], [['Day 1', 4], ['Day 2', 6], ['Day 3', 3], ['Day 4', 12], ['Day 5', 5], ['Day 6', 4], ['Day 7', 7]], { labels: true }),
  }),
  run: v => {
    const kind = str(v, 'chart') || 'xbar';
    const lineChart = (title: string, labels: string[], l: { center: number; lcl: number; ucl: number; points: number[] }) => ({ kind: 'line' as const, title, labels, series: [{ name: 'Sample', values: l.points }, { name: 'Upper limit', values: labels.map(() => l.ucl), dashed: true, color: '#dc2626' }, { name: 'Centre', values: labels.map(() => l.center), dashed: true, color: '#64748b' }, { name: 'Lower limit', values: labels.map(() => l.lcl), dashed: true, color: '#dc2626' }] });
    if (kind === 'xbar') {
      const g = grid(v, 'xs');
      const names = rowNames(g, 'Sample');
      const out = xbarR(liveRows(g).map((r, i) => r.cells.slice(0, g.cols.length).filter(c => !isBlank(c)).map(c => need(c, `a measurement in ${names[i]}`))));
      const outs = [...new Set([...out.xbar.out, ...out.range.out])].map(i => names[i]);
      return {
        headline: outs.length ? `Out of control: ${outs.join(', ')}.` : 'Every sample is within the control limits.',
        notes: [`Average chart: ${fmt(out.xbar.lcl)} to ${fmt(out.xbar.ucl)} around ${fmt(out.xbar.center)}.`, `Range chart: ${fmt(out.range.lcl)} to ${fmt(out.range.ucl)} around ${fmt(out.range.center)} (samples of ${out.n}).`],
        tables: [{ title: 'Samples', headers: ['Sample', 'Average', 'Range', 'Average in limits', 'Range in limits'], rows: names.map((n, i) => [n, r4(out.xbar.points[i]), r4(out.range.points[i]), out.xbar.out.includes(i) ? 'no' : 'yes', out.range.out.includes(i) ? 'no' : 'yes']) }],
        chart: lineChart('Sample averages', names, out.xbar),
      };
    }
    const g = grid(v, 'counts');
    const names = rowNames(g, 'Sample');
    const counts = liveRows(g).map((r, i) => need(r.cells[0], `the count for ${names[i]}`));
    const z = maybe(str(v, 'z'), 'the number of standard deviations') ?? 3;
    const out = kind === 'p' ? pChart(counts, need(str(v, 'n'), 'the sample size'), z) : cChart(counts, z);
    const outs = out.out.map(i => names[i]);
    return {
      headline: outs.length ? `Out of control: ${outs.join(', ')}.` : 'Every sample is within the control limits.',
      notes: [`Limits: ${fmt(out.lcl)} to ${fmt(out.ucl)} around ${fmt(out.center)}.`],
      tables: [{ title: 'Samples', headers: ['Sample', kind === 'p' ? 'Share defective' : 'Defects', 'In limits'], rows: names.map((n, i) => [n, r4(out.points[i]), out.out.includes(i) ? 'no' : 'yes']) }],
      chart: lineChart(kind === 'p' ? 'Share defective' : 'Defects', names, out),
    };
  },
};

// ── MeeSim ──────────────────────────────────────────────────────────────

const sim: LabModule = {
  id: 'sim', name: 'MeeSim', classic: 'Monte Carlo simulation', group: 'quant',
  blurb: 'Draw thousands of random outcomes from a probability table and compare the simulated average with the expected one.',
  words: 'simulation monte carlo random numbers probability distribution trials expected value risk',
  inputs: [
    { kind: 'grid', key: 'dist', label: 'Outcomes', rowNoun: 'outcome', fixedCols: ['Outcome', 'Probability'] },
    { kind: 'number', key: 'trials', label: 'Trials' },
    { kind: 'number', key: 'seed', label: 'Seed (the same seed repeats the same draws)' },
  ],
  example: () => ({ dist: mk(['Outcome', 'Probability'], [[0, 0.1], [1, 0.25], [2, 0.35], [3, 0.2], [4, 0.1]]), trials: '1000', seed: '7' }),
  run: v => {
    const g = grid(v, 'dist');
    const rows = liveRows(g);
    const values = rows.map((r, i) => need(r.cells[0], `outcome ${i + 1}`)), probs = rows.map((r, i) => need(r.cells[1], `the probability of outcome ${i + 1}`));
    const out = monteCarlo(values, probs, need(str(v, 'trials'), 'the number of trials'), maybe(str(v, 'seed'), 'the seed') ?? 1);
    const n = out.counts.reduce((a, b) => a + b, 0);
    return {
      headline: `Simulated average ${fmt(out.average)} over ${n.toLocaleString('en-US')} trials; expected value ${fmt(out.expected)}.`,
      notes: ['More trials bring the simulated average closer to the expected value.'],
      tables: [
        { title: 'Outcomes', headers: ['Outcome', 'Probability', 'Random numbers from', 'to (below)', 'Times drawn', 'Share drawn'], rows: values.map((x, i) => [x, probs[i], out.ranges[i].from, out.ranges[i].to, out.counts[i], r4(out.counts[i] / n)]) },
        { title: 'First draws', headers: ['Trial', 'Outcome'], rows: out.draws.slice(0, 100).map((d, i) => [i + 1, d]) },
      ],
      chart: { kind: 'bar', title: 'Probability and share drawn', labels: values.map(String), series: [{ name: 'Probability', values: probs }, { name: 'Share drawn', values: out.counts.map(c => c / n) }] },
    };
  },
};

// ── MeeSite ─────────────────────────────────────────────────────────────

const site: LabModule = {
  id: 'site', name: 'MeeSite', classic: 'Location analysis', group: 'quant',
  blurb: 'Where to put a warehouse or plant: the weighted centre of your customers, or a scored comparison of sites.',
  words: 'location analysis centre center of gravity factor rating weighted score site selection warehouse plant facility',
  inputs: [
    { kind: 'select', key: 'method', label: 'Method', options: [{ value: 'cog', label: 'Centre of gravity' }, { value: 'factor', label: 'Weighted factor rating' }] },
    { kind: 'grid', key: 'points', label: 'Places served', rowLabel: 'Place', rowNoun: 'place', fixedCols: ['x', 'y', 'Volume'], showIf: is('method', 'cog') },
    { kind: 'grid', key: 'factors', label: 'Scores', rowLabel: 'Factor', rowNoun: 'factor', colNoun: 'site', extraCols: ['Weight'], showIf: is('method', 'factor') },
  ],
  example: () => ({
    method: 'cog',
    points: mk(['x', 'y', 'Volume'], [['Store 1', 30, 120, 2000], ['Store 2', 90, 110, 1000], ['Store 3', 130, 130, 1000], ['Store 4', 60, 40, 2000]], { labels: true }),
    factors: mk(['Site A', 'Site B', 'Site C'], [['Labour cost', 70, 60, 85, 0.3], ['Transport', 80, 90, 65, 0.25], ['Market access', 90, 70, 75, 0.25], ['Taxes', 60, 80, 70, 0.2]], { labels: true }),
  }),
  run: v => {
    if ((str(v, 'method') || 'cog') === 'cog') {
      const g = grid(v, 'points');
      const names = rowNames(g, 'Place');
      const pts = liveRows(g).map((r, i) => ({ name: names[i], x: need(r.cells[0], `x for ${names[i]}`), y: need(r.cells[1], `y for ${names[i]}`), weight: need(r.cells[2], `the volume for ${names[i]}`) }));
      const out = centreOfGravity(pts);
      return { headline: `Best spot: x = ${fmt(out.x, 2)}, y = ${fmt(out.y, 2)}.`, notes: ['The centre of gravity weighs each place by its volume. Check the nearest practical site to this point.'], tables: [{ title: 'Places', headers: ['Place', 'x', 'y', 'Volume', 'Distance to the best spot'], rows: pts.map(p => [p.name, p.x, p.y, p.weight, r4(Math.hypot(p.x - out.x, p.y - out.y))]) }] };
    }
    const g = grid(v, 'factors');
    const names = rowNames(g, 'Factor'), k = g.cols.length;
    const weights = liveRows(g).map((r, i) => need(r.cells[k], `the weight of ${names[i]}`));
    const out = factorRating(weights, matrix(g, 'the scores'), g.cols);
    return { headline: `Best site: ${out.best} (score ${fmt(Math.max(...out.totals), 2)}).`, notes: [Math.abs(weights.reduce((a, b) => a + b, 0) - 1) > 1e-6 ? 'The weights do not add up to 1, so scores are on a different scale; the ranking still holds.' : ''].filter(Boolean), tables: [{ title: 'Weighted scores', headers: ['Site', 'Weighted score'], rows: g.cols.map((s, j) => [s, out.totals[j]]) }] };
  },
};

// ── MeeUptime ───────────────────────────────────────────────────────────

const uptime: LabModule = {
  id: 'uptime', name: 'MeeUptime', classic: 'Reliability', group: 'quant',
  blurb: 'How reliable a system is when parts run one after another, with back-ups side by side.',
  words: 'reliability series parallel backup redundancy system failure probability uptime availability',
  inputs: [{ kind: 'grid', key: 'stages', label: 'Reliability of each part', rowLabel: 'Stage', rowNoun: 'stage', colNoun: 'part', hint: 'Stages run in series. Parts in one stage are back-ups of each other (parallel). Leave unused cells blank.' }],
  example: () => ({ stages: mk(['Main part', 'Back-up'], [['Power', 0.95, 0.9], ['Controller', 0.99, ''], ['Pump', 0.9, 0.9]], { labels: true }) }),
  run: v => {
    const g = grid(v, 'stages');
    const names = rowNames(g, 'Stage');
    const stages = liveRows(g).map((r, i) => r.cells.slice(0, g.cols.length).filter(c => !isBlank(c)).map(c => need(c, `a reliability in ${names[i]}`)));
    const out = reliability(stages);
    return { headline: `The system works ${pct(out.system, 2)} of the time.`, notes: [`Weakest stage: ${names[out.stages.indexOf(Math.min(...out.stages))]}. A back-up there helps most.`], tables: [{ title: 'Stages', headers: ['Stage', 'Parts', 'Stage reliability'], rows: names.map((n, i) => [n, stages[i].length, r4(out.stages[i])]) }] };
  },
};

// ── MeeLine ─────────────────────────────────────────────────────────────

const line: LabModule = {
  id: 'line', name: 'MeeLine', classic: 'Assembly line balancing', group: 'quant',
  blurb: 'Group tasks into work stations so the line meets demand with the least idle time.',
  words: 'assembly line balancing work stations cycle time efficiency idle time precedence longest task',
  inputs: [
    { kind: 'number', key: 'available', label: 'Production time per day (same unit as task times)' },
    { kind: 'number', key: 'demand', label: 'Units needed per day' },
    { kind: 'select', key: 'rule', label: 'Pick tasks by', options: [{ value: 'longest', label: 'Longest task first' }, { value: 'mostFollowers', label: 'Most tasks following' }, { value: 'positionalWeight', label: 'Ranked positional weight' }] },
    { kind: 'grid', key: 'tasks', label: 'Tasks', rowLabel: 'Task', rowNoun: 'task', fixedCols: ['Time', 'Comes after'], textCols: ['Comes after'] },
  ],
  example: () => ({ available: '480', demand: '40', rule: 'longest', tasks: mk(['Time', 'Comes after'], [['A', 10, ''], ['B', 11, 'A'], ['C', 5, 'B'], ['D', 4, 'B'], ['E', 12, 'A'], ['F', 3, 'C, D'], ['G', 7, 'F'], ['H', 11, 'E'], ['I', 3, 'G, H']], { labels: true }) }),
  run: v => {
    const g = grid(v, 'tasks');
    const names = rowNames(g, 'Task');
    const tasks = liveRows(g).map((r, i) => ({ id: names[i], time: need(r.cells[0], `the time of ${names[i]}`), preds: listOf(r.cells[1] ?? '') }));
    const cycle = need(str(v, 'available'), 'the production time') / need(str(v, 'demand'), 'the units needed');
    const out = lineBalance(tasks, cycle, (str(v, 'rule') || 'longest') as BalanceRule);
    return {
      headline: `${out.stations.length} stations at a cycle time of ${fmt(out.cycle, 2)}; efficiency ${pct(out.efficiency)}.`,
      notes: [`The fewest stations possible in theory: ${out.minStations}.`, `Idle time per cycle: ${fmt(out.idle, 2)}.`],
      tables: [{ title: 'Stations', headers: ['Station', 'Tasks', 'Time used', 'Idle'], rows: out.stations.map((s, i) => [i + 1, s.tasks.join(', '), s.time, s.idle]) }],
    };
  },
};

// ── MeeSequence ─────────────────────────────────────────────────────────

const RULES: { value: SeqRule; label: string }[] = [{ value: 'FCFS', label: 'First come, first served' }, { value: 'SPT', label: 'Shortest job first' }, { value: 'LPT', label: 'Longest job first' }, { value: 'EDD', label: 'Earliest due date' }, { value: 'CR', label: 'Critical ratio' }];
const sequence: LabModule = {
  id: 'sequence', name: 'MeeSequence', classic: 'Job sequencing and scheduling', group: 'quant',
  blurb: 'Which order to run jobs in: compare priority rules, or use the two-machine rule for the shortest total time.',
  words: 'job shop sequencing scheduling priority rules fcfs spt lpt edd critical ratio johnson rule two machines makespan lateness flow time',
  inputs: [
    { kind: 'select', key: 'rule', label: 'Rule', options: [{ value: 'compare', label: 'Compare every rule' }, ...RULES, { value: 'johnson', label: 'Two machines in a row (Johnson)' }] },
    { kind: 'grid', key: 'jobs', label: 'Jobs', rowLabel: 'Job', rowNoun: 'job', fixedCols: ['Time', 'Due'], showIf: v => str(v, 'rule') !== 'johnson' },
    { kind: 'grid', key: 'two', label: 'Jobs', rowLabel: 'Job', rowNoun: 'job', fixedCols: ['Machine 1', 'Machine 2'], showIf: is('rule', 'johnson') },
  ],
  example: () => ({ rule: 'compare', jobs: mk(['Time', 'Due'], [['A', 6, 8], ['B', 2, 6], ['C', 8, 18], ['D', 3, 15], ['E', 9, 23]], { labels: true }), two: mk(['Machine 1', 'Machine 2'], [['A', 5, 2], ['B', 3, 6], ['C', 8, 4], ['D', 10, 7], ['E', 7, 12]], { labels: true }) }),
  run: v => {
    const rule = str(v, 'rule') || 'compare';
    if (rule === 'johnson') {
      const g = grid(v, 'two');
      const names = rowNames(g, 'Job');
      const out = johnson(liveRows(g).map((r, i) => ({ name: names[i], t1: need(r.cells[0], `machine 1 time for ${names[i]}`), t2: need(r.cells[1], `machine 2 time for ${names[i]}`) })));
      return { headline: `Run ${out.order.join(' → ')}; everything is done at ${fmt(out.makespan)}.`, notes: ["Johnson's rule: jobs quicker on machine 1 go first (shortest first), the rest go last (shortest machine 2 time last)."], tables: [{ title: 'Timeline', headers: ['Job', 'Machine 1 start', 'Machine 1 end', 'Machine 2 start', 'Machine 2 end'], rows: out.timeline.map(t => [t.name, t.s1, t.e1, t.s2, t.e2]) }] };
    }
    const g = grid(v, 'jobs');
    const names = rowNames(g, 'Job');
    const jobs = liveRows(g).map((r, i) => ({ name: names[i], time: need(r.cells[0], `the time of ${names[i]}`), due: need(r.cells[1], `the due date of ${names[i]}`) }));
    if (rule === 'compare') {
      const all = RULES.map(r => ({ r, out: sequenceJobs(jobs, r.value) }));
      const best = all.reduce((a, b) => (b.out.avgLate < a.out.avgLate || (b.out.avgLate === a.out.avgLate && b.out.avgFlow < a.out.avgFlow) ? b : a));
      return { headline: `Least average lateness: ${best.r.label} (${fmt(best.out.avgLate, 2)}).`, notes: ['Shortest job first always gives the lowest average completion time.'], tables: [{ title: 'Rules compared', headers: ['Rule', 'Order', 'Average completion time', 'Utilisation', 'Average jobs in system', 'Average lateness', 'Late jobs'], rows: all.map(({ r, out }) => [r.label, out.order.map(o => o.name).join(' → '), out.avgFlow, r4(out.utilisation), r4(out.avgJobs), out.avgLate, out.lateJobs]) }] };
    }
    const out = sequenceJobs(jobs, rule as SeqRule);
    return { headline: `Order: ${out.order.map(o => o.name).join(' → ')}. Average completion ${fmt(out.avgFlow, 2)}, average lateness ${fmt(out.avgLate, 2)}.`, notes: [`Utilisation ${pct(out.utilisation)}; ${out.lateJobs} late job${out.lateJobs === 1 ? '' : 's'}.`], tables: [{ title: 'Sequence', headers: ['Job', 'Time', 'Done at', 'Due', 'Late by'], rows: out.order.map(o => [o.name, o.time, o.flow, o.due, o.late]) }] };
  },
};

export const QUANT_MODULES: LabModule[] = [optima, route, match, queueMod, stock, path, decide, chain, duel, net, trend, learn, quality, sim, site, uptime, line, sequence];
export type { LabResult };
