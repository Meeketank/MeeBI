// MeeBI plug-ins: a JavaScript file that adds worksheet functions, MeeLabs models and report
// visuals. A plug-in calls meebi.plugin({...}) once with what it adds. It runs on the page with the
// same access as a macro, so installing one asks first, like trusting a workbook's code.

import { addLab, removeLab } from './labs';
import { LabError } from './labs/quant';
import { grid, isBlank, liveRows, matrix, maybe, mk, need, rowNames, str, toNumber } from './labs/grid';
import type { InputSpec, LabModule, LabResult, LabValues } from './labs/types';
import { registerPluginFunction, removePluginFunction } from './formula/functions';
import { FUNCTION_HELP } from './formula/help';
import { guardLoops, GUARD } from '../macros/loopGuard';

export const PLUGIN_API_VERSION = 1;

export interface PluginFunction {
  /** the name used in a formula, such as ACME.TAX (letters, digits, dots and underscores) */
  name: string;
  description?: string;
  /** names of the arguments, shown in the formula help */
  args?: string[];
  run: (...args: unknown[]) => unknown;
}
export interface PluginLab {
  id: string; name: string; classic?: string; blurb?: string; words?: string;
  inputs: InputSpec[];
  example?: () => LabValues;
  run: (v: LabValues) => LabResult;
}
/** What a visual gets: its fields as columns, one row per category, and the size of its box. */
export interface PluginVisualData { headers: string[]; rows: (string | number | boolean | null)[][]; width: number; height: number; dark: boolean }
export interface PluginVisual {
  id: string; name: string; description?: string;
  /** draw the visual as an SVG string; it is shown in a sandbox where scripts cannot run */
  render: (data: PluginVisualData) => string;
}
/** A plain cell value as a plug-in sees it: an error comes in as its code, such as "#N/A". */
export type PluginCell = string | number | boolean | null;
/** What a command gets: the open sheet and selection, the tables, and ways to put a result somewhere. */
export interface PluginCommandContext {
  /** the name of the sheet that is open */
  sheet: string;
  /** the selected cells: their address ("B2:D9") and values, row by row */
  selection: { address: string; values: PluginCell[][] };
  /** the names of the tables in the workbook */
  tableNames: string[];
  /** one table's headers and rows (null when there is no table of that name) */
  table: (name: string) => { headers: string[]; rows: PluginCell[][] } | null;
  /** write values over the selection, starting at its top-left cell (one undo step) */
  write: (rows: PluginCell[][]) => void;
  /** put a new sheet with these headers and rows in the workbook, as a table */
  newSheet: (name: string, headers: string[], rows: PluginCell[][]) => void;
  /** open Ask with a question about the data */
  ask: (question: string) => void;
  /** show a short message */
  toast: (message: string) => void;
}
export interface PluginCommand {
  id: string; name: string; description?: string;
  /** words that find it in the command palette */
  words?: string;
  /** do the work; text it returns is shown as a message */
  run: (ctx: PluginCommandContext) => unknown;
}
export interface PluginSpec {
  name: string; version?: string; author?: string; description?: string;
  functions?: PluginFunction[]; labs?: PluginLab[]; visuals?: PluginVisual[]; commands?: PluginCommand[];
}
export interface LoadedPlugin { id: string; spec: PluginSpec }

const FN_NAME = /^[A-Z][A-Z0-9_]*(\.[A-Z0-9_]+)*$/;
const ID = /^[a-z0-9][a-z0-9-]{1,40}$/;

export class PluginError extends Error {}

/**
 * The loop guard for plug-in code. Its clock restarts each time MeeBI calls into the plug-in (a
 * formula, a model, a visual), so a loop that never ends stops after a few seconds instead of
 * freezing the page.
 */
const PLUGIN_TIME_LIMIT_MS = 5000;
const clock = { start: 0 };
const now = () => (typeof performance !== 'undefined' ? performance.now() : Date.now());
function pluginGuard() {
  let n = 0;
  const check = (() => {
    if ((++n & 1023) === 0 && now() - clock.start > PLUGIN_TIME_LIMIT_MS) throw new Error(`stopped after ${PLUGIN_TIME_LIMIT_MS / 1000} seconds (a loop that never ends?)`);
    return true;
  }) as (() => boolean) & { of: <T>(i: Iterable<T>) => Generator<T>; ofAsync: <T>(i: AsyncIterable<T> | Iterable<T>) => AsyncGenerator<T> };
  check.of = function* <T>(items: Iterable<T>) { for (const x of items) { check(); yield x; } };
  check.ofAsync = async function* <T>(items: AsyncIterable<T> | Iterable<T>) { for await (const x of items as AsyncIterable<T>) { check(); yield x; } };
  return check;
}
/** Wrap a plug-in callback so each call starts the guard's clock again. */
const timed = <A extends unknown[], R>(f: (...a: A) => R) => (...a: A): R => { clock.start = now(); return f(...a); };

/** Helpers a plug-in can use, so a MeeLabs model reads its tables the way built-in ones do. */
const helpers = {
  grid, isBlank, liveRows, matrix, maybe, mk, need, rowNames, str, toNumber,
  /** an error shown to the person in plain words */
  fail: (m: string): never => { throw new LabError(m); },
  /** escape text for an SVG or HTML string */
  esc: (s: unknown) => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]!)),
};

/** Run a plug-in's code and check what it registers. Nothing is added to MeeBI yet. */
export function readPlugin(code: string): PluginSpec {
  let got: PluginSpec | null = null;
  const meebi = { apiVersion: PLUGIN_API_VERSION, plugin: (s: PluginSpec) => { if (got) throw new PluginError('A plug-in calls meebi.plugin() once.'); got = s; }, ...helpers };
  try {
    // the same hidden names and loop guard as macros
    const HIDDEN = ['localStorage', 'sessionStorage', 'indexedDB', 'caches'];
    clock.start = now();
    new Function('meebi', GUARD, ...HIDDEN, `"use strict";\n${guardLoops(code)}`)(meebi, pluginGuard(), ...HIDDEN.map(() => undefined));
  } catch (e) {
    if (e instanceof PluginError) throw e;
    throw new PluginError(`The plug-in's code stopped with an error: ${(e as Error)?.message ?? String(e)}`);
  }
  if (!got) throw new PluginError('The file never calls meebi.plugin({ name, functions, labs, visuals }).');
  return checkPlugin(got);
}

export function checkPlugin(s: PluginSpec): PluginSpec {
  if (!s || typeof s !== 'object') throw new PluginError('meebi.plugin() needs an object.');
  if (typeof s.name !== 'string' || !s.name.trim()) throw new PluginError('Give the plug-in a name.');
  const fns = s.functions ?? [], labs = s.labs ?? [], vis = s.visuals ?? [], cmds = s.commands ?? [];
  for (const [k, v] of [['functions', s.functions], ['labs', s.labs], ['visuals', s.visuals], ['commands', s.commands]] as const) if (v !== undefined && !Array.isArray(v)) throw new PluginError(`${k} should be a list, written in [ ].`);
  if (!fns.length && !labs.length && !vis.length && !cmds.length) throw new PluginError('The plug-in adds nothing: give it functions, labs, visuals or commands.');
  for (const f of fns) {
    if (typeof f?.name !== 'string' || !FN_NAME.test(f.name.toUpperCase())) throw new PluginError(`"${f?.name}" is not a usable function name. Use letters, digits, dots and underscores, starting with a letter.`);
    if (typeof f.run !== 'function') throw new PluginError(`The function ${f.name} has no run().`);
  }
  for (const l of labs) {
    if (typeof l?.id !== 'string' || !ID.test(l.id)) throw new PluginError(`The add-in id "${l?.id}" should be 2 to 41 lower-case letters, digits or dashes.`);
    if (typeof l.name !== 'string' || !l.name.trim()) throw new PluginError(`The add-in ${l.id} needs a name.`);
    if (!Array.isArray(l.inputs)) throw new PluginError(`The add-in ${l.id} needs a list of inputs (it may be empty).`);
    if (typeof l.run !== 'function') throw new PluginError(`The add-in ${l.id} has no run().`);
  }
  for (const v of vis) {
    if (typeof v?.id !== 'string' || !ID.test(v.id)) throw new PluginError(`The visual id "${v?.id}" should be 2 to 41 lower-case letters, digits or dashes.`);
    if (typeof v.render !== 'function') throw new PluginError(`The visual ${v.id} has no render().`);
  }
  for (const c of cmds) {
    if (typeof c?.id !== 'string' || !ID.test(c.id)) throw new PluginError(`The command id "${c?.id}" should be 2 to 41 lower-case letters, digits or dashes.`);
    if (typeof c.name !== 'string' || !c.name.trim()) throw new PluginError(`The command ${c.id} needs a name.`);
    if (typeof c.run !== 'function') throw new PluginError(`The command ${c.id} has no run().`);
  }
  const dup = (a: string[]) => a.find((x, i) => a.indexOf(x) !== i);
  const d = dup(fns.map(f => f.name.toUpperCase())) ?? dup(labs.map(l => l.id)) ?? dup(vis.map(v => v.id)) ?? dup(cmds.map(c => c.id));
  if (d) throw new PluginError(`"${d}" is used twice in this plug-in.`);
  return s;
}

/** Plug-in visuals that are switched on, by their full id (plugin id + "/" + visual id). */
export const PLUGIN_VISUALS = new Map<string, { plugin: string; visual: PluginVisual }>();
/** Plug-in commands that are switched on, by their full id (plugin id + "/" + command id). */
export const PLUGIN_COMMANDS = new Map<string, { plugin: string; command: PluginCommand }>();
const active = new Map<string, PluginSpec>();

const PLUGIN_CAT = 'Plug-in';
/** A plug-in function's help, so Insert Function, the formula suggestions and the argument hint show it like a built-in one. */
function helpFor(f: PluginFunction, from: string) {
  const name = f.name.toUpperCase();
  FUNCTION_HELP[name] = { name, sig: `${name}(${(f.args ?? []).join(', ')})`, desc: `${f.description?.trim() || 'A function from a plug-in.'} (${from} plug-in)`, cat: PLUGIN_CAT };
}

export const labIdOf = (pluginId: string, labId: string) => `plugin-${pluginId}-${labId}`;
export const visualIdOf = (pluginId: string, visualId: string) => `${pluginId}/${visualId}`;

/** Switch a plug-in on: its functions work in formulas, its models are in MeeLabs, its visuals in the report gallery. */
export function activatePlugin(id: string, spec: PluginSpec): void {
  deactivatePlugin(id);
  const done: string[] = [];
  try {
    for (const f of spec.functions ?? []) { registerPluginFunction(f.name, timed(f.run)); done.push(f.name); helpFor(f, spec.name); }
  } catch (e) {
    done.forEach(n => { removePluginFunction(n); delete FUNCTION_HELP[n.toUpperCase()]; });
    throw new PluginError((e as Error).message);
  }
  for (const l of spec.labs ?? []) {
    const m: LabModule = {
      id: labIdOf(id, l.id), name: l.name, classic: l.classic ?? spec.name, group: 'plugin', blurb: l.blurb ?? '', words: `${l.words ?? ''} ${spec.name} plugin plug-in`,
      inputs: l.inputs, example: timed(() => (l.example ? l.example() : {})), run: timed(l.run),
    };
    addLab(m);
  }
  for (const v of spec.visuals ?? []) PLUGIN_VISUALS.set(visualIdOf(id, v.id), { plugin: spec.name, visual: v });
  for (const c of spec.commands ?? []) PLUGIN_COMMANDS.set(visualIdOf(id, c.id), { plugin: spec.name, command: c });
  active.set(id, spec);
}

export function deactivatePlugin(id: string): void {
  const spec = active.get(id);
  if (!spec) return;
  for (const f of spec.functions ?? []) { removePluginFunction(f.name); if (FUNCTION_HELP[f.name.toUpperCase()]?.cat === PLUGIN_CAT) delete FUNCTION_HELP[f.name.toUpperCase()]; }
  for (const l of spec.labs ?? []) removeLab(labIdOf(id, l.id));
  for (const v of spec.visuals ?? []) PLUGIN_VISUALS.delete(visualIdOf(id, v.id));
  for (const c of spec.commands ?? []) PLUGIN_COMMANDS.delete(visualIdOf(id, c.id));
  active.delete(id);
}

export const activePlugins = () => [...active.entries()].map(([id, spec]) => ({ id, spec }));

/** Draw a plug-in visual; a failure comes back as a message rather than a broken report. */
export function renderPluginVisual(fullId: string, data: PluginVisualData): { svg?: string; error?: string } {
  const pv = PLUGIN_VISUALS.get(fullId);
  if (!pv) return { error: 'The plug-in that draws this visual is not installed or is switched off.' };
  try {
    const out = timed(pv.visual.render)(data);
    if (typeof out !== 'string' || !/<svg[\s>]/i.test(out)) return { error: `${pv.visual.name} should return an SVG string.` };
    return { svg: out };
  } catch (e) { return { error: `${pv.visual.name}: ${(e as Error)?.message ?? String(e)}` }; }
}

/** Run a plug-in command; a failure or a loop that never ends comes back as a message. */
export function runPluginCommand(fullId: string, ctx: PluginCommandContext): { ok: true; message?: string } | { ok: false; error: string } {
  const pc = PLUGIN_COMMANDS.get(fullId);
  if (!pc) return { ok: false, error: 'The plug-in with this command is not installed or is switched off.' };
  try {
    const out = timed(pc.command.run)(ctx);
    if (out && typeof (out as Promise<unknown>).then === 'function') return { ok: true };
    return { ok: true, message: typeof out === 'string' && out.trim() ? out.trim().slice(0, 400) : undefined };
  } catch (e) { return { ok: false, error: `${pc.command.name}: ${e instanceof LabError ? e.message : (e as Error)?.message ?? String(e)}` }; }
}

/** A page that shows only the picture: no scripts run (the frame is sandboxed), no outside requests. */
export function sandboxPage(svg: string, dark: boolean): string {
  return `<!doctype html><html><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data:; font-src data:"><style>html,body{margin:0;height:100%;overflow:hidden;background:transparent;color:${dark ? '#e2e8f0' : '#0f172a'};font-family:system-ui,sans-serif}svg{display:block;width:100%;height:100%}</style></head><body>${svg}</body></html>`;
}

/** An id from the plug-in's name: "Acme Tools" → "acme-tools". */
export const pluginIdFrom = (name: string) => name.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 40) || 'plugin';

export const SAMPLE_PLUGIN = `// A MeeBI plug-in. It can add worksheet functions, MeeLabs models, report visuals and commands.
meebi.plugin({
  name: 'Sample tools',
  version: '1.0',
  author: 'You',
  description: 'A tax function, a markup model, a simple bar visual and a command.',
  functions: [
    { name: 'SAMPLE.TAX', args: ['amount', 'rate'], description: 'Tax on an amount', run: (amount, rate) => amount * rate },
    // a range comes in as rows; returning rows spills them
    { name: 'SAMPLE.DOUBLE', args: ['range'], run: r => (Array.isArray(r) ? r.map(row => row.map(x => x * 2)) : r * 2) },
  ],
  labs: [{
    id: 'markup', name: 'Markup', classic: 'Price from cost and markup',
    inputs: [{ kind: 'number', key: 'cost', label: 'Cost' }, { kind: 'number', key: 'markup', label: 'Markup (%)' }],
    example: () => ({ cost: '80', markup: '25' }),
    run: v => {
      const cost = meebi.need(meebi.str(v, 'cost'), 'the cost'), m = meebi.need(meebi.str(v, 'markup'), 'the markup') / 100;
      return { headline: 'Price: ' + (cost * (1 + m)).toFixed(2), notes: [], tables: [] };
    },
  }],
  visuals: [{
    id: 'bars', name: 'Simple bars',
    render: d => {
      const vals = d.rows.map(r => Number(r[r.length - 1]) || 0), max = Math.max(1, ...vals);
      const bw = d.width / Math.max(1, vals.length);
      const bars = vals.map((v, i) => '<rect x="' + (i * bw + 4) + '" y="' + (d.height - v / max * (d.height - 20)) + '" width="' + (bw - 8) + '" height="' + (v / max * (d.height - 20)) + '" fill="#2563eb"/>').join('');
      return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + d.width + ' ' + d.height + '">' + bars + '</svg>';
    },
  }],
  // a command is in the command palette; it gets the selection and tables, and can write back,
  // make a new sheet (ctx.newSheet), open Ask (ctx.ask) or show a message (return text, or ctx.toast)
  commands: [{
    id: 'add-tax', name: 'Add 18% tax to the selected numbers',
    run: ctx => {
      ctx.write(ctx.selection.values.map(row => row.map(v => (typeof v === 'number' ? Math.round(v * 118) / 100 : v))));
      return 'Added tax to ' + ctx.selection.address + '.';
    },
  }],
});
`;

/** Real, ready-to-use plug-ins shown in a gallery so people don't have to write one to try the API. */
export interface GalleryPlugin { id: string; name: string; description: string; code: string }

const FINANCE_TOOLKIT = `meebi.plugin({
  name: 'Finance Toolkit',
  version: '1.0',
  author: 'MeeBI',
  description: 'CAGR and the Altman Z-Score, as worksheet functions.',
  functions: [
    {
      name: 'FIN.CAGR', args: ['begin', 'end', 'years'],
      description: 'Compound annual growth rate from a start value, an end value and the number of years.',
      run: (begin, end, years) => {
        if (!(begin > 0) || !(years > 0)) throw new Error('begin and years must be positive numbers.');
        return Math.pow(end / begin, 1 / years) - 1;
      },
    },
    {
      name: 'FIN.ALTMANZ', args: ['workingCapital', 'totalAssets', 'retainedEarnings', 'ebit', 'marketValueEquity', 'totalLiabilities', 'sales'],
      description: "Altman Z-Score: below 1.81 is distress, above 2.99 is safe, between is a grey zone.",
      run: (wc, ta, re, ebit, mve, tl, sales) => {
        if (!(ta > 0)) throw new Error('totalAssets must be a positive number.');
        return 1.2 * (wc / ta) + 1.4 * (re / ta) + 3.3 * (ebit / ta) + 0.6 * (mve / (tl || 1)) + 1.0 * (sales / ta);
      },
    },
  ],
});
`;

const QUALITY_LAB = `meebi.plugin({
  name: 'Quality Lab',
  version: '1.0',
  author: 'MeeBI',
  description: 'Process capability (Cp, Cpk, Cpu, Cpl) from a column of measurements and spec limits.',
  labs: [{
    id: 'capability', name: 'Process Capability', classic: 'Cp / Cpk study',
    inputs: [
      { kind: 'grid', key: 'data', label: 'Measurements', rowNoun: 'measurement', fixedCols: ['Measurement'] },
      { kind: 'number', key: 'lsl', label: 'Lower spec limit (LSL, optional)' },
      { kind: 'number', key: 'usl', label: 'Upper spec limit (USL, optional)' },
    ],
    example: () => ({
      data: meebi.mk(['Measurement'], [['9.98'], ['10.02'], ['9.97'], ['10.01'], ['10.03'], ['9.99'], ['10.00'], ['10.04'], ['9.96'], ['10.02']]),
      lsl: '9.90', usl: '10.10',
    }),
    run: v => {
      const g = meebi.grid(v, 'data');
      const nums = meebi.liveRows(g).map(r => meebi.need(r.cells[0], 'a measurement'));
      if (nums.length < 2) return meebi.fail('Enter at least two measurements.');
      const lsl = meebi.maybe(meebi.str(v, 'lsl'), 'LSL');
      const usl = meebi.maybe(meebi.str(v, 'usl'), 'USL');
      if (lsl === undefined && usl === undefined) return meebi.fail('Enter a lower spec limit, an upper spec limit, or both.');
      const n = nums.length;
      const mean = nums.reduce((a, b) => a + b, 0) / n;
      const variance = nums.reduce((a, b) => a + (b - mean) * (b - mean), 0) / (n - 1);
      const sigma = Math.sqrt(variance);
      if (!(sigma > 0)) return meebi.fail('Every measurement is the same, so there is no spread to rate.');
      const cpu = usl !== undefined ? (usl - mean) / (3 * sigma) : null;
      const cpl = lsl !== undefined ? (mean - lsl) / (3 * sigma) : null;
      const sided = [cpu, cpl].filter(x => x !== null);
      const cpk = Math.min(...sided);
      const cp = lsl !== undefined && usl !== undefined ? (usl - lsl) / (6 * sigma) : null;
      const rows = [];
      if (cp !== null) rows.push(['Cp', cp.toFixed(3)]);
      rows.push(['Cpk', cpk.toFixed(3)]);
      if (cpu !== null) rows.push(['Cpu (upper side)', cpu.toFixed(3)]);
      if (cpl !== null) rows.push(['Cpl (lower side)', cpl.toFixed(3)]);
      const level = cpk >= 1.33 ? 'capable' : cpk >= 1.0 ? 'marginally capable' : 'not capable';
      return {
        headline: 'Cpk ' + cpk.toFixed(3) + ': the process is ' + level + '.',
        notes: [
          'Mean ' + mean.toFixed(4) + ', standard deviation ' + sigma.toFixed(4) + ', n = ' + n + '.',
          'Cpk of 1.33 or more is usually called capable; under 1.00, some output falls outside the spec limits even when centred.',
          cp !== null ? 'Cp assumes the process is centred between the limits; Cpk does not.' : 'Add both limits to also see Cp, which assumes the process is centred.',
        ],
        tables: [{ title: 'Capability indices', headers: ['Index', 'Value'], rows }],
      };
    },
  }],
});
`;

const PROJECT_TOOLKIT = `meebi.plugin({
  name: 'Project Toolkit',
  version: '1.0',
  author: 'MeeBI',
  description: 'Earned value management: cost and schedule performance, and estimate at completion, as worksheet functions.',
  functions: [
    {
      name: 'PROJ.CPI', args: ['earnedValue', 'actualCost'],
      description: 'Cost performance index: earned value divided by actual cost. Above 1 is under budget, below 1 is over.',
      run: (ev, ac) => {
        if (!(ac > 0)) throw new Error('actualCost must be a positive number.');
        return ev / ac;
      },
    },
    {
      name: 'PROJ.SPI', args: ['earnedValue', 'plannedValue'],
      description: 'Schedule performance index: earned value divided by planned value. Above 1 is ahead of schedule, below 1 is behind.',
      run: (ev, pv) => {
        if (!(pv > 0)) throw new Error('plannedValue must be a positive number.');
        return ev / pv;
      },
    },
    {
      name: 'PROJ.EAC', args: ['budgetAtCompletion', 'earnedValue', 'actualCost'],
      description: 'Estimate at completion: the budget divided by the cost performance index so far (budgetAtCompletion / (earnedValue / actualCost)).',
      run: (bac, ev, ac) => {
        if (!(ac > 0)) throw new Error('actualCost must be a positive number.');
        const cpi = ev / ac;
        if (!(cpi > 0)) throw new Error('earnedValue and actualCost must give a positive cost performance index.');
        return bac / cpi;
      },
    },
  ],
});
`;

const CLEANUP_COMMANDS = `meebi.plugin({
  name: 'Cleanup Commands',
  version: '1.0',
  author: 'MeeBI',
  description: 'Commands for the selection: proper case, trim spaces, and a count of each value on a new sheet.',
  commands: [
    {
      id: 'proper-case', name: 'Proper case the selected text', words: 'title case capitalise capitalize names',
      run: ctx => {
        ctx.write(ctx.selection.values.map(row => row.map(v => typeof v === 'string' && v[0] !== '=' ? v.toLowerCase().replace(/(^|[\\s\\-'(])\\p{L}/gu, m => m.toUpperCase()) : v)));
        return 'Proper-cased ' + ctx.selection.address + '.';
      },
    },
    {
      id: 'trim', name: 'Trim extra spaces in the selection', words: 'clean spaces whitespace',
      run: ctx => {
        let n = 0;
        ctx.write(ctx.selection.values.map(row => row.map(v => { if (typeof v !== 'string' || v[0] === '=') return v; const t = v.replace(/\\s+/g, ' ').trim(); if (t !== v) n++; return t; })));
        return n ? 'Trimmed ' + n + ' cell' + (n === 1 ? '' : 's') + '.' : 'No extra spaces found.';
      },
    },
    {
      id: 'count-values', name: 'Count each value in the selection (new sheet)', words: 'frequency tally distinct unique count',
      run: ctx => {
        const counts = new Map();
        for (const row of ctx.selection.values) for (const v of row) { if (v === null || v === '') continue; const k = String(v); counts.set(k, (counts.get(k) || 0) + 1); }
        if (!counts.size) return meebi.fail('Select some cells with values first.');
        const rows = [...counts.entries()].sort((a, b) => b[1] - a[1]);
        ctx.newSheet('Value counts', ['Value', 'Count'], rows);
        return rows.length + ' distinct values counted on a new sheet.';
      },
    },
  ],
});
`;

export const GALLERY_PLUGINS: GalleryPlugin[] = [
  { id: pluginIdFrom('Cleanup Commands'), name: 'Cleanup Commands', description: 'Three commands for the selection, also in the command palette: proper case, trim spaces, and count each value.', code: CLEANUP_COMMANDS },
  { id: pluginIdFrom('Finance Toolkit'), name: 'Finance Toolkit', description: 'Two worksheet functions: FIN.CAGR and FIN.ALTMANZ (bankruptcy risk score).', code: FINANCE_TOOLKIT },
  { id: pluginIdFrom('Quality Lab'), name: 'Quality Lab', description: 'A MeeLabs model: process capability (Cp, Cpk, Cpu, Cpl) from measurements and spec limits.', code: QUALITY_LAB },
  { id: pluginIdFrom('Project Toolkit'), name: 'Project Toolkit', description: 'Three worksheet functions for earned value management: PROJ.CPI, PROJ.SPI and PROJ.EAC.', code: PROJECT_TOOLKIT },
];
