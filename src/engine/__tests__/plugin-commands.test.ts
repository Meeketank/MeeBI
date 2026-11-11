// Plug-ins reach the rest of MeeBI: their functions get help (Insert Function, suggestions, the
// argument hint) and their commands run on the selection from the command palette.

import { describe, expect, it } from 'vitest';
import { activatePlugin, deactivatePlugin, readPlugin, runPluginCommand, PLUGIN_COMMANDS, GALLERY_PLUGINS, SAMPLE_PLUGIN, type PluginCell, type PluginCommandContext } from '../plugins';
import { FUNCTION_HELP } from '../formula/help';
import { allFunctionNames, functionsVersion } from '../formula/functions';

function ctx(values: PluginCell[][]) {
  const out: { written?: PluginCell[][]; sheet?: { name: string; headers: string[]; rows: PluginCell[][] }; asked?: string } = {};
  const c: PluginCommandContext = {
    sheet: 'Sheet1', selection: { address: 'A1:B2', values }, tableNames: [], table: () => null,
    write: rows => { out.written = rows; }, newSheet: (name, headers, rows) => { out.sheet = { name, headers, rows }; },
    ask: q => { out.asked = q; }, toast: () => undefined,
  };
  return { c, out };
}

describe('plug-in functions are listed like built-in ones', () => {
  it('adds help with the arguments, and takes it away when switched off', () => {
    const v0 = functionsVersion;
    activatePlugin('sample-tools', readPlugin(SAMPLE_PLUGIN));
    expect(FUNCTION_HELP['SAMPLE.TAX']).toMatchObject({ sig: 'SAMPLE.TAX(amount, rate)', cat: 'Plug-in' });
    expect(FUNCTION_HELP['SAMPLE.TAX'].desc).toMatch(/Tax on an amount \(Sample tools plug-in\)/);
    expect(allFunctionNames()).toContain('SAMPLE.TAX');
    expect(functionsVersion).toBeGreaterThan(v0);
    deactivatePlugin('sample-tools');
    expect(FUNCTION_HELP['SAMPLE.TAX']).toBeUndefined();
    expect(allFunctionNames()).not.toContain('SAMPLE.TAX');
    expect(FUNCTION_HELP.SUM).toBeDefined();
  });
});

describe('plug-in commands', () => {
  it('checks a command has an id, a name and run()', () => {
    expect(() => readPlugin("meebi.plugin({ name: 'X', commands: [{ id: 'go', run: () => 1 }] })")).toThrow(/needs a name/);
    expect(() => readPlugin("meebi.plugin({ name: 'X', commands: [{ id: 'Go!', name: 'Go', run: () => 1 }] })")).toThrow(/command id/);
    expect(() => readPlugin("meebi.plugin({ name: 'X', commands: { id: 'go' } })")).toThrow(/should be a list/);
    expect(() => readPlugin("meebi.plugin({ name: 'X', commands: [{ id: 'go', name: 'Go', run: () => 1 }] })")).not.toThrow();
  });

  it('runs the sample command over the selection and says what it did', () => {
    activatePlugin('sample-tools', readPlugin(SAMPLE_PLUGIN));
    expect(PLUGIN_COMMANDS.has('sample-tools/add-tax')).toBe(true);
    const { c, out } = ctx([[100, 'x'], [50, null]]);
    expect(runPluginCommand('sample-tools/add-tax', c)).toEqual({ ok: true, message: 'Added tax to A1:B2.' });
    expect(out.written).toEqual([[118, 'x'], [59, null]]);
    deactivatePlugin('sample-tools');
    expect(PLUGIN_COMMANDS.has('sample-tools/add-tax')).toBe(false);
    expect(runPluginCommand('sample-tools/add-tax', c)).toMatchObject({ ok: false });
  });

  it('turns an error or an endless loop into a message', () => {
    activatePlugin('bad', readPlugin("meebi.plugin({ name: 'Bad', commands: [{ id: 'boom', name: 'Boom', run: () => { throw new Error('no data'); } }, { id: 'spin', name: 'Spin', run: () => { while (true) {} } }] })"));
    expect(runPluginCommand('bad/boom', ctx([]).c)).toEqual({ ok: false, error: 'Boom: no data' });
    const r = runPluginCommand('bad/spin', ctx([]).c);
    expect(r.ok).toBe(false);
    expect('error' in r && r.error).toMatch(/stopped after 5 seconds/);
    deactivatePlugin('bad');
  }, 15_000);

  it('Cleanup Commands: proper case, trim, and a count of each value on a new sheet', () => {
    const g = GALLERY_PLUGINS.find(x => x.name === 'Cleanup Commands')!;
    activatePlugin(g.id, readPlugin(g.code));
    let t = ctx([["asha RAO", "o'neil smith-jones"], [12, '=A1']]);
    runPluginCommand(`${g.id}/proper-case`, t.c);
    expect(t.out.written).toEqual([['Asha Rao', "O'Neil Smith-Jones"], [12, '=A1']]);
    t = ctx([['  two   words ', 'ok']]);
    expect(runPluginCommand(`${g.id}/trim`, t.c)).toEqual({ ok: true, message: 'Trimmed 1 cell.' });
    expect(t.out.written).toEqual([['two words', 'ok']]);
    t = ctx([['East', 'West'], ['East', null], ['South', 'East']]);
    expect(runPluginCommand(`${g.id}/count-values`, t.c)).toEqual({ ok: true, message: '3 distinct values counted on a new sheet.' });
    expect(t.out.sheet).toEqual({ name: 'Value counts', headers: ['Value', 'Count'], rows: [['East', 3], ['West', 1], ['South', 1]] });
    expect(runPluginCommand(`${g.id}/count-values`, ctx([[null]]).c)).toEqual({ ok: false, error: 'Count each value in the selection (new sheet): Select some cells with values first.' });
    deactivatePlugin(g.id);
  });
});
