import { describe, expect, it } from 'vitest';
import { CalcEngine } from '../calc';
import { createSheet, createWorkbook } from '../workbook';
import { isError, type Workbook } from '../types';
import { LAB_MODULES, runLab } from '../labs';
import { activatePlugin, deactivatePlugin, readPlugin, renderPluginVisual, sandboxPage, SAMPLE_PLUGIN, PLUGIN_VISUALS, labIdOf, PluginError } from '../plugins';

const calc = (formulas: (string | number)[][]) => {
  const sh = createSheet('S', formulas);
  const wb: Workbook = { ...createWorkbook(), sheets: [sh] };
  const eng = new CalcEngine(wb);
  return (r: number, c: number) => eng.getValue(sh.id, r, c);
};

describe('plug-ins', () => {
  it('reads the sample: two functions, one model, one visual', () => {
    const s = readPlugin(SAMPLE_PLUGIN);
    expect(s.name).toBe('Sample tools');
    expect(s.functions!.map(f => f.name)).toEqual(['SAMPLE.TAX', 'SAMPLE.DOUBLE']);
    expect(s.labs).toHaveLength(1);
    expect(s.visuals).toHaveLength(1);
  });

  it('adds worksheet functions that take cells and ranges and can spill', () => {
    activatePlugin('sample', readPlugin(SAMPLE_PLUGIN));
    const at = calc([[200, 1, '=SAMPLE.TAX(A1,0.18)', '=SAMPLE.DOUBLE(A1:B2)'], [3, 4]]);
    expect(at(0, 2)).toBe(36);
    expect([at(0, 3), at(0, 4), at(1, 3), at(1, 4)]).toEqual([400, 2, 6, 8]);
    deactivatePlugin('sample');
    expect(isError(calc([['=SAMPLE.TAX(1,1)']])(0, 0))).toBe(true);
  });

  it('turns a plug-in error into a #VALUE! with its message, and never replaces a built-in', () => {
    activatePlugin('bad', readPlugin(`meebi.plugin({ name: 'Bad', functions: [{ name: 'BAD.FN', run: () => { throw new Error('nope'); } }] })`));
    const v = calc([['=BAD.FN()']])(0, 0);
    expect(isError(v) && v.code).toBe('#VALUE!');
    deactivatePlugin('bad');
    expect(() => activatePlugin('sum', readPlugin(`meebi.plugin({ name: 'S', functions: [{ name: 'SUM', run: () => 1 }] })`))).toThrow(/built-in/);
    expect(calc([[1, 2, '=SUM(A1:B1)']])(0, 2)).toBe(3);
  });

  it('adds a MeeLabs model under Plug-ins, and removes it again', () => {
    activatePlugin('sample', readPlugin(SAMPLE_PLUGIN));
    const m = LAB_MODULES.find(x => x.id === labIdOf('sample', 'markup'))!;
    expect(m.group).toBe('plugin');
    expect(runLab(m, m.example()).result!.headline).toBe('Price: 100.00');
    expect(runLab(m, { cost: 'abc', markup: '5' }).error).toMatch(/number/);
    deactivatePlugin('sample');
    expect(LAB_MODULES.some(x => x.id === labIdOf('sample', 'markup'))).toBe(false);
  });

  it('draws a visual as SVG and shows it in a page with no scripts allowed', () => {
    activatePlugin('sample', readPlugin(SAMPLE_PLUGIN));
    const id = [...PLUGIN_VISUALS.keys()].find(k => k.startsWith('sample/'))!;
    const out = renderPluginVisual(id, { headers: ['Region', 'Sales'], rows: [['N', 10], ['S', 20]], width: 200, height: 100, dark: false });
    expect(out.svg).toMatch(/^<svg/);
    expect((out.svg!.match(/<rect/g) ?? []).length).toBe(2);
    expect(sandboxPage(out.svg!, false)).toMatch(/default-src 'none'/);
    deactivatePlugin('sample');
    expect(renderPluginVisual(id, { headers: [], rows: [], width: 1, height: 1, dark: false }).error).toMatch(/not installed/);
  });

  it('explains what is wrong with a broken plug-in', () => {
    expect(() => readPlugin('1 +')).toThrow(PluginError);
    expect(() => readPlugin('const x = 1;')).toThrow(/never calls meebi.plugin/);
    expect(() => readPlugin(`meebi.plugin({ name: 'X' })`)).toThrow(/adds nothing/);
    expect(() => readPlugin(`meebi.plugin({ name: 'X', functions: [{ name: '1BAD', run: () => 1 }] })`)).toThrow(/function name/);
    expect(() => readPlugin(`meebi.plugin({ name: 'X', labs: [{ id: 'Bad Id', name: 'a', inputs: [], run: () => ({}) }] })`)).toThrow(/id/);
  });

  it('stops a plug-in function whose loop never ends', () => {
    activatePlugin('loop', readPlugin(`meebi.plugin({ name: 'Loop', functions: [{ name: 'LOOP.FOREVER', run: () => { while (true) {} } }] })`));
    const v = calc([['=LOOP.FOREVER()']])(0, 0);
    expect(isError(v) && v.code).toBe('#VALUE!');
    deactivatePlugin('loop');
  }, 15000);
});
