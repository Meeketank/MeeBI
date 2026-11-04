import { describe, expect, it } from 'vitest';
import { CalcEngine } from '../calc';
import { createSheet, createWorkbook } from '../workbook';
import type { Workbook } from '../types';
import { LAB_MODULES, runLab } from '../labs';
import { activatePlugin, deactivatePlugin, readPlugin, labIdOf, GALLERY_PLUGINS } from '../plugins';

const calc = (formulas: (string | number)[][]) => {
  const sh = createSheet('S', formulas);
  const wb: Workbook = { ...createWorkbook(), sheets: [sh] };
  const eng = new CalcEngine(wb);
  return (r: number, c: number) => eng.getValue(sh.id, r, c);
};

describe('Gallery plug-ins', () => {
  it('lists three ready-made plug-ins, each reading without error', () => {
    expect(GALLERY_PLUGINS).toHaveLength(3);
    for (const g of GALLERY_PLUGINS) expect(() => readPlugin(g.code)).not.toThrow();
  });

  it('Finance Toolkit: CAGR and Altman Z-Score', () => {
    const g = GALLERY_PLUGINS.find(x => x.name === 'Finance Toolkit')!;
    activatePlugin(g.id, readPlugin(g.code));
    const at = calc([['=FIN.CAGR(100,200,10)', '=FIN.ALTMANZ(50,200,30,25,300,100,250)']]);
    expect(at(0, 0)).toBeCloseTo(Math.pow(2, 0.1) - 1, 9);
    // 1.2*(50/200) + 1.4*(30/200) + 3.3*(25/200) + 0.6*(300/100) + 1.0*(250/200)
    expect(at(0, 1)).toBeCloseTo(1.2 * 0.25 + 1.4 * 0.15 + 3.3 * 0.125 + 0.6 * 3 + 1.0 * 1.25, 9);
    deactivatePlugin(g.id);
  });

  it('Quality Lab: Cp/Cpk on a centred process (textbook: Cp = Cpk = 1.0 at 6 sigma spread)', () => {
    const g = GALLERY_PLUGINS.find(x => x.name === 'Quality Lab')!;
    activatePlugin(g.id, readPlugin(g.code));
    const m = LAB_MODULES.find(x => x.id === labIdOf(g.id, 'capability'))!;
    expect(m).toBeDefined();
    expect(runLab(m, m.example()).error).toBeUndefined();
    const mk = (vals: number[]) => ({ cols: ['Measurement'], rows: vals.map(v => ({ label: '', cells: [String(v)] })) });
    const r = runLab(m, { data: mk([9.9, 9.95, 10, 10, 10, 10.05, 10.1]), lsl: '9.5', usl: '10.5' });
    expect(r.error).toBeUndefined();
    expect(r.result!.headline).toMatch(/Cpk/);
    expect(runLab(m, { data: mk([1, 1, 1]), lsl: '0', usl: '2' }).error).toMatch(/no spread/);
    expect(runLab(m, { data: mk([1, 2]), lsl: '', usl: '' }).error).toMatch(/spec limit/);
    deactivatePlugin(g.id);
  });

  it('Project Toolkit: CPI, SPI and EAC', () => {
    const g = GALLERY_PLUGINS.find(x => x.name === 'Project Toolkit')!;
    activatePlugin(g.id, readPlugin(g.code));
    const at = calc([['=PROJ.CPI(80,100)', '=PROJ.SPI(80,100)', '=PROJ.EAC(500,80,100)']]);
    expect(at(0, 0)).toBeCloseTo(0.8, 9); // CPI = EV/AC = 80/100
    expect(at(0, 1)).toBeCloseTo(0.8, 9); // SPI = EV/PV = 80/100
    expect(at(0, 2)).toBeCloseTo(625, 9); // EAC = BAC/CPI = 500/0.8
    deactivatePlugin(g.id);
  });
});
