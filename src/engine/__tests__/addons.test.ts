import { describe, it, expect } from 'vitest';
import { buildTemplate, TEMPLATES } from '../finance/templates';
import { ADDONS, addonBuilder, addonForGroup, loadAddonCode } from '../finance/addonRegistry';

describe('department add-ons', () => {
  it('every sheet outside the core finance groups belongs to exactly one add-on', () => {
    for (const t of TEMPLATES) {
      const a = addonForGroup(t.group);
      if (t.group === 'model' || t.group === 'analysis') expect(a).toBeUndefined();
      else expect(a?.group).toBe(t.group);
    }
    expect(new Set(ADDONS.map(a => a.group)).size).toBe(ADDONS.length);
  });

  it('the core models build without any add-on loaded', () => {
    expect(buildTemplate('loan').name).toBe('Loan Schedule');
  });

  it('an add-on sheet is not available until that add-on is loaded, and only that one', async () => {
    expect(addonBuilder('headcount')).toBeUndefined();
    expect(() => buildTemplate('headcount')).toThrow(/HR and people add-on/);
    await loadAddonCode('hr');
    expect(buildTemplate('headcount').name).toBe('Headcount & Attrition');
    expect(buildTemplate('payroll').name).toBe('Payroll Register');
    // the other departments are still not loaded
    expect(addonBuilder('salesPipeline')).toBeUndefined();
    expect(addonBuilder('cashFlow13')).toBeUndefined();
    await loadAddonCode('treasury');
    expect(buildTemplate('cashFlow13').name).toBe('13-Week Cash Flow');
  });
});
