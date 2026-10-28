import { describe, it, expect, vi } from 'vitest';
import { compileLocalTasks } from '../localTaskPlan';
import type { WorkbookContext } from '../taskPlan/contracts';
const context: WorkbookContext = { workbookId: 'test', sheets: [], measures: [], tables: [{ name: 'Orders', rows: 2, preview: false, columns: [{ name: 'Revenue', type: 'number' }] }] };
describe('dependency-free task compiler', () => {
  it('compiles a load and rename without contacting any service', () => {
    const network = vi.spyOn(globalThis, 'fetch').mockRejectedValue(new Error('No network'));
    try {
      const p = compileLocalTasks('Load Orders; rename table Sales.', context);
      expect(p.clarifications).toEqual([]);
      expect(p.steps).toHaveLength(2);
      expect(p.steps[1]).toMatchObject({ kind: 'prepare', action: { kind: 'rename', from: 'Orders', to: 'Sales' }, dependsOn: ['step1'] });
      expect(network).not.toHaveBeenCalled();
    } finally { network.mockRestore(); }
  });
  it('blocks the whole plan rather than ignoring unknown requirements', () => {
    const p = compileLocalTasks('Load Orders; rename table Sales.\nMake everything perfect automatically.', context);
    expect(p.clarifications.length).toBeGreaterThan(0);
    expect(p.steps).toEqual([]);
  });
  it('rejects a missing source before changing anything', () => {
    const p = compileLocalTasks('Load Missing; rename table Sales.', context);
    expect(p.clarifications.length).toBeGreaterThan(0);
    expect(p.steps).toEqual([]);
  });
  it('does not bind an unspecified rename to an arbitrary table', () => {
    const p = compileLocalTasks('Rename table to Sales.', context);
    expect(p.clarifications.length).toBeGreaterThan(0);
    expect(p.steps).toEqual([]);
  });
});
