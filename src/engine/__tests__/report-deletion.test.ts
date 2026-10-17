import { describe, it, expect, beforeEach } from 'vitest';
import { sampleWorkbook } from '../../io/sample';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { cancelScheduledWork, enqueue, pendingWork } from '../../ui/report/schedule';
import { clearBigFrames } from '../../io/bigTables';
describe('Report deletion and load balancing', () => {
  beforeEach(() => {
    const wb = sampleWorkbook();
    useStore.getState().openWorkbook(wb);
    useUi.getState().setLoading(null);
  });

  it('cancels scheduled queries when cancelScheduledWork is invoked', () => {
    let ran = false;
    enqueue('test-query-job-1', () => { ran = true; });
    enqueue('test-query-job-2', () => { ran = true; });
    expect(pendingWork()).toBeGreaterThanOrEqual(2);

    cancelScheduledWork();
    expect(pendingWork()).toBe(0);
    expect(ran).toBe(false);
  });

  it('clears big frames cache safely without error', () => {
    expect(() => clearBigFrames()).not.toThrow();
  });

  it('deletes report atomically, updates activeReportId, activePageId and clears visual state', async () => {
    const s = useStore.getState();
    // Add two reports
    s.addReport();
    const r2 = s.addReport();
    expect(useStore.getState().wb.reports.length).toBeGreaterThanOrEqual(2);

    s.setActiveReport(r2.id);
    s.selectVisual('test-vis');
    s.setCrossFilter({ visualId: 'test-vis', filters: [] });

    // Delete r2
    await s.deleteReport(r2.id);

    const stAfter = useStore.getState();
    expect(stAfter.wb.reports.some(r => r.id === r2.id)).toBe(false);
    expect(stAfter.activeReportId).toBe(stAfter.wb.reports[0]?.id);
    expect(stAfter.selectedVisualId).toBeUndefined();
    expect(stAfter.crossFilter).toBeUndefined();
    expect(stAfter.drill).toBeUndefined();
    // Loading overlay is safely dismissed
    expect(useUi.getState().loading).toBeNull();
  });

  it('handles deleting the only remaining report without throwing or crashing', async () => {
    const s = useStore.getState();
    const currentReports = [...useStore.getState().wb.reports];
    for (const r of currentReports) {
      await s.deleteReport(r.id);
    }

    const stAfter = useStore.getState();
    expect(stAfter.wb.reports).toHaveLength(0);
    expect(stAfter.activeReportId).toBeUndefined();
    expect(stAfter.activePageId).toBeUndefined();
    expect(useUi.getState().loading).toBeNull();
  });
});
