// Regression tests for the chart and dashboard problems found in the failure-point audit (G1–G8, D1–D6).
import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importCsv, mergeImport } from '../../io/importer';
import { runQuery, fillDatePeriods } from '../query';
import { shortLabel } from '../format';
import { withGaps } from '../../ui/report/visualData';
import type { Visual } from '../types';

describe('audit: charts', () => {
  it('shows months with no rows as gaps on a line chart (G1, D5)', () => {
    useStore.getState().openWorkbook(mergeImport(createWorkbook('G'), importCsv('Date,Sales\n15/01/2024,10\n15/02/2024,20\n15/06/2024,30\n15/07/2024,40\n', 'G', 'dmy'), true));
    const t = useStore.getState().wb.tables[0];
    const cat = { table: t.id, column: 'Date', dateLevel: 'yearMonth' as const };
    const res = runQuery(useStore.getState().model, { category: [cat], values: [{ table: t.id, column: 'Sales', agg: 'sum' }], filters: [], sort: { by: 'category', dir: 'asc' } });
    const filled = fillDatePeriods(res, 'yearMonth');
    expect(filled.rows.map(r => [r.keys[0].label, r.values[0]])).toEqual([['Jan 2024', 10], ['Feb 2024', 20], ['Mar 2024', null], ['Apr 2024', null], ['May 2024', null], ['Jun 2024', 30], ['Jul 2024', 40]]);
    const line = { id: 'v', type: 'line', category: [cat], values: [], filters: [], layout: { x: 0, y: 0, w: 1, h: 1 }, format: {} } as unknown as Visual;
    expect(withGaps(line, res).rows.length).toBe(7);
    expect(withGaps({ ...line, type: 'column' } as Visual, res).rows.length).toBe(4);
  });
  it('fills missing years and quarters too', () => {
    const k = (key: string) => ({ keys: [{ key, label: key, sort: 0 }], values: [1] });
    expect(fillDatePeriods({ rows: [k('y2019'), k('y2022')], totals: [], seriesKeys: [] }, 'year').rows.map(r => r.keys[0].key)).toEqual(['y2019', 'y2020', 'y2021', 'y2022']);
    expect(fillDatePeriods({ rows: [k('q2024-4'), k('q2025-2')], totals: [], seriesKeys: [] }, 'quarter').rows.map(r => r.keys[0].key)).toEqual(['q2024-4', 'q2025-1', 'q2025-2']);
  });
  it('cuts long labels in the middle so names that start the same still differ (G7)', () => {
    const a = shortLabel('Northern Region Distribution East'), b = shortLabel('Northern Region Distribution West');
    expect(a).not.toBe(b);
    expect(a.length).toBeLessThanOrEqual(22);
    expect(shortLabel('Short')).toBe('Short');
  });
});
