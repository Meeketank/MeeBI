import { describe, it, expect } from 'vitest';
import { toRoman, getPageLabel, MAX_EXPORT_SHEET_COLS } from '../../ui/export/FullReportDossierDialog';
import { packLayout } from '../recommend';
import type { Visual } from '../types';

describe('Dossier Export and KPI Layout', () => {
  describe('toRoman conversion', () => {
    it('converts numbers to lower-case Roman numerals', () => {
      expect(toRoman(1)).toBe('i');
      expect(toRoman(2)).toBe('ii');
      expect(toRoman(3)).toBe('iii');
      expect(toRoman(4)).toBe('iv');
      expect(toRoman(5)).toBe('v');
      expect(toRoman(9)).toBe('ix');
      expect(toRoman(10)).toBe('x');
    });

    it('converts numbers to upper-case Roman numerals', () => {
      expect(toRoman(1, true)).toBe('I');
      expect(toRoman(2, true)).toBe('II');
      expect(toRoman(3, true)).toBe('III');
      expect(toRoman(4, true)).toBe('IV');
      expect(toRoman(10, true)).toBe('X');
    });
  });

  describe('getPageLabel with different numbering formats', () => {
    it('formats normal decimal numbers', () => {
      expect(getPageLabel(1, 10, 'decimal')).toBe('1');
      expect(getPageLabel(4, 10, 'decimal')).toBe('4');
    });

    it('formats lower and upper roman numbers', () => {
      expect(getPageLabel(1, 10, 'roman-lower')).toBe('i');
      expect(getPageLabel(3, 10, 'roman-lower')).toBe('iii');
      expect(getPageLabel(1, 10, 'roman-upper')).toBe('I');
      expect(getPageLabel(3, 10, 'roman-upper')).toBe('III');
    });

    it('formats split range: 1, 2, 3 as Roman and 4 onwards as normal decimal', () => {
      // Split limit = 3
      expect(getPageLabel(1, 10, 'split-roman-decimal', 3)).toBe('i');
      expect(getPageLabel(2, 10, 'split-roman-decimal', 3)).toBe('ii');
      expect(getPageLabel(3, 10, 'split-roman-decimal', 3)).toBe('iii');
      expect(getPageLabel(4, 10, 'split-roman-decimal', 3)).toBe('4');
      expect(getPageLabel(5, 10, 'split-roman-decimal', 3)).toBe('5');
    });

    it('formats page-of-pages', () => {
      expect(getPageLabel(1, 10, 'page-of-pages')).toBe('1 of 10');
      expect(getPageLabel(3, 10, 'page-of-pages')).toBe('3 of 10');
    });
  });

  describe('Sheet columns threshold', () => {
    it('sets MAX_EXPORT_SHEET_COLS to 10', () => {
      expect(MAX_EXPORT_SHEET_COLS).toBe(10);
    });
  });

  describe('packLayout keeps KPI values always on top', () => {
    const mkVis = (type: Visual['type'], id = Math.random().toString()): Visual => ({
      id,
      type,
      category: [],
      values: [],
      filters: [],
      format: {},
      layout: { x: 0, y: 0, w: 1, h: 1 }
    });

    it('places KPI cards at the top row (y = 0) before charts and tables', () => {
      const lineWithDate: Visual = {
        ...mkVis('line', 'trend1'),
        category: [{ table: 't1', column: 'Date', dateLevel: 'yearMonth' }]
      };
      const kpi1 = mkVis('kpi', 'kpi1');
      const kpi2 = mkVis('card', 'card1');
      const bar = mkVis('bar', 'bar1');

      // Regardless of order passed into packLayout:
      const result = packLayout([lineWithDate, kpi1, bar, kpi2]);

      // KPIs should be at y = 0
      const placedKpi1 = result.find(v => v.id === 'kpi1');
      const placedKpi2 = result.find(v => v.id === 'card1');
      const placedTrend = result.find(v => v.id === 'trend1');

      expect(placedKpi1).toBeDefined();
      expect(placedKpi2).toBeDefined();
      expect(placedTrend).toBeDefined();

      expect(placedKpi1!.layout.y).toBe(0);
      expect(placedKpi2!.layout.y).toBe(0);
      expect(placedKpi1!.layout.h).toBe(3);
      expect(placedKpi2!.layout.h).toBe(3);

      // Trend chart should come strictly after the KPI cards
      expect(placedTrend!.layout.y).toBeGreaterThanOrEqual(3);
    });
  });

  describe('computeColumnStats for Column | Type | Format | Distinct | Blank', () => {
    it('correctly calculates distinct values and blank cells in a dataset column', async () => {
      const { computeColumnStats } = await import('../../ui/export/consolidatedStats');
      const mockDataset = {
        table: { id: 't1', name: 'Sales', sheetId: 's1', headerRow: 0, c1: 0, endRow: 5, c2: 1 },
        headers: ['Region', 'Amount'],
        cols: [
          ['North', 'South', 'North', null, '', 'East'], // 6 items: North, South, East (3 distinct), null and '' (2 blanks)
          [100, 200, 100, 300, null, 500] // 6 items: 100, 200, 300, 500 (4 distinct), 1 blank
        ],
        types: ['text', 'number'] as ('text' | 'number')[],
        formats: ['General', '$#,##0'],
        rowCount: 6,
        colIndex: new Map([['Region', 0], ['Amount', 1]])
      };

      const regionStats = computeColumnStats(mockDataset, 0);
      expect(regionStats.distinct).toBe(3);
      expect(regionStats.blank).toBe(2);

      const amountStats = computeColumnStats(mockDataset, 1);
      expect(amountStats.distinct).toBe(4);
      expect(amountStats.blank).toBe(1);
    });

    it('handles empty or missing dataset columns gracefully', async () => {
      const { computeColumnStats } = await import('../../ui/export/consolidatedStats');
      const stats = computeColumnStats(undefined, 0);
      expect(stats.distinct).toBe(0);
      expect(stats.blank).toBe(0);
    });
  });

  describe('chunkVisuals for Landscape fit without clipping', () => {
    it('chunks visuals into batches of at most 4 per landscape page', async () => {
      const { chunkVisuals } = await import('../../ui/export/ConsolidatedReportDoc');
      const visuals = Array.from({ length: 9 }, (_, i) => ({
        id: `v${i}`,
        type: 'bar' as const,
        category: [],
        values: [],
        filters: [],
        format: {},
        layout: { x: 0, y: 0, w: 6, h: 4 }
      }));

      const chunks = chunkVisuals(visuals, 4);
      expect(chunks.length).toBe(3);
      expect(chunks[0].length).toBe(4);
      expect(chunks[1].length).toBe(4);
      expect(chunks[2].length).toBe(1);
    });
  });

  describe('buildVisualBatches for automated paper layout', () => {
    it('pairs 4 KPI cards and 2 charts on a single executive landscape page', async () => {
      const { buildVisualBatches } = await import('../../ui/export/ConsolidatedReportDoc');
      const cards: Visual[] = Array.from({ length: 4 }, (_, i) => ({
        id: `c${i}`,
        type: 'card' as const,
        category: [],
        values: [],
        filters: [],
        format: {},
        layout: { x: i * 3, y: 0, w: 3, h: 2 }
      }));
      const charts: Visual[] = Array.from({ length: 2 }, (_, i) => ({
        id: `ch${i}`,
        type: 'bar' as const,
        category: [],
        values: [],
        filters: [],
        format: {},
        layout: { x: i * 6, y: 2, w: 6, h: 4 }
      }));

      const batches = buildVisualBatches([...cards, ...charts]);
      expect(batches.length).toBe(1);
      expect(batches[0].cards.length).toBe(4);
      expect(batches[0].charts.length).toBe(2);
    });

    it('batches only cards in up to 8 cards per page', async () => {
      const { buildVisualBatches } = await import('../../ui/export/ConsolidatedReportDoc');
      const cards: Visual[] = Array.from({ length: 4 }, (_, i) => ({
        id: `c${i}`,
        type: 'kpi' as const,
        category: [],
        values: [],
        filters: [],
        format: {},
        layout: { x: i * 3, y: 0, w: 3, h: 2 }
      }));

      const batches = buildVisualBatches(cards);
      expect(batches.length).toBe(1);
      expect(batches[0].cards.length).toBe(4);
      expect(batches[0].charts.length).toBe(0);
    });
  });
});
