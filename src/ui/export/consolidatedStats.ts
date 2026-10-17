import type { Dataset, Model } from '../../engine/model';
import type { Workbook } from '../../engine/types';

export interface ColumnStat {
  name: string;
  type: string;
  format: string;
  distinct: number;
  blank: number;
}

/**
 * Calculates distinct non-blank count and blank count for a dataset column.
 * Blank counts include null, undefined, and empty string ("").
 */
export function computeColumnStats(ds: Dataset | undefined, colIdx: number): { distinct: number; blank: number } {
  if (!ds || !ds.cols || !ds.cols[colIdx]) {
    return { distinct: 0, blank: ds?.rowCount ?? 0 };
  }
  const col = ds.cols[colIdx];
  let blank = 0;
  const distinctSet = new Set<unknown>();
  const len = col.length;
  // Compute up to 100,000 values in milliseconds
  const scanLimit = Math.min(len, 100000);
  for (let r = 0; r < scanLimit; r++) {
    const v = col[r];
    if (v === null || v === undefined || v === '') {
      blank++;
    } else {
      distinctSet.add(v);
    }
  }
  // If the dataset rowCount exceeds loaded array length, add difference to blank
  if (ds.rowCount > len) {
    blank += (ds.rowCount - len);
  }
  return {
    distinct: distinctSet.size,
    blank,
  };
}

export interface ModelHealthSummary {
  totalTables: number;
  totalColumns: number;
  totalRows: number;
  totalRelationships: number;
  totalMeasures: number;
  totalPivots: number;
  totalVisuals: number;
  totalCells: number;
  totalBlankCells: number;
  dataQualityScore: number; // percentage (0-100)
}

export function computeModelHealth(wb: Workbook, model: Model): ModelHealthSummary {
  const totalTables = wb.tables.length;
  const totalRelationships = wb.relationships?.length ?? 0;
  const totalMeasures = wb.measures?.length ?? 0;
  const totalPivots = wb.pivots.length;
  const totalVisuals = wb.reports.reduce((acc, r) => acc + (r.pages?.reduce((pAcc, p) => pAcc + (p.visuals?.length ?? 0), 0) ?? 0), 0);

  let totalColumns = 0;
  let totalRows = 0;
  let totalCells = 0;
  let totalBlankCells = 0;

  for (const t of wb.tables) {
    const ds = model.dataset(t.id);
    if (ds) {
      const rowCount = ds.rowCount;
      const colCount = ds.headers.length;
      totalColumns += colCount;
      totalRows += rowCount;
      const tableCells = rowCount * colCount;
      totalCells += tableCells;

      for (let i = 0; i < colCount; i++) {
        const stats = computeColumnStats(ds, i);
        totalBlankCells += stats.blank;
      }
    }
  }

  const validCells = Math.max(0, totalCells - totalBlankCells);
  const dataQualityScore = totalCells > 0 ? Math.round((validCells / totalCells) * 100) : 100;

  return {
    totalTables,
    totalColumns,
    totalRows,
    totalRelationships,
    totalMeasures,
    totalPivots,
    totalVisuals,
    totalCells,
    totalBlankCells,
    dataQualityScore,
  };
}
