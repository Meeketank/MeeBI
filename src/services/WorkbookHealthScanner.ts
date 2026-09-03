export interface HealthIssue {
  id: string;
  type: 'circular_ref' | 'hardcoded_in_formula' | 'inconsistent_formula' | 'volatile_formula' | 'broken_reference';
  severity: 'high' | 'medium' | 'low';
  location: string; // e.g. "B5"
  message: string;
  recommendation: string;
}

export interface HealthScanResult {
  score: number; // 0 - 100
  grade: 'A+' | 'A' | 'B' | 'C' | 'D' | 'F';
  issues: HealthIssue[];
  metrics: {
    totalFormulas: number;
    hardcodedCount: number;
    volatileCount: number;
    inconsistentCount: number;
    circularCount: number;
  };
}

export function scanWorkbookHealth(
  rows: Record<string, any>[],
  cellEdits: Record<number, Record<string, any>>,
  headers: string[]
): HealthScanResult {
  const issues: HealthIssue[] = [];
  let totalFormulas = 0;
  let hardcodedCount = 0;
  let volatileCount = 0;
  let inconsistentCount = 0;
  let circularCount = 0;

  const colLetter = (idx: number) => String.fromCharCode(65 + idx);

  // Scan cells across rows and headers
  rows.forEach((row, rIdx) => {
    headers.forEach((h, cIdx) => {
      const globalRowIdx = rIdx;
      const cellVal = cellEdits[globalRowIdx]?.[h] !== undefined ? cellEdits[globalRowIdx][h] : row[h];
      const cellAddr = `${colLetter(cIdx)}${rIdx + 1}`;

      if (typeof cellVal === 'string' && cellVal.startsWith('=')) {
        totalFormulas++;

        // 1. Check circular reference (cell referencing its own address)
        if (cellVal.toUpperCase().includes(cellAddr)) {
          circularCount++;
          issues.push({
            id: `circ_${cellAddr}`,
            type: 'circular_ref',
            severity: 'high',
            location: cellAddr,
            message: `Circular reference detected in cell ${cellAddr}`,
            recommendation: `Remove reference to ${cellAddr} inside its own formula to prevent infinite calculation loops.`
          });
        }

        // 2. Check hardcoded numbers inside formula (e.g. =A1*1.05 or =SUM(B1:B10)+500)
        if (/[\+\-\*\/]\s*\d+(\.\d+)?/.test(cellVal) && !cellVal.includes('0.0') && !cellVal.includes('100')) {
          hardcodedCount++;
          issues.push({
            id: `hard_${cellAddr}`,
            type: 'hardcoded_in_formula',
            severity: 'medium',
            location: cellAddr,
            message: `Hardcoded constant value found in formula: "${cellVal}"`,
            recommendation: `Move hardcoded number to an input/assumption cell and reference it dynamically.`
          });
        }

        // 3. Check volatile formulas
        if (/=(NOW|TODAY|RAND|RANDBETWEEN)\(/i.test(cellVal)) {
          volatileCount++;
          issues.push({
            id: `vol_${cellAddr}`,
            type: 'volatile_formula',
            severity: 'low',
            location: cellAddr,
            message: `Volatile function used in formula: "${cellVal}"`,
            recommendation: `Volatile functions recalculate on every grid change; use static date/number references where possible.`
          });
        }

        // 4. Check formula inconsistency with adjacent cell above
        if (rIdx > 0) {
          const aboveVal = cellEdits[rIdx - 1]?.[h] !== undefined ? cellEdits[rIdx - 1][h] : rows[rIdx - 1]?.[h];
          if (typeof aboveVal === 'string' && aboveVal.startsWith('=')) {
            const patternCurr = cellVal.replace(/[A-Z]+\d+/g, 'REF');
            const patternAbove = aboveVal.replace(/[A-Z]+\d+/g, 'REF');
            if (patternCurr !== patternAbove) {
              inconsistentCount++;
              issues.push({
                id: `incons_${cellAddr}`,
                type: 'inconsistent_formula',
                severity: 'medium',
                location: cellAddr,
                message: `Inconsistent formula pattern compared to row above (${colLetter(cIdx)}${rIdx})`,
                recommendation: `Align formula pattern with adjacent rows or double-check sign operators (+/-).`
              });
            }
          }
        }
      }
    });
  });

  // Calculate composite Health Score (0-100)
  let score = 100;
  score -= circularCount * 25;
  score -= hardcodedCount * 4;
  score -= inconsistentCount * 5;
  score -= volatileCount * 2;
  score = Math.max(0, Math.min(100, Math.round(score)));

  let grade: 'A+' | 'A' | 'B' | 'C' | 'D' | 'F' = 'A+';
  if (score >= 95) grade = 'A+';
  else if (score >= 85) grade = 'A';
  else if (score >= 70) grade = 'B';
  else if (score >= 55) grade = 'C';
  else if (score >= 40) grade = 'D';
  else grade = 'F';

  return {
    score,
    grade,
    issues,
    metrics: {
      totalFormulas,
      hardcodedCount,
      volatileCount,
      inconsistentCount,
      circularCount
    }
  };
}
