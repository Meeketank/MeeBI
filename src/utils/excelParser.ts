import * as XLSX from 'xlsx';
import { ParsedDebtData, ParsedSheet } from '../types/debt';

/**
 * Format Date objects cleanly. Resolves local timezone/midnight offsets from SheetJS parsing.
 */
export function formatExcelDate(date: any): string {
  if (!(date instanceof Date) || isNaN(date.getTime())) {
    return String(date || '').trim();
  }

  // Extract local date fields
  let year = date.getFullYear();
  let month = date.getMonth();
  let day = date.getDate();
  let hours = date.getHours();
  let minutes = date.getMinutes();

  // If local time is very close to next day's midnight (hours >= 22)
  if (hours >= 22) {
    const nextDay = new Date(date.getTime() + (24 - hours) * 60 * 60 * 1000 - minutes * 60 * 1000 + 10000);
    year = nextDay.getFullYear();
    month = nextDay.getMonth();
    day = nextDay.getDate();
  }

  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const monthName = months[month];
  const shortY = String(year).slice(-2);

  // If day is 1, it's a month column header or cell (e.g. Jan-72, Mar-25)
  if (day === 1) {
    return `${monthName}-${shortY}`;
  }
  
  // Otherwise, format as DD-MMM-YYYY
  return `${String(day).padStart(2, '0')}-${monthName}-${year}`;
}

/**
 * Clean cell values safely to avoid N/A, NaN, or formatting breakages.
 */
export function cleanCellValue(val: any): any {
  if (val === null || val === undefined) return 0;
  
  if (val instanceof Date) {
    return formatExcelDate(val);
  }
  
  if (typeof val === 'number') {
    return isNaN(val) ? 0 : val;
  }

  const str = String(val).trim();
  if (str === '' || str === '-' || str.toUpperCase() === 'N/A' || str.toUpperCase() === '#N/A' || str.toUpperCase() === 'NULL' || str.toUpperCase() === 'NONE') {
    return 0;
  }

  // Attempt numeric parse if string looks like numeric or formatted currency
  const cleanNumStr = str.replace(/,/g, '');
  if (!isNaN(Number(cleanNumStr)) && cleanNumStr !== '') {
    return Number(cleanNumStr);
  }

  return str;
}

/**
 * Intelligent header row detection. Grades first 45 rows on non-empty cell count
 * and financial keyword matches to find the true header row index.
 */
function findHeaderRowIndex(rows: any[][]): number {
  if (!rows || rows.length === 0) return 0;

  let bestIdx = 0;
  let maxScore = -1;

  const headerKeywords = [
    'company', 'bank', 'institution', 'outstanding', 'security', 'roi', 
    'currency', 'facility', 'sanctioned', 'disbursed', 'repayment', 
    'drawal', 'maturity', 'table', 'consolidation', 'broad category'
  ];

  const maxScan = Math.min(rows.length, 45);
  for (let i = 0; i < maxScan; i++) {
    const row = rows[i];
    if (!row || !Array.isArray(row)) continue;

    let textCellsCount = 0;
    let keywordScore = 0;

    for (const cell of row) {
      if (cell !== null && cell !== undefined) {
        const valStr = String(cell).trim().toLowerCase();
        if (valStr !== '' && valStr !== '0') {
          textCellsCount++;
          // Score keyword matches
          if (headerKeywords.some(keyword => valStr.includes(keyword))) {
            keywordScore += 3; // high weight for actual headers
          }
        }
      }
    }

    // Row Score: balance of keyword matches and overall string density
    const score = textCellsCount + keywordScore;

    if (score > maxScore && textCellsCount > 1) {
      maxScore = score;
      bestIdx = i;
    }
  }

  return bestIdx;
}

/**
 * Partition a raw grid into disjoint sub-tables by splitting on completely empty columns and rows.
 */
export function detectTableBlocks(rawRows: any[][]): any[][][] {
  if (!rawRows || rawRows.length === 0) return [];

  // Find column ranges that are not empty (contain at least 2 non-blank cells)
  const numCols = Math.max(...rawRows.map(r => r.length), 0);
  const nonEmptyColIndices: number[] = [];
  
  for (let c = 0; c < numCols; c++) {
    const nonBlankCount = rawRows.filter(r => r[c] !== null && r[c] !== undefined && String(r[c]).trim() !== '').length;
    const isColEmpty = nonBlankCount <= 1;
    if (!isColEmpty) {
      nonEmptyColIndices.push(c);
    }
  }

  if (nonEmptyColIndices.length === 0) return [];

  // Group columns into contiguous blocks
  const colBlocks: { start: number; end: number }[] = [];
  let currentStart = nonEmptyColIndices[0];
  
  for (let i = 1; i < nonEmptyColIndices.length; i++) {
    if (nonEmptyColIndices[i] !== nonEmptyColIndices[i - 1] + 1) {
      colBlocks.push({ start: currentStart, end: nonEmptyColIndices[i - 1] });
      currentStart = nonEmptyColIndices[i];
    }
  }
  colBlocks.push({ start: currentStart, end: nonEmptyColIndices[nonEmptyColIndices.length - 1] });

  const finalTables: any[][][] = [];

  // For each column block, split vertically on empty rows
  colBlocks.forEach(block => {
    const blockRows = rawRows.map(r => r.slice(block.start, block.end + 1));
    
    // Find row indices that are not empty within this column block
    const nonEmptyRowIndices: number[] = [];
    for (let r = 0; r < blockRows.length; r++) {
      const nonBlankCount = blockRows[r].filter(cell => cell !== null && cell !== undefined && String(cell).trim() !== '').length;
      const isRowEmpty = nonBlankCount <= 1;
      if (!isRowEmpty) {
        nonEmptyRowIndices.push(r);
      }
    }

    if (nonEmptyRowIndices.length === 0) return;

    // Group rows into contiguous blocks
    let rowStart = nonEmptyRowIndices[0];
    const rowBlocks: { start: number; end: number }[] = [];
    
    for (let i = 1; i < nonEmptyRowIndices.length; i++) {
      if (nonEmptyRowIndices[i] !== nonEmptyRowIndices[i - 1] + 1) {
        rowBlocks.push({ start: rowStart, end: nonEmptyRowIndices[i - 1] });
        rowStart = nonEmptyRowIndices[i];
      }
    }
    rowBlocks.push({ start: rowStart, end: nonEmptyRowIndices[nonEmptyRowIndices.length - 1] });

    // Extract each sub-grid
    rowBlocks.forEach(rb => {
      const subGrid = blockRows.slice(rb.start, rb.end + 1);
      // Only keep table if it has both rows and columns and has enough data rows
      if (subGrid.length > 1 && subGrid[0].length > 0) {
        finalTables.push(subGrid);
      }
    });
  });

  return finalTables;
}

/**
 * Parse a single contiguous grid matrix.
 */
export function parseSingleGrid(tableName: string, rawRows: any[][]): ParsedSheet {
  if (!rawRows || rawRows.length === 0) {
    return { name: tableName, headers: [], rows: [], numRows: 0, numCols: 0 };
  }

  const headerIdx = findHeaderRowIndex(rawRows);
  
  // Try to find a title in the rows above the header
  let customTitle = '';
  for (let i = 0; i < headerIdx; i++) {
    const row = rawRows[i];
    if (row) {
      const nonVal = row.find(cell => cell !== null && cell !== undefined && String(cell).trim() !== '');
      if (nonVal) {
        customTitle = String(nonVal).trim();
        break;
      }
    }
  }
  
  const finalName = customTitle ? customTitle : tableName;
  const headerRaw = rawRows[headerIdx] || [];

  const headers: string[] = [];
  const nameCounts: Record<string, number> = {};

  for (let c = 0; c < headerRaw.length; c++) {
    const rawVal = headerRaw[c];
    let colName = '';

    if (rawVal instanceof Date) {
      colName = formatExcelDate(rawVal);
    } else if (rawVal !== null && rawVal !== undefined) {
      colName = String(rawVal).trim();
    }

    if (colName === '') {
      colName = `Column_${c + 1}`;
    }

    if (nameCounts[colName]) {
      nameCounts[colName]++;
      headers.push(`${colName}_${nameCounts[colName]}`);
    } else {
      nameCounts[colName] = 1;
      headers.push(colName);
    }
  }

  const dataRows: Record<string, any>[] = [];

  for (let r = headerIdx + 1; r < rawRows.length; r++) {
    const rowRaw = rawRows[r];
    if (!rowRaw || !Array.isArray(rowRaw)) continue;

    const hasData = rowRaw.some(cell => cell !== null && cell !== undefined && String(cell).trim() !== '');
    if (!hasData) continue;

    const rowObj: Record<string, any> = {};
    for (let c = 0; c < headers.length; c++) {
      const colName = headers[c];
      const cellVal = c < rowRaw.length ? rowRaw[c] : null;
      rowObj[colName] = cleanCellValue(cellVal);
    }
    dataRows.push(rowObj);
  }

  return {
    name: finalName,
    headers,
    rows: dataRows,
    numRows: dataRows.length,
    numCols: headers.length
  };
}

/**
 * Parse a raw matrix sheet into a clean ParsedSheet object, splitting multi-table sheets.
 */
export function parseSheetMatrix(sheetName: string, rawRows: any[][]): ParsedSheet {
  if (!rawRows || rawRows.length === 0) {
    return { name: sheetName, headers: [], rows: [], numRows: 0, numCols: 0 };
  }

  const blocks = detectTableBlocks(rawRows);
  
  if (blocks.length <= 1) {
    return parseSingleGrid(sheetName, blocks[0] || rawRows);
  }

  // Parse each block as a sub-table
  const parsedTables = blocks.map((block, idx) => {
    return parseSingleGrid(`${sheetName} - Table ${idx + 1}`, block);
  });

  return {
    name: sheetName,
    headers: parsedTables[0].headers,
    rows: parsedTables[0].rows,
    numRows: parsedTables[0].numRows,
    numCols: parsedTables[0].numCols,
    tables: parsedTables
  };
}

/**
 * Main parser function to parse an ArrayBuffer / File of an Excel workbook (.xlsx).
 */
export function parseWorkbookData(arrayBuffer: ArrayBuffer, fileName: string = 'debt_data.xlsx'): ParsedDebtData {
  const wb = XLSX.read(arrayBuffer, { type: 'array', cellDates: true });
  
  const parsedSheets: Record<string, ParsedSheet> = {};
  
  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    const rawMatrix = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1, defval: null });
    const parsed = parseSheetMatrix(name, rawMatrix);
    parsedSheets[name] = parsed;
  }

  // Find sheet names matching Master, Inputs, Repayment (case-insensitive & whitespace tolerant)
  let masterSheet: ParsedSheet | undefined;
  let inputsSheet: ParsedSheet | undefined;
  let repaymentSheet: ParsedSheet | undefined;
  const extraSheets: Record<string, ParsedSheet> = {};

  for (const sName of Object.keys(parsedSheets)) {
    const cleanName = sName.toLowerCase().replace(/[^a-z0-9]/g, '');
    if (!masterSheet && (cleanName.includes('master') || cleanName.includes('mis'))) {
      masterSheet = parsedSheets[sName];
    } else if (!inputsSheet && (cleanName.includes('input') || cleanName.includes('inputs'))) {
      inputsSheet = parsedSheets[sName];
    } else if (!repaymentSheet && (cleanName.includes('repay') || cleanName.includes('repayment'))) {
      repaymentSheet = parsedSheets[sName];
    } else {
      extraSheets[sName] = parsedSheets[sName];
    }
  }

  // Fallbacks if not matched by name
  const sheetKeys = Object.keys(parsedSheets);
  if (!masterSheet && sheetKeys.length > 0) masterSheet = parsedSheets[sheetKeys[0]];
  if (!inputsSheet && sheetKeys.length > 1) inputsSheet = parsedSheets[sheetKeys[1]];
  if (!repaymentSheet && sheetKeys.length > 2) repaymentSheet = parsedSheets[sheetKeys[2]];

  const emptySheet = (name: string): ParsedSheet => ({
    name,
    headers: [],
    rows: [],
    numRows: 0,
    numCols: 0
  });

  return {
    Master: masterSheet || emptySheet('Master'),
    Inputs: inputsSheet || emptySheet('Inputs'),
    Repayment: repaymentSheet || emptySheet('Repayment'),
    extraSheets,
    fileName,
    lastUpdated: new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' })
  };
}

/**
 * Flexible Column Name Finder (matches exact name or normalized lower-case without spaces/dashes).
 */
export function getValueByFlexibleKey(row: Record<string, any>, possibleKeys: string[]): any {
  if (!row) return 0;

  // 1. Direct key lookup
  for (const pk of possibleKeys) {
    if (pk in row) return row[pk];
  }

  // 2. Normalized key lookup
  const rowKeys = Object.keys(row);
  for (const pk of possibleKeys) {
    const normPk = pk.toLowerCase().replace(/[^a-z0-9]/g, '');
    const matchedKey = rowKeys.find(rk => rk.toLowerCase().replace(/[^a-z0-9]/g, '') === normPk);
    if (matchedKey && row[matchedKey] !== undefined) {
      return row[matchedKey];
    }
  }

  return 0;
}
