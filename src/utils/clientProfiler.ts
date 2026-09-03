import * as XLSX from 'xlsx';
import { parseWorkbookData } from './excelParser';

export interface ClientProfileCol {
  data_type: string;
  classification: 'Measure' | 'Dimension';
  missing_pct: number;
  cardinality: number;
  stats?: { min?: number; max?: number; mean?: number; sum?: number };
  unique_values?: string[];
}

export interface ClientProfileResult {
  schema: Record<string, ClientProfileCol>;
  semantic_mappings: Record<string, { suggested_concept: string; confidence: number; matched_alias: string; status: string }>;
}

export function profileColumnClientSide(h: string, colVals: any[]): ClientProfileCol {
  const nonNulls = colVals.filter(v => v !== null && v !== undefined && String(v).trim() !== '' && String(v).trim() !== '-');
  const total = colVals.length || 1;
  const missing_pct = Math.round(((total - nonNulls.length) / total) * 100);
  const uniqueValsSet = new Set(nonNulls.map(v => String(v).trim()));
  const cardinality = uniqueValsSet.size;
  const cardinality_pct = (cardinality / Math.max(1, nonNulls.length)) * 100;

  // Check numeric
  const numVals = nonNulls.map(v => Number(String(v).replace(/,/g, ''))).filter(n => !isNaN(n) && isFinite(n));

  // Check date
  const isDateHeader = /date|day|month|year|maturity|disbursed|sanctioned|period/i.test(h);
  const dateVals = nonNulls.filter(v => /^\d{4}[-/]\d{2}[-/]\d{2}|^\d{1,2}[-/][A-Za-z]{3}[-/]\d{2,4}|^[A-Za-z]{3}-\d{2,4}/.test(String(v)));

  if (numVals.length > 0 && numVals.length / Math.max(1, nonNulls.length) > 0.6) {
    const sum = numVals.reduce((a, b) => a + b, 0);
    const min = Math.min(...numVals);
    const max = Math.max(...numVals);
    const mean = sum / numVals.length;

    const isCurrency = /amount|sanctioned|disbursed|outstanding|balance|repayment|interest|principal|fee|limit/i.test(h);
    const isRate = /roi|rate|interest_rate|percentage|yield|coupon|margin/i.test(h);
    const data_type = isRate ? 'Percentage' : isCurrency ? 'Currency' : 'Numeric';

    return {
      data_type,
      classification: 'Measure',
      missing_pct,
      cardinality,
      stats: { min, max, mean, sum }
    };
  }

  if (isDateHeader || (dateVals.length > 0 && dateVals.length / Math.max(1, nonNulls.length) > 0.5)) {
    return {
      data_type: 'Date',
      classification: 'Dimension',
      missing_pct,
      cardinality,
      unique_values: Array.from(uniqueValsSet).slice(0, 20)
    };
  }

  const hLower = h.toLowerCase();
  if (cardinality_pct >= 90 && cardinality > 10 && (hLower.includes('id') || hLower.includes('code') || hLower.includes('no') || hLower.includes('ref'))) {
    return {
      data_type: 'Identifier',
      classification: 'Dimension',
      missing_pct,
      cardinality
    };
  }

  if (cardinality_pct < 25 || cardinality < 30) {
    return {
      data_type: 'Categorical',
      classification: 'Dimension',
      missing_pct,
      cardinality,
      unique_values: Array.from(uniqueValsSet).slice(0, 20)
    };
  }

  return {
    data_type: 'Text',
    classification: 'Dimension',
    missing_pct,
    cardinality
  };
}

export function profileTableClientSide(headers: string[], rows: any[]): ClientProfileResult {
  const schema: Record<string, ClientProfileCol> = {};
  const semantic_mappings: Record<string, { suggested_concept: string; confidence: number; matched_alias: string; status: string }> = {};

  const CONCEPT_KEYWORDS: Record<string, string[]> = {
    'lender_name': ['bank', 'institution', 'lender', 'financial institution', 'borrower'],
    'sanctioned_amount': ['sanctioned', 'facility amount', 'limit', 'sanctioned limit'],
    'outstanding_amount': ['outstanding', 'os', 'balance', 'closing balance', 'pos'],
    'interest_rate': ['roi', 'rate', 'interest rate', 'coupon', 'yield'],
    'maturity_date': ['maturity', 'due date', 'final maturity'],
    'facility_type': ['facility', 'loan type', 'product', 'type of facility']
  };

  headers.forEach(h => {
    const colVals = rows.map(r => r[h]);
    schema[h] = profileColumnClientSide(h, colVals);

    const hLower = h.toLowerCase().trim();
    let bestMatch = '';
    let bestConf = 0;

    for (const [concept, keywords] of Object.entries(CONCEPT_KEYWORDS)) {
      for (const kw of keywords) {
        if (hLower.includes(kw)) {
          const conf = hLower === kw ? 0.95 : 0.85;
          if (conf > bestConf) {
            bestConf = conf;
            bestMatch = concept;
          }
        }
      }
    }

    if (bestMatch && bestConf > 0.7) {
      semantic_mappings[h] = {
        suggested_concept: bestMatch,
        confidence: bestConf,
        matched_alias: h,
        status: 'possible_match'
      };
    } else {
      semantic_mappings[h] = {
        suggested_concept: 'unmapped',
        confidence: 0,
        matched_alias: '',
        status: 'unmapped'
      };
    }
  });

  return { schema, semantic_mappings };
}

export async function processFileClientSide(file: File): Promise<any> {
  const arrayBuffer = await file.arrayBuffer();
  const wb = XLSX.read(arrayBuffer, { type: 'array', cellDates: true, cellFormula: true });

  const tables: Record<string, any[]> = {};
  const sheets_detected: string[] = wb.SheetNames || [];

  sheets_detected.forEach(sheetName => {
    const ws = wb.Sheets[sheetName];
    if (!ws) return;

    const rawRows: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    if (!rawRows || rawRows.length === 0) return;

    let headerIdx = 0;
    for (let i = 0; i < Math.min(rawRows.length, 30); i++) {
      if (Array.isArray(rawRows[i]) && rawRows[i].filter(cell => cell !== null && cell !== undefined && String(cell).trim() !== '').length > 1) {
        headerIdx = i;
        break;
      }
    }

    const rawHeaders = (rawRows[headerIdx] || []).map((h: any, ci: number) => {
      const str = String(h || '').trim();
      return str || `Col_${ci + 1}`;
    });

    const headers: string[] = [];
    const seen = new Set<string>();
    rawHeaders.forEach((h: string) => {
      let uniqueName = h;
      let count = 1;
      while (seen.has(uniqueName)) {
        uniqueName = `${h}_${count++}`;
      }
      seen.add(uniqueName);
      headers.push(uniqueName);
    });

    const dataRows: any[] = [];
    for (let i = headerIdx + 1; i < rawRows.length; i++) {
      const rowArr = rawRows[i];
      if (!Array.isArray(rowArr)) continue;
      const rowObj: Record<string, any> = {};
      let hasData = false;
      headers.forEach((h, ci) => {
        const val = rowArr[ci];
        if (val !== null && val !== undefined && String(val).trim() !== '') {
          hasData = true;
        }
        rowObj[h] = val != null ? val : '';
      });
      if (hasData) {
        dataRows.push(rowObj);
      }
    }

    const tableId = `${sheetName.toLowerCase().replace(/[^a-z0-9]/g, '_')}_t1`;
    tables[sheetName] = [{
      table_id: tableId,
      sheet_name: sheetName,
      table_name: `${sheetName} Table`,
      headers,
      all_rows: dataRows,
      row_count: dataRows.length,
      col_count: headers.length
    }];
  });

  return {
    filename: file.name,
    sheets_detected,
    tables,
    relationships: []
  };
}
