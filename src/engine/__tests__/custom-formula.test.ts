import { describe, it, expect } from 'vitest';
import {
  parseCustomFormulaExpression,
  buildCustomFormulaExpression,
  parseSelectionRows,
  evaluateCustomFormula,
  exportTankBlob,
  importTankBuffer,
  findColumnMeta,
  TANK_MAGIC
} from '../customFormula';
import type { CustomFormula, Table } from '../types';
import { createWorkbook, createSheet } from '../workbook';
import { CalcEngine } from '../calc';
import { Model } from '../model';

describe('Custom Cross-Sheet Formulas', () => {
  it('parses custom formula expressions with cross-sheet references and R / ranges', () => {
    const expr = '=MyROI({sheet1[Cash], R}, {sheet2[Debt], R})';
    const parsed = parseCustomFormulaExpression(expr);
    expect(parsed).not.toBeNull();
    expect(parsed!.name).toBe('MyROI');
    expect(parsed!.params).toHaveLength(2);
    expect(parsed!.params[0]).toEqual({
      sheetOrTable: 'sheet1',
      column: 'Cash',
      selection: 'R',
    });
    expect(parsed!.params[1]).toEqual({
      sheetOrTable: 'sheet2',
      column: 'Debt',
      selection: 'R',
    });
  });

  it('parses expressions with cell ranges and cell lists', () => {
    const expr = '=NetMargin({Sales[Revenue], A1:A17}, {Sales[Cost], A1, A7, A10})';
    const parsed = parseCustomFormulaExpression(expr);
    expect(parsed).not.toBeNull();
    expect(parsed!.name).toBe('NetMargin');
    expect(parsed!.params[0].selection).toBe('A1:A17');
    expect(parsed!.params[1].selection).toBe('A1, A7, A10');
  });

  it('builds formatted formula expression strings', () => {
    const str = buildCustomFormulaExpression('MyROI', [
      { sheetOrTable: 'sheet1', column: 'Cash', selection: 'R' },
      { sheetOrTable: 'sheet2', column: 'Debt', selection: 'R' }
    ]);
    expect(str).toBe('=MyROI({sheet1[Cash], R}, {sheet2[Debt], R})');
  });

  it('parses selection rows correctly', () => {
    expect(parseSelectionRows('R', 5)).toEqual([0, 1, 2, 3, 4]);
    expect(parseSelectionRows('A1:A3', 10)).toEqual([0, 1, 2]);
    expect(parseSelectionRows('A1, A4, A7', 10)).toEqual([0, 3, 6]);
  });

  it('evaluates divide/ratio across mock datasets', () => {
    let wb = createWorkbook('Test');
    const s1 = createSheet('sheet1', [['Cash'], [1000], [2500], [5000]]);
    const s2 = createSheet('sheet2', [['Debt'], [500], [5000], [2000]]);
    const table1: Table = {
      id: 't1',
      name: 'sheet1',
      sheetId: s1.id,
      headerRow: 0,
      c1: 0,
      c2: 0,
      endRow: 3,
    };
    const table2: Table = {
      id: 't2',
      name: 'sheet2',
      sheetId: s2.id,
      headerRow: 0,
      c1: 0,
      c2: 0,
      endRow: 3,
    };
    wb = {
      ...wb,
      sheets: [s1, s2],
      tables: [table1, table2],
    };

    const engine = new CalcEngine(wb);
    const model = new Model(wb, engine);
    // Mock dataset in model
    const ds1 = {
      table: table1,
      headers: ['Cash'],
      cols: [[1000, 2500, 5000]],
      types: ['number' as const],
      formats: ['General'],
      rowCount: 3,
      colIndex: new Map([['cash', 0]]),
    };
    const ds2 = {
      table: table2,
      headers: ['Debt'],
      cols: [[500, 5000, 2000]],
      types: ['number' as const],
      formats: ['General'],
      rowCount: 3,
      colIndex: new Map([['debt', 0]]),
    };
    (model as any).dataset = (id: string) => (id === 't1' ? ds1 : id === 't2' ? ds2 : null);

    const formula: CustomFormula = {
      id: 'f1',
      name: 'MyROI',
      fn: 'divide',
      rawExpression: '=MyROI({sheet1[Cash], R}, {sheet2[Debt], R})',
      params: [
        { sheetOrTable: 'sheet1', column: 'Cash', selection: 'R' },
        { sheetOrTable: 'sheet2', column: 'Debt', selection: 'R' },
      ],
    };

    const res = evaluateCustomFormula(formula, wb, model);
    expect(res.success).toBe(true);
    expect(res.values).toEqual([2, 0.5, 2.5]);
  });

  it('evaluates sum of entire column on Col 1 and sum of entire column on Col 2', () => {
    let wb = createWorkbook('Test');
    const s1 = createSheet('sheet1', [['Cash'], [1000], [2500], [5000]]);
    const s2 = createSheet('sheet2', [['Debt'], [500], [5000], [2000]]);
    const table1: Table = { id: 't1', name: 'sheet1', sheetId: s1.id, headerRow: 0, c1: 0, c2: 0, endRow: 3 };
    const table2: Table = { id: 't2', name: 'sheet2', sheetId: s2.id, headerRow: 0, c1: 0, c2: 0, endRow: 3 };
    wb = { ...wb, sheets: [s1, s2], tables: [table1, table2] };
    const engine = new CalcEngine(wb);
    const model = new Model(wb, engine);
    const ds1 = { table: table1, headers: ['Cash'], cols: [[1000, 2500, 5000]], types: ['number' as const], formats: ['General'], rowCount: 3, colIndex: new Map([['cash', 0]]) };
    const ds2 = { table: table2, headers: ['Debt'], cols: [[500, 5000, 2000]], types: ['number' as const], formats: ['General'], rowCount: 3, colIndex: new Map([['debt', 0]]) };
    (model as any).dataset = (id: string) => (id === 't1' ? ds1 : id === 't2' ? ds2 : null);

    // Sum(Cash) = 8500, Sum(Debt) = 7500. Divide = 8500 / 7500 = 1.1333
    const formula: CustomFormula = {
      id: 'f_sum_ratio',
      name: 'TotalROI',
      fn: 'divide',
      rawExpression: '=TotalROI({sheet1[Cash], SUM}, {sheet2[Debt], SUM})',
      params: [
        { sheetOrTable: 'sheet1', column: 'Cash', selection: 'SUM' },
        { sheetOrTable: 'sheet2', column: 'Debt', selection: 'SUM' },
      ],
    };

    const res = evaluateCustomFormula(formula, wb, model);
    expect(res.success).toBe(true);
    expect(res.isScalar).toBe(true);
    expect(res.rowCount).toBe(1);
    expect(res.scalarResult).toBe(1.1333);
    expect(res.values).toEqual([1.1333]);

    // Combination 2: Single cell / aggregate on col 1 divided by multiple rows on col 2
    // Cash total = 8500. Debt rows = [500, 5000, 2000].
    // 8500 / 500 = 17, 8500 / 5000 = 1.7, 8500 / 2000 = 4.25
    const f2: CustomFormula = {
      id: 'f_scalar_over_rows',
      name: 'TotalOverRows',
      fn: 'divide',
      rawExpression: '=TotalOverRows({sheet1[Cash], SUM}, {sheet2[Debt], R})',
      params: [
        { sheetOrTable: 'sheet1', column: 'Cash', selection: 'SUM' },
        { sheetOrTable: 'sheet2', column: 'Debt', selection: 'R' },
      ],
    };
    const res2 = evaluateCustomFormula(f2, wb, model);
    expect(res2.success).toBe(true);
    expect(res2.isScalar).toBeFalsy();
    expect(res2.values).toEqual([17, 1.7, 4.25]);
  });

  it('evaluates colSumAdd and row divided by column sum', () => {
    let wb = createWorkbook('Test');
    const s1 = createSheet('sheet1', [['Cash'], [1000], [2500], [5000]]);
    const s2 = createSheet('sheet2', [['Debt'], [500], [5000], [2000]]);
    const table1: Table = { id: 't1', name: 'sheet1', sheetId: s1.id, headerRow: 0, c1: 0, c2: 0, endRow: 3 };
    const table2: Table = { id: 't2', name: 'sheet2', sheetId: s2.id, headerRow: 0, c1: 0, c2: 0, endRow: 3 };
    wb = { ...wb, sheets: [s1, s2], tables: [table1, table2] };
    const engine = new CalcEngine(wb);
    const model = new Model(wb, engine);
    const ds1 = { table: table1, headers: ['Cash'], cols: [[1000, 2500, 5000]], types: ['number' as const], formats: ['General'], rowCount: 3, colIndex: new Map([['cash', 0]]) };
    const ds2 = { table: table2, headers: ['Debt'], cols: [[500, 5000, 2000]], types: ['number' as const], formats: ['General'], rowCount: 3, colIndex: new Map([['debt', 0]]) };
    (model as any).dataset = (id: string) => (id === 't1' ? ds1 : id === 't2' ? ds2 : null);

    // colSumAdd: Sum(Cash) + Sum(Debt) = 8500 + 7500 = 16000
    const sumAddFormula: CustomFormula = {
      id: 'f_sum_add',
      name: 'TotalCombined',
      fn: 'colSumAdd',
      rawExpression: '=TotalCombined({sheet1[Cash], SUM}, {sheet2[Debt], SUM})',
      params: [
        { sheetOrTable: 'sheet1', column: 'Cash', selection: 'SUM' },
        { sheetOrTable: 'sheet2', column: 'Debt', selection: 'SUM' },
      ],
    };
    const addRes = evaluateCustomFormula(sumAddFormula, wb, model);
    expect(addRes.success).toBe(true);
    expect(addRes.values[0]).toBe(16000);

    // Row-by-row Cash divided by total Sum(Debt) = 7500
    // 1000 / 7500 = 0.1333, 2500 / 7500 = 0.3333, 5000 / 7500 = 0.6667
    const shareFormula: CustomFormula = {
      id: 'f_share',
      name: 'CashShareOfDebt',
      fn: 'divide',
      rawExpression: '=CashShareOfDebt({sheet1[Cash], R}, {sheet2[Debt], SUM})',
      params: [
        { sheetOrTable: 'sheet1', column: 'Cash', selection: 'R' },
        { sheetOrTable: 'sheet2', column: 'Debt', selection: 'SUM' },
      ],
    };
    const shareRes = evaluateCustomFormula(shareFormula, wb, model);
    expect(shareRes.success).toBe(true);
    expect(shareRes.values).toEqual([0.1333, 0.3333, 0.6667]);
  });

  describe('Confidential .tank Encryption and Binary Obfuscation', () => {
    it('exports to a confidential binary format with magic header and zero plain English text', async () => {
      const formulas: CustomFormula[] = [
        {
          id: 'cf_roi',
          name: 'MyRoI',
          fn: 'divide',
          rawExpression: '=MyROI({sheet1[Cash], R}, {sheet2[Debt], R})',
          params: [
            { sheetOrTable: 'sheet1', column: 'Cash', selection: 'R' },
            { sheetOrTable: 'sheet2', column: 'Debt', selection: 'R' },
          ],
          outputColumn: 'MyRoI',
        },
      ];

      const blob = exportTankBlob(formulas);
      expect(blob.size).toBeGreaterThan(TANK_MAGIC.length + 4);

      const buffer = await blob.arrayBuffer();
      const bytes = new Uint8Array(buffer);

      // Verify magic bytes
      for (let i = 0; i < TANK_MAGIC.length; i++) {
        expect(bytes[i]).toBe(TANK_MAGIC[i]);
      }

      // Verify that plain text words DO NOT appear in the encrypted payload
      // (Notepad/Word cannot read formula names, JSON keys, or English text)
      const rawText = new TextDecoder().decode(bytes);
      expect(rawText.includes('MyRoI')).toBe(false);
      expect(rawText.includes('Cash')).toBe(false);
      expect(rawText.includes('Debt')).toBe(false);
      expect(rawText.includes('divide')).toBe(false);
      expect(rawText.includes('"formulas"')).toBe(false);
    });

    it('successfully imports and decrypts .tank container back to accurate formula definitions', async () => {
      const originalFormulas: CustomFormula[] = [
        {
          id: 'cf_1',
          name: 'MyRoI',
          fn: 'divide',
          rawExpression: '=MyROI({sheet1[Cash], R}, {sheet2[Debt], R})',
          params: [
            { sheetOrTable: 'sheet1', column: 'Cash', selection: 'R' },
            { sheetOrTable: 'sheet2', column: 'Debt', selection: 'R' },
          ],
          outputColumn: 'MyRoI',
        },
        {
          id: 'cf_2',
          name: 'TotalAssetTurnover',
          fn: 'ratio',
          rawExpression: '=TotalAssetTurnover({RevenueSheet[Sales], R}, {BalanceSheet[Assets], R})',
          params: [
            { sheetOrTable: 'RevenueSheet', column: 'Sales', selection: 'R' },
            { sheetOrTable: 'BalanceSheet', column: 'Assets', selection: 'R' },
          ],
          outputColumn: 'Turnover',
        },
      ];

      const blob = exportTankBlob(originalFormulas);
      const buffer = await blob.arrayBuffer();

      const imported = importTankBuffer(buffer);
      expect(imported.success).toBe(true);
      expect(imported.formulas).toHaveLength(2);
      expect(imported.formulas![0].name).toBe('MyRoI');
      expect(imported.formulas![0].rawExpression).toBe('=MyROI({sheet1[Cash], R}, {sheet2[Debt], R})');
      expect(imported.formulas![1].name).toBe('TotalAssetTurnover');
    });

    it('rejects invalid or corrupted files with clear error', () => {
      const corruptBuffer = new Uint8Array([0x00, 0x01, 0x02, 0x03]).buffer;
      const res = importTankBuffer(corruptBuffer);
      expect(res.success).toBe(false);
      expect(res.error).toBeDefined();
    });
  });

  describe('Column Letter & Range Detection (findColumnMeta)', () => {
    it('accurately identifies column letter G for 7th column (Order ID) in table', () => {
      let wb = createWorkbook('SalesDB');
      // Sheet with Region (A), Country (B), Item Type (C), Sales Channel (D), Order Priority (E), Order Date (F), Order ID (G)
      const headers = ['Region', 'Country', 'Item Type', 'Sales Channel', 'Order Priority', 'Order Date', 'Order ID'];
      const dataRows = Array.from({ length: 16 }, (_, i) => [
        'Europe', 'France', 'Office Supplies', 'Online', 'H', '2020-01-01', 100000 + i
      ]);
      const sh = createSheet('t_5m_sales_records', [headers, ...dataRows]);
      wb = { ...wb, sheets: [sh] };

      const table: Table = {
        id: 't_sales',
        name: 't_5m_sales_records',
        sheetId: sh.id,
        c1: 0,
        headerRow: 0,
        endRow: 16,
        c2: 6,
      };
      wb = { ...wb, tables: [table] };

      const engine = new CalcEngine(wb);
      const model = new Model(wb, engine);

      const meta = findColumnMeta(wb, model, 't_5m_sales_records', 'Order ID');
      expect(meta.colLetter).toBe('G');
      expect(meta.colIndex).toBe(6);
      expect(meta.startRow).toBe(2);
      expect(meta.endRow).toBe(17);
      expect(meta.defaultRange).toBe('G2:G17');
      expect(meta.defaultCells).toBe('G2, G5, G8');
    });

    it('accurately identifies column letters for big table schema', () => {
      let wb = createWorkbook('BigDB');
      const table: Table = {
        id: 'big_t',
        name: 'BigSales',
        sheetId: 'sh1',
        c1: 0,
        headerRow: 0,
        endRow: 100,
        c2: 7,
        big: {
          kind: 'parquet',
          fileName: 'sales.parquet',
          view: 'v_big',
          rows: 50000,
          columns: [
            { name: 'ColA', type: 'VARCHAR' }, // index 0 -> A
            { name: 'ColB', type: 'VARCHAR' }, // index 1 -> B
            { name: 'ColC', type: 'VARCHAR' }, // index 2 -> C
            { name: 'ColD', type: 'VARCHAR' }, // index 3 -> D
            { name: 'ColE', type: 'VARCHAR' }, // index 4 -> E
            { name: 'ColF', type: 'VARCHAR' }, // index 5 -> F
            { name: 'Order ID', type: 'BIGINT' }, // index 6 -> G
          ],
        },
      };
      wb = { ...wb, tables: [table] };

      const meta = findColumnMeta(wb, null, 'BigSales', 'Order ID');
      expect(meta.colLetter).toBe('G');
      expect(meta.startRow).toBe(2);
      expect(meta.defaultRange).toBe('G2:G17');
    });
  });
});
