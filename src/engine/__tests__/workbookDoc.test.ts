import { describe, it, expect } from 'vitest';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { createSheet } from '../workbook';
import { buildWorkbookDoc, docRequest, macroEnglish, formulaDependencies, type WorkbookDoc } from '../workbookDoc';
import { docToMarkdown, docToPdf, docToXlsx } from '../../io/workbookDocExport';
import { wrapText, pdfSafe } from '../../io/textPdf';
import type { Workbook } from '../types';

function documentedWorkbook(): Workbook {
  const wb = sampleWorkbook();
  const calc = createSheet('Workings', [
    ['Price', 'Qty', 'Total', 'Tax'],
    [10, 2, '=A2*B2', '=ROUND(C2*0.18,2)'],
    [12, 3, '=A3*B3', '=ROUND(C3*0.18,2)'],
    [15, 1, '=A4*B4', '=ROUND(C4*0.18,2)'],
    [null, null, '=SUM(C2:C4)', '=IF(C5>50,"Big","Small")'],
  ]);
  const [S, C] = wb.tables;
  return {
    ...wb,
    sheets: [...wb.sheets, calc],
    measures: [...wb.measures, { id: 'm9', name: 'East share', tableId: S.id, formula: 'DIVIDE(CALCULATE([Total Revenue], Customers[Region] = "East"), [Total Revenue])', format: '0.0%', folder: 'Shares\\Regions', description: 'Share of revenue from the East' }],
    calcGroups: [{ id: 'g', name: 'Time Calcs', items: [{ id: 'i', name: 'Prior year', formula: 'CALCULATE(SELECTEDMEASURE(), SAMEPERIODLASTYEAR(Sales[Date]))' }] }],
    queries: [{ id: 'q', name: 'Big orders', source: { kind: 'table', table: 'Sales' }, steps: [{ kind: 'filterRows', column: 'Units', op: 'gt', value: '10' }, { kind: 'keepColumns', columns: ['OrderID', 'Units'] }] }],
    macros: [{ id: 'mc', name: 'Tidy report', code: "const s = meebi.sheet('Sales');\ns.boldHeader();\ns.sortBy('Revenue', false);\ns.freeze(1);", shortcut: 'Ctrl+Shift+T' }],
    alerts: [{ id: 'a', name: 'Revenue drop', field: { measure: wb.measures[0].id }, op: 'changeDown', value: 10, enabled: true }],
    names: [{ name: 'TaxRate', ref: '0.18', comment: 'GST' }],
    recipes: { [C.id]: [{ kind: 'transform', column: 'Region', op: 'trim' }, { kind: 'dedupe' }] },
  };
}

const build = (wb = documentedWorkbook()) => {
  const engine = new CalcEngine(wb);
  return buildWorkbookDoc(wb, new Model(wb, engine), engine, { now: new Date(2026, 2, 7, 8, 5) });
};
const section = (doc: WorkbookDoc, id: string) => doc.sections.find(s => s.id === id)!;
const rowOf = (doc: WorkbookDoc, id: string, key: string) => section(doc, id).rows.find(r => r.includes(key))!;

describe('workbook documentation', () => {
  const doc = build();

  it('lists every sheet formula once per filled-down run, with its value and English', () => {
    const f = section(doc, 'formulas');
    expect(f.columns).toEqual(['Sheet', 'Cells', 'Formula', 'Value', 'In plain English', 'Number of cells']);
    expect(rowOf(doc, 'formulas', 'C2:C4')).toEqual(['Workings', 'C2:C4', '=A2*B2', '20', 'A2 times B2.', 3]);
    expect(rowOf(doc, 'formulas', 'D2:D4').slice(2, 5)).toEqual(['=ROUND(C2*0.18,2)', '3.6', 'C2 times 0.18 rounded to 2 decimal places.']);
    expect(rowOf(doc, 'formulas', 'C5').slice(2, 6)).toEqual(['=SUM(C2:C4)', '71', 'Sum of cells C2:C4.', 1]);
    expect(rowOf(doc, 'formulas', 'D5')[4]).toBe('If C5 is more than 50 then "Big", otherwise "Small".');
    expect(rowOf(doc, 'formulas', 'G2:G601')[5]).toBe(600);
    expect(doc.generated).toBe('07-03-2026 08:05');
  });

  it('documents measures with DAX, English, format, folder, dependencies and value', () => {
    const m = rowOf(doc, 'measures', 'East share');
    const col = (name: string) => m[section(doc, 'measures').columns.indexOf(name)];
    expect(col('DAX')).toBe('DIVIDE(CALCULATE([Total Revenue], Customers[Region] = "East"), [Total Revenue])');
    expect(col('In plain English')).toBe('Total Revenue where Region is East, divided by Total Revenue.');
    expect(col('Folder')).toBe('Shares / Regions');
    expect(col('Uses')).toBe('[Total Revenue], Customers[Region]');
    expect(String(col('Value (no filters)'))).toMatch(/^\d+\.\d%$/);
    expect(col('Description')).toBe('Share of revenue from the East');
  });

  it('documents calculated columns and calculation items', () => {
    const c = rowOf(doc, 'calculated', 'Revenue');
    expect(c.slice(0, 3)).toEqual(['Calculated column', 'Sales', 'Revenue']);
    expect(c[4]).toBe('Sales[Units] * LOOKUPVALUE(Products[Unit Price], Products[Product], Sales[Product]) * (1 - Sales[Discount])');
    expect(c[8]).toBe('Sales[Units], Sales[Product], Products[Product], Products[Unit Price], Sales[Discount]');
    expect(rowOf(doc, 'calculated', 'Prior year')[5]).toBe('The measure this is applied to for the same period last year.');
  });

  it('documents each query step in English with its M', () => {
    const rows = section(doc, 'queries').rows;
    expect(rows.map(r => r[3])).toEqual(['Start from the table Sales', 'Keep rows where Units is greater than 10', 'Keep columns OrderID, Units']);
    expect(rows[1][4]).toMatch(/^Table\.SelectRows\(Source, each/);
  });

  it('documents relationships, data types and visuals', () => {
    expect(rowOf(doc, 'relationships', 'CustomerID')[7]).toBe('Many rows of Sales point to one row of Customers through CustomerID.');
    expect(rowOf(doc, 'types', 'Discount').slice(0, 4)).toEqual(['Sales', 'Discount', 'Number', 'Percent (0 decimals)']);
    const v = section(doc, 'visuals').rows;
    expect(v).toHaveLength(12);
    expect(rowOf(doc, 'visuals', 'Top customers')[4]).toBe('A table of Customer, Total Revenue and Orders, highest first, top 10 (table).');
    expect(rowOf(doc, 'visuals', 'Revenue by category')[4]).toBe('Total Revenue by Category, highest first (bar).');
  });

  it('documents macros, alerts, clean-up steps and named ranges in English', () => {
    expect(rowOf(doc, 'automations', 'Tidy report')[2]).toBe('Use the sheet Sales, make the header bold, sort by Revenue and freeze panes.');
    expect(rowOf(doc, 'automations', 'Revenue drop')[2]).toBe('Tell me when Total Revenue falls by more than 10%.');
    expect(rowOf(doc, 'automations', 'Customers step 1')[2]).toBe('Remove extra spaces from Region.');
    expect(rowOf(doc, 'automations', 'TaxRate')[2]).toBe('TaxRate stands for 0.18. GST');
  });

  it('never writes dashes or arrows', () => {
    const text = docToMarkdown(doc);
    expect(text).not.toMatch(/[‒-―←-⇿]/);
  });
});

describe('documentation files', () => {
  const doc = build();
  it('writes Markdown with a table per section', () => {
    const md = docToMarkdown(doc);
    expect(md.startsWith('# Sample: Sales analysis: workbook documentation\n\nMade on 07-03-2026 08:05.')).toBe(true);
    expect(md).toContain('## Sheet formulas');
    expect(md).toContain('| Workings | C2:C4 | =A2*B2 | 20 | A2 times B2. | 3 |');
    expect(md).toContain('## Automations');
  });
  it('writes a text PDF with every section', () => {
    const bytes = docToPdf(doc);
    const text = new TextDecoder('latin1').decode(bytes);
    expect(text.startsWith('%PDF-1.4')).toBe(true);
    expect(text.trimEnd().endsWith('%%EOF')).toBe(true);
    expect(text).toContain('(Sheet formulas) Tj');
    expect(text).toContain('(A2 times B2.) Tj');
    expect(text).toMatch(/\/Count \d+/);
    // the cross-reference table points at each object
    const xref = Number(/startxref\n(\d+)/.exec(text)![1]);
    expect(text.slice(xref, xref + 4)).toBe('xref');
  });
  it('wraps long text and replaces characters the PDF fonts lack', () => {
    expect(wrapText('one two three four five six seven', 60, 10).length).toBeGreaterThan(1);
    expect(pdfSafe(`${String.fromCharCode(0x20b9)}500 ${String.fromCharCode(0x2013)} more`)).toBe('Rs 500 - more');
  });
  it('writes an Excel workbook with one filterable tab per section', async () => {
    const blob = await docToXlsx(doc);
    const mod = await import('exceljs');
    const ExcelJS = (mod as unknown as { default?: typeof mod }).default ?? mod;
    const book = new ExcelJS.Workbook();
    await book.xlsx.load(await blob.arrayBuffer());
    expect(book.worksheets.map(w => w.name)).toEqual(['About', ...doc.sections.map(s => s.title)]);
    const ws = book.getWorksheet('Measures')!;
    expect(ws.getRow(1).values).toEqual([undefined, ...section(doc, 'measures').columns]);
    expect(ws.autoFilter).toBeTruthy();
    expect((ws.views ?? []).some(v => v.state === 'frozen')).toBe(false);
    expect(ws.rowCount).toBe(section(doc, 'measures').rows.length + 1);
  });
});

describe('asking for the documentation', () => {
  it('reads the request and the format', () => {
    expect(docRequest('document this workbook')).toEqual({});
    expect(docRequest('Download all formulas as PDF please')).toEqual({ format: 'pdf' });
    expect(docRequest('export every measure to markdown')).toEqual({ format: 'md' });
    expect(docRequest('what are the total sales?')).toBeNull();
    expect(docRequest('sum all formulas in column B')).toBeNull();
  });
  it('reads macro code and formula references', () => {
    expect(macroEnglish('# add totals\nsheet.setValue("B10", 5)', 'python')).toBe('Put a value in B10.');
    expect(macroEnglish('// no calls here\nlet x = 1;')).toBe('no calls here.');
    expect(formulaDependencies('=[@Units]*Products[Price]+[Tax]', 'Sales')).toEqual(['Sales[Units]', 'Products[Price]', '[Tax]']);
  });
});
