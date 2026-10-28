import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { useStore } from '../../store/store';
import { createWorkbook, createSheet, createTable, namesFromSelection, nameFromLabel, insertOrDelete } from '../workbook';
import { checkValidation, invalidCells, listOptions } from '../validation';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet } from '../../io/importer';
import { parseSparklines } from '../objects';
import { CalcEngine } from '../calc';
import type { DataValidation } from '../types';

function load() {
  const wb = createWorkbook('gaps');
  const sh = createSheet('S', [['Region', 'Units', 'Price'], ['East', 5, 2], ['West', 7, 3], ['East', 3, 4]]);
  const made = createTable({ ...wb, sheets: [sh] }, sh.id, { r1: 0, c1: 0, r2: 3, c2: 2 }, 'Sales');
  useStore.getState().openWorkbook(made.wb);
  return { sid: sh.id, tid: made.table.id };
}
const st = () => useStore.getState();
const raw = (r: number, c: number) => st().wb.sheets[0].rows[r]?.[c] ?? null;
const val = (sid: string, r: number, c: number) => st().engine.getValue(sid, r, c);

describe('tables and structured references', () => {
  it('a formula typed into an empty table column fills the whole column, and new rows pick it up', () => {
    const { sid, tid } = load();
    st().setCellInput(sid, 0, 3, 'Total');
    st().setCellInput(sid, 1, 3, '=[@Units]*[@Price]');
    expect([1, 2, 3].map(r => val(sid, r, 3))).toEqual([10, 21, 12]);
    st().setCellInput(sid, 4, 0, 'North');
    st().setCellInput(sid, 4, 1, '2');
    st().setCellInput(sid, 4, 2, '6');
    expect(st().wb.tables.find(t => t.id === tid)!.endRow).toBe(4);
    expect(raw(4, 3)).toBe('=[@Units]*[@Price]');
    expect(val(sid, 4, 3)).toBe(12);
  });

  it('does not overwrite a column that already has values', () => {
    const { sid } = load();
    st().setCellInput(sid, 2, 1, '=1+1');
    expect([raw(1, 1), raw(3, 1)]).toEqual([5, 3]);
  });

  it('rows inserted inside a table get its calculated column formulas', () => {
    const { sid } = load();
    st().setCellInput(sid, 0, 3, 'Total');
    st().setCellInput(sid, 1, 3, '=B2*C2');
    const wb = insertOrDelete(st().wb, sid, 'row', 2, 1);
    expect(wb.sheets[0].rows[2][3]).toBe('=B3*C3');
    expect(wb.sheets[0].rows[3][3]).toBe('=B4*C4');
  });

  it('typing a new heading renames the column in formulas and pivots', () => {
    const { sid, tid } = load();
    st().setCellInput(sid, 8, 0, '=SUM(Sales[Units])');
    const pid = st().insertPivotTable({ tableId: tid }, 'new')!;
    st().updatePivot(pid, { rows: [{ table: tid, column: 'Region' }], values: [{ table: tid, column: 'Units', agg: 'sum' }] } as never);
    st().setCellInput(sid, 0, 1, 'Qty');
    expect(raw(8, 0)).toBe('=SUM(Sales[Qty])');
    expect(val(sid, 8, 0)).toBe(15);
    expect(st().wb.pivots.find(p => p.id === pid)!.values[0].column).toBe('Qty');
    // a heading that is already taken gets a number, like Excel
    st().setCellInput(sid, 0, 2, 'Qty');
    expect(raw(0, 2)).toBe('Qty2');
  });

  it('INDIRECT reads table references and defined names', () => {
    const { sid } = load();
    st().setNames([{ name: 'Fruits', ref: 'S!$A$2:$A$4' }]);
    expect(st().engine.evaluateFormula('=SUM(INDIRECT("Sales[Units]"))', sid, 9, 9)).toBe(15);
    expect(st().engine.evaluateFormula('=ROWS(INDIRECT("Fruits"))', sid, 9, 9)).toBe(3);
  });
});

describe('named formulas', () => {
  it('a missing name that matches a function name is #NAME?, not a crash', () => {
    const { sid } = load();
    expect(st().engine.evaluateFormula('=Rate*10', sid, 9, 9)).toMatchObject({ code: '#NAME?' });
    st().setCellInput(sid, 9, 0, '=Rate');
    expect(val(sid, 9, 0)).toMatchObject({ code: '#NAME?' });
  });

  it('renaming a name renames it in formulas, other names and validation rules', () => {
    const { sid } = load();
    st().setNames([{ name: 'Rate', ref: '0.1' }, { name: 'AddTax', ref: 'LAMBDA(x,x*(1+Rate))' }]);
    st().setCellInput(sid, 9, 0, '=AddTax(100)+Rate');
    st().addValidation(sid, { range: { r1: 1, c1: 1, r2: 3, c2: 1 }, rule: { kind: 'decimal', op: 'gte', v1: '=Rate' }, allowBlank: true, strict: true });
    st().setNames([{ name: 'Tax', ref: '0.1' }, { name: 'AddTax', ref: 'LAMBDA(x,x*(1+Rate))' }], [{ from: 'Rate', to: 'Tax' }]);
    expect(String(raw(9, 0)).toLowerCase()).toBe('=addtax(100)+tax');
    expect(st().wb.names!.find(n => n.name === 'AddTax')!.ref).toBe('LAMBDA(x,x*(1+Tax))');
    expect((st().wb.sheets[0].validations![0].rule as { v1: string }).v1).toBe('=Tax');
    expect(val(sid, 9, 0)).toBeCloseTo(110.1);
  });

  it('creates names from the labels of a selection', () => {
    const { sid } = load();
    const sh = st().wb.sheets[0];
    const made = namesFromSelection(sh, { r1: 0, c1: 0, r2: 3, c2: 2 }, { top: true, left: false }, (r, c) => val(sid, r, c));
    expect(made).toEqual([{ name: 'Region', ref: 'S!$A$2:$A$4' }, { name: 'Units', ref: 'S!$B$2:$B$4' }, { name: 'Price', ref: 'S!$C$2:$C$4' }]);
    expect([nameFromLabel('Unit price'), nameFromLabel('2026 sales'), nameFromLabel('Q1')]).toEqual(['Unit_price', '_2026_sales', 'Q1_']);
  });
});

describe('data validation', () => {
  const rule = (p: Partial<DataValidation>): DataValidation => ({ id: 'v', range: { r1: 1, c1: 1, r2: 3, c2: 1 }, allowBlank: true, strict: true, rule: { kind: 'custom', formula: '=B2>0' }, ...p });

  it('custom rules follow each cell and check the value being typed', () => {
    const { sid } = load();
    const v = rule({});
    expect(checkValidation(v, -1, st().engine, sid, 3, 1)).not.toBeNull();   // B4 := -1, checked as B4>0
    expect(checkValidation(v, 4, st().engine, sid, 3, 1)).toBeNull();
    st().addValidation(sid, { range: v.range, rule: v.rule, allowBlank: true, strict: true });
    expect(st().setCellInput(sid, 2, 1, '-5')).toBeTruthy();
    expect(raw(2, 1)).toBe(7);
  });

  it('bounds can be formulas and cell references', () => {
    const { sid } = load();
    const today = Math.floor(Date.now() / 86400000) + 25569;
    const d = rule({ rule: { kind: 'date', op: 'lte', v1: '=TODAY()' } });
    expect(checkValidation(d, today - 1, st().engine, sid, 1, 1)).toBeNull();
    expect(checkValidation(d, today + 5, st().engine, sid, 1, 1)).not.toBeNull();
    const w = rule({ rule: { kind: 'whole', op: 'lte', v1: '=C2*2' } });   // B3 may be at most C3*2 = 6
    expect(checkValidation(w, 6, st().engine, sid, 2, 1)).toBeNull();
    expect(checkValidation(w, 7, st().engine, sid, 2, 1)).not.toBeNull();
  });

  it('list sources with relative references follow the cell (dependent dropdowns)', () => {
    const { sid } = load();
    const v = rule({ rule: { kind: 'list', source: '=A2:C2' } });
    expect(listOptions(v, st().engine, sid, 2, 1)).toEqual(['West', '7', '3']);
  });

  it('Circle invalid data finds the cells that break their rule', () => {
    const { sid } = load();
    st().addValidation(sid, { range: { r1: 1, c1: 1, r2: 3, c2: 1 }, rule: { kind: 'whole', op: 'gt', v1: '4' }, allowBlank: true, strict: true });
    expect(invalidCells(st().wb.sheets[0], st().engine, sid)).toEqual([{ r: 3, c: 1 }]);
  });

  it('rule formulas follow inserted rows', () => {
    const { sid } = load();
    st().addValidation(sid, { range: { r1: 1, c1: 1, r2: 3, c2: 1 }, rule: { kind: 'whole', op: 'lte', v1: '=$C$2' }, allowBlank: true, strict: true });
    const wb = insertOrDelete(st().wb, sid, 'row', 0, 1);
    expect((wb.sheets[0].validations![0].rule as { v1: string }).v1).toBe('=$C$3');
  });
});

describe('sparklines', () => {
  it('survive a round trip through .xlsx, with their options', async () => {
    const { sid } = load();
    st().updateSheet(sid, s => ({ ...s, sparklines: [{ id: 'a', type: 'column', data: { r1: 1, c1: 1, r2: 1, c2: 2 }, at: { r: 1, c: 4 }, color: '#00b050', high: true, first: true, axis: true }] }));
    const buf = new Uint8Array(await (await exportXlsx(st().wb, new CalcEngine(st().wb))).arrayBuffer());
    const back = importSpreadsheet(buf).sheets[0].sparklines!;
    expect(back).toHaveLength(1);
    expect(back[0]).toMatchObject({ type: 'column', data: { r1: 1, c1: 1, r2: 1, c2: 2 }, at: { r: 1, c: 4 }, color: '#00b050', high: true, first: true, axis: true });
    expect((await JSZip.loadAsync(buf)).file('xl/worksheets/sheet1.xml')).toBeTruthy();
  });

  it('reads Excel sparkline groups, skipping ones that read another sheet', () => {
    const xml = `<extLst><ext><x14:sparklineGroups><x14:sparklineGroup type="stacked" markers="1"><x14:colorSeries rgb="FF376092"/><x14:sparklines>
      <x14:sparkline><xm:f>'My Sheet'!B2:M2</xm:f><xm:sqref>N2</xm:sqref></x14:sparkline>
      <x14:sparkline><xm:f>Other!B3:M3</xm:f><xm:sqref>N3</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`;
    let i = 0;
    const sp = parseSparklines(xml, 'My Sheet', () => `s${i++}`);
    expect(sp).toEqual([{ id: 's0', type: 'winloss', data: { r1: 1, c1: 1, r2: 1, c2: 12 }, at: { r: 1, c: 13 }, color: '#376092', markers: true }]);
  });

  it('move with inserted rows', () => {
    const { sid } = load();
    st().updateSheet(sid, s => ({ ...s, sparklines: [{ id: 'a', type: 'line', data: { r1: 1, c1: 1, r2: 1, c2: 2 }, at: { r: 1, c: 4 } }] }));
    const wb = insertOrDelete(st().wb, sid, 'row', 0, 2);
    expect(wb.sheets[0].sparklines![0]).toMatchObject({ data: { r1: 3, r2: 3 }, at: { r: 3, c: 4 } });
  });
});
