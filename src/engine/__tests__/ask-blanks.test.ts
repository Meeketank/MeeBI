import { describe, it, expect } from 'vitest';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { Model } from '../model';
import { CalcEngine } from '../calc';
import { converse } from '../assistant';

describe('Ask: Blank and Missing Values Diagnosis', () => {
  it('diagnoses blank values in a named column with correlation patterns', () => {
    let wb = createWorkbook('Store Data');
    const sh = createSheet('OrdersSheet', [
      ['Order ID', 'Customer', 'Order Type', 'Discount', 'Sales'],
      ['ORD-1', 'Alice', 'Promo', 0.15, 100],
      ['ORD-2', 'Bob', 'Standard', null, 80],
      ['ORD-3', 'Charlie', 'Standard', '', 120],
      ['ORD-4', 'Dave', 'Promo', 0.20, 150],
      ['ORD-5', 'Eve', 'Standard', null, 90],
      ['ORD-6', 'Frank', 'Standard', undefined as never, 110],
      ['ORD-7', 'Grace', 'Promo', 0.10, 200],
      ['ORD-8', 'Heidi', 'Standard', null, 75],
    ]);
    wb = { ...wb, sheets: [sh] };
    const res = createTable(wb, sh.id, { r1: 0, c1: 0, r2: 8, c2: 4 }, 'Orders');
    wb = res.wb;
    const model = new Model(wb, new CalcEngine(wb));

    // Question mentioning column name "Discount"
    const r1 = converse('why are blank values in Discount?', model);
    expect(r1).not.toBeNull();
    expect(r1!.text).toContain('Discount');
    expect(r1!.text).toMatch(/5 blank cells? \(62\.5%/);
    expect(r1!.points.some(p => p.includes('Order Type') && p.includes('Standard'))).toBe(true);
    expect(r1!.points.some(p => p.toLowerCase().includes('discount') || p.toLowerCase().includes('optional'))).toBe(true);
    expect(r1!.actions?.length).toBeGreaterThan(0);

    // Question using phrasing from user: "why are blank values in that such such column"
    const r2 = converse('why are blank values in that such such column', model);
    expect(r2).not.toBeNull();
    expect(r2!.text).toContain('Discount');
    expect(r2!.actions).toBeDefined();

    // Question: "why is that cell blank"
    const r3 = converse('why is that cell blank', model);
    expect(r3).not.toBeNull();
    expect(r3!.text).toMatch(/blank cell/i);
  });

  it('reports fully populated columns when no blanks exist', () => {
    let wb = createWorkbook('Clean Data');
    const sh = createSheet('CleanSheet', [
      ['ID', 'Country', 'Sales'],
      ['1', 'France', 100],
      ['2', 'Germany', 200],
      ['3', 'Spain', 300],
    ]);
    wb = { ...wb, sheets: [sh] };
    const res = createTable(wb, sh.id, { r1: 0, c1: 0, r2: 3, c2: 2 }, 'CleanTable');
    wb = res.wb;
    const model = new Model(wb, new CalcEngine(wb));

    const r = converse('why are blank values in Country?', model);
    expect(r).not.toBeNull();
    expect(r!.text).toContain('no blank cells');
  });
});
