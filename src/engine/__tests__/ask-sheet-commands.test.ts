import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse } from '../assistant';

const st = () => useStore.getState();

function load() {
  const rows = [['OrderID', 'Segment', 'Sales'], ['O1', 'Consumer', 100], ['O2', 'Corporate', 200]];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Orders');
  st().openWorkbook(mergeImport(createWorkbook('M'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}

describe('Ask: sheet-edit commands', () => {
  it('"rename the sheet X to Y" gives only the rename step, with no stray data answer or unknown-words note', () => {
    load();
    const r = converse('rename the sheet Orders to Sales2024', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Rename sheet "Orders" to "Sales2024"']);
    expect(r.text).not.toMatch(/I did not use the word/);
    expect(r.text).toMatch(/steps/i);
  });

  it('"freeze the first row" gives only the freeze step, with no stray data answer', () => {
    load();
    const r = converse('freeze the first row', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Freeze the top row']);
    expect(r.text).not.toMatch(/I did not use the word/);
  });

  it('"lock the header row in place" also reaches the macro translator', () => {
    load();
    const r = converse('lock the header row in place', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Freeze the top row']);
  });

  it('a mixed command ("filter rows where Segment is Consumer into a new sheet") still carries both the real answer and the macro steps', () => {
    load();
    const r = converse('filter rows where Segment is Consumer into a new sheet', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.text).toMatch(/Consumer/);
    expect(r.text).toMatch(/steps/i);
  });

  it('"add a total row" gives only the macro step (previously read as an overview request)', () => {
    load();
    const r = converse('add a total row at the bottom', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Add a Total row under the data']);
  });

  it('"highlight cells in Sales above 300" gives only the macro step, not the data overview', () => {
    load();
    const r = converse('highlight cells in Sales above 300', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Highlight rows where Sales is more than 300']);
  });
});
