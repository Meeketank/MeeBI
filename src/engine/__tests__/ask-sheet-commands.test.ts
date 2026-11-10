import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook, getStyle, getRaw } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse } from '../assistant';
import { translateEnglish } from '../../macros/english';
import { runMacro } from '../../macros/runtime';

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

  it('"unfreeze the sheet" gives only the unfreeze step (previously read as a data question)', () => {
    load();
    const r = converse('unfreeze the sheet', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Unfreeze panes']);
  });

  it('"unfreeze" on its own also works', () => {
    load();
    const r = converse('unfreeze', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Unfreeze panes']);
  });

  it('"unlock/unpin the header row" and "remove the freeze" are also read as unfreeze', () => {
    load();
    for (const phrase of ['unlock the header row', 'unpin the top row', 'remove the freeze']) {
      const r = converse(phrase, st().model, {})!;
      expect(r.macro, phrase).toBeTruthy();
      expect(r.points, phrase).toEqual(['Step 1: Unfreeze panes']);
    }
  });

  it('"merge cells A1 to C1" and "merge cells A1:C1" give the same macro step', () => {
    load();
    for (const phrase of ['merge cells A1 to C1', 'merge cells A1:C1']) {
      const r = converse(phrase, st().model, {})!;
      expect(r.macro, phrase).toBeTruthy();
      expect(r.points, phrase).toEqual(['Step 1: Merge cells A1:C1']);
    }
  });

  it('"unmerge cells A1:C1" gives the unmerge step', () => {
    load();
    const r = converse('unmerge cells A1:C1', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Unmerge cells A1:C1']);
  });

  it('"set the column width of Sales to 20" and "set the width of the Sales column to 20" both work', () => {
    load();
    for (const phrase of ['set the column width of Sales to 20', 'set the width of the Sales column to 20']) {
      const r = converse(phrase, st().model, {})!;
      expect(r.macro, phrase).toBeTruthy();
      expect(r.points, phrase).toEqual(['Step 1: Set the width of Sales to 20']);
    }
  });

  it('"change the tab color of Orders to red" gives a navigate step plus the tab-colour step', () => {
    load();
    const r = converse('change the tab color of Orders to red', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Go to sheet "Orders"', 'Step 2: Set the tab colour of (this one) to red']);
  });

  it('"clear the tab color" gives only the clear step', () => {
    load();
    const r = converse('clear the tab color', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Clear the tab colour']);
  });

  it('running the merge/column-width/tab-colour macros actually applies them', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const headersOf = () => ['OrderID', 'Segment', 'Sales'];

    let prog = translateEnglish('merge cells A1 to C1', sheetNames, headersOf, () => ({}));
    let res = await runMacro({ name: 't1', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].merges).toEqual([{ r1: 0, c1: 0, r2: 0, c2: 2 }]);

    prog = translateEnglish('unmerge cells A1:C1', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 't2', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].merges).toEqual([]);

    prog = translateEnglish('set the column width of Sales to 20', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 't3', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].colWidths[2]).toBe(20);

    prog = translateEnglish('change the tab color of Orders to red', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 't4', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].tabColor).toBeTruthy();

    prog = translateEnglish('clear the tab color', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 't5', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].tabColor).toBeUndefined();
  });

  it('"bold the header row" gives only the macro step (previously read as a data question)', () => {
    load();
    const r = converse('bold the header row', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Make the heading row bold']);
  });

  it('"italicize the header row" and "underline the header row" also work', () => {
    load();
    const r1 = converse('italicize the header row', st().model, {})!;
    expect(r1.macro).toBeTruthy();
    expect(r1.points).toEqual(['Step 1: Italicize the heading row']);
    const r2 = converse('underline the header row', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Underline the heading row']);
  });

  it('running the italic/underline-header macros actually styles the header row', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const headersOf = () => ['OrderID', 'Segment', 'Sales'];
    let prog = translateEnglish('italicize the header row', sheetNames, headersOf, () => ({}));
    let res = await runMacro({ name: 't1', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(getStyle(st().wb.sheets[0], 0, 0)?.i).toBe(true);
    prog = translateEnglish('underline the header row', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 't2', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(getStyle(st().wb.sheets[0], 0, 0)?.u).toBe(true);
  });

  it('"insert a/N row(s) at the top/row N/above/below row N" all give the right macro step', () => {
    load();
    const cases: [string, string][] = [
      ['insert a row at the top', 'Step 1: Insert a row at the top'],
      ['insert 2 rows at row 3', 'Step 1: Insert 2 rows at row 3'],
      ['insert a row above row 5', 'Step 1: Insert a row at row 5'],
      ['insert a row below row 5', 'Step 1: Insert a row at row 6'],
    ];
    for (const [phrase, step] of cases) {
      const r = converse(phrase, st().model, {})!;
      expect(r.macro, phrase).toBeTruthy();
      expect(r.points, phrase).toEqual([step]);
    }
  });

  it('"insert a column before/after X" gives the right macro step', () => {
    load();
    const r1 = converse('insert a column before Sales', st().model, {})!;
    expect(r1.macro).toBeTruthy();
    expect(r1.points).toEqual(['Step 1: Insert a column before Sales']);
    const r2 = converse('insert a column after Sales', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Insert a column after Sales']);
  });

  it('"set the row height of row 1 to 30" and "turn on/off autofilter" give the right macro steps', () => {
    load();
    const r1 = converse('set the row height of row 1 to 30', st().model, {})!;
    expect(r1.macro).toBeTruthy();
    expect(r1.points).toEqual(['Step 1: Set the height of row 1 to 30']);
    const r2 = converse('turn on autofilter', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Turn on autofilter']);
    const r3 = converse('turn off autofilter', st().model, {})!;
    expect(r3.macro).toBeTruthy();
    expect(r3.points).toEqual(['Step 1: Turn off autofilter']);
  });

  it('"add a column X that is..." (a derived column, not a workbook command) still works, unaffected by the SHEET_COMMAND gate added for "insert a column"', () => {
    load();
    const r = converse('add a column Pass that is High when Sales is above 150 else Low', st().model, {})!;
    expect(r.text).toMatch(/Pass made as a calculated column/);
  });

  it('"wrap/unwrap text in the X column" and "protect/unprotect the workbook" give the right macro steps', () => {
    load();
    const r1 = converse('wrap text in the Segment column', st().model, {})!;
    expect(r1.macro).toBeTruthy();
    expect(r1.points).toEqual(['Step 1: Wrap text in Segment']);
    const r2 = converse('unwrap text in the Segment column', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Unwrap text in Segment']);
    const r3 = converse('protect the workbook', st().model, {})!;
    expect(r3.macro).toBeTruthy();
    expect(r3.points).toEqual(['Step 1: Protect the workbook']);
    const r4 = converse('unprotect the workbook', st().model, {})!;
    expect(r4.macro).toBeTruthy();
    expect(r4.points).toEqual(['Step 1: Unprotect the workbook']);
  });

  it('running the wrap-text and protect/unprotect-workbook macros actually apply them', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const headersOf = () => ['OrderID', 'Segment', 'Sales'];

    let prog = translateEnglish('wrap text in the Segment column', sheetNames, headersOf, () => ({}));
    let res = await runMacro({ name: 'w1', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(getStyle(st().wb.sheets[0], 0, 1)?.wrap).toBe(true);

    prog = translateEnglish('protect the workbook', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'w2', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.protection?.structure).toBe(true);

    prog = translateEnglish('unprotect the workbook', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'w3', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.protection).toBeUndefined();
  });

  it('running the insert-row/column, row-height and autofilter macros actually apply them', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const headersOf = () => ['OrderID', 'Segment', 'Sales'];

    let prog = translateEnglish('insert a row at the top', sheetNames, headersOf, () => ({}));
    let res = await runMacro({ name: 'r1', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().engine.getValue(st().wb.sheets[0].id, 1, 0)).toBe('OrderID');

    prog = translateEnglish('set the row height of row 1 to 30', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'r2', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].rowHeights[0]).toBe(30);

    prog = translateEnglish('turn on autofilter', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'r3', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].filter).toBeTruthy();
  });

  it('"hide/unhide column X" and "hide/unhide row N" give the right macro steps', () => {
    load();
    const r1 = converse('hide column Segment', st().model, {})!;
    expect(r1.macro).toBeTruthy();
    expect(r1.points).toEqual(['Step 1: Hide column Segment']);
    const r2 = converse('unhide the Segment column', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Unhide column Segment']);
    const r3 = converse('hide row 2', st().model, {})!;
    expect(r3.macro).toBeTruthy();
    expect(r3.points).toEqual(['Step 1: Hide row 2']);
    const r4 = converse('unhide row 2', st().model, {})!;
    expect(r4.macro).toBeTruthy();
    expect(r4.points).toEqual(['Step 1: Unhide row 2']);
  });

  it('"replace X with Y" gives only the macro step', () => {
    load();
    const r = converse('replace Consumer with Retail', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Replace "Consumer" with "Retail"']);
  });

  it('running the hide-column/row and replace macros actually apply them', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const headersOf = () => ['OrderID', 'Segment', 'Sales'];

    let prog = translateEnglish('hide column Segment', sheetNames, headersOf, () => ({}));
    let res = await runMacro({ name: 'h1', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].hiddenCols[1]).toBe(true);

    prog = translateEnglish('unhide column Segment', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'h2', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].hiddenCols[1]).toBeUndefined();

    prog = translateEnglish('hide row 2', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'h3', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].hiddenRows[1]).toBe(true);

    prog = translateEnglish('replace Consumer with Retail', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'h4', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().engine.getValue(st().wb.sheets[0].id, 1, 1)).toBe('Retail');
  });

  it('"left/center/right-align the X column" gives the right macro step', () => {
    load();
    const r1 = converse('center-align the Sales column', st().model, {})!;
    expect(r1.macro).toBeTruthy();
    expect(r1.points).toEqual(['Step 1: Center-align Sales']);
    const r2 = converse('align the Segment column right', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Right-align Segment']);
  });

  it('"add a border around A1:C10" gives the right macro step', () => {
    load();
    const r = converse('add a border around A1:C3', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Add a border around A1:C3']);
  });

  it('running the align-column and border macros actually apply them', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const headersOf = () => ['OrderID', 'Segment', 'Sales'];

    let prog = translateEnglish('center-align the Sales column', sheetNames, headersOf, () => ({}));
    let res = await runMacro({ name: 'a1', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(getStyle(st().wb.sheets[0], 0, 2)?.ha).toBe('center');

    prog = translateEnglish('add a border around A1:C3', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'a2', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(getStyle(st().wb.sheets[0], 0, 0)?.bd).toEqual({ t: '#000000', l: '#000000' });
    expect(getStyle(st().wb.sheets[0], 0, 2)?.bd).toEqual({ t: '#000000', r: '#000000' });
    expect(getStyle(st().wb.sheets[0], 2, 0)?.bd).toEqual({ b: '#000000', l: '#000000' });
    expect(getStyle(st().wb.sheets[0], 2, 2)?.bd).toEqual({ b: '#000000', r: '#000000' });
    expect(getStyle(st().wb.sheets[0], 1, 1)?.bd).toBeUndefined();
  });

  it('"add a note to X saying Y", "link X to Y", and "add checkboxes to X" give the right macro steps', () => {
    load();
    const r1 = converse('add a note to A1 saying Follow up', st().model, {})!;
    expect(r1.macro).toBeTruthy();
    expect(r1.points).toEqual(['Step 1: Add a note to A1']);
    const r2 = converse('remove the note from A1', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Remove the note from A1']);
    const r3 = converse('link A1 to https://example.com', st().model, {})!;
    expect(r3.macro).toBeTruthy();
    expect(r3.points).toEqual(['Step 1: Link A1 to https://example.com']);
    const r4 = converse('add checkboxes to D1:D2', st().model, {})!;
    expect(r4.macro).toBeTruthy();
    expect(r4.points).toEqual(['Step 1: Add checkboxes to D1:D2']);
  });

  it('running the note, link and checkbox macros actually apply them', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const headersOf = () => ['OrderID', 'Segment', 'Sales'];

    let prog = translateEnglish('add a note to A1 saying Follow up', sheetNames, headersOf, () => ({}));
    let res = await runMacro({ name: 'n1', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].notes?.['0:0']).toBe('Follow up');

    prog = translateEnglish('remove the note from A1', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'n2', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].notes?.['0:0']).toBeUndefined();

    prog = translateEnglish('link A1 to https://example.com', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'n3', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].links?.['0:0']).toBe('https://example.com');

    prog = translateEnglish('add checkboxes to D1:D2', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'n4', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().engine.getValue(st().wb.sheets[0].id, 0, 3)).toBe(false);
    expect(st().engine.getValue(st().wb.sheets[0].id, 1, 3)).toBe(false);
  });

  it('"name the range X Y" and "add a dropdown to X with values ..." give the right macro steps', () => {
    load();
    const r1 = converse('name the range A1:A3 MyNames', st().model, {})!;
    expect(r1.macro).toBeTruthy();
    expect(r1.points).toEqual(['Step 1: Name A1:A3 as MyNames']);
    const r2 = converse('remove the name MyNames', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Remove the name MyNames']);
    const r3 = converse('add a dropdown to B2:B3 with values Yes, No', st().model, {})!;
    expect(r3.macro).toBeTruthy();
    expect(r3.points).toEqual(['Step 1: Add a dropdown to B2:B3 with Yes, No']);
    const r4 = converse('remove the dropdown from B2:B3', st().model, {})!;
    expect(r4.macro).toBeTruthy();
    expect(r4.points).toEqual(['Step 1: Remove the dropdown from B2:B3']);
  });

  it('running the named-range and dropdown macros actually apply them', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const headersOf = () => ['OrderID', 'Segment', 'Sales'];

    let prog = translateEnglish('name the range A1:A3 MyNames', sheetNames, headersOf, () => ({}));
    let res = await runMacro({ name: 'g1', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.names?.find(n => n.name === 'MyNames')?.ref).toBe('Orders!A1:A3');

    prog = translateEnglish('remove the name MyNames', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'g2', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.names?.find(n => n.name === 'MyNames')).toBeUndefined();

    prog = translateEnglish('add a dropdown to B2:B3 with values Yes, No', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'g3', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    const v = st().wb.sheets[0].validations?.[0];
    expect(v?.rule).toEqual({ kind: 'list', source: 'Yes,No' });

    prog = translateEnglish('remove the dropdown from B2:B3', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'g4', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].validations ?? []).toHaveLength(0);
  });

  it('"tidy up the sheet", "add a color scale to X", "add data bars to X" give the right macro steps', () => {
    load();
    const r1 = converse('tidy up the sheet', st().model, {})!;
    expect(r1.macro).toBeTruthy();
    expect(r1.points).toEqual(['Step 1: Tidy up the sheet']);
    const r2 = converse('add a color scale to C2:C3', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Add a colour scale to C2:C3']);
    const r3 = converse('add data bars to C2:C3', st().model, {})!;
    expect(r3.macro).toBeTruthy();
    expect(r3.points).toEqual(['Step 1: Add data bars to C2:C3']);
    const r4 = converse('remove conditional formatting from C2:C3', st().model, {})!;
    expect(r4.macro).toBeTruthy();
    expect(r4.points).toEqual(['Step 1: Remove conditional formatting from C2:C3']);
  });

  it('running the color-scale and data-bars macros actually apply them', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const headersOf = () => ['OrderID', 'Segment', 'Sales'];

    let prog = translateEnglish('add a color scale to C2:C3', sheetNames, headersOf, () => ({}));
    let res = await runMacro({ name: 'c1', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].condFormats).toHaveLength(1);
    expect(st().wb.sheets[0].condFormats[0].kind).toBe('scale');

    prog = translateEnglish('remove conditional formatting from C2:C3', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'c2', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].condFormats).toHaveLength(0);

    prog = translateEnglish('add data bars to C2:C3', sheetNames, headersOf, () => ({}));
    res = await runMacro({ name: 'c3', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].condFormats[0].kind).toBe('bar');
  });

  it('a sheet command whose text contains the word "range" is not overwritten by spreadAnswer\'s unrelated histogram/stats answer', () => {
    load();
    const r = converse('name the range A1:A3 MyNames', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Name A1:A3 as MyNames']);
    expect(r.visual).toBeUndefined();
  });

  it('a sheet command whose text contains the word "example" (e.g. a URL like example.com) is not swallowed by the HELP intent\'s "examples?" alternative', () => {
    load();
    const r = converse('link A1 to https://example.com', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Link A1 to https://example.com']);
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

  it('"duplicate this sheet as Backup" gives only the macro step', () => {
    load();
    const r = converse('duplicate this sheet as Backup', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Duplicate sheet (this one) as "Backup"']);
  });

  it('"duplicate the sheet Orders as Backup" names the source sheet too', () => {
    load();
    const r = converse('duplicate the sheet Orders as Backup', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Duplicate sheet "Orders" as "Backup"']);
  });

  it('"make a copy of the sheet Orders called Backup" also names the source sheet (previously misread as a navigate + stray fragment)', () => {
    load();
    const r = converse('make a copy of the sheet Orders called Backup', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Duplicate sheet "Orders" as "Backup"']);
  });

  it('running the duplicate-sheet macro actually copies the sheet, data included, under the new name', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const prog = translateEnglish('duplicate this sheet as Backup', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res = await runMacro({ name: 'test', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    const names = st().wb.sheets.map(s => s.name);
    expect(names).toContain('Backup');
    const copy = st().wb.sheets.find(s => s.name === 'Backup')!;
    expect(st().engine.getValue(copy.id, 1, 0)).toBe('O1');
  });

  it('"duplicate this sheet" with no new name copies it under an auto-generated name', () => {
    load();
    const r = converse('duplicate this sheet', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Duplicate sheet (this one)']);
  });

  it('"hide the sheet Orders" gives only the macro step (previously read as a data question)', () => {
    load();
    const r = converse('hide the sheet Orders', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Hide sheet "Orders"']);
  });

  it('"unhide the sheet Orders" gives only the macro step', () => {
    load();
    const r = converse('unhide the sheet Orders', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Unhide sheet "Orders"']);
  });

  it('"protect the sheet Orders" gives only the macro step (previously read as a data question)', () => {
    load();
    const r = converse('protect the sheet Orders', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Protect sheet "Orders"']);
  });

  it('"unprotect the sheet Orders" gives only the macro step', () => {
    load();
    const r = converse('unprotect the sheet Orders', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Unprotect sheet "Orders"']);
  });

  it('"protect the sheet Orders with the password hunter2" carries the password into the generated code', () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const prog = translateEnglish('protect the sheet Orders with the password hunter2', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    expect(prog.steps).toEqual([{ say: 'Protect sheet "Orders"', code: 'wb.protectSheet("Orders", "hunter2");' }]);
  });

  it('"move the sheet Orders to the end" gives only the macro step (previously swallowed by "go to sheet" as a bogus sheet name)', () => {
    load();
    const r = converse('move the sheet Orders to the end', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Move sheet "Orders" to the end']);
  });

  it('"move this sheet to the start" names no source sheet', () => {
    load();
    const r = converse('move this sheet to the start', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Move sheet (this one) to the start']);
  });

  it('"go to sheet Orders" (no move-to-position suffix) still works as a plain navigate', () => {
    load();
    const r = converse('go to sheet Orders', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Go to sheet "Orders"']);
  });

  it('running the move-sheet macro actually reorders the sheets', async () => {
    load();
    st().addSheet();
    const sheetNames = st().wb.sheets.map(s => s.name);
    expect(sheetNames[0]).toBe('Orders');
    const prog = translateEnglish('move the sheet Orders to the end', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res = await runMacro({ name: 'test', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    const names = st().wb.sheets.map(s => s.name);
    expect(names[names.length - 1]).toBe('Orders');
  });

  it('running the freeze/unfreeze macros actually sets and clears the freeze pane', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const prog = translateEnglish('freeze the top row', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res = await runMacro({ name: 'test', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].freeze).toEqual({ rows: 1, cols: 0 });
    const prog2 = translateEnglish('unfreeze', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res2 = await runMacro({ name: 'test2', code: prog2.code }, { typed: true });
    expect(res2.ok).toBe(true);
    expect(st().wb.sheets[0].freeze).toEqual({ rows: 0, cols: 0 });
  });

  it('running the protect/unprotect macros actually locks and unlocks the sheet', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const prog = translateEnglish('protect the sheet Orders', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res = await runMacro({ name: 'test', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets.find(s => s.name === 'Orders')!.protected).toBe(true);
    const prog2 = translateEnglish('unprotect the sheet Orders', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res2 = await runMacro({ name: 'test2', code: prog2.code }, { typed: true });
    expect(res2.ok).toBe(true);
    expect(st().wb.sheets.find(s => s.name === 'Orders')!.protected).toBeUndefined();
  });

  it('"add a comment to A1 saying Check this" and "resolve the comment on A1" give the right macro steps', () => {
    load();
    const r = converse('add a comment to A1 saying Check this', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Add a comment to A1']);
    const r2 = converse('resolve the comment on A1', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Resolve the comment on A1']);
  });

  it('"split A1:A2 into columns using a comma" gives the right macro step', () => {
    load();
    const r = converse('split A1:A2 into columns using a comma', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Split A1:A2 into columns using ","']);
  });

  it('running the comment macros actually adds, resolves and removes a comment thread', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const prog = translateEnglish('add a comment to A1 saying Check this', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res = await runMacro({ name: 'test', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].comments?.['0:0']?.replies[0].text).toBe('Check this');
    const prog2 = translateEnglish('resolve the comment on A1', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res2 = await runMacro({ name: 'test2', code: prog2.code }, { typed: true });
    expect(res2.ok).toBe(true);
    expect(st().wb.sheets[0].comments?.['0:0']?.resolved).toBe(true);
    const prog3 = translateEnglish('remove the comment from A1', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res3 = await runMacro({ name: 'test3', code: prog3.code }, { typed: true });
    expect(res3.ok).toBe(true);
    expect(st().wb.sheets[0].comments?.['0:0']).toBeUndefined();
  });

  it('running the text-to-columns macro actually splits delimited text into separate cells', async () => {
    load();
    st().setCellInput(st().activeSheetId, 0, 0, 'a,b,c');
    const sheetNames = st().wb.sheets.map(s => s.name);
    const prog = translateEnglish('split A1:A1 into columns using a comma', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res = await runMacro({ name: 'test', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    const sh = st().wb.sheets[0];
    expect(getRaw(sh, 0, 0)).toBe('a');
    expect(getRaw(sh, 0, 1)).toBe('b');
    expect(getRaw(sh, 0, 2)).toBe('c');
  });

  it('"unlock the range A1:A10" and "lock A1:A10" give the right macro steps', () => {
    load();
    const r = converse('unlock the range A1:A10', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Unlock A1:A10']);
    const r2 = converse('lock A1:A10', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Lock A1:A10']);
  });

  it('running the unlock/lock macros actually sets and clears the sheet\'s unlocked-cell set', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const prog = translateEnglish('unlock the range A1:A2', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res = await runMacro({ name: 'test', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].unlocked?.['0:0']).toBe(true);
    expect(st().wb.sheets[0].unlocked?.['1:0']).toBe(true);
    const prog2 = translateEnglish('lock A1:A2', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res2 = await runMacro({ name: 'test2', code: prog2.code }, { typed: true });
    expect(res2.ok).toBe(true);
    expect(st().wb.sheets[0].unlocked?.['0:0']).toBeUndefined();
  });

  it('"autofit all columns to content" gives the right macro step', () => {
    load();
    const r = converse('autofit all columns to content', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Autofit the columns to their content']);
  });

  it('running the autofit-columns macro actually widens a column to fit its longest value', async () => {
    load();
    st().setCellInput(st().activeSheetId, 0, 1, 'A Very Long Segment Name Indeed');
    const before = st().wb.sheets[0].colWidths?.[1];
    const sheetNames = st().wb.sheets.map(s => s.name);
    const prog = translateEnglish('autofit all columns to content', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res = await runMacro({ name: 'test', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    const after = st().wb.sheets[0].colWidths?.[1];
    expect(after).toBeDefined();
    expect(after).not.toBe(before);
  });

  it('"insert a page break before row 20" and "reset all page breaks" give the right macro steps', () => {
    load();
    const r = converse('insert a page break before row 20', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Insert a page break before row 20']);
    const r2 = converse('reset all page breaks', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Reset all page breaks']);
  });

  it('running the page-break macros actually sets and clears a manual row break', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const prog = translateEnglish('insert a page break before row 20', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res = await runMacro({ name: 'test', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].pageSetup?.rowBreaks).toEqual([19]);
    const prog2 = translateEnglish('reset all page breaks', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res2 = await runMacro({ name: 'test2', code: prog2.code }, { typed: true });
    expect(res2.ok).toBe(true);
    expect(st().wb.sheets[0].pageSetup?.rowBreaks).toBeUndefined();
  });

  it('"create a filter view from A1:C3 named Active" and "show the filter view Active" give the right macro steps', () => {
    load();
    const r = converse('create a filter view from A1:C3 named Active', st().model, {})!;
    expect(r.macro).toBeTruthy();
    expect(r.points).toEqual(['Step 1: Create a filter view "Active" from A1:C3']);
    const r2 = converse('show the filter view Active', st().model, {})!;
    expect(r2.macro).toBeTruthy();
    expect(r2.points).toEqual(['Step 1: Show the filter view "Active"']);
  });

  it('running the filter-view macros actually creates, shows, renames and deletes a filter view', async () => {
    load();
    const sheetNames = st().wb.sheets.map(s => s.name);
    const prog = translateEnglish('create a filter view from A1:C3 named Active', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res = await runMacro({ name: 'test', code: prog.code }, { typed: true });
    expect(res.ok).toBe(true);
    expect(st().wb.sheets[0].filterViews?.[0].name).toBe('Active');
    const prog2 = translateEnglish('rename the filter view Active to Open', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res2 = await runMacro({ name: 'test2', code: prog2.code }, { typed: true });
    expect(res2.ok).toBe(true);
    expect(st().wb.sheets[0].filterViews?.[0].name).toBe('Open');
    const prog3 = translateEnglish('delete the filter view Open', sheetNames, () => ['OrderID', 'Segment', 'Sales'], () => ({}));
    const res3 = await runMacro({ name: 'test3', code: prog3.code }, { typed: true });
    expect(res3.ok).toBe(true);
    expect(st().wb.sheets[0].filterViews ?? []).toHaveLength(0);
  });
});
