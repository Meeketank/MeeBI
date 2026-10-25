import { describe, it, expect, beforeEach } from 'vitest';
import { createHash } from 'node:crypto';
import JSZip from 'jszip';
import {
  sha512, legacyPasswordHash, excelSha512Hash, hashPassword, checkPassword, checkSheetChange, checkStructureChange, checkOp, cellIsLocked, canSelectCell,
  openAllowRange, closeAllowRanges, PROTECTED_MESSAGE, STRUCTURE_MESSAGE, DEFAULT_PROTECTION_OPTIONS, toBase64,
} from '../protection';
import { createWorkbook, createSheet, setCells, setStyles, patchStyle } from '../workbook';
import { CalcEngine } from '../calc';
import { useStore } from '../../store/store';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { parseSheetProtection, sheetProtectionXml, putWorksheetElement, parseWorkbookProtection, workbookXmlWithProtection } from '../../io/xlsxExtras';
import type { Sheet, Workbook } from '../types';

const SALT = new Uint8Array(Array.from({ length: 16 }, (_, i) => i));

describe('password hashes', () => {
  it('sha512 matches Node for empty, short and multi-block input', () => {
    for (const s of ['', 'abc', 'x'.repeat(111), 'y'.repeat(112), 'z'.repeat(300)]) {
      const bytes = new TextEncoder().encode(s);
      expect(Buffer.from(sha512(bytes)).toString('hex')).toBe(createHash('sha512').update(bytes).digest('hex'));
    }
  });

  it("writes Excel's legacy 16-bit hash", () => {
    expect(legacyPasswordHash('password')).toBe('83AF');
    expect(legacyPasswordHash('secret')).toBe('DAA7');
    expect(legacyPasswordHash('test')).toBe('CBEB');
  });

  it("writes Excel's SHA-512 spin-count hash (salt + UTF-16LE password, then hash + iteration)", () => {
    const salt = toBase64(SALT);
    expect(salt).toBe('AAECAwQFBgcICQoLDA0ODw==');
    expect(excelSha512Hash('secret', salt, 10)).toBe('CoBj8C4LJFOzosCJXdhEU4RdNsPlIhFCwkr+U7x3wbUjL+uH1qt3FIP83qh0VJlKuokE7RJwMheXqYN4Yc1sdQ==');
    expect(excelSha512Hash('secret', salt, 100000)).toBe('M5SOVnbQG4SHyBnRVAYzAx8mPtxyyzMuWxcMv7tkyFO3MBXX9OJjklwPglNHdoHVkKPm4MPfUblqHmAsXfF5HA==');
  });

  it('stores a hash, never the password, and checks both kinds', () => {
    const h = hashPassword('s3cret', { spinCount: 1000 })!;
    expect(h.algorithm).toBe('SHA-512');
    expect(JSON.stringify(h)).not.toContain('s3cret');
    expect(checkPassword('s3cret', h)).toBe(true);
    expect(checkPassword('S3cret', h)).toBe(false);
    expect(checkPassword('password', { algorithm: 'legacy', hash: '83AF' })).toBe(true);
    expect(checkPassword('nope', { algorithm: 'legacy', hash: '83AF' })).toBe(false);
    expect(hashPassword('')).toBeUndefined();
    expect(checkPassword('', undefined)).toBe(true);
  });
});

function protectedSheet(allow: Partial<typeof DEFAULT_PROTECTION_OPTIONS> = {}): Sheet {
  const s = createSheet('S', [['Name', 'Qty'], ['a', 1], ['b', 2]]);
  return { ...s, protected: true, unlocked: { '1:1': true, '2:1': true }, protection: { allow: { ...DEFAULT_PROTECTION_OPTIONS, ...allow } } };
}

describe('enforcement', () => {
  beforeEach(() => closeAllowRanges());

  it('blocks values and formats of locked cells, allows unlocked ones', () => {
    const s = protectedSheet();
    expect(checkSheetChange(s, setCells(s, [{ r: 1, c: 0, v: 'x' }]))).toBe(PROTECTED_MESSAGE);
    expect(checkSheetChange(s, setCells(s, [{ r: 1, c: 1, v: 9 }]))).toBeNull();
    expect(checkSheetChange(s, setStyles(s, { r1: 0, c1: 0, r2: 0, c2: 0 }, patchStyle({ b: true })))).toBe(PROTECTED_MESSAGE);
    expect(checkSheetChange(s, setStyles(s, { r1: 1, c1: 1, r2: 1, c2: 1 }, patchStyle({ b: true })))).toBeNull();
    // Format cells allowed: formatting a locked cell is fine, its value still isn't
    const f = protectedSheet({ formatCells: true });
    expect(checkSheetChange(f, setStyles(f, { r1: 0, c1: 0, r2: 0, c2: 0 }, patchStyle({ b: true })))).toBeNull();
    expect(checkSheetChange(f, setCells(f, [{ r: 0, c: 0, v: 'Who' }]))).toBe(PROTECTED_MESSAGE);
    // unprotected sheets and the act of unprotecting are never blocked
    expect(checkSheetChange({ ...s, protected: false }, setCells(s, [{ r: 0, c: 0, v: 'x' }]))).toBeNull();
    expect(checkSheetChange(s, { ...s, protected: false })).toBeNull();
  });

  it('checks column widths, filters, merges and the lock settings against the options', () => {
    const s = protectedSheet();
    expect(checkSheetChange(s, { ...s, colWidths: { 0: 200 } })).toBe(PROTECTED_MESSAGE);
    expect(checkSheetChange(protectedSheet({ formatColumns: true }), { ...protectedSheet({ formatColumns: true }), colWidths: { 0: 200 } })).toBeNull();
    expect(checkSheetChange(s, { ...s, merges: [{ r1: 0, c1: 0, r2: 0, c2: 1 }] })).toBe(PROTECTED_MESSAGE);
    expect(checkSheetChange(s, { ...s, unlocked: {} })).not.toBeNull();
    const withFilter: Sheet = { ...s, filter: { range: { r1: 0, c1: 0, r2: 2, c2: 1 }, criteria: {} } };
    const filtered: Sheet = { ...withFilter, filter: { ...withFilter.filter!, criteria: { 0: { kind: 'values', values: ['a'] } } } };
    expect(checkSheetChange(withFilter, filtered)).toBe(PROTECTED_MESSAGE);
    const af = { ...withFilter, protection: { allow: { ...DEFAULT_PROTECTION_OPTIONS, autoFilter: true } } };
    expect(checkSheetChange(af, { ...af, filter: filtered.filter })).toBeNull();
    expect(checkSheetChange(af, { ...af, filter: undefined })).toBe(PROTECTED_MESSAGE);   // can't remove the filter
  });

  it('structural operations follow the options and locked cells', () => {
    const s = protectedSheet();
    expect(checkOp(s, 'insertRows')).toBe(PROTECTED_MESSAGE);
    expect(checkOp(protectedSheet({ insertRows: true }), 'insertRows')).toBeNull();
    const del = protectedSheet({ deleteRows: true });
    expect(checkOp(del, 'deleteRows', { r1: 1, r2: 1, c1: 0, c2: 0 }, { rows: 3, cols: 2 })).toBe(PROTECTED_MESSAGE);   // A2 is locked
    const allUnlocked = { ...del, unlocked: { '1:0': true, '1:1': true } };
    expect(checkOp(allUnlocked, 'deleteRows', { r1: 1, r2: 1, c1: 0, c2: 0 }, { rows: 3, cols: 2 })).toBeNull();
    expect(checkOp(protectedSheet({ sort: true }), 'sort', { r1: 1, c1: 1, r2: 2, c2: 1 })).toBeNull();
    expect(checkOp(protectedSheet({ sort: true }), 'sort', { r1: 1, c1: 0, r2: 2, c2: 1 })).toBe(PROTECTED_MESSAGE);
  });

  it('allow edit ranges open cells, with their own password', () => {
    const s: Sheet = { ...protectedSheet(), allowRanges: [{ id: 'r1', name: 'Names', range: { r1: 1, c1: 0, r2: 2, c2: 0 } }, { id: 'r2', name: 'Head', range: { r1: 0, c1: 0, r2: 0, c2: 1 }, password: hashPassword('k', { spinCount: 10 }) }] };
    expect(cellIsLocked(s, 1, 0)).toBe(false);
    expect(cellIsLocked(s, 0, 0)).toBe(true);
    openAllowRange('r2');
    expect(cellIsLocked(s, 0, 0)).toBe(false);
    expect(checkSheetChange(s, setCells(s, [{ r: 0, c: 0, v: 'x' }]))).toBeNull();
  });

  it('select locked / unlocked cells', () => {
    const s = protectedSheet({ selectLockedCells: false });
    expect(canSelectCell(s, 0, 0)).toBe(false);
    expect(canSelectCell(s, 1, 1)).toBe(true);
  });

  it('workbook structure: no adding, deleting, renaming, moving or hiding sheets', () => {
    const wb0 = createWorkbook('w');
    const wb: Workbook = { ...wb0, sheets: [...wb0.sheets, createSheet('Two')], protection: { structure: true } };
    expect(checkStructureChange(wb, { ...wb, sheets: wb.sheets.slice(1) })).toBe(STRUCTURE_MESSAGE);
    expect(checkStructureChange(wb, { ...wb, sheets: [wb.sheets[1], wb.sheets[0]] })).toBe(STRUCTURE_MESSAGE);
    expect(checkStructureChange(wb, { ...wb, sheets: [{ ...wb.sheets[0], name: 'X' }, wb.sheets[1]] })).toBe(STRUCTURE_MESSAGE);
    expect(checkStructureChange(wb, { ...wb, sheets: [{ ...wb.sheets[0], hidden: true }, wb.sheets[1]] })).toBe(STRUCTURE_MESSAGE);
    expect(checkStructureChange(wb, { ...wb, sheets: [{ ...wb.sheets[0], rows: [[1]] }, wb.sheets[1]] })).toBeNull();
  });
});

describe('store commands', () => {
  beforeEach(() => {
    const wb = createWorkbook('p');
    wb.sheets[0] = { ...wb.sheets[0], rows: [['Name', 'Qty'], ['a', 1], ['b', 2]] };
    useStore.getState().openWorkbook(wb);
  });
  const st = () => useStore.getState();
  const sh = () => st().wb.sheets[0];

  it('protect with a password blocks edit, paste, delete and formatting, and is undoable', () => {
    const sid = sh().id;
    st().setUnlocked(sid, { r1: 1, c1: 1, r2: 2, c2: 1 }, true);
    st().protectSheet(sid, true, { password: hashPassword('pw', { spinCount: 50 }) });
    expect(sh().protected).toBe(true);
    expect(JSON.stringify(sh().protection)).not.toContain('"pw"');
    expect(st().setCellInput(sid, 0, 0, 'x')).toBe(PROTECTED_MESSAGE);
    expect(st().setCellInput(sid, 1, 1, '7')).toBeNull();
    expect(sh().rows[1][1]).toBe(7);
    st().pasteText({ r: 0, c: 0 }, 'p\tq');
    expect(sh().rows[0]).toEqual(['Name', 'Qty']);
    st().clearRange(sid, { r1: 0, c1: 0, r2: 2, c2: 1 }, 'all');
    expect(sh().rows[1][0]).toBe('a');
    st().select(sid, { r: 0, c: 0 });
    st().styleSelection({ b: true });
    expect(sh().styles['0:0']).toBeUndefined();
    st().insertRows(1, 1);
    expect(sh().rows.length).toBe(3);
    // wrong password keeps it protected; the right one unprotects
    expect(st().unprotectSheet(sid, 'nope')).toBe(false);
    expect(sh().protected).toBe(true);
    st().protectSheet(sid, false);
    expect(sh().protected).toBe(true);
    expect(st().unprotectSheet(sid, 'pw')).toBe(true);
    expect(sh().protected).toBeFalsy();
    st().undo();
    expect(sh().protected).toBe(true);
  });

  it('Insert rows option lets rows in, moving the unlocked cells', () => {
    const sid = sh().id;
    st().setUnlocked(sid, { r1: 2, c1: 1, r2: 2, c2: 1 }, true);
    st().protectSheet(sid, true, { allow: { insertRows: true } });
    st().insertRows(1, 1);
    expect(sh().rows[2]).toEqual(['a', 1]);
    expect(sh().unlocked).toEqual({ '3:1': true });
  });

  it('Protect Workbook blocks sheet changes until unprotected with the password', () => {
    st().addSheet();
    expect(st().wb.sheets.length).toBe(2);
    st().protectWorkbook(true, 'book');
    const id = st().wb.sheets[1].id;
    st().addSheet(); st().deleteSheet(id); st().renameSheet(id, 'Renamed'); st().moveSheet(id, 0); st().hideSheet(id, true); st().duplicateSheet(id);
    expect(st().wb.sheets.map(s => s.name)).toEqual(['Sheet1', 'Sheet2']);
    expect(st().wb.sheets[1].hidden).toBeFalsy();
    expect(st().protectWorkbook(false, 'wrong')).toBe(false);
    expect(st().protectWorkbook(false, 'book')).toBe(true);
    st().renameSheet(id, 'Renamed');
    expect(st().wb.sheets[1].name).toBe('Renamed');
  });
});

describe('xlsx', () => {
  it('reads and writes the <sheetProtection> options', () => {
    const p = parseSheetProtection('<sheetProtection algorithmName="SHA-512" hashValue="H" saltValue="S" spinCount="100000" sheet="1" objects="1" scenarios="1" formatCells="0" insertRows="0" selectLockedCells="1"/>');
    expect(p.password).toEqual({ algorithm: 'SHA-512', hash: 'H', salt: 'S', spinCount: 100000 });
    expect(p.allow).toMatchObject({ formatCells: true, insertRows: true, selectLockedCells: false, selectUnlockedCells: true, editObjects: false, sort: false, autoFilter: false });
    const back = parseSheetProtection(sheetProtectionXml({ ...createSheet('x'), protected: true, protection: p }));
    expect(back).toEqual(p);
    expect(parseSheetProtection('<sheetProtection password="83AF" sheet="1"/>').password).toEqual({ algorithm: 'legacy', hash: '83AF' });
  });

  it('puts worksheet elements in schema order', () => {
    const xml = '<worksheet><sheetData><row r="1"/></sheetData><mergeCells count="1"/><pageMargins/><pageSetup/><drawing r:id="x"/></worksheet>';
    const out = putWorksheetElement(putWorksheetElement(xml, 'sheetProtection', '<sheetProtection sheet="1"/>'), 'rowBreaks', '<rowBreaks/>');
    expect(out).toBe('<worksheet><sheetData><row r="1"/></sheetData><sheetProtection sheet="1"/><mergeCells count="1"/><pageMargins/><pageSetup/><rowBreaks/><drawing r:id="x"/></worksheet>');
    const wbx = workbookXmlWithProtection('<workbook><workbookPr/><bookViews/><sheets/></workbook>', { structure: true, password: { algorithm: 'legacy', hash: 'CBEB' } });
    expect(wbx).toBe('<workbook><workbookPr/><workbookProtection workbookPassword="CBEB" lockStructure="1"/><bookViews/><sheets/></workbook>');
    expect(parseWorkbookProtection(wbx)).toEqual({ structure: true, windows: undefined, password: { algorithm: 'legacy', hash: 'CBEB' } });
  });

  it('round-trips protection, its hash and options, edit ranges, unlocked cells, page breaks and workbook protection', async () => {
    const wb0 = createWorkbook('t');
    const pw = hashPassword('secret', { spinCount: 1000, salt: SALT })!;
    const sheet: Sheet = {
      ...createSheet('Data', [['Name', 'Qty'], ['a', 1], ['b', 2], ['c', 3]]),
      protected: true, unlocked: { '1:1': true, '2:1': true },
      protection: { password: pw, allow: { ...DEFAULT_PROTECTION_OPTIONS, sort: true, autoFilter: true, formatColumns: true } },
      allowRanges: [{ id: 'e1', name: 'Inputs', range: { r1: 3, c1: 0, r2: 3, c2: 1 } }],
      pageSetup: { rowBreaks: [2], colBreaks: [1] },
    };
    const wb: Workbook = { ...wb0, sheets: [sheet], protection: { structure: true, password: hashPassword('book', { spinCount: 1000, salt: SALT }) } };
    const blob = await exportXlsx(wb, new CalcEngine(wb));
    const buf = new Uint8Array(await blob.arrayBuffer());
    const zip = await JSZip.loadAsync(buf);
    const ws = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(ws).toMatch(/<sheetProtection algorithmName="SHA-512" hashValue="[^"]+" saltValue="AAECAwQFBgcICQoLDA0ODw==" spinCount="1000" sheet="1"/);
    expect(ws).not.toContain('secret');
    expect(ws.indexOf('<sheetProtection')).toBeLessThan(ws.indexOf('<protectedRanges'));
    expect(ws).toContain('<rowBreaks count="1" manualBreakCount="1"><brk id="2"');
    expect(await zip.file('xl/workbook.xml')!.async('string')).toMatch(/<workbookProtection workbookAlgorithmName="SHA-512"[^>]*lockStructure="1"\/>/);

    const res = importSpreadsheet(buf);
    const s = res.sheets[0];
    expect(s.protected).toBe(true);
    expect(s.protection?.password).toEqual(pw);
    expect(checkPassword('secret', s.protection?.password)).toBe(true);
    expect(s.protection?.allow).toMatchObject({ sort: true, autoFilter: true, formatColumns: true, formatCells: false, insertRows: false });
    expect(s.unlocked).toMatchObject({ '1:1': true, '2:1': true });
    expect(s.allowRanges?.map(a => ({ name: a.name, range: a.range }))).toEqual([{ name: 'Inputs', range: { r1: 3, c1: 0, r2: 3, c2: 1 } }]);
    expect(s.pageSetup).toMatchObject({ rowBreaks: [2], colBreaks: [1] });
    expect(res.workbookProtection?.structure).toBe(true);
    expect(checkPassword('book', res.workbookProtection?.password)).toBe(true);
    expect(mergeImport(createWorkbook('x'), res, true).protection?.structure).toBe(true);
  });
});
