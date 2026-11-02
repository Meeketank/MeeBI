import { describe, it, expect } from 'vitest';
import { decodeBytes, detectDecimalComma, fromDecimalComma, detectColumnDateOrders, parseCsvText } from '../../io/csv';
import { importCsv } from '../../io/importer';

const utf16le = (s: string, bom = true) => { const b = new Uint8Array((bom ? 2 : 0) + s.length * 2); let o = 0; if (bom) { b[0] = 0xff; b[1] = 0xfe; o = 2; } for (let i = 0; i < s.length; i++) { b[o + i * 2] = s.charCodeAt(i) & 255; b[o + i * 2 + 1] = s.charCodeAt(i) >> 8; } return b; };

describe('Reading CSV files', () => {
  it('works out the text encoding', () => {
    expect(decodeBytes(new TextEncoder().encode('Name,City\nJosé,Pune'))).toEqual({ text: 'Name,City\nJosé,Pune', encoding: 'utf-8' });
    expect(decodeBytes(new Uint8Array([0xef, 0xbb, 0xbf, 0x41]))).toEqual({ text: 'A', encoding: 'utf-8' });
    expect(decodeBytes(utf16le('Name\tCity\nZoë\tPune'))).toEqual({ text: 'Name\tCity\nZoë\tPune', encoding: 'utf-16le' });
    expect(decodeBytes(utf16le('Name,City\nAna,Goa', false)).encoding).toBe('utf-16le');
    // "Café" saved by Excel on Windows: é is the single byte 0xE9
    expect(decodeBytes(new Uint8Array([0x43, 0x61, 0x66, 0xe9, 0x2c, 0x31]))).toEqual({ text: 'Café,1', encoding: 'windows-1252' });
  });

  it('honours Excel\'s sep= line', () => {
    expect(parseCsvText('sep=;\na;b\n1;2')).toEqual([['a', 'b'], ['1', '2']]);
  });

  it('reads numbers written with a decimal comma', () => {
    const grid = [['Item', 'Price', 'Qty'], ['Pens', '1.234,50', '3'], ['Ink', '12,5', '4'], ['Pads', '€ 7,25', '1']];
    expect(detectDecimalComma(grid, ';')).toBe(true);
    expect(detectDecimalComma([['A'], ['1,234.50'], ['12.5']], ';')).toBe(false);
    // in a comma file these values had to be quoted ("1.234,50"), so they still mark a decimal comma
    expect(detectDecimalComma(grid, ',')).toBe(true);
    expect(detectDecimalComma([['A', 'B'], ['1,2,3', '4'], ['5', '6']], ',')).toBe(false);
    expect(fromDecimalComma('1.234,50')).toBe('1234.50');
    expect(fromDecimalComma('03.04.2025')).toBe('03.04.2025');
    expect(fromDecimalComma('Pune')).toBe('Pune');
  });

  it('works out day-first or month-first per column, even when no day is above 12', () => {
    const grid = [['Shipped', 'Ordered'], ['02/01/2025', '13/01/2025'], ['03/01/2025', '14/01/2025'], ['04/01/2025', '15/01/2025'], ['05/01/2025', '16/01/2025'], ['06/01/2025', '17/01/2025'], ['07/01/2025', '18/01/2025']];
    expect(detectColumnDateOrders(grid, 'mdy')).toEqual(['dmy', 'dmy']);
    // read day-first these jump around; month-first they are in order
    const us = [['When'], ['03/01/2025'], ['03/05/2025'], ['03/09/2025'], ['04/02/2025'], ['04/08/2025'], ['05/03/2025']];
    expect(detectColumnDateOrders(us, 'dmy')).toEqual(['mdy']);
    // first of each month or each day of January: both in order, so the setting decides
    const either = [['When'], ['01/02/2025'], ['01/03/2025'], ['01/04/2025'], ['01/05/2025'], ['01/06/2025']];
    expect(detectColumnDateOrders(either, 'dmy')).toEqual(['dmy']);
    expect(detectColumnDateOrders(either, 'mdy')).toEqual(['mdy']);
  });

  it('imports a semicolon, decimal-comma, UTF-16 file and says how it read it', () => {
    const text = decodeBytes(utf16le('Datum;Betrag;Kunde\n13/02/2025;1.234,50;Müller\n14/02/2025;99,90;Zoë\n15/02/2025;12,00;Ana')).text;
    const res = importCsv(text, 'Umsatz', 'dmy', undefined, 'utf-16le');
    const rows = res.sheets[0].rows;
    expect(rows[1]).toEqual([45701, 1234.5, 'Müller']);
    expect(rows[2][1]).toBe(99.9);
    expect(res.sheets[0].colStyles[0]?.nf).toBe('dd-mm-yyyy');
    expect(res.warnings[0]).toBe('Read Umsatz as UTF-16 text, semicolon-separated, day-first dates (shown as dd-mm-yyyy), commas as the decimal mark.');
  });

  it('says nothing for an ordinary file', () => {
    expect(importCsv('Name,Amount\nA,1.5\nB,2', 'Plain', 'dmy').warnings).toEqual([]);
  });
});
