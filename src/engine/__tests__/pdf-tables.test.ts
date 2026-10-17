import { describe, it, expect } from 'vitest';
import { zlibSync } from 'fflate';
import { readPdfText, parseCMap } from '../../io/pdfRead';
import { findPdfTables, pickPdfTable, pageLines, type TextPiece } from '../pdfTables';
import { bytesToFrame, pdfTables } from '../../io/connectorSources';
import { sniffFormat, formatFromName } from '../../io/connectors';

const enc = new TextEncoder();

/** A small PDF: one content stream per page, Helvetica as F1 and (optionally) a Type0 font as F2. */
function makePdf(pages: string[], opts: { compress?: boolean; cmap?: string; encrypt?: boolean; objStm?: boolean } = {}): Uint8Array {
  const objs: (string | Uint8Array)[][] = [];
  const add = (parts: (string | Uint8Array)[]) => { objs.push(parts); return objs.length; };
  const catalog = add([]);
  const pagesObj = add([]);
  const font = '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>';
  let f1: number;
  if (opts.objStm) {
    // the font lives inside a compressed object stream, as PDF 1.5 writers do
    f1 = objs.length + 2;
    const body = `${f1} 0 ${font}`;
    const first = `${f1} 0 `.length;
    const packed = zlibSync(enc.encode(body));
    add([`<< /Type /ObjStm /N 1 /First ${first} /Length ${packed.length} /Filter /FlateDecode >>\nstream\n`, packed, '\nendstream']);
    objs.push([]);   // its number is taken by the packed object
  } else f1 = add([font]);
  let f2 = 0;
  if (opts.cmap) {
    const cm = add([`<< /Length ${opts.cmap.length} >>\nstream\n${opts.cmap}\nendstream`]);
    f2 = add([`<< /Type /Font /Subtype /Type0 /BaseFont /Custom /Encoding /Identity-H /ToUnicode ${cm} 0 R /DescendantFonts [<< /Type /Font /Subtype /CIDFontType2 /DW 600 >>] >>`]);
  }
  const fonts = `/Font << /F1 ${f1} 0 R${f2 ? ` /F2 ${f2} 0 R` : ''} >>`;
  const kids: number[] = [];
  for (const content of pages) {
    const data = opts.compress ? zlibSync(enc.encode(content)) : enc.encode(content);
    const c = add([`<< /Length ${data.length}${opts.compress ? ' /Filter /FlateDecode' : ''} >>\nstream\n`, data, '\nendstream']);
    kids.push(add([`<< /Type /Page /Parent ${pagesObj} 0 R /MediaBox [0 0 595 842] /Resources << ${fonts} >> /Contents ${c} 0 R >>`]));
  }
  objs[catalog - 1] = [`<< /Type /Catalog /Pages ${pagesObj} 0 R >>`];
  objs[pagesObj - 1] = [`<< /Type /Pages /Kids [${kids.map(k => `${k} 0 R`).join(' ')}] /Count ${kids.length} >>`];
  const parts: Uint8Array[] = [enc.encode('%PDF-1.5\n')];
  objs.forEach((o, i) => { if (!o.length) return; parts.push(enc.encode(`${i + 1} 0 obj\n`)); for (const p of o) parts.push(typeof p === 'string' ? enc.encode(p) : p); parts.push(enc.encode('\nendobj\n')); });
  parts.push(enc.encode(`trailer\n<< /Size ${objs.length + 1} /Root ${catalog} 0 R${opts.encrypt ? ' /Encrypt 99 0 R' : ''} >>\n%%EOF\n`));
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) { out.set(p, at); at += p.length; }
  return out;
}

/** A content stream drawing rows of cells at fixed column positions, one Tj per cell. */
function tableStream(rows: string[][], cols: number[], top = 700, title?: string): string {
  let s = 'BT /F1 10 Tf\n';
  if (title) s += `1 0 0 1 72 760 Tm (${title}) Tj\n`;
  rows.forEach((r, i) => r.forEach((cell, j) => { s += `1 0 0 1 ${cols[j]} ${top - i * 14} Tm (${cell}) Tj\n`; }));
  return s + 'ET';
}

describe('PDF text reader', () => {
  it('reads positioned text from plain and Flate-packed content streams', () => {
    for (const compress of [false, true]) {
      const pdf = makePdf([tableStream([['Name', 'Age'], ['Alice', '30']], [72, 200])], { compress });
      const t = readPdfText(pdf);
      expect(t.pages).toBe(1);
      expect(t.items.map(i => i.str)).toEqual(['Name', 'Age', 'Alice', '30']);
      expect(t.items[1].x).toBeCloseTo(200);
      expect(t.items[2].y).toBeCloseTo(686);
      // Helvetica widths: "Name" is 722+556+833+556 thousandths of 10pt
      expect(t.items[0].w).toBeCloseTo(26.67, 1);
    }
  });

  it('follows Td, T*, TJ kerning, escapes and the graphics matrix', () => {
    const content = 'q 1 0 0 1 10 20 cm BT /F1 12 Tf 14 TL 50 600 Td (A\\(1\\)) Tj T* [(Ne) -40 (w)] TJ 0 -14 Td [(Left) -3000 (Right)] TJ 0 -14 Td [(New) -250 (York)] TJ ET Q';
    const t = readPdfText(makePdf([content]));
    expect(t.items[0]).toMatchObject({ str: 'A(1)', x: 60, y: 620, size: 12 });
    expect(t.items[1].y).toBeCloseTo(606);
    // a small kerning gap stays in one piece, a wide one starts a new piece of the same run
    expect(t.items.map(i => i.str)).toEqual(['A(1)', 'New', 'Left', 'Right', 'New', 'York']);
    expect(t.items[2].run).toBe(t.items[3].run);
    expect(t.items[3].x - t.items[2].x).toBeGreaterThan(36);
    // a word gap splits the run, and lining up joins the words again; the column gap does not
    expect(pageLines(t.items).map(l => l.atoms.map(a => a.text))).toEqual([['A(1)'], ['New'], ['Left', 'Right'], ['New York']]);
  });

  it('finds fonts kept in a compressed object stream', () => {
    const t = readPdfText(makePdf([tableStream([['Name', 'Age']], [72, 200])], { objStm: true, compress: true }));
    expect(t.items.map(i => i.str)).toEqual(['Name', 'Age']);
    expect(t.items[0].w).toBeCloseTo(26.67, 1);
  });

  it('decodes two-byte text through a ToUnicode map', () => {
    const cmap = '/CIDInit /ProcSet findresource begin 12 dict begin begincmap 1 begincodespacerange <0000> <FFFF> endcodespacerange 2 beginbfchar <0001> <0043> <0002> <00E9> endbfchar 1 beginbfrange <0010> <0012> <0061> endbfrange endcmap end end';
    expect(parseCMap(cmap).bytes).toBe(2);
    const t = readPdfText(makePdf(['BT /F2 10 Tf 72 700 Td <000100020010001100120002> Tj ET'], { cmap }));
    expect(t.items[0].str).toBe('Céabcé');
  });

  it('refuses an encrypted file and explains an empty one', () => {
    expect(() => readPdfText(makePdf(['BT ET'], { encrypt: true }))).toThrow(/encrypted/);
    expect(() => readPdfText(enc.encode('hello'))).toThrow(/not a PDF/);
    const t = readPdfText(makePdf(['0 0 m 100 100 l S']));
    expect(t.items).toEqual([]);
    expect(t.notes.join(' ')).toMatch(/scanned/i);
  });
});

describe('finding tables in a PDF', () => {
  const head = ['Region', 'Product', 'Units', 'Revenue'];
  const body = (from: number, n: number) => Array.from({ length: n }, (_, i) => [['North', 'South', 'East'][(from + i) % 3], `Item ${from + i}`, String((from + i) * 3), ((from + i) * 12.5).toFixed(2)]);

  it('finds a table under a title and a paragraph, with its heading row', () => {
    const content = tableStream([head, ...body(1, 5)], [72, 160, 260, 320], 700, 'Quarterly sales report')
      .replace('ET', '1 0 0 1 72 740 Tm (This paragraph explains the numbers below and is not a table.) Tj ET');
    const tables = findPdfTables(readPdfText(makePdf([content])).items);
    expect(tables).toHaveLength(1);
    expect(tables[0].name).toBe('Table 1');
    expect(tables[0].rows[0]).toEqual(head);
    expect(tables[0].rows[1]).toEqual(['South', 'Item 1', '3', '12.50']);
    expect(tables[0].rows).toHaveLength(6);
  });

  it('joins a table that runs on to the next page and drops the repeated heading', () => {
    const pdf = makePdf([tableStream([head, ...body(1, 20)], [72, 160, 260, 320]), tableStream([head, ...body(21, 10)], [72, 160, 260, 320])], { compress: true });
    const tables = findPdfTables(readPdfText(pdf).items);
    expect(tables).toHaveLength(1);
    expect(tables[0]).toMatchObject({ page: 1, endPage: 2 });
    expect(tables[0].rows).toHaveLength(31);
    expect(tables[0].rows[30][1]).toBe('Item 30');
  });

  it('keeps two separate tables apart and picks one by name', () => {
    const a = tableStream([['A', 'B'], ['1', '2'], ['3', '4']], [72, 200], 760);
    const b = tableStream([['X', 'Y', 'Z'], ['5', '6', '7'], ['8', '9', '10']], [72, 150, 300], 500);
    const tables = findPdfTables(readPdfText(makePdf([a + '\n' + b])).items);
    expect(tables.map(t => t.rows[0])).toEqual([['A', 'B'], ['X', 'Y', 'Z']]);
    expect(pickPdfTable(tables, 'table 2')?.rows[1]).toEqual(['5', '6', '7']);
    expect(pickPdfTable(tables)?.name).toBe('Table 1');
    expect(pickPdfTable(tables, 'Table 9')).toBeNull();
  });

  it('splits columns by the white space running down the lines, however narrow', () => {
    // a tight spreadsheet export: right-aligned numbers end 2pt before the next column starts
    const p = (str: string, x: number, y: number, w: number, run: number): TextPiece => ({ str, x, y, w, size: 10, page: 1, run });
    const items: TextPiece[] = [
      p('Name', 58, 754, 27, 1), p('Age', 89, 754, 18, 2), p('City', 115, 754, 17, 3),
      p('Alice', 58, 741, 22, 4), p('30', 102, 741, 11, 5), p('Paris', 115, 741, 23, 6),
      p('Bob', 58, 729, 18, 7), p('41', 102, 729, 11, 8), p('New York', 115, 729, 43, 9),
    ];
    expect(findPdfTables(items)[0].rows).toEqual([['Name', 'Age', 'City'], ['Alice', '30', 'Paris'], ['Bob', '41', 'New York']]);
    // words of one run with a word-sized gap stay together in one cell
    const words = pageLines([p('Item', 100, 500, 20, 1), p('12', 123, 500, 10, 1), p('99', 200, 500, 10, 2)]);
    expect(words[0].atoms.map(a => a.text)).toEqual(['Item 12', '99']);
  });

  it('ignores ordinary paragraphs', () => {
    const content = 'BT /F1 10 Tf 72 700 Td (One line of prose.) Tj 0 -14 Td (Another line of prose.) Tj 0 -14 Td (And a third.) Tj ET';
    expect(findPdfTables(readPdfText(makePdf([content])).items)).toEqual([]);
  });

  it('loads a picked table as a typed frame, the way a saved query reads it', async () => {
    const pdf = makePdf([tableStream([head, ...body(1, 4)], [72, 160, 260, 320])]);
    expect(sniffFormat(pdf)).toBe('pdf');
    expect(formatFromName('Statement.PDF')).toBe('pdf');
    expect(pdfTables(pdf).tables).toHaveLength(1);
    const f = await bytesToFrame(pdf, 'pdf', { table: 'Table 1' }, 'dmy');
    expect(f.headers).toEqual(head);
    expect(f.rows[0]).toEqual(['South', 'Item 1', 3, 12.5]);
    await expect(bytesToFrame(pdf, 'pdf', { table: 'Table 4' }, 'dmy')).rejects.toThrow(/no Table 4/);
    await expect(bytesToFrame(makePdf(['BT ET']), 'pdf', {}, 'dmy')).rejects.toThrow(/No tables/);
  });
});
