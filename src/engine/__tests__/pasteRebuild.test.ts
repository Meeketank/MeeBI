import { describe, it, expect } from 'vitest';
import { parsePastedData, createWorkbookFromPastedData } from '../../io/pasteParser';

const PHOTO = `Graduating batch photo schedule

31.10.2026

Sr. No.

Programme

Branch

Semester

No. of students

Reporting Time

Venue

1

MBA Tech

Information Technology + EXTC (3) + Mechanical (1)

IX

37

11.30 am

LG 1

2

MBA Tech

Computer Engineering - Mumbai

IX

90

11.40 am

Big Seminar Hall

3

MBA Tech

Computer Engineering - Shirpur

IX

82

11.50 am

Big Seminar Hall

4

MBA Tech

AI

IX

41

12.00 noon

LG 1

5

MBA Tech

Data Science

IX

71

12.00 noon

Big Seminar Hall`;

const HEADERS = ['Sr. No.', 'Programme', 'Branch', 'Semester', 'No. of students', 'Reporting Time', 'Venue'];

describe('the graduating batch photo schedule, one cell per line', () => {
  it('rebuilds 7 columns and 5 rows with the title and date above', () => {
    const r = parsePastedData(PHOTO);
    expect(r.headers).toEqual(HEADERS);
    expect(r.rows).toHaveLength(5);
    expect(r.rows[0]).toEqual([1, 'MBA Tech', 'Information Technology + EXTC (3) + Mechanical (1)', 'IX', 37, '11.30 am', 'LG 1']);
    expect(r.rows[4]).toEqual([5, 'MBA Tech', 'Data Science', 'IX', 71, '12.00 noon', 'Big Seminar Hall']);
    expect(r.preamble).toEqual(['Graduating batch photo schedule', '31.10.2026']);
    expect(r.title).toBe('Graduating batch photo schedule');
    expect(r.question).toBeUndefined();
  });

  it('works with single line breaks and Windows line ends too', () => {
    const r = parsePastedData(PHOTO.replace(/\n\n/g, '\r\n'));
    expect(r.headers).toEqual(HEADERS);
    expect(r.rows).toHaveLength(5);
  });

  it('puts a cell that wrapped onto several lines back together', () => {
    const t = PHOTO.replace('Information Technology + EXTC (3) + Mechanical (1)', 'Information Technology +\n\nEXTC (3) + Mechanical\n\n(1)')
      .replace('Computer Engineering - Mumbai', 'Computer Engineering -\nMumbai');
    const r = parsePastedData(t);
    expect(r.headers).toEqual(HEADERS);
    expect(r.rows).toHaveLength(5);
    expect(r.rows[0][2]).toBe('Information Technology + EXTC (3) + Mechanical (1)');
    expect(r.rows[1][2]).toBe('Computer Engineering - Mumbai');
    expect(r.rows[1][4]).toBe(90);
  });

  it('writes the title and date above the table on the sheet', () => {
    const wb = createWorkbookFromPastedData(parsePastedData(PHOTO));
    const sh = wb.sheets[0];
    expect(sh.rows[0][0]).toBe('Graduating batch photo schedule');
    expect(sh.rows[1][0]).toBe('31.10.2026');
    expect(sh.rows[3]).toEqual(HEADERS);
    expect(sh.rows[4][2]).toBe('Information Technology + EXTC (3) + Mechanical (1)');
    expect(wb.tables[0].headerRow).toBe(3);
  });
});

describe('a candidate list where the Remarks cells were empty', () => {
  it('keeps 5 columns and leaves Remarks blank instead of shifting rows', () => {
    const t = ['Sr no', 'Student Name', 'Engineering Stream', 'Management Stream', 'Remarks',
      '1', 'Arindam Shorey', 'Computer', 'Finance',
      '2', 'Mahek Mistry', 'Data Science', 'Finance',
      '3', 'Ayush Gupta', 'Data Science', 'Finance',
      '4', 'Shreeya Dutta', 'Artificial Intelligence', 'Finance',
      '5', 'Kabir Shah', 'Computer', 'Marketing', 'On leave'].join('\n');
    const r = parsePastedData(t);
    expect(r.headers).toEqual(['Sr no', 'Student Name', 'Engineering Stream', 'Management Stream', 'Remarks']);
    expect(r.rows).toHaveLength(5);
    expect(r.rows[0]).toEqual([1, 'Arindam Shorey', 'Computer', 'Finance', null]);
    expect(r.rows[4]).toEqual([5, 'Kabir Shah', 'Computer', 'Marketing', 'On leave']);
  });
});

describe('other ways the same table arrives', () => {
  const rows = [
    ['1', 'MBA Tech', 'AI', 'IX', '41', '12.00 noon', 'LG 1'],
    ['2', 'MBA Tech', 'Data Science', 'IX', '71', '12.00 noon', 'Big Seminar Hall'],
  ];
  it('tab separated, with the title line on top', () => {
    const t = ['Graduating batch photo schedule\t\t\t\t31.10.2026', HEADERS.join('\t'), ...rows.map(r => r.join('\t'))].join('\n');
    const r = parsePastedData(t);
    expect(r.headers).toEqual(HEADERS);
    expect(r.rows).toHaveLength(2);
    expect(r.preamble?.[0]).toContain('Graduating batch photo schedule');
  });

  it('an HTML table with a merged title row and line breaks in cells', () => {
    const html = `<table><tr><td colspan="5"><b>Graduating batch photo schedule</b></td><td>31.10.2026</td><td></td></tr>
      <tr>${HEADERS.map(h => `<th>${h.replace('No. of students', 'No. of<br>students')}</th>`).join('')}</tr>
      <tr><td>1</td><td>MBA Tech</td><td>Information Technology +<br>EXTC (3) + Mechanical<br>(1)</td><td>IX</td><td>37</td><td>11.30 am</td><td>LG 1</td></tr>
      <tr><td>2</td><td>MBA Tech</td><td>Computer Engineering - Mumbai</td><td>IX</td><td>90</td><td>11.40 am</td><td>Big Seminar Hall</td></tr></table>`;
    const r = parsePastedData('ignored plain text', html);
    expect(r.headers).toEqual(HEADERS);
    expect(r.rows[0]).toEqual([1, 'MBA Tech', 'Information Technology + EXTC (3) + Mechanical (1)', 'IX', 37, '11.30 am', 'LG 1']);
    expect(r.preamble?.[0]).toContain('Graduating batch photo schedule');
  });

  it('an HTML table with merged headings over two rows and a row span', () => {
    const html = `<table><thead><tr><th rowspan="2">Name</th><th colspan="2">Marks</th></tr><tr><th>Maths</th><th>Science</th></tr></thead>
      <tbody><tr><td>Asha</td><td>90</td><td>80</td></tr><tr><td>Ravi</td><td>70</td><td>60</td></tr></tbody></table>`;
    const r = parsePastedData('', html);
    expect(r.headers).toEqual(['Name', 'Marks - Maths', 'Marks - Science']);
    expect(r.rows).toEqual([['Asha', 90, 80], ['Ravi', 70, 60]]);
  });

  it('space-aligned columns', () => {
    const t = 'Name      City      Amount\nAsha      Pune      100\nRavi      Delhi     200';
    const r = parsePastedData(t);
    expect(r.headers).toEqual(['Name', 'City', 'Amount']);
    expect(r.rows).toEqual([['Asha', 'Pune', 100], ['Ravi', 'Delhi', 200]]);
  });
});

describe('asking which row is the header when it is not clear', () => {
  it('asks when every cell is words and nothing reads like a column name', () => {
    const r = parsePastedData('Apple\tRed\tSweet\nBanana\tYellow\tSoft\nLime\tGreen\tSour');
    expect(r.question).toBeTruthy();
    expect(r.choices!.map(c => c.label)).toContain('No header row');
    const none = r.choices!.find(c => c.label === 'No header row')!.result;
    expect(none.rows).toHaveLength(3);
    expect(none.headers).toEqual(['Column 1', 'Column 2', 'Column 3']);
  });

  it('does not ask when the header is obvious', () => {
    expect(parsePastedData('Name,City,Amount\nAsha,Pune,100\nRavi,Delhi,200').question).toBeUndefined();
    expect(parsePastedData(PHOTO).question).toBeUndefined();
  });

  it('offers a list or a table for heading words over plain text lines', () => {
    const r = parsePastedData('Name\nCity\nAsha\nPune\nRavi\nDelhi\nMeera\nMumbai');
    expect(r.question).toBeTruthy();
    const table = r.choices!.find(c => c.label.startsWith('A table with 2'))!.result;
    expect(table.headers).toEqual(['Name', 'City']);
    expect(table.rows).toHaveLength(3);
  });
});
