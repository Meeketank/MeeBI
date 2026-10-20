import { describe, it, expect, beforeEach } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { readRowConditions, sayCond, type ColumnInfo } from '../conditions';
import { translateEnglish } from '../../macros/english';
import { blockHeaders, blockValues } from '../../macros/block';
import { runMacro } from '../../macros/runtime';
import { converse } from '../assistant';

// Sentences are read from their structure and the file's own headings and values, so the
// same request worded many ways (and on a file nobody has seen) comes out the same.

let seed = 5;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];

/** A skills sheet like an HR export, with headings in its own words. */
function skillRows(): unknown[][] {
  seed = 5;
  const rows: unknown[][] = [['Emp ID', 'Associate Name', 'Grade', 'Primary Skills', 'Secondary Skills', 'Primary Skills Family', 'Total Exp (Yrs)', 'Bill Rate (USD)', 'Base Location', 'Account']];
  const first = ['Asha', 'Ravi', 'Neha', 'Vikram', 'Priya', 'Arjun', 'Sneha', 'Rahul', 'Kiran', 'Meera'];
  for (let i = 0; i < 400; i++) {
    const ps = pick(['Testing', 'Testing', 'Java', 'Python', 'Selenium', '.NET']);
    rows.push([`E${1000 + i}`, `${pick(first)} ${String.fromCharCode(65 + (i % 26))}${i}`, pick(['G4', 'G5', 'G6', 'G7']), ps, pick(['Testing', 'SQL', 'Automation', 'Java']),
      ps === 'Testing' ? pick(['QE++', 'QE', 'Manual QA']) : pick(['Dev', 'Data']), Math.round(rnd() * 250) / 10, i === 17 ? 140 : Math.round(20 + rnd() * 79), pick(['Pune', 'Chennai', 'Bangalore']), pick(['Acme', 'Globex', 'Initech'])]);
  }
  return rows;
}

const COLS: ColumnInfo[] = [
  { name: 'Emp ID', numeric: false, values: ['E1000', 'E1001'] },
  { name: 'Associate Name', numeric: false, values: ['Asha A0', 'Ravi B1'] },
  { name: 'Primary Skills', numeric: false, values: ['Testing', 'Java', 'Python', 'Selenium', '.NET'] },
  { name: 'Secondary Skills', numeric: false, values: ['Testing', 'SQL', 'Automation', 'Java'] },
  { name: 'Primary Skills Family', numeric: false, values: ['QE++', 'QE', 'Manual QA', 'Dev', 'Data'] },
  { name: 'Total Exp (Yrs)', numeric: true, values: [] },
  { name: 'Bill Rate (USD)', numeric: true, values: [] },
  { name: 'Base Location', numeric: false, values: ['Pune', 'Chennai', 'Bangalore'] },
  { name: 'Billable', numeric: false, values: ['Yes', 'No'] },
];
const read = (s: string) => {
  const quoted: string[] = [];
  const text = s.replace(/'([^']*)'|"([^"]*)"/g, (_m, a, b) => { quoted.push(a ?? b); return `\u0001${quoted.length - 1}\u0001`; });
  const r = readRowConditions(text, COLS, { quoted });
  return r.unsupported ? `unsupported: ${r.unsupported}` : r.conds.map(sayCond).join(' AND ');
};

describe('reading conditions from a sentence', () => {
  const testersNotQE = 'Primary Skills is "Testing" AND Secondary Skills is "Testing" AND Primary Skills Family is not "QE++"';
  it('reads the same request however it is worded', () => {
    for (const s of [
      "where the primary and secondary skills are both 'testing', excluding any records where the primary skill family is 'qe++'",
      'primary skills is testing and secondary skills is testing but not where primary skills family is QE++',
      'primary skill testing, secondary skill testing, except the QE++ family',
      'both primary and secondary skills are Testing excluding primary skills family QE++',
      'primary & secondary skill = testing and primary skill family other than QE++',
    ]) expect(read(s), s).toBe(testersNotQE);
  });

  it('finds headings said loosely, and values without their heading', () => {
    expect(read('employees in pune with more than 10 years experience')).toBe('Base Location is "Pune" AND Total Exp (Yrs) is more than 10');
    expect(read('with exp above 5 and billing rate under 60')).toBe('Total Exp (Yrs) is more than 5 AND Bill Rate (USD) is less than 60');
    expect(read('10 years or more experience')).toBe('Total Exp (Yrs) is at least 10');
    expect(read('15+ years experience')).toBe('Total Exp (Yrs) is at least 15');
    expect(read('people whose name starts with "A"')).toBe('Associate Name starts with "A"');
    expect(read('testers in Chennai')).toBe('Primary Skills is "Testing" AND Base Location is "Chennai"');
  });

  it('keeps lists, "not", "or" and "either" apart', () => {
    expect(read('everyone except Pune and Chennai')).toBe('Base Location is not "Pune" or "Chennai"');
    expect(read('everyone in Pune, Chennai or Bangalore whose primary skill is Java')).toBe('Base Location is "Pune", "Chennai" or "Bangalore" AND Primary Skills is "Java"');
    expect(read('location is pune or chennai and billable is no')).toBe('Base Location is "Pune" or "Chennai" AND Billable is "No"');
    expect(read('primary skills family is not QE and not Dev')).toBe('Primary Skills Family is not "QE" AND Primary Skills Family is not "Dev"');
    expect(read('bill rate between 50 and 80 except chennai')).toBe('Bill Rate (USD) is between 50 and 80 AND Base Location is not "Chennai"');
    expect(read('bill rate is at least 90 or location is Pune')).toBe('(Bill Rate (USD) is at least 90 or Base Location is "Pune")');
    expect(read('either primary or secondary skill is java')).toBe('(Primary Skills is "Java" or Secondary Skills is "Java")');
    expect(read('rows where location isn\'t pune')).toBe('Base Location is not "Pune"');
  });
});

describe('plain-English macros on a file nobody has seen', () => {
  const open = () => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(skillRows()), 'Skills');
    useStore.getState().openWorkbook(mergeImport(createWorkbook('T'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
  };
  const plan = (say: string) => {
    const s = useStore.getState();
    const sh = (n: string | null) => (n ? s.wb.sheets.find(x => x.name.toLowerCase() === n.toLowerCase()) : undefined) ?? s.wb.sheets.find(x => x.id === s.activeSheetId)!;
    return translateEnglish(say, s.wb.sheets.map(x => x.name), n => blockHeaders(sh(n), s.wb.tables), n => blockValues(sh(n), s.wb.tables, (r, c) => s.engine.getValue(sh(n).id, r, c)));
  };
  const source = () => skillRows().slice(1);
  const count = (pred: (r: unknown[]) => boolean) => source().filter(pred).length;
  const cells = (name: string) => useStore.getState().wb.sheets.find(x => x.name === name)!.rows.map(r => (r ?? []).slice(0, 10).map(v => (v === undefined ? null : v)));
  beforeEach(open);

  it('makes the Non-QE sheet from one long sentence and leaves the original as it was', async () => {
    const before = JSON.stringify(cells('Skills'));
    const p = plan("Create a new sheet called 'Non-QE' containing filtered data where the primary and secondary skills are both 'testing', excluding any records where the primary skill family is 'qe++'");
    expect(p.problems).toEqual([]);
    expect(p.steps[0].say).toBe('Copy rows where Primary Skills is "Testing" and Secondary Skills is "Testing" and Primary Skills Family is not "QE++" to a new sheet "Non-QE"');
    const r = await runMacro({ name: 't', code: p.code });
    expect(r.error ?? '').toBe('');
    const want = count(x => x[3] === 'Testing' && x[4] === 'Testing' && x[5] !== 'QE++');
    expect(want).toBeGreaterThan(10);
    expect(r.output.join(' ')).toContain(`Copied ${want} rows`);
    expect(JSON.stringify(cells('Skills'))).toBe(before);
    expect(useStore.getState().wb.sheets.find(x => x.name === 'Non-QE')).toBeTruthy();
  });

  it('reads many wordings of a copy, delete, highlight or filter', () => {
    const say = (x: string) => { const p = plan(x); expect(p.problems, x).toEqual([]); return p.steps[0].say; };
    expect(say('make a sheet Pune Seniors with everyone in Pune who has more than 15 years experience')).toBe('Copy rows where Base Location is "Pune" and Total Exp (Yrs) is more than 15 to a new sheet "Pune Seniors"');
    expect(say('I need a separate tab named Seniors listing people with 15+ years exp')).toBe('Copy rows where Total Exp (Yrs) is at least 15 to a new sheet "Seniors"');
    expect(say('put all testers except the QE++ family into a sheet called T')).toBe('Copy rows where Primary Skills is "Testing" and Primary Skills Family is not "QE++" to a new sheet "T"');
    expect(say('copy everyone whose primary or secondary skill is java into a new sheet Java folks')).toBe('Copy rows where (Primary Skills is "Java" or Secondary Skills is "Java") to a new sheet "Java folks"');
    expect(say('delete rows where base location is chennai and bill rate under 30')).toBe('Delete rows where Base Location is "Chennai" and Bill Rate (USD) is less than 30');
    expect(say('highlight everyone with exp over 20 in green')).toBe('Highlight rows where Total Exp (Yrs) is more than 20 in green');
    expect(say('filter primary skills testing excluding pune')).toBe('Filter to rows where Primary Skills is "Testing"');
    expect(plan('show only pune rows then sort by bill rate descending').steps.map(x => x.say)).toEqual(['Filter to rows where Base Location is "Pune"', 'Sort by bill rate, largest / Z first']);
  });

  it('says so instead of guessing when a sheet filter cannot hold "or" across columns', () => {
    const p = plan('only rows where bill rate is at least 90 or location is Pune');
    expect(p.steps).toEqual([]);
    expect(p.problems[0]).toMatch(/or.* across different columns/);
  });

  it('copies "or" across columns when the rows go to their own sheet', async () => {
    const p = plan('copy rows with bill rate at least 90 or base location Pune to sheet Mix');
    const r = await runMacro({ name: 't', code: p.code });
    expect(r.error ?? '').toBe('');
    expect(r.output.join(' ')).toContain(`Copied ${count(x => (x[7] as number) >= 90 || x[8] === 'Pune')} rows`);
  });
});

describe('Ask about the rows themselves', () => {
  let ask: (q: string) => string;
  const open = (withCount: boolean) => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(skillRows()), 'Sheet1');
    useStore.getState().openWorkbook(mergeImport(createWorkbook('T'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
    const st = useStore.getState();
    // the count an auto-built dashboard adds, named like the rows
    if (withCount) st.addMeasure({ name: 'Employees', tableId: st.wb.tables[0].id, formula: `COUNTROWS(${st.wb.tables[0].name})`, format: '#,##0' });
    ask = q => { const r = converse(q, useStore.getState().model, {}); expect(r, q).not.toBeNull(); return [r!.text, ...r!.points].join(' '); };
  };

  it('names who has the highest or lowest value, however it is asked', () => {
    for (const withCount of [true, false]) {
      open(withCount);
      for (const q of ['highest bill rate employee in the company', 'who has the highest bill rate', 'which associate has the highest bill rate', 'whats the highest bill rate', 'employee with the max bill rate'])
        expect(ask(q), q).toMatch(/^Asha|^Ravi|^Neha|^Vikram|^Priya|^Arjun|^Sneha|^Rahul|^Kiran|^Meera/);
      expect(ask('who has the highest bill rate')).toMatch(/R17 has the highest Bill Rate: 140/);
      expect(ask('Employee with most experience')).toMatch(/highest Total Exp/);
      expect(ask('Employee with most experience')).not.toMatch(/Employees is/);
      expect(ask('least experienced employee')).toMatch(/lowest Total Exp/);
      expect(ask('top 3 employees by bill rate')).toMatch(/^The 3 employees (?:for \w+ )?with the highest Bill Rate are .*R17 at 140/);
    }
  });

  it('reads conditions in a question and lists or counts the rows', () => {
    open(true);
    const rows = skillRows().slice(1);
    const n = rows.filter(x => x[3] === 'Testing' && x[4] === 'Testing' && x[5] !== 'QE++').length;
    expect(ask('employees whose primary and secondary skills are both testing, excluding the QE++ family')).toMatch(new RegExp(`^${n} employees match`));
    const m = rows.filter(x => x[8] === 'Chennai' && (x[6] as number) > 20).length;
    expect(ask('how many employees in chennai have more than 20 years exp')).toMatch(new RegExp(`\\b${m}\\b`));
    expect(ask('who is the most experienced tester outside QE++')).toMatch(/excluding QE\+\+/);
  });
});
