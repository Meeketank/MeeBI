// Single Ask requests build exactly what they name, on any data: a decomposition tree, a chart
// named by its kind alone, a composite index, a column defined in words, a measure, a rate chart,
// a key influencers visual, and what a blank means. What is built gives values and exports.

import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse, type Reply } from '../assistant';
import { applyBuild } from '../../store/askBuild';
import { buildModel } from '../../io/pbiModel';
import { globalSuperstore } from './fixtures/globalSuperstore';
import { hrCaseRows } from './fixtures/hrCase';
import { studentRows } from './fixtures/students';
import { isError } from '../types';

const st = () => useStore.getState();
function open(rows: unknown[][], name: string, dateCols: number[] = []) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  for (let r = 1; r < rows.length; r++) for (const c of dateCols) { const cell = ws[XLSX.utils.encode_cell({ r, c })]; if (cell && typeof cell.v === 'number') cell.z = 'dd-mm-yyyy'; }
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
  st().openWorkbook(mergeImport(createWorkbook(name), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}
const ask = (q: string): Reply => { const r = converse(q, st().model); expect(r, q).not.toBeNull(); return r!; };
const col = (name: string) => { const t = st().wb.tables[0]; const ds = st().model.dataset(t.id)!; return ds.cols[ds.headers.indexOf(name)]; };
const measure = (name: string) => { const m = st().wb.measures.find(x => x.name === name)!; return st().model.evalMeasure(m, []); };

describe('charts named in a single request', () => {
  it('makes a decomposition tree over the fields named, even with a typo', () => {
    open(studentRows(), 'Students');
    const r = ask('Make a decomposition tee for location and category and ethnicity');
    expect(r.visual?.type).toBe('decomposition');
    expect(r.visual!.category.map(f => f.column)).toEqual(['location', 'category', 'ethnicity']);
  });

  it('makes a chart asked for by its kind alone, with fields picked from the data, not a SQL query', () => {
    open(studentRows(), 'Students');
    for (const [q, type] of [['Make a composite tree chart', 'decomposition'], ['make a treemap', 'treemap'], ['create a pie chart', 'pie'], ['make a matrix', 'matrix']] as const) {
      const r = ask(q);
      expect(r.sql, q).toBeUndefined();
      expect(r.visual?.type ?? r.build?.visuals[0]?.type, q).toBe(type);
      expect(r.points[0], q).toMatch(/You did not say what to show/);
    }
    open(globalSuperstore(400), 'Store', [2, 3, 4]);
    const tree = ask('Make a composite tree chart');
    expect(tree.visual?.type).toBe('decomposition');
    expect(tree.visual!.values[0].column).toBe('Sales');
  });

  it('keeps a histogram, one table of every field, and a key influencers visual', () => {
    open(studentRows(), 'Students');
    const h = ask('make a histogram of grade');
    expect(h.visual?.type).toBe('histogram');
    expect(h.build).toBeUndefined();
    const t = ask('make a table of student_id, category and grade').build!;
    expect(t.visuals).toHaveLength(1);
    expect(t.visuals[0].category.map(f => f.column)).toEqual(['student_id', 'category']);
    open(hrCaseRows(400), 'HR', [9, 10]);
    const ki = ask('make a key influencers visual for attrition');
    expect(ki.visual?.type).toBe('keyInfluencers');
    expect(ki.visual!.values[0].column).toBe('Attrition');
    expect(ki.visual!.category.length).toBeGreaterThanOrEqual(4);
  });

  it('charts a rate as a measure, by the fields named', () => {
    open(hrCaseRows(400), 'HR', [9, 10]);
    const r = ask('make a decomposition tree of attrition rate by department, jobrole and overtime');
    const v = r.build!.visuals[0];
    expect(v.type).toBe('decomposition');
    expect(v.category.map(f => f.column)).toEqual(['Department', 'JobRole', 'OverTime']);
    expect(r.build!.measures[0].formula).toMatch(/DIVIDE \( CALCULATE \( COUNTROWS \( Sheet1 \), Sheet1\[Attrition\] = "Yes" \)/);
    applyBuild(r.build!);
    const rate = measure('Attrition Rate') as number;
    expect(rate).toBeCloseTo(col('Attrition').filter(x => x === 'Yes').length / 400, 6);
  });
});

describe('columns, indexes and measures from one sentence', () => {
  it('makes a composite index on HR data, with its measure and visuals, and exports it', () => {
    open(hrCaseRows(400), 'HR', [9, 10]);
    const r = ask('Create a composite “Engagement Index” combining JobSatisfaction, EnvironmentSatisfaction, RelationshipSatisfaction, and WorkLifeBalance');
    expect(r.text).toMatch(/^Engagement Index made as a calculated column/);
    expect(r.build!.columns[0].formula).toBe('=([@[JobSatisfaction]]+[@[EnvironmentSatisfaction]]+[@[RelationshipSatisfaction]]+[@[WorkLifeBalance]])/4');
    const res = applyBuild(r.build!);
    expect(res.problems).toEqual([]);
    const ix = col('Engagement Index') as number[];
    const js = col('JobSatisfaction') as number[], es = col('EnvironmentSatisfaction') as number[], rs = col('RelationshipSatisfaction') as number[], wl = col('WorkLifeBalance') as number[];
    expect(ix[0]).toBeCloseTo((js[0] + es[0] + rs[0] + wl[0]) / 4, 9);
    expect(typeof measure('Avg Engagement Index')).toBe('number');
    expect(res.visuals.map(v => v.type)).toEqual(['card', 'bar']);
    const b = buildModel(st().wb, st().model, 'HR');
    expect(b.tables[0].calc.map(c => c.name)).toContain('Engagement Index');
  });

  it('says clearly which columns are missing on data without them', () => {
    open(globalSuperstore(300), 'Store', [2, 3, 4]);
    const r = ask('Create a composite "Engagement Index" combining JobSatisfaction, EnvironmentSatisfaction, RelationshipSatisfaction, and WorkLifeBalance');
    expect(r.text).toMatch(/^None of "JobSatisfaction", "EnvironmentSatisfaction", "RelationshipSatisfaction" and "WorkLifeBalance" is a column in this data, so I could not make the Engagement Index/);
    expect(r.build).toBeUndefined();
  });

  it('scales columns of different ranges to 0 to 100 and leaves blank rows out', () => {
    open(studentRows(), 'Students');
    const r = ask('Create a composite Engagement Index combining attendance, study_hours and math_level');
    expect(r.build!.columns[0].formula).toMatch(/^=IF\(OR\(ISBLANK\(\[@\[math_level\]\]\)\),BLANK\(\),ROUND\(/);
    applyBuild(r.build!);
    const ix = col('Engagement Index');
    const ml = col('math_level');
    ix.forEach((v, i) => { if (ml[i] === null || ml[i] === '') expect(v === null || v === '').toBe(true); else { expect(typeof v).toBe('number'); expect(v as number).toBeGreaterThanOrEqual(0); expect(v as number).toBeLessThanOrEqual(100); } });
  });

  it('makes columns written in words: if and else, bands with labels, a flag, a tenure', () => {
    open(studentRows(), 'Students');
    const pass = ask('add a column pass that is Pass when grade is at least 60 else Fail');
    expect(pass.build!.columns[0]).toEqual({ name: 'Pass', formula: '=IF([@[grade]]>=60,"Pass","Fail")' });
    const band = ask('create a calculated column grade band: low under 60, medium 60 to 80, high above 80');
    expect(band.build!.columns[0].formula).toBe('=IF(ISBLANK([@[grade]]),"(Blank)",IF([@[grade]]<60,"low",IF([@[grade]]<=80,"medium","high")))');
    applyBuild(pass.build!);
    applyBuild(band.build!);
    const g = col('grade') as number[];
    expect(col('Pass').every((v, i) => v === (g[i] >= 60 ? 'Pass' : 'Fail'))).toBe(true);
    expect(col('Grade Band').every((v, i) => v === (g[i] < 60 ? 'low' : g[i] <= 80 ? 'medium' : 'high'))).toBe(true);

    open(hrCaseRows(400), 'HR', [9, 10]);
    const flag = ask('create an attrition risk flag where overtime is yes and jobsatisfaction is 1');
    expect(flag.build!.columns[0]).toEqual({ name: 'Attrition Risk Flag', formula: '=IF(AND([@[OverTime]]="Yes",[@[JobSatisfaction]]=1),"High risk","Low risk")' });
    const tenure = ask('create a tenure column in years from dateofjoining to dateofliving');
    expect(tenure.build!.columns[0].formula).toBe('=IF(ISBLANK([@[Dateofjoining]]),BLANK(),ROUND(([@[Dateofliving]]-[@[Dateofjoining]])/365.25,1))');
    applyBuild(flag.build!);
    const ot = col('OverTime'), js = col('JobSatisfaction');
    expect(col('Attrition Risk Flag').every((v, i) => v === (ot[i] === 'Yes' && js[i] === 1 ? 'High risk' : 'Low risk'))).toBe(true);
  });

  it('makes a measure from words, and says so when it cannot', () => {
    open(hrCaseRows(400), 'HR', [9, 10]);
    const rate = ask('make a measure attrition rate');
    expect(rate.build!.measures[0].name).toBe('Attrition Rate');
    const leavers = ask('create a measure count of leavers');
    expect(leavers.build!.measures[0].formula).toBe('CALCULATE ( COUNTROWS ( Sheet1 ), Sheet1[Attrition] = "Yes" )');
    applyBuild(leavers.build!);
    expect(measure('Count Of Leavers')).toBe(col('Attrition').filter(x => x === 'Yes').length);
    open(studentRows(), 'Students');
    const none = ask('create a measure pass rate');
    expect(none.text).toMatch(/^I could not work out the measure "pass rate"/);
    expect(none.sql).toBeUndefined();
  });
});

describe('questions about the data', () => {
  it('says what a blank means and how the blank rows differ', () => {
    open(studentRows(), 'Students');
    const r = ask('what does blank value in math_level indicate');
    expect(r.text).toMatch(/column "math_level" has \d+ blank cells/);
    const all = r.points.join(' ');
    expect(all).toMatch(/Rows with a blank math_level average [\d.]+ grade, against [\d.]+ where math_level is filled/);
    expect(all).toMatch(/A blank is not a zero/);
    expect(all).toMatch(/not assessed/);
  });

  it('uses the cost per leaver the question gives in a what-if', () => {
    open(hrCaseRows(400), 'HR', [9, 10]);
    const r = ask('what if attrition rises 10%, what is the cost at 25000 per leaver');
    expect(r.points.join(' ')).toMatch(/At 25\.0K per leaver/);
  });

  it('every value it builds is a value, not an error', () => {
    open(studentRows(), 'Students');
    const r = ask('add a column called Hours Band: light under 8, normal 8 to 15, heavy above 15');
    applyBuild(r.build!);
    expect(col('Hours Band').some(isError)).toBe(false);
  });
});
