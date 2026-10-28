import { describe, expect, it } from 'vitest';
import { openDataset } from '../interpret/eval/datasets';
import { answerQuestion, evidenceFor, figuresIn, agrees } from '../interpret/answer';
import { interpret, schemaOf } from '../interpret';
import { readQuery } from '../interpret/query';
import { executeTaskPlan } from '../taskPlan/execute';
import { workbookContext } from '../taskPlan/context';
import { useStore } from '../../store/store';

describe('answers show their working', () => {
  it('gives the reading, the parts of an average, rows used and the query', () => {
    const m = openDataset('hr');
    const r = answerQuestion('average salary by department', m)!;
    expect(r.text).toMatch(/Average Monthly Income by Department/);
    expect(r.evidence!.join('\n')).toMatch(/Read as: average Monthly Income from Employees, by Department/);
    expect(r.evidence!.join('\n')).toMatch(/= total [\d,.]+ \/ \d+ filled rows = /);
    expect(r.evidence!.join('\n')).toMatch(/Rows used: all \d+ rows/);
    expect(r.evidence!.at(-1)).toMatch(/^Query: FROM Employees GROUP BY Department VALUES AVG\(Employees\[Monthly Income\]\)/);
    expect(r.visual?.type).toBe('bar');
  });

  it('says how many rows the filters kept', () => {
    const m = openDataset('hr');
    const r = answerQuestion('how many employees left', m)!;
    expect(r.evidence!.join('\n')).toMatch(/Rows used: \d+ of \d+ rows match the filters/);
    expect(r.evidence!.join('\n')).toMatch(/Filters: Attrition is Yes/);
  });

  it('counts the blanks it left out instead of treating them as zero', () => {
    const m = openDataset('saas');
    const read = readQuery('average resolution hours', schemaOf(m));
    if (!('spec' in read)) throw new Error('not read');
    const e = evidenceFor(read.spec, m);
    expect(e.rowsTotal).toBeGreaterThan(0);
    const b = e.blanks.find(x => /Resolution/.test(x.column));
    expect(b && b.count).toBeGreaterThan(0);
  });

  it('matches stated figures to calculated ones, to the rounding shown', () => {
    expect(agrees(figuresIn('Human Resources is highest, at 7,466.'), [7466.15])).toBe(true);
    expect(agrees(figuresIn('Sales came to 1.2M.'), [1_204_000])).toBe(true);
    expect(agrees(figuresIn('There are 9 leavers.'), [7])).toBe(false);
  });
});

describe('preview, apply, undo', () => {
  it('previews a mixed request, runs it as one step, and undoes it', async () => {
    const m = openDataset('retail');
    const read = interpret('Rename table Orders to Sales.\nTotal sales by region as a bar chart.', m, workbookContext(m));
    expect(read.clarifications.map(c => c.question)).toEqual([]);
    expect(read.readings.map(r => r.intent)).toEqual(['edit', 'chart']);
    const before = useStore.getState().wb;
    const run = await executeTaskPlan(read.plan, workbookContext(m), { workbook: before });
    expect(run.outcomes.every(o => o.status === 'done')).toBe(true);
    expect(useStore.getState().wb.tables.some(t => t.name === 'Sales')).toBe(true);
    useStore.getState().undo();
    expect(useStore.getState().wb.tables.some(t => t.name === 'Orders')).toBe(true);
    expect(useStore.getState().wb.reports.flatMap(r => r.pages.flatMap(p => p.visuals))).toHaveLength(before.reports.flatMap(r => r.pages.flatMap(p => p.visuals)).length);
  });
});
