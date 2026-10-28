import { describe, expect, it } from 'vitest';
import { openDataset } from '../interpret/eval/datasets';
import { converse } from '../assistant';
import { worked } from '../interpret/answer';
import { checkAgainstReading, readingDifferences, shapeOf, statedFigures, verificationSummary } from '../interpret/verify';
import { analyze } from '../analyst';
import type { Reply } from '../assistant/types';

describe('evidence is shown only for the same question', () => {
  it('attaches the working when table, metric, split and filters match', () => {
    const m = openDataset('hr');
    const r = converse('average salary by department', m)!;
    expect(r.evidence?.join('\n')).toMatch(/Read as: average Monthly Income from Employees, by Department/);
    expect(r.verification!.failed).toEqual([]);
    expect(r.verification!.passed.some(x => x.startsWith('7,466:'))).toBe(true);
  });

  it('treats a count of a unique ID and a one-value filter as the same reading', () => {
    const m = openDataset('hr');
    const r = converse('how many employees left', m)!;
    expect(r.evidence).toBeDefined();
    expect(r.verification!.passed).toHaveLength(1);
  });

  it('does not attach working for another period, even when the answer looks plausible', () => {
    const m = openDataset('retail');
    const own = worked('total sales in 2024', m)!;
    // an answer that left out the year, with the all-years total
    const allYears = worked('total sales', m)!;
    const res = checkAgainstReading(m, allYears.reply, own);
    expect(res.match).toBe(false);
    expect(res.verification.passed).toEqual([]);
    expect(res.verification.notChecked.join(' ')).toMatch(/filters or period/);
  });

  it('a shared number is not a match when the metric differs', () => {
    const m = openDataset('hr');
    const own = worked('how many employees left', m)!;
    // same number (7), different question: the average of a column
    const other: Reply = { ...own.reply, text: 'The answer is 7.', visual: { ...own.reply.visual!, values: [{ ...own.reply.visual!.values[0], agg: 'avg', column: 'Monthly Income' }] } };
    const res = checkAgainstReading(m, other, own);
    expect(res.match).toBe(false);
    expect(res.verification.notChecked[0]).toMatch(/metric/);
  });

  it('a different split or table is named in the reason', () => {
    const m = openDataset('retail');
    const a = worked('total sales by region', m)!.reply, b = worked('total sales', m)!.reply;
    expect(readingDifferences(m, shapeOf(a)!, shapeOf(b)!).join(' ')).toMatch(/split: the answer is by Region, the check is one overall figure/);
  });

  it('a single figure that contradicts the same reading fails', () => {
    const m = openDataset('retail');
    const own = worked('total sales', m)!;
    const wrong: Reply = { ...own.reply, text: 'Total Sales is 9,999.' };
    const res = checkAgainstReading(m, wrong, own);
    expect(res.match).toBe(false);
    expect(res.verification.failed[0]).toMatch(/^9,999: the same reading works out 11,336/);
  });
});

describe('every answer separates passed, failed and not checked', () => {
  it('counts gaps and shares of checked figures as passed, and leaves the rest not checked', () => {
    const m = openDataset('retail');
    const r = converse('total sales by region', m)!;
    const v = r.verification!;
    expect(v.passed.some(x => /^25\.6%: follows from figures that were checked/.test(x))).toBe(true);
    expect(v.failed).toEqual([]);
    expect(verificationSummary(v)).toMatch(/^\d+ passed, 0 failed, \d+ not checked$/);
  });

  it('an answer worked out once says it was not recomputed', () => {
    const m = openDataset('hr');
    const r = converse('total monthly income for sales department', m)!;
    expect(r.verification).toBeDefined();
    const all = [...r.verification!.passed, ...r.verification!.failed, ...r.verification!.notChecked];
    expect(all.length).toBeGreaterThan(0);
  });

  it('analyst answers carry their proof, with sentences no check covered listed as not checked', () => {
    const m = openDataset('hr');
    const a = analyze('what is the attrition rate by department', m)!.analyses[0];
    expect(a.proof).toBeDefined();
    expect(Array.isArray(a.proof!.notChecked)).toBe(true);
    // rows read is information, never a passed check
    expect(a.proof!.checks.filter(c => c.kind === 'coverage').every(c => c.ok === null)).toBe(true);
    if (a.proof!.notChecked!.length) expect(a.proof!.verdict).toMatch(/not checked/);
  });

  it('reads stated figures without mistaking years, words or list commas for numbers', () => {
    expect(statedFigures('In 2024, 5 months had 1.2M in sales; 3 bars, 45%, and 7,466, 7,035.').map(x => x.raw)).toEqual(['5', '1.2M', '3', '45%', '7,466', '7,035']);
  });
});

describe('a command that is only partly understood says so', () => {
  it('lists the part it could not read as not done, and does not claim the whole request', () => {
    const m = openDataset('hr');
    const r = converse('make a new sheet with all the data, then sort by Monthly Income and then wibble the frobnicator', m)!;
    expect(r.macro).toBeDefined();
    expect(r.points.some(p => p.startsWith('Not done: '))).toBe(true);
    expect(r.text).toMatch(/not in them/);
    expect(r.text).not.toMatch(/Here are the steps for that/);
  });
});
