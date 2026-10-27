import { describe, expect, it } from 'vitest';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { Model } from '../model';
import { CalcEngine } from '../calc';
import { converse } from '../assistant';
import { isBlankQuestion } from '../assistant/blanks';

function fixture(duplicate = false, rate = false) {
  let wb = createWorkbook('Subscriptions');
  for (const name of duplicate ? ['Subscriptions', 'Archive'] : ['Subscriptions']) {
    const rows = [
      ['Subscription ID', 'Churn Date', 'Status', 'Revenue', ...(rate ? ['Churn Rate'] : [])],
      ['S1', null, 'Active', 100, ...(rate ? [null] : [])],
      ['S2', '', 'Active', 200, ...(rate ? [0] : [])],
      ['S3', '2026-09-01', 'Churned', 300, ...(rate ? [0.2] : [])],
      ['S4', '   ', 'Churned', 400, ...(rate ? [null] : [])],
    ];
    const sh = createSheet(name, rows);
    wb = { ...wb, sheets: [...wb.sheets, sh] };
    wb = createTable(wb, sh.id, { r1: 0, c1: 0, r2: 4, c2: rate ? 4 : 3 }, name).wb;
  }
  return new Model(wb, new CalcEngine(wb));
}

describe('Ask blank semantics and field grounding', () => {
  it.each([
    'what does empty variable in chrun date show ?',
    'what does empty variable in churn date show ?',
    'what does no value in Churn Date showcase?',
    'what do missing values in churn_date mean?',
    'explain null values in Churn Date',
  ])('explains missing dates without inventing churn: %s', question => {
    const r = converse(question, fixture())!;
    expect(r.text).toMatch(/Churn Date.*3 blank cells.*75%/);
    expect(r.points.join(' ')).toContain('Active: 2');
    expect(r.points.join(' ')).toContain('Churned: 1');
    expect(r.points.join(' ')).toContain('date alone cannot prove');
    expect(r.visual).toBeUndefined();
    expect(r.build).toBeUndefined();
    expect(r.caveats?.length).toBeGreaterThan(0);
    expect(r.actions?.join(' ')).not.toMatch(/replace.*with 0|COALESCE/);
  });

  it('asks about an absent churn rate instead of substituting churn date', () => {
    const r = converse('what does no value in chhurn rate showcase ?', fixture())!;
    expect(r.text).toContain('could not identify');
    expect(r.choices?.length).toBeGreaterThan(0);
    expect(r.visual).toBeUndefined();
  });

  it('uses the real rate column and counts zero as filled', () => {
    const r = converse('what does no value in Churn Rate showcase?', fixture(false, true))!;
    expect(r.text).toMatch(/Churn Rate.*2 blank cells.*50%/);
    expect(r.points.join(' ')).toContain('A blank is not a zero');
  });

  it('asks which table when identical field names occur', () => {
    const model = fixture(true);
    const r = converse('explain blank values in Churn Date', model)!;
    expect(r.choices).toHaveLength(2);
    for (const choice of r.choices!) {
      const selected = converse(choice.ask, model)!;
      expect(selected.choices).toBeUndefined();
      expect(selected.text).toContain(choice.label.split('.')[0]);
      expect(selected.text).toContain('3 blank cells');
    }
  });

  it('does not silently choose another column for an unknown field', () => {
    const r = converse('why is Cancellation Reason blank?', fixture())!;
    expect(r.choices?.length).toBeGreaterThan(0);
    expect(r.text).not.toContain('3 blank cells');
  });

  it.each(['show rows where Churn Date is blank', 'count blank values in Churn Date',
    'how many Churn Date values are missing?', 'fill blank values in Revenue with 0',
    'replace missing Revenue with 0', 'filter rows where Status is blank',
    'create a chart of blank values in Churn Date', 'make a chart of blank values in Churn Date',
    'calculate count of blank values in Churn Date', 'plot blank values in Churn Date'])('does not steal another operation: %s', q => {
    expect(isBlankQuestion(q, q)).toBe(false);
  });

  it('labels large-table preview counts explicitly', () => {
    const model = fixture();
    model.wb.tables[0].big = { view: 'subscriptions', fileName: 'subscriptions.csv', kind: 'csv', rows: 1000, columns: [
      { name: 'Subscription ID', type: 'VARCHAR' }, { name: 'Churn Date', type: 'VARCHAR' },
      { name: 'Status', type: 'VARCHAR' }, { name: 'Revenue', type: 'DOUBLE' },
    ] };
    const r = converse('explain missing Churn Date', model)!;
    expect(r.text).toMatch(/^Preview only:/);
    expect(r.caveats?.join(' ')).toContain('4 preview rows out of 1,000');
  });

  it('does not label nonblank values as valid', () => {
    const r = converse('why is Revenue blank?', fixture())!;
    expect(r.text).toContain('no blank cells');
    expect(r.points.join(' ')).toContain('may still contain errors');
  });
});
