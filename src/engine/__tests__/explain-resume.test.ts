import { describe, expect, it } from 'vitest';
import { openSemantic } from '../interpret/eval/semanticData';
import { interpret, resume, explain } from '../interpret';
import { answerQuestion } from '../interpret/answer';
import { applyLearning, columnDefinition, definitionsOf } from '../definitions';
import { useStore } from '../../store/store';

describe('explain, resume and remember', () => {
  it('says what a plan uses before it runs', () => {
    const model = openSemantic('tickets');
    const read = interpret('cost outside emea', model);
    expect(read.clarifications).toHaveLength(0);
    const e = explain(read, model);
    expect(e.tables).toContain('Tickets');
    expect(e.columns).toEqual(expect.arrayContaining(['Cost', 'Region']));
    expect(e.rows[0].inScope).toBeLessThan(e.rows[0].total);
    expect(e.rows[0].total).toBe(60);
  });

  it('puts the answer to a question back into the request and carries on', () => {
    const model = openSemantic('tickets');
    const request = 'Remove the Customer column. Which team has the worst csat';
    const read = interpret(request, model);
    const q = read.clarifications[0];
    expect(q).toBeDefined();
    const pick = q.choices.find(c => /higher/i.test(c.label))!;
    expect(pick.learn?.column?.patch.direction).toBe('higher');
    const next = resume(request, read, q, pick);
    expect(next).toMatch(/^Remove the Customer column\./);
    expect(interpret(next, model).clarifications).toHaveLength(0);
  });

  it('remembers a correction only when it is applied', () => {
    openSemantic('tickets');
    const wb = useStore.getState().wb;
    expect(definitionsOf(wb).tables).toBeUndefined();
    const next = applyLearning(wb, { column: { table: 'Tickets', column: 'CSAT', patch: { direction: 'higher' } }, term: { phrase: 'spend', means: 'Cost', source: 'person' } });
    expect(columnDefinition(next, 'Tickets', 'CSAT')?.direction).toBe('higher');
    expect(definitionsOf(next).terms?.[0].source).toBe('correction');
  });

  it('answers a defined metric in Ask with its own formula', () => {
    const model = openSemantic('tickets');
    const r = answerQuestion('weighted average csat by resolution hours', model);
    expect(r?.text).toMatch(/weighted average/i);
    expect(r?.text).toMatch(/\d/);
  });
});
