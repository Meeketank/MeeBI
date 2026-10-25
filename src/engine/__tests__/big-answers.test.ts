import { describe, it, expect, afterEach } from 'vitest';
import { useStore } from '../../store/store';
import { sampleOf } from '../../io/samples';
import { runQuery, bigAnswers, type QueryResult } from '../query';
import { converse } from '../assistant';

afterEach(() => { bigAnswers.lookup = null; });

describe('answers from the big-data engine', () => {
  it('runQuery and measure values use them while a pass runs, and the rows in memory otherwise', () => {
    useStore.getState().openWorkbook(sampleOf('sales'));
    const m = useStore.getState().model;
    const rev = { measure: m.wb.measures.find(x => x.name === 'Total Revenue')!.id };
    const inMemory = runQuery(m, { category: [], values: [rev], filters: [] }).totals[0];
    const fake: QueryResult = { rows: [], totals: [123_456_789], seriesKeys: [] };
    const asked: unknown[] = [];
    bigAnswers.lookup = (_model, q) => { asked.push(q); return fake; };
    expect(runQuery(m, { category: [], values: [rev], filters: [] }).totals[0]).toBe(123_456_789);
    expect(m.fieldValue(rev, [])).toBe(123_456_789);
    // Ask reads totals through the same path, so a big table's answer covers every row
    expect(converse('total revenue', m)!.text).toMatch(/123,456,789/);
    expect(asked.length).toBeGreaterThan(0);
    bigAnswers.lookup = null;
    expect(runQuery(m, { category: [], values: [rev], filters: [] }).totals[0]).toBe(inMemory);
  });
});
