// Regression tests for the paste and reconcile problems found in the failure-point audit (R1–R9).
import { describe, it, expect } from 'vitest';
import { keyOf, reconcileLists, reconcileRecords } from '../tools/reconcile';
import { parsePastedData } from '../../io/pasteParser';
import type { DataSet } from '../tools/tableData';

const items = (xs: string[]) => xs.map((value, i) => ({ value, pos: i + 1 }));
const ds = (rows: unknown[][]): DataSet => ({ name: 'T', headers: ['ID', 'Amt'], rows } as DataSet);

describe('audit: reconcile', () => {
  it('keeps long IDs, leading zeros and decimal commas apart (R1–R3)', () => {
    expect(keyOf('4111111111111111111')).not.toBe(keyOf('4111111111111111112'));
    expect(keyOf('007')).not.toBe(keyOf('7'));
    expect(keyOf('1,5')).not.toBe(keyOf('15'));
    expect(keyOf('1,000')).toBe(keyOf('1000'));
    expect(keyOf('1.10')).toBe(keyOf('1.1'));
    expect(reconcileLists(items(['007', '4111111111111111111']), items(['7', '4111111111111111112'])).matched).toBe(0);
  });
  it('checks every row of a key listed twice (R4)', () => {
    const r = reconcileRecords(ds([['1', 100], ['1', 50]]), ds([['1', 100], ['1', 55]]), 'ID', 'ID', [{ a: 'Amt', b: 'Amt' }]);
    expect(r.matched).toBe(2);
    expect(r.mismatched).toEqual([{ key: '1', rowA: 3, rowB: 3, changes: [{ column: 'Amt', a: '50', b: '55' }] }]);
    const extra = reconcileRecords(ds([['3', 1]]), ds([['3', 1], ['3', 5]]), 'ID', 'ID', [{ a: 'Amt', b: 'Amt' }]);
    expect(extra.missingInA).toEqual([{ key: '3', row: 3 }]);
  });
  it('reads amounts however they are written, with room for rounding noise (R5, R6)', () => {
    const r = reconcileRecords(ds([['1', '₹1,200'], ['2', '(500)'], ['3', 0.1 + 0.2], ['4', '03/04/2024']]), ds([['1', 1200], ['2', -500], ['3', 0.3], ['4', 45385]]), 'ID', 'ID', [{ a: 'Amt', b: 'Amt' }]);
    expect(r.mismatched).toEqual([]);
    expect(r.matched).toBe(4);
  });
});

describe('audit: paste', () => {
  it('splits single-spaced rows at their numbers (R7)', () => {
    const p = parsePastedData('Name Sales City\nAlice Smith 100 New York\nBob 200 Pune\n');
    expect(p.headers).toEqual(['Name', 'Sales', 'City']);
    expect(p.rows).toEqual([['Alice Smith', 100, 'New York'], ['Bob', 200, 'Pune']]);
  });
  it('reads JSON records as a table (R8)', () => {
    const p = parsePastedData('[{"a":1,"b":{"x":2}},{"a":3,"c":"z"}]');
    expect(p.headers).toEqual(['a', 'b', 'c']);
    expect(p.rows).toEqual([[1, '{"x":2}', null], [3, null, 'z']]);
    expect(parsePastedData('{"items":[{"id":1},{"id":2}]}').rows).toEqual([[1], [2]]);
  });
  it('names columns from what they hold, not from a hiring template (R9)', () => {
    const p = parsePastedData('Hi team,\nPlease find numbers:\nEast - 100\nWest - 200\nThanks\nRaj');
    expect(p.headers).toEqual(['Item', 'Value']);
    expect(p.rows).toEqual([['East', 100], ['West', 200]]);
    expect(parsePastedData('Aashish Desai - Analyst\nPriya Shah - Developer\nRavi Kumar - Tester').headers).toEqual(['Candidate Name', 'Role / Details']);
  });
});
