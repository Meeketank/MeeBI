import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { findInsights, topWords, leadWords } from '../insights';
import { rankGroups, summarizeRanking, highLowSentence, rankingProblems, allTied } from '../ranking';

const items = (vals: number[], names = ['A', 'B', 'C', 'D', 'E', 'F']) => vals.map((v, i) => ({ label: names[i], value: v }));
const f = (x: number) => String(x);
const share = (x: number) => `${Math.round(x * 100)}%`;
const say = (vals: number[], names?: string[], isCount = false) => {
  const it = items(vals, names);
  const total = vals.reduce((a, b) => a + b, 0);
  const w = topWords(it, total, f, share, 'rows', 'Name', isCount);
  return { it, text: `${w.title}. ${w.detail}` };
};

describe('tie-aware ranking', () => {
  it('groups equal values together', () => {
    expect(rankGroups(items([1, 1, 1, 1, 1])).map(g => g.length)).toEqual([5]);
    expect(rankGroups(items([5, 3, 3, 1])).map(g => g.map(x => x.label))).toEqual([['A'], ['B', 'C'], ['D']]);
    expect(rankGroups(items([8, 5, 2])).map(g => g.length)).toEqual([1, 1, 1]);
    // sums of decimals that should be equal
    expect(rankGroups(items([0.1 + 0.2, 0.3])).length).toBe(1);
  });

  it('reports [1,1,1,1,1] as a five-way tie with no highest or lowest', () => {
    const { it: data, text } = say([1, 1, 1, 1, 1], ['Kans', 'Meeket', 'Sahu', 'Dub', 'Mahi'], true);
    expect(allTied(data)).toBe(true);
    expect(text).toMatch(/All five Name values occur once, 20% of rows each/);
    expect(text).toMatch(/no highest or lowest/);
    expect(text).not.toMatch(/\bnext\b|smallest|leads|is highest/);
    expect(rankingProblems(text, data)).toEqual([]);
  });

  it('names the two categories with 3 as tied in [5,3,3,1]', () => {
    const { it: data, text } = say([5, 3, 3, 1]);
    expect(text).toMatch(/A has 42% of rows/);
    expect(text).toMatch(/next are B and C, tied at 25% each/);
    expect(text).toMatch(/D is smallest/);
    expect(rankingProblems(text, data)).toEqual([]);
  });

  it('ranks [8,5,2] uniquely', () => {
    const { it: data, text } = say([8, 5, 2]);
    expect(text).toMatch(/A has 53% of rows/);
    expect(text).toMatch(/next is B \(33%\)/);
    expect(text).toMatch(/C is smallest/);
    expect(rankingProblems(text, data)).toEqual([]);
  });

  it('says the top is shared when it is tied', () => {
    const { it: data, text } = say([4, 4, 1]);
    expect(text).toMatch(/A and B are tied for the most rows/);
    expect(text).not.toMatch(/next/);
    expect(rankingProblems(text, data)).toEqual([]);
  });

  it('handles a single category without comparing it to anything', () => {
    const s = summarizeRanking(items([7]));
    expect(s.allTied).toBe(false);
    expect(s.bottom).toBeUndefined();
    expect(highLowSentence(items([7]), f)).toBe('A is 7');
  });

  it('writes high and low sentences that agree with the numbers', () => {
    expect(highLowSentence(items([2, 2, 2]), f)).toBe('all three are tied at 2, so none is highest or lowest');
    expect(highLowSentence(items([9, 9, 2]), f)).toBe('A and B are tied highest at 9, and C is lowest at 2');
    expect(highLowSentence(items([9, 4, 4]), f)).toBe('A is highest at 9, and B and C are tied lowest at 4');
    expect(highLowSentence(items([9, 5, 2]), f)).toBe('A is highest at 9, and C is lowest at 2');
    expect(leadWords(items([3, 3, 3]), f)).toBe('All three have the same value, 3.');
    expect(leadWords(items([9, 9, 4, 1]), f)).toBe('A and B are tied for the lead at 9, then C (4).');
  });

  it('catches sentences whose ranking words contradict the values', () => {
    const tie = items([1, 1, 1, 1, 1], ['Kans', 'Meeket', 'Sahu', 'Dub', 'Mahi']);
    expect(rankingProblems('Dub has 20% of rows. 1 of 5; next is Kans (20%); Sahu is smallest.', tie).length).toBeGreaterThan(0);
    expect(rankingProblems('B is highest at 3.', items([5, 3, 3, 1])).length).toBeGreaterThan(0);
    expect(rankingProblems('A is highest at 9.', items([9, 9, 2])).length).toBeGreaterThan(0);
    expect(rankingProblems('next is C.', items([5, 3, 3, 1]))).toEqual([]);
    expect(rankingProblems('A is highest at 8 and C is lowest at 2.', items([8, 5, 2]))).toEqual([]);
  });

  it('never ranks five names that each appear once (Sheet1 from the bug report)', () => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Numbers', 'Name'], [1, 'Kans'], [2, 'Meeket'], [3, 'Sahu'], [4, 'Dub'], [5, 'Mahi']]), 'Sheet1');
    const res = importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })));
    useStore.getState().openWorkbook(mergeImport(createWorkbook('Test'), res, true));
    const s = useStore.getState();
    const all = findInsights(s.wb, s.model, [], 20).map(i => `${i.title}. ${i.detail}`).join('\n');
    expect(all).toMatch(/All five Name values occur once, 20% of .*rows each/);
    expect(all).not.toMatch(/next is Kans|Sahu is smallest|Dub has 20%/);
    const names = items([1, 1, 1, 1, 1], ['Kans', 'Meeket', 'Sahu', 'Dub', 'Mahi']);
    expect(rankingProblems(all, names)).toEqual([]);
  });
});
