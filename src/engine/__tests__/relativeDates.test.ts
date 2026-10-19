import { describe, it, expect } from 'vitest';
import { relativeRange, describeRelative } from '../relativeDates';

const EPOCH = Date.UTC(1899, 11, 30);
const ser = (iso: string) => Math.round((Date.parse(iso + 'T00:00:00Z') - EPOCH) / 86400000);
const iso = (s: number) => new Date(EPOCH + s * 86400000).toISOString().slice(0, 10);
const range = (r: Parameters<typeof relativeRange>[0], at: string) => { const x = relativeRange(r, ser(at)); return [iso(x.lo), iso(x.hi)]; };

describe('relative date slicer', () => {
  it('last N days ends on the anchor day', () => expect(range({ when: 'last', n: 7, unit: 'day' }, '2014-12-31')).toEqual(['2014-12-25', '2014-12-31']));
  it('last 3 months', () => expect(range({ when: 'last', n: 3, unit: 'month' }, '2014-12-31')).toEqual(['2014-10-01', '2014-12-31']));
  it('this year is the calendar year', () => expect(range({ when: 'this', n: 1, unit: 'year' }, '2014-06-15')).toEqual(['2014-01-01', '2014-12-31']));
  it('this month', () => expect(range({ when: 'this', n: 1, unit: 'month' }, '2024-02-10')).toEqual(['2024-02-01', '2024-02-29']));
  it('next 2 weeks starts on the anchor', () => expect(range({ when: 'next', n: 2, unit: 'week' }, '2014-01-01')).toEqual(['2014-01-01', '2014-01-14']));
  it('describes itself', () => { expect(describeRelative({ when: 'last', n: 3, unit: 'month' })).toBe('Last 3 months'); expect(describeRelative({ when: 'this', n: 1, unit: 'year' })).toBe('This year'); });
});
