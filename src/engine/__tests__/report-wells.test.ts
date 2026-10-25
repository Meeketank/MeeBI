// Which well a field goes in when it is tapped or dropped on a visual.

import { describe, it, expect } from 'vitest';
import { bestWell, tapField, fieldVisual } from '../../ui/report/visualGallery';
import type { Visual } from '../types';

const T = 't1';
const vis = (type: Visual['type'], patch: Partial<Visual> = {}): Visual => ({ id: 'v', type, layout: { x: 0, y: 0, w: 6, h: 6 }, category: [], values: [], filters: [], format: {}, ...patch });
const city = { table: T, column: 'City' }, sales = { table: T, column: 'Sales' }, seg = { table: T, column: 'Segment' };

describe('the best well for a field', () => {
  it('fills a map: location, then the value, legend and tooltips', () => {
    let v = vis('map');
    expect(bestWell(v, city, 'text')).toBe('category');
    v = tapField(v, city, 'text')!;
    expect(bestWell(v, sales, 'number')).toBe('values');
    v = tapField(v, sales, 'number')!;
    expect(v.values[0]).toMatchObject({ column: 'Sales', agg: 'sum' });
    expect(bestWell(v, seg, 'text')).toBe('series');
    expect(bestWell(v, { table: T, column: 'Profit' }, 'number')).toBe('tooltips');
    expect(bestWell(v, { table: T, column: 'Latitude' }, 'number')).toBe('lat');
    expect(bestWell(v, { table: T, column: 'Longitude' }, 'number')).toBe('lon');
    v = tapField(v, { table: T, column: 'Longitude' }, 'number')!;
    expect(v.secondary?.[1]).toMatchObject({ column: 'Longitude', agg: 'avg' });
  });
  it('turns a card into a map when a place is tapped, and into a line for a date', () => {
    const card = vis('card', { values: [sales] });
    expect(tapField(card, city, 'text')).toMatchObject({ type: 'map', category: [{ column: 'City' }], values: [sales] });
    expect(tapField(card, { table: T, column: 'State' }, 'text')).toMatchObject({ type: 'filledMap' });
    expect(tapField(card, { table: T, column: 'Order Date' }, 'date')?.type).toBe('line');
  });
  it('makes a map for a place tapped with nothing selected', () => {
    expect(fieldVisual(city, 'text').type).toBe('map');
    expect(fieldVisual({ table: T, column: 'Country' }, 'text').type).toBe('filledMap');
    expect(fieldVisual(sales, 'number').type).toBe('card');
  });
  it('puts a number in the second well of a scatter, then its size', () => {
    let v = vis('scatter', { category: [city] });
    v = tapField(v, sales, 'number')!;
    expect(bestWell(v, sales, 'number')).toBe('secondary');
    v = tapField(v, { table: T, column: 'Profit' }, 'number')!;
    expect(bestWell(v, sales, 'number')).toBe('size');
  });
});
