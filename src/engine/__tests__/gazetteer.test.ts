import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { buildGazetteer, areasOfTopology, readDeep, areaCandidates, cityCandidates, type Area, type City } from '../gazetteer';

const topo = JSON.parse(readFileSync(new URL('../../assets/geo/admin1.json', import.meta.url), 'utf8'));
const cities = JSON.parse(readFileSync(new URL('../../assets/geo/cities.json', import.meta.url), 'utf8'));
const g = buildGazetteer(areasOfTopology(topo), cities.rows);

describe('world states, provinces and cities', () => {
  it('finds the Global Superstore states', () => {
    const states = ['England', 'Ile-de-France', 'Berlin', 'Madrid', 'Lazio', 'Istanbul', 'Tehran', 'Lagos', 'Cairo', 'Gauteng', 'Maharashtra', 'Shanghai', 'New South Wales', 'Jakarta', 'Distrito Federal', 'Sao Paulo', 'Guatemala', 'Ontario', 'British Columbia', 'New York', 'California', 'Texas', 'Georgia'];
    const r = readDeep(g, states, 'State')!;
    expect(r.kind).toBe('area');
    const miss = states.filter(s => !r.places.has(s));
    expect(miss).toEqual([]);
    const at = (s: string) => (r.places.get(s) as Area).country;
    expect(at('England')).toBe('GB');
    expect(at('Ile-de-France')).toBe('FR');
    expect(at('Maharashtra')).toBe('IN');
    expect(at('Georgia')).toBe('US'); // most of the other states are not in the country Georgia
  });
  it('uses the country to pick between places with the same name', () => {
    expect(areaCandidates(g, 'Distrito Federal', 'BR')[0].country).toBe('BR');
    expect(areaCandidates(g, 'Distrito Federal', 'MX')[0].country).toBe('MX');
    expect(cityCandidates(g, 'Paris', 'US')[0].country).toBe('US');
    expect(cityCandidates(g, 'Paris')[0].country).toBe('FR');
  });
  it('finds cities, small ones too', () => {
    const list = ['New York City', 'Los Angeles', 'Round Rock', 'Toronto', 'Paris', 'London', 'Mumbai', 'Sao Paulo', 'Lagos', 'Sydney'];
    const r = readDeep(g, list, 'City')!;
    expect(r.kind).toBe('city');
    expect(list.filter(s => !r.places.has(s))).toEqual([]);
    const london = r.places.get('London') as City;
    expect(london.country).toBe('GB');
    expect(Math.floor(london.lat)).toBe(51);
  });
  it('is not fooled by words that are not places', () => {
    expect(readDeep(g, ['Furniture', 'Technology', 'Office Supplies'], 'Category')).toBeNull();
  });
});
