// States, provinces and cities anywhere in the world, for the maps. The data (Natural Earth
// admin-1 areas, GeoNames cities) is loaded only when a map needs it; this file only reads it,
// so it can be tested without the files. Names are matched the way people write them: accents,
// case and words like "Province" or "State of" do not matter, and when a name is in several
// countries the country in the data (or the country most other places are in) decides.

import { placeKey } from './geo';

export type AreaLayer = 'admin1' | 'region' | 'unit';
/** A state or province (admin1), a group of them (a region such as Ile-de-France) or a UK nation (unit). */
export interface Area { id: string; country: string; code: string; name: string; names: string[]; layer: AreaLayer }
export interface City { name: string; country: string; admin: string; lat: number; lon: number; pop: number }
export interface Gazetteer { areas: Area[]; cities: City[]; areaIndex: Map<string, Area[]>; cityIndex: Map<string, City[]> }

const FILLER = /\b(state|province|provincia|prefecture|region|governorate|department|departement|district|county|oblast|municipality|autonomous|capital|territory|federal territory|special|of|the|de|del|do|da|di)\b/g;
/** The key a name is matched by, plus a looser one without words such as "Province" or "State of". */
export function areaKeys(name: string): string[] {
  const k = placeKey(name);
  const loose = k.replace(FILLER, ' ').replace(/\s+/g, ' ').trim();
  return loose && loose !== k ? [k, loose] : [k];
}

/** Builds the lookups from the properties of the admin-1 shapes and the city lines. */
export function buildGazetteer(areas: Area[], cityRows: string): Gazetteer {
  const areaIndex = new Map<string, Area[]>();
  for (const a of areas) for (const n of a.names) for (const k of areaKeys(n)) {
    const list = areaIndex.get(k) ?? [];
    if (!list.includes(a)) list.push(a);
    areaIndex.set(k, list);
  }
  const cities: City[] = [];
  const cityIndex = new Map<string, City[]>();
  for (const line of cityRows ? cityRows.split('\n') : []) {
    const [name, country, admin, lat, lon, pop] = line.split('|');
    if (!name) continue;
    const c: City = { name, country, admin, lat: +lat, lon: +lon, pop: +pop || 0 };
    cities.push(c);
    const k = placeKey(name);
    const list = cityIndex.get(k);
    if (list) list.push(c); else cityIndex.set(k, [c]);
  }
  for (const list of cityIndex.values()) list.sort((a, b) => b.pop - a.pop);
  return { areas, cities, areaIndex, cityIndex };
}

const LAYER_RANK: Record<AreaLayer, number> = { admin1: 0, region: 1, unit: 2 };

/** The areas a name could mean, best first; `country` (ISO 2) narrows them when it is known. */
export function areaCandidates(g: Gazetteer, value: string, country?: string): Area[] {
  const parts = value.split(',').map(x => x.trim()).filter(Boolean);
  const name = parts[0] ?? value;
  let found: Area[] = [];
  for (const k of areaKeys(name)) { const hit = g.areaIndex.get(k); if (hit) { found = hit; break; } }
  if (!found.length) return [];
  const exact = placeKey(name);
  const rank = (a: Area) => (a.names.some(n => placeKey(n) === exact) ? 0 : 1) * 10 + LAYER_RANK[a.layer];
  const sorted = [...found].sort((a, b) => rank(a) - rank(b));
  if (country) { const inCountry = sorted.filter(a => a.country === country); if (inCountry.length) return inCountry; }
  return sorted;
}

/** The cities a name could mean, most people first; country and state narrow them when known. */
export function cityCandidates(g: Gazetteer, value: string, country?: string, area?: Area): City[] {
  const name = value.split(',')[0].trim();
  const found = g.cityIndex.get(placeKey(name)) ?? [];
  let list = found;
  if (country) { const x = list.filter(c => c.country === country); if (x.length) list = x; }
  if (area?.layer === 'admin1' && area.code) { const x = list.filter(c => c.country === area.country && c.admin === area.code); if (x.length) list = x; }
  return list;
}

export interface DeepReading<T> { kind: 'area' | 'city'; places: Map<string, T>; matched: number; total: number; rate: number }
type Ctx = (value: string) => { country?: string; area?: Area } | undefined;

/**
 * Matches every value; a name found in several countries goes to the country that the data says
 * (`ctx`) or, failing that, the country most of the other values are in.
 */
function resolve<T extends { country: string; pop?: number }>(values: string[], cands: (v: string, country?: string) => T[], ctx?: Ctx): Map<string, T> {
  const out = new Map<string, T>();
  const votes = new Map<string, number>();
  const open: [string, T[]][] = [];
  for (const v of values) {
    const c = ctx?.(v);
    const list = cands(v, c?.country);
    if (!list.length) continue;
    if (list.length === 1 || c?.country || new Set(list.map(x => x.country)).size === 1) { out.set(v, list[0]); votes.set(list[0].country, (votes.get(list[0].country) ?? 0) + 1); } else open.push([v, list]);
  }
  for (const [v, list] of open) {
    // areas: the country most other values are in; cities: also how big the place is (London, England over London, Kentucky)
    const total = [...votes.values()].reduce((a, b) => a + b, 0) || 1;
    let best = list[0], score = -1;
    for (const x of list) { const share = (votes.get(x.country) ?? 0) / total; const n = x.pop === undefined ? share : (x.pop + 1) * (1 + 2 * share); if (n > score) { score = n; best = x; } }
    out.set(v, best);
  }
  return out;
}

export function readAreas(g: Gazetteer, values: string[], ctx?: Ctx): DeepReading<Area> {
  const places = resolve(values, (v, c) => areaCandidates(g, v, c), ctx);
  return { kind: 'area', places, matched: places.size, total: values.length, rate: values.length ? places.size / values.length : 0 };
}

export function readCities(g: Gazetteer, values: string[], ctx?: Ctx): DeepReading<City> {
  const places = resolve(values, (v, c) => cityCandidates(g, v, c, ctx?.(v)?.area), ctx);
  return { kind: 'city', places, matched: places.size, total: values.length, rate: values.length ? places.size / values.length : 0 };
}

/** Whether a column of names is states and provinces or cities: the heading first, then whichever matches more. */
export function readDeep(g: Gazetteer, values: string[], heading: string, ctx?: Ctx): DeepReading<Area> | DeepReading<City> | null {
  const list = [...new Set(values.filter(v => typeof v === 'string' && v.trim()).map(v => v.trim()))].slice(0, 5000);
  if (!list.length) return null;
  const cityHint = /city|town|village|municipal|place|location/i.test(heading);
  const areaHint = /state|province|region|county|prefecture|district|territor/i.test(heading);
  const a = cityHint ? null : readAreas(g, list, ctx);
  const c = areaHint && a && a.rate >= 0.5 ? null : readCities(g, list, ctx);
  const best = !a ? c : !c ? a : a.matched >= c.matched * 0.9 ? a : c;
  if (!best || best.matched < 1) return null;
  const enough = best.rate >= 0.5 || (best.matched >= 3 && (cityHint || areaHint));
  return enough ? best : null;
}

/** The areas in the admin-1 shapes file, from its three layers. */
export function areasOfTopology(topo: { objects: Record<string, { geometries: { properties?: Record<string, string> }[] }> }): Area[] {
  const out: Area[] = [];
  for (const g of topo.objects.admin1?.geometries ?? []) { const p = g.properties ?? {}; const names = (p.n ?? '').split('|').filter(Boolean); out.push({ id: p.id, country: p.c, code: p.g ?? '', name: names[0] ?? p.id, names, layer: 'admin1' }); }
  for (const [obj, layer] of [['regions', 'region'], ['units', 'unit']] as const) for (const g of topo.objects[obj]?.geometries ?? []) {
    const p = g.properties ?? {};
    if (p.n) out.push({ id: areaId(layer, p.c, p.n), country: p.c, code: '', name: p.n, names: [p.n], layer });
  }
  return out;
}
export const areaId = (layer: AreaLayer, country: string, name: string) => (layer === 'region' ? 'R:' : 'U:') + country + ':' + name;

let loading: Promise<Gazetteer> | null = null;
/** The gazetteer, loaded once from the files bundled with the app. */
export function loadGazetteer(withCities = true): Promise<Gazetteer> {
  if (!withCities) return loadAreasOnly();
  return (loading ??= (async () => {
    const [topo, cities] = await Promise.all([import('../assets/geo/admin1.json'), import('../assets/geo/cities.json')]);
    return buildGazetteer(areasOfTopology(topo.default as never), (cities.default as { rows: string }).rows);
  })());
}
let areasOnly: Promise<Gazetteer> | null = null;
function loadAreasOnly(): Promise<Gazetteer> {
  if (loading) return loading;
  return (areasOnly ??= (async () => { const topo = await import('../assets/geo/admin1.json'); return buildGazetteer(areasOfTopology(topo.default as never), ''); })());
}
