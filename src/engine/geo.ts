// Places in data: countries (names, ISO 2 and 3 letter codes), US states (names and postal codes)
// and latitude / longitude columns. The map visuals, the data understanding and the visual
// suggestions all read places through here, so they agree on what counts as a place.

import codes from 'i18n-iso-countries/codes.json';
import en from 'i18n-iso-countries/langs/en.json';
import type { Value } from './types';

export type GeoKind = 'country' | 'state';
/** A place found in the data: `id` is the ISO 3 letter code of a country or the postal code of a state. */
export interface GeoPlace { kind: GeoKind; id: string; name: string }

/** US states, DC and Puerto Rico: postal code, name, FIPS code (the ids in the us-atlas shapes). */
export const US_STATES: [string, string, string][] = [
  ['AL', 'Alabama', '01'], ['AK', 'Alaska', '02'], ['AZ', 'Arizona', '04'], ['AR', 'Arkansas', '05'], ['CA', 'California', '06'],
  ['CO', 'Colorado', '08'], ['CT', 'Connecticut', '09'], ['DE', 'Delaware', '10'], ['DC', 'District of Columbia', '11'], ['FL', 'Florida', '12'],
  ['GA', 'Georgia', '13'], ['HI', 'Hawaii', '15'], ['ID', 'Idaho', '16'], ['IL', 'Illinois', '17'], ['IN', 'Indiana', '18'],
  ['IA', 'Iowa', '19'], ['KS', 'Kansas', '20'], ['KY', 'Kentucky', '21'], ['LA', 'Louisiana', '22'], ['ME', 'Maine', '23'],
  ['MD', 'Maryland', '24'], ['MA', 'Massachusetts', '25'], ['MI', 'Michigan', '26'], ['MN', 'Minnesota', '27'], ['MS', 'Mississippi', '28'],
  ['MO', 'Missouri', '29'], ['MT', 'Montana', '30'], ['NE', 'Nebraska', '31'], ['NV', 'Nevada', '32'], ['NH', 'New Hampshire', '33'],
  ['NJ', 'New Jersey', '34'], ['NM', 'New Mexico', '35'], ['NY', 'New York', '36'], ['NC', 'North Carolina', '37'], ['ND', 'North Dakota', '38'],
  ['OH', 'Ohio', '39'], ['OK', 'Oklahoma', '40'], ['OR', 'Oregon', '41'], ['PA', 'Pennsylvania', '42'], ['RI', 'Rhode Island', '44'],
  ['SC', 'South Carolina', '45'], ['SD', 'South Dakota', '46'], ['TN', 'Tennessee', '47'], ['TX', 'Texas', '48'], ['UT', 'Utah', '49'],
  ['VT', 'Vermont', '50'], ['VA', 'Virginia', '51'], ['WA', 'Washington', '53'], ['WV', 'West Virginia', '54'], ['WI', 'Wisconsin', '55'],
  ['WY', 'Wyoming', '56'], ['PR', 'Puerto Rico', '72'],
];

/** Other ways people write country names (the ISO list already has most official and short names). */
const COUNTRY_ALIASES: Record<string, string[]> = {
  US: ['America', 'United States of America (USA)', 'U S A', 'Untied States'],
  GB: ['Britain', 'England', 'Scotland', 'Wales', 'Northern Ireland', 'U.K.', 'Great Britain and Northern Ireland'],
  AE: ['U.A.E.', 'Emirates'], LA: ['Laos', 'Lao PDR'], SY: ['Syria'], BO: ['Bolivia, Plurinational State of'], VE: ['Venezuela, Bolivarian Republic of'],
  VN: ['Viet Nam'], MD: ['Moldova'], FM: ['Micronesia'], VA: ['Vatican', 'Vatican City', 'Holy See'], BN: ['Brunei'], CV: ['Cabo Verde'],
  MM: ['Burma'], NL: ['Holland'], SZ: ['Swaziland'], MK: ['Macedonia'], KR: ['Korea', 'S. Korea'], KP: ['N. Korea', "Democratic People's Republic of Korea"],
  RU: ['Russian Federation'], IR: ['Persia'], CD: ['DR Congo', 'DRC', 'Congo, Democratic Republic of the', 'Congo-Kinshasa'], CG: ['Congo-Brazzaville'],
  CZ: ['Czech'], TL: ['East Timor'], TW: ['Republic of China'], PS: ['Palestinian Territories'], BA: ['Bosnia'], TT: ['Trinidad'],
  IE: ['Republic of Ireland', 'Eire'], CN: ['PRC', 'Mainland China'], HK: ['Hong Kong SAR'], KN: ['St Kitts and Nevis'], LC: ['St Lucia'],
  VC: ['St Vincent and the Grenadines'], CI: ["Cote d'Ivoire"], SS: ['S. Sudan'], DO: ['Dominican Rep.'], CF: ['Central African Rep.'],
};

/** Accents, case, punctuation and "the" do not change which place a name means. */
export function placeKey(s: string): string {
  return s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/&/g, ' and ').replace(/\bst\.?\s/g, 'saint ')
    .replace(/[^a-z0-9]+/g, ' ').trim().replace(/^the /, '');
}

interface Tables { country: Map<string, GeoPlace>; state: Map<string, GeoPlace>; numericToIso3: Map<string, string>; iso2ToIso3: Map<string, string> }
let tables: Tables | null = null;

function build(): Tables {
  const country = new Map<string, GeoPlace>(), state = new Map<string, GeoPlace>();
  const numericToIso3 = new Map<string, string>(), iso2ToIso3 = new Map<string, string>();
  const names = (en as { countries: Record<string, string | string[]> }).countries;
  const add = (map: Map<string, GeoPlace>, key: string, p: GeoPlace) => { const k = placeKey(key); if (k && !map.has(k)) map.set(k, p); };
  const rows = codes as string[][];
  // official names first, so a short name two countries share ("Congo") keeps its first owner
  for (const [a2, a3, num] of rows) {
    const n = names[a2];
    const list = Array.isArray(n) ? n : n ? [n] : [];
    const p: GeoPlace = { kind: 'country', id: a3, name: list[list.length - 1] ?? a3 };
    numericToIso3.set(num, a3); iso2ToIso3.set(a2, a3);
    add(country, a3, p);
    for (const x of list) add(country, x, p);
  }
  for (const [a2] of rows) { const p = country.get(placeKey(iso2ToIso3.get(a2)!))!; add(country, a2, p); for (const x of COUNTRY_ALIASES[a2] ?? []) add(country, x, p); }
  for (const [code, name] of US_STATES) {
    const p: GeoPlace = { kind: 'state', id: code, name };
    add(state, code, p); add(state, name, p);
  }
  add(state, 'Washington DC', state.get('dc')!); add(state, 'Washington D.C.', state.get('dc')!);
  return { country, state, numericToIso3, iso2ToIso3 };
}
const T = () => (tables ??= build());

/** The ISO 3 letter code for the numeric code the world-atlas shapes use. */
export const iso3OfNumeric = (num: string | number | undefined) => (num === undefined ? undefined : T().numericToIso3.get(String(num).padStart(3, '0')));
/** The ISO 2 letter code of a country from its ISO 3 letter code. */
export function iso2OfIso3(a3: string): string | undefined { for (const [a2, x] of T().iso2ToIso3) if (x === a3) return a2; return undefined; }
/** The ISO 3 letter code of a country from its ISO 2 letter code. */
export const iso3OfIso2 = (a2: string) => T().iso2ToIso3.get(a2);
/** The postal code of a US state from its FIPS code (the us-atlas shape id). */
export const stateOfFips = (fips: string | number | undefined) => US_STATES.find(s => s[2] === String(fips ?? '').padStart(2, '0'))?.[0];

/** The place a value names, as a country or a state (either, countries first, when `kind` is not given). */
export function findPlace(value: unknown, kind?: GeoKind): GeoPlace | null {
  if (typeof value !== 'string' || !value.trim()) return null;
  const k = placeKey(value);
  // "Paris, France" or "Austin, TX": the last part names the bigger place
  const parts = value.includes(',') ? value.split(',').map(x => placeKey(x)).filter(Boolean) : [];
  const look = (map: Map<string, GeoPlace>) => map.get(k) ?? (parts.length > 1 ? map.get(parts[parts.length - 1]) : undefined) ?? null;
  if (kind === 'state') return look(T().state);
  if (kind === 'country') return look(T().country);
  return look(T().country) ?? look(T().state);
}

export interface PlaceReading { kind: GeoKind; matched: number; total: number; rate: number; places: Map<string, GeoPlace> }

/**
 * Whether a column of values names places, and which kind. Two letter codes can be either a
 * country or a state (CA is Canada and California), so the kind that explains more of the values
 * wins, with the heading as a tie-breaker. Returns null when too few values are places.
 */
export function readPlaces(values: Value[] | unknown[], heading = ''): PlaceReading | null {
  const distinct = new Map<string, string>();
  for (const v of values) {
    if (typeof v !== 'string' || !v.trim()) continue;
    const k = v.trim();
    if (!distinct.has(k.toLowerCase())) distinct.set(k.toLowerCase(), k);
    if (distinct.size > 600) break;
  }
  const list = [...distinct.values()];
  if (!list.length) return null;
  const score = (kind: GeoKind) => {
    const places = new Map<string, GeoPlace>();
    let only = 0;
    for (const v of list) {
      const p = findPlace(v, kind);
      if (!p) continue;
      places.set(v, p);
      if (!findPlace(v, kind === 'state' ? 'country' : 'state')) only++;
    }
    return { kind, places, only };
  };
  const c = score('country'), s = score('state');
  const hint = /state|province/i.test(heading) ? 'state' : /countr|nation/i.test(heading) ? 'country' : '';
  let best = c;
  if (s.places.size > c.places.size || (s.places.size === c.places.size && (s.only > c.only || (s.only === c.only && hint === 'state')))) best = s;
  if (hint && hint !== best.kind) { const other = best === c ? s : c; if (other.places.size >= best.places.size * 0.8) best = other; }
  const matched = best.places.size, total = list.length;
  const rate = matched / total;
  // a few stray values (typos, "Other") are fine; a column of mostly non-places is not a place column
  const enough = matched >= 2 && (rate >= 0.7 || (rate >= 0.5 && !!hint)) && !(matched < 3 && !hint);
  return enough ? { kind: best.kind, matched, total, rate, places: best.places } : null;
}

const LAT = /^(lat|latitude|lat\.?|y\s*coord\w*)$|(^|[\s_.-])(lat|latitude)$/i;
const LON = /^(lon|lng|long|longitude|lon\.?|x\s*coord\w*)$|(^|[\s_.-])(lon|lng|long|longitude)$/i;

/** Whether a number column holds latitudes or longitudes, from its heading and its range. */
export function coordRole(heading: string, values: Value[] | unknown[]): 'lat' | 'lon' | null {
  const h = heading.trim();
  const isLat = LAT.test(h), isLon = !isLat && LON.test(h);
  if (!isLat && !isLon) return null;
  let n = 0, bad = 0;
  for (const v of values) { if (typeof v !== 'number') continue; n++; if (Math.abs(v) > (isLat ? 90 : 180)) bad++; }
  return n >= 1 && bad <= n * 0.02 ? (isLat ? 'lat' : 'lon') : null;
}
