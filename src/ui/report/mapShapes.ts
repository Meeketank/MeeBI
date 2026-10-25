// Map outlines bundled with the app (world-atlas countries, us-atlas states), loaded only when a
// map is first drawn, and the projection used to place them and latitude / longitude points.

import { feature } from 'topojson-client';
import { iso3OfNumeric, stateOfFips, findPlace } from '../../engine/geo';
import { areaId } from '../../engine/gazetteer';

export type ShapeSet = 'world' | 'states' | 'statesLonLat' | 'admin1';
/** One outline: its id (ISO 3 letter code or state postal code), name and rings of projected points. */
export interface Shape { id: string; name: string; rings: [number, number][][]; box: [number, number, number, number]; center: [number, number] }

type Geometry = { type: 'Polygon'; coordinates: number[][][] } | { type: 'MultiPolygon'; coordinates: number[][][][] } | null;
type Collection = { features: { id?: string | number; properties: { name?: string; id?: string; c?: string; n?: string }; geometry: Geometry }[] };

const RAD = Math.PI / 180;
/** Natural Earth projection (Šavrič et al.), in units of the sphere, y pointing down. */
export function project(lon: number, lat: number): [number, number] {
  const l = lon * RAD, p = lat * RAD, p2 = p * p, p4 = p2 * p2;
  return [l * (0.8707 - 0.131979 * p2 + p4 * (-0.013791 + p4 * (0.003971 * p2 - 0.001529 * p4))) * 100,
    -p * (1.007226 + p2 * (0.015085 + p4 * (-0.044475 + 0.028874 * p2 - 0.005916 * p4))) * 100];
}

function ringArea(r: [number, number][]) { let a = 0; for (let i = 0, j = r.length - 1; i < r.length; j = i++) a += (r[j][0] + r[i][0]) * (r[j][1] - r[i][1]); return a / 2; }
function ringCentroid(r: [number, number][]): [number, number] {
  let x = 0, y = 0, a = 0;
  for (let i = 0, j = r.length - 1; i < r.length; j = i++) { const f = r[j][0] * r[i][1] - r[i][0] * r[j][1]; x += (r[j][0] + r[i][0]) * f; y += (r[j][1] + r[i][1]) * f; a += f; }
  return a ? [x / (3 * a), y / (3 * a)] : r[0];
}

/** A ring that crosses the 180th meridian (eastern Russia, Fiji) kept on one side, so it is not drawn as a band across the world. */
function unwrap(ring: number[][]): number[][] {
  let cross = false;
  for (let i = 1; i < ring.length; i++) if (Math.abs(ring[i][0] - ring[i - 1][0]) > 180) { cross = true; break; }
  if (!cross) return ring;
  const east = ring.reduce((a, p) => a + (p[0] > 0 ? 1 : 0), 0) >= ring.length / 2;
  return ring.map(([x, y]) => [east ? (x < 0 ? x + 360 : x) : (x > 0 ? x - 360 : x), y]);
}

function toShapes(fc: Collection, idOf: (f: Collection['features'][number]) => string, planar: boolean): Shape[] {
  const out: Shape[] = [];
  for (const f of fc.features) {
    const g = f.geometry;
    if (!g) continue;
    const polys = g.type === 'Polygon' ? [g.coordinates] : g.coordinates;
    const rings: [number, number][][] = [];
    let biggest: [number, number][] | null = null, big = -1;
    for (const poly of polys) poly.forEach((ring, ri) => {
      const pts = (planar ? ring : unwrap(ring)).map(([x, y]) => (planar ? [x, y] : project(x, y)) as [number, number]);
      rings.push(pts);
      if (ri === 0) { const a = Math.abs(ringArea(pts)); if (a > big) { big = a; biggest = pts; } }
    });
    let x1 = Infinity, y1 = Infinity, x2 = -Infinity, y2 = -Infinity;
    for (const r of rings) for (const [x, y] of r) { if (x < x1) x1 = x; if (x > x2) x2 = x; if (y < y1) y1 = y; if (y > y2) y2 = y; }
    out.push({ id: idOf(f), name: f.properties?.name ?? '', rings, box: [x1, y1, x2, y2], center: biggest ? ringCentroid(biggest) : [(x1 + x2) / 2, (y1 + y2) / 2] });
  }
  return out;
}

const cache = new Map<ShapeSet, Promise<Shape[]>>();

/** The outlines of a set, from the files bundled with the app (no network). */
export function loadShapes(set: ShapeSet): Promise<Shape[]> {
  let p = cache.get(set);
  if (!p) {
    p = (async () => {
      if (set === 'world') {
        const topo = (await import('world-atlas/countries-110m.json')).default as unknown as { objects: { countries: unknown } };
        const fc = feature(topo as never, topo.objects.countries as never) as unknown as Collection;
        return toShapes(fc, f => iso3OfNumeric(f.id) ?? findPlace(f.properties?.name ?? '', 'country')?.id ?? f.properties?.name ?? '', false).filter(s => s.id !== 'ATA');
      }
      if (set === 'admin1') {
        // states and provinces of every country, the regions made of them and the UK nations (scripts/build-geo.mjs)
        const topo = (await import('../../assets/geo/admin1.json')).default as unknown as { objects: Record<string, unknown> };
        const layer = (name: string, idOf: (f: Collection['features'][number]) => string) => toShapes(feature(topo as never, topo.objects[name] as never) as unknown as Collection, idOf, false);
        return [
          ...layer('admin1', f => f.properties?.id ?? ''),
          ...layer('regions', f => areaId('region', f.properties?.c ?? '', f.properties?.n ?? '')),
          ...layer('units', f => areaId('unit', f.properties?.c ?? '', f.properties?.n ?? '')),
        ];
      }
      const topo = (set === 'states' ? (await import('us-atlas/states-albers-10m.json')).default : (await import('us-atlas/states-10m.json')).default) as unknown as { objects: { states: unknown } };
      const fc = feature(topo as never, topo.objects.states as never) as unknown as Collection;
      return toShapes(fc, f => stateOfFips(f.id) ?? f.properties?.name ?? '', set === 'states');
    })();
    cache.set(set, p);
    p.catch(() => cache.delete(set));
  }
  return p;
}

/** An SVG path for a shape, after scaling by k and moving by (dx, dy). */
export function shapePath(s: Shape, k: number, dx: number, dy: number): string {
  let d = '';
  for (const r of s.rings) {
    r.forEach(([x, y], i) => { d += `${i ? 'L' : 'M'}${(x * k + dx).toFixed(1)},${(y * k + dy).toFixed(1)}`; });
    d += 'Z';
  }
  return d;
}
