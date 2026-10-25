// Builds the place data the maps use for states, provinces and cities anywhere in the world.
// Run once by hand when the data should be refreshed; the outputs are committed.
//
//   1. Natural Earth admin-1 states and provinces (public domain):
//      curl -o admin1.geojson https://raw.githubusercontent.com/nvkelso/natural-earth-vector/master/geojson/ne_10m_admin_1_states_provinces.geojson
//   2. npm i --no-save mapshaper all-the-cities   (cities are from GeoNames, CC BY 4.0)
//   3. node scripts/build-geo.mjs admin1.geojson
//
// Writes src/assets/geo/admin1.json (TopoJSON: admin1 shapes, plus regions and the UK nations
// dissolved from them) and src/assets/geo/cities.json (one line per city with 1,000 people or more).

import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync, mkdtempSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const src = process.argv[2];
if (!src) { console.error('usage: node scripts/build-geo.mjs admin1.geojson'); process.exit(1); }
const out = new URL('../src/assets/geo/', import.meta.url).pathname;
const tmp = mkdtempSync(join(tmpdir(), 'geo-'));
const mapshaper = (...args) => execFileSync('npx', ['mapshaper', ...args], { stdio: 'inherit' });

mapshaper('-i', src,
  '-each', 'id=adm1_code; c=(!iso_a2||iso_a2==="-1"||iso_a2==="-99")?adm0_a3:iso_a2; g=(gn_a1_code||"").split(".")[1]||""; reg=region||""; unit=(geonunit&&geonunit!==admin)?geonunit:""; n=[name,name_en,name_alt,woe_name,gns_name,gn_name].filter(function(x){return x&&x!=="-99"}).join("|")',
  '-filter-fields', 'id,c,g,reg,unit,n', '-simplify', '4%', 'keep-shapes', '-o', join(tmp, 'a1.json'), 'format=geojson');
mapshaper('-i', join(tmp, 'a1.json'), 'name=admin1',
  '-filter', 'reg!==""', '+', 'name=regions', 'target=admin1', '-dissolve', 'c,reg', 'target=regions',
  '-filter', 'unit!==""', '+', 'name=units', 'target=admin1', '-dissolve', 'c,unit', 'target=units',
  '-o', join(tmp, 'topo.json'), 'format=topojson', 'quantization=10000', 'target=admin1,regions,units');

// names once each, and only the fields the app reads
const topo = JSON.parse(readFileSync(join(tmp, 'topo.json'), 'utf8'));
const uniq = s => [...new Set(s.split('|').map(x => x.trim()).filter(Boolean))].join('|');
for (const g of topo.objects.admin1.geometries) { const p = g.properties; g.properties = { id: p.id, c: p.c, g: p.g, n: uniq(p.n) }; }
for (const g of topo.objects.regions.geometries) { const p = g.properties; g.properties = { c: p.c, n: p.reg }; }
for (const g of topo.objects.units.geometries) { const p = g.properties; g.properties = { c: p.c, n: p.unit }; }
writeFileSync(join(out, 'admin1.json'), JSON.stringify(topo));

const cities = createRequire(import.meta.url)('all-the-cities');
const rows = cities.map(x => [x.name, x.country, x.adminCode, x.loc.coordinates[1].toFixed(2), x.loc.coordinates[0].toFixed(2), Math.round(x.population / 1000)].join('|'));
writeFileSync(join(out, 'cities.json'), JSON.stringify({ source: 'GeoNames (CC BY 4.0) via all-the-cities', columns: 'name|country|admin1 code|latitude|longitude|thousands of people', rows: rows.join('\n') }));
console.log(`${topo.objects.admin1.geometries.length} states and provinces, ${rows.length} cities`);
