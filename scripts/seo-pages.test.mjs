import { describe, it, expect } from 'vitest';
import { readFileSync, existsSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildSeoFiles, SITE } from './seo-pages.mjs';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const pub = join(root, 'public');
const files = buildSeoFiles();
const read = rel => readFileSync(join(pub, rel), 'utf8');

// /features/x -> public/features/x.html, / -> index.html at the project root
function fileForPath(path) {
  if (path === '/') return join(root, 'index.html');
  const clean = path.replace(/^\//, '');
  return [join(pub, clean), join(pub, clean + '.html')].find(existsSync);
}

const htmlPages = () => [
  ['index.html', readFileSync(join(root, 'index.html'), 'utf8')],
  ['about.html', read('about.html')],
  ...Object.entries(files).filter(([rel]) => rel.endsWith('.html')),
];

describe('search engine pages', () => {
  it('public/ holds the latest generated pages (run `npm run seo` if this fails)', () => {
    for (const [rel, text] of Object.entries(files)) expect(read(rel), rel).toBe(text);
  });

  it('every sitemap address is a real file', () => {
    const locs = [...files['sitemap.xml'].matchAll(/<loc>([^<]+)<\/loc>/g)].map(m => m[1]);
    expect(locs.length).toBeGreaterThan(5);
    for (const loc of locs) {
      expect(loc.startsWith(SITE)).toBe(true);
      expect(fileForPath(loc.slice(SITE.length)), loc).toBeTruthy();
    }
  });

  it('robots.txt points to the sitemap', () => {
    expect(read('robots.txt')).toContain(`Sitemap: ${SITE}/sitemap.xml`);
  });

  it('each page has one h1, a canonical address, a unique title and description, and valid structured data', () => {
    const titles = new Set();
    const descriptions = new Set();
    for (const [name, html] of htmlPages()) {
      const title = html.match(/<title>([^<]+)<\/title>/)?.[1];
      const desc = html.match(/<meta name="description" content="([^"]+)"/)?.[1];
      expect(title, name).toBeTruthy();
      expect(desc, name).toBeTruthy();
      expect(desc.length, `${name} description length`).toBeLessThanOrEqual(160);
      expect(title.length, `${name} title length`).toBeLessThanOrEqual(75);
      expect(titles.has(title), `${name} repeats a title`).toBe(false);
      expect(descriptions.has(desc), `${name} repeats a description`).toBe(false);
      titles.add(title);
      descriptions.add(desc);
      expect(html.match(/<h1[\s>]/g)?.length, `${name} h1 count`).toBe(1);
      expect(html, name).toMatch(/<link rel="canonical" href="https:\/\/meebi\.meeket\.in\/[^"]*" \/>/);
      expect(html, name).toContain('og:image');
      for (const m of html.matchAll(/<script type="application\/ld\+json">([\s\S]*?)<\/script>/g)) {
        expect(() => JSON.parse(m[1]), name).not.toThrow();
      }
      for (const img of html.match(/<img\b[^>]*>/g) ?? []) expect(img, name).toMatch(/\balt="/);
    }
  });

  it('links between the pages all lead somewhere', () => {
    for (const [name, html] of htmlPages()) {
      for (const [, href] of html.matchAll(/<a [^>]*href="(\/[^"#?]*)"/g)) {
        expect(fileForPath(href), `${name} links to ${href}`).toBeTruthy();
      }
    }
  });

  it('the offline worker leaves the plain pages alone, so it never caches one as the app', () => {
    const sw = read('sw.js');
    const re = /^\/(about|privacy|terms|features|alternatives|use-cases)(\/|\.html|$)/;
    expect(sw).toContain('/' + re.source + '/');
    for (const p of ['/about', '/features', '/features/dashboards', '/alternatives', '/use-cases/csv-analyzer', '/features.html', '/privacy', '/terms']) expect(re.test(p), p).toBe(true);
    expect(re.test('/')).toBe(false);
  });
});
