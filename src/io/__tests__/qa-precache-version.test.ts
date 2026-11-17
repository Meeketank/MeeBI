// QA finding (P2): an HTML-only release with the same file names produced the same offline cache
// version, and the service worker reuses a complete cache of the same version, so the old page
// would keep opening offline. The version now follows every cached file's content.

import { describe, it, expect } from 'vitest';
import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
// @ts-expect-error plain JS build script
import { precachePlugin } from '../../../scripts/precache.mjs';

type Item = { type: 'chunk'; code: string } | { type: 'asset'; source: string | Uint8Array };

function build(bundle: Record<string, Item>, publicFiles: Record<string, string> = {}) {
  const dir = mkdtempSync(join(tmpdir(), 'meebi-pub-'));
  for (const [n, c] of Object.entries(publicFiles)) writeFileSync(join(dir, n), c);
  const plugin = precachePlugin();
  plugin.configResolved({ publicDir: dir, root: dir });
  let out: { version: string; files: string[] } | undefined;
  plugin.generateBundle.call({ emitFile: (f: { source: string }) => { out = JSON.parse(f.source); } }, {}, bundle);
  return out!;
}

const release = (html: string, js = 'console.log(1)', css = 'body{}') => ({
  'index.html': { type: 'asset', source: html } as Item,
  'assets/index.js': { type: 'chunk', code: js } as Item,
  'assets/index.css': { type: 'asset', source: css } as Item,
});

describe('offline cache version follows content (QA P2)', () => {
  it('an HTML-only change with identical file names gets a new version', () => {
    const a = build(release('<html>v1</html>'));
    const b = build(release('<html>v2</html>'));
    expect(a.files).toEqual(b.files);
    expect(a.version).not.toBe(b.version);
  });

  it('a script or stylesheet change under the same name gets a new version too', () => {
    const base = build(release('<html></html>'));
    expect(build(release('<html></html>', 'console.log(2)')).version).not.toBe(base.version);
    expect(build(release('<html></html>', undefined, 'body{color:red}')).version).not.toBe(base.version);
  });

  it('a change to a cached public file (the app manifest) gets a new version', () => {
    const a = build(release('<html></html>'), { 'manifest.webmanifest': '{"name":"A"}' });
    const b = build(release('<html></html>'), { 'manifest.webmanifest': '{"name":"B"}' });
    expect(a.version).not.toBe(b.version);
  });

  it('the same content builds the same version (a repeat deploy reuses the cache)', () => {
    expect(build(release('<html>same</html>')).version).toBe(build(release('<html>same</html>')).version);
  });
});
