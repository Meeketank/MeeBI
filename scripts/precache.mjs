// Writes precache.json into the build: every file the app needs to start and work offline,
// so the installed web app (on an iPhone home screen, say) works with no connection from the
// first day, not only for the screens already visited. Big engines that are rarely used
// (Python, DuckDB) are left out of the list and cached the first time they are used.
//
// The version is a hash of every listed file's NAME AND CONTENT (the start page included), so a
// release that only changes the HTML, or a file whose name has no hash in it, gets a new version.
// The service worker reuses a cache that is already complete for the same version, so a version
// that missed a content change would keep serving the old files offline.
//
// The same version is also written into the built sw.js (its BUILD line). A browser installs a new
// service worker only when the worker script's bytes change, so without it a release that left
// sw.js as it was (an HTML-only change) would never reach an installed app's offline copy.

import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync, existsSync } from 'node:fs';
import { join } from 'node:path';

const MAX_BYTES = 8 * 1024 * 1024;
const SKIP = /^pyodide\/|\.map$|^precache\.json$/;
const PUBLIC_FILES = ['manifest.webmanifest', 'icon.svg', 'icon-192.png', 'icon-512.png'];

const bytesOf = item => (item.type === 'chunk' ? item.code : item.source);
const sizeOf = item => { const b = bytesOf(item); return typeof b === 'string' ? Buffer.byteLength(b) : b.byteLength; };

/** The cache version for these files: changes when any name or any byte changes. */
export function precacheVersion(entries) {
  const h = createHash('sha256');
  for (const { name, content } of [...entries].sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0))) {
    const body = typeof content === 'string' ? Buffer.from(content) : Buffer.from(content ?? []);
    h.update(name); h.update('\0'); h.update(String(body.byteLength)); h.update('\0'); h.update(body);
  }
  return h.digest('hex').slice(0, 16);
}

/** sw.js with the release's version in its BUILD line. */
export function stampWorker(src, version) {
  const out = src.replace(/^const BUILD = '[^']*';$/m, `const BUILD = '${version}';`);
  if (out === src && !src.includes(`const BUILD = '${version}';`)) throw new Error('sw.js has no "const BUILD = \'…\';" line to stamp with the release version');
  return out;
}

export function precachePlugin() {
  let publicDir = '';
  let version = '';
  let root = process.cwd();
  return {
    name: 'meebi-precache',
    apply: 'build',
    // after Vite's own build plugins, so the built index.html is in the bundle
    enforce: 'post',
    configResolved(config) { publicDir = config.publicDir || ''; root = config.root || root; },
    generateBundle(_opts, bundle) {
      const files = [];
      const entries = [];
      for (const [name, item] of Object.entries(bundle)) {
        if (SKIP.test(name) || sizeOf(item) > MAX_BYTES) continue;
        files.push('./' + name);
        entries.push({ name, content: bytesOf(item) });
      }
      // the start page is always cached (as ./); count its content even if it is not in the bundle
      if (!bundle['index.html']) {
        const p = join(root, 'index.html');
        if (existsSync(p)) entries.push({ name: 'index.html', content: readFileSync(p) });
      }
      for (const f of PUBLIC_FILES) {
        files.push('./' + f);
        const p = publicDir && join(publicDir, f);
        entries.push({ name: f, content: p && existsSync(p) ? readFileSync(p) : '' });
      }
      files.sort();
      version = precacheVersion(entries);
      this.emitFile({ type: 'asset', fileName: 'precache.json', source: JSON.stringify({ version, files }) });
    },
    // after the files (public ones included) are written: the worker script carries the version
    writeBundle(opts) {
      const p = opts?.dir && join(opts.dir, 'sw.js');
      if (!p || !existsSync(p) || !version) return;
      writeFileSync(p, stampWorker(readFileSync(p, 'utf8'), version));
    },
  };
}
