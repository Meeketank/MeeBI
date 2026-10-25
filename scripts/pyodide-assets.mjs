// Bundles Python into the app so scripts run with no internet.
//
// Pyodide itself comes from the exact version pinned in package.json. The
// packages scripts can import (NumPy, pandas, SciPy, matplotlib and what they need) are
// downloaded once from Pyodide's own CDN for that same version, and every file
// is checked against the SHA-256 in Pyodide's lock file before it is kept.
// Everything lands in public/pyodide/v<version>/, so the web build and the
// desktop app serve it from their own files. Later builds reuse what is there.
//
// MEEBI_PYODIDE_MIRROR  another place holding the same files (a folder URL)
// MEEBI_PYODIDE_STRICT=1  fail the build when a package can't be bundled

import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { createRequire } from 'node:module';

const WANT = ['numpy', 'pandas', 'scipy', 'matplotlib'];
const CORE = ['pyodide.mjs', 'pyodide.asm.mjs', 'pyodide.asm.wasm', 'python_stdlib.zip', 'pyodide-lock.json'];

const sha256 = buf => crypto.createHash('sha256').update(buf).digest('hex');

/** Every package a list of packages needs, themselves included. */
export function closure(lock, names) {
  const out = new Set();
  const visit = n => {
    const key = n.toLowerCase();
    if (out.has(key)) return;
    const p = lock.packages[key];
    if (!p) throw new Error(`Pyodide has no package "${n}"`);
    out.add(key);
    for (const d of p.depends ?? []) visit(d);
  };
  names.forEach(visit);
  return [...out];
}

async function download(url, tries = 3) {
  let last;
  for (let i = 0; i < tries; i++) {
    try {
      const res = await fetch(url, { signal: AbortSignal.timeout(120_000) });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      return Buffer.from(await res.arrayBuffer());
    } catch (e) { last = e; await new Promise(r => setTimeout(r, 1000 * 2 ** i)); }
  }
  throw last;
}

export async function preparePyodide({ root = process.cwd(), log = m => console.log(`[python] ${m}`), strict = process.env.MEEBI_PYODIDE_STRICT === '1' } = {}) {
  const require = createRequire(path.join(root, 'package.json'));
  const pkgDir = path.dirname(require.resolve('pyodide/package.json'));
  const { version } = JSON.parse(fs.readFileSync(path.join(pkgDir, 'package.json'), 'utf8'));
  const base = path.join(root, 'public', 'pyodide');
  const dir = path.join(base, `v${version}`);
  fs.mkdirSync(dir, { recursive: true });
  // older versions are left behind when Pyodide is upgraded
  for (const d of fs.readdirSync(base)) if (d !== `v${version}`) fs.rmSync(path.join(base, d), { recursive: true, force: true });

  for (const f of CORE) {
    const src = path.join(pkgDir, f), dst = path.join(dir, f);
    if (!fs.existsSync(dst) || fs.statSync(dst).size !== fs.statSync(src).size) fs.copyFileSync(src, dst);
  }

  const lock = JSON.parse(fs.readFileSync(path.join(dir, 'pyodide-lock.json'), 'utf8'));
  const from = (process.env.MEEBI_PYODIDE_MIRROR || `https://cdn.jsdelivr.net/pyodide/v${version}/full/`).replace(/\/?$/, '/');
  const have = new Set();
  const failed = [];
  const queue = closure(lock, WANT);
  const fetchOne = async key => {
    const p = lock.packages[key];
    const dst = path.join(dir, p.file_name);
    if (fs.existsSync(dst) && sha256(fs.readFileSync(dst)) === p.sha256) { have.add(key); return; }
    try {
      const buf = await download(from + p.file_name);
      if (sha256(buf) !== p.sha256) throw new Error('checksum does not match the lock file');
      fs.writeFileSync(dst, buf);
      have.add(key);
      log(`bundled ${p.file_name}`);
    } catch (e) { failed.push(`${p.file_name} (${e.message ?? e})`); }
  };
  const workers = Array.from({ length: 4 }, async () => { while (queue.length) await fetchOne(queue.shift()); });
  await Promise.all(workers);

  const ready = Object.keys(lock.packages).filter(k => have.has(k));
  const usable = WANT.filter(n => closure(lock, [n]).every(k => have.has(k)));
  fs.writeFileSync(path.join(dir, 'meebi-packages.json'), JSON.stringify({ version, packages: [...new Set([...ready, ...usable])].sort() }, null, 2));
  if (failed.length) {
    const msg = `could not bundle ${failed.length} Python package file(s); scripts that import ${WANT.filter(n => !usable.includes(n)).join(', ')} will say so. ${failed.slice(0, 3).join('; ')}`;
    if (strict) throw new Error(msg);
    log(msg);
  } else log(`Pyodide ${version} ready with ${usable.join(', ')}`);
  return { version, dir, usable, failed };
}

/** Vite plugin: makes sure Python is bundled before the dev server or a build starts. */
export function pyodidePlugin() {
  let done = false;
  return {
    name: 'meebi-pyodide',
    async buildStart() {
      if (done || process.env.VITEST) return;
      done = true;
      await preparePyodide();
    },
  };
}

if (import.meta.url === `file://${process.argv[1]}`) preparePyodide().catch(e => { console.error(e); process.exit(1); });
