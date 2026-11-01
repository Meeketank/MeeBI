// Bundles the text-recognition engine (Tesseract) into the app so Image to Excel works with no
// internet. Everything is copied from the exact versions pinned in package.json
// (tesseract.js, tesseract.js-core and the English model) into public/ocr/, so the web build
// and the desktop app serve it from their own files.

import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';

export function prepareOcr({ root = process.cwd(), log = m => console.log(`[ocr] ${m}`) } = {}) {
  const require = createRequire(path.join(root, 'package.json'));
  const out = path.join(root, 'public', 'ocr');
  fs.mkdirSync(out, { recursive: true });
  const pkgDir = name => path.dirname(require.resolve(`${name}/package.json`));
  const copies = [
    [path.join(pkgDir('tesseract.js'), 'dist', 'worker.min.js'), 'worker.min.js'],
    ...['tesseract-core-lstm.wasm.js', 'tesseract-core-simd-lstm.wasm.js', 'tesseract-core-relaxedsimd-lstm.wasm.js']
      .map(f => [path.join(pkgDir('tesseract.js-core'), f), f]),
    // the integer "best" English model: the most accurate small one
    [path.join(pkgDir('@tesseract.js-data/eng'), '4.0.0_best_int', 'eng.traineddata.gz'), 'eng.traineddata.gz'],
  ];
  let n = 0;
  for (const [from, name] of copies) {
    const to = path.join(out, name);
    if (fs.existsSync(to) && fs.statSync(to).size === fs.statSync(from).size) continue;
    fs.copyFileSync(from, to);
    n++;
  }
  if (n) log(`copied ${n} file${n > 1 ? 's' : ''} to public/ocr/`);
}

export function ocrPlugin() {
  let done = false;
  return {
    name: 'meebi-ocr',
    buildStart() {
      if (done || process.env.VITEST) return;
      done = true;
      prepareOcr();
    },
  };
}

if (import.meta.url === `file://${process.argv[1]}`) prepareOcr();
