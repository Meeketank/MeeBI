// The desktop app lets the page read only the kinds of file listed in src-tauri/src/files.rs. That
// list must match what the website opens, or a file that opens on the web (a .pbit, .xlsb, ...) is
// refused when it is opened from Explorer or the desktop app's jump list.

import { describe, it, expect } from 'vitest';
import { readFileSync } from 'fs';
import { fileURLToPath } from 'url';
import { ALL_ACCEPT } from '../fileActions';

const rust = readFileSync(fileURLToPath(new URL('../../../../src-tauri/src/files.rs', import.meta.url)), 'utf8');
const openable = () => {
  const m = rust.match(/const OPENABLE: &\[&str\] = &\[([\s\S]*?)\];/);
  expect(m).not.toBeNull();
  return [...m![1].matchAll(/"([^"]+)"/g)].map(x => x[1]).sort();
};

describe('desktop app opens every file the website opens', () => {
  it('OPENABLE in files.rs matches ALL_ACCEPT', () => {
    const web = ALL_ACCEPT.split(',').map(e => e.trim().replace(/^\./, '')).filter(Boolean).sort();
    expect(openable()).toEqual([...new Set(web)].sort());
  });
});
