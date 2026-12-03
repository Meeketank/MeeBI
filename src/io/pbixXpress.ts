// Unpacks the DataModel inside a .pbix: an Analysis Services backup (ABF) squeezed with Microsoft's Xpress9
// (the whole stream) and Xpress8 (some files inside it). Both decoders are Microsoft's own MIT-licensed
// reference code (the ESE `_xpress` sources and Xpress9 as packaged by Hugoberry's xpress8/xpress9 projects),
// compiled to a ~33 KB WebAssembly module, so nothing leaves the page.

import wasmUrl from './wasm/pbix-xpress.wasm?url';

interface Exports {
  memory: WebAssembly.Memory;
  xp_reset(): void; xp_alloc(n: number): number; xp_start(): number; xp_decompress(i: number, il: number, o: number, om: number): number;
  xp_mark(): void; xp_release(): void; xp8_chunked(i: number, il: number, o: number, om: number): number;
}

let ex: Exports | null = null;
let loading: Promise<boolean> | null = null;

/** Start the decoders from the .wasm bytes (tests pass them in; the app fetches them). */
export async function initPbixXpress(bytes: BufferSource): Promise<boolean> {
  try { ex = (await WebAssembly.instantiate(bytes, {})).instance.exports as unknown as Exports; return true; } catch { ex = null; return false; }
}
export function loadPbixXpress(): Promise<boolean> {
  if (ex) return Promise.resolve(true);
  if (typeof WebAssembly === 'undefined') return Promise.resolve(false);
  loading ??= (async () => {
    try { const r = await fetch(wasmUrl); return await initPbixXpress(await r.arrayBuffer()); } catch { return false; }
  })();
  return loading;
}
export const pbixXpressReady = () => !!ex;

const u32 = (b: Uint8Array, p: number) => (b[p] | (b[p + 1] << 8) | (b[p + 2] << 16) | (b[p + 3] << 24)) >>> 0;
const u64 = (b: Uint8Array, p: number) => u32(b, p) + u32(b, p + 4) * 4294967296;

const utf16 = (s: string) => { const o: number[] = []; for (const c of s) { const k = c.charCodeAt(0); o.push(k & 255, k >> 8); } return o; };
const SIG_SINGLE = utf16('This backup was created using XPress9 compression.');
const SIG_MULTI = utf16('This backup was created using multithreaded XPrs9.');
const SIG_ABF = [0xff, 0xfe, ...utf16('STREAM_STORAGE_SIGNATURE_)!@#$%^&*(')];

const startsWith = (b: Uint8Array, sig: number[], at = 0) => { for (let i = 0; i < sig.length; i++) if (b[at + i] !== sig[i]) return false; return true; };
const has = (b: Uint8Array, sig: number[], upTo: number) => { for (let at = 0; at + sig.length <= Math.min(b.length, upTo); at++) if (startsWith(b, sig, at)) return true; return false; };

interface Chunk { plain: number; at: number; packed: number }

/** The DataModel stream as the plain ABF backup it holds. */
export function inflateDataModel(dm: Uint8Array): Uint8Array {
  if (has(dm, SIG_ABF, 72)) return dm;
  const single = startsWith(dm, SIG_SINGLE), multi = !single && startsWith(dm, SIG_MULTI);
  if (!single && !multi) throw new Error('This model uses a compression this version does not read.');
  if (!ex) throw new Error('The model reader is not loaded.');
  const groups: Chunk[][] = [];
  let pos = 102;
  const readChunks = (n: number): Chunk[] => {
    const out: Chunk[] = [];
    for (let i = 0; i < n && pos + 8 <= dm.length; i++) {
      const plain = u32(dm, pos), packed = u32(dm, pos + 4);
      out.push({ plain, at: pos + 8, packed });
      pos += 8 + packed;
    }
    return out;
  };
  if (single) { const all: Chunk[] = []; while (pos + 8 <= dm.length) all.push(...readChunks(1)); groups.push(all); }
  else {
    const main = u64(dm, pos), prefix = u64(dm, pos + 8), prefixThreads = u64(dm, pos + 16), mainThreads = u64(dm, pos + 24);
    pos += 40;
    for (let g = 0; g < prefixThreads; g++) groups.push(readChunks(prefix));
    for (let g = 0; g < mainThreads; g++) groups.push(readChunks(main));
  }
  let maxIn = 1, maxOut = 1, total = 0;
  for (const g of groups) for (const c of g) { maxIn = Math.max(maxIn, c.packed); maxOut = Math.max(maxOut, c.plain); total += c.plain; }
  ex.xp_reset();
  const inP = ex.xp_alloc(maxIn), outP = ex.xp_alloc(maxOut);
  ex.xp_mark();
  const result = new Uint8Array(total);
  let at = 0;
  for (const g of groups) {
    if (!g.length) continue;
    ex.xp_release();
    if (!ex.xp_start()) throw new Error('The model reader ran out of memory.');
    for (const c of g) {
      new Uint8Array(ex.memory.buffer, inP, c.packed).set(dm.subarray(c.at, c.at + c.packed));
      const n = ex.xp_decompress(inP, c.packed, outP, c.plain);
      if (n !== c.plain) throw new Error('A part of the model could not be unpacked.');
      result.set(new Uint8Array(ex.memory.buffer, outP, c.plain), at);
      at += c.plain;
    }
  }
  return result;
}

/** Xpress8 chunks (4-byte header each) back to plain bytes. */
export function inflateXpress8(data: Uint8Array, expected: number): Uint8Array {
  if (!ex) throw new Error('The model reader is not loaded.');
  ex.xp_reset();
  const inP = ex.xp_alloc(data.length), outP = ex.xp_alloc(Math.max(expected, 1));
  new Uint8Array(ex.memory.buffer, inP, data.length).set(data);
  const n = ex.xp8_chunked(inP, data.length, outP, expected);
  if (n < 0) throw new Error('A file inside the model could not be unpacked.');
  return new Uint8Array(ex.memory.buffer, outP, n).slice();
}
