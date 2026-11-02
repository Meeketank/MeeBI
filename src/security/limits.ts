// Limits that keep a crafted file from freezing or crashing the page: a "zip bomb" (a few KB
// that unpack to many GB), an archive with a huge number of entries, or a compressed workbook
// file that never ends. Checked before anything is unpacked; an archive inside a package (an
// .xlsx in a .twbx) is checked again before it is unpacked in turn.
//
// The checks read the sizes an archive declares in its central directory. A file can lie
// about them; the unpackers MeeBI uses then stop at their own buffer limits, and the gzip
// reader below counts the bytes it actually produces.

export const FILE_LIMITS = {
  /** entries in one archive (a big real workbook has a few hundred) */
  entries: 20_000,
  /** unpacked size of one entry */
  entryBytes: 1_500_000_000,
  /** unpacked size of the whole archive */
  totalBytes: 3_000_000_000,
  /** an entry this many times bigger than its packed size is suspicious... */
  ratio: 1_000,
  /** ...once it is bigger than this (small entries of repeated text compress very well) */
  ratioFloor: 50_000_000,
  /** one decompressed .meebi workbook */
  gzipBytes: 3_000_000_000,
  /** a picture's width or height in pixels */
  imageSide: 16_384,
  /** a picture file read by Image to Excel, in bytes */
  picture: 60_000_000,
} as const;

export class FileLimitError extends Error {
  constructor(message: string) { super(message); this.name = 'FileLimitError'; }
}

export interface ZipSummary { entries: number; totalBytes: number; largest: { name: string; bytes: number } | null; nested: string[] }

const EOCD = 0x06054b50, CEN = 0x02014b50, EOCD64_LOC = 0x07064b50, EOCD64 = 0x06064b50;
const big = (n: number) => (n >= 1e9 ? `${(n / 1e9).toFixed(1)} GB` : `${Math.round(n / 1e6)} MB`);

/** Read an archive's table of contents. Null when the bytes are not a zip archive. */
export function zipSummary(bytes: Uint8Array): ZipSummary | null {
  if (bytes.length < 22) return null;
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  // the end record is in the last 64 KB + 22 bytes (after an optional comment)
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 22 - 0xffff); i--) {
    if (dv.getUint32(i, true) === EOCD) { eocd = i; break; }
  }
  if (eocd < 0) return null;
  let count = dv.getUint16(eocd + 10, true);
  let dirSize = dv.getUint32(eocd + 12, true);
  let dirAt = dv.getUint32(eocd + 16, true);
  // ZIP64: the real numbers are in the ZIP64 end record
  if ((count === 0xffff || dirAt === 0xffffffff) && eocd >= 20 && dv.getUint32(eocd - 20, true) === EOCD64_LOC) {
    const at = Number(dv.getBigUint64(eocd - 12, true));
    if (at + 56 <= bytes.length && dv.getUint32(at, true) === EOCD64) {
      count = Number(dv.getBigUint64(at + 32, true));
      dirSize = Number(dv.getBigUint64(at + 40, true));
      dirAt = Number(dv.getBigUint64(at + 48, true));
    }
  }
  if (count > FILE_LIMITS.entries) throw new FileLimitError(`This file is an archive of ${count.toLocaleString()} parts, more than MeeBI opens safely (${FILE_LIMITS.entries.toLocaleString()}). It may be damaged or crafted to overload the app.`);
  if (dirAt + dirSize > bytes.length) return null;
  let p = dirAt, total = 0, entries = 0;
  let largest: ZipSummary['largest'] = null;
  const nested: string[] = [];
  const dec = new TextDecoder();
  while (p + 46 <= dirAt + dirSize && dv.getUint32(p, true) === CEN) {
    let packed = dv.getUint32(p + 20, true);
    let size = dv.getUint32(p + 24, true);
    const nameLen = dv.getUint16(p + 28, true), extraLen = dv.getUint16(p + 30, true), commentLen = dv.getUint16(p + 32, true);
    const name = dec.decode(bytes.subarray(p + 46, p + 46 + nameLen));
    // ZIP64 extra field carries the real sizes
    if (size === 0xffffffff || packed === 0xffffffff) {
      let e = p + 46 + nameLen;
      const end = e + extraLen;
      while (e + 4 <= end) {
        const id = dv.getUint16(e, true), len = dv.getUint16(e + 2, true);
        if (id === 0x0001) {
          let q = e + 4;
          if (size === 0xffffffff && q + 8 <= e + 4 + len) { size = Number(dv.getBigUint64(q, true)); q += 8; }
          if (packed === 0xffffffff && q + 8 <= e + 4 + len) { packed = Number(dv.getBigUint64(q, true)); }
          break;
        }
        e += 4 + len;
      }
    }
    entries++;
    total += size;
    if (!largest || size > largest.bytes) largest = { name, bytes: size };
    if (size > FILE_LIMITS.entryBytes) throw new FileLimitError(`A part of this file (${name}) unpacks to ${big(size)}, more than MeeBI opens safely (${big(FILE_LIMITS.entryBytes)}).`);
    if (size > FILE_LIMITS.ratioFloor && size > Math.max(1, packed) * FILE_LIMITS.ratio) throw new FileLimitError(`A part of this file (${name}) packs ${big(size)} into ${Math.max(1, Math.round(packed / 1e3))} KB. That is how "zip bomb" files overload apps, so MeeBI did not open it.`);
    if (total > FILE_LIMITS.totalBytes) throw new FileLimitError(`This file unpacks to more than ${big(FILE_LIMITS.totalBytes)}, more than MeeBI opens safely.`);
    if (/\.(zip|xlsx|xlsm|xlsb|ods|pbix|pbit|twbx|meebibackup)$/i.test(name)) nested.push(name);
    p += 46 + nameLen + extraLen + commentLen;
  }
  return { entries, totalBytes: total, largest, nested };
}

/**
 * Check an archive (xlsx, ods, pbix, twbx, backup) before unpacking it. Throws FileLimitError
 * with a plain explanation when it is over a limit. Bytes that are not a zip pass through.
 */
export function checkArchive(bytes: Uint8Array | ArrayBuffer): ZipSummary | null {
  return zipSummary(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
}

/** Decompress gzip, stopping with FileLimitError once the output passes `limit` bytes. */
export async function gunzipLimited(stream: ReadableStream<Uint8Array>, limit: number = FILE_LIMITS.gzipBytes): Promise<string> {
  const DS = (globalThis as unknown as { DecompressionStream?: typeof DecompressionStream }).DecompressionStream;
  if (!DS) throw new Error('This browser cannot open compressed .meebi files');
  const reader = stream.pipeThrough(new DS('gzip') as unknown as ReadableWritablePair<Uint8Array, Uint8Array>).getReader();
  const dec = new TextDecoder();
  const parts: string[] = [];
  let got = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    got += value.length;
    if (got > limit) {
      void reader.cancel();
      throw new FileLimitError(`This workbook file unpacks to more than ${big(limit)}, more than MeeBI opens safely.`);
    }
    parts.push(dec.decode(value, { stream: true }));
  }
  parts.push(dec.decode());
  return parts.join('');
}

/** Is a picture small enough to draw? (A 100,000 x 100,000 image would use 40 GB of memory.) */
export function imageSizeOk(width: number, height: number): boolean {
  return width > 0 && height > 0 && width <= FILE_LIMITS.imageSide && height <= FILE_LIMITS.imageSide;
}
