// Password encryption for MeeBI files (.meebi workbooks, .tank formula files, backups).
//
// Uses the browser's own cryptography (WebCrypto), never a home-made cipher:
//   - the key comes from the password with PBKDF2-SHA-256 (600,000 rounds, as OWASP
//     recommends) and a random 16-byte salt per file;
//   - the content is encrypted with AES-256-GCM and a random 12-byte nonce per file,
//     so any change to the file (or a wrong password) is detected and nothing is opened;
//   - the header (format, version, rounds, salt, nonce) is bound to the content as
//     additional data, so it can't be swapped or edited either.
// There is no built-in key: without the password the content cannot be recovered,
// by MeeBI or by anyone else.
//
// Layout: magic (8) | version (1) | kdf (1) | rounds (4, big endian) | salt (16) | nonce (12) | kind (1) | ciphertext + GCM tag

export const SEAL_VERSION = 1;
const KDF_PBKDF2_SHA256 = 1;
export const SEAL_ROUNDS = 600_000;
/** Files asking for fewer rounds are weak; more than this would freeze the page (a crafted file). */
const MIN_ROUNDS = 100_000, MAX_ROUNDS = 10_000_000;
const SALT = 16, NONCE = 12, TAG = 16;
const HEADER = 8 + 1 + 1 + 4 + SALT + NONCE + 1;

/** Generic MeeBI sealed-file magic: "\x89MBSEAL\n". The .tank format has its own (see customFormula). */
export const SEAL_MAGIC = new Uint8Array([0x89, 0x4d, 0x42, 0x53, 0x45, 0x41, 0x4c, 0x0a]);

/** What a sealed file holds. Stored in the header so a backup can't be opened as a workbook. */
export const SEAL_KIND = { workbook: 1, formulas: 2, backup: 3 } as const;
export type SealKind = keyof typeof SEAL_KIND;

/** The password was wrong, or the file was changed after it was saved. GCM can't tell these apart. */
export class SealError extends Error {
  constructor(message: string, readonly reason: 'password' | 'format' | 'kind') { super(message); this.name = 'SealError'; }
}

const subtle = () => {
  const s = globalThis.crypto?.subtle;
  if (!s) throw new SealError('This browser has no built-in encryption (it needs a secure https:// page).', 'format');
  return s;
};

const startsWith = (b: Uint8Array, magic: Uint8Array) => b.length >= magic.length && magic.every((x, i) => b[i] === x);

/** Is this a password-encrypted MeeBI file (with this magic)? */
export function isSealed(bytes: Uint8Array, magic: Uint8Array = SEAL_MAGIC): boolean {
  return startsWith(bytes, magic);
}

// Keys made from a password are kept for this tab (at most a few), so a Drive workbook that saves
// every few seconds doesn't spend 600,000 rounds on each save and each pull. forgetSealKeys() clears them.
const keyCache = new Map<string, Promise<CryptoKey>>();
const sessionSalt = new Map<string, Uint8Array>();
const hex = (b: Uint8Array) => Array.from(b, x => x.toString(16).padStart(2, '0')).join('');

/** Forget every key and salt kept for this tab (on lock, or when a workbook closes). */
export function forgetSealKeys() { keyCache.clear(); sessionSalt.clear(); }

function deriveKey(password: string, salt: Uint8Array, rounds: number): Promise<CryptoKey> {
  const id = `${rounds}:${hex(salt)}:${password}`;
  let k = keyCache.get(id);
  if (!k) {
    k = makeKey(password, salt, rounds);
    k.catch(() => keyCache.delete(id));
    keyCache.set(id, k);
    while (keyCache.size > 8) keyCache.delete(keyCache.keys().next().value!);
  }
  return k;
}

async function makeKey(password: string, salt: Uint8Array, rounds: number): Promise<CryptoKey> {
  const s = subtle();
  const base = await s.importKey('raw', new TextEncoder().encode(password.normalize('NFC')), 'PBKDF2', false, ['deriveKey']);
  return s.deriveKey({ name: 'PBKDF2', hash: 'SHA-256', salt: salt as BufferSource, iterations: rounds }, base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}

/**
 * Encrypt bytes with a password. Every call uses a fresh nonce, and a fresh salt unless `session`
 * is set: then the salt (and so the key) made for this password earlier in this tab is used again,
 * which is safe with AES-GCM's random nonces and makes repeated saves of one file fast.
 */
export async function seal(plain: Uint8Array, password: string, kind: SealKind, opts: { magic?: Uint8Array; rounds?: number; session?: boolean } = {}): Promise<Uint8Array<ArrayBuffer>> {
  if (!password) throw new SealError('A password is needed to encrypt.', 'password');
  const magic = opts.magic ?? SEAL_MAGIC;
  if (magic.length !== 8) throw new Error('magic must be 8 bytes');
  const rounds = opts.rounds ?? SEAL_ROUNDS;
  const sid = `${rounds}:${password}`;
  const salt = (opts.session && sessionSalt.get(sid)) || globalThis.crypto.getRandomValues(new Uint8Array(SALT));
  if (opts.session) sessionSalt.set(sid, salt);
  const nonce = globalThis.crypto.getRandomValues(new Uint8Array(NONCE));
  const head = new Uint8Array(HEADER);
  head.set(magic, 0);
  head[8] = SEAL_VERSION;
  head[9] = KDF_PBKDF2_SHA256;
  new DataView(head.buffer).setUint32(10, rounds, false);
  head.set(salt, 14);
  head.set(nonce, 14 + SALT);
  head[HEADER - 1] = SEAL_KIND[kind];
  const key = await deriveKey(password, salt, rounds);
  const ct = new Uint8Array(await subtle().encrypt({ name: 'AES-GCM', iv: nonce, additionalData: head, tagLength: 128 }, key, plain as BufferSource));
  const out = new Uint8Array(HEADER + ct.length);
  out.set(head, 0);
  out.set(ct, HEADER);
  return out;
}

/** Read a sealed file's header without the password (to show what it is). */
export function sealInfo(bytes: Uint8Array, magic: Uint8Array = SEAL_MAGIC): { version: number; rounds: number; kind: SealKind | undefined } | null {
  if (!isSealed(bytes, magic) || bytes.length < HEADER + TAG) return null;
  const rounds = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(10, false);
  const kind = (Object.keys(SEAL_KIND) as SealKind[]).find(k => SEAL_KIND[k] === bytes[HEADER - 1]);
  return { version: bytes[8], rounds, kind };
}

/** Decrypt a sealed file. Throws SealError for a wrong password, a changed file or the wrong kind of file. */
export async function unseal(bytes: Uint8Array, password: string, kind: SealKind, magic: Uint8Array = SEAL_MAGIC): Promise<Uint8Array> {
  if (!isSealed(bytes, magic)) throw new SealError('This file is not password-encrypted.', 'format');
  if (bytes.length < HEADER + TAG) throw new SealError('The encrypted file is cut short or damaged.', 'format');
  if (bytes[8] !== SEAL_VERSION) throw new SealError(`This file was encrypted by a newer MeeBI (format ${bytes[8]}). Update MeeBI to open it.`, 'format');
  if (bytes[9] !== KDF_PBKDF2_SHA256) throw new SealError('This file uses a key method this MeeBI does not know.', 'format');
  const info = sealInfo(bytes, magic)!;
  if (info.rounds < MIN_ROUNDS || info.rounds > MAX_ROUNDS) throw new SealError('The encrypted file has an unsafe header and was not opened.', 'format');
  if (info.kind !== kind) throw new SealError(`This is an encrypted ${info.kind ?? 'unknown'} file, not a ${kind} file.`, 'kind');
  const head = bytes.slice(0, HEADER);
  const salt = head.slice(14, 14 + SALT);
  const nonce = head.slice(14 + SALT, 14 + SALT + NONCE);
  const key = await deriveKey(password, salt, info.rounds);
  try {
    return new Uint8Array(await subtle().decrypt({ name: 'AES-GCM', iv: nonce, additionalData: head, tagLength: 128 }, key, bytes.slice(HEADER) as BufferSource));
  } catch {
    throw new SealError('Wrong password, or the file was changed after it was saved.', 'password');
  }
}
