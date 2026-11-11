// Device encryption: everything MeeBI autosaves on this device (workbooks, their rows, version
// snapshots and the recent list) is encrypted with a key that only a passcode, or the recovery
// code shown when it was turned on, can unlock.
//
// How it works (WebCrypto only, nothing home-made):
//   - one random AES-256-GCM data key encrypts every stored record. Each record gets a fresh random
//     12-byte nonce, and its storage key ("wb:123", "rows:...") is bound to it as additional data,
//     so a record can't be moved under another name or edited without failing to open;
//   - the data key is kept on the device only wrapped (encrypted) twice: by a key made from the
//     passcode (PBKDF2-SHA-256, 600,000 rounds, random salt) and by a key made from a random
//     160-bit recovery code. Changing the passcode re-wraps the data key; nothing is re-encrypted;
//   - once unlocked, the data key lives only in this tab's memory and can't be read out
//     (a non-extractable CryptoKey). Locking drops it.
// Without the passcode or the recovery code the saved work can't be read, by MeeBI or anyone else.
//
// This module is the crypto and the in-memory lock state. Storage (where the wrapped key is kept,
// re-encrypting existing records) is in io/persist.ts.

import { create } from 'zustand';

export const VAULT_VERSION = 1;
export const VAULT_ROUNDS = 600_000;
/** The recovery code is random (160 bits), so it needs far fewer rounds than a passcode. */
export const RECOVERY_ROUNDS = 100_000;
const MIN_ROUNDS = 100_000, MAX_ROUNDS = 10_000_000;

/** What is kept on the device: the data key, wrapped by the passcode and by the recovery code. */
export interface VaultMeta {
  v: number;
  rounds: number;
  salt: Uint8Array;
  iv: Uint8Array;
  wrapped: Uint8Array;
  rRounds: number;
  rSalt: Uint8Array;
  rIv: Uint8Array;
  rWrapped: Uint8Array;
  /** 'encrypting' / 'decrypting': a change that was cut short (the tab closed), finished on unlock */
  state: 'encrypting' | 'on' | 'decrypting';
  /** lock after this many minutes without use; 0 = only when the page closes or "Lock now" */
  autoLockMin: number;
  createdAt: number;
  changedAt?: number;
}

/** A stored record encrypted with the data key. */
export interface SealedRecord { $vault: 1; iv: Uint8Array; ct: ArrayBuffer }

export class VaultError extends Error {
  constructor(message: string, readonly reason: 'passcode' | 'locked' | 'format') { super(message); this.name = 'VaultError'; }
}

export type VaultStatus = 'unknown' | 'off' | 'locked' | 'unlocked';
export interface VaultState { status: VaultStatus; autoLockMin: number; busy?: string }

/** A hint kept in localStorage so a reload shows the lock screen straight away (no flash of the start screen). */
const HINT = 'meebi_vault';
const hinted = () => { try { return localStorage.getItem(HINT) === '1'; } catch { return false; } };
export function setVaultHint(on: boolean) { try { if (on) localStorage.setItem(HINT, '1'); else localStorage.removeItem(HINT); } catch { /* storage blocked */ } }

export const useVault = create<VaultState>(() => ({ status: hinted() ? 'locked' : 'unknown', autoLockMin: 15 }));

const subtle = () => {
  const s = globalThis.crypto?.subtle;
  if (!s) throw new VaultError('This browser has no built-in encryption (it needs a secure https:// page).', 'format');
  return s;
};
const random = (n: number) => globalThis.crypto.getRandomValues(new Uint8Array(n));
const enc = new TextEncoder();
const AAD_PASS = enc.encode('meebi-vault/v1/passcode');
const AAD_RECOVERY = enc.encode('meebi-vault/v1/recovery');

// ── the data key, in memory only ─────────────────────────────────────────────

let dataKey: CryptoKey | null = null;
let waiting: ((k: CryptoKey | null) => void)[] = [];

/** The unlocked data key, or null when locked or off. */
export const currentKey = () => dataKey;

/**
 * Resolves with the data key once the person unlocks (straight away when already unlocked), or
 * with null when device encryption is turned off meanwhile (in another tab).
 */
export function whenUnlocked(): Promise<CryptoKey | null> {
  if (dataKey) return Promise.resolve(dataKey);
  return new Promise(res => { waiting.push(res); });
}

const release = (k: CryptoKey | null) => { const w = waiting; waiting = []; for (const f of w) f(k); };

export function setUnlocked(key: CryptoKey) {
  dataKey = key;
  useVault.setState({ status: 'unlocked' });
  release(key);
}

/** Forget the data key. When locked, anything waiting to read or save waits for the next unlock. */
export function dropKey(status: 'locked' | 'off' = 'locked') {
  dataKey = null;
  useVault.setState({ status });
  if (status === 'off') release(null);
}

// ── passcode and recovery code ──────────────────────────────────────────────

async function kek(secret: string, salt: Uint8Array, rounds: number): Promise<CryptoKey> {
  if (rounds < MIN_ROUNDS || rounds > MAX_ROUNDS) throw new VaultError('The saved encryption settings look damaged and were not used.', 'format');
  const base = await subtle().importKey('raw', enc.encode(secret), 'PBKDF2', false, ['deriveKey']);
  return subtle().deriveKey({ name: 'PBKDF2', hash: 'SHA-256', salt: salt as BufferSource, iterations: rounds }, base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}

const normPass = (p: string) => p.normalize('NFC');

/** Crockford base32: no I, L, O or U, so a code read aloud or copied by hand can't be mistyped as easily. */
const B32 = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';
export function newRecoveryCode(): string {
  const bytes = random(20);
  let bits = 0, value = 0, out = '';
  for (const b of bytes) {
    value = (value << 8) | b; bits += 8;
    while (bits >= 5) { out += B32[(value >>> (bits - 5)) & 31]; bits -= 5; }
  }
  return out.match(/.{4}/g)!.join('-');
}
/** The code as typed: case, spaces and dashes don't matter, and O/I/L read as 0/1/1. */
export function normRecoveryCode(code: string): string {
  return code.toUpperCase().replace(/[^0-9A-Z]/g, '').replace(/O/g, '0').replace(/[IL]/g, '1');
}

async function wrapRaw(raw: Uint8Array, secret: string, rounds: number, aad: Uint8Array) {
  const salt = random(16), iv = random(12);
  const k = await kek(secret, salt, rounds);
  const wrapped = new Uint8Array(await subtle().encrypt({ name: 'AES-GCM', iv, additionalData: aad as BufferSource }, k, raw as BufferSource));
  return { salt, iv, wrapped };
}

async function unwrapRaw(secret: string, salt: Uint8Array, iv: Uint8Array, wrapped: Uint8Array, rounds: number, aad: Uint8Array, wrongMsg: string): Promise<Uint8Array> {
  const k = await kek(secret, salt, rounds);
  try { return new Uint8Array(await subtle().decrypt({ name: 'AES-GCM', iv: iv as BufferSource, additionalData: aad as BufferSource }, k, wrapped as BufferSource)); }
  catch { throw new VaultError(wrongMsg, 'passcode'); }
}

const importData = (raw: Uint8Array) => subtle().importKey('raw', raw as BufferSource, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);

/** Make a new data key, wrapped by the passcode and a new recovery code. The key comes back ready to use. */
export async function createVault(passcode: string, opts: { rounds?: number; recoveryRounds?: number; autoLockMin?: number } = {}): Promise<{ meta: VaultMeta; recoveryCode: string; key: CryptoKey }> {
  if (!passcode) throw new VaultError('A passcode is needed.', 'passcode');
  const raw = random(32);
  const recoveryCode = newRecoveryCode();
  const rounds = opts.rounds ?? VAULT_ROUNDS, rRounds = opts.recoveryRounds ?? RECOVERY_ROUNDS;
  try {
    const p = await wrapRaw(raw, normPass(passcode), rounds, AAD_PASS);
    const r = await wrapRaw(raw, normRecoveryCode(recoveryCode), rRounds, AAD_RECOVERY);
    const key = await importData(raw);
    const meta: VaultMeta = {
      v: VAULT_VERSION, rounds, salt: p.salt, iv: p.iv, wrapped: p.wrapped,
      rRounds, rSalt: r.salt, rIv: r.iv, rWrapped: r.wrapped,
      state: 'encrypting', autoLockMin: opts.autoLockMin ?? 15, createdAt: Date.now(),
    };
    return { meta, recoveryCode, key };
  } finally { raw.fill(0); }
}

function checkMeta(meta: VaultMeta) {
  if (!meta || meta.v !== VAULT_VERSION) throw new VaultError(`This device's encryption was set up by a newer MeeBI (format ${meta?.v}). Update MeeBI to unlock it.`, 'format');
}

/** The data key, from the passcode. Throws VaultError('passcode') when it is wrong. */
export async function unlockWithPasscode(meta: VaultMeta, passcode: string): Promise<CryptoKey> {
  checkMeta(meta);
  const raw = await unwrapRaw(normPass(passcode), meta.salt, meta.iv, meta.wrapped, meta.rounds, AAD_PASS, 'That passcode is not right.');
  try { return await importData(raw); } finally { raw.fill(0); }
}

/** The data key, from the recovery code. */
export async function unlockWithRecovery(meta: VaultMeta, code: string): Promise<CryptoKey> {
  checkMeta(meta);
  const raw = await unwrapRaw(normRecoveryCode(code), meta.rSalt, meta.rIv, meta.rWrapped, meta.rRounds, AAD_RECOVERY, 'That recovery code is not right.');
  try { return await importData(raw); } finally { raw.fill(0); }
}

/**
 * A new passcode. `proof` is the current passcode or the recovery code. The data key stays the
 * same, so no record has to be encrypted again.
 */
export async function changePasscode(meta: VaultMeta, proof: { passcode?: string; recoveryCode?: string }, next: string, rounds = meta.rounds): Promise<VaultMeta> {
  checkMeta(meta);
  if (!next) throw new VaultError('A passcode is needed.', 'passcode');
  const raw = proof.passcode !== undefined
    ? await unwrapRaw(normPass(proof.passcode), meta.salt, meta.iv, meta.wrapped, meta.rounds, AAD_PASS, 'That passcode is not right.')
    : await unwrapRaw(normRecoveryCode(proof.recoveryCode ?? ''), meta.rSalt, meta.rIv, meta.rWrapped, meta.rRounds, AAD_RECOVERY, 'That recovery code is not right.');
  try {
    const p = await wrapRaw(raw, normPass(next), rounds, AAD_PASS);
    return { ...meta, rounds, salt: p.salt, iv: p.iv, wrapped: p.wrapped, changedAt: Date.now() };
  } finally { raw.fill(0); }
}

/** A new recovery code (the old one stops working). Needs the current passcode. */
export async function newRecovery(meta: VaultMeta, passcode: string): Promise<{ meta: VaultMeta; recoveryCode: string }> {
  checkMeta(meta);
  const raw = await unwrapRaw(normPass(passcode), meta.salt, meta.iv, meta.wrapped, meta.rounds, AAD_PASS, 'That passcode is not right.');
  try {
    const recoveryCode = newRecoveryCode();
    const r = await wrapRaw(raw, normRecoveryCode(recoveryCode), meta.rRounds, AAD_RECOVERY);
    return { meta: { ...meta, rSalt: r.salt, rIv: r.iv, rWrapped: r.wrapped, changedAt: Date.now() }, recoveryCode };
  } finally { raw.fill(0); }
}

// ── records ─────────────────────────────────────────────────────────────────

// JSON keeps cells and workbooks as they are, except numbers JSON can't write (NaN, Infinity)
const NONFINITE = '$vault:nf';
const replacer = (_k: string, v: unknown) => (typeof v === 'number' && !Number.isFinite(v) ? { [NONFINITE]: String(v) } : v);
const reviver = (_k: string, v: unknown) => (v && typeof v === 'object' && NONFINITE in (v as object) ? Number((v as Record<string, string>)[NONFINITE]) : v);

export const isSealedRecord = (v: unknown): v is SealedRecord => !!v && typeof v === 'object' && (v as SealedRecord).$vault === 1 && (v as SealedRecord).ct instanceof ArrayBuffer;

/** Encrypt one stored record. `name` is its storage key, bound to it so it can't be swapped with another. */
export async function sealRecord(key: CryptoKey, name: string, value: unknown): Promise<SealedRecord> {
  const iv = random(12);
  const plain = enc.encode(JSON.stringify(value ?? null, replacer));
  const ct = await subtle().encrypt({ name: 'AES-GCM', iv, additionalData: enc.encode(name) as BufferSource }, key, plain as BufferSource);
  return { $vault: 1, iv, ct };
}

/** Decrypt one stored record. A changed record, or one moved from another key, is refused. */
export async function openRecord<T = unknown>(key: CryptoKey, name: string, rec: SealedRecord): Promise<T> {
  let plain: ArrayBuffer;
  try { plain = await subtle().decrypt({ name: 'AES-GCM', iv: rec.iv as BufferSource, additionalData: enc.encode(name) as BufferSource }, key, rec.ct); }
  catch { throw new VaultError(`A saved record (${name.split(':')[0]}) was changed outside MeeBI or is damaged, so it was not opened.`, 'format'); }
  return JSON.parse(new TextDecoder().decode(plain), reviver) as T;
}

// ── passcode strength ───────────────────────────────────────────────────────

const COMMON = /^(password|passw0rd|letmein|welcome|qwerty|abc123|admin|iloveyou|monkey|dragon|111111|123123|000000|meebi)/i;
/** A rough strength check for a new passcode: 0 (weak) to 3 (strong), with a hint in words. */
export function passcodeStrength(p: string): { score: 0 | 1 | 2 | 3; hint: string } {
  if (!p) return { score: 0, hint: '' };
  let pool = 0;
  if (/[a-z]/.test(p)) pool += 26;
  if (/[A-Z]/.test(p)) pool += 26;
  if (/[0-9]/.test(p)) pool += 10;
  if (/[^a-zA-Z0-9]/.test(p)) pool += 33;
  const unique = new Set(p).size;
  let bits = Math.log2(Math.max(pool, 2)) * Math.min(p.length, unique * 2);
  if (COMMON.test(p) || /^(.)\1+$/.test(p) || /^(0123|1234|abcd)/i.test(p)) bits = Math.min(bits, 20);
  if (bits < 36) return { score: 0, hint: 'Weak: easy to guess. Use 12 or more characters, or a few unrelated words.' };
  if (bits < 50) return { score: 1, hint: 'Fair: longer is much safer.' };
  if (bits < 70) return { score: 2, hint: 'Good.' };
  return { score: 3, hint: 'Strong.' };
}
