import 'fake-indexeddb/auto';
import { describe, it, expect } from 'vitest';
import {
  createVault, unlockWithPasscode, unlockWithRecovery, changePasscode, newRecovery, sealRecord, openRecord,
  isSealedRecord, normRecoveryCode, newRecoveryCode, passcodeStrength, VaultError, useVault, currentKey,
} from '../../security/vault';
import { seal, unseal } from '../../security/seal';
import { rememberFilePassword, filePassword, forgetFilePasswords } from '../../security/fileKeys';
import {
  saveLocal, loadLocal, listRecent, saveVersion, listVersions, loadVersion, turnOnDeviceEncryption, unlockDevice,
  lockDevice, changeDevicePasscode, turnOffDeviceEncryption, vaultMeta, forgetLocal,
} from '../../io/persist';
import { createWorkbook } from '../workbook';
import type { Workbook } from '../types';

// fewer rounds than the real 600,000 keep the crypto tests quick (100,000 is the floor)
const FAST = { rounds: 100_000, recoveryRounds: 100_000 };

describe('Device encryption keys', () => {
  it('unlocks with the passcode or the recovery code, and not with a wrong one', async () => {
    const { meta, recoveryCode, key } = await createVault('blue river 42', FAST);
    const rec = await sealRecord(key, 'wb:1', { name: 'Payroll', total: 1234 });
    expect(await openRecord(await unlockWithPasscode(meta, 'blue river 42'), 'wb:1', rec)).toEqual({ name: 'Payroll', total: 1234 });
    // the code as a person might type it: lower case, no dashes
    expect(await openRecord(await unlockWithRecovery(meta, recoveryCode.toLowerCase().replace(/-/g, ' ')), 'wb:1', rec)).toEqual({ name: 'Payroll', total: 1234 });
    await expect(unlockWithPasscode(meta, 'blue river 43')).rejects.toBeInstanceOf(VaultError);
    await expect(unlockWithRecovery(meta, newRecoveryCode())).rejects.toBeInstanceOf(VaultError);
  });

  it('keeps no key or plain text in what is stored', async () => {
    const { meta } = await createVault('pw-123456', FAST);
    const stored = JSON.stringify({ ...meta, salt: [...meta.salt], wrapped: [...meta.wrapped] });
    expect(stored).not.toContain('pw-123456');
    expect(meta.wrapped.length).toBe(32 + 16);   // a 256-bit key plus the GCM tag
  });

  it('changing the passcode keeps the same data key (nothing to re-encrypt)', async () => {
    const { meta, recoveryCode, key } = await createVault('old passcode', FAST);
    const rec = await sealRecord(key, 'rows:a:0', [[1, 'x']]);
    const m2 = await changePasscode(meta, { passcode: 'old passcode' }, 'new passcode');
    await expect(unlockWithPasscode(m2, 'old passcode')).rejects.toBeInstanceOf(VaultError);
    expect(await openRecord(await unlockWithPasscode(m2, 'new passcode'), 'rows:a:0', rec)).toEqual([[1, 'x']]);
    // resetting with the recovery code works the same way
    const m3 = await changePasscode(m2, { recoveryCode }, 'third');
    expect(await openRecord(await unlockWithPasscode(m3, 'third'), 'rows:a:0', rec)).toEqual([[1, 'x']]);
    await expect(changePasscode(m3, { passcode: 'wrong' }, 'x')).rejects.toBeInstanceOf(VaultError);
  });

  it('a new recovery code replaces the old one', async () => {
    const { meta, recoveryCode } = await createVault('pass', FAST);
    const r = await newRecovery(meta, 'pass');
    expect(r.recoveryCode).not.toBe(recoveryCode);
    await expect(unlockWithRecovery(r.meta, recoveryCode)).rejects.toBeInstanceOf(VaultError);
    await expect(unlockWithRecovery(r.meta, r.recoveryCode)).resolves.toBeTruthy();
  });

  it('refuses a record that was changed or moved under another name', async () => {
    const { key } = await createVault('pass', FAST);
    const rec = await sealRecord(key, 'wb:1', { secret: 'salary' });
    expect(isSealedRecord(rec)).toBe(true);
    await expect(openRecord(key, 'wb:2', rec)).rejects.toBeInstanceOf(VaultError);
    const bent = new Uint8Array(rec.ct.slice(0)); bent[0] ^= 1;
    await expect(openRecord(key, 'wb:1', { ...rec, ct: bent.buffer })).rejects.toBeInstanceOf(VaultError);
  });

  it('keeps numbers JSON cannot write', async () => {
    const { key } = await createVault('pass', FAST);
    const back = await openRecord<number[]>(key, 'k', await sealRecord(key, 'k', [NaN, Infinity, -Infinity, 1.5, null]));
    expect(back[0]).toBeNaN();
    expect(back.slice(1)).toEqual([Infinity, -Infinity, 1.5, null]);
  });

  it('recovery codes are 160 random bits in groups of four', () => {
    const c = newRecoveryCode();
    expect(c).toMatch(/^([0-9A-HJKMNP-TV-Z]{4}-){7}[0-9A-HJKMNP-TV-Z]{4}$/);
    expect(normRecoveryCode('abcd-oil0')).toBe('ABCD0110');
  });

  it('rates passcodes', () => {
    expect(passcodeStrength('password1').score).toBe(0);
    expect(passcodeStrength('123456').score).toBe(0);
    expect(passcodeStrength('Tr0ub4dor&3x').score).toBeGreaterThanOrEqual(2);
    expect(passcodeStrength('correct horse battery staple').score).toBe(3);
  });
});

describe('Session keys for encrypted Drive workbooks', () => {
  it('re-uses one salt per password in a tab, and still opens with the password', async () => {
    const a = await seal(new TextEncoder().encode('one'), 'pw', 'workbook', { rounds: 100_000, session: true });
    const b = await seal(new TextEncoder().encode('two'), 'pw', 'workbook', { rounds: 100_000, session: true });
    expect(Buffer.from(a.slice(14, 30)).equals(Buffer.from(b.slice(14, 30)))).toBe(true);   // salt
    expect(Buffer.from(a.slice(30, 42)).equals(Buffer.from(b.slice(30, 42)))).toBe(false);  // nonce
    expect(new TextDecoder().decode(await unseal(b, 'pw', 'workbook'))).toBe('two');
    await expect(unseal(b, 'pw2', 'workbook')).rejects.toThrow();
  });

  it('remembers file passwords in memory until the device locks', () => {
    rememberFilePassword('wb1', 'secret');
    expect(filePassword('wb1')).toBe('secret');
    forgetFilePasswords();
    expect(filePassword('wb1')).toBeUndefined();
  });
});

// what is really in IndexedDB, bypassing MeeBI
function rawRecords(): Promise<Map<string, unknown>> {
  return new Promise((resolve, reject) => {
    const r = indexedDB.open('meebi', 1);
    r.onsuccess = () => {
      const db = r.result;
      const st = db.transaction('workbooks').objectStore('workbooks');
      const keys = st.getAllKeys(), vals = st.getAll();
      vals.onsuccess = () => { db.close(); resolve(new Map(keys.result.map((k, i) => [String(k), vals.result[i]]))); };
      vals.onerror = () => reject(vals.error);
    };
    r.onerror = () => reject(r.error);
  });
}
const plainText = (m: Map<string, unknown>) => JSON.stringify([...m.entries()].filter(([k]) => k !== 'vault:meta').map(([k, v]) => [k, isSealedRecord(v) ? 'sealed' : v]));

function payroll(): Workbook {
  const wb = createWorkbook();
  wb.name = 'Payroll 2026';
  wb.sheets[0].rows = [['Name', 'Salary'], ['Asha', 98000], ['Ravi', 87500]];
  return wb;
}

describe('Device encryption of saved work', () => {
  it('encrypts what was saved before, and everything saved after', async () => {
    const wb = payroll();
    await saveLocal(wb);
    await saveVersion(wb, 'Before');
    expect(plainText(await rawRecords())).toContain('Asha');

    const code = await turnOnDeviceEncryption('my long passcode');
    expect(code).toMatch(/-/);
    expect(useVault.getState().status).toBe('unlocked');
    let raw = await rawRecords();
    expect(plainText(raw)).not.toContain('Asha');
    expect(plainText(raw)).not.toContain('Payroll');
    expect(isSealedRecord(raw.get('recent'))).toBe(true);
    expect(isSealedRecord(raw.get('wb:' + wb.id))).toBe(true);

    // still opens as usual while unlocked
    expect((await loadLocal(wb.id))?.sheets[0].rows[1]).toEqual(['Asha', 98000]);
    expect((await listRecent())[0].name).toBe('Payroll 2026');
    const v = await listVersions(wb.id);
    expect((await loadVersion(v[0].key))?.sheets[0].rows[2]).toEqual(['Ravi', 87500]);

    // new edits are written encrypted
    const edited = { ...wb, sheets: [{ ...wb.sheets[0], rows: [...wb.sheets[0].rows, ['Meera', 120000]] }] };
    await saveLocal(edited);
    raw = await rawRecords();
    expect(plainText(raw)).not.toContain('Meera');
    expect((await loadLocal(wb.id))?.sheets[0].rows[3]).toEqual(['Meera', 120000]);
  }, 30_000);

  it('waits while locked, and opens after the right passcode', async () => {
    lockDevice();
    expect(currentKey()).toBeNull();
    expect(useVault.getState().status).toBe('locked');
    let done = false;
    const pending = listRecent().then(r => { done = true; return r; });
    await new Promise(r => setTimeout(r, 50));
    expect(done).toBe(false);
    await expect(unlockDevice('not it')).rejects.toBeInstanceOf(VaultError);
    expect(done).toBe(false);
    await unlockDevice('my long passcode');
    expect((await pending)[0].name).toBe('Payroll 2026');
  }, 30_000);

  it('changes the passcode, then turns off and decrypts everything', async () => {
    await changeDevicePasscode({ passcode: 'my long passcode' }, 'another passcode');
    lockDevice();
    await expect(unlockDevice('my long passcode')).rejects.toBeInstanceOf(VaultError);
    await unlockDevice('another passcode');
    await expect(turnOffDeviceEncryption('wrong')).rejects.toBeInstanceOf(VaultError);
    await turnOffDeviceEncryption('another passcode');
    expect(await vaultMeta(true)).toBeNull();
    expect(useVault.getState().status).toBe('off');
    const raw = await rawRecords();
    expect(raw.has('vault:meta')).toBe(false);
    expect([...raw.values()].some(isSealedRecord)).toBe(false);
    expect(plainText(raw)).toContain('Meera');
    const recent = await listRecent();
    await forgetLocal(recent[0].id);
    expect(await listRecent()).toEqual([]);
  }, 60_000);
});
