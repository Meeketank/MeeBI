// QA release blocker (P1, Drive save): with a stale revision list or repeated API errors, both of
// two simultaneous saves reported success, only the later edit was on Drive, and neither flagged
// a conflict. A save is now "verified" only when the check after the upload confirms nobody
// else's save was replaced (or that one which was is pinned); otherwise it stays pending, across
// a reload, and the app never says "Saved to Drive" until recovery is confirmed.

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { createDriveApi } from '../driveApi';
import { saveBack, linkFromMeta, STALE_LIST } from '../sync';
import { createFakeDrive } from './fakeDrive';
import { createWorkbook, setCells } from '../../../engine/workbook';
import type { Workbook } from '../../../engine/types';

const enc = (s: string) => new TextEncoder().encode(s);
const NO_WAIT = [0, 0, 0];

function twoEditors() {
  const drive = createFakeDrive();
  const f = drive.addFile('Budget.meebi', enc('v1'), 'Asha');
  f.roles.Ravi = 'writer';
  return { drive, f, asha: createDriveApi(() => 'tA', drive.fetchFor('Asha')), ravi: createDriveApi(() => 'tR', drive.fetchFor('Ravi')) };
}

describe('the check after a save (sync level)', () => {
  it('a stale revision list is never reported as a clean save', async () => {
    const { drive, f, ravi } = twoEditors();
    const lr = linkFromMeta(await ravi.meta(f.id), 'wbR');
    drive.beforeUpload.set('Ravi', () => drive.write(f, 'Asha', enc('asha-edit')));
    // the list never catches up with the two new versions during the save
    drive.intercept.push((_u, m, p) => { if (m === 'GET' && p.endsWith('/revisions')) for (const r of f.revisions.slice(1)) drive.hiddenRevisions.add(r.id); return undefined; });
    const out = await saveBack(ravi, lr, new Blob(['ravi-edit']), { verifyDelays: NO_WAIT });
    expect(out.verified).toBe(false);
    expect(out.pending).toMatchObject({ fileId: f.id, baseRev: lr.headRevisionId, ourRev: drive.head(f).id, reason: STALE_LIST });
    expect(out.overlap).toBeUndefined();
  });

  it('a list that catches up on a later try finds the other save and pins it', async () => {
    const { drive, f, ravi } = twoEditors();
    const lr = linkFromMeta(await ravi.meta(f.id), 'wbR');
    drive.beforeUpload.set('Ravi', () => drive.write(f, 'Asha', enc('asha-edit')));
    let lists = 0;
    drive.intercept.push((_u, m, p) => {
      if (m === 'GET' && p.endsWith('/revisions')) { lists++; if (lists === 1) for (const r of f.revisions.slice(1)) drive.hiddenRevisions.add(r.id); else drive.hiddenRevisions.clear(); }
      return undefined;
    });
    const out = await saveBack(ravi, lr, new Blob(['ravi-edit']), { verifyDelays: NO_WAIT });
    expect(lists).toBe(2);
    expect(out.verified).toBe(true);
    expect(out.overlap?.who).toBe('Asha');
    expect(f.revisions.find(r => new TextDecoder().decode(r.bytes) === 'asha-edit')!.keepForever).toBe(true);
  });

  it('repeated API errors on the check leave the save unverified', async () => {
    const { drive, f, ravi } = twoEditors();
    const lr = linkFromMeta(await ravi.meta(f.id), 'wbR');
    drive.beforeUpload.set('Ravi', () => drive.write(f, 'Asha', enc('asha-edit')));
    drive.intercept.push((_u, m, p) => (m === 'GET' && p.endsWith('/revisions') ? drive.err(500, 'backendError', 'Backend Error') : undefined));
    const out = await saveBack(ravi, lr, new Blob(['ravi-edit']), { verifyDelays: NO_WAIT });
    expect(out.verified).toBe(false);
    expect(out.pending?.reason).toMatch(/didn't answer the check/);
  });

  it('a pin that fails leaves the save unverified, with the other save named', async () => {
    const { drive, f, ravi } = twoEditors();
    const lr = linkFromMeta(await ravi.meta(f.id), 'wbR');
    drive.beforeUpload.set('Ravi', () => drive.write(f, 'Asha', enc('asha-edit')));
    drive.intercept.push((_u, m, p) => (m === 'PATCH' && /\/revisions\/[^/]+$/.test(p) ? drive.err(500, 'backendError', 'Backend Error') : undefined));
    const out = await saveBack(ravi, lr, new Blob(['ravi-edit']), { verifyDelays: NO_WAIT });
    expect(out.verified).toBe(false);
    expect(out.pinFailed).toBe(true);
    expect(out.pending?.overlap?.who).toBe('Asha');
  });

  it('a save with nobody in between, and a current list, is verified', async () => {
    const { f, asha } = twoEditors();
    const out = await saveBack(asha, linkFromMeta(await asha.meta(f.id), 'wbA'), new Blob(['A']), { verifyDelays: NO_WAIT });
    expect(out).toMatchObject({ verified: true });
    expect(out.pending).toBeUndefined();
  });
});

// ── through the app, two accounts ───────────────────────────────────────────

let drive = createFakeDrive();
const storage = new Map<string, string>();
async function person(name: string) {
  vi.resetModules();
  vi.doMock('../auth', () => {
    class GoogleAuthError extends Error { constructor(public kind: string) { super(kind); } }
    return { GoogleAuthError, googleAuth: { token: () => `tok-${name}`, hasToken: () => true, drop() {}, savedAccount: () => null, rememberAccount() {}, canRenewQuietly: () => false, connect: async () => undefined, revoke: async () => undefined, renew: async () => false } };
  });
  const sync = await import('../sync');
  sync.VERIFY_DELAYS_MS.splice(0, sync.VERIFY_DELAYS_MS.length, 0, 0, 0);
  const store = await import('../../../store/store');
  const d = await import('../../../store/drive');
  const persist = await import('../../../io/persist');
  return { name, store, d, persist };
}
type Person = Awaited<ReturnType<typeof person>>;
const edit = (wb: Workbook, cells: { r: number; c: number; v: string | number | null }[]): Workbook => ({ ...wb, sheets: [setCells(wb.sheets[0], cells), ...wb.sheets.slice(1)] });
const type = (p: Person, cells: { r: number; c: number; v: string | number | null }[]) => p.store.useStore.getState().commit('edit', wb => edit(wb, cells));

async function setup() {
  drive = createFakeDrive();
  const asha = await person('Asha');
  const start = edit(createWorkbook('Budget'), [{ r: 0, c: 0, v: 'Region' }, { r: 0, c: 1, v: 'Sales' }, { r: 1, c: 0, v: 'North' }, { r: 1, c: 1, v: 100 }, { r: 2, c: 0, v: 'South' }, { r: 2, c: 1, v: 200 }]);
  const bytes = new Uint8Array(await (await asha.persist.workbookToBlob(start)).arrayBuffer());
  const f = drive.addFile('Budget.meebi', bytes, 'Asha');
  f.roles.Ravi = 'writer';
  const ravi = await person('Ravi');
  for (const p of [asha, ravi]) await join(p, bytes, f.id);
  return { asha, ravi, f, bytes };
}
async function join(p: Person, bytes: Uint8Array, fileId: string) {
  const { wb } = await p.persist.workbookFromFile(new Blob([bytes.slice()]));
  p.store.useStore.getState().openWorkbook(wb);
  p.d.useDrive.setState({ liveSync: false, account: { email: `${p.name.toLowerCase()}@example.com`, name: p.name } });
  const { createDriveApi: mk } = await import('../driveApi');
  p.d.adoptDriveFile(await mk(() => `tok-${p.name}`).meta(fileId));
}
/** what the status chip would say (the same order of checks as DrivePanel) */
const chip = (p: Person) => {
  const d = p.d.useDrive.getState();
  if (d.busy === 'saving') return 'Syncing to Drive…';
  if (d.conflict) return 'Changed on Drive';
  if (p.d.hasUnsyncedEdits()) return 'Saved on this device';
  if (d.link && d.verifying.some(x => x.fileId === d.link!.fileId)) return 'Checking Drive save…';
  return 'Saved to Drive';
};

describe('two accounts saving at the same moment, through the app (QA P1)', { timeout: 20_000 }, () => {
  beforeEach(() => {
    storage.clear();
    vi.stubGlobal('localStorage', { getItem: (k: string) => storage.get(k) ?? null, setItem: (k: string, v: string) => void storage.set(k, v), removeItem: (k: string) => void storage.delete(k) });
    vi.stubGlobal('fetch', (input: string, init: RequestInit = {}) => {
      const tok = (init.headers as Record<string, string> | undefined)?.Authorization?.replace('Bearer tok-', '') ?? 'anon';
      return drive.fetchFor(tok)(String(input), init);
    });
  });
  afterEach(() => { vi.unstubAllGlobals(); });

  it('stale list: neither save says "Saved to Drive" until the overlap is found, pinned and kept', async () => {
    const { asha, ravi, f } = await setup();
    const file = drive.files.get(f.id)!;
    type(asha, [{ r: 1, c: 1, v: 111 }]);
    type(ravi, [{ r: 2, c: 1, v: 222 }]);
    // the list lags: no new version shows while the saves run
    drive.intercept.push((_u, m, p) => { if (m === 'GET' && p.endsWith('/revisions')) for (const r of file.revisions.slice(1)) drive.hiddenRevisions.add(r.id); return undefined; });
    // both start from the same version; both pre-upload checks see it (Asha's upload lands after
    // Ravi's check and before Ravi's upload), so both uploads go through
    await asha.d.saveToDrive({ quiet: true });
    const ashaRevs = file.revisions.splice(1);
    drive.beforeUpload.set('Ravi', () => { file.revisions.push(...ashaRevs); });
    await ravi.d.saveToDrive({ quiet: true });
    expect(file.revisions).toHaveLength(3);
    // before the fix both were told "saved" and neither flagged anything
    for (const p of [asha, ravi]) {
      expect(p.d.useDrive.getState().verifying).toHaveLength(1);
      expect(p.d.useDrive.getState().verifying[0].reason).toBe(STALE_LIST);
      expect(chip(p)).toBe('Checking Drive save…');
    }
    // the list catches up: Asha's check is clear; Ravi's finds Asha's save, pins it and keeps it
    drive.intercept.splice(0);
    drive.hiddenRevisions.clear();
    for (const p of [asha, ravi]) { await p.d.verifyPendingSaves(); expect(p.d.useDrive.getState().verifying).toEqual([]); expect(chip(p)).toBe('Saved to Drive'); }
    expect(ashaRevs[0].keepForever).toBe(true);
    const copy = [...drive.files.values()].find(x => x.id !== f.id)!;
    expect(copy.name).toMatch(/Asha's version/);
    const { wb } = await ravi.persist.workbookFromFile(new Blob([drive.head(copy).bytes.slice()]));
    expect(wb.sheets[0].rows[1][1]).toBe(111);
  });

  it('repeated API errors during both saves: neither is reported saved', async () => {
    const { asha, ravi, f } = await setup();
    const file = drive.files.get(f.id)!;
    type(asha, [{ r: 1, c: 1, v: 111 }]);
    type(ravi, [{ r: 2, c: 1, v: 222 }]);
    let down = true;
    drive.intercept.push((_u, m, p) => (down && m === 'GET' && p.endsWith('/revisions') ? drive.err(503, 'backendError', 'Backend Error') : undefined));
    await asha.d.saveToDrive({ quiet: true });
    const ashaRevs = file.revisions.splice(1);
    drive.beforeUpload.set('Ravi', () => { file.revisions.push(...ashaRevs); });
    await ravi.d.saveToDrive({ quiet: true });
    for (const p of [asha, ravi]) expect(chip(p)).toBe('Checking Drive save…');
    // still failing: still pending, never "saved"
    await ravi.d.verifyPendingSaves();
    expect(chip(ravi)).toBe('Checking Drive save…');
    down = false;
    for (const p of [asha, ravi]) { await p.d.verifyPendingSaves(); expect(chip(p)).toBe('Saved to Drive'); }
    expect(ashaRevs[0].keepForever).toBe(true);
    expect([...drive.files.values()].some(x => /Asha's version/.test(x.name))).toBe(true);
  });

  it('the exact race with a stale list: pending survives a reload, and recovery runs after it', async () => {
    const { asha, ravi, f, bytes } = await setup();
    const file = drive.files.get(f.id)!;
    type(asha, [{ r: 1, c: 1, v: 111 }]);
    type(ravi, [{ r: 2, c: 1, v: 222 }]);
    await asha.d.saveToDrive({ quiet: true });
    // Ravi's pre-upload check sees the starting version; Asha's save lands just before Ravi's upload
    const ashaRevs = file.revisions.splice(1);
    drive.beforeUpload.set('Ravi', () => { file.revisions.push(...ashaRevs); });
    drive.intercept.push((_u, m, p) => { if (m === 'GET' && p.endsWith('/revisions')) for (const r of file.revisions.slice(1)) drive.hiddenRevisions.add(r.id); return undefined; });
    await ravi.d.saveToDrive({ quiet: true });
    expect(chip(ravi)).toBe('Checking Drive save…');
    expect(JSON.parse(storage.get('meebi.drivePendingSaves')!)).toHaveLength(1);
    // Ravi reloads the page: a new copy of the app on the same device storage
    const again = await person('Ravi');
    expect(again.d.useDrive.getState().verifying).toHaveLength(1);
    drive.intercept.splice(0);
    drive.hiddenRevisions.clear();
    await join(again, bytes, f.id);
    await vi.waitFor(() => expect(again.d.useDrive.getState().verifying).toEqual([]), { timeout: 3000 });
    expect(ashaRevs[0].keepForever).toBe(true);
    const copy = [...drive.files.values()].find(x => x.id !== f.id)!;
    expect(copy.name).toMatch(/Asha's version/);
    const { wb } = await again.persist.workbookFromFile(new Blob([drive.head(copy).bytes.slice()]));
    expect(wb.sheets[0].rows[1][1]).toBe(111);
  });

  it('pin or download failure: stays "Checking Drive save…" until both work', async () => {
    const { asha, ravi, f } = await setup();
    const file = drive.files.get(f.id)!;
    type(asha, [{ r: 1, c: 1, v: 111 }]);
    type(ravi, [{ r: 2, c: 1, v: 222 }]);
    await asha.d.saveToDrive({ quiet: true });
    const ashaRevs = file.revisions.splice(1);
    drive.beforeUpload.set('Ravi', () => { file.revisions.push(...ashaRevs); });
    let pinDown = true, downloadDown = true;
    drive.intercept.push((_u, m, p, q) => {
      if (pinDown && m === 'PATCH' && /\/revisions\/[^/]+$/.test(p)) return drive.err(500, 'backendError', 'Backend Error');
      if (downloadDown && m === 'GET' && /\/revisions\/[^/]+$/.test(p) && q.includes('alt=media')) return drive.err(500, 'backendError', 'Backend Error');
      return undefined;
    });
    await ravi.d.saveToDrive({ quiet: true });
    expect(ashaRevs[0].keepForever).toBe(false);
    expect(chip(ravi)).toBe('Checking Drive save…');
    pinDown = false;
    await ravi.d.verifyPendingSaves();
    // pinned now, but their version could not be downloaded: still not "saved"
    expect(ashaRevs[0].keepForever).toBe(true);
    expect(ravi.d.useDrive.getState().verifying[0]?.reason).toMatch(/couldn't be downloaded/);
    expect(chip(ravi)).toBe('Checking Drive save…');
    downloadDown = false;
    await ravi.d.verifyPendingSaves();
    expect(ravi.d.useDrive.getState().verifying).toEqual([]);
    expect(chip(ravi)).toBe('Saved to Drive');
    expect([...drive.files.values()].some(x => /Asha's version/.test(x.name))).toBe(true);
  });
});
