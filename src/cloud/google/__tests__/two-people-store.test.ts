// The two-person Drive scenarios QA asked for, run end to end through the app's own Drive code
// (store/drive.ts: save, live-sync merge, overlap recovery) against a simulated Drive. Each person
// is a separate copy of the app (its own store and Drive state); the real two-Google-account run
// on the release candidate is still to be recorded by hand (docs/release/drive-two-account-test.md).

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { createFakeDrive } from './fakeDrive';
import { createWorkbook, setCells } from '../../../engine/workbook';
import type { Workbook } from '../../../engine/types';

let drive = createFakeDrive();
vi.stubGlobal('fetch', (input: string, init: RequestInit = {}) => {
  const tok = (init.headers as Record<string, string> | undefined)?.Authorization?.replace('Bearer tok-', '') ?? 'anon';
  return drive.fetchFor(tok)(String(input), init);
});

async function person(name: string) {
  vi.resetModules();
  vi.doMock('../auth', () => {
    class GoogleAuthError extends Error { constructor(public kind: string) { super(kind); } }
    return {
      GoogleAuthError,
      googleAuth: { token: () => `tok-${name}`, hasToken: () => true, drop() {}, savedAccount: () => null, rememberAccount() {}, canRenewQuietly: () => false, connect: async () => undefined, revoke: async () => undefined, renew: async () => false },
    };
  });
  const store = await import('../../../store/store');
  const d = await import('../../../store/drive');
  const persist = await import('../../../io/persist');
  return { name, store, d, persist };
}
type Person = Awaited<ReturnType<typeof person>>;

const edit = (wb: Workbook, cells: { r: number; c: number; v: string | number | null }[]): Workbook => ({ ...wb, sheets: [setCells(wb.sheets[0], cells), ...wb.sheets.slice(1)] });
const cell = (p: Person, r: number, c: number) => p.store.useStore.getState().wb.sheets[0].rows[r]?.[c] ?? null;
const type = (p: Person, cells: { r: number; c: number; v: string | number | null }[]) => p.store.useStore.getState().commit('edit', wb => edit(wb, cells));

async function fileOnDrive(p: Person, fileId: string) {
  const f = drive.files.get(fileId)!;
  const { wb } = await p.persist.workbookFromFile(new Blob([drive.head(f).bytes.slice()]));
  return wb.sheets[0].rows;
}

async function setup() {
  drive = createFakeDrive();
  const asha = await person('Asha');
  const start = edit(createWorkbook('Budget'), [{ r: 0, c: 0, v: 'Region' }, { r: 0, c: 1, v: 'Sales' }, { r: 1, c: 0, v: 'North' }, { r: 1, c: 1, v: 100 }, { r: 2, c: 0, v: 'South' }, { r: 2, c: 1, v: 200 }]);
  const bytes = new Uint8Array(await (await asha.persist.workbookToBlob(start)).arrayBuffer());
  const f = drive.addFile('Budget.meebi', bytes, 'Asha');
  f.roles.Ravi = 'writer';
  const ravi = await person('Ravi');
  for (const p of [asha, ravi]) {
    const { wb } = await p.persist.workbookFromFile(new Blob([bytes]));
    p.store.useStore.getState().openWorkbook(wb);
    p.d.useDrive.setState({ liveSync: false, account: { email: `${p.name.toLowerCase()}@example.com`, name: p.name } });
    const { createDriveApi } = await import('../driveApi');
    p.d.adoptDriveFile(await createDriveApi(() => `tok-${p.name}`).meta(f.id));
  }
  return { asha, ravi, f };
}

describe('two people on one Drive workbook, through the app', { timeout: 20_000 }, () => {
  beforeEach(() => { vi.useRealTimers(); });

  it('simultaneous saves to different cells: both edits end up on Drive', async () => {
    const { asha, ravi, f } = await setup();
    for (const p of [asha, ravi]) p.d.useDrive.setState({ liveSync: true });
    type(asha, [{ r: 1, c: 1, v: 111 }]);
    type(ravi, [{ r: 2, c: 1, v: 222 }]);
    const pA = asha.d.saveToDrive({ quiet: true });
    const pR = ravi.d.saveToDrive({ quiet: true });
    await Promise.all([pA, pR]);
    await vi.waitFor(async () => { const rows = await fileOnDrive(asha, f.id); expect(rows[1][1]).toBe(111); expect(rows[2][1]).toBe(222); }, { timeout: 3000 });
  });

  it('the exact QA race (second upload after the first, both from the same version): the first edit is merged back', async () => {
    const { asha, ravi, f } = await setup();
    type(asha, [{ r: 1, c: 1, v: 111 }]);
    type(ravi, [{ r: 2, c: 1, v: 222 }]);
    await asha.d.saveToDrive({ quiet: true });
    // Ravi's pre-upload check sees the version both started from; Asha's save lands just before
    // Ravi's upload. Before the fix Ravi was told "saved" and Asha's 111 was gone from Drive.
    const file = drive.files.get(f.id)!;
    const ashaRevs = file.revisions.splice(1);
    drive.beforeUpload.set('Ravi', () => { file.revisions.push(...ashaRevs); });
    await ravi.d.saveToDrive({ quiet: true });
    await vi.waitFor(async () => { const rows = await fileOnDrive(ravi, f.id); expect(rows[1][1]).toBe(111); expect(rows[2][1]).toBe(222); }, { timeout: 3000 });
    // Asha's version is pinned in Drive's history
    expect(ashaRevs[0].keepForever).toBe(true);
    expect(ravi.d.useDrive.getState().link!.headRevisionId).toBe(drive.head(file).id);
    // and Ravi's screen shows both
    expect(cell(ravi, 1, 1)).toBe(111);
  });

  it('same cell changed by both at the same moment: one value wins and the other is kept as its own Drive file', async () => {
    const { asha, ravi, f } = await setup();
    type(asha, [{ r: 1, c: 1, v: 111 }]);
    type(ravi, [{ r: 1, c: 1, v: 999 }]);
    await asha.d.saveToDrive({ quiet: true });
    const file = drive.files.get(f.id)!;
    const ashaRevs = file.revisions.splice(1);
    drive.beforeUpload.set('Ravi', () => { file.revisions.push(...ashaRevs); });
    await ravi.d.saveToDrive({ quiet: true });
    await new Promise(r => setTimeout(r, 100));
    const kept = ravi.d.useDrive.getState().kept!;
    expect(kept).toBeDefined();
    expect(kept.cells).toContain(`${ravi.store.useStore.getState().wb.sheets[0].name}!B2`);
    // Asha's 111 is in a separate file in Drive, and pinned in the original's history
    const copy = [...drive.files.values()].find(x => x.id !== f.id)!;
    expect(copy.name).toMatch(/Asha's version/);
    const { wb } = await ravi.persist.workbookFromFile(new Blob([drive.head(copy).bytes.slice()]));
    expect(wb.sheets[0].rows[1][1]).toBe(111);
    expect(ashaRevs[0].keepForever).toBe(true);
  });

  it('live sync: a row inserted by one and a cell edited by the other both survive', async () => {
    const { asha, ravi, f } = await setup();
    ravi.d.useDrive.setState({ liveSync: true });
    asha.store.useStore.getState().commit('insert', wb => ({ ...wb, sheets: [{ ...wb.sheets[0], rows: [wb.sheets[0].rows[0], ['East', 50], ...wb.sheets[0].rows.slice(1)] }] }));
    await asha.d.saveToDrive({ quiet: true });
    type(ravi, [{ r: 2, c: 1, v: 222 }]);
    // Ravi's save sees Asha's change first, merges it in, and saves again
    await ravi.d.saveToDrive({ quiet: true });
    await vi.waitFor(async () => {
      const rows = await fileOnDrive(ravi, f.id);
      expect(rows[1]).toEqual(['East', 50]);
      expect(rows[3][0]).toBe('South');
      expect(rows[3][1]).toBe(222);
    }, { timeout: 3000 });
  });

  it('view-only: nothing is written, and the person is told', async () => {
    const { ravi, f } = await setup();
    f.roles.Ravi = 'reader';
    type(ravi, [{ r: 1, c: 1, v: 5 }]);
    const ok = await ravi.d.saveToDrive({ quiet: true });
    expect(ok).toBe(false);
    expect(f.revisions).toHaveLength(1);
    expect(drive.log.filter(c => c.user === 'Ravi' && c.method === 'PATCH')).toHaveLength(0);
  });

  it('offline then back: edits stay on this device, and go up once Drive answers', async () => {
    const { ravi, f } = await setup();
    type(ravi, [{ r: 1, c: 1, v: 7 }]);
    const real = drive.fetchFor;
    drive.fetchFor = () => async () => { throw new TypeError('Failed to fetch'); };
    expect(await ravi.d.saveToDrive({ quiet: true })).toBe(false);
    expect(ravi.d.useDrive.getState().reconnecting).toBe(true);
    expect(ravi.d.hasUnsyncedEdits()).toBe(true);
    drive.fetchFor = real;
    expect(await ravi.d.saveToDrive({ quiet: true })).toBe(true);
    expect((await fileOnDrive(ravi, f.id))[1][1]).toBe(7);
    expect(ravi.d.hasUnsyncedEdits()).toBe(false);
  });
});
