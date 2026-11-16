// QA release blocker (P1, Drive save safety): two editors saved from the same version, both were
// told it worked, and the second upload replaced the first. These tests reproduce that race on a
// simulated Drive and check that the second save now finds the first one, pins it, and that
// view-only or removed people can't write.

import { describe, it, expect } from 'vitest';
import { createDriveApi } from '../driveApi';
import { saveBack, linkFromMeta, findOverlap, DriveConflictError, theirCopyName } from '../sync';
import { createFakeDrive } from './fakeDrive';
import { mergeWorkbooks, type MergeConflict } from '../merge';
import { createWorkbook, setCells, insertOrDelete } from '../../../engine/workbook';
import type { Workbook } from '../../../engine/types';

const enc = (s: string) => new TextEncoder().encode(s);

function twoEditors() {
  const drive = createFakeDrive();
  const f = drive.addFile('Budget.meebi', enc('v1'), 'Asha');
  f.roles.Ravi = 'writer';
  const asha = createDriveApi(() => 'tA', drive.fetchFor('Asha'));
  const ravi = createDriveApi(() => 'tR', drive.fetchFor('Ravi'));
  return { drive, f, asha, ravi };
}

describe('two saves from the same version (the race QA reproduced)', () => {
  it('both pass the check, but the second save now reports the first one and pins it', async () => {
    const { drive, f, asha, ravi } = twoEditors();
    const la = linkFromMeta(await asha.meta(f.id), 'wbA');
    const lr = linkFromMeta(await ravi.meta(f.id), 'wbR');
    expect(la.headRevisionId).toBe(lr.headRevisionId);
    // Asha's save lands between Ravi's check and Ravi's upload
    drive.beforeUpload.set('Ravi', () => drive.write(f, 'Asha', enc('asha-edit')));
    const out = await saveBack(ravi, lr, new Blob(['ravi-edit']));
    expect(out.overlap).toBeDefined();
    expect(out.overlap!.who).toBe('Asha');
    const ashaRev = f.revisions.find(r => new TextDecoder().decode(r.bytes) === 'asha-edit')!;
    expect(out.overlap!.revisionId).toBe(ashaRev.id);
    // Asha's version is pinned, so Drive never prunes it, and it can still be downloaded
    expect(ashaRev.keepForever).toBe(true);
    expect(await (await ravi.downloadRevision(f.id, ashaRev.id)).text()).toBe('asha-edit');
    void la;
  });

  it('runs both saves truly at once: exactly one of them is told another save overlapped', async () => {
    const { f, asha, ravi } = twoEditors();
    const la = linkFromMeta(await asha.meta(f.id), 'wbA');
    const lr = linkFromMeta(await ravi.meta(f.id), 'wbR');
    const [a, r] = await Promise.all([saveBack(asha, la, new Blob(['A'])), saveBack(ravi, lr, new Blob(['R']))]);
    const told = [a, r].filter(x => x.overlap);
    expect(told).toHaveLength(1);
    // whichever went first is pinned and readable
    const first = f.revisions.find(x => x.id === told[0].overlap!.revisionId)!;
    expect(first.keepForever).toBe(true);
    expect(['A', 'R']).toContain(new TextDecoder().decode(first.bytes));
  });

  it('a save with nobody in between reports no overlap', async () => {
    const { f, asha } = twoEditors();
    const la = linkFromMeta(await asha.meta(f.id), 'wbA');
    const out = await saveBack(asha, la, new Blob(['A']));
    expect(out.overlap).toBeUndefined();
    expect(f.revisions.every(r => !r.keepForever)).toBe(true);
  });

  it('a save made after someone else saved is still stopped before upload', async () => {
    const { drive, f, asha, ravi } = twoEditors();
    const lr = linkFromMeta(await ravi.meta(f.id), 'wbR');
    drive.write(f, 'Asha', enc('asha-edit'));
    await expect(saveBack(ravi, lr, new Blob(['R']))).rejects.toBeInstanceOf(DriveConflictError);
    expect(f.revisions).toHaveLength(2);
    void asha;
  });

  it('"keep mine" pins the version it replaces', async () => {
    const { drive, f, ravi } = twoEditors();
    const lr = linkFromMeta(await ravi.meta(f.id), 'wbR');
    drive.write(f, 'Asha', enc('asha-edit'));
    const replaced = drive.head(f).id;
    await saveBack(ravi, lr, new Blob(['R']), { force: true });
    expect(f.revisions.find(r => r.id === replaced)!.keepForever).toBe(true);
  });

  it('several saves in between: all are pinned, the newest is reported', async () => {
    const { drive, f, ravi } = twoEditors();
    const lr = linkFromMeta(await ravi.meta(f.id), 'wbR');
    drive.beforeUpload.set('Ravi', () => { drive.write(f, 'Asha', enc('a1')); drive.write(f, 'Asha', enc('a2')); });
    const out = await saveBack(ravi, lr, new Blob(['R']));
    const [, a1, a2] = f.revisions;
    expect(a1.keepForever && a2.keepForever).toBe(true);
    expect(out.overlap!.revisionId).toBe(a2.id);
    expect(await findOverlap(ravi, f.id, a2.id, drive.head(f).id)).toBeUndefined();
  });
});

describe('who may write', () => {
  it('a view-only person is refused before anything is uploaded', async () => {
    const { f, ravi, drive } = twoEditors();
    f.roles.Ravi = 'reader';
    const lr = { ...linkFromMeta(await ravi.meta(f.id), 'wbR'), canEdit: true };
    await expect(saveBack(ravi, lr, new Blob(['R']))).rejects.toMatchObject({ reason: 'viewOnly' });
    expect(f.revisions).toHaveLength(1);
    expect(drive.log.some(c => c.user === 'Ravi' && c.method === 'PATCH')).toBe(false);
  });

  it('access taken away between the check and the upload: Drive refuses and nothing is written', async () => {
    const { f, ravi, drive } = twoEditors();
    const lr = linkFromMeta(await ravi.meta(f.id), 'wbR');
    drive.beforeUpload.set('Asha', () => undefined);
    const orig = drive.fetchFor('Ravi');
    let n = 0;
    const api = createDriveApi(() => 't', async (u, i) => { if ((i?.method ?? 'GET') === 'PATCH' && ++n === 1) f.roles.Ravi = 'reader'; return orig(u, i); });
    await expect(saveBack(api, lr, new Blob(['R']))).rejects.toMatchObject({ kind: 'forbidden' });
    expect(f.revisions).toHaveLength(1);
  });

  it('a removed person can no longer read or write the file', async () => {
    const { f, ravi } = twoEditors();
    const lr = linkFromMeta(await ravi.meta(f.id), 'wbR');
    f.roles.Ravi = 'none';
    await expect(saveBack(ravi, lr, new Blob(['R']))).rejects.toMatchObject({ kind: 'not_found' });
    expect(f.revisions).toHaveLength(1);
  });
});

describe('names for kept versions', () => {
  it('names the other person\'s copy after them', () => {
    const at = new Date(2026, 10, 16, 14, 5);
    expect(theirCopyName('Budget.meebi', 'Asha Rao', at)).toBe("Budget (Asha's version 16 Nov 14.05).meebi");
    expect(theirCopyName('Budget.meebi', 'you, in another window or device', at)).toBe('Budget (other version 16 Nov 14.05).meebi');
  });
});

describe('cells both people changed are reported, not dropped silently', () => {
  const edit = (wb: Workbook, cells: { r: number; c: number; v: string | number }[]): Workbook => ({ ...wb, sheets: [setCells(wb.sheets[0], cells), ...wb.sheets.slice(1)] });
  const base = edit(createWorkbook('Shared'), [{ r: 0, c: 0, v: 'A' }, { r: 1, c: 0, v: 'B' }, { r: 2, c: 0, v: 'C' }]);
  const copy = () => JSON.parse(JSON.stringify(base)) as Workbook;

  it('both typing into the same new column: the other value stays in its column and the clash is listed', () => {
    const out: MergeConflict[] = [];
    const m = mergeWorkbooks(base, edit(base, [{ r: 1, c: 1, v: 1 }]), edit(copy(), [{ r: 1, c: 1, v: 2 }, { r: 2, c: 1, v: 3 }]), out);
    expect(m.sheets[0].rows[2][1]).toBe(3);
    expect(m.sheets[0].rows[1][2] ?? null).toBe(null);
    expect(out).toEqual([expect.objectContaining({ cell: 'B2', mine: 1, theirs: 2 })]);
  });
  it('same cell, different values: listed', () => {
    const out: MergeConflict[] = [];
    mergeWorkbooks(base, edit(base, [{ r: 1, c: 0, v: 1 }]), edit(copy(), [{ r: 1, c: 0, v: 2 }]), out);
    expect(out).toEqual([expect.objectContaining({ cell: 'A2', mine: 1, theirs: 2, kind: 'both-changed' })]);
  });
  it('same cell, same value, or different cells: nothing listed', () => {
    const out: MergeConflict[] = [];
    mergeWorkbooks(base, edit(base, [{ r: 1, c: 1, v: 1 }]), edit(copy(), [{ r: 1, c: 1, v: 1 }, { r: 2, c: 2, v: 9 }]), out);
    expect(out).toEqual([]);
  });
  it('an edit to a row the other person deleted: listed', () => {
    const out: MergeConflict[] = [];
    const theirs = insertOrDelete(copy(), base.sheets[0].id, 'row', 1, -1);
    mergeWorkbooks(base, edit(base, [{ r: 1, c: 1, v: 5 }]), theirs, out);
    expect(out.some(c => c.kind === 'deleted-there')).toBe(true);
  });
  it('a column inserted there and a cell edited here: merged, no conflict', () => {
    const out: MergeConflict[] = [];
    const theirs = insertOrDelete(copy(), base.sheets[0].id, 'col', 0, 1);
    const m = mergeWorkbooks(base, edit(base, [{ r: 2, c: 1, v: 7 }]), theirs, out);
    expect(out).toEqual([]);
    expect(m.sheets[0].rows[2][2]).toBe(7);
    expect(m.sheets[0].rows[2][1]).toBe('C');
  });
});
