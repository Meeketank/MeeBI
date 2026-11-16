// QA release blocker (P1, recovery): when autosave fails (the device is out of space) the last saved
// version stays intact, the edits are reported as unsaved until a save succeeds, and a backup
// restores what was saved. Backup failures say what to do.

import 'fake-indexeddb/auto';
import { describe, it, expect } from 'vitest';
import { useStore, hasUnsavedWork } from '../../store/store';
import { loadLocal, forgetLocal } from '../persist';
import { buildBackup, restoreBackup } from '../backup';
import { backupErrorMessage } from '../autoBackup';
import { createWorkbook, setCells } from '../../engine/workbook';

const wait = (ms: number) => new Promise(r => setTimeout(r, ms));

describe('autosave on a full device', () => {
  it('keeps the last saved version, reports unsaved edits, and saves once space is back', async () => {
    const st = useStore.getState();
    const wb = createWorkbook('Ledger');
    st.openWorkbook({ ...wb, sheets: [setCells(wb.sheets[0], [{ r: 0, c: 0, v: 'saved' }])] });
    await st.flushSave().catch(() => undefined);
    useStore.getState().commit('edit', w => ({ ...w, sheets: [setCells(w.sheets[0], [{ r: 0, c: 1, v: 1 }])] }));
    await wait(900);
    const id = useStore.getState().wb.id;
    expect((await loadLocal(id))?.sheets[0].rows[0][0]).toBe('saved');

    // the disk fills up
    const proto = IDBObjectStore.prototype as unknown as { put: (...a: unknown[]) => unknown };
    const realPut = proto.put;
    proto.put = function () { throw new DOMException('The quota has been exceeded.', 'QuotaExceededError'); };
    try {
      useStore.getState().commit('edit', w => ({ ...w, sheets: [setCells(w.sheets[0], [{ r: 0, c: 0, v: 'unsaved edit' }])] }));
      await wait(1200);
      expect(useStore.getState().saveError).toMatch(/out of space/);
      expect(hasUnsavedWork()).toBe(true);
      expect(useStore.getState().toasts.some(t => /Autosave couldn't save your latest changes/.test(t.msg) && t.action?.label === 'Save a copy')).toBe(true);
      await expect(useStore.getState().flushSave()).rejects.toThrow(/couldn't be saved on this device/);
      // what was saved before is still there, whole
      const kept = await loadLocal(id);
      expect(kept?.sheets[0].rows[0][0]).toBe('saved');
      expect(kept?.sheets[0].rows[0][1]).toBe(1);
    } finally { proto.put = realPut; }

    // space is back: the owed save goes through and the warning clears
    await useStore.getState().flushSave();
    expect(useStore.getState().saveError).toBeUndefined();
    expect(hasUnsavedWork()).toBe(false);
    expect((await loadLocal(id))?.sheets[0].rows[0][0]).toBe('unsaved edit');
  });
});

describe('backup and restore', () => {
  it('restores a workbook removed from this device', async () => {
    const id = useStore.getState().wb.id;
    await useStore.getState().flushSave().catch(() => undefined);
    const { bytes, count } = await buildBackup();
    expect(count).toBeGreaterThan(0);
    useStore.getState().closeWorkbook();
    await wait(50);
    await forgetLocal(id);
    expect(await loadLocal(id)).toBeNull();
    const r = await restoreBackup(bytes);
    expect(r.failed).toEqual([]);
    expect((await loadLocal(id))?.sheets[0].rows[0][0]).toBe('unsaved edit');
  });

  it('says what to do when the backup folder is full, gone, blocked or busy', () => {
    expect(backupErrorMessage(new DOMException('x', 'QuotaExceededError'))).toMatch(/full/);
    expect(backupErrorMessage(new Error('ENOSPC: no space left on device'))).toMatch(/full/);
    expect(backupErrorMessage(new DOMException('x', 'NotFoundError'))).toMatch(/no longer there/);
    expect(backupErrorMessage(new DOMException('x', 'NotAllowedError'))).toMatch(/not allowed/);
    expect(backupErrorMessage(new Error('EBUSY: resource busy or locked'))).toMatch(/open in another program/);
  });
});
