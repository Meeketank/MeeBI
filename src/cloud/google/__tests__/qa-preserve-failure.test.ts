// QA launch blocker: when both pinning a version and saving it as a copy fail, MeeBI must not
// say "nothing is lost", and "Keep mine" must not overwrite the Drive file.
import { describe, it, expect } from 'vitest';
import { createDriveApi } from '../driveApi';
import { saveBack, linkFromMeta, DrivePreserveError } from '../sync';
import { createFakeDrive } from './fakeDrive';

const enc = (s: string) => new TextEncoder().encode(s);
const dec = (b: Uint8Array) => new TextDecoder().decode(b);

describe('Keep mine when the replaced version cannot be preserved', () => {
  function setup() {
    const drive = createFakeDrive();
    const f = drive.addFile('Budget.meebi', enc('v1'), 'Asha'); f.roles.Ravi = 'writer';
    const ravi = createDriveApi(() => 'r', drive.fetchFor('Ravi'));
    return { drive, f, ravi };
  }
  it('pin and copy both fail: nothing is uploaded', async () => {
    const { drive, f, ravi } = setup();
    const link = linkFromMeta(await ravi.meta(f.id), 'R');
    drive.write(f, 'Asha', enc('asha-edit'));
    drive.intercept.push((_u, m, p) => {
      if (m === 'PATCH' && /\/revisions\/[^/]+$/.test(p)) return drive.err(500, 'backendError', 'x');
      if (m === 'POST' && p === '/upload/drive/v3/files') return drive.err(500, 'backendError', 'x');
      return undefined;
    });
    await expect(saveBack(ravi, link, new Blob(['ravi-edit']), { force: true })).rejects.toBeInstanceOf(DrivePreserveError);
    expect(dec(drive.head(f).bytes)).toBe('asha-edit');
  });
  it('pin fails but the copy works: overwrites, and says the copy is where it is kept', async () => {
    const { drive, f, ravi } = setup();
    const link = linkFromMeta(await ravi.meta(f.id), 'R');
    drive.write(f, 'Asha', enc('asha-edit'));
    drive.intercept.push((_u, m, p) => (m === 'PATCH' && /\/revisions\/[^/]+$/.test(p) ? drive.err(500, 'backendError', 'x') : undefined));
    const out = await saveBack(ravi, link, new Blob(['ravi-edit']), { force: true, verifyDelays: [0] });
    expect(out.replaced?.pinned).toBe(false);
    expect(out.replaced?.copy?.name).toMatch(/version/);
    expect(dec(drive.head(f).bytes)).toBe('ravi-edit');
  });
  it('pin works: overwrites and reports pinned', async () => {
    const { drive, f, ravi } = setup();
    const link = linkFromMeta(await ravi.meta(f.id), 'R');
    drive.write(f, 'Asha', enc('asha-edit'));
    const out = await saveBack(ravi, link, new Blob(['ravi-edit']), { force: true, verifyDelays: [0] });
    expect(out.replaced?.pinned).toBe(true);
  });
});
