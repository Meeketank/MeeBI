// QA repro: two editors save from the same revision; the second upload lands after the first.
import { it, expect } from 'vitest';
import { createDriveApi } from '../driveApi';
import { saveBack, linkFromMeta } from '../sync';
import { createFakeDrive } from './fakeDrive';
it('QA repro: second save silently replaces the first', async () => {
  const drive = createFakeDrive();
  const f = drive.addFile('Budget.meebi', new TextEncoder().encode('v1'), 'Asha'); f.roles.Ravi = 'writer';
  const asha = createDriveApi(() => 'a', drive.fetchFor('Asha')), ravi = createDriveApi(() => 'r', drive.fetchFor('Ravi'));
  const la = linkFromMeta(await asha.meta(f.id), 'A'), lr = linkFromMeta(await ravi.meta(f.id), 'R');
  drive.beforeUpload.set('Ravi', () => drive.write(f, 'Asha', new TextEncoder().encode('asha-edit')));
  const out = await saveBack(ravi, lr, new Blob(['ravi-edit']));
  const ashaRev = f.revisions.find(r => new TextDecoder().decode(r.bytes) === 'asha-edit')!;
  const head = new TextDecoder().decode(drive.head(f).bytes);
  const told = (out as { overlap?: unknown }).overlap !== undefined;
  console.log(`RESULT head=${head} ravi_told_of_overlap=${told} asha_version_pinned=${ashaRev.keepForever}`);
  void la;
  expect(told).toBe(true);
  expect(ashaRev.keepForever).toBe(true);
});
