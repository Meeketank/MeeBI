import { describe, it, expect, vi } from 'vitest';
import { pickWorkbook, checkPicked, PickerError, type PickerNs } from '../picker';
import { MEEBI_MIME } from '../config';

function fakePicker(respond: (cb: (d: { action: string; docs?: { id: string; name: string; mimeType?: string }[] }) => void) => void) {
  const calls: Record<string, unknown[]> = {};
  const note = (k: string, v: unknown) => { (calls[k] ??= []).push(v); };
  class View {
    setMimeTypes(m: string) { note('mime', m); return this; }
    setIncludeFolders() { return this; }
    setSelectFolderEnabled() { return this; }
    setFileIds(id: string) { note('fileIds', id); return this; }
    setOwnedByMe(b: boolean) { note('ownedByMe', b); return this; }
  }
  class Builder {
    cb?: (d: never) => void;
    setOAuthToken(t: string) { note('token', t); return this; }
    setAppId(id: string) { note('appId', id); return this; }
    setDeveloperKey(k: string) { note('key', k); return this; }
    addView() { note('view', 1); return this; }
    setTitle() { return this; }
    setOrigin(o: string) { note('origin', o); return this; }
    setCallback(cb: (d: never) => void) { this.cb = cb; return this; }
    build() { const cb = this.cb!; return { setVisible: () => respond(cb as never), dispose: vi.fn() }; }
  }
  const ns: PickerNs = { DocsView: View as never, PickerBuilder: Builder as never, ViewId: { DOCS: 'docs' }, Action: { PICKED: 'picked', CANCEL: 'cancel' } };
  return { ns, calls };
}

const deps = (ns: PickerNs, cfg: { appId?: string; apiKey?: string } | null = { appId: '123', apiKey: 'key' }) => ({ load: async () => ns, config: () => cfg, origin: () => 'https://meebi.meeket.in' });

describe('Drive Picker', () => {
  it('opens with the token and project number, and returns the chosen workbook', async () => {
    const f = fakePicker(cb => cb({ action: 'picked', docs: [{ id: 'f1', name: 'Budget.meebi', mimeType: 'application/octet-stream' }] }));
    const picked = await pickWorkbook('tok', {}, deps(f.ns));
    expect(picked).toEqual({ id: 'f1', name: 'Budget.meebi', mimeType: 'application/octet-stream' });
    expect(f.calls.token).toEqual(['tok']);
    expect(f.calls.appId).toEqual(['123']);
    expect(f.calls.key).toEqual(['key']);
    expect(String(f.calls.mime[0])).toContain(MEEBI_MIME);
    expect(String(f.calls.mime[0])).not.toContain('google-apps');
  });

  it('resolves null when the person cancels', async () => {
    const f = fakePicker(cb => cb({ action: 'cancel' }));
    expect(await pickWorkbook('tok', {}, deps(f.ns))).toBeNull();
  });

  it('works without an API key, and focuses one file for an invite', async () => {
    const f = fakePicker(cb => cb({ action: 'picked', docs: [{ id: 'abc', name: 'Shared.meebi' }] }));
    await pickWorkbook('tok', { fileId: 'abc' }, deps(f.ns, { appId: '9' }));
    expect(f.calls.key).toBeUndefined();
    expect(f.calls.fileIds).toEqual(['abc']);
  });

  it('turns away a Google Sheet or another file type', async () => {
    const f = fakePicker(cb => cb({ action: 'picked', docs: [{ id: 's', name: 'Sales', mimeType: 'application/vnd.google-apps.spreadsheet' }] }));
    await expect(pickWorkbook('tok', {}, deps(f.ns))).rejects.toBeInstanceOf(PickerError);
    expect(() => checkPicked({ id: 'p', name: 'photo.png', mimeType: 'image/png' })).toThrow(/not a MeeBI workbook/);
    expect(checkPicked({ id: 'm', name: 'no-extension', mimeType: MEEBI_MIME }).id).toBe('m');
  });

  it('passes on a chooser that fails to load', async () => {
    await expect(pickWorkbook('tok', {}, { load: async () => { throw new PickerError('Couldn\'t load'); }, config: () => null, origin: () => '' })).rejects.toThrow(/load/);
  });
});
