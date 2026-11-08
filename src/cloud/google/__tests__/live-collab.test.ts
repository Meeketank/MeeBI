import { describe, it, expect, vi } from 'vitest';
import { createGoogleAuth, type Gis, type TokenResponse, type SessionStore } from '../auth';
import { activePeople, presenceKey, presenceValue, PRESENCE_COLORS } from '../sync';
import { mergeWorkbooks } from '../merge';
import { createWorkbook, setCells } from '../../../engine/workbook';
import type { Workbook } from '../../../engine/types';
import { cloudMenuItems, registerCloudService } from '../../services';
import { accessRevokedMessage } from '../../../store/drive';

function memoryStore(): SessionStore & { value: string | null } {
  const s = { value: null as string | null, read: () => s.value, write: (v: string | null) => { s.value = v; } };
  return s;
}
function gis(token = 'tok'): Gis {
  return { accounts: { oauth2: {
    initTokenClient: c => ({ requestAccessToken: () => c.callback({ access_token: token, expires_in: 3600, scope: 'x' } as TokenResponse) }),
    hasGrantedAllScopes: () => true,
    revoke: vi.fn((_t: string, done?: () => void) => done?.()),
  } } };
}

describe('staying signed in to Google', () => {
  it('keeps the sign-in for the next visit until the token runs out', async () => {
    const store = memoryStore();
    let now = 1_000_000;
    const a = createGoogleAuth({ clientId: () => 'c', loadGis: async () => gis(), now: () => now, store });
    await a.connect();
    a.rememberAccount({ email: 'me@example.com', name: 'Me' });
    // a new page load: no consent window, still connected
    const b = createGoogleAuth({ clientId: () => 'c', loadGis: async () => gis(), now: () => now, store });
    expect(b.hasToken()).toBe(true);
    expect(b.token()).toBe('tok');
    expect(b.savedAccount()?.email).toBe('me@example.com');
    // an hour later the token has run out, but the account is still known (to renew quietly)
    now += 3600_000;
    const c = createGoogleAuth({ clientId: () => 'c', loadGis: async () => gis(), now: () => now, store });
    expect(c.hasToken()).toBe(false);
    expect(c.savedAccount()?.email).toBe('me@example.com');
  });

  it('forgets everything on disconnect', async () => {
    const store = memoryStore();
    const a = createGoogleAuth({ clientId: () => 'c', loadGis: async () => gis(), now: () => 5, store });
    await a.connect();
    a.rememberAccount({ email: 'me@example.com' });
    await a.revoke();
    expect(store.value).toBeNull();
    expect(createGoogleAuth({ clientId: () => 'c', loadGis: async () => gis(), now: () => 5, store }).hasToken()).toBe(false);
  });
});

describe('presence: who is here, where, in which colour', () => {
  it('carries the selection in the note and gives each person their own colour', () => {
    const now = 10_000_000;
    const me = presenceKey('me@x.com');
    const props = {
      [me]: presenceValue('Me', now),
      [presenceKey('a@x.com')]: presenceValue('Asha', now - 1000, { sheet: 0, r1: 0, c1: 0, r2: 0, c2: 0 }),
      [presenceKey('b@x.com')]: presenceValue('Ravi', now - 2000, { sheet: 1, r1: 3, c1: 1, r2: 9, c2: 4 }),
      [presenceKey('c@x.com')]: presenceValue('Old style', now - 3000),
    };
    for (const [k, v] of Object.entries(props)) expect((k + v).length).toBeLessThanOrEqual(124);
    const people = activePeople(props, me, now);
    expect(people.map(p => p.name)).toEqual(['Asha', 'Ravi', 'Old style']);
    expect(people[0].sel).toEqual({ sheet: 0, r1: 0, c1: 0, r2: 0, c2: 0 });
    expect(people[1].sel).toEqual({ sheet: 1, r1: 3, c1: 1, r2: 9, c2: 4 });
    expect(people[2].sel).toBeUndefined();
    expect(new Set(people.map(p => p.color)).size).toBe(3);
    people.forEach(p => expect(PRESENCE_COLORS).toContain(p.color));
    // the same person keeps the same colour from one check to the next
    expect(activePeople(props, me, now + 500).find(p => p.name === 'Ravi')!.color).toBe(people[1].color);
  });
  it('fits a long name and a far-away selection into Drive\'s 124 bytes', () => {
    const v = presenceValue('x'.repeat(200), Date.now(), { sheet: 12, r1: 9_999_999, c1: 16_383, r2: 9_999_999, c2: 16_383 });
    expect((presenceKey('someone.with.a.long.name@example.com') + v).length).toBeLessThanOrEqual(124);
    expect(v).toContain('@12:');
  });
});

describe('two people editing at once', () => {
  const edit = (wb: Workbook, cells: { r: number; c: number; v: string | number }[]): Workbook => ({ ...wb, sheets: [setCells(wb.sheets[0], cells), ...wb.sheets.slice(1)] });
  it('keeps both people\'s edits to different cells', () => {
    const base = edit(createWorkbook('Shared'), [{ r: 0, c: 0, v: 'Region' }, { r: 1, c: 0, v: 'North' }]);
    const mine = edit(base, [{ r: 1, c: 1, v: 100 }]);
    const theirs = edit(JSON.parse(JSON.stringify(base)), [{ r: 2, c: 0, v: 'South' }]);
    const out = mergeWorkbooks(base, mine, theirs);
    expect(out.id).toBe(mine.id);
    expect(out.sheets[0].rows[1][1]).toBe(100);
    expect(out.sheets[0].rows[2][0]).toBe('South');
    expect(out.sheets[0].rows[1][0]).toBe('North');
  });
  it('lets this copy win on the same cell, and keeps formats and widths changed here', () => {
    const base = edit(createWorkbook('Shared'), [{ r: 0, c: 0, v: 1 }]);
    let mine = edit(base, [{ r: 0, c: 0, v: 2 }]);
    mine = { ...mine, sheets: [{ ...mine.sheets[0], styles: { '0:0': { b: true } }, colWidths: { 0: 180 } }] };
    const theirs = edit(JSON.parse(JSON.stringify(base)), [{ r: 0, c: 0, v: 3 }, { r: 5, c: 5, v: 'x' }]);
    const out = mergeWorkbooks(base, mine, theirs);
    expect(out.sheets[0].rows[0][0]).toBe(2);
    expect(out.sheets[0].rows[5][5]).toBe('x');
    expect(out.sheets[0].styles['0:0']).toEqual({ b: true });
    expect(out.sheets[0].colWidths[0]).toBe(180);
  });
  it('keeps a sheet added here and one added there', () => {
    const base = createWorkbook('Shared');
    const mine: Workbook = { ...base, sheets: [...base.sheets, { ...base.sheets[0], id: 'mine2', name: 'Mine' }] };
    const theirs: Workbook = { ...JSON.parse(JSON.stringify(base)), sheets: [...base.sheets, { ...base.sheets[0], id: 'their2', name: 'Theirs' }] };
    expect(mergeWorkbooks(base, mine, theirs).sheets.map(s => s.name).sort()).toEqual([base.sheets[0].name, 'Mine', 'Theirs'].sort());
  });
});

describe('File menu: cloud services', () => {
  it('gives each service a heading with Open and Save submenus, so more can be added later', () => {
    registerCloudService({ id: 'test-onedrive', title: 'Microsoft services', icon: null, available: () => true, unavailableReason: '', open: () => [{ label: 'Open from OneDrive…' }], save: () => [{ label: 'Save to OneDrive…' }] });
    const items = cloudMenuItems();
    const at = items.findIndex(i => 'header' in i && i.header === 'Microsoft services');
    expect(at).toBeGreaterThanOrEqual(0);
    const open = items[at + 1] as { label: string; submenu?: { label: string }[] };
    const save = items[at + 2] as { label: string; submenu?: { label: string }[] };
    expect([open.label, save.label]).toEqual(['Open', 'Save']);
    expect(open.submenu?.[0].label).toBe('Open from OneDrive…');
    expect(save.submenu?.[0].label).toBe('Save to OneDrive…');
  });
});

describe('access taken away', () => {
  it('says what happened in plain words', () => {
    expect(accessRevokedMessage('Budget 2026')).toBe('Access for Budget 2026 has been updated. Ask the admin to re-grant access.');
  });
});
