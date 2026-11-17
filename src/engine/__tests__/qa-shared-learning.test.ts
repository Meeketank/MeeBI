// QA release blocker: a synthetic email entered as a filter survived intact in the generated
// learning record (pattern and plan), and the shared-learning endpoint could serve such records.
// Now: values typed in the request become {vN} slots in both the pattern and the plan, a record
// is shared only when it holds approved template fields alone, and sharing is off unless the
// build and the server both switch it on.

import { describe, it, expect, vi, afterEach } from 'vitest';
import { toEntry, fillEntry, shareableEntry, templateOnly, entryId, type LearnedEntry } from '../brain/learn';
import { normalizePlan, type BrainSchema } from '../brain/plan';
import handler, { setupOf } from '../../../api/learn';
import { remember, sharingOn } from '../../store/brain';

const schema: BrainSchema = { tables: [{ name: 'Customers', columns: [{ name: 'Email', type: 'text' }, { name: 'Region', type: 'text' }, { name: 'Sales', type: 'number' }, { name: 'Contact_Name', type: 'text' }, { name: 'Account_ID', type: 'text' }] }] };

const CASES: [string, string, string, RegExp][] = [
  ['show sales by region where email is jane.doe@example.com', 'jane.doe@example.com', 'Email', /jane|doe|example|@/i],
  ["show sales by region where contact name is O'Brien-Smith, Mary", "O'Brien-Smith, Mary", 'Contact_Name', /brien|smith|mary/i],
  ['show sales by region where account id is ACC-0045129', 'ACC-0045129', 'Account_ID', /acc-|0045129/i],
  ['show sales by region where account id is 7731-0045-129', '7731-0045-129', 'Account_ID', /7731|0045|129/],
];

const learned = (req: string, val: string, col: string) => {
  const p = normalizePlan({ understood: `Sales by region for ${val}.`, steps: [{ kind: 'chart', chart: { type: 'bar', title: `Sales by region for ${val}`, x: ['Region'], values: [{ column: 'Sales', agg: 'sum' }], filters: [{ column: col, op: 'eq', value: val }] } }] }, schema).plan!;
  return toEntry(req, p, schema);
};

afterEach(() => { vi.unstubAllGlobals(); vi.unstubAllEnvs(); });

describe('learning records keep no typed values (QA P1)', () => {
  for (const [req, val, col, leak] of CASES) {
    it(`"${val}" becomes a slot in the pattern and the plan`, () => {
      const e = learned(req, val, col);
      expect(e.pattern).not.toMatch(leak);
      expect(JSON.stringify(e.plan)).not.toMatch(leak);
      expect(e.pattern).toContain('{v1}');
      const shared = shareableEntry(e);
      expect(shared).not.toBeNull();
      expect(JSON.stringify(shared)).not.toMatch(leak);
    });
  }

  it('the learned record is reused with the value as typed the next time', () => {
    const e = learned(CASES[0][0], CASES[0][1], 'Email');
    const p = fillEntry(e, 'show sales by region where email is john.roe@example.org', schema);
    const chart = p?.steps[0].kind === 'chart' ? p.steps[0].chart : undefined;
    expect(chart?.filters?.[0]).toMatchObject({ column: 'Email', value: 'john.roe@example.org' });
  });

  it('a record that still holds a value anywhere is not shared', () => {
    const clean = learned(CASES[0][0], CASES[0][1], 'Email');
    const dirty = (f: (e: LearnedEntry) => void) => { const e = JSON.parse(JSON.stringify(clean)) as LearnedEntry; f(e); return shareableEntry(e); };
    expect(dirty(e => { e.pattern = 'show {c1} by {c2} where {c3} is jane doe@example com'; })).toBeNull();
    expect(dirty(e => { e.pattern = "show {c1} by {c2} where {c3} is o'brien-smith"; })).toBeNull();
    expect(dirty(e => { (e.plan.steps[0] as { chart: { filters: { value: string }[] } }).chart.filters[0].value = 'jane.doe@example.com'; })).toBeNull();
    expect(dirty(e => { (e.plan.steps[0] as { chart: { filters: { value: string }[] } }).chart.filters[0].value = 'ACC-0045129'; })).toBeNull();
    expect(dirty(e => { (e.plan.steps[0] as { chart: { filters: { value: string }[] } }).chart.filters[0].value = 'Mary Smith'; })).toBeNull();
    // display text with a value is replaced, not sent
    const t = dirty(e => { e.plan.understood = 'Sales for jane.doe@example.com'; (e.plan.steps[0] as { chart: { title: string } }).chart.title = 'For Mary Smith'; });
    expect(t).not.toBeNull();
    expect(JSON.stringify(t)).not.toMatch(/jane|mary|smith/i);
    // fields outside the approved set are dropped
    const extra = dirty(e => { (e as unknown as Record<string, unknown>).note = 'jane.doe@example.com'; });
    expect(JSON.stringify(extra)).not.toMatch(/jane/);
  });

  it('template words pass; names, emails and account numbers do not', () => {
    expect(templateOnly('show {c1} by {c2} where {c3} is {v1}')).toBe(true);
    expect(templateOnly('top 5 {c1} by {c2}')).toBe(true);
    for (const s of ['jane.doe@example.com', "O'Brien-Smith", 'Mary', 'ACC-0045129', '00451290', 'show {c1} for acme']) expect(templateOnly(s), s).toBe(false);
  });
});

describe('strict validation of what is shared (QA retest)', () => {
  const clean = () => learned(CASES[0][0], CASES[0][1], 'Email');
  const copy = () => JSON.parse(JSON.stringify(clean())) as LearnedEntry;
  it('a clean record passes with its short hash id', () => {
    expect(shareableEntry(clean())?.id).toMatch(/^[a-z0-9]{1,13}$/);
  });
  it('an email (or any text) in the id is refused', () => {
    for (const id of ['jane.doe@example.com', 'ACC-0045129', 'a b', '']) expect(shareableEntry({ ...copy(), id }), id).toBeNull();
  });
  it('extra data in the plan (an unapproved field, at any depth) is refused', () => {
    const top = copy(); (top.plan as unknown as Record<string, unknown>).owner = 'jane';
    expect(shareableEntry(top)).toBeNull();
    const deep = copy(); (deep.plan.steps[0] as unknown as { chart: Record<string, unknown> }).chart.notes = 'template words only';
    expect(shareableEntry(deep)).toBeNull();
    const filt = copy(); (filt.plan.steps[0] as unknown as { chart: { filters: Record<string, unknown>[] } }).chart.filters[0].raw = 'x';
    expect(shareableEntry(filt)).toBeNull();
  });
  it('an unknown slot type is refused', () => {
    expect(shareableEntry({ ...copy(), slots: ['jane.doe@example.com' as never] })).toBeNull();
  });
  it('the server neither stores nor serves a record with an email in its id, with sharing on', async () => {
    vi.stubEnv('LEARN_GITHUB_TOKEN', 't'); vi.stubEnv('LEARN_SHARING', 'on'); vi.stubEnv('ASSIST_LOCAL_QUOTA', '1');
    const gh = vi.fn(async () => new Response('{}', { status: 500 }));
    vi.stubGlobal('fetch', gh);
    const bad = { ...copy(), id: 'jane.doe@example.com' };
    (bad.plan as unknown as Record<string, unknown>).extra = 'x';
    const post = await handler(new Request('https://meebi.example/api/learn', { method: 'POST', headers: { origin: 'https://meebi.example', 'content-type': 'application/json' }, body: JSON.stringify({ entries: [bad] }) }));
    expect(await post.json()).toEqual({ accepted: [] });
    expect(gh).not.toHaveBeenCalled();
  });
  it('sharing is off by default, in the app and on the server', () => {
    expect(sharingOn()).toBe(false);
    expect(setupOf({ LEARN_GITHUB_TOKEN: 't' })).toBeNull();
    expect(setupOf({ LEARN_GITHUB_TOKEN: 't', LEARN_SHARING: 'yes' })).toBeNull();
  });
});

describe('shared learning stays off until switched on (QA P1)', () => {
  it('the app does not queue or send records unless the build turns sharing on', () => {
    const store = new Map<string, string>([['meebi.assist.on', '1']]);
    vi.stubGlobal('localStorage', { getItem: (k: string) => store.get(k) ?? null, setItem: (k: string, v: string) => void store.set(k, v), removeItem: (k: string) => void store.delete(k) });
    vi.stubGlobal('location', { protocol: 'https:' });
    const f = vi.fn(async () => new Response('{}'));
    vi.stubGlobal('fetch', f);
    expect(sharingOn()).toBe(false);
    const p = normalizePlan({ understood: 'Sales by region.', steps: [{ kind: 'chart', chart: { type: 'bar', x: ['Region'], values: [{ column: 'Sales', agg: 'sum' }] } }] }, schema).plan!;
    expect(remember('show sales by region', p, schema)).not.toBeNull();
    expect(store.get('meebi.brain.queue') ?? '[]').toBe('[]');
    expect(f).not.toHaveBeenCalled();
  });

  it('with sharing on, only the template-only record is queued', () => {
    vi.stubEnv('VITE_SHARED_LEARNING', 'on');
    const store = new Map<string, string>();
    vi.stubGlobal('localStorage', { getItem: (k: string) => store.get(k) ?? null, setItem: (k: string, v: string) => void store.set(k, v), removeItem: (k: string) => void store.delete(k) });
    expect(sharingOn()).toBe(true);
    const [req, val, col] = CASES[0];
    const p = normalizePlan({ understood: `Sales by region for ${val}.`, steps: [{ kind: 'chart', chart: { type: 'bar', x: ['Region'], values: [{ column: 'Sales', agg: 'sum' }], filters: [{ column: col, op: 'eq', value: val }] } }] }, schema).plan!;
    remember(req, p, schema);
    const q = store.get('meebi.brain.queue') ?? '';
    expect(q).toContain('{v1}');
    expect(q).not.toMatch(/jane|doe|example/i);
  });

  it('the server serves and stores nothing unless LEARN_SHARING=on, and drops records with values', async () => {
    expect(setupOf({ LEARN_GITHUB_TOKEN: 't' })).toBeNull();
    vi.stubEnv('LEARN_GITHUB_TOKEN', 't');
    const gh = vi.fn(async () => new Response('{}', { status: 500 }));
    vi.stubGlobal('fetch', gh);
    const get = await handler(new Request('https://meebi.example/api/learn'));
    expect(await get.json()).toEqual({ version: 1, entries: [] });
    expect(gh).not.toHaveBeenCalled();
    // with sharing on, a POST of only dirty records stores nothing (and calls GitHub not at all)
    vi.stubEnv('LEARN_SHARING', 'on');
    vi.stubEnv('ASSIST_LOCAL_QUOTA', '1');
    const clean = learned(CASES[0][0], CASES[0][1], 'Email');
    const dirtyRec = { ...clean, pattern: 'show {c1} by {c2} where {c3} is jane doe@example com' };
    const post = await handler(new Request('https://meebi.example/api/learn', { method: 'POST', headers: { origin: 'https://meebi.example', 'content-type': 'application/json' }, body: JSON.stringify({ entries: [dirtyRec] }) }));
    expect(await post.json()).toEqual({ accepted: [] });
    expect(gh).not.toHaveBeenCalled();
  });
});

// QA retest (conditional privacy issue): with sharing on, validation still accepted a raw numeric
// identifier. The id must now be exactly the hash of the record's own pattern, slots and headings,
// the data key a short hash too, and a number in the plan (a typed customer or account number)
// small enough to be a template number (a top 10), or the record is refused before it is stored.
describe('raw numeric identifiers are refused (QA retest)', () => {
  const clean = () => learned(CASES[0][0], CASES[0][1], 'Email');
  const copy = () => JSON.parse(JSON.stringify(clean())) as LearnedEntry;
  const NUMBERS = ['4111111111111111', '9876543210', '1234567', '0045129'];

  it('a numeric identifier as the id is refused', () => {
    for (const id of NUMBERS) expect(shareableEntry({ ...copy(), id }), id).toBeNull();
    // any id but the record's own hash: even a short, plausible-looking one
    expect(shareableEntry({ ...copy(), id: 'abc12' })).toBeNull();
  });

  it('a numeric identifier as the data key is refused', () => {
    for (const schemaId of [...NUMBERS, '12345678901234567890', 'jane.doe']) expect(shareableEntry({ ...copy(), schema: schemaId }), schemaId).toBeNull();
  });

  it('a numeric identifier left in the plan (a number filter) is refused', () => {
    const e = copy();
    (e.plan.steps[0] as unknown as { chart: { filters: { value: unknown }[] } }).chart.filters[0].value = 9876543210;
    expect(shareableEntry(e)).toBeNull();
    const dec = copy();
    (dec.plan.steps[0] as unknown as { chart: { filters: { value: unknown }[] } }).chart.filters[0].value = 0.4111111111;
    expect(shareableEntry(dec)).toBeNull();
  });

  it('a numeric identifier in the pattern, as digits or decimals, is refused', () => {
    for (const s of ['show {c1} for 9876543210', 'show {c1} for 1.4111111111', 'show {c1} for 12.3456']) expect(templateOnly(s), s).toBe(false);
    expect(templateOnly('top 10 {c1} by {c2}')).toBe(true);
    expect(templateOnly('{c1} above 12.5%')).toBe(true);
  });

  it('the server, with sharing on, rejects them before anything is stored', async () => {
    vi.stubEnv('LEARN_GITHUB_TOKEN', 't'); vi.stubEnv('LEARN_SHARING', 'on'); vi.stubEnv('ASSIST_LOCAL_QUOTA', '1');
    const gh = vi.fn(async () => new Response('{}', { status: 500 }));
    vi.stubGlobal('fetch', gh);
    const num = copy();
    (num.plan.steps[0] as unknown as { chart: { filters: { value: unknown }[] } }).chart.filters[0].value = 4111111111111111;
    const entries = [{ ...copy(), id: '4111111111111' }, { ...copy(), schema: '9876543' }, num];
    const post = await handler(new Request('https://meebi.example/api/learn', { method: 'POST', headers: { origin: 'https://meebi.example', 'content-type': 'application/json' }, body: JSON.stringify({ entries }) }));
    expect(await post.json()).toEqual({ accepted: [] });
    expect(gh).not.toHaveBeenCalled();
  });

  it('the shipped corpus records carry their own hash as id and a hashed data key', async () => {
    const corpus = (await import('../../learning/ask-corpus.json')).default as { entries: LearnedEntry[] };
    expect(corpus.entries.length).toBeGreaterThan(0);
    for (const e of corpus.entries) {
      expect(e.id, e.pattern).toBe(entryId(e.pattern, e.slots, e.fixed ?? []));
      expect(e.schema).toMatch(/^[a-z0-9]{1,7}$/);
    }
  });
});
