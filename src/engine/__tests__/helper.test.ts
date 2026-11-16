import { describe, it, expect, vi, afterEach, beforeEach } from 'vitest';
import { buildAssistPrompt, parseAssistReply, askAssist, ASSIST_GUIDE, ASSIST_QUESTIONS } from '../../macros/assist';
import { isBusinessQuestion } from '../analyst';
import { translateEnglish } from '../../macros/english';
import handler from '../../../api/understand';

const sheets = [{ name: 'supply', columns: ['Employee Id', 'Employee Name', 'Grade', 'Skills'] }];
const env = (globalThis as unknown as { process: { env: Record<string, string | undefined> } }).process.env;
// a browser on the app's own page sends its origin with the request
const call = (body: unknown, headers: Record<string, string> = {}) => handler(new Request('https://meebi.test/api/understand', { method: 'POST', headers: { origin: 'https://meebi.test', ...headers }, body: JSON.stringify(body) }));

describe('English helper', () => {
  // a development server counts usage per instance; a deployed one needs the shared store (see online-ask-quota.test.ts)
  beforeEach(() => { env.ASSIST_LOCAL_QUOTA = '1'; });
  afterEach(() => { vi.unstubAllGlobals(); delete env.GEMINI_API_KEY; delete env.ASSIST_LOCAL_QUOTA; });

  it('sends only the sentence and names, never data', () => {
    const p = buildAssistPrompt('chuck every G4 dude into a tab named seniors', sheets);
    expect(p).toContain('supply: Employee Id, Employee Name, Grade, Skills');
    expect(p).toContain('Request: chuck every G4 dude into a tab named seniors');
    expect(buildAssistPrompt('x'.repeat(5000), sheets).length).toBeLessThan(3000);
  });

  it('every example it is shown is understood by the built-in reader', () => {
    const cols = ['Amount', 'Status', 'City', 'Region', 'Name', 'Qty', 'Notes', 'Employee Name', 'Grade', 'Skills'];
    for (const g of ASSIST_GUIDE) {
      const p = translateEnglish(g, ['Sales', 'Old', 'G4 people', 'Pune', 'Asha'], () => cols);
      expect({ g, problems: p.problems }).toEqual({ g, problems: [] });
      expect(p.steps.length).toBeGreaterThan(0);
    }
  });

  it('every business question shape it is shown is one the analyst reads', () => {
    for (const g of ASSIST_QUESTIONS) expect({ g, ok: isBusinessQuestion(g) }).toEqual({ g, ok: true });
    expect(buildAssistPrompt('are we making money', sheets)).toContain('which Region is least profitable');
  });

  it('reads the answer back as plain lines', () => {
    expect(parseAssistReply('```\n1. filter Grade is "G4"\n2. sort by Employee Name ascending\n```')).toBe('filter Grade is "G4"\nsort by Employee Name ascending');
    expect(parseAssistReply('NONE')).toBeNull();
    expect(parseAssistReply('')).toBeNull();
  });

  it('stays quiet without a key, so the app falls back', async () => {
    const f = vi.fn(); vi.stubGlobal('fetch', f);
    const res = await call({ sentence: 'show G4 people', sheets });
    expect(await res.json()).toEqual({ text: null });
    expect(f).not.toHaveBeenCalled();
  });

  it('falls back when the quota is used up', async () => {
    env.GEMINI_API_KEY = 'k';
    vi.stubGlobal('fetch', vi.fn(async () => new Response('{}', { status: 429 })));
    expect(await (await call({ sentence: 'show G4 people', sheets })).json()).toEqual({ text: null });
  });

  it('moves past a retired model and keeps the key on the server side', async () => {
    env.GEMINI_API_KEY = 'secret-key';
    const seen: { url: string; key: string | null; body: string }[] = [];
    vi.stubGlobal('fetch', vi.fn(async (url: string, init: RequestInit) => {
      seen.push({ url, key: new Headers(init.headers).get('x-goog-api-key'), body: String(init.body) });
      if (seen.length === 1) return new Response('{}', { status: 404 });
      return new Response(JSON.stringify({ candidates: [{ content: { parts: [{ text: 'filter Grade is "G4"' }] } }] }), { status: 200 });
    }));
    const res = await call({ sentence: 'show G4 people', sheets, rows: [['secret row']] });
    expect(await res.json()).toEqual({ text: 'filter Grade is "G4"' });
    expect(seen).toHaveLength(2);
    expect(seen[1].key).toBe('secret-key');
    expect(seen.every(x => !x.url.includes('secret-key') && !x.body.includes('secret row'))).toBe(true);
  });

  it('moves to another free model when one has used up its daily quota', async () => {
    env.GEMINI_API_KEY = 'k';
    let n = 0;
    vi.stubGlobal('fetch', vi.fn(async () => (++n === 1 ? new Response('{}', { status: 429 }) : new Response(JSON.stringify({ candidates: [{ content: { parts: [{ text: 'sort by Grade' }] } }] }), { status: 200 }))));
    expect(await (await call({ sentence: 'arrange folks by grade', sheets })).json()).toEqual({ text: 'sort by Grade' });
    expect(n).toBe(2);
  });

  it('refuses other sites', async () => {
    env.GEMINI_API_KEY = 'k';
    const res = await call({ sentence: 'x', sheets }, { origin: 'https://evil.example' });
    expect(res.status).toBe(403);
  });

  it('gives up quietly in the app when there is no server to ask', async () => {
    expect(await askAssist('show G4 people', sheets)).toBeNull();
  });
});
