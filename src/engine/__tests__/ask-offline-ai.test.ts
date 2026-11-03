// The desktop app's offline Q&A: with the built-in model set up, Ask reads a request on the
// computer from the same headings-only prompt, and never calls the website's planner.

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as XLSX from 'xlsx';

const prompts: string[] = [];
let reply: string | null = null;
vi.mock('../../store/offlineAi', () => ({
  offlineReady: async () => true,
  offlinePlan: async (p: string) => { prompts.push(p); return reply; },
}));

import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { understand, runPlan } from '../../store/brain';

const st = () => useStore.getState();
function open() {
  const rows: unknown[][] = [['region', 'owner_education', 'annual_sales']];
  for (let i = 0; i < 60; i++) rows.push([['North', 'South', 'East'][i % 3], ['Graduate', 'Below 10th'][i % 2], 100 + i]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Sheet1');
  st().openWorkbook(mergeImport(createWorkbook('Offline'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}

describe('offline Q&A in the desktop app', () => {
  beforeEach(() => { prompts.length = 0; open(); });
  afterEach(() => vi.unstubAllGlobals());

  it('reads the request on this computer and never calls the website', async () => {
    const f = vi.fn(); vi.stubGlobal('fetch', f);
    reply = '{"understood":"Average sales by region.","steps":[{"kind":"answer","text":"{f1.top} has the highest average annual sales, at {f1.topValue}.","figures":[{"id":"f1","value":{"column":"annual_sales","agg":"avg"},"by":["region"]}]}]}';
    const u = await understand('which part of the country sells the most on average, roughly speaking?');
    expect(u && 'plan' in u && u.source).toBe('offline');
    expect(f).not.toHaveBeenCalled();
    expect(prompts).toHaveLength(1);
    expect(prompts[0]).toContain('annual_sales [number]');
    expect(prompts[0]).not.toMatch(/Below 10th/);
    const run = await runPlan((u as { plan: Parameters<typeof runPlan>[0] }).plan, 'q');
    expect(run.reply.text).toMatch(/^(North|South|East) has the highest average annual sales, at \d/);
  });

  it('falls back to the built-in reader when the model writes nothing usable', async () => {
    reply = 'sorry';
    expect(await understand('something nobody has taught it yet, in odd words')).toBeNull();
  });
});
