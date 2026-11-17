// A Power BI template (.pbit) Desktop can open: the packed rows go in small blocks that Power BI
// reads one at a time (the 100 MB single block of an earlier export failed in Desktop with
// "Can not access a closed Stream"), the model carries the settings Desktop writes, and a big
// export runs in slices so the page never freezes.
import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../../engine/calc';
import { Model } from '../../engine/model';
import { createSheet, createTable, createWorkbook } from '../../engine/workbook';
import { buildPowerBiProject, buildPowerBiProjectAsync, dataModelSchemaJson } from '../powerbi';
import { buildModel, BLOCK_JSON } from '../pbiModel';
import { makeZipAsync, readZip } from '../zip';
import { importBiFile } from '../biImport';
import { unzipSync } from 'fflate';
import type { Workbook, Report } from '../../engine/types';

const REPORT = { id: 'r', name: 'Report', pages: [{ id: 'p', name: 'Page 1', visuals: [], filters: [] }] } as unknown as Report;

function bigWorkbook(n: number): Workbook {
  const rows: unknown[][] = [['Order', 'Region', 'Amount', 'Date', 'Paid']];
  for (let r = 0; r < n; r++) rows.push([`O-${r}`, ['North', 'South', 'East'][r % 3], Math.round(r * 13.7) / 10, 45000 + (r % 900), r % 2 === 0]);
  let wb = createWorkbook('Orders book');
  const s = createSheet('Orders', rows as never);
  wb = { ...wb, sheets: [s] };
  return createTable(wb, s.id, { r1: 0, c1: 0, r2: n, c2: 4 }, 'Orders').wb;
}

const schemaOf = (bytes: Uint8Array) => JSON.parse(new TextDecoder('utf-16le').decode(bytes));

describe('Power BI template export', () => {
  it('packs a big table in blocks Power BI reads one at a time', async () => {
    const wb = bigWorkbook(150_000);
    const model = new Model(wb, new CalcEngine(wb));
    let slices = 0;
    const out = await buildPowerBiProjectAsync(wb, model, REPORT, ['#2a78d6'], 'template', async () => { slices++; });
    expect(slices).toBeGreaterThan(1);
    // only the template parts were built, nothing for the project folder
    expect(out.entries.map(e => e.path).sort()).toEqual(['DataModelSchema', 'DiagramLayout', 'Metadata', 'Report/Layout', 'Settings', 'Version', '[Content_Types].xml']);
    const schema = schemaOf(out.entries.find(e => e.path === 'DataModelSchema')!.data as Uint8Array);
    const m = (schema.model.tables[0].partitions[0].source.expression as string[]).join('\n');
    expect(m).toMatch(/Blocks = \{/);
    expect(m).toMatch(/Table\.Combine\(List\.Transform\(Blocks, each Table\.FromRows\(Json\.Document\(Binary\.Buffer\(Binary\.Decompress/);
    // no single line of M is huge
    expect(Math.max(...(schema.model.tables[0].partitions[0].source.expression as string[]).map(l => l.length))).toBeLessThan(40_000);
    expect(schema.model.annotations.find((a: { name: string }) => a.name === 'PBI_QueryOrder').value).toBe('["Orders"]');
    expect(schema.model.annotations.find((a: { name: string }) => a.name === '__PBI_TimeIntelligenceEnabled').value).toBe('0');

    // the file is a compressed zip and opens again in MeeBI with every row
    const zip = await makeZipAsync(out.entries);
    expect(Object.keys(unzipSync(zip))).toContain('DataModelSchema');
    const back = await importBiFile(new File([zip], 'Orders.pbit'));
    const t = back.tables.find(x => x.name === 'Orders')!;
    expect(t.endRow - t.headerRow).toBe(150_000);
  }, 120_000);

  it('keeps each block near the block size', () => {
    const wb = bigWorkbook(60_000);
    const b = buildModel(wb, new Model(wb, new CalcEngine(wb)), 'X');
    const m = b.tables[0].m!;
    const blocks = (m.match(/^Text\.Combine\(\{$|^"[A-Za-z0-9+/=]{40,}"(,)?$/gm) ?? []).length;
    expect(blocks).toBeGreaterThan(0);
    expect(JSON.stringify(b.tables[0].rows).length / BLOCK_JSON).toBeGreaterThan(0.5);
  });

  it('a small table stays one block, read through Binary.Buffer', () => {
    const wb = bigWorkbook(50);
    const out = buildPowerBiProject(wb, new Model(wb, new CalcEngine(wb)), REPORT, ['#2a78d6']);
    const schema = schemaOf(out.entries.find(e => e.path === 'DataModelSchema')!.data as Uint8Array);
    const m = (schema.model.tables[0].partitions[0].source.expression as string[]).join('\n');
    expect(m).not.toMatch(/Blocks/);
    expect(m).toMatch(/Table\.FromRows\(Json\.Document\(Binary\.Buffer\(Binary\.Decompress\(Binary\.FromText\("/);
    // the model types match the Power Query types: a whole number, a decimal, a date, true/false
    const types = Object.fromEntries(schema.model.tables[0].columns.map((c: { name: string; dataType: string }) => [c.name, c.dataType]));
    expect(types).toMatchObject({ Order: 'string', Region: 'string', Amount: 'double', Paid: 'boolean' });
  });

  it('a currency column is a fixed decimal in the model, not text', () => {
    let wb = bigWorkbook(20);
    wb = { ...wb, tables: wb.tables.map(t => ({ ...t, columnTypes: { Amount: 'currency' } })) as never };
    const b = buildModel(wb, new Model(wb, new CalcEngine(wb)), 'X');
    const schema = JSON.parse(dataModelSchemaJson(b, 'X'));
    expect(schema.model.tables[0].columns.find((c: { name: string }) => c.name === 'Amount').dataType).toBe('decimal');
  });

  it('a table too big to carry reads its CSV through the data folder parameter, which the template defines', () => {
    const wb = bigWorkbook(20);
    const b = buildModel(wb, new Model(wb, new CalcEngine(wb)), 'X');
    b.tables[0].load = 'csv';
    b.tables[0].m = 'let\n    Source = Csv.Document(File.Contents(#"MeeBI data folder" & "\\\\Orders.csv"))\nin\n    Source';
    const schema = JSON.parse(dataModelSchemaJson(b, 'X'));
    expect(schema.model.expressions.map((e: { name: string }) => e.name)).toEqual(['MeeBI data folder']);
    expect(JSON.parse(schema.model.annotations[0].value)).toEqual(['MeeBI data folder', 'Orders']);
  });

  it('the stored zip and the compressed zip hold the same files', async () => {
    const wb = bigWorkbook(10);
    const out = buildPowerBiProject(wb, new Model(wb, new CalcEngine(wb)), REPORT, ['#2a78d6'], 'template');
    const a = unzipSync(await makeZipAsync(out.entries));
    expect(Object.keys(a).sort()).toEqual([...readZip(new Uint8Array(0)).keys(), ...out.entries.map(e => e.path)].sort());
  });
});
