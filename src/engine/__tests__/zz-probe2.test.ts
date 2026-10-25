import { it } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { readPlan } from '../assistant/read';
import { profileWorkbook } from '../understand';
import * as F from './fixtures/manyDatasets';
const st = () => useStore.getState();
function open(rows: unknown[][], name: string) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows, { cellDates: true }), 'Sheet1');
  st().openWorkbook(mergeImport(createWorkbook(name), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}
it('p', () => {
  open(F.shipmentRows(), 'ship');
  const p = profileWorkbook(st().model)[0];
  console.log(p.subject, p.columns.map(c => `${c.name}:${c.role}`).join(', '), p.idCol?.name);
  for (const q of ['top 3 warehouses by units shipped', 'which product line has the most units']) { const pl = readPlan(q, st().model); console.log(q, JSON.stringify({ op: pl?.op, values: pl?.values, records: pl?.records, dim: pl?.dim, n: pl?.n, choose: pl?.choose?.said })); }
});
