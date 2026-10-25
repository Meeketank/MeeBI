import { it } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse } from '../assistant';
import * as F from './fixtures/manyDatasets';
import { globalSuperstore } from './fixtures/globalSuperstore';

const st = () => useStore.getState();
function open(rows: unknown[][], name: string) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows, { cellDates: true }), 'Sheet1');
  st().openWorkbook(mergeImport(createWorkbook(name), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}
const QS: Record<string, string[]> = {
  saas: ['summarise this data', 'total MRR', 'MRR by plan', 'MRR trend', 'top 5 customers by MRR', 'which region has the highest MRR', 'how many subscriptions churned', 'average seats by region', 'can you make a composite chart for me?', 'make a bar chart', 'make a pie chart', 'make a line chart', 'calculate support cost', 'monthly revenue', 'what drives MRR?', 'count of customers', 'rename the table to SaaS'],
  ship: ['summarise this data', 'total units shipped', 'freight cost by warehouse', 'which product line has the most units', 'average delivery days by warehouse', 'can you make a composite chart for me?', 'make a chart', 'freight cost trend', 'top 3 warehouses by units shipped', 'cost per unit by product line'],
  adm: ['summarise this data', 'average length of stay by department', 'treatment cost by doctor', 'how many patients were readmitted', 'readmission rate by department', 'can you make a composite chart for me?', 'make a combo chart', 'admissions per month'],
  camp: ['total spend by channel', 'CTR by channel', 'conversions trend', 'which campaign has the highest conversions', 'can you make a composite chart for me?', 'make a scatter chart'],
  bal: ['total closing balance', 'closing balance by branch', 'closing balance trend', 'can you make a composite chart for me?'],
  odd: ['total amt by store name', 'qty sold by cat', 'average rating by store', 'can you make a composite chart for me?', 'make a donut chart'],
  store: ['can you make a composite chart for me?', 'make a combo chart', 'sales by region'],
};
const DS: Record<string, () => unknown[][]> = { saas: () => F.saasRows(), ship: () => F.shipmentRows(), adm: () => F.admissionRows(), camp: () => F.campaignRows(), bal: () => F.balanceRows(), odd: () => F.oddNameRows(), store: () => globalSuperstore(400) };
it('probe', () => {
  for (const [k, qs] of Object.entries(QS)) {
    open(DS[k](), k);
    const t = st().wb.tables[0]; const ds = st().model.dataset(t.id)!;
    console.log(`\n### ${k}: ${ds.headers.map((h, i) => `${h}:${ds.types[i]}`).join(', ')}`);
    for (const q of qs) {
      let r; try { r = converse(q, st().model); } catch (e) { console.log(`!! ${q} -> THROW ${(e as Error).message}`); continue; }
      if (!r) { console.log(`!! ${q} -> NULL`); continue; }
      const v = r.visual ?? r.build?.visuals?.[0];
      console.log(`${r.sql ? '!! SQL ' : ''}${q} -> ${r.text.slice(0, 140)} | vis=${v ? `${v.type}[${v.values.map(x => x.column ?? x.measure).join(',')}|${v.category.map(x => x.column + (x.dateLevel ? '.' + x.dateLevel : '')).join(',')}]` : '-'}${r.choices ? ' choices=' + r.choices.map(c => c.label).join('/') : ''}${r.build ? ` build(m=${r.build.measures?.length ?? 0},c=${r.build.columns?.length ?? 0})` : ''}`);
    }
  }
});
