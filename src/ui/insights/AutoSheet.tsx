// Auto tab > Auto sheet: individually analyzes this sheet, formats the data,
// builds 2 individual reports (overview + breakdown/trends) in Report view,
// and creates analytical pivot tables, keeping the original datasheet intact.

import { useState } from 'react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Modal, Btn, Checkbox } from '../common';
import { recommendDashboards, type DashboardPlan } from '../../engine/recommend';
import { recommendPivots } from '../../engine/autopivot';
import { detectTables } from '../../io/detect';
import { createTable, usedExtent } from '../../engine/workbook';

export interface AutoSheetOptions { format: boolean; pivots: boolean; dashboard: boolean }

/** Builds 2 individual reports, formatting and pivots for one sheet without spoiling the datasheet. */
export async function runAutoSheet(sheetId: string, answers: Record<string, number> = {}, opts: AutoSheetOptions = { format: true, pivots: true, dashboard: true }): Promise<string> {
  const s = useStore.getState();
  const sheet = s.wb.sheets.find(x => x.id === sheetId);
  if (!sheet) return 'That sheet is gone.';

  // 1. Ensure table exists on this sheet without adding duplicate sheets
  let curWb = s.wb;
  let table = curWb.tables.find(t => t.sheetId === sheetId);
  if (!table) {
    const detected = detectTables(sheet);
    if (detected.length > 0) {
      const res = createTable(curWb, sheetId, detected[0].range, detected[0].title || sheet.name);
      curWb = res.wb;
      table = res.table;
    } else {
      const ext = usedExtent(sheet);
      if (ext.rows >= 1 && ext.cols >= 1) {
        let hasVal = false;
        for (let r = 0; r < Math.min(ext.rows, 50); r++) {
          if ((sheet.rows[r] ?? []).some(v => v !== null && v !== undefined && v !== '')) { hasVal = true; break; }
        }
        if (hasVal) {
          const res = createTable(curWb, sheetId, { r1: 0, c1: 0, r2: Math.max(0, ext.rows - 1), c2: Math.max(0, ext.cols - 1) }, sheet.name);
          curWb = res.wb;
          table = res.table;
        }
      }
    }
    if (table) {
      useStore.getState().commit(`Auto sheet: recognize table on ${sheet.name}`, () => curWb);
    }
  }

  if (!table) return `No table or data was found on ${sheet.name}.`;

  // 2. Format sheet in-place if requested
  if (opts.format) {
    useStore.getState().autoFormat(sheetId);
  }

  // 3. Recommended pivot tables
  let pivots = 0;
  if (opts.pivots) {
    const st = useStore.getState();
    const have = new Set(st.wb.pivots.map(p => p.name.toLowerCase()));
    const defs = recommendPivots(st.wb, st.model, table.id).map(p => p.def).filter(d => !have.has(d.name.toLowerCase()));
    if (defs.length) {
      st.commit('Auto sheet pivots', w => ({ ...w, pivots: [...w.pivots, ...defs] }));
      pivots = defs.length;
    }
  }

  // 4. Build 2 individual reports for this sheet
  let dash = 0;
  if (opts.dashboard) {
    const st = useStore.getState();
    const sheetPlans = recommendDashboards(st.wb, st.model, table.id);
    if (sheetPlans.length > 0) {
      const { applyPlan } = await import('../report/Recommend');
      // Report 1: Primary Overview / Performance
      const p1 = sheetPlans[0];
      const plan1: DashboardPlan = {
        ...p1,
        id: `autosheet-${sheet.id}-p1`,
        title: `${sheet.name}: ${p1.title.replace(/^Executive\s+/i, '')}`,
      };
      applyPlan(plan1, { navigate: false });
      dash++;

      // Report 2: Secondary / Trends / Mix / Breakdown / Scorecard
      const p2 = sheetPlans.slice(1).find(p => p.id !== 'detail' && p.id !== 'where' && p.id !== 'region') ?? sheetPlans[1] ?? sheetPlans[0];
      const p2Title = p2.id === p1.id ? `${sheet.name}: Breakdown & Details` : `${sheet.name}: ${p2.title}`;
      const plan2: DashboardPlan = {
        ...p2,
        id: `autosheet-${sheet.id}-p2`,
        title: p2Title,
      };
      applyPlan(plan2, { navigate: false });
      dash++;

      // Report 3: Dedicated Regional Analytics Page (when region / geographic data exists)
      const regPlan = sheetPlans.find(p => p.id === 'where' || p.id === 'region');
      if (regPlan && p1.id !== 'where' && p2.id !== 'where') {
        const planRegion: DashboardPlan = {
          ...regPlan,
          id: `autosheet-${sheet.id}-region`,
          title: `${sheet.name}: Regional Analytics`,
        };
        applyPlan(planRegion, { navigate: false });
        dash++;
      }

      // Navigate to the Report view displaying the newly generated report
      const updatedWb = useStore.getState().wb;
      const rep = updatedWb.reports.find(r => r.id === useStore.getState().activeReportId) ?? updatedWb.reports[0];
      const targetPage = rep?.pages.find(p => p.name === plan1.title) ?? rep?.pages[0];
      useStore.setState({
        view: 'report',
        activeReportId: rep?.id,
        activePageId: targetPage?.id,
        selectedVisualId: undefined,
        crossFilter: undefined,
      });
    }
  }

  return `Auto sheet: ${sheet.name} ${opts.format ? 'formatted, ' : ''}built ${dash} individual reports${pivots ? ` and ${pivots} pivot table${pivots > 1 ? 's' : ''}` : ''}. Datasheet kept intact.`;
}

export function AutoSheetDialog({ onClose }: { onClose: () => void }) {
  const sheetId = useStore(s => s.activeSheetId);
  const wb = useStore(s => s.wb);
  const sheet = wb.sheets.find(s => s.id === sheetId);
  const table = wb.tables.find(t => t.sheetId === sheetId);
  const [opts, setOpts] = useState<AutoSheetOptions>({ format: true, pivots: true, dashboard: true });
  const [busy, setBusy] = useState(false);

  const rowCount = table ? Math.max(0, table.endRow - table.headerRow) : (sheet?.rows?.length ?? 0);
  const colCount = table ? Math.max(0, table.c2 - table.c1 + 1) : (sheet?.rows[0]?.length ?? 0);

  const build = async () => {
    if (!sheet) return;
    setBusy(true);
    try {
      const msg = await runAutoSheet(sheet.id, {}, opts);
      useStore.getState().toast(msg, 'success');
      onClose();
    } finally { setBusy(false); }
  };

  return (
    <Modal title={`Auto sheet: ${sheet?.name ?? ''}`} onClose={onClose} width={620}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={busy || !sheet} onClick={() => { void build(); }}>{busy ? 'Building…' : 'Build'}</Btn></>}>
      <div className="space-y-3 text-sm text-slate-700">
        <p>Analyzes this sheet individually: formats the data, builds 2 individual report dashboards (overview, trends and breakdowns), and generates analytical pivot tables, keeping your original sheet intact.</p>
        
        <div className="rounded-md border border-slate-200 bg-slate-50 p-3">
          <div className="font-semibold text-slate-900 mb-1">Sheet Details</div>
          <div className="text-xs text-slate-600 space-y-0.5">
            <div>Sheet: <span className="font-medium text-slate-800">{sheet?.name}</span></div>
            <div>Table: <span className="font-medium text-slate-800">{table?.name ?? 'Detected on sheet'}</span></div>
            <div>Dimensions: <span className="font-medium text-slate-800">{rowCount.toLocaleString()} rows × {colCount} columns</span></div>
          </div>
        </div>

        <div className="rounded-md bg-blue-50/70 p-2.5 text-xs text-blue-900 border border-blue-100">
          Your original data sheet is preserved intact. Analysis creates 2 interactive report dashboards in Report view without generating duplicate datasheets.
        </div>

        <div className="flex flex-wrap gap-4 pt-1">
          <Checkbox checked={opts.format} onChange={b => setOpts(o => ({ ...o, format: b }))} label="Auto-format sheet" />
          <Checkbox checked={opts.pivots} onChange={b => setOpts(o => ({ ...o, pivots: b }))} label="Pivot tables" />
          <Checkbox checked={opts.dashboard} onChange={b => setOpts(o => ({ ...o, dashboard: b }))} label="2 Individual Reports" />
        </div>
      </div>
    </Modal>
  );
}

/** Opens Auto sheet for the sheet on screen. */
export function openAutoSheet() { useUi.getState().open('autoSheet'); }

