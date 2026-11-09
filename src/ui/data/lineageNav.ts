// Going from a lineage item (or any table, measure, visual, pivot, script or query) to where it lives,
// and opening the lineage at an item from anywhere in the app.

import type { Workbook } from '../../engine/types';
import type { LineageNode } from '../../engine/lineage';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { useDataNav } from './ModelTools';
import { openCodeStudio } from '../code/nav';
import { openQueryEditor } from './queryRuntime';

/** Show the Lineage & impact tab, with an item picked (ids look like t:<table>, m:<measure>, v:<visual>). */
export function showLineage(focus?: string) {
  useDataNav.getState().set({ tab: 'lineage', focus });
  useUi.getState().close();
  useStore.getState().setView('data');
}

export function openLineageItem(n: LineageNode, wb: Workbook) {
  const s = useStore.getState();
  const r = n.ref;
  switch (n.kind) {
    case 'table': useDataNav.getState().set({ tab: 'tables', table: r.tableId }); s.setView('data'); return;
    case 'measure': useDataNav.getState().set({ tab: 'measures' }); s.setView('data'); return;
    case 'pivot': s.setActivePivot(r.pivotId); return;
    case 'visual': s.setActiveReport(r.reportId, r.pageId); s.setView('report'); setTimeout(() => useStore.getState().selectVisual(r.visualId), 0); return;
    case 'script': openCodeStudio({ scriptId: r.scriptId }); return;
    case 'source': case 'query': {
      const q = wb.queries?.find(x => x.id === r.queryId);
      if (q) openQueryEditor(q); else useUi.getState().open('queries');
    }
  }
}

/** A question that starts a useful answer about the item. */
export function askAboutLineageItem(n: LineageNode, wb: Workbook) {
  const q = n.kind === 'table' ? `summarise ${n.label}`
    : n.kind === 'measure' ? `what drives ${n.label}`
      : n.kind === 'visual' ? `explain ${n.label.replace(/^[A-Za-z ]+chart: /, '')}`
        : n.kind === 'pivot' ? `explain ${n.label}`
          : `explain ${n.label}`;
  void wb;
  useUi.getState().open('ask', { q });
}
