import { create } from 'zustand';

export type DialogKind =
  | 'formatCells' | 'find' | 'replace' | 'sort' | 'condFormat' | 'insertFunction' | 'goalSeek'
  | 'removeDuplicates' | 'textToColumns' | 'createTable' | 'settings' | 'shortcuts' | 'goTo' | 'about'
  | 'note' | 'link' | 'dataValidation' | 'nameManager' | 'macros' | 'protect' | 'powerQuery' | 'versions' | 'ask' | 'explain' | 'print' | 'recommend' | 'insights' | 'doctor' | 'palette' | 'alerts' | 'refresh' | 'web' | 'fx'
  | 'solver' | 'dataTable' | 'scenarios' | 'iterative' | 'fiscalYear' | 'templates' | 'addons' | 'autopilot'
  | 'pasteSpecial' | 'unhideSheets' | 'comments'
  | 'getData' | 'queryEditor' | 'bigData' | 'queries'
  | 'anomalies'
  | 'help' | 'tour' | 'history' | 'automations' | 'modelExtras' | 'whatsNew' | 'definitions'
  | 'pasteData'
  | 'evaluate'
  | 'workbookDoc' | 'importReport'
  | 'insertCells'
  | 'autoSheet'
  | 'daxEnglish'
  | 'manageRules'
  | 'subtotal' | 'consolidate' | 'forecastSheet'
  | 'protectWorkbook' | 'allowEditRanges' | 'unlockRange' | 'filterViews'
  | 'customViews' | 'accessibility'
  | 'compare'
  | 'paginated'
  | 'derivedKpi'
  | 'fullReportDossier'
  | 'trainFormula'
  | 'maintenance'
  | 'security'
  | 'excelTools'
  | 'meeLabs'
  | 'plugins';

export interface TraceArrow {
  from: { sid: string; r1: number; c1: number; r2: number; c2: number };
  to: { sid: string; r: number; c: number };
}

/** A file being opened or reopened: shown as a full-screen progress card. */
export interface Loading { title: string; done: number; stage: string; startedAt: number; note?: string; /** shows a Cancel button that stops the work */ cancel?: () => void }

interface UiState {
  loading: Loading | null;
  /** Start, move or end (null) the loading screen. `done` is 0 to 1. */
  setLoading(l: { title?: string; done: number; stage: string; note?: string; cancel?: () => void } | null): void;
  showFormulas: boolean;
  /** View > Page Break Preview: pages drawn over the grid, with draggable breaks. Not saved. */
  pageBreakPreview: boolean;
  /** View > Page Layout: the sheet laid out on its printed pages */
  pageLayoutView: boolean;
  setPageLayoutView(on: boolean): void;
  setPageBreakPreview(b: boolean): void;
  zoom: number;
  /** Phones and tablets: a finger drag on the grid selects cells instead of scrolling (the touch toolbar's Select switch). Not saved. */
  touchSelect: boolean;
  setTouchSelect(b: boolean): void;
  /** which side panel is open as a drawer on phones */
  pane: 'left' | 'right' | null;
  setPane(p: 'left' | 'right' | null): void;
  dialog: { kind: DialogKind; payload?: unknown } | null;
  traceCells: { sid: string; r: number; c: number }[] | null;
  /** tracer arrows (Trace precedents / dependents): from a cell or range to a cell */
  arrows: TraceArrow[] | null;
  formatPainter: import('../engine/types').CellStyle | null;
  /** Data > Validation > Circle invalid data: the sheet whose invalid cells are circled in red (until cleared) */
  circleInvalid: string | null;
  setCircleInvalid(sheetId: string | null): void;
  /** Split panes per sheet: where the window is divided, in pixels from the grid's top-left (null = not split that way). Not saved. */
  splits: Record<string, { x: number | null; y: number | null }>;
  /** the pane of a split window that has the keyboard (edits, shortcuts and dialogs act there) */
  activePane: string;
  /** the formula bar shows several lines (Ctrl+Shift+U) */
  barExpanded: boolean;
  setBarExpanded(b: boolean): void;
  /** Background error checking: green triangles on cells with a likely mistake (on unless turned off, remembered on this device) */
  errorChecking: boolean;
  setErrorChecking(b: boolean): void;
  setSplit(sheetId: string, split: { x: number | null; y: number | null } | null): void;
  setActivePane(id: string): void;
  setShowFormulas(b: boolean): void;
  setZoom(z: number): void;
  open(kind: DialogKind, payload?: unknown): void;
  close(): void;
  setTrace(t: UiState['traceCells'], arrows?: TraceArrow[] | null): void;
  setFormatPainter(s: UiState['formatPainter']): void;
  /** Sum, count, min and max of the block selected in a big (DuckDB) table, worked out by the table view and shown on the status bar */
  bigSelStats: { sheetId: string; count: number; nums: number; sum: number; min: number | null; max: number | null } | null;
  setBigSelStats(s: UiState['bigSelStats']): void;
}

export const useUi = create<UiState>(set => ({
  loading: null,
  setLoading: l => set(st => ({ loading: l ? { title: l.title ?? st.loading?.title ?? '', done: Math.max(st.loading && !l.title ? st.loading.done : 0, Math.min(1, l.done)), stage: l.stage, note: l.note ?? (l.title ? undefined : st.loading?.note), cancel: l.cancel ?? (l.title ? undefined : st.loading?.cancel), startedAt: st.loading && !l.title ? st.loading.startedAt : Date.now() } : null })),
  showFormulas: false,
  pageBreakPreview: false,
  setPageBreakPreview: pageBreakPreview => set(pageBreakPreview ? { pageBreakPreview, pageLayoutView: false } : { pageBreakPreview }),
  pageLayoutView: false,
  setPageLayoutView: pageLayoutView => set(pageLayoutView ? { pageLayoutView, pageBreakPreview: false } : { pageLayoutView }),
  zoom: 1,
  touchSelect: false,
  setTouchSelect: touchSelect => set({ touchSelect }),
  pane: null,
  setPane: pane => set({ pane }),
  dialog: null,
  traceCells: null,
  arrows: null,
  formatPainter: null,
  circleInvalid: null,
  setCircleInvalid: circleInvalid => set({ circleInvalid }),
  splits: {},
  activePane: 'main',
  barExpanded: false,
  setBarExpanded: barExpanded => set({ barExpanded }),
  errorChecking: (() => { try { return localStorage.getItem('meebi.errorChecking') !== 'off'; } catch { return true; } })(),
  setErrorChecking: errorChecking => { try { localStorage.setItem('meebi.errorChecking', errorChecking ? 'on' : 'off'); } catch { /* not kept */ } set({ errorChecking }); },
  setSplit: (sheetId, split) => set(st => {
    const splits = { ...st.splits };
    if (split && (split.x !== null || split.y !== null)) splits[sheetId] = split; else delete splits[sheetId];
    return { splits, activePane: splits[sheetId] ? st.activePane : 'main' };
  }),
  setActivePane: activePane => set({ activePane }),
  setShowFormulas: showFormulas => set({ showFormulas }),
  setZoom: zoom => set({ zoom: Math.max(0.5, Math.min(2, Math.round(zoom * 100) / 100)) }),
  open: (kind, payload) => set({ dialog: { kind, payload } }),
  close: () => { set({ dialog: null }); requestAnimationFrame(() => window.dispatchEvent(new Event('meebi:focus-grid'))); },
  setTrace: (traceCells, arrows = null) => set({ traceCells, arrows: traceCells ? arrows : null }),
  setFormatPainter: formatPainter => set({ formatPainter }),
  bigSelStats: null,
  setBigSelStats: bigSelStats => set({ bigSelStats }),
}));
