import { create } from 'zustand';

export type DialogKind =
  | 'formatCells' | 'find' | 'replace' | 'sort' | 'condFormat' | 'insertFunction' | 'goalSeek'
  | 'removeDuplicates' | 'textToColumns' | 'createTable' | 'settings' | 'shortcuts' | 'goTo' | 'about'
  | 'note' | 'link' | 'dataValidation' | 'nameManager' | 'macros' | 'protect' | 'powerQuery' | 'versions' | 'ask' | 'explain' | 'print' | 'recommend' | 'insights' | 'doctor' | 'palette' | 'alerts' | 'refresh' | 'web' | 'fx' | 'getData' | 'queryEditor' | 'bigData' | 'queries';
  | 'note' | 'link' | 'dataValidation' | 'nameManager' | 'macros' | 'protect' | 'powerQuery' | 'versions' | 'ask' | 'explain' | 'print' | 'recommend' | 'insights' | 'doctor' | 'palette' | 'alerts' | 'refresh' | 'web' | 'fx'
  | 'solver' | 'dataTable' | 'scenarios' | 'iterative' | 'fiscalYear' | 'templates';

export interface TraceArrow {
  from: { sid: string; r1: number; c1: number; r2: number; c2: number };
  to: { sid: string; r: number; c: number };
}

interface UiState {
  showFormulas: boolean;
  zoom: number;
  /** which side panel is open as a drawer on phones */
  pane: 'left' | 'right' | null;
  setPane(p: 'left' | 'right' | null): void;
  dialog: { kind: DialogKind; payload?: unknown } | null;
  traceCells: { sid: string; r: number; c: number }[] | null;
  /** tracer arrows (Trace precedents / dependents): from a cell or range to a cell */
  arrows: TraceArrow[] | null;
  formatPainter: import('../engine/types').CellStyle | null;
  setShowFormulas(b: boolean): void;
  setZoom(z: number): void;
  open(kind: DialogKind, payload?: unknown): void;
  close(): void;
  setTrace(t: UiState['traceCells'], arrows?: TraceArrow[] | null): void;
  setFormatPainter(s: UiState['formatPainter']): void;
}

export const useUi = create<UiState>(set => ({
  showFormulas: false,
  zoom: 1,
  pane: null,
  setPane: pane => set({ pane }),
  dialog: null,
  traceCells: null,
  arrows: null,
  formatPainter: null,
  setShowFormulas: showFormulas => set({ showFormulas }),
  setZoom: zoom => set({ zoom: Math.max(0.5, Math.min(2, Math.round(zoom * 10) / 10)) }),
  open: (kind, payload) => set({ dialog: { kind, payload } }),
  close: () => { set({ dialog: null }); requestAnimationFrame(() => window.dispatchEvent(new Event('meebi:focus-grid'))); },
  setTrace: (traceCells, arrows = null) => set({ traceCells, arrows: traceCells ? arrows : null }),
  setFormatPainter: formatPainter => set({ formatPainter }),
}));
