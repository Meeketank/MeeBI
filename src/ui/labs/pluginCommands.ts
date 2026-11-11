// Running a plug-in's command from the command palette or the Plug-ins window: it reads the open
// sheet, the selection and the tables, and writes back over the selection, to a new sheet, or opens Ask.

import { PLUGIN_COMMANDS, runPluginCommand, type PluginCell, type PluginCommandContext } from '../../engine/plugins';
import { CellError, type Value } from '../../engine/types';
import { rangeToA1 } from '../../engine/address';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { sendSheets } from '../tools/output';

/** The most cells a command is handed from the selection; a whole-column selection is cut to the used rows first. */
const MAX_CELLS = 500_000;

const plain = (v: Value): PluginCell => (v instanceof CellError ? v.code : v ?? null);

export function commandContext(): PluginCommandContext {
  const st = useStore.getState();
  const sid = st.activeSheetId;
  const sheet = st.wb.sheets.find(s => s.id === sid);
  const sel = st.selectedRange(sid);
  const used = sheet ? Math.max(0, sheet.rows.length - 1) : 0;
  const r2 = Math.min(sel.r2, Math.max(sel.r1, used));
  const w = sel.c2 - sel.c1 + 1;
  const h = Math.max(0, Math.min(r2 - sel.r1 + 1, Math.floor(MAX_CELLS / Math.max(1, w))));
  const values: PluginCell[][] = [];
  for (let r = 0; r < h; r++) {
    const row: PluginCell[] = new Array(w);
    for (let c = 0; c < w; c++) row[c] = plain(st.engine.getValue(sid, sel.r1 + r, sel.c1 + c));
    values.push(row);
  }
  return {
    sheet: sheet?.name ?? '',
    selection: { address: rangeToA1(sel), values },
    tableNames: st.wb.tables.map(t => t.name),
    table: (name: string) => {
      const t = st.wb.tables.find(x => x.name.toLowerCase() === String(name).toLowerCase());
      const ds = t && useStore.getState().model.dataset(t.id);
      if (!ds) return null;
      const rows: PluginCell[][] = [];
      for (let i = 0; i < ds.rowCount; i++) rows.push(ds.cols.map(col => plain(col[i])));
      return { headers: ds.headers.slice(), rows };
    },
    write: (rows: PluginCell[][]) => {
      if (!Array.isArray(rows) || !rows.length) return;
      const grid = rows.map(r => (Array.isArray(r) ? r : [r]).map(v => (v === undefined ? null : typeof v === 'number' && !Number.isFinite(v) ? null : v as PluginCell)));
      useStore.getState().setRangeRaw(sid, sel.r1, sel.c1, grid, 'Plug-in command');
    },
    newSheet: (name: string, headers: string[], rows: PluginCell[][]) => {
      if (!Array.isArray(headers) || !headers.length) return;
      sendSheets([{ ds: { name: String(name || 'Plug-in result').slice(0, 31), headers: headers.map(String), rows: (rows ?? []).map(r => (Array.isArray(r) ? r : [r])) }, table: true }], String(name || 'Plug-in result'));
    },
    ask: (question: string) => useUi.getState().open('ask', { q: String(question ?? '') }),
    toast: (message: string) => useStore.getState().toast(String(message ?? '').slice(0, 400), 'info'),
  };
}

/** Run a command by its full id and say how it went. */
export function runCommand(fullId: string): boolean {
  const st = useStore.getState();
  if (!st.started) { st.toast('Open a workbook first: a plug-in command works on the open sheet.', 'info'); return false; }
  const r = runPluginCommand(fullId, commandContext());
  if (!r.ok) { st.toast(r.error, 'error'); return false; }
  if (r.message) st.toast(r.message, 'success');
  return true;
}

export const pluginCommandList = () => [...PLUGIN_COMMANDS.entries()].map(([id, v]) => ({ id, plugin: v.plugin, name: v.command.name, description: v.command.description, words: v.command.words }));
