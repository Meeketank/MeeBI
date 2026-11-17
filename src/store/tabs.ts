// The same workbook open in two tabs: each tab autosaves, so without a word between them the tab
// saved last would quietly overwrite the other's newer edits. Tabs tell each other when they save a
// workbook; a tab that hears another one saved the workbook it has open stops autosaving it and asks
// which copy to keep.

export interface TabChannel { postMessage(m: unknown): void; onmessage: ((e: { data: unknown }) => void) | null; close?(): void }
interface Saved { kind: 'saved'; id: string; tab: string; at: number }

export const TAB_ID = Math.random().toString(36).slice(2) + Date.now().toString(36);

let channel: TabChannel | null = null;
let conflictHandler: ((id: string) => void) | null = null;
/** Workbooks another tab saved after this one opened them: autosave waits for the person's choice. */
const changedElsewhere = new Map<string, number>();

/** Start listening. `openId` gives the workbook this tab has open; `onConflict` runs once per conflict. */
export function startTabSync(openId: () => string | null, onConflict: (id: string) => void, make?: () => TabChannel | null): () => void {
  const c = make ? make() : typeof BroadcastChannel !== 'undefined' ? new BroadcastChannel('meebi-saves') as unknown as TabChannel : null;
  if (!c) return () => undefined;
  channel = c;
  conflictHandler = onConflict;
  c.onmessage = e => {
    const m = e.data as Saved;
    if (m?.kind !== 'saved' || m.tab === TAB_ID || m.id !== openId()) return;
    const first = !changedElsewhere.has(m.id);
    changedElsewhere.set(m.id, m.at);
    if (first) onConflict(m.id);
  };
  return () => { c.close?.(); if (channel === c) { channel = null; conflictHandler = null; } };
}

/** Tell the other tabs this tab saved a workbook. */
export function announceSave(id: string, at = Date.now()) { channel?.postMessage({ kind: 'saved', id, tab: TAB_ID, at } satisfies Saved); }

/** Has another tab saved this workbook since this tab last chose? Autosave waits while it has. */
export const savedElsewhere = (id: string) => changedElsewhere.has(id);

/** The person chose (keep this tab's copy, or load the other's): autosave goes on. */
export function resolveConflict(id: string) { changedElsewhere.delete(id); }

/** A save found on disk that another tab saved first (the message between tabs came too late, or
 * never came): treated like hearing it, so autosave waits and the person is asked once. */
export function noteSavedElsewhere(id: string) {
  const first = !changedElsewhere.has(id);
  changedElsewhere.set(id, Date.now());
  if (first) conflictHandler?.(id);
}
