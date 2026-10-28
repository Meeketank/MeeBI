// Crash recovery. Autosave already keeps every edit in this browser, but after a crash, a
// power cut or a killed tab nobody tells the person their work is safe. Each open tab keeps a
// small "still open" note with a heartbeat. Closing or reloading the page removes it; a note
// whose heartbeat stopped means that tab ended without closing, and the start screen offers the
// workbook it had open.

const KEY = 'meebi.openSessions';
/** A tab that hasn't beaten for this long is gone. */
export const STALE_MS = 20_000;
const BEAT_MS = 5_000;

export interface OpenSession { tab: string; wbId: string; name: string; beat: number; opened: number }

type Store = Pick<Storage, 'getItem' | 'setItem'>;
const storage = (): Store | null => { try { return typeof localStorage === 'undefined' ? null : localStorage; } catch { return null; } };

export function readSessions(s: Store | null = storage()): OpenSession[] {
  try { const v = JSON.parse(s?.getItem(KEY) ?? '[]'); return Array.isArray(v) ? v : []; } catch { return []; }
}
function writeSessions(list: OpenSession[], s: Store | null = storage()) {
  try { s?.setItem(KEY, JSON.stringify(list)); } catch { /* private window: no recovery notes */ }
}

/** Sessions whose tab stopped without closing: crashed, killed or powered off. */
export function crashedSessions(list: OpenSession[], now = Date.now(), liveTab?: string): OpenSession[] {
  const seen = new Set<string>();
  return list
    .filter(x => x.tab !== liveTab && now - x.beat > STALE_MS)
    .sort((a, b) => b.beat - a.beat)
    // one offer per workbook, the newest
    .filter(x => !seen.has(x.wbId) && seen.add(x.wbId));
}

const tabId = Math.random().toString(36).slice(2) + Date.now().toString(36);
let timer: ReturnType<typeof setInterval> | null = null;

function beat(wbId: string, name: string) {
  const list = readSessions();
  const mine = list.find(x => x.tab === tabId);
  const now = Date.now();
  // the workbook this tab now has open replaces any leftover crash note for it
  const rest = list.filter(x => x.tab !== tabId && !(x.wbId === wbId && now - x.beat > STALE_MS));
  writeSessions([...rest, { tab: tabId, wbId, name, beat: now, opened: mine?.wbId === wbId ? mine.opened : now }]);
}

/** This tab has `wbId` open (call again when the workbook or its name changes). */
export function markOpen(wbId: string, name: string) {
  beat(wbId, name);
  if (timer) clearInterval(timer);
  timer = setInterval(() => beat(wbId, name), BEAT_MS);
}

/** This tab closed its workbook normally. */
export function markClosed() {
  if (timer) { clearInterval(timer); timer = null; }
  writeSessions(readSessions().filter(x => x.tab !== tabId));
}

/** The person has seen (recovered or dismissed) the crash note for this workbook. */
export function dismissCrash(wbId: string) {
  const now = Date.now();
  writeSessions(readSessions().filter(x => !(x.wbId === wbId && x.tab !== tabId && now - x.beat > STALE_MS)));
}

export const pendingCrashes = () => crashedSessions(readSessions(), Date.now(), tabId);
