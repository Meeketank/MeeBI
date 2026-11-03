// Offline Q&A in the desktop app: a small model built into MeeBI (see src-tauri/src/ai.rs) reads a
// request from the same headings-only prompt the website's planner gets and writes the same JSON
// plan. On the website none of this exists and every call here quietly does nothing.

import { desktop, isDesktop } from '../desktop';
import { create } from 'zustand';

export interface AiStatus { state: 'absent' | 'downloading' | 'verifying' | 'ready' | 'failed' | ''; done: number; total: number; error?: string | null; choice: 'now' | 'later' | '' }

/** The latest status, for the setup screen and Ask. */
export const useOfflineAi = create<{ status: AiStatus | null; dismissed: boolean }>(() => ({ status: null, dismissed: false }));

export async function offlineStatus(): Promise<AiStatus | null> {
  const b = desktop();
  if (!b) return null;
  try { const s = await b.invoke<AiStatus>('ai_status'); useOfflineAi.setState({ status: s }); return s; } catch { return null; }
}

export async function startOfflineSetup(): Promise<AiStatus | null> {
  const b = desktop();
  if (!b) return null;
  try { const s = await b.invoke<AiStatus>('ai_install'); useOfflineAi.setState({ status: s }); return s; } catch { return null; }
}

/** Is the offline model there to use? */
export async function offlineReady(): Promise<boolean> {
  if (!isDesktop()) return false;
  return (await offlineStatus())?.state === 'ready';
}

/** Run the planner prompt on this computer. Null when the model is not set up or fails. */
export async function offlinePlan(prompt: string): Promise<string | null> {
  const b = desktop();
  if (!b) return null;
  try { return await b.invoke<string>('ai_plan', { prompt }); } catch (e) { console.warn('Offline Q&A:', e); return null; }
}

let polling: ReturnType<typeof setInterval> | null = null;
/** Keep the status fresh while a download runs (every two seconds), then stop. */
export function watchOfflineSetup() {
  if (polling || !isDesktop()) return;
  polling = setInterval(async () => {
    const s = await offlineStatus();
    if (!s || s.state === 'ready' || s.state === 'absent') { if (polling) clearInterval(polling); polling = null; }
  }, 2000);
}

export const percent = (s: AiStatus | null) => (s && s.total ? Math.min(100, Math.round((s.done / s.total) * 100)) : 0);
