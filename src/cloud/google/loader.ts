// Loads Google's scripts only when the person asks to connect, never at start-up.

const pending = new Map<string, Promise<void>>();

export class ScriptLoadError extends Error {
  constructor(public src: string, reason: string) { super(`Couldn't load ${new URL(src).host} (${reason}). Check your connection, or whether an ad or tracker blocker is stopping Google sign-in.`); this.name = 'ScriptLoadError'; }
}

/** Adds a <script> once and resolves when it has loaded. Rejects on error or after `timeoutMs`. */
export function loadScript(src: string, timeoutMs = 20_000, doc: Document = document): Promise<void> {
  const known = pending.get(src);
  if (known) return known;
  const p = new Promise<void>((resolve, reject) => {
    const el = doc.createElement('script');
    el.src = src;
    el.async = true;
    el.defer = true;
    const timer = setTimeout(() => { el.remove(); reject(new ScriptLoadError(src, 'timed out')); }, timeoutMs);
    el.onload = () => { clearTimeout(timer); resolve(); };
    el.onerror = () => { clearTimeout(timer); el.remove(); reject(new ScriptLoadError(src, 'blocked or offline')); };
    doc.head.appendChild(el);
  });
  // a failed load can be tried again later
  pending.set(src, p.catch(e => { pending.delete(src); throw e; }));
  return pending.get(src)!;
}

/** For tests. */
export function resetScriptCache() { pending.clear(); }
