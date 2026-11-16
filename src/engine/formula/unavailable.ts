// Functions MeeBI knows by name but can't work out, because they need a service MeeBI never calls
// (Microsoft's or Google's online services, an Analysis Services cube, Windows DLLs). They return
// #N/A with the reason. Opening a file that uses one says so, and the supported-features list
// (docs/supported-features.md) names them.

export const UNAVAILABLE = new Map<string, string>();

export function markUnavailable(names: string[], why: string): void {
  for (const n of names) UNAVAILABLE.set(n.toUpperCase(), why);
}
