// Largest and smallest of a list without spreading it into Math.max / Math.min, which overflows
// the call stack past roughly a hundred thousand values (a column of a big sheet).
export function maxOf(xs: Iterable<number>, empty = -Infinity): number { let m = -Infinity, any = false; for (const x of xs) { any = true; if (x > m) m = x; } return any ? m : empty; }
export function minOf(xs: Iterable<number>, empty = Infinity): number { let m = Infinity, any = false; for (const x of xs) { any = true; if (x < m) m = x; } return any ? m : empty; }
