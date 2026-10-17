// Readable text: picks a font colour that can be seen on a cell's fill, the
// way a careful designer would (WCAG contrast). Used when drawing cells and by
// auto-format, so white-on-white or dark-on-navy text never happens.

const cache = new Map<string, string | undefined>();

function rgb(hex: string): [number, number, number] | null {
  let h = hex.trim().replace(/^#/, '');
  if (h.length === 3) h = h.split('').map(x => x + x).join('');
  if (h.length === 8) h = h.slice(2);
  if (!/^[0-9a-f]{6}$/i.test(h)) return null;
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
}

const NAMED: Record<string, string> = { white: '#ffffff', black: '#000000', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00', gray: '#808080', grey: '#808080', orange: '#ffa500' };

/** Relative luminance (0 = black, 1 = white). */
export function luminance(color: string): number | null {
  const c = rgb(NAMED[color.toLowerCase()] ?? color);
  if (!c) return null;
  const [r, g, b] = c.map(v => { const s = v / 255; return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4; });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/** WCAG contrast ratio between two colours (1–21). */
export function contrastRatio(a: string, b: string): number {
  const la = luminance(a), lb = luminance(b);
  if (la === null || lb === null) return 21;
  const [hi, lo] = la > lb ? [la, lb] : [lb, la];
  return (hi + 0.05) / (lo + 0.05);
}

/**
 * The font colour to draw with on a fill: the given one when it is readable
 * (contrast ≥ 3, the large-text minimum), otherwise near-black or white, whichever reads better.
 * Returns undefined when the default (dark) text is fine.
 */
export function readableOn(fc: string | undefined, bg: string | undefined): string | undefined {
  const key = `${fc ?? ''}|${bg ?? ''}`;
  if (cache.has(key)) return cache.get(key);
  const back = bg ?? '#ffffff';
  const front = fc ?? '#111827';
  let out: string | undefined = fc;
  if (contrastRatio(front, back) < 3) {
    out = contrastRatio('#111827', back) >= contrastRatio('#ffffff', back) ? '#111827' : '#ffffff';
  }
  if (cache.size > 2000) cache.clear();
  cache.set(key, out);
  return out;
}
