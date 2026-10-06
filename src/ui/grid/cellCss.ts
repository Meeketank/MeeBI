// CSS for the richer cell formats from Format Cells: border line styles and
// diagonals, fill patterns and gradients, text angle, underline styles and
// super/subscript. Shared by the grid and the printed sheet.

import type React from 'react';
import type { CellStyle, LineStyle, FillPattern, HAlign } from '../../engine/types';

export const LINE_STYLES: { style: LineStyle; label: string }[] = [
  { style: 'hair', label: 'Hairline' }, { style: 'dotted', label: 'Dotted' }, { style: 'dashDot', label: 'Dash dot' }, { style: 'dashed', label: 'Dashed' },
  { style: 'thin', label: 'Thin' }, { style: 'mediumDashed', label: 'Medium dashed' }, { style: 'medium', label: 'Medium' }, { style: 'thick', label: 'Thick' }, { style: 'double', label: 'Double' },
];

/** A CSS border for an Excel line style. */
export function borderCss(color: string, style: LineStyle = 'thin'): string {
  switch (style) {
    case 'hair': return `1px dotted ${color}`;
    case 'dotted': return `1px dotted ${color}`;
    case 'dashed': case 'dashDot': return `1px dashed ${color}`;
    case 'medium': return `2px solid ${color}`;
    case 'mediumDashed': return `2px dashed ${color}`;
    case 'thick': return `3px solid ${color}`;
    case 'double': return `3px double ${color}`;
    default: return `1px solid ${color}`;
  }
}

export const PATTERNS: { pat: FillPattern; label: string }[] = [
  { pat: 'darkGray', label: '75% gray' }, { pat: 'mediumGray', label: '50% gray' }, { pat: 'lightGray', label: '25% gray' }, { pat: 'gray125', label: '12.5% gray' }, { pat: 'gray0625', label: '6.25% gray' },
  { pat: 'darkHorizontal', label: 'Thick horizontal stripe' }, { pat: 'darkVertical', label: 'Thick vertical stripe' }, { pat: 'darkDown', label: 'Thick reverse diagonal stripe' }, { pat: 'darkUp', label: 'Thick diagonal stripe' },
  { pat: 'darkGrid', label: 'Thick diagonal crosshatch' }, { pat: 'darkTrellis', label: 'Thick trellis' },
  { pat: 'lightHorizontal', label: 'Thin horizontal stripe' }, { pat: 'lightVertical', label: 'Thin vertical stripe' }, { pat: 'lightDown', label: 'Thin reverse diagonal stripe' }, { pat: 'lightUp', label: 'Thin diagonal stripe' },
  { pat: 'lightGrid', label: 'Thin horizontal crosshatch' }, { pat: 'lightTrellis', label: 'Thin diagonal crosshatch' },
];

/** CSS background layers for a fill pattern. */
export function patternCss(pat: FillPattern, color = '#000000'): { backgroundImage: string; backgroundSize?: string } {
  const stripes = (deg: number, on: number, period: number) => `repeating-linear-gradient(${deg}deg, ${color} 0 ${on}px, transparent ${on}px ${period}px)`;
  const dots = (r: number, size: number) => ({ backgroundImage: `radial-gradient(${color} ${r}px, transparent ${r + 0.2}px)`, backgroundSize: `${size}px ${size}px` });
  switch (pat) {
    case 'darkGray': return { backgroundImage: `radial-gradient(transparent 0.7px, ${color} 0.9px)`, backgroundSize: '3px 3px' };
    case 'mediumGray': return dots(1, 3);
    case 'lightGray': return dots(0.8, 4);
    case 'gray125': return dots(0.7, 5);
    case 'gray0625': return dots(0.6, 7);
    case 'darkHorizontal': return { backgroundImage: stripes(0, 2, 4) };
    case 'darkVertical': return { backgroundImage: stripes(90, 2, 4) };
    case 'darkDown': return { backgroundImage: stripes(45, 2, 5) };
    case 'darkUp': return { backgroundImage: stripes(-45, 2, 5) };
    case 'darkGrid': return { backgroundImage: `${stripes(45, 2, 5)}, ${stripes(-45, 2, 5)}` };
    case 'darkTrellis': return { backgroundImage: `${stripes(45, 2, 4)}, ${stripes(-45, 2, 4)}` };
    case 'lightHorizontal': return { backgroundImage: stripes(0, 1, 4) };
    case 'lightVertical': return { backgroundImage: stripes(90, 1, 4) };
    case 'lightDown': return { backgroundImage: stripes(45, 1, 5) };
    case 'lightUp': return { backgroundImage: stripes(-45, 1, 5) };
    case 'lightGrid': return { backgroundImage: `${stripes(0, 1, 5)}, ${stripes(90, 1, 5)}` };
    case 'lightTrellis': return { backgroundImage: `${stripes(45, 1, 5)}, ${stripes(-45, 1, 5)}` };
  }
}

export function gradientCss(g: NonNullable<CellStyle['grad']>): string {
  switch (g.dir) {
    case 'v': return `linear-gradient(to bottom, ${g.c1}, ${g.c2})`;
    case 'up': return `linear-gradient(to top right, ${g.c1}, ${g.c2})`;
    case 'down': return `linear-gradient(to bottom right, ${g.c1}, ${g.c2})`;
    case 'center': return `radial-gradient(circle, ${g.c1}, ${g.c2})`;
    default: return `linear-gradient(to right, ${g.c1}, ${g.c2})`;
  }
}

/** Diagonal border lines as a background layer (drawn under the text). */
export function diagonalCss(dg: NonNullable<CellStyle['dg']>): string | undefined {
  const w = dg.style === 'thick' ? 3 : dg.style === 'medium' ? 2 : 1;
  const line = (dir: 'to top right' | 'to bottom right', c: string) => `linear-gradient(${dir}, transparent calc(50% - ${w / 2}px), ${c} calc(50% - ${w / 2}px), ${c} calc(50% + ${w / 2}px), transparent calc(50% + ${w / 2}px))`;
  const layers = [dg.up && line('to top right', dg.up), dg.down && line('to bottom right', dg.down)].filter(Boolean);
  return layers.length ? layers.join(', ') : undefined;
}

/** Background (fill colour, pattern, gradient, diagonals) for a cell. */
export function fillCss(st: CellStyle): React.CSSProperties {
  const layers: string[] = [];
  const sizes: string[] = [];
  if (st.dg) { const d = diagonalCss(st.dg); if (d) d.split(/,\s*(?=linear-gradient)/).forEach(l => { layers.push(l); sizes.push('100% 100%'); }); }
  if (st.pat) { const p = patternCss(st.pat, st.pc); p.backgroundImage.split(/,\s*(?=(?:repeating-|radial-))/).forEach(l => { layers.push(l); sizes.push(p.backgroundSize ?? 'auto'); }); }
  if (st.grad) { layers.push(gradientCss(st.grad)); sizes.push('100% 100%'); }
  if (!layers.length) return {};
  return { backgroundImage: layers.join(', '), backgroundSize: sizes.join(', ') };
}

/** Underline, strikethrough and super/subscript. */
export function textDecoCss(st: CellStyle): React.CSSProperties {
  const deco = [(st.u || st.u2) && 'underline', st.s && 'line-through'].filter(Boolean).join(' ');
  return { textDecorationLine: deco || undefined, textDecorationStyle: st.u2 ? 'double' : undefined };
}

/** CSS text-align for any horizontal alignment (fill and centre-across fall back to their closest look). */
export function textAlignCss(ha: HAlign | undefined): React.CSSProperties['textAlign'] {
  if (!ha) return undefined;
  if (ha === 'centerAcross') return 'center';
  if (ha === 'fill') return 'left';
  if (ha === 'distributed') return 'justify';
  return ha;
}

/** The text span inside a cell: angle, stacked text, super/subscript. */
export function textSpanCss(st: CellStyle): React.CSSProperties | undefined {
  const out: React.CSSProperties = {};
  if (st.vert) Object.assign(out, { writingMode: 'vertical-rl', textOrientation: 'upright', letterSpacing: '-0.1em' });
  else if (st.rot) Object.assign(out, { transform: `rotate(${-st.rot}deg)`, transformOrigin: 'center', display: 'inline-block', whiteSpace: 'nowrap' });
  if (st.sup) Object.assign(out, { fontSize: '0.72em', position: 'relative', top: '-0.45em' });
  if (st.sub) Object.assign(out, { fontSize: '0.72em', position: 'relative', top: '0.3em' });
  return Object.keys(out).length ? out : undefined;
}
