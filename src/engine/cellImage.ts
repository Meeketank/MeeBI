// IMAGE(source, [alt_text], [sizing], [height], [width]) draws a picture in
// its cell. The formula's value is the alt text (so it sorts, filters and
// exports as text); the grid reads the arguments here to draw the picture.
// Google's SPARKLINE(data, [options]) is drawn the same way, as an SVG of
// its values.

import type { Raw } from './types';
import { parse } from './formula/parser';
import { nodeToString } from './explain';
import { Matrix, type Result } from './formula/evaluator';
import { sparklineSvg } from './formula/functions-google';

export interface CellImage { src: string; alt: string; sizing: 0 | 1 | 2 | 3; height?: number; width?: number }

const IMAGE_RE = /^=\s*(?:_xlfn\.)?IMAGE\s*\(/i;
const SPARKLINE_RE = /^=\s*SPARKLINE\s*\(/i;

/** The picture an =IMAGE(...) cell shows, or null for any other cell. `evaluate` works out one argument. */
export function cellImage(raw: Raw | undefined, evaluate: (formula: string) => Result): CellImage | null {
  if (typeof raw === 'string' && SPARKLINE_RE.test(raw)) return sparkline(raw, evaluate);
  if (typeof raw !== 'string' || !IMAGE_RE.test(raw)) return null;
  let n;
  try { n = parse(raw.slice(1).replace(/_xlfn\./gi, '')); } catch { return null; }
  if (n.k !== 'call' || n.name.toUpperCase() !== 'IMAGE' || !n.args.length) return null;
  const arg = (i: number) => {
    const a = n.args[i];
    if (!a || a.k === 'empty') return null;
    const r = evaluate('=' + nodeToString(a));
    const v = r instanceof Matrix ? r.get(0, 0) : r;
    return v === null || typeof v === 'object' ? null : v;
  };
  const src = String(arg(0) ?? '').trim();
  // web pictures and pictures held in the workbook only (no local files, no scripts)
  if (!/^(https?:\/\/|data:image\/(png|jpe?g|gif|webp|svg\+xml|bmp);)/i.test(src)) return null;
  const sizing = Number(arg(2) ?? 0);
  const h = Number(arg(3)), w = Number(arg(4));
  return {
    src, alt: String(arg(1) ?? ''),
    sizing: (sizing === 1 || sizing === 2 || sizing === 3 ? sizing : 0) as CellImage['sizing'],
    height: sizing === 3 && h > 0 ? h : undefined, width: sizing === 3 && w > 0 ? w : undefined,
  };
}

/** The drawing of a =SPARKLINE(data, [options]) cell; it fills the cell. */
function sparkline(raw: string, evaluate: (formula: string) => Result): CellImage | null {
  let n;
  try { n = parse(raw.slice(1)); } catch { return null; }
  if (n.k !== 'call' || n.name.toUpperCase() !== 'SPARKLINE' || !n.args.length || n.args[0].k === 'empty') return null;
  const args = n.args;
  const block = (i: number) => {
    const a = args[i];
    if (!a || a.k === 'empty') return null;
    const r = evaluate('=' + nodeToString(a));
    return r instanceof Matrix ? r : new Matrix([[r === null || typeof r === 'object' ? null : r]]);
  };
  const svg = sparklineSvg(block(0)!, block(1));
  return { src: 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg), alt: '', sizing: 1 };
}

/** CSS for the picture inside a cell of the given size (Excel's four sizing modes). */
export function imageCss(img: CellImage, cellW: number, cellH: number): Record<string, string | number> {
  switch (img.sizing) {
    case 1: return { width: cellW - 2, height: cellH - 2, objectFit: 'fill' };
    case 2: return { maxWidth: 'none', maxHeight: 'none' };
    case 3: return { width: img.width ?? cellW - 2, height: img.height ?? cellH - 2, objectFit: 'fill' };
    default: return { maxWidth: cellW - 2, maxHeight: cellH - 2, objectFit: 'contain' };
  }
}
