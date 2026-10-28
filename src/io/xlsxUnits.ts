// Column widths and row heights between MeeBI (pixels) and Excel files (characters and points).
// MeeBI's cells are larger than Excel's: its default column is 100 px where Excel's is 64 px
// (8.43 characters), and its default row is 24 px where Excel's is 20 px (15 points). Sizes are
// scaled by those ratios both ways, so an Excel default column opens as a MeeBI default column,
// and a workbook saved as .xlsx and opened again keeps its sizes. Both file readers and the
// writer use these.

import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../engine/workbook';

const COL_SCALE = DEFAULT_COL_WIDTH / 64;
const ROW_SCALE = DEFAULT_ROW_HEIGHT / 20;
/** Excel's width unit is the width of a digit in the default font: 7 px, plus 5 px of padding. */
const DIGIT_PX = 7, PAD_PX = 5;

/** A column width from a file (characters) as MeeBI pixels. */
export const charsToPx = (chars: number) => Math.max(20, Math.round((chars * DIGIT_PX + PAD_PX) * COL_SCALE));
/** A MeeBI column width (pixels) as a file width (characters). */
export const pxToChars = (px: number) => Math.max(1, Math.round(((px / COL_SCALE - PAD_PX) / DIGIT_PX) * 100) / 100);
/** A row height from a file (points) as MeeBI pixels. */
export const ptToPx = (pt: number) => Math.max(16, Math.round(((pt * 4) / 3) * ROW_SCALE));
/** A MeeBI row height (pixels) as a file height (points). */
export const pxToPt = (px: number) => Math.round(((px / ROW_SCALE) * 3) / 4 * 100) / 100;
