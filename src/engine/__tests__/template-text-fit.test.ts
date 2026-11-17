// No text cut off in a ready-made sheet: every heading's row is tall enough for its wrapped lines,
// every word of a wrapped heading fits its column, and a label that a filled neighbour stops is
// wide enough or wrapped.
import { describe, it, expect } from 'vitest';
import '../finance/toolkits';
import '../finance/departments';
import { TEMPLATES, buildTemplate } from '../finance/templates';
import { textWidth, wrappedLines } from '../finance/builder';
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../workbook';
import type { Sheet } from '../types';

function clipped(sh: Sheet): string[] {
  const out: string[] = [];
  const w = (c: number) => sh.colWidths[c] ?? DEFAULT_COL_WIDTH;
  const h = (r: number) => sh.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
  const filled = (r: number, c: number) => c >= 0 && sh.rows[r]?.[c] != null && sh.rows[r]?.[c] !== '';
  sh.rows.forEach((row, r) => row.forEach((v, c) => {
    if (typeof v !== 'string' || !v || v[0] === '=') return;
    if (sh.merges.some(m => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2)) return;
    const st = sh.styles[`${r}:${c}`];
    const fs = st?.fs ?? 11;
    if (st?.wrap) {
      const word = Math.max(...v.split(/\s+/).map(x => textWidth(x, fs, st.b)));
      if (word + 12 > w(c) + 0.5) out.push(`${sh.name} ${r}:${c} "${v}" word too wide`);
      const lines = wrappedLines(v, w(c) - 12, fs, st.b);
      if (lines * Math.round(fs * 1.2 * 1.3) + 8 > h(r)) out.push(`${sh.name} ${r}:${c} "${v}" needs ${lines} lines, row is ${h(r)}px`);
      return;
    }
    if (textWidth(v, fs, st?.b) + 12 <= w(c) + 0.5) return;
    const blocked = st?.ha === 'center' ? filled(r, c - 1) || filled(r, c + 1) : st?.ha === 'right' ? filled(r, c - 1) : filled(r, c + 1);
    if (blocked) out.push(`${sh.name} ${r}:${c} "${v}" cut off`);
  }));
  return out;
}

describe('ready-made sheets show all their text', () => {
  for (const t of TEMPLATES) {
    it(t.title, () => {
      for (const example of [false, true]) {
        const sh = buildTemplate(t.kind, { example } as never);
        expect(clipped(sh)).toEqual([]);
      }
    });
  }
  it('the payroll headings get a taller row', () => {
    const sh = buildTemplate('payroll' as never, {});
    const r = sh.rows.findIndex(row => row?.includes('Income tax withheld'));
    expect(sh.rowHeights[r]).toBeGreaterThan(DEFAULT_ROW_HEIGHT);
  });
});
