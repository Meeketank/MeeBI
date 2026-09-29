// Conditional formatting evaluation (highlight rules, colour scales, data bars).

import type { Sheet, Value, CellStyle, CondFormat } from '../../engine/types';
import { isError } from '../../engine/types';
import { makeConditionTest } from '../../engine/model';
import { inRange } from '../../engine/address';

export interface CfResult { style?: CellStyle; bar?: { pct: number; color: string } }

function mix(a: string, b: string, t: number): string {
  const pa = [1, 3, 5].map(i => parseInt(a.slice(i, i + 2), 16));
  const pb = [1, 3, 5].map(i => parseInt(b.slice(i, i + 2), 16));
  return '#' + pa.map((x, i) => Math.round(x + (pb[i] - x) * t).toString(16).padStart(2, '0')).join('');
}

export function buildCondFormats(sheet: Sheet, getValue: (r: number, c: number) => Value): (r: number, c: number, v: Value) => CfResult | null {
  if (!sheet.condFormats.length) return () => null;
  const compiled = sheet.condFormats.map((cf: CondFormat) => {
    const nums: number[] = [];
    const counts = new Map<string, number>();
    const needStats = cf.kind !== 'rule' || ['top10', 'aboveAvg', 'belowAvg', 'duplicate', 'unique'].includes(cf.op);
    if (needStats) {
      const r2 = Math.min(cf.range.r2, sheet.rows.length - 1);
      for (let r = cf.range.r1; r <= r2; r++) for (let c = cf.range.c1; c <= cf.range.c2; c++) {
        const v = getValue(r, c);
        if (typeof v === 'number') nums.push(v);
        if (v !== null && v !== '' && !isError(v)) { const k = String(v).toLowerCase(); counts.set(k, (counts.get(k) || 0) + 1); }
      }
    }
    const min = nums.length ? Math.min(...nums) : 0, max = nums.length ? Math.max(...nums) : 0;
    const avg = nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
    let test: (v: Value) => boolean = () => false;
    if (cf.kind === 'rule') {
      switch (cf.op) {
        case 'top10': { const n = Math.max(1, parseInt(cf.value) || 10); const thr = [...nums].sort((a, b) => b - a)[Math.min(n, nums.length) - 1]; test = v => typeof v === 'number' && v >= thr; break; }
        case 'aboveAvg': test = v => typeof v === 'number' && v > avg; break;
        case 'belowAvg': test = v => typeof v === 'number' && v < avg; break;
        case 'duplicate': test = v => v !== null && v !== '' && (counts.get(String(v).toLowerCase()) || 0) > 1; break;
        case 'unique': test = v => v !== null && v !== '' && (counts.get(String(v).toLowerCase()) || 0) === 1; break;
        default: { const t = makeConditionTest(cf.op, cf.value, cf.value2); test = v => !isError(v) && (cf.op === 'blank' || cf.op === 'notBlank' || (v !== null && v !== '')) && t(v); }
      }
    }
    return { cf, min, max, test };
  });
  return (r, c, v) => {
    let out = null as CfResult | null;
    for (const { cf, min, max, test } of compiled) {
      if (!inRange(cf.range, r, c)) continue;
      if (cf.kind === 'rule') {
        if (test(v)) out = { ...(out || {}), style: { ...(out?.style || {}), ...cf.style } };
      } else if (cf.kind === 'scale' && typeof v === 'number') {
        const t = max === min ? 0.5 : (v - min) / (max - min);
        const bg = cf.mid ? (t < 0.5 ? mix(cf.min, cf.mid, t * 2) : mix(cf.mid, cf.max, (t - 0.5) * 2)) : mix(cf.min, cf.max, t);
        out = { ...(out || {}), style: { ...(out?.style || {}), bg } };
      } else if (cf.kind === 'bar' && typeof v === 'number') {
        const lo = Math.min(0, min);
        const pct = max === lo ? 0 : Math.max(0, Math.min(1, (v - lo) / (max - lo)));
        out = { ...(out || {}), bar: { pct, color: cf.color } };
      }
    }
    return out;
  };
}

export const SCALE_PRESETS = [
  { label: 'Green – Yellow – Red', min: '#63be7b', mid: '#ffeb84', max: '#f8696b' },
  { label: 'Red – Yellow – Green', min: '#f8696b', mid: '#ffeb84', max: '#63be7b' },
  { label: 'White – Green', min: '#ffffff', max: '#63be7b' },
  { label: 'White – Blue', min: '#ffffff', max: '#5a8ac6' },
  { label: 'White – Red', min: '#ffffff', max: '#f8696b' },
];

export const HIGHLIGHT_STYLES: { label: string; style: CellStyle }[] = [
  { label: 'Light red fill, dark red text', style: { bg: '#ffc7ce', fc: '#9c0006' } },
  { label: 'Yellow fill, dark yellow text', style: { bg: '#ffeb9c', fc: '#9c5700' } },
  { label: 'Green fill, dark green text', style: { bg: '#c6efce', fc: '#006100' } },
  { label: 'Bold red text', style: { fc: '#dc2626', b: true } },
  { label: 'Blue fill', style: { bg: '#dbeafe', fc: '#1e3a8a' } },
];
