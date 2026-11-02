import { describe, it, expect } from 'vitest';
import { ocrCellValue, decimalSlips, skewAngle } from '../tools/ocrNumbers';

function page(w: number, h: number, deg: number): Uint8Array {
  const g = new Uint8Array(w * h).fill(255);
  const t = Math.tan((deg * Math.PI) / 180);
  for (let row = 40; row < h - 40; row += 30) for (let x = 20; x < w - 20; x++) {
    if ((x >> 3) % 3 === 2) continue; // gaps between "words"
    const y = Math.round(row + (x - w / 2) * t);
    for (let d = 0; d < 3; d++) if (y + d >= 0 && y + d < h) g[(y + d) * w + x] = 0;
  }
  return g;
}

describe('Image to Excel: numbers read from a picture', () => {
  it('reads amounts as numbers, not text', () => {
    expect(ocrCellValue('(1,234)')).toBe(-1234);
    expect(ocrCellValue('12.5%')).toBeCloseTo(0.125);
    expect(ocrCellValue('$1,200')).toBe(1200);
    expect(ocrCellValue('1.234,56')).toBe(1234.56);
    expect(ocrCellValue('42')).toBe(42);
    expect(ocrCellValue('007')).toBe('007');
    expect(ocrCellValue('Pens')).toBe('Pens');
    expect(ocrCellValue('')).toBe(null);
  });

  it('flags a number whose decimal point was lost', () => {
    const cells = [['Item', 'Price'], ['Pens', '12.50'], ['Ink', '1250'], ['Pads', '7.25'], ['Clips', '3.10'], ['Total', '35.35']];
    expect(decimalSlips(cells, 0)).toEqual(['2,1']);
    // without a printed total the odd one out is still flagged
    expect(decimalSlips(cells.slice(0, 5), 0)).toEqual(['2,1']);
    // a total that adds up flags nothing
    expect(decimalSlips([['Item', 'Qty'], ['A', '10'], ['B', '1250'], ['C', '30'], ['Total', '1290']], 0)).toEqual([]);
  });

  it('finds how far a photographed page is turned', () => {
    expect(skewAngle(page(600, 400, 0), 600, 400)).toBe(0);
    expect(Math.abs(skewAngle(page(600, 400, 3), 600, 400) - 3)).toBeLessThanOrEqual(0.5);
    expect(Math.abs(skewAngle(page(600, 400, -5), 600, 400) + 5)).toBeLessThanOrEqual(0.5);
  });
});
