import { describe, it, expect } from 'vitest';
import { parseSmartArtText, smartArtText, layoutSmartArt, levelFill, nodeTextColor, smartArtSvgParts, SMARTART_LAYOUTS } from '../smartart';
import { cameraPicture, cameraRef, parseSheetRange, cameraSvgParts } from '../camera';
import { objectSvg } from '../objects';
import { createWorkbook, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../workbook';
import type { Sheet, Value } from '../types';

const inside = (n: { x: number; y: number; w: number; h: number }, w: number, h: number) => n.x >= -0.01 && n.y >= -0.01 && n.x + n.w <= w + 0.01 && n.y + n.h <= h + 0.01;

describe('SmartArt', () => {
  it('reads items and levels from outline text', () => {
    const items = parseSmartArtText('Boss\n\tSales\n\t\tNorth\n  Finance\n\n- Other');
    expect(items).toEqual([
      { text: 'Boss', level: 0 }, { text: 'Sales', level: 1 }, { text: 'North', level: 2 }, { text: 'Finance', level: 1 }, { text: 'Other', level: 0 },
    ]);
    // a level can't jump more than one below the line above
    expect(parseSmartArtText('A\n\t\t\tB').map(i => i.level)).toEqual([0, 1]);
    expect(parseSmartArtText(smartArtText(items))).toEqual(items);
  });

  it('lays out every layout inside its box', () => {
    for (const l of SMARTART_LAYOUTS) {
      const { nodes } = layoutSmartArt(l.layout, parseSmartArtText(l.sample), 460, 280);
      expect(nodes.length, l.layout).toBeGreaterThan(0);
      for (const n of nodes) expect(inside(n, 460, 280), `${l.layout} ${n.text}`).toBe(true);
    }
    expect(layoutSmartArt('cycle', [], 100, 100)).toEqual({ nodes: [], links: [] });
  });

  it('puts process steps left to right with an arrow between each, sub-points inside', () => {
    const { nodes, links } = layoutSmartArt('process', parseSmartArtText('Plan\n\tBudget\nBuild\nShip'), 400, 120);
    expect(nodes.map(n => n.text)).toEqual(['Plan', 'Build', 'Ship']);
    expect(nodes[0].sub).toEqual(['Budget']);
    expect(nodes[1].x).toBeGreaterThan(nodes[0].x + nodes[0].w);
    expect(links.filter(l => l.arrow)).toHaveLength(2);
  });

  it('places a cycle round a circle with an arc and arrowhead between neighbours', () => {
    const { nodes, links } = layoutSmartArt('cycle', parseSmartArtText('A\nB\nC\nD'), 300, 300);
    expect(nodes.every(n => n.shape === 'ellipse')).toBe(true);
    const cx = nodes.map(n => n.x + n.w / 2), cy = nodes.map(n => n.y + n.h / 2);
    expect(cy[0]).toBeLessThan(cy[2]);           // first at the top, third at the bottom
    expect(cx[1]).toBeGreaterThan(cx[3]);        // second on the right
    expect(links.filter(l => l.arrow)).toHaveLength(4);
    expect(links.filter(l => !l.arrow)).toHaveLength(4);
  });

  it('draws a hierarchy with parents centred over their children and elbow connectors', () => {
    const { nodes, links } = layoutSmartArt('hierarchy', parseSmartArtText('CEO\n\tSales\n\t\tNorth\n\t\tSouth\n\tFinance'), 600, 300);
    const by = Object.fromEntries(nodes.map(n => [n.text, n]));
    const mid = (t: string) => by[t].x + by[t].w / 2;
    expect(mid('Sales')).toBeCloseTo((mid('North') + mid('South')) / 2);
    expect(mid('CEO')).toBeCloseTo((mid('Sales') + mid('Finance')) / 2);
    expect(by.North.y).toBeGreaterThan(by.Sales.y);
    expect(by.Sales.y).toBeGreaterThan(by.CEO.y);
    expect(links).toHaveLength(2);   // one connector set per parent
  });

  it('shades levels and keeps text readable', () => {
    expect(levelFill('#4472c4', 0)).toBe('#4472c4');
    expect(levelFill('#000000', 1)).toBe('#383838');
    expect(nodeTextColor('#f0f0f0', '#ffffff')).toBe('#0f172a');
    expect(nodeTextColor('#4472c4', '#ffffff')).toBe('#ffffff');
    const svg = objectSvg({ id: 'o', kind: 'smartart', x: 0, y: 0, w: 300, h: 120, layout: 'process', text: 'A & B\nC' }, [], smartArtSvgParts('process', 'A & B\nC', 300, 120, {}));
    expect(svg).toContain('A &amp; B');
    expect(svg.match(/<path/g)!.length).toBe(3);
  });
});

function sheet(): Sheet {
  const s = createWorkbook().sheets[0];
  return { ...s, name: 'Sales 2025', rows: [['Item', 'Qty'], ['Pens', 12], ['Ink', 3]], colWidths: { 1: 50 }, hiddenRows: {}, hiddenCols: {}, merges: [], styles: { '0:0': { b: true, bg: '#ffff00' } } };
}

describe('camera (linked picture)', () => {
  const read = (sh: Sheet) => ({
    value: (r: number, c: number): Value => (sh.rows[r]?.[c] ?? null) as Value,
    text: (r: number, c: number) => String(sh.rows[r]?.[c] ?? ''),
  });

  it('pictures each cell at its place, with its text and style', () => {
    const sh = sheet();
    const { value, text } = read(sh);
    const pic = cameraPicture(sh, { r1: 0, c1: 0, r2: 2, c2: 1 }, value, text);
    expect(pic.width).toBe(DEFAULT_COL_WIDTH + 50);
    expect(pic.height).toBe(DEFAULT_ROW_HEIGHT * 3);
    expect(pic.cells).toHaveLength(6);
    const qty = pic.cells.find(c => c.r === 1 && c.c === 1)!;
    expect(qty).toMatchObject({ x: DEFAULT_COL_WIDTH, y: DEFAULT_ROW_HEIGHT, w: 50, text: '12', num: true });
    expect(pic.cells[0].style).toMatchObject({ b: true, bg: '#ffff00' });
    // it is read again each time, so a changed cell shows straight away
    sh.rows[1][1] = 99;
    expect(cameraPicture(sh, { r1: 0, c1: 0, r2: 2, c2: 1 }, value, text).cells.find(c => c.r === 1 && c.c === 1)!.text).toBe('99');
  });

  it('leaves out hidden rows and draws a merged area once', () => {
    const sh = { ...sheet(), hiddenRows: { 1: true }, merges: [{ r1: 0, c1: 0, r2: 0, c2: 1 }] };
    const { value, text } = read(sh);
    const pic = cameraPicture(sh, { r1: 0, c1: 0, r2: 2, c2: 1 }, value, text);
    expect(pic.height).toBe(DEFAULT_ROW_HEIGHT * 2);
    expect(pic.cells.map(c => `${c.r}:${c.c}`)).toEqual(['0:0', '2:0', '2:1']);
    expect(pic.cells[0].w).toBe(DEFAULT_COL_WIDTH + 50);
    expect(pic.cells[1].y).toBe(DEFAULT_ROW_HEIGHT);
  });

  it('reads references to this sheet or another, and writes them like Excel', () => {
    const sheets = [{ id: 's1', name: 'Sheet1' }, { id: 's2', name: "Bob's data" }];
    expect(parseSheetRange('B2:D4', sheets, 's1')).toEqual({ sheetId: 's1', range: { r1: 1, c1: 1, r2: 3, c2: 3 } });
    expect(parseSheetRange("='Bob''s data'!$A$1:$B$2", sheets, 's1')).toEqual({ sheetId: 's2', range: { r1: 0, c1: 0, r2: 1, c2: 1 } });
    expect(parseSheetRange('sheet1!C3', sheets, 's2')).toMatchObject({ sheetId: 's1' });
    expect(parseSheetRange('Nope!A1', sheets, 's1')).toMatch(/no sheet/);
    expect(parseSheetRange('A:Z', sheets, 's1')).toMatch(/smaller/);
    expect(cameraRef("Bob's data", { r1: 0, c1: 0, r2: 1, c2: 1 })).toBe("='Bob''s data'!$A$1:$B$2");
    expect(cameraRef('Sheet1', { r1: 4, c1: 2, r2: 4, c2: 2 })).toBe('=Sheet1!$C$5');
  });

  it('draws the picture stretched to its box for the .xlsx export', () => {
    const sh = sheet();
    const { value, text } = read(sh);
    const pic = cameraPicture(sh, { r1: 0, c1: 0, r2: 2, c2: 1 }, value, text);
    const svg = cameraSvgParts(pic, pic.width * 2, pic.height);
    expect(svg).toContain('scale(2,1)');
    expect(svg).toContain('>Pens</text>');
    expect(svg).toContain('text-anchor="end"');   // numbers on the right
    expect(svg).toContain('fill="#ffff00"');
  });
});
