// More MeeVisuals: streamgraph, Nightingale rose, icicle, parallel coordinates, quadrant chart and
// beeswarm. Plain SVG from the visual's query, with the same tooltips and cross-filtering as the rest.

import { useMemo } from 'react';
import { mix } from '../../engine/reportTheme';
import { colorAt, useReportTheme } from './visualData';
import { Note, useBox, useTip, type ExtraProps } from './extraParts';
import { Frame, XLabels, arcPath, clip, num, pick, polar, rowsOf, ticks, useAxisBox, useCats, useMarks, type Filters, type Node } from './MeeVisuals';
import { maxOf, minOf } from '../../engine/safeMath';

const TAU = Math.PI * 2;

// ── MeeStream (streamgraph) ─────────────────────────────────────────────

/** Stack layers around a centre line: for each period, the bottom and top of every layer (in value units). */
export function streamLayout(values: number[][]): { lo: number[]; hi: number[] }[] {
  const periods = values[0]?.length ?? 0;
  const out = values.map(() => ({ lo: new Array<number>(periods).fill(0), hi: new Array<number>(periods).fill(0) }));
  for (let i = 0; i < periods; i++) {
    const total = values.reduce((a, l) => a + Math.max(0, l[i] || 0), 0);
    let y = -total / 2;
    values.forEach((l, s) => { const n = Math.max(0, l[i] || 0); out[s].lo[i] = y; y += n; out[s].hi[i] = y; });
  }
  return out;
}

/** A smooth line through points, flat at each point so layers never overshoot. */
function smooth(pts: (readonly [number, number])[], start = true): string {
  let d = start ? `M${pts[0][0]},${pts[0][1]}` : `L${pts[0][0]},${pts[0][1]}`;
  for (let i = 1; i < pts.length; i++) { const [x0, y0] = pts[i - 1], [x1, y1] = pts[i], mx = (x0 + x1) / 2; d += `C${mx},${y0} ${mx},${y1} ${x1},${y1}`; }
  return d;
}

export function StreamVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const data = useMemo(() => {
    const cats: string[] = [], at = new Map<string, number>();
    for (const r of res.rows) if (r.keys.length && !at.has(r.keys[0].key)) { at.set(r.keys[0].key, cats.length); cats.push(r.keys[0].label); }
    const totals = new Map<string, number>();
    for (const r of res.rows) if (r.series) totals.set(r.series.key, (totals.get(r.series.key) ?? 0) + Math.max(0, num(r.values[0]) ?? 0));
    // the biggest layers sit in the middle, where they move least
    const ranked = [...res.seriesKeys].sort((a, b) => (totals.get(b.key) ?? 0) - (totals.get(a.key) ?? 0)).slice(0, 14);
    const series: typeof ranked = [];
    ranked.forEach((s, i) => (i % 2 ? series.push(s) : series.unshift(s)));
    const idx = new Map(series.map((s, i) => [s.key, i]));
    const values = series.map(() => new Array<number>(cats.length).fill(0));
    for (const r of res.rows) { const si = r.series ? idx.get(r.series.key) : undefined, ci = r.keys.length ? at.get(r.keys[0].key) : undefined; if (si !== undefined && ci !== undefined) values[si][ci] = Math.max(0, num(r.values[0]) ?? 0); }
    return { cats, series, values, layout: streamLayout(values), order: new Map(ranked.map((s, i) => [s.key, i])) };
  }, [res]);
  if (!v.series) return <Note text="Add a period on the X-axis, a field in Legend for the layers, and a value." />;
  if (data.cats.length < 2 || !data.series.length) return <Note text="A streamgraph needs at least two periods." />;
  const labelW = Math.min(130, Math.max(60, size.w * 0.18));
  const { x0, x1, y0, y1 } = useAxisBox(size, 30, 22);
  const span = Math.max(1e-9, ...data.cats.map((_, i) => data.values.reduce((a, l) => a + l[i], 0)));
  const X = (i: number) => x0 + (i / (data.cats.length - 1)) * (x1 - labelW - x0);
  const Y = (n: number) => (y0 + y1) / 2 - (n / span) * (y1 - y0 - 6);
  const pal = v.format.palette ?? theme.dataColors;
  const sf = v.series;
  const last = data.cats.length - 1;
  return (
    <Frame setRef={ref} size={size} label="Streamgraph" onLeave={m.hide} tip={m.tip}>
      <XLabels labels={data.cats} x={X} y={y1} theme={theme} />
      {data.series.map((s, si) => {
        const l = data.layout[si], c = colorAt(data.order.get(s.key) ?? si, pal);
        const top = data.cats.map((_, i) => [X(i), Y(l.hi[i])] as const), bottom = data.cats.map((_, i) => [X(i), Y(l.lo[i])] as const).reverse();
        const total = data.values[si].reduce((a, b) => a + b, 0);
        const peak = data.values[si].indexOf(maxOf(data.values[si]));
        const midY = Y((l.lo[last] + l.hi[last]) / 2), thick = Math.abs(Y(l.lo[last]) - Y(l.hi[last]));
        return (
          <g key={s.key} opacity={m.on(s.key) ? 1 : 0.25} {...m.handlers(s.key, s.label, [s.label, `Total: ${fmt(total)}`, `Peak: ${data.cats[peak]} (${fmt(data.values[si][peak])})`, `Latest: ${fmt(data.values[si][last])}`], [{ field: sf, values: [s.key] }])}>
            <path d={`${smooth(top)}${smooth(bottom, false)}Z`} fill={c} opacity={0.9} stroke={theme.card} strokeWidth={0.75} />
            {thick > 11 && <text x={X(last) + 8} y={midY} dy="0.35em" fontSize={11} fill={theme.foreground}>{clip(s.label, Math.floor(labelW / 6.4))}</text>}
          </g>
        );
      })}
    </Frame>
  );
}

// ── MeeRose (Nightingale rose) ──────────────────────────────────────────

export function RoseVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const rows = useMemo(() => rowsOf(res, 36).map(r => ({ ...r, n: Math.max(0, num(r.values[0]) ?? 0) })), [res]);
  const max = Math.max(0, ...rows.map(r => r.n));
  if (!rows.length || !max) return <Note text="No positive values to show." />;
  const cx = size.w / 2, cy = size.h / 2, R = Math.max(20, Math.min(size.w, size.h) / 2 - 26), r0 = R * 0.12;
  const step = TAU / rows.length, total = rows.reduce((a, r) => a + r.n, 0);
  const pal = v.format.palette ?? theme.dataColors;
  // the area of a slice, not its length, shows the value: that is what the eye compares
  const rad = (n: number) => r0 + (R - r0) * Math.sqrt(n / max);
  return (
    <Frame setRef={ref} size={size} label="Nightingale rose chart" onLeave={m.hide} tip={m.tip}>
      {[0.25, 0.5, 1].map(q => <circle key={q} cx={cx} cy={cy} r={rad(max * q)} fill="none" stroke={theme.grid} strokeDasharray="2 3" />)}
      {rows.map((r, i) => {
        const a0 = i * step, a1 = a0 + step, [lx, ly] = polar(cx, cy, R + 10, a0 + step / 2);
        return (
          <g key={r.key} opacity={m.on(r.key) ? 1 : 0.3} {...m.handlers(r.key, r.label, [r.label, `Value: ${fmt(r.n)}`, `${Math.round((r.n / total) * 1000) / 10}% of the total`])}>
            <path d={arcPath(cx, cy, r0, Math.max(r0 + 1, rad(r.n)), a0 + 0.01, a1 - 0.01)} fill={v.format.color ? mix(v.format.color, theme.card, 0.5 - 0.5 * (r.n / max)) : colorAt(i, pal)} opacity={0.9} />
            {rows.length <= 24 && <text x={lx} y={ly} dy="0.35em" textAnchor={Math.abs(lx - cx) < 8 ? 'middle' : lx > cx ? 'start' : 'end'} fontSize={10} fill={theme.muted}>{clip(r.label, 10)}</text>}
          </g>
        );
      })}
    </Frame>
  );
}

// ── MeeIcicle ───────────────────────────────────────────────────────────

export function IcicleVisual(p: ExtraProps) {
  const cats = useCats(p.v);
  const { v, res, fmt, cross, onCross, onPointMenu } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const { tip, show, hide } = useTip();
  const levels = Math.min(4, Math.max(1, ...res.rows.map(r => r.keys.length)));
  const root = useMemo(() => {
    const top: Node = { name: 'All', key: '', value: 0, children: new Map(), path: [] };
    for (const r of res.rows) {
      const x = num(r.values[0]);
      if (!x || x <= 0) continue;
      let n = top; n.value += x;
      for (const k of r.keys.slice(0, levels)) {
        let c = n.children.get(k.key);
        if (!c) { c = { name: k.label, key: k.key, value: 0, children: new Map(), path: [...n.path, k.key] }; n.children.set(k.key, c); }
        c.value += x; n = c;
      }
    }
    return top;
  }, [res, levels]);
  if (!root.value) return <Note text="No positive values to show." />;
  const pad = 4, colW = (size.w - pad * 2) / levels, H = size.h - pad * 2;
  const pal = v.format.palette ?? theme.dataColors;
  const sel = cross?.visualId === v.id ? cross.filters : null;
  const blocks: JSX.Element[] = [];
  const walk = (n: Node, y0: number, h: number, depth: number, colorIdx: number) => {
    let y = y0;
    [...n.children.values()].sort((a, b) => b.value - a.value).forEach((c, i) => {
      const ch = (h * c.value) / n.value, ci = depth === 0 ? i : colorIdx;
      const fill = mix(colorAt(ci, pal), theme.card, depth * 0.2);
      const filters: Filters = c.path.map((k, d) => ({ field: cats[d], values: [k] })).filter(f => f.field);
      const on = !sel || !sel.length || sel.every((f, d) => c.path[d] === undefined || f.values[0] === c.path[d]);
      const x = pad + depth * colW;
      if (ch >= 0.5) blocks.push(
        <g key={c.path.join('\u0001')} opacity={on ? 1 : 0.3} style={{ cursor: 'pointer' }} onClick={() => pick(cross, v, filters, onCross)}
          onContextMenu={e => { if (!onPointMenu) return; e.preventDefault(); onPointMenu({ filters, label: c.name, x: e.clientX, y: e.clientY }); }}
          onMouseMove={e => show(e, [c.path.length > 1 ? `${c.name} (in ${n.name})` : c.name, `Value: ${fmt(c.value)}`, `${Math.round((c.value / root.value) * 1000) / 10}% of the total`, ...(depth ? [`${Math.round((c.value / n.value) * 1000) / 10}% of ${n.name}`] : [])])}>
          <rect x={x} y={y} width={Math.max(0, colW - 1.5)} height={Math.max(0, ch - 1.5)} rx={3} fill={fill} />
          {ch > 15 && <text x={x + 7} y={y + Math.min(ch / 2, 14)} dy="0.35em" fontSize={11} fill={depth < 2 ? '#fff' : theme.foreground} pointerEvents="none">{clip(c.name, Math.floor((colW - 60) / 6.2))}</text>}
          {ch > 15 && colW > 110 && <text x={x + colW - 9} y={y + Math.min(ch / 2, 14)} dy="0.35em" textAnchor="end" fontSize={10} fill={depth < 2 ? '#fff' : theme.muted} opacity={0.9} pointerEvents="none" className="tabular-nums">{fmt(c.value)}</text>}
        </g>,
      );
      if (depth + 1 < levels) walk(c, y, ch, depth + 1, ci);
      y += ch;
    });
  };
  walk(root, pad, H, 0, 0);
  return <Frame setRef={ref} size={size} label="Icicle chart" onLeave={hide} tip={tip}>{blocks}</Frame>;
}

// ── MeeParallel (parallel coordinates) ──────────────────────────────────

export function ParallelVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const nAxes = Math.min(8, v.values.length);
  const rows = useMemo(() => rowsOf(res, 300), [res]);
  if (nAxes < 2) return <Note text="Add the items to compare and two or more values." />;
  if (!rows.length) return <Note text="Nothing to show." />;
  const ext = Array.from({ length: nAxes }, (_, a) => {
    const xs = rows.map(r => num(r.values[a])).filter((x): x is number => x !== null);
    const lo = minOf(xs), hi = maxOf(xs);
    return xs.length ? { lo, hi: hi > lo ? hi : lo + 1 } : { lo: 0, hi: 1 };
  });
  const x0 = 46, x1 = size.w - 46, y0 = 30, y1 = size.h - 18;
  const X = (a: number) => x0 + (a / (nAxes - 1)) * (x1 - x0);
  const Y = (a: number, n: number) => y1 - ((n - ext[a].lo) / (ext[a].hi - ext[a].lo)) * (y1 - y0);
  const pal = v.format.palette ?? theme.dataColors;
  const many = rows.length > 12;
  return (
    <Frame setRef={ref} size={size} label="Parallel coordinates" onLeave={m.hide} tip={m.tip}>
      {rows.map((r, i) => {
        const pts = Array.from({ length: nAxes }, (_, a) => { const n = num(r.values[a]); return n === null ? null : `${X(a)},${Y(a, n)}`; }).filter(Boolean);
        if (pts.length < 2) return null;
        return (
          <g key={r.key} opacity={m.on(r.key) ? 1 : 0.12} {...m.handlers(r.key, r.label, [r.label, ...Array.from({ length: nAxes }, (_, a) => `${m.name(v.values[a], `Value ${a + 1}`)}: ${fmt(r.values[a], a)}`)])}>
            <polyline points={pts.join(' ')} fill="none" stroke="transparent" strokeWidth={10} />
            <polyline points={pts.join(' ')} fill="none" stroke={many ? (v.format.color ?? colorAt(0, pal)) : colorAt(i, pal)} strokeWidth={many ? 1.25 : 2} opacity={many ? 0.45 : 0.9} strokeLinejoin="round" />
          </g>
        );
      })}
      {Array.from({ length: nAxes }, (_, a) => (
        <g key={a} pointerEvents="none">
          <line x1={X(a)} x2={X(a)} y1={y0} y2={y1} stroke={theme.muted} strokeWidth={1} />
          <text x={X(a)} y={12} textAnchor="middle" fontSize={11} fontWeight={600} fill={theme.foreground}>{clip(m.name(v.values[a], `Value ${a + 1}`), Math.max(6, Math.floor((x1 - x0) / (nAxes - 1) / 6.5)))}</text>
          <text x={X(a)} y={y0 - 5} textAnchor="middle" fontSize={9} fill={theme.muted} className="tabular-nums">{fmt(ext[a].hi, a)}</text>
          <text x={X(a)} y={y1 + 12} textAnchor="middle" fontSize={9} fill={theme.muted} className="tabular-nums">{fmt(ext[a].lo, a)}</text>
        </g>
      ))}
    </Frame>
  );
}

// ── MeeQuadrant ─────────────────────────────────────────────────────────

const median = (xs: number[]) => { const s = [...xs].sort((a, b) => a - b), n = s.length; return n ? (n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2) : 0; };

export function QuadrantVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const rows = useMemo(() => rowsOf(res, 400).map(r => ({ ...r, x: num(r.values[0]), y: num(r.values[1]), s: num(r.values[2]) })).filter((r): r is typeof r & { x: number; y: number } => r.x !== null && r.y !== null), [res]);
  if (v.values.length < 2) return <Note text="Add the items to place and two values: across and up." />;
  if (!rows.length) return <Note text="Nothing to show." />;
  const { x0, x1, y0, y1 } = useAxisBox(size, 70, 34);
  const pad = (lo: number, hi: number) => { const d = (hi - lo || Math.abs(hi) || 1) * 0.08; return [lo - d, hi + d] as const; };
  const [xl, xh] = pad(Math.min(...rows.map(r => r.x)), Math.max(...rows.map(r => r.x)));
  const [yl, yh] = pad(Math.min(...rows.map(r => r.y)), Math.max(...rows.map(r => r.y)));
  const X = (n: number) => x0 + ((n - xl) / (xh - xl)) * (x1 - x0), Y = (n: number) => y1 - ((n - yl) / (yh - yl)) * (y1 - y0);
  const mx = median(rows.map(r => r.x)), my = median(rows.map(r => r.y));
  const maxS = Math.max(0, ...rows.map(r => r.s ?? 0));
  const pal = v.format.palette ?? theme.dataColors;
  const xName = m.name(v.values[0], 'Across'), yName = m.name(v.values[1], 'Up');
  // colour says which box an item is in: high on both, high on one, low on both
  const box = (r: { x: number; y: number }) => (r.x >= mx ? (r.y >= my ? 0 : 1) : r.y >= my ? 2 : 3);
  const boxes = [
    { name: 'High on both', x: X(mx), y: y0, w: x1 - X(mx), h: Y(my) - y0, ax: 'end' as const, lx: x1 - 6, ly: y0 + 13 },
    { name: `High ${xName}, low ${yName}`, x: X(mx), y: Y(my), w: x1 - X(mx), h: y1 - Y(my), ax: 'end' as const, lx: x1 - 6, ly: y1 - 7 },
    { name: `Low ${xName}, high ${yName}`, x: x0, y: y0, w: X(mx) - x0, h: Y(my) - y0, ax: 'start' as const, lx: x0 + 6, ly: y0 + 13 },
    { name: 'Low on both', x: x0, y: Y(my), w: X(mx) - x0, h: y1 - Y(my), ax: 'start' as const, lx: x0 + 6, ly: y1 - 7 },
  ];
  const counts = [0, 0, 0, 0];
  rows.forEach(r => counts[box(r)]++);
  const showLabels = rows.length <= 30;
  return (
    <Frame setRef={ref} size={size} label="Quadrant chart" onLeave={m.hide} tip={m.tip}>
      {boxes.map((b, i) => (
        <g key={i} pointerEvents="none">
          <rect x={b.x} y={b.y} width={Math.max(0, b.w)} height={Math.max(0, b.h)} fill={colorAt(i, pal)} opacity={0.07} />
          <text x={b.lx} y={b.ly} textAnchor={b.ax} fontSize={10} fontWeight={600} fill={colorAt(i, pal)}>{clip(b.name, Math.floor(b.w / 6))} · {counts[i]}</text>
        </g>
      ))}
      {ticks(xl, xh, 5).map(t => <text key={`x${t}`} x={X(t)} y={y1 + 13} textAnchor="middle" fontSize={9} fill={theme.muted} className="tabular-nums">{fmt(t, 0)}</text>)}
      {ticks(yl, yh, 5).map(t => <text key={`y${t}`} x={x0 - 5} y={Y(t)} dy="0.35em" textAnchor="end" fontSize={9} fill={theme.muted} className="tabular-nums">{fmt(t, 1)}</text>)}
      <rect x={x0} y={y0} width={x1 - x0} height={y1 - y0} fill="none" stroke={theme.grid} />
      <line x1={X(mx)} x2={X(mx)} y1={y0} y2={y1} stroke={theme.muted} strokeDasharray="4 3" />
      <line x1={x0} x2={x1} y1={Y(my)} y2={Y(my)} stroke={theme.muted} strokeDasharray="4 3" />
      <text x={(x0 + x1) / 2} y={size.h - 5} textAnchor="middle" fontSize={10} fill={theme.muted}>{clip(xName, 40)} (middle {fmt(mx, 0)})</text>
      <text transform={`translate(11,${(y0 + y1) / 2}) rotate(-90)`} textAnchor="middle" fontSize={10} fill={theme.muted}>{clip(yName, 30)} (middle {fmt(my, 1)})</text>
      {rows.map(r => {
        const rr = maxS > 0 && r.s !== null ? 4 + 12 * Math.sqrt(Math.max(0, r.s) / maxS) : 5.5, c = colorAt(box(r), pal);
        return (
          <g key={r.key} opacity={m.on(r.key) ? 1 : 0.2} {...m.handlers(r.key, r.label, [r.label, `${xName}: ${fmt(r.x, 0)}`, `${yName}: ${fmt(r.y, 1)}`, ...(r.s !== null && v.values[2] ? [`${m.name(v.values[2], 'Size')}: ${fmt(r.s, 2)}`] : []), boxes[box(r)].name])}>
            <circle cx={X(r.x)} cy={Y(r.y)} r={rr} fill={c} opacity={0.8} stroke={theme.card} strokeWidth={1} />
            {showLabels && (X(r.x) > x0 + (x1 - x0) * 0.72
              ? <text x={X(r.x) - rr - 3} y={Y(r.y)} dy="0.35em" textAnchor="end" fontSize={10} fill={theme.foreground} pointerEvents="none">{clip(r.label, 16)}</text>
              : <text x={X(r.x) + rr + 3} y={Y(r.y)} dy="0.35em" fontSize={10} fill={theme.foreground} pointerEvents="none">{clip(r.label, 16)}</text>)}
          </g>
        );
      })}
    </Frame>
  );
}

// ── MeeSwarm (beeswarm) ─────────────────────────────────────────────────

/** Place dots of radius r at their x so none overlap: each goes as close to the centre line as it can. */
export function swarmLayout(xs: number[], r: number): number[] {
  const order = xs.map((x, i) => ({ x, i })).sort((a, b) => a.x - b.x);
  const placed: { x: number; y: number }[] = [], ys = new Array<number>(xs.length).fill(0), d = r * 2 + 0.5;
  for (const { x, i } of order) {
    const near = placed.filter(q => Math.abs(q.x - x) < d);
    // the spots just clear of each neighbour, above and below
    const options = [0, ...near.flatMap(q => { const dy = Math.sqrt(Math.max(0, d * d - (q.x - x) ** 2)); return [q.y + dy, q.y - dy]; })];
    const y = options.filter(o => near.every(q => Math.hypot(q.x - x, q.y - o) >= d - 1e-6)).sort((a, b) => Math.abs(a) - Math.abs(b))[0] ?? 0;
    placed.push({ x, y }); ys[i] = y;
  }
  return ys;
}

export function SwarmVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const rows = useMemo(() => rowsOf(res, 600).map(r => ({ ...r, n: num(r.values[0]) })).filter((r): r is typeof r & { n: number } => r.n !== null), [res]);
  const x0 = 16, x1 = size.w - 16, y1 = size.h - 24, cy = (8 + y1) / 2;
  const lo = Math.min(...rows.map(r => r.n)), hi0 = Math.max(...rows.map(r => r.n)), hi = hi0 > lo ? hi0 : lo + 1;
  const X = (n: number) => x0 + ((n - lo) / (hi - lo)) * (x1 - x0);
  const layout = useMemo(() => {
    if (!rows.length) return { r: 4, ys: [] as number[] };
    // shrink the dots until the swarm fits the height
    for (let r = rows.length > 200 ? 4 : 6; r >= 1.5; r -= 0.5) {
      const ys = swarmLayout(rows.map(q => X(q.n)), r);
      if (Math.max(...ys.map(Math.abs)) + r <= (y1 - 8) / 2 || r === 1.5) return { r, ys };
    }
    return { r: 1.5, ys: swarmLayout(rows.map(q => X(q.n)), 1.5) };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rows, size.w, size.h]);
  if (!rows.length) return <Note text="Nothing to show." />;
  const sorted = rows.map(r => r.n).sort((a, b) => a - b);
  const q = (f: number) => sorted[Math.min(sorted.length - 1, Math.max(0, Math.round(f * (sorted.length - 1))))];
  const q1 = q(0.25), med = q(0.5), q3 = q(0.75), fence = 1.5 * (q3 - q1);
  const color = v.format.color ?? colorAt(0, v.format.palette ?? theme.dataColors);
  const odd = colorAt(3, v.format.palette ?? theme.dataColors);
  return (
    <Frame setRef={ref} size={size} label="Beeswarm plot" onLeave={m.hide} tip={m.tip}>
      <rect x={X(q1)} y={8} width={Math.max(0, X(q3) - X(q1))} height={y1 - 8} fill={color} opacity={0.07} />
      <line x1={X(med)} x2={X(med)} y1={8} y2={y1} stroke={theme.muted} strokeDasharray="4 3" />
      <text x={X(med)} y={18} dx={4} fontSize={9} fill={theme.muted}>Middle {fmt(med)}</text>
      <line x1={x0} x2={x1} y1={y1} y2={y1} stroke={theme.grid} />
      {ticks(lo, hi, Math.max(2, Math.min(6, Math.floor((x1 - x0) / 70)))).map(t => <text key={t} x={X(t)} y={y1 + 13} textAnchor="middle" fontSize={9} fill={theme.muted} className="tabular-nums">{fmt(t)}</text>)}
      {rows.map((r, i) => {
        const out = fence > 0 && (r.n < q1 - fence || r.n > q3 + fence);
        return (
          <g key={r.key} opacity={m.on(r.key) ? 1 : 0.2} {...m.handlers(r.key, r.label, [r.label, `${m.name(v.values[0], 'Value')}: ${fmt(r.n)}`, ...(out ? ['Far from the rest (an outlier)'] : [])])}>
            <circle cx={X(r.n)} cy={cy + (layout.ys[i] ?? 0)} r={layout.r} fill={out ? odd : color} opacity={0.85} />
          </g>
        );
      })}
    </Frame>
  );
}

