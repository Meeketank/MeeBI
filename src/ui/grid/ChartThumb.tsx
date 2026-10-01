// Small pictures of each chart type for the chart gallery and the Insert menus.

import type { ReactNode } from 'react';
import type { SheetChartType } from '../../engine/types';

const A = '#2a78d6', B = '#eb6834', C = '#1baf7a', D = '#eda100', G = '#cbd5e1';

const bars = (hs: number[], color = A, w = 5, gap = 3, x0 = 5) => hs.map((h, i) => <rect key={i} x={x0 + i * (w + gap)} y={26 - h} width={w} height={h} rx={0.8} fill={color} />);
const hbars = (ws: number[], color = A) => ws.map((w, i) => <rect key={i} x={4} y={4 + i * 6} width={w} height={4} rx={0.8} fill={color} />);
const line = (pts: number[], color = A, extra: Record<string, unknown> = {}) => <polyline points={pts.map((y, i) => `${4 + i * 8},${y}`).join(' ')} fill="none" stroke={color} strokeWidth={2} strokeLinejoin="round" {...extra} />;
const arc = (cx: number, cy: number, r: number, a0: number, a1: number, fill: string, inner = 0) => {
  const p = (r0: number, a: number) => `${cx + r0 * Math.cos(a)},${cy + r0 * Math.sin(a)}`;
  const large = a1 - a0 > Math.PI ? 1 : 0;
  const d = inner
    ? `M${p(r, a0)} A${r},${r} 0 ${large} 1 ${p(r, a1)} L${p(inner, a1)} A${inner},${inner} 0 ${large} 0 ${p(inner, a0)} Z`
    : `M${cx},${cy} L${p(r, a0)} A${r},${r} 0 ${large} 1 ${p(r, a1)} Z`;
  return <path d={d} fill={fill} stroke="#fff" strokeWidth={0.8} />;
};

function draw(t: SheetChartType): ReactNode {
  switch (t) {
    case 'column': return <>{bars([12, 18, 9, 15], A, 3.5, 6)}{bars([8, 13, 15, 10], B, 3.5, 6, 8.5)}</>;
    case 'stackedColumn': return <>{bars([8, 11, 6, 9])}{[8, 11, 6, 9].map((h, i) => <rect key={i} x={5 + i * 8} y={26 - h - [6, 7, 9, 5][i]} width={5} height={[6, 7, 9, 5][i]} fill={B} />)}</>;
    case 'percentColumn': return <>{[0, 1, 2, 3].map(i => <g key={i}><rect x={5 + i * 8} y={4} width={5} height={22} fill={B} /><rect x={5 + i * 8} y={4 + [8, 12, 6, 10][i]} width={5} height={22 - [8, 12, 6, 10][i]} fill={A} /></g>)}</>;
    case 'bar': return <>{hbars([26, 18, 30, 12])}</>;
    case 'stackedBar': return <>{hbars([16, 10, 20, 8])}{[16, 10, 20, 8].map((w, i) => <rect key={i} x={4 + w} y={4 + i * 6} width={[10, 12, 8, 9][i]} height={4} fill={B} />)}</>;
    case 'percentBar': return <>{[0, 1, 2, 3].map(i => <g key={i}><rect x={4} y={4 + i * 6} width={32} height={4} fill={B} /><rect x={4} y={4 + i * 6} width={[20, 12, 26, 16][i]} height={4} fill={A} /></g>)}</>;
    case 'line': return <>{line([20, 14, 16, 8, 10])}{line([24, 20, 22, 18, 14], B)}</>;
    case 'lineMarkers': return <>{line([20, 14, 16, 8, 10])}{[20, 14, 16, 8, 10].map((y, i) => <circle key={i} cx={4 + i * 8} cy={y} r={2} fill="#fff" stroke={A} strokeWidth={1.5} />)}</>;
    case 'smoothLine': return <path d="M4,22 C10,6 16,6 20,14 S30,22 36,6" fill="none" stroke={A} strokeWidth={2} />;
    case 'stepLine': return <polyline points="4,22 12,22 12,14 20,14 20,18 28,18 28,8 36,8" fill="none" stroke={A} strokeWidth={2} />;
    case 'stackedLine': return <>{line([22, 20, 21, 18, 17])}{line([16, 12, 14, 8, 6], B)}</>;
    case 'area': return <><polygon points="4,26 4,18 12,12 20,16 28,8 36,10 36,26" fill={A} opacity={0.35} />{line([18, 12, 16, 8, 10])}</>;
    case 'stackedArea': return <><polygon points="4,26 4,12 12,8 20,12 28,4 36,6 36,26" fill={B} opacity={0.8} /><polygon points="4,26 4,19 12,16 20,18 28,13 36,15 36,26" fill={A} /></>;
    case 'percentArea': return <><rect x={4} y={4} width={32} height={22} fill={B} opacity={0.85} /><polygon points="4,26 4,12 12,16 20,10 28,14 36,8 36,26" fill={A} /></>;
    case 'pie': return <>{arc(20, 15, 11, -Math.PI / 2, 0.6, A)}{arc(20, 15, 11, 0.6, 2.6, B)}{arc(20, 15, 11, 2.6, Math.PI * 1.5, C)}</>;
    case 'donut': return <>{arc(20, 15, 11, -Math.PI / 2, 0.6, A, 6)}{arc(20, 15, 11, 0.6, 2.6, B, 6)}{arc(20, 15, 11, 2.6, Math.PI * 1.5, C, 6)}</>;
    case 'halfDonut': return <>{arc(20, 23, 15, Math.PI, Math.PI * 1.45, A, 8)}{arc(20, 23, 15, Math.PI * 1.45, Math.PI * 1.8, B, 8)}{arc(20, 23, 15, Math.PI * 1.8, Math.PI * 2, C, 8)}</>;
    case 'polarArea': return <>{arc(20, 15, 12, -Math.PI / 2, 0, A)}{arc(20, 15, 8, 0, Math.PI / 2, B)}{arc(20, 15, 10, Math.PI / 2, Math.PI, C)}{arc(20, 15, 6, Math.PI, Math.PI * 1.5, D)}</>;
    case 'sunburst': return <>{arc(20, 15, 12, -Math.PI / 2, 0.4, '#7fb0ea', 7)}{arc(20, 15, 12, 0.4, 1.6, '#a8c9f0', 7)}{arc(20, 15, 12, 1.6, 3.4, '#f3b08f', 7)}{arc(20, 15, 12, 3.4, Math.PI * 1.5, '#8ed6b9', 7)}{arc(20, 15, 6.5, -Math.PI / 2, 1.6, A, 2.5)}{arc(20, 15, 6.5, 1.6, 3.4, B, 2.5)}{arc(20, 15, 6.5, 3.4, Math.PI * 1.5, C, 2.5)}</>;
    case 'treemap': return <><rect x={3} y={3} width={18} height={23} fill={A} /><rect x={22} y={3} width={15} height={13} fill={B} /><rect x={22} y={17} width={8} height={9} fill={C} /><rect x={31} y={17} width={6} height={9} fill={D} /></>;
    case 'histogram': return <>{[6, 12, 20, 16, 9, 4].map((h, i) => <rect key={i} x={4 + i * 5.4} y={26 - h} width={5.2} height={h} fill={A} stroke="#fff" strokeWidth={0.6} />)}</>;
    case 'pareto': return <>{bars([20, 13, 8, 5], A, 5, 3)}<polyline points="7.5,12 15.5,7 23.5,5 31.5,4" fill="none" stroke={B} strokeWidth={1.8} /></>;
    case 'boxWhisker': return <>{[[8, 4, 22, 10, 16, 13], [24, 8, 24, 13, 20, 17]].map(([x, top, bot, q3, q1, med], i) => <g key={i} stroke="#334155" strokeWidth={1}><line x1={x + 3} y1={top} x2={x + 3} y2={bot} /><rect x={x} y={q3} width={7} height={q1 - q3} fill={i ? B : A} fillOpacity={0.45} /><line x1={x} y1={med} x2={x + 7} y2={med} strokeWidth={1.6} /></g>)}</>;
    case 'scatter': return <>{[[8, 20], [12, 16], [16, 18], [20, 11], [26, 12], [30, 6], [34, 8]].map(([x, y], i) => <circle key={i} cx={x} cy={y} r={2} fill={A} />)}</>;
    case 'scatterLines': return <>{line([22, 17, 18, 11, 6])}{[22, 17, 18, 11, 6].map((y, i) => <circle key={i} cx={4 + i * 8} cy={y} r={1.8} fill={A} />)}</>;
    case 'bubble': return <><circle cx={11} cy={18} r={5} fill={A} opacity={0.6} /><circle cx={23} cy={11} r={7} fill={B} opacity={0.6} /><circle cx={32} cy={19} r={3.5} fill={C} opacity={0.7} /></>;
    case 'waterfall': return <><rect x={4} y={14} width={5} height={12} fill={A} /><rect x={11} y={8} width={5} height={6} fill={C} /><rect x={18} y={8} width={5} height={8} fill="#e34948" /><rect x={25} y={4} width={5} height={12} fill={C} /><rect x={32} y={4} width={5} height={22} fill={A} /></>;
    case 'funnel': return <>{[30, 24, 17, 10].map((w, i) => <rect key={i} x={20 - w / 2} y={3 + i * 6} width={w} height={5} rx={0.8} fill={A} opacity={1 - i * 0.15} />)}</>;
    case 'stock': return <>{[[6, 6, 20, 12], [14, 9, 22, 16], [22, 4, 15, 8], [30, 8, 24, 18]].map(([x, hi, lo, cl], i) => <g key={i}><line x1={x} y1={hi} x2={x} y2={lo} stroke="#475569" strokeWidth={1.4} /><line x1={x} y1={cl} x2={x + 3} y2={cl} stroke={A} strokeWidth={1.6} /></g>)}</>;
    case 'radar': case 'filledRadar': {
      const pts = (r: number[]) => r.map((v, i) => { const a = -Math.PI / 2 + (i * 2 * Math.PI) / 5; return `${20 + v * Math.cos(a)},${15 + v * Math.sin(a)}`; }).join(' ');
      return <><polygon points={pts([12, 12, 12, 12, 12])} fill="none" stroke={G} /><polygon points={pts([10, 6, 11, 5, 8])} fill={t === 'filledRadar' ? A : 'none'} fillOpacity={0.35} stroke={A} strokeWidth={1.5} /></>;
    }
    case 'combo': return <>{bars([10, 16, 8, 14], A, 5, 3)}{line([16, 10, 12, 6, 8], B)}</>;
    case 'comboArea': return <><polygon points="4,26 4,16 12,12 20,15 28,9 36,11 36,26" fill={B} opacity={0.35} />{bars([10, 16, 8, 14], A, 5, 3)}</>;
    case 'gauge': return <>{arc(20, 24, 15, Math.PI, Math.PI * 1.65, A, 9)}{arc(20, 24, 15, Math.PI * 1.65, Math.PI * 2, '#e5e7eb', 9)}</>;
    case 'kpi': return <><text x={20} y={17} textAnchor="middle" fontSize={11} fontWeight={700} fill="#0f172a">42K</text>{line([25, 24, 25, 23, 22], A, { strokeWidth: 1.2 })}</>;
    case 'heatmap': return <>{[0, 1, 2].flatMap(r => [0, 1, 2, 3].map(c => <rect key={`${r}${c}`} x={4 + c * 8} y={3 + r * 8} width={7.4} height={7.4} fill={A} opacity={[0.2, 0.5, 0.8, 0.35, 0.9, 0.15, 0.6, 0.4, 0.3, 0.7, 0.25, 1][r * 4 + c]} />))}</>;
    default: return bars([12, 18, 9, 15]);
  }
}

export function ChartThumb({ type, className }: { type: SheetChartType; className?: string }) {
  return (
    <svg viewBox="0 0 40 30" className={className} aria-hidden="true">
      <rect x={0} y={0} width={40} height={30} rx={3} fill="#ffffff" />
      {draw(type)}
    </svg>
  );
}
