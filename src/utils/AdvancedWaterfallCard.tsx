import React, { useMemo, useState } from 'react';
import { Bar } from 'react-chartjs-2';
import { ArrowUp, ArrowDown, Settings2, X, PlusCircle } from 'lucide-react';
import { ExpressionBuilder } from '../components/ExpressionBuilder';
import {
  WaterfallStepDef,
  computeWaterfall,
  breakdownRows,
  newExpression,
  newId
} from '../utils/metricEngine';

interface AdvancedWaterfallCardProps {
  title: string;
  rows: Record<string, any>[];
  headers: string[];
  measures: string[];          // numeric columns available for this table
  bankCol?: string;            // used for the drill-down breakdown (which lender made up a step)
  /** Steps used the first time the card renders. The person can then edit
   * them freely — nothing is hard-coded to specific column names after that. */
  initialSteps: WaterfallStepDef[];
  onGlobalFilterChange?: (col: string, val: string) => void;
  globalCrossFilterEnabled?: boolean;
}

export const AdvancedWaterfallCard: React.FC<AdvancedWaterfallCardProps> = ({
  title,
  rows,
  headers,
  measures,
  bankCol,
  initialSteps,
  onGlobalFilterChange,
  globalCrossFilterEnabled = false
}) => {
  const [steps, setSteps] = useState<WaterfallStepDef[]>(initialSteps);
  const [editing, setEditing] = useState(false);
  const [drilledStepId, setDrilledStepId] = useState<string | null>(null);

  const points = useMemo(() => computeWaterfall(rows, steps), [rows, steps]);
  const labels = points.map(p => p.label);
  const floating = points.map(p => [p.rangeStart, p.rangeEnd]);
  const colors = points.map(p =>
    p.kind === 'total' ? '#2563eb' : p.isIncrease ? '#10b981' : '#ef4444'
  );

  const drilledStep = steps.find(s => s.id === drilledStepId);
  const drilldownData = useMemo(() => {
    if (!drilledStep || !bankCol) return null;
    const items = breakdownRows(rows, drilledStep.expression, bankCol, 10);
    return {
      labels: items.map(i => i.name),
      datasets: [{ label: `${drilledStep.label} Breakdown`, data: items.map(i => i.value), backgroundColor: '#4f46e5', borderRadius: 4 }]
    };
  }, [drilledStep, rows, bankCol]);

  const addStep = () => setSteps(prev => [...prev, { id: newId(), label: `Step ${prev.length + 1}`, kind: 'delta', expression: newExpression(measures[0] || '') }]);
  const removeStep = (id: string) => setSteps(prev => (prev.length > 1 ? prev.filter(s => s.id !== id) : prev));
  const updateStep = (id: string, patch: Partial<WaterfallStepDef>) => setSteps(prev => prev.map(s => (s.id === id ? { ...s, ...patch } : s)));
  const moveStep = (id: string, dir: -1 | 1) => {
    setSteps(prev => {
      const idx = prev.findIndex(s => s.id === id);
      const newIdx = idx + dir;
      if (idx < 0 || newIdx < 0 || newIdx >= prev.length) return prev;
      const copy = [...prev];
      [copy[idx], copy[newIdx]] = [copy[newIdx], copy[idx]];
      return copy;
    });
  };

  return (
    <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-soft space-y-3 relative flex flex-col justify-between h-auto min-h-[360px]">
      <div className="flex items-center justify-between pb-2 border-b border-slate-100">
        <div className="min-w-0">
          <h3 className="text-[10px] font-extrabold text-slate-400 uppercase tracking-wider flex items-center gap-1.5">
            <span className="truncate">{title}</span>
            <span className="text-[8px] bg-slate-200 text-slate-600 font-extrabold px-1 rounded shrink-0">Fully Custom</span>
          </h3>
          {drilledStep && (
            <div className="text-[9px] text-indigo-600 font-extrabold uppercase mt-0.5">Drilling: {drilledStep.label} Breakdown</div>
          )}
        </div>
        <div className="flex items-center gap-1.5 shrink-0">
          {drilledStep && (
            <button
              onClick={() => setDrilledStepId(null)}
              className="p-1 hover:bg-slate-200 rounded-lg text-slate-500 hover:text-indigo-600 transition-colors flex items-center gap-1 text-[9px] font-extrabold uppercase tracking-wide border border-slate-300 bg-white shadow-sm"
            >
              <ArrowUp className="w-3 h-3" />
              <span>Reset</span>
            </button>
          )}
          <button
            onClick={() => setEditing(e => !e)}
            className={`p-1.5 rounded-lg transition-colors border shadow-sm ${editing ? 'bg-indigo-600 text-white border-indigo-600' : 'bg-white text-slate-500 border-slate-300 hover:text-indigo-600'}`}
            title="Configure steps"
          >
            <Settings2 className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      {editing && (
        <div className="space-y-2 bg-slate-50/70 border border-slate-200 rounded-xl p-3 max-h-[340px] overflow-y-auto">
          <p className="text-[9px] text-slate-500 leading-relaxed">
            Build each bar from any column combination. "Total" steps are absolute anchors (e.g. Opening/Closing balance);
            "Delta" steps move the running total and can mix multiple columns, e.g. <span className="font-mono">SUM(Drawals) − SUM(Fees)</span>.
          </p>
          {steps.map((step, idx) => (
            <div key={step.id} className="bg-white rounded-lg p-2.5 space-y-2 border border-slate-200">
              <div className="flex items-center gap-1.5">
                <span className="text-[9px] font-black text-slate-400 w-4 shrink-0">{idx + 1}</span>
                <input
                  type="text"
                  value={step.label}
                  onChange={e => updateStep(step.id, { label: e.target.value })}
                  className="flex-1 bg-slate-50 border border-slate-200 rounded p-1.5 text-[11px] font-semibold focus:outline-none"
                />
                <select
                  value={step.kind}
                  onChange={e => updateStep(step.id, { kind: e.target.value as 'total' | 'delta' })}
                  className="bg-slate-50 border border-slate-200 rounded p-1 text-[10px] font-bold"
                >
                  <option value="delta">Delta</option>
                  <option value="total">Total</option>
                </select>
                <div className="flex flex-col gap-0.5 shrink-0">
                  <button type="button" onClick={() => moveStep(step.id, -1)} disabled={idx === 0} className="text-slate-400 hover:text-blue-600 disabled:opacity-30">
                    <ArrowUp className="w-3 h-3" />
                  </button>
                  <button type="button" onClick={() => moveStep(step.id, 1)} disabled={idx === steps.length - 1} className="text-slate-400 hover:text-blue-600 disabled:opacity-30">
                    <ArrowDown className="w-3 h-3" />
                  </button>
                </div>
                {steps.length > 1 && (
                  <button type="button" onClick={() => removeStep(step.id)} className="text-slate-400 hover:text-rose-500 shrink-0">
                    <X className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>
              <ExpressionBuilder measures={measures} value={step.expression} onChange={expr => updateStep(step.id, { expression: expr })} compact allowPercent={false} />
            </div>
          ))}
          <button type="button" onClick={addStep} className="text-[10px] font-bold text-blue-600 hover:text-blue-700 flex items-center gap-0.5">
            <PlusCircle className="w-3 h-3" /> Add Step
          </button>
        </div>
      )}

      <div className="flex-1 relative min-h-[220px] w-full flex items-center justify-center">
        {drilledStep && drilldownData ? (
          <Bar
            data={drilldownData}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              onClick: (_, elements, chart) => {
                if (elements.length > 0 && globalCrossFilterEnabled && onGlobalFilterChange && bankCol) {
                  const idx = elements[0].index;
                  const label = chart.data.labels?.[idx] as string;
                  onGlobalFilterChange(bankCol, label);
                }
              },
              plugins: { legend: { display: false } },
              scales: { x: { grid: { display: false }, ticks: { font: { size: 9 } } }, y: { grid: { color: '#e2e8f0' }, ticks: { font: { size: 9 } } } }
            }}
          />
        ) : (
          <Bar
            data={{ labels, datasets: [{ label: title, data: floating as any, backgroundColor: colors, borderRadius: 4 }] }}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              onClick: (_, elements) => {
                if (elements.length > 0 && bankCol) {
                  setDrilledStepId(steps[elements[0].index]?.id || null);
                }
              },
              plugins: {
                legend: { display: false },
                tooltip: { callbacks: { label: (ctx: any) => ` ${points[ctx.dataIndex]?.value.toLocaleString(undefined, { maximumFractionDigits: 2 })}` } }
              },
              scales: { x: { ticks: { font: { size: 9 } }, grid: { display: false } }, y: { ticks: { font: { size: 9 } } } }
            }}
          />
        )}
      </div>
    </div>
  );
};
