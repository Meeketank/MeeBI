import React from 'react';
import { Plus, X } from 'lucide-react';
import {
  MetricExpression,
  MetricTerm,
  AggFunc,
  MathOp,
  TermKind,
  newTerm,
  describeExpression
} from '../utils/metricEngine';

interface WidgetRefOption {
  id: string;
  title: string;
}

interface ExpressionBuilderProps {
  /** Available measure (numeric) columns for this widget's source table */
  measures: string[];
  value: MetricExpression;
  onChange: (expr: MetricExpression) => void;
  /** Other KPI widgets this expression is allowed to reference */
  widgetRefOptions?: WidgetRefOption[];
  allowWidgetRef?: boolean;
  allowPercent?: boolean;
  maxTerms?: number;
  /** Compact = smaller footprint, used inline (e.g. inside a waterfall step row) */
  compact?: boolean;
}

const OPERATORS: MathOp[] = ['+', '-', '*', '/'];
const AGG_FUNCS: AggFunc[] = ['sum', 'avg', 'count', 'min', 'max'];

export const ExpressionBuilder: React.FC<ExpressionBuilderProps> = ({
  measures,
  value,
  onChange,
  widgetRefOptions = [],
  allowWidgetRef = false,
  allowPercent = true,
  maxTerms = 6,
  compact = false
}) => {
  const updateTerm = (idx: number, patch: Partial<MetricTerm>) => {
    const terms = value.terms.map((t, i) => (i === idx ? { ...t, ...patch } : t));
    onChange({ ...value, terms });
  };

  const setTermKind = (idx: number, kind: TermKind) => {
    const base: MetricTerm = { id: value.terms[idx].id, kind };
    if (kind === 'column') { base.column = measures[0] || ''; base.aggFunc = 'sum'; }
    if (kind === 'constant') { base.constant = 0; }
    if (kind === 'widgetRef') { base.refWidgetId = widgetRefOptions[0]?.id || ''; }
    updateTerm(idx, base);
  };

  const addTerm = () => {
    if (value.terms.length >= maxTerms) return;
    onChange({
      ...value,
      terms: [...value.terms, newTerm(measures[0] || '')],
      operators: [...value.operators, '+']
    });
  };

  const removeTerm = (idx: number) => {
    if (value.terms.length <= 1) return;
    const terms = value.terms.filter((_, i) => i !== idx);
    const opRemoveIdx = Math.max(0, idx - 1);
    const operators = value.operators.filter((_, i) => i !== opRemoveIdx);
    onChange({ ...value, terms, operators });
  };

  const setOperator = (idx: number, op: MathOp) => {
    const operators = value.operators.map((o, i) => (i === idx ? op : o));
    onChange({ ...value, operators });
  };

  const kinds: TermKind[] = ['column', 'constant', ...(allowWidgetRef ? (['widgetRef'] as TermKind[]) : [])];

  return (
    <div className={`space-y-2 bg-white rounded-lg border border-slate-200 ${compact ? 'p-2' : 'p-2.5'}`}>
      {value.terms.map((term, idx) => (
        <React.Fragment key={term.id}>
          {idx > 0 && (
            <div className="flex justify-center gap-1 py-0.5">
              {OPERATORS.map(op => (
                <button
                  key={op}
                  type="button"
                  onClick={() => setOperator(idx - 1, op)}
                  className={`w-7 h-7 rounded text-[11px] font-black transition-all ${
                    value.operators[idx - 1] === op
                      ? 'bg-slate-800 text-white shadow-sm'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  {op === '*' ? '×' : op === '/' ? '÷' : op}
                </button>
              ))}
            </div>
          )}

          <div className="flex items-start gap-1.5 bg-slate-50 rounded-lg p-2 border border-slate-200">
            <div className="flex-1 space-y-1.5 min-w-0">
              <div className="flex gap-1">
                {kinds.map(k => (
                  <button
                    key={k}
                    type="button"
                    onClick={() => setTermKind(idx, k)}
                    className={`px-1.5 py-0.5 text-[9px] font-black rounded uppercase tracking-wide transition-all ${
                      term.kind === k ? 'bg-blue-600 text-white' : 'bg-white border border-slate-200 text-slate-500 hover:bg-slate-100'
                    }`}
                  >
                    {k === 'column' ? 'Column' : k === 'constant' ? 'Number' : 'Other KPI'}
                  </button>
                ))}
              </div>

              {term.kind === 'column' && (
                <div className="grid grid-cols-2 gap-1.5">
                  <select
                    value={term.column || ''}
                    onChange={e => updateTerm(idx, { column: e.target.value })}
                    className="w-full bg-white border border-slate-200 rounded p-1 text-[11px] min-w-0"
                  >
                    {measures.length === 0 && <option value="">No measures</option>}
                    {measures.map(m => <option key={m} value={m}>{m}</option>)}
                  </select>
                  <select
                    value={term.aggFunc || 'sum'}
                    onChange={e => updateTerm(idx, { aggFunc: e.target.value as AggFunc })}
                    className="w-full bg-white border border-slate-200 rounded p-1 text-[11px]"
                  >
                    {AGG_FUNCS.map(a => <option key={a} value={a}>{a.toUpperCase()}</option>)}
                  </select>
                </div>
              )}

              {term.kind === 'constant' && (
                <input
                  type="number"
                  step="any"
                  value={term.constant ?? 0}
                  onChange={e => updateTerm(idx, { constant: Number(e.target.value) || 0 })}
                  className="w-full bg-white border border-slate-200 rounded p-1 text-[11px]"
                />
              )}

              {term.kind === 'widgetRef' && (
                <select
                  value={term.refWidgetId || ''}
                  onChange={e => updateTerm(idx, { refWidgetId: e.target.value })}
                  className="w-full bg-white border border-slate-200 rounded p-1 text-[11px]"
                >
                  {widgetRefOptions.length === 0 && <option value="">No KPI widgets yet</option>}
                  {widgetRefOptions.map(w => <option key={w.id} value={w.id}>{w.title}</option>)}
                </select>
              )}
            </div>

            {value.terms.length > 1 && (
              <button type="button" onClick={() => removeTerm(idx)} className="text-slate-400 hover:text-rose-500 p-0.5 shrink-0">
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        </React.Fragment>
      ))}

      <div className="flex items-center justify-between pt-0.5">
        <button
          type="button"
          onClick={addTerm}
          disabled={value.terms.length >= maxTerms}
          className="text-[10px] font-bold text-blue-600 hover:text-blue-700 flex items-center gap-0.5 disabled:opacity-40"
        >
          <Plus className="w-3 h-3" /> Add Term
        </button>

        {allowPercent && (
          <label className="flex items-center gap-1 text-[10px] font-bold text-slate-500 cursor-pointer">
            <input
              type="checkbox"
              checked={!!value.scalePercent}
              onChange={e => onChange({ ...value, scalePercent: e.target.checked })}
              className="rounded border-slate-300"
            />
            Show as % (×100)
          </label>
        )}
      </div>

      <div className="text-[9px] text-slate-400 font-mono italic truncate border-t border-slate-100 pt-1">
        {describeExpression(value) || 'Empty expression'}
      </div>
    </div>
  );
};
