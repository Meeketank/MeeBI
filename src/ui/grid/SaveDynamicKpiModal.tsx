import { useState, useMemo } from 'react';
import { Calculator, Check, Database, Columns, Rows, Layers, Sparkles } from 'lucide-react';
import { Modal, Btn, Field, Select } from '../common';
import { useStore } from '../../store/store';
import { newId } from '../../engine/address';
import { formatValue } from '../../engine/format';
import type { Measure } from '../../engine/types';
import type { StatusBarWidgetDef, SelectionScopeInfo } from './statusBarStats';
import { buildDynamicFormula } from './statusBarStats';

export interface SaveDynamicKpiModalProps {
  widget: StatusBarWidgetDef;
  scope: SelectionScopeInfo;
  currentValue: number | string | null;
  onClose: () => void;
}

export function SaveDynamicKpiModal({
  widget,
  scope,
  currentValue,
  onClose,
}: SaveDynamicKpiModalProps) {
  const wb = useStore(s => s.wb);
  const currency = wb.settings.currency || '$';

  const { formula: initialFormula, defaultName } = useMemo(() => {
    return buildDynamicFormula(widget, scope);
  }, [widget, scope]);

  const [name, setName] = useState(defaultName);
  const [formula, setFormula] = useState(initialFormula);
  const [formatType, setFormatType] = useState<'currency' | 'decimal' | 'whole' | 'percentage' | 'general'>('decimal');
  const [currencySymbol, setCurrencySymbol] = useState(currency);

  const formatStr = useMemo(() => {
    switch (formatType) {
      case 'currency': return `"${currencySymbol}"#,##0.00`;
      case 'decimal': return '#,##0.00';
      case 'whole': return '#,##0';
      case 'percentage': return '0.0%';
      case 'general': return 'General';
    }
  }, [formatType, currencySymbol]);

  const previewFormatted = useMemo(() => {
    if (currentValue === null || currentValue === undefined) return '(no numeric value)';
    if (typeof currentValue === 'number') {
      return formatValue(currentValue, formatStr).text;
    }
    return String(currentValue);
  }, [currentValue, formatStr]);

  const handleSave = () => {
    const cleanName = name.trim();
    if (!cleanName) return;

    // Find table ID if table exists
    const targetTable = wb.tables.find(t => t.name.toLowerCase() === (scope.tableName || '').toLowerCase());
    const tableId = targetTable?.id || wb.tables[0]?.id || '';

    const newMeasure: Measure = {
      id: newId('ms'),
      name: cleanName,
      tableId,
      formula: formula.trim().replace(/^=/, ''),
      format: formatStr,
      description: `Dynamic KPI from ${widget.label} (${scope.description})`,
    };

    useStore.getState().commit(`Add dynamic KPI measure ${cleanName}`, w => ({
      ...w,
      measures: [...w.measures, newMeasure],
    }));

    useStore.getState().toast(`Dynamic KPI "${cleanName}" saved to derived data! Accessible in Reports section.`, 'success');
    onClose();
  };

  return (
    <Modal
      title={
        <div className="flex items-center gap-2 text-base font-bold text-slate-900">
          <Calculator className="h-5 w-5 text-violet-600" />
          <span>Save as Dynamic KPI</span>
        </div>
      }
      onClose={onClose}
      width={560}
      footer={
        <div className="flex items-center justify-between w-full">
          <div className="text-[11px] text-slate-500 flex items-center gap-1">
            <Database className="h-3.5 w-3.5 text-slate-400" />
            <span>Saves to backend derived data &bull; Available in Reports</span>
          </div>
          <div className="flex items-center gap-2">
            <Btn onClick={onClose}>Cancel</Btn>
            <Btn
              variant="primary"
              onClick={handleSave}
              disabled={!name.trim()}
              className="bg-violet-600 hover:bg-violet-700 text-white font-semibold"
            >
              <Check className="h-4 w-4" />
              Save Dynamic KPI
            </Btn>
          </div>
        </div>
      }
    >
      <div className="space-y-4 text-xs">
        {/* Scope Banner */}
        <div className="rounded-xl border border-violet-200 bg-violet-50/70 p-3 text-violet-900">
          <div className="flex items-center justify-between font-semibold">
            <div className="flex items-center gap-1.5">
              {scope.isEntireColumn ? (
                <Columns className="h-4 w-4 text-violet-600" />
              ) : scope.isEntireRow ? (
                <Rows className="h-4 w-4 text-violet-600" />
              ) : (
                <Layers className="h-4 w-4 text-violet-600" />
              )}
              <span>Dynamic Source: {scope.description}</span>
            </div>
            <span className="rounded bg-violet-200/80 px-2 py-0.5 text-[11px] font-bold text-violet-800">
              {widget.label}
            </span>
          </div>
          <p className="mt-1.5 text-[11px] text-violet-800/90 leading-relaxed">
            {scope.isEntireColumn ? (
              <span>
                <strong>Dynamic Column Scope:</strong> Any new rows or records added to this column in the future will automatically be calculated into this KPI.
              </span>
            ) : scope.isEntireRow ? (
              <span>
                <strong>Dynamic Row Scope:</strong> Any new columns added to this row in the future will automatically be calculated into this KPI.
              </span>
            ) : (
              <span>
                <strong>Selection Scope:</strong> This KPI dynamically computes the {widget.label} across your selected cell range.
              </span>
            )}
          </p>
        </div>

        {/* KPI Name Field */}
        <Field label="KPI Name (Space to name your KPI)" hint="Unique identifier used in Report visuals and formula references" group>
          <input
            type="text"
            autoFocus
            value={name}
            onChange={e => setName(e.target.value)}
            placeholder="e.g. Total_Revenue_Sum"
            className="w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-sm font-medium text-slate-900 focus:outline-none focus:ring-2 focus:ring-violet-500"
          />
        </Field>

        {/* Dynamic Formula Display */}
        <Field label="Dynamic Formula" hint="Calculates dynamically whenever table/sheet values are updated">
          <div className="relative">
            <input
              type="text"
              value={formula}
              onChange={e => setFormula(e.target.value)}
              className="w-full rounded-md border border-slate-300 bg-slate-50 px-3 py-1.5 font-mono text-xs text-slate-800 focus:bg-white focus:outline-none focus:ring-2 focus:ring-violet-500"
            />
          </div>
        </Field>

        {/* Format Selector */}
        <div className="grid grid-cols-2 gap-3">
          <Field label="Display Format">
            <Select
              value={formatType}
              onChange={v => setFormatType(v as typeof formatType)}
              options={[
                { value: 'decimal', label: 'Decimal Number (1,234.56)' },
                { value: 'currency', label: `Currency (${currencySymbol}1,234.56)` },
                { value: 'whole', label: 'Whole Number (1,235)' },
                { value: 'percentage', label: 'Percentage (12.3%)' },
                { value: 'general', label: 'General / Text' },
              ]}
            />
          </Field>

          {formatType === 'currency' ? (
            <Field label="Currency Symbol">
              <input
                type="text"
                value={currencySymbol}
                onChange={e => setCurrencySymbol(e.target.value)}
                maxLength={4}
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs text-slate-900 focus:outline-none focus:ring-2 focus:ring-violet-500"
              />
            </Field>
          ) : (
            <Field label="Calculation Type">
              <input
                type="text"
                readOnly
                value={`${widget.label} (${widget.fnName})`}
                className="w-full rounded-md border border-slate-200 bg-slate-100 px-3 py-1.5 text-xs text-slate-600 cursor-default"
              />
            </Field>
          )}
        </div>

        {/* Live Calculation Preview Card */}
        <div className="rounded-xl border border-slate-200 bg-slate-50/80 p-3.5 space-y-1">
          <div className="flex items-center justify-between text-[11px] font-semibold text-slate-500">
            <span className="flex items-center gap-1">
              <Sparkles className="h-3.5 w-3.5 text-amber-500" />
              Live Evaluated Value
            </span>
            <span className="font-mono text-slate-400">{formatStr}</span>
          </div>
          <div className="text-2xl font-bold text-slate-900 tabular-nums">
            {previewFormatted}
          </div>
        </div>
      </div>
    </Modal>
  );
}
