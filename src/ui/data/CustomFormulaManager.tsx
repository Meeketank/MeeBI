import { useState, useMemo, useRef, Component, type ErrorInfo, type ReactNode } from 'react';
import {
  Calculator, Plus, Download, Upload, Trash2,
  Play, Sparkles, Copy, FileCode, Check
} from 'lucide-react';
import { useStore } from '../../store/store';
import type { CustomFormula, CustomFormulaFn, CustomFormulaParam } from '../../engine/types';
import {
  buildCustomFormulaExpression,
  evaluateCustomFormula,
  exportTankBlob,
  importTankBuffer
} from '../../engine/customFormula';
import { downloadBlob } from '../../io/exporter';
import { Btn, Select, TextInput, EmptyState } from '../common';

const EMPTY_CUSTOM_FORMULAS: CustomFormula[] = [];

const FUNCTION_OPTIONS: { value: CustomFormulaFn; label: string; desc: string }[] = [
  { value: 'divide', label: 'Divide / Ratio / ROI (A / B)', desc: 'Calculates ratio of Param 1 to Param 2 (e.g. Cash / Debt)' },
  { value: 'add', label: 'Add / Sum (A + B)', desc: 'Sums both columns across rows' },
  { value: 'subtract', label: 'Subtract (A - B)', desc: 'Subtracts Param 2 from Param 1' },
  { value: 'multiply', label: 'Multiply (A * B)', desc: 'Multiplies both values' },
  { value: 'avg', label: 'Average ((A + B) / 2)', desc: 'Calculates arithmetic mean' },
  { value: 'pct', label: 'Percentage (A / B × 100)', desc: 'Returns percentage share' },
  { value: 'diffPct', label: 'Growth % ((A - B) / B × 100)', desc: 'Percentage delta between values' },
  { value: 'min', label: 'Minimum (Min(A, B))', desc: 'Picks the lower of the two values' },
  { value: 'max', label: 'Maximum (Max(A, B))', desc: 'Picks the higher of the two values' },
  { value: 'delete', label: 'Delete / Clear Values', desc: 'Clears or masks the matched rows' },
];

function CustomFormulaManagerInner() {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const rawCustomFormulas = useStore(s => s.wb.customFormulas);
  const customFormulas = rawCustomFormulas ?? EMPTY_CUSTOM_FORMULAS;

  // Form State
  const [formulaName, setFormulaName] = useState('MyRoI');
  const [fn, setFn] = useState<CustomFormulaFn>('divide');
  const [sheet1, setSheet1] = useState<string>('');
  const [col1, setCol1] = useState<string>('');
  const [selection1, setSelection1] = useState<'R' | 'range' | 'cells'>('R');
  const [customRange1, setCustomRange1] = useState('A1:A17');
  const [customCells1, setCustomCells1] = useState('A1, A7, A10');

  const [sheet2, setSheet2] = useState<string>('');
  const [col2, setCol2] = useState<string>('');
  const [selection2, setSelection2] = useState<'R' | 'range' | 'cells'>('R');
  const [customRange2, setCustomRange2] = useState('A1:A17');
  const [customCells2, setCustomCells2] = useState('A1, A7, A10');

  const [targetTableId, setTargetTableId] = useState<string>('');
  const [outputCol, setOutputCol] = useState('MyRoI');
  const [previewRows, setPreviewRows] = useState<(number | string | null)[] | null>(null);
  const [copiedId, setCopiedId] = useState<string | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);

  // Available sheets & tables
  const sourceOptions = useMemo(() => {
    const list: { value: string; label: string }[] = [];
    wb.tables.forEach(t => list.push({ value: t.name, label: `Table: ${t.name}` }));
    wb.sheets.forEach(s => {
      if (!list.some(x => x.value.toLowerCase() === s.name.toLowerCase())) {
        list.push({ value: s.name, label: `Sheet: ${s.name}` });
      }
    });
    return list;
  }, [wb]);

  const safeSourceOptions = sourceOptions.length > 0
    ? sourceOptions
    : [{ value: 'Sheet1', label: 'Sheet: Sheet1' }];

  const activeSheet1 = (sheet1 && safeSourceOptions.some(s => s.value.toLowerCase() === sheet1.toLowerCase()))
    ? sheet1
    : safeSourceOptions[0].value;

  const activeSheet2 = (sheet2 && safeSourceOptions.some(s => s.value.toLowerCase() === sheet2.toLowerCase()))
    ? sheet2
    : (safeSourceOptions[1]?.value || safeSourceOptions[0].value);

  // Columns for Param 1
  const cols1 = useMemo(() => {
    const t = wb.tables.find(x => x.name.toLowerCase() === activeSheet1.toLowerCase() || x.id === activeSheet1);
    if (t) {
      const ds = model.dataset(t.id);
      return ds ? ds.headers : [];
    }
    return [];
  }, [activeSheet1, wb, model]);

  // Columns for Param 2
  const cols2 = useMemo(() => {
    const t = wb.tables.find(x => x.name.toLowerCase() === activeSheet2.toLowerCase() || x.id === activeSheet2);
    if (t) {
      const ds = model.dataset(t.id);
      return ds ? ds.headers : [];
    }
    return [];
  }, [activeSheet2, wb, model]);

  const activeCol1 = (col1 && cols1.includes(col1)) ? col1 : (cols1[0] || 'Cash');
  const activeCol2 = (col2 && cols2.includes(col2)) ? col2 : (cols2[1] || cols2[0] || 'Debt');

  const tableOptions = wb.tables.length > 0
    ? wb.tables.map(t => ({ value: t.id, label: t.name }))
    : [{ value: '', label: 'No tables available' }];

  const activeTargetTableId = (targetTableId && wb.tables.some(t => t.id === targetTableId))
    ? targetTableId
    : (wb.tables[0]?.id || '');

  const col1Options = cols1.length > 0
    ? cols1.map(c => ({ value: c, label: c }))
    : [{ value: activeCol1, label: activeCol1 || 'No columns found' }];

  const col2Options = cols2.length > 0
    ? cols2.map(c => ({ value: c, label: c }))
    : [{ value: activeCol2, label: activeCol2 || 'No columns found' }];

  // Effective selection strings
  const effectiveSel1 = selection1 === 'R' ? 'R' : selection1 === 'range' ? customRange1 : customCells1;
  const effectiveSel2 = selection2 === 'R' ? 'R' : selection2 === 'range' ? customRange2 : customCells2;

  // Dynamic formula string representation
  const activeParams: CustomFormulaParam[] = useMemo(() => [
    { sheetOrTable: activeSheet1, column: activeCol1, selection: effectiveSel1 },
    { sheetOrTable: activeSheet2, column: activeCol2, selection: effectiveSel2 },
  ], [activeSheet1, activeCol1, effectiveSel1, activeSheet2, activeCol2, effectiveSel2]);

  const liveExpression = useMemo(() => {
    return buildCustomFormulaExpression(formulaName, activeParams);
  }, [formulaName, activeParams]);

  // Test / Preview Formula evaluation
  const handleTestPreview = () => {
    const tempFormula: CustomFormula = {
      id: 'preview',
      name: formulaName,
      fn,
      rawExpression: liveExpression,
      params: activeParams,
    };
    const res = evaluateCustomFormula(tempFormula, wb, model);
    if (res.success) {
      setPreviewRows(res.values.slice(0, 8));
      useStore.getState().toast(`Preview evaluated: ${res.rowCount} rows calculated.`, 'info');
    } else {
      setPreviewRows(null);
      useStore.getState().toast(res.error || 'Evaluation failed. Check column names.', 'error');
    }
  };

  // Save Formula and Apply to Table
  const handleSaveAndApply = () => {
    if (!formulaName.trim()) {
      useStore.getState().toast('Please provide a formula name (e.g. MyRoI).', 'error');
      return;
    }
    const targetId = activeTargetTableId;
    const newFormula: CustomFormula = {
      id: '',
      name: formulaName.trim(),
      fn,
      rawExpression: liveExpression,
      params: activeParams,
      targetTableId: targetId || undefined,
      outputColumn: outputCol.trim() || formulaName.trim(),
      createdAt: new Date().toISOString(),
    };

    const saved = useStore.getState().addCustomFormula(newFormula);

    if (targetId) {
      useStore.getState().applyCustomFormula(saved.id, targetId, newFormula.outputColumn || formulaName);
    }
  };

  // Confidential .tank Export
  const handleExportTank = () => {
    if (customFormulas.length === 0) {
      useStore.getState().toast('No custom formulas to export. Create one first.', 'info');
      return;
    }

    const blob = exportTankBlob(customFormulas);
    const safeName = (wb.name || 'MeeBI').replace(/[^a-zA-Z0-9_-]/g, '_');
    downloadBlob(blob, `${safeName}_Custom_Formulas.tank`);

    // 10-second warning toaster with cross button as requested
    useStore.getState().toast(
      '⚠️ Confidential .tank Formula Container Exported (10s auto-close). This proprietary encrypted file can only be decrypted and opened within MeeBI. Not readable in Notepad or Word.',
      'error',
      undefined,
      10000
    );
  };

  // Confidential .tank Import
  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const buffer = await file.arrayBuffer();
      const res = importTankBuffer(buffer);
      if (res.success && res.formulas) {
        const count = useStore.getState().importCustomFormulas(res.formulas);
        useStore.getState().toast(`Successfully imported ${count} custom formulas from .tank container.`, 'success');

        // Automatically evaluate any formulas that match existing tables
        let autoApplied = 0;
        res.formulas.forEach(f => {
          if (f.targetTableId && wb.tables.some(t => t.id === f.targetTableId)) {
            const ok = useStore.getState().applyCustomFormula(f.id, f.targetTableId, f.outputColumn || f.name);
            if (ok) autoApplied++;
          }
        });
        if (autoApplied > 0) {
          useStore.getState().toast(`Automatically calculated and updated ${autoApplied} table columns.`, 'info');
        }
      } else {
        useStore.getState().toast(`Failed to import .tank: ${res.error}`, 'error');
      }
    } catch (err) {
      useStore.getState().toast('Failed to read .tank file. File may be corrupted or invalid.', 'error');
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  return (
    <div className="flex-1 overflow-y-auto p-4 sm:p-6 bg-slate-50 min-h-0">
      <div className="max-w-5xl mx-auto space-y-6">
        {/* Top Header & Confidential Portability Bar */}
        <div className="flex flex-wrap items-center justify-between gap-4 bg-white p-4 rounded-xl border border-slate-200 shadow-xs">
          <div className="flex items-center gap-3">
            <span className="flex h-10 w-10 items-center justify-center rounded-xl bg-violet-600 text-white shadow-xs">
              <Calculator className="h-5 w-5" />
            </span>
            <div>
              <div className="text-base font-bold text-slate-900 leading-tight">Custom Multi-Sheet Formulas</div>
              <div className="text-xs text-slate-500">Cross-sheet evaluation with full row (R), range, and confidential .tank encryption</div>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <input
              type="file"
              ref={fileInputRef}
              onChange={handleFileChange}
              accept=".tank"
              className="hidden"
            />
            <Btn
              variant="ghost"
              size="sm"
              onClick={() => fileInputRef.current?.click()}
              className="gap-1.5 text-xs text-slate-700 hover:bg-slate-100 border border-slate-200 h-8"
              title="Import proprietary .tank formulas into this workbook"
            >
              <Upload className="h-3.5 w-3.5 text-blue-600" />
              <span>Import (.tank)</span>
            </Btn>

            <Btn
              variant="primary"
              size="sm"
              onClick={handleExportTank}
              className="gap-1.5 text-xs font-semibold bg-violet-600 hover:bg-violet-700 h-8 shadow-xs"
              title="Export all formulas into confidential encrypted .tank container"
            >
              <Download className="h-3.5 w-3.5" />
              <span>Export Formulas (.tank)</span>
            </Btn>
          </div>
        </div>

        {/* Formula Designer & Builder Card */}
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-xs space-y-5">
          <div className="flex items-center justify-between border-b border-slate-100 pb-3">
            <div className="flex items-center gap-2">
              <Sparkles className="h-4 w-4 text-violet-600" />
              <h3 className="font-bold text-sm text-[#203650]">Design New Custom Formula</h3>
            </div>
            <span className="text-xs text-slate-400">Multi-Sheet • Cross-Table • Row / Cell Mappings</span>
          </div>

          {/* Primary Formula Metadata */}
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Formula Name:</label>
              <TextInput
                value={formulaName}
                onChange={e => {
                  setFormulaName(e.target.value);
                  setOutputCol(e.target.value);
                }}
                placeholder="e.g. MyRoI"
                className="text-xs font-semibold text-[#203650] h-8"
              />
            </div>

            <div className="sm:col-span-2">
              <label className="block text-xs font-semibold text-slate-700 mb-1">Function Operation:</label>
              <Select
                value={fn}
                onChange={v => setFn(v as CustomFormulaFn)}
                options={FUNCTION_OPTIONS.map(opt => ({ value: opt.value, label: opt.label }))}
                className="text-xs font-medium text-[#203650] h-8"
              />
            </div>
          </div>

          {/* Parameter 1 Definition */}
          <div className="bg-slate-50/80 rounded-lg p-3.5 border border-slate-200 space-y-3">
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold text-slate-800 uppercase tracking-wider">Parameter 1 (e.g. Cash / Numerator)</span>
              <span className="text-[11px] text-slate-400">Sheet 1 Column</span>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <span className="text-[11px] text-slate-500">Source Table / Sheet:</span>
                <Select
                  value={activeSheet1}
                  onChange={setSheet1}
                  options={safeSourceOptions}
                  className="text-xs h-7 mt-0.5"
                />
              </div>

              <div>
                <span className="text-[11px] text-slate-500">Column Name:</span>
                <Select
                  value={activeCol1}
                  onChange={setCol1}
                  options={col1Options}
                  className="text-xs h-7 mt-0.5"
                />
              </div>

              <div>
                <span className="text-[11px] text-slate-500">Row Selection:</span>
                <div className="flex items-center gap-2 mt-0.5">
                  <Select
                    value={selection1}
                    onChange={v => setSelection1(v as any)}
                    options={[
                      { value: 'R', label: 'R (Full Data Row)' },
                      { value: 'range', label: 'Range (A1:A17)' },
                      { value: 'cells', label: 'Cells (A1, A7, A10)' },
                    ]}
                    className="text-xs h-7 flex-1"
                  />
                  {selection1 === 'range' && (
                    <TextInput
                      value={customRange1}
                      onChange={e => setCustomRange1(e.target.value)}
                      className="w-20 h-7 text-xs"
                      placeholder="A1:A17"
                    />
                  )}
                  {selection1 === 'cells' && (
                    <TextInput
                      value={customCells1}
                      onChange={e => setCustomCells1(e.target.value)}
                      className="w-24 h-7 text-xs"
                      placeholder="A1, A7, A10"
                    />
                  )}
                </div>
              </div>
            </div>
          </div>

          {/* Parameter 2 Definition */}
          {fn !== 'delete' && (
            <div className="bg-slate-50/80 rounded-lg p-3.5 border border-slate-200 space-y-3">
              <div className="flex items-center justify-between">
                <span className="text-xs font-bold text-slate-800 uppercase tracking-wider">Parameter 2 (e.g. Debt / Denominator)</span>
                <span className="text-[11px] text-slate-400">Can be same sheet or different sheet</span>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div>
                  <span className="text-[11px] text-slate-500">Source Table / Sheet:</span>
                  <Select
                    value={activeSheet2}
                    onChange={setSheet2}
                    options={safeSourceOptions}
                    className="text-xs h-7 mt-0.5"
                  />
                </div>

                <div>
                  <span className="text-[11px] text-slate-500">Column Name:</span>
                  <Select
                    value={activeCol2}
                    onChange={setCol2}
                    options={col2Options}
                    className="text-xs h-7 mt-0.5"
                  />
                </div>

                <div>
                  <span className="text-[11px] text-slate-500">Row Selection:</span>
                  <div className="flex items-center gap-2 mt-0.5">
                    <Select
                      value={selection2}
                      onChange={v => setSelection2(v as any)}
                      options={[
                        { value: 'R', label: 'R (Full Data Row)' },
                        { value: 'range', label: 'Range (A1:A17)' },
                        { value: 'cells', label: 'Cells (A1, A7, A10)' },
                      ]}
                      className="text-xs h-7 flex-1"
                    />
                    {selection2 === 'range' && (
                      <TextInput
                        value={customRange2}
                        onChange={e => setCustomRange2(e.target.value)}
                        className="w-20 h-7 text-xs"
                        placeholder="A1:A17"
                      />
                    )}
                    {selection2 === 'cells' && (
                      <TextInput
                        value={customCells2}
                        onChange={e => setCustomCells2(e.target.value)}
                        className="w-24 h-7 text-xs"
                        placeholder="A1, A7, A10"
                      />
                    )}
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* Generated Code & Expression Banner */}
          <div className="p-3 bg-slate-900 rounded-lg text-slate-100 font-mono text-xs flex items-center justify-between overflow-x-auto">
            <div className="flex items-center gap-2">
              <span className="text-violet-400 font-bold">SYNTAX:</span>
              <code className="text-emerald-300 font-bold">{liveExpression}</code>
            </div>
            <button
              type="button"
              onClick={() => {
                navigator.clipboard.writeText(liveExpression);
                setCopiedId('live');
                setTimeout(() => setCopiedId(null), 1500);
              }}
              className="text-slate-400 hover:text-white p-1 text-[11px] flex items-center gap-1"
            >
              {copiedId === 'live' ? <Check className="h-3 w-3 text-emerald-400" /> : <Copy className="h-3 w-3" />}
              <span>Copy</span>
            </button>
          </div>

          {/* Target Output Column & Action Buttons */}
          <div className="flex flex-wrap items-center justify-between gap-4 pt-2 border-t border-slate-100">
            <div className="flex flex-wrap items-center gap-3">
              <div className="flex items-center gap-1.5">
                <span className="text-xs font-semibold text-slate-600">Target Table:</span>
                <Select
                  value={activeTargetTableId}
                  onChange={setTargetTableId}
                  options={tableOptions}
                  className="text-xs h-7 w-36"
                />
              </div>

              <div className="flex items-center gap-1.5">
                <span className="text-xs font-semibold text-slate-600">Output Column:</span>
                <TextInput
                  value={outputCol}
                  onChange={e => setOutputCol(e.target.value)}
                  placeholder="Column Name"
                  className="text-xs h-7 w-32"
                />
              </div>
            </div>

            <div className="flex items-center gap-2">
              <Btn
                variant="ghost"
                size="sm"
                onClick={handleTestPreview}
                className="gap-1 text-xs text-slate-700 hover:bg-slate-100 border border-slate-200 h-8"
              >
                <Play className="h-3.5 w-3.5 text-blue-600" />
                <span>Test & Preview</span>
              </Btn>

              <Btn
                variant="primary"
                size="sm"
                onClick={handleSaveAndApply}
                className="gap-1.5 text-xs font-semibold bg-[#265EE1] hover:bg-blue-700 h-8 shadow-xs"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>Save & Calculate Column</span>
              </Btn>
            </div>
          </div>

          {/* Evaluation Preview Table (if tested) */}
          {previewRows && (
            <div className="mt-3 p-3 bg-blue-50/60 rounded-lg border border-blue-200">
              <div className="text-xs font-bold text-blue-900 mb-2 flex items-center justify-between">
                <span>Evaluation Sample (First 8 Rows):</span>
                <span className="text-[11px] font-normal text-blue-700">Formula validated</span>
              </div>
              <div className="flex flex-wrap gap-2">
                {previewRows.map((val, idx) => (
                  <div key={idx} className="bg-white border border-blue-200 rounded px-2.5 py-1 text-xs font-mono text-slate-800 shadow-2xs">
                    <span className="text-slate-400 mr-1.5">R{idx + 1}:</span>
                    <span className="font-bold text-[#203650]">{val !== null ? String(val) : 'null'}</span>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>

        {/* Saved Custom Formulas List */}
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-xs space-y-4">
          <div className="flex items-center justify-between">
            <h3 className="font-bold text-sm text-[#203650] flex items-center gap-2">
              <FileCode className="h-4 w-4 text-blue-600" />
              <span>Saved Custom Formulas ({customFormulas.length})</span>
            </h3>
            <span className="text-xs text-slate-400">All exportable into encrypted .tank file</span>
          </div>

          {customFormulas.length === 0 ? (
            <EmptyState
              icon={<Calculator className="h-8 w-8 text-slate-400" />}
              title="No Custom Formulas Yet"
            >
              Create your first custom multi-sheet formula above (e.g. <code>=MyROI(&#123;sheet1[Cash], R&#125;, &#123;sheet2[Debt], R&#125;)</code>) or import a confidential <code>.tank</code> file from another computer.
            </EmptyState>
          ) : (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              {customFormulas.map(f => {
                const targetTable = wb.tables.find(t => t.id === f.targetTableId)?.name;
                return (
                  <div key={f.id} className="border border-slate-200 rounded-lg p-3.5 bg-slate-50/60 hover:bg-white hover:shadow-sm transition-all space-y-2">
                    <div className="flex items-center justify-between">
                      <div className="flex items-center gap-2">
                        <span className="font-bold text-xs text-[#203650]">{f.name}</span>
                        <span className="px-1.5 py-0.5 rounded text-[10px] font-semibold bg-violet-100 text-violet-700 uppercase">
                          {f.fn}
                        </span>
                      </div>
                      <button
                        type="button"
                        onClick={() => useStore.getState().deleteCustomFormula(f.id)}
                        className="text-slate-400 hover:text-red-600 p-1 rounded"
                        title="Delete custom formula"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    </div>

                    <div className="p-2 rounded bg-slate-900 text-slate-100 font-mono text-[11px] overflow-x-auto">
                      <code className="text-emerald-300">{f.rawExpression}</code>
                    </div>

                    <div className="flex items-center justify-between text-[11px] text-slate-500 pt-1">
                      <span>Target: {targetTable || 'Model'} &bull; Col: {f.outputColumn || f.name}</span>
                      <button
                        type="button"
                        onClick={() => {
                          if (f.targetTableId) {
                            useStore.getState().applyCustomFormula(f.id, f.targetTableId, f.outputColumn || f.name);
                          }
                        }}
                        className="text-blue-600 hover:underline font-semibold flex items-center gap-1"
                      >
                        <Play className="h-2.5 w-2.5" />
                        <span>Run Now</span>
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

class CustomFormulaErrorBoundary extends Component<{ children: ReactNode }, { hasError: boolean; error: Error | null }> {
  state: { hasError: boolean; error: Error | null } = { hasError: false, error: null };

  static getDerivedStateFromError(error: Error) {
    return { hasError: true, error };
  }

  componentDidCatch(error: Error, info: ErrorInfo) {
    console.error('CustomFormulaManager caught error:', error, info);
  }

  render() {
    if (this.state.hasError) {
      return (
        <div className="flex-1 p-6 flex flex-col items-center justify-center text-center">
          <div className="bg-white border border-red-200 rounded-xl p-6 max-w-md shadow-sm space-y-3">
            <h3 className="font-bold text-red-700 text-sm">Custom Formulas Notice</h3>
            <p className="text-xs text-slate-600">{this.state.error?.message || 'Failed to render Custom Formulas view.'}</p>
            <Btn variant="primary" size="sm" onClick={() => this.setState({ hasError: false, error: null })}>
              Try Again
            </Btn>
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}

export function CustomFormulaManager() {
  return (
    <CustomFormulaErrorBoundary>
      <CustomFormulaManagerInner />
    </CustomFormulaErrorBoundary>
  );
}
