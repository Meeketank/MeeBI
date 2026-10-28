import { useState, useMemo, useRef, useEffect, Component, type ErrorInfo, type ReactNode } from 'react';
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
  exportEncryptedTank,
  importTankFile,
  findColumnMeta,
  type CustomFormulaResult
} from '../../engine/customFormula';
import { loadBigTotals } from '../../io/bigStats';
import { downloadBlob } from '../../io/exporter';
import { Btn, Select, TextInput, EmptyState, cx } from '../common';
import { askPassword } from '../ask';

const EMPTY_CUSTOM_FORMULAS: CustomFormula[] = [];

const FUNCTION_OPTIONS: { value: CustomFormulaFn; label: string; desc: string }[] = [
  { value: 'divide', label: 'Divide / Ratio / ROI (Col 1 / Col 2)', desc: 'Calculates ratio of Param 1 to Param 2 (e.g. Cash / Debt)' },
  { value: 'add', label: 'Add / Sum (Col 1 + Col 2)', desc: 'Sums both columns across rows or total sums' },
  { value: 'colSumRatio', label: '∑ Sum of Entire Col 1 / ∑ Sum of Entire Col 2 (Total Column Ratio)', desc: 'Totals entire Column 1 and divides by Total of entire Column 2' },
  { value: 'colSumAdd', label: '∑ Sum of Entire Col 1 + ∑ Sum of Entire Col 2 (Combined Total Sum)', desc: 'Totals entire Column 1 and adds Total of entire Column 2' },
  { value: 'colSumSubtract', label: '∑ Sum of Entire Col 1 - ∑ Sum of Entire Col 2 (Net Column Difference)', desc: 'Subtracts Total of entire Column 2 from Total of entire Column 1' },
  { value: 'subtract', label: 'Subtract (Col 1 - Col 2)', desc: 'Subtracts Param 2 from Param 1' },
  { value: 'multiply', label: 'Multiply (Col 1 * Col 2)', desc: 'Multiplies both values' },
  { value: 'avg', label: 'Average ((Col 1 + Col 2) / 2)', desc: 'Calculates arithmetic mean' },
  { value: 'pct', label: 'Percentage (Col 1 / Col 2 × 100)', desc: 'Returns percentage share' },
  { value: 'diffPct', label: 'Growth % ((Col 1 - Col 2) / Col 2 × 100)', desc: 'Percentage delta between values' },
  { value: 'min', label: 'Minimum (Min(Col 1, Col 2))', desc: 'Picks the lower of the two values' },
  { value: 'max', label: 'Maximum (Max(Col 1, Col 2))', desc: 'Picks the higher of the two values' },
  { value: 'delete', label: 'Delete / Clear Values', desc: 'Clears or masks the matched rows' },
];

const SELECTION_PRESET_OPTIONS = [
  { value: 'R', label: 'R (Full Data Rows (row-by-row))' },
  { value: 'SUM', label: 'SUM (Sum of Entire Column)' },
  { value: 'AVG', label: 'AVG (Average of Entire Column)' },
  { value: 'MIN', label: 'MIN (Minimum of Entire Column)' },
  { value: 'MAX', label: 'MAX (Maximum of Entire Column)' },
  { value: 'range', label: 'Custom Range (e.g. A1:A25)' },
  { value: 'cells', label: 'Specific Cells (e.g. A1, A5, A10)' },
  { value: 'custom', label: 'Custom Freeform Input' },
];

function inferSelectionMode(sel: string): string {
  const s = sel.trim().toUpperCase();
  if (s === 'R') return 'R';
  if (s === 'SUM' || s === 'TOTAL') return 'SUM';
  if (s === 'AVG' || s === 'AVERAGE') return 'AVG';
  if (s === 'MIN') return 'MIN';
  if (s === 'MAX') return 'MAX';
  if (sel.includes(':')) return 'range';
  if (sel.includes(',')) return 'cells';
  return 'custom';
}

function getSelectionBadge(sel: string): { label: string; cls: string } {
  const s = sel.trim().toUpperCase();
  if (s === 'SUM' || s === 'TOTAL') {
    return { label: '∑ Total Column Sum Aggregate', cls: 'bg-emerald-50 text-emerald-700 border-emerald-200' };
  }
  if (s === 'AVG' || s === 'AVERAGE') {
    return { label: 'x̄ Column Average Aggregate', cls: 'bg-violet-50 text-violet-700 border-violet-200' };
  }
  if (s === 'MIN') {
    return { label: '↓ Column Minimum Aggregate', cls: 'bg-indigo-50 text-indigo-700 border-indigo-200' };
  }
  if (s === 'MAX') {
    return { label: '↑ Column Maximum Aggregate', cls: 'bg-indigo-50 text-indigo-700 border-indigo-200' };
  }
  if (sel.includes(':')) {
    return { label: `📐 Range Filter: ${sel}`, cls: 'bg-amber-50 text-amber-700 border-amber-200' };
  }
  if (sel.includes(',')) {
    return { label: `🎯 Discrete Cells: ${sel}`, cls: 'bg-purple-50 text-purple-700 border-purple-200' };
  }
  return { label: '⚡ Row-by-Row Evaluation', cls: 'bg-blue-50 text-blue-700 border-blue-200' };
}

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
  const [selection1, setSelection1] = useState<string>('R');

  const [sheet2, setSheet2] = useState<string>('');
  const [col2, setCol2] = useState<string>('');
  const [selection2, setSelection2] = useState<string>('R');

  const [targetTableId, setTargetTableId] = useState<string>('');
  const [outputCol, setOutputCol] = useState('MyRoI');
  const [scalarPlacement, setScalarPlacement] = useState<'single' | 'broadcast'>('single');
  const [previewResult, setPreviewResult] = useState<CustomFormulaResult | null>(null);
  const [copiedId, setCopiedId] = useState<string | null>(null);

  useEffect(() => {
    wb.tables.forEach(t => {
      if (t.big) loadBigTotals(t).catch(() => null);
    });
  }, [wb.tables]);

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

  // Column metadata (letter, start/end rows, default ranges)
  const meta1 = useMemo(() => findColumnMeta(wb, model, activeSheet1, activeCol1), [wb, model, activeSheet1, activeCol1]);
  const meta2 = useMemo(() => findColumnMeta(wb, model, activeSheet2, activeCol2), [wb, model, activeSheet2, activeCol2]);

  // Ghost autocomplete recommendations for selection inputs
  const ghost1 = useMemo(() => {
    const s = selection1.trim();
    if (!s) return meta1.defaultRange;
    const colL = meta1.colLetter.toUpperCase();
    if (s.toUpperCase() === colL) return `${meta1.startRow}:${colL}${meta1.endRow}`;
    if (s.toUpperCase() === `${colL}${meta1.startRow}`) return `:${colL}${meta1.endRow}`;
    if (s.endsWith(':')) return `${colL}${meta1.endRow}`;
    if (meta1.defaultRange.toUpperCase().startsWith(s.toUpperCase()) && s.length < meta1.defaultRange.length) {
      return meta1.defaultRange.slice(s.length);
    }
    return null;
  }, [selection1, meta1]);

  const ghost2 = useMemo(() => {
    const s = selection2.trim();
    if (!s) return meta2.defaultRange;
    const colL = meta2.colLetter.toUpperCase();
    if (s.toUpperCase() === colL) return `${meta2.startRow}:${colL}${meta2.endRow}`;
    if (s.toUpperCase() === `${colL}${meta2.startRow}`) return `:${colL}${meta2.endRow}`;
    if (s.endsWith(':')) return `${colL}${meta2.endRow}`;
    if (meta2.defaultRange.toUpperCase().startsWith(s.toUpperCase()) && s.length < meta2.defaultRange.length) {
      return meta2.defaultRange.slice(s.length);
    }
    return null;
  }, [selection2, meta2]);

  // Dynamic formula string representation
  const activeParams: CustomFormulaParam[] = useMemo(() => [
    { sheetOrTable: activeSheet1, column: activeCol1, selection: selection1.trim() || 'R' },
    { sheetOrTable: activeSheet2, column: activeCol2, selection: selection2.trim() || 'R' },
  ], [activeSheet1, activeCol1, selection1, activeSheet2, activeCol2, selection2]);

  const liveExpression = useMemo(() => {
    return buildCustomFormulaExpression(formulaName, activeParams);
  }, [formulaName, activeParams]);

  // Test / Preview Formula evaluation
  const handleTestPreview = async () => {
    const t1 = wb.tables.find(t => t.name.toLowerCase() === activeSheet1.toLowerCase() || t.id === activeSheet1);
    const t2 = wb.tables.find(t => t.name.toLowerCase() === activeSheet2.toLowerCase() || t.id === activeSheet2);
    if (t1?.big) await loadBigTotals(t1).catch(() => null);
    if (t2?.big) await loadBigTotals(t2).catch(() => null);

    const tempFormula: CustomFormula = {
      id: 'preview',
      name: formulaName,
      fn,
      rawExpression: liveExpression,
      params: activeParams,
    };
    const res = evaluateCustomFormula(tempFormula, wb, model);
    setPreviewResult(res);
    if (res.success) {
      if (res.warning) {
        useStore.getState().toast(res.warning, 'info');
      } else if (res.isScalar) {
        useStore.getState().toast(`Evaluated column total aggregate: ${res.scalarResult ?? 0}`, 'info');
      } else {
        useStore.getState().toast(`Preview evaluated: ${res.rowCount} rows calculated.`, 'info');
      }
    } else {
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
      placement: previewResult?.isScalar ? scalarPlacement : undefined,
      createdAt: new Date().toISOString(),
    };

    const saved = useStore.getState().addCustomFormula(newFormula);

    if (targetId) {
      useStore.getState().applyCustomFormula(saved.id, targetId, newFormula.outputColumn || formulaName, scalarPlacement);
    }
  };

  // .tank export: encrypted with a password (AES-256-GCM), or only scrambled without one
  const handleExportTank = async (encrypt: boolean) => {
    if (customFormulas.length === 0) {
      useStore.getState().toast('No custom formulas to export. Create one first.', 'info');
      return;
    }
    const safeName = (wb.name || 'MeeBI').replace(/[^a-zA-Z0-9_-]/g, '_');
    if (!encrypt) {
      downloadBlob(exportTankBlob(customFormulas), `${safeName}_Custom_Formulas.tank`);
      useStore.getState().toast('Exported the formulas without a password. The file is scrambled so it does not read as text, but it is not encrypted: anyone with MeeBI can open it.', 'info', undefined, 10000);
      return;
    }
    const password = await askPassword('Encrypt the formulas', 'Choose a password for this .tank file. Anyone importing it needs the password, and MeeBI cannot recover the formulas if it is lost.', { confirm: true, okLabel: 'Export' });
    if (password === null) return;
    try {
      const blob = await exportEncryptedTank(customFormulas, password);
      downloadBlob(blob, `${safeName}_Custom_Formulas.tank`);
      useStore.getState().toast('Exported the formulas encrypted with your password (AES-256-GCM). Without the password nobody can read them, and a changed file is refused.', 'success', undefined, 10000);
    } catch (err) {
      useStore.getState().toast(`Couldn't encrypt the formulas: ${(err as Error).message}`, 'error');
    }
  };

  // .tank import: an encrypted file asks for its password
  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const buffer = await file.arrayBuffer();
      let res = await importTankFile(buffer);
      for (let attempt = 0; res.needsPassword || (res.wrongPassword && attempt < 3); attempt++) {
        const pw = await askPassword(res.wrongPassword ? 'Wrong password' : 'Encrypted formulas', res.wrongPassword ? 'That password did not open the file (or the file was changed after it was saved). Try again.' : `${file.name} is encrypted. Enter its password to import the formulas.`, { okLabel: 'Import' });
        if (pw === null) return;
        res = await importTankFile(buffer, pw);
      }
      if (res.success && res.formulas) {
        const count = useStore.getState().importCustomFormulas(res.formulas);
        useStore.getState().toast(`Imported ${count} custom formula${count === 1 ? '' : 's'} from ${res.encrypted ? 'an encrypted' : 'a scrambled (not encrypted)'} .tank file.`, 'success');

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
              <div className="text-xs text-slate-500">Cross-sheet evaluation with full row (R), range, and password-encrypted .tank files</div>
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
              title="Import formulas from a .tank file (encrypted ones ask for their password)"
            >
              <Upload className="h-3.5 w-3.5 text-blue-600" />
              <span>Import (.tank)</span>
            </Btn>

            <Btn
              variant="primary"
              size="sm"
              onClick={() => { void handleExportTank(true); }}
              className="gap-1.5 text-xs font-semibold bg-violet-600 hover:bg-violet-700 h-8 shadow-xs"
              title="Export all formulas into a .tank file encrypted with a password you choose (AES-256-GCM)"
            >
              <Download className="h-3.5 w-3.5" />
              <span>Export encrypted (.tank)</span>
            </Btn>
            <Btn
              variant="ghost"
              size="sm"
              onClick={() => { void handleExportTank(false); }}
              className="text-xs text-slate-600 hover:bg-slate-100 border border-slate-200 h-8"
              title="No password: the file is only scrambled, not encrypted. Anyone with MeeBI can open it."
            >
              <span>Without password</span>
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
                onChange={v => {
                  const chosen = v as CustomFormulaFn;
                  setFn(chosen);
                  if (chosen === 'colSumRatio' || chosen === 'colSumAdd' || chosen === 'colSumSubtract') {
                    setSelection1('SUM');
                    setSelection2('SUM');
                  }
                }}
                options={FUNCTION_OPTIONS.map(opt => ({ value: opt.value, label: opt.label }))}
                className="text-xs font-medium text-[#203650] h-8"
              />
              <p className="text-[11px] text-slate-500 mt-1">
                {FUNCTION_OPTIONS.find(opt => opt.value === fn)?.desc}
              </p>
            </div>
          </div>

          {/* Parameter 1 Definition */}
          <div className="bg-slate-50/90 rounded-xl p-4 border border-slate-200 space-y-3 shadow-2xs">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                <span className="flex h-5 w-5 items-center justify-center rounded-full bg-blue-600 text-[11px] font-bold text-white">1</span>
                <span className="text-xs font-bold text-slate-800 uppercase tracking-wider">Parameter 1 (e.g. Cash / Numerator / First Column)</span>
              </div>
              <div className="flex items-center gap-2">
                <span className={cx('text-[11px] px-2 py-0.5 rounded border font-medium', getSelectionBadge(selection1).cls)}>
                  {getSelectionBadge(selection1).label}
                </span>
                <span className="text-[11px] font-mono font-bold text-slate-700 bg-white px-2 py-0.5 rounded border border-slate-200">
                  {`{${activeSheet1}[${activeCol1}], ${selection1.trim() || 'R'}}`}
                </span>
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <span className="text-[11px] font-semibold text-slate-600">Source Table / Sheet:</span>
                <Select
                  value={activeSheet1}
                  onChange={setSheet1}
                  options={safeSourceOptions}
                  className="text-xs h-8 mt-1 font-medium"
                />
              </div>

              <div>
                <span className="text-[11px] font-semibold text-slate-600">Column Name:</span>
                <Select
                  value={activeCol1}
                  onChange={setCol1}
                  options={col1Options}
                  className="text-xs h-8 mt-1 font-medium"
                />
              </div>

              <div>
                <span className="text-[11px] font-semibold text-slate-600">Selection Mode Preset:</span>
                <Select
                  value={inferSelectionMode(selection1)}
                  onChange={v => {
                    if (v === 'R') setSelection1('R');
                    else if (v === 'SUM') setSelection1('SUM');
                    else if (v === 'AVG') setSelection1('AVG');
                    else if (v === 'MIN') setSelection1('MIN');
                    else if (v === 'MAX') setSelection1('MAX');
                    else if (v === 'range') setSelection1(selection1.includes(':') ? selection1 : meta1.defaultRange);
                    else if (v === 'cells') setSelection1(selection1.includes(',') ? selection1 : meta1.defaultCells);
                  }}
                  options={SELECTION_PRESET_OPTIONS}
                  className="text-xs h-8 mt-1 font-medium"
                />
              </div>
            </div>

            {/* Direct User Input & Quick Presets */}
            <div className="bg-white rounded-lg p-3 border border-slate-200 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-1">
                <label className="text-xs font-semibold text-slate-700">
                  User Input (Row Selection / Range / Series):
                </label>
                <span className="text-[11px] text-slate-400">
                  Type <code className="bg-slate-100 text-blue-700 px-1 py-0.5 rounded font-bold">R</code> for full rows, <code className="bg-emerald-50 text-emerald-700 px-1 py-0.5 rounded font-bold">SUM</code> for column total, or any range/cells
                </span>
              </div>

              <div className="relative">
                {ghost1 && (
                  <div
                    className="pointer-events-none absolute inset-0 flex items-center px-3 font-mono text-xs font-bold select-none z-0 overflow-hidden"
                    aria-hidden="true"
                  >
                    <span className="invisible whitespace-pre">{selection1}</span>
                    <span
                      onClick={() => setSelection1(selection1 + ghost1)}
                      className="pointer-events-auto cursor-pointer text-slate-400 dark:text-slate-500 hover:text-primary-600 font-medium transition-colors whitespace-pre"
                      title="Click or press Right Arrow [→] or [Tab] to fill"
                    >
                      {ghost1}
                    </span>
                  </div>
                )}
                <TextInput
                  value={selection1}
                  onChange={e => setSelection1(e.target.value)}
                  onKeyDown={e => {
                    if (ghost1 && (e.key === 'ArrowRight' || e.key === 'Tab')) {
                      e.preventDefault();
                      setSelection1(selection1 + ghost1);
                    }
                  }}
                  placeholder={`Enter selection: R, SUM, ${meta1.defaultRange}, or ${meta1.defaultCells}`}
                  className={cx(
                    'text-xs h-8 font-mono font-bold text-slate-900 border-slate-300 w-full relative z-10',
                    ghost1 ? 'bg-transparent' : 'bg-white'
                  )}
                />
              </div>

              {/* Quick Preset Buttons */}
              <div className="flex flex-wrap items-center gap-1.5 pt-0.5">
                <span className="text-[10px] font-semibold text-slate-400 mr-1">Quick presets:</span>
                <button
                  type="button"
                  onClick={() => setSelection1('R')}
                  className={cx(
                    'px-2 py-0.5 rounded text-[11px] font-mono border transition-all cursor-pointer',
                    selection1.trim().toUpperCase() === 'R'
                      ? 'bg-blue-600 text-white border-blue-600 font-bold shadow-2xs'
                      : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                  )}
                  title="Full data row (Row-by-Row evaluation)"
                >
                  ⚡ R (All Rows)
                </button>
                <button
                  type="button"
                  onClick={() => setSelection1('SUM')}
                  className={cx(
                    'px-2 py-0.5 rounded text-[11px] font-mono border transition-all cursor-pointer',
                    selection1.trim().toUpperCase() === 'SUM'
                      ? 'bg-emerald-600 text-white border-emerald-600 font-bold shadow-2xs'
                      : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                  )}
                  title="Sum of entire column (Column total aggregate)"
                >
                  ∑ SUM (Col Total)
                </button>
                <button
                  type="button"
                  onClick={() => setSelection1('AVG')}
                  className={cx(
                    'px-2 py-0.5 rounded text-[11px] font-mono border transition-all cursor-pointer',
                    selection1.trim().toUpperCase() === 'AVG'
                      ? 'bg-violet-600 text-white border-violet-600 font-bold shadow-2xs'
                      : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                  )}
                  title="Average of entire column"
                >
                  x̄ AVG (Column Mean)
                </button>
                <button
                  type="button"
                  onClick={() => setSelection1(meta1.defaultRange)}
                  className={cx(
                    'px-2 py-0.5 rounded text-[11px] font-mono border transition-all cursor-pointer',
                    selection1.includes(':')
                      ? 'bg-amber-600 text-white border-amber-600 font-bold shadow-2xs'
                      : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                  )}
                  title={`Custom range format for column ${meta1.colLetter}`}
                >
                  Range ({meta1.defaultRange})
                </button>
                <button
                  type="button"
                  onClick={() => setSelection1(meta1.defaultCells)}
                  className={cx(
                    'px-2 py-0.5 rounded text-[11px] font-mono border transition-all cursor-pointer',
                    selection1.includes(',')
                      ? 'bg-purple-600 text-white border-purple-600 font-bold shadow-2xs'
                      : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                  )}
                  title={`Specific individual cells in column ${meta1.colLetter}`}
                >
                  Cells ({meta1.defaultCells})
                </button>
              </div>

              <div className="flex flex-wrap items-center justify-between text-[11px] text-slate-500 pt-1 border-t border-slate-100">
                <div className="flex items-center gap-1.5">
                  <span className="font-semibold text-slate-600">Column Location:</span>
                  <span className="font-mono font-bold text-blue-700 bg-blue-50 px-1.5 py-0.5 rounded border border-blue-200">
                    Column {meta1.colLetter}
                  </span>
                  <span className="text-slate-400">
                    (Data rows: {meta1.startRow} to {meta1.endRow})
                  </span>
                </div>
                {ghost1 && (
                  <button
                    type="button"
                    onClick={() => setSelection1(selection1 + ghost1)}
                    className="text-primary-600 hover:text-primary-800 font-mono text-[11px] font-semibold cursor-pointer flex items-center gap-1"
                    title="Click or press Tab / → to fill"
                  >
                    <Sparkles className="h-3 w-3 text-amber-500" />
                    Autofill: <u>{selection1 + ghost1}</u> <span className="text-[10px] text-slate-400">([→] or [Tab])</span>
                  </button>
                )}
              </div>
            </div>
          </div>

          {/* Parameter 2 Definition */}
          {fn !== 'delete' && (
            <div className="bg-slate-50/90 rounded-xl p-4 border border-slate-200 space-y-3 shadow-2xs">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2">
                  <span className="flex h-5 w-5 items-center justify-center rounded-full bg-violet-600 text-[11px] font-bold text-white">2</span>
                  <span className="text-xs font-bold text-slate-800 uppercase tracking-wider">Parameter 2 (e.g. Debt / Denominator / Second Column)</span>
                </div>
                <div className="flex items-center gap-2">
                  <span className={cx('text-[11px] px-2 py-0.5 rounded border font-medium', getSelectionBadge(selection2).cls)}>
                    {getSelectionBadge(selection2).label}
                  </span>
                  <span className="text-[11px] font-mono font-bold text-slate-700 bg-white px-2 py-0.5 rounded border border-slate-200">
                    {`{${activeSheet2}[${activeCol2}], ${selection2.trim() || 'R'}}`}
                  </span>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div>
                  <span className="text-[11px] font-semibold text-slate-600">Source Table / Sheet:</span>
                  <Select
                    value={activeSheet2}
                    onChange={setSheet2}
                    options={safeSourceOptions}
                    className="text-xs h-8 mt-1 font-medium"
                  />
                </div>

                <div>
                  <span className="text-[11px] font-semibold text-slate-600">Column Name:</span>
                  <Select
                    value={activeCol2}
                    onChange={setCol2}
                    options={col2Options}
                    className="text-xs h-8 mt-1 font-medium"
                  />
                </div>

                <div>
                  <span className="text-[11px] font-semibold text-slate-600">Selection Mode Preset:</span>
                  <Select
                    value={inferSelectionMode(selection2)}
                    onChange={v => {
                      if (v === 'R') setSelection2('R');
                      else if (v === 'SUM') setSelection2('SUM');
                      else if (v === 'AVG') setSelection2('AVG');
                      else if (v === 'MIN') setSelection2('MIN');
                      else if (v === 'MAX') setSelection2('MAX');
                      else if (v === 'range') setSelection2(selection2.includes(':') ? selection2 : meta2.defaultRange);
                      else if (v === 'cells') setSelection2(selection2.includes(',') ? selection2 : meta2.defaultCells);
                    }}
                    options={SELECTION_PRESET_OPTIONS}
                    className="text-xs h-8 mt-1 font-medium"
                  />
                </div>
              </div>

              {/* Direct User Input & Quick Presets */}
              <div className="bg-white rounded-lg p-3 border border-slate-200 space-y-2">
                <div className="flex flex-wrap items-center justify-between gap-1">
                  <label className="text-xs font-semibold text-slate-700">
                    User Input (Row Selection / Range / Series):
                  </label>
                  <span className="text-[11px] text-slate-400">
                    Type <code className="bg-slate-100 text-blue-700 px-1 py-0.5 rounded font-bold">R</code> for full rows, <code className="bg-emerald-50 text-emerald-700 px-1 py-0.5 rounded font-bold">SUM</code> for column total, or any range/cells
                  </span>
                </div>

                <div className="relative">
                  {ghost2 && (
                    <div
                      className="pointer-events-none absolute inset-0 flex items-center px-3 font-mono text-xs font-bold select-none z-0 overflow-hidden"
                      aria-hidden="true"
                    >
                      <span className="invisible whitespace-pre">{selection2}</span>
                      <span
                        onClick={() => setSelection2(selection2 + ghost2)}
                        className="pointer-events-auto cursor-pointer text-slate-400 dark:text-slate-500 hover:text-primary-600 font-medium transition-colors whitespace-pre"
                        title="Click or press Right Arrow [→] or [Tab] to fill"
                      >
                        {ghost2}
                      </span>
                    </div>
                  )}
                  <TextInput
                    value={selection2}
                    onChange={e => setSelection2(e.target.value)}
                    onKeyDown={e => {
                      if (ghost2 && (e.key === 'ArrowRight' || e.key === 'Tab')) {
                        e.preventDefault();
                        setSelection2(selection2 + ghost2);
                      }
                    }}
                    placeholder={`Enter selection: R, SUM, ${meta2.defaultRange}, or ${meta2.defaultCells}`}
                    className={cx(
                      'text-xs h-8 font-mono font-bold text-slate-900 border-slate-300 w-full relative z-10',
                      ghost2 ? 'bg-transparent' : 'bg-white'
                    )}
                  />
                </div>

                {/* Quick Preset Buttons */}
                <div className="flex flex-wrap items-center gap-1.5 pt-0.5">
                  <span className="text-[10px] font-semibold text-slate-400 mr-1">Quick presets:</span>
                  <button
                    type="button"
                    onClick={() => setSelection2('R')}
                    className={cx(
                      'px-2 py-0.5 rounded text-[11px] font-mono border transition-all cursor-pointer',
                      selection2.trim().toUpperCase() === 'R'
                        ? 'bg-blue-600 text-white border-blue-600 font-bold shadow-2xs'
                        : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                    )}
                    title="Full data row (Row-by-Row evaluation)"
                  >
                    ⚡ R (All Rows)
                  </button>
                  <button
                    type="button"
                    onClick={() => setSelection2('SUM')}
                    className={cx(
                      'px-2 py-0.5 rounded text-[11px] font-mono border transition-all cursor-pointer',
                      selection2.trim().toUpperCase() === 'SUM'
                        ? 'bg-emerald-600 text-white border-emerald-600 font-bold shadow-2xs'
                        : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                    )}
                    title="Sum of entire column (Column total aggregate)"
                  >
                    ∑ SUM (Col Total)
                  </button>
                  <button
                    type="button"
                    onClick={() => setSelection2('AVG')}
                    className={cx(
                      'px-2 py-0.5 rounded text-[11px] font-mono border transition-all cursor-pointer',
                      selection2.trim().toUpperCase() === 'AVG'
                        ? 'bg-violet-600 text-white border-violet-600 font-bold shadow-2xs'
                        : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                    )}
                    title="Average of entire column"
                  >
                    x̄ AVG (Column Mean)
                  </button>
                  <button
                    type="button"
                    onClick={() => setSelection2(meta2.defaultRange)}
                    className={cx(
                      'px-2 py-0.5 rounded text-[11px] font-mono border transition-all cursor-pointer',
                      selection2.includes(':')
                        ? 'bg-amber-600 text-white border-amber-600 font-bold shadow-2xs'
                        : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                    )}
                    title={`Custom range format for column ${meta2.colLetter}`}
                  >
                    Range ({meta2.defaultRange})
                  </button>
                  <button
                    type="button"
                    onClick={() => setSelection2(meta2.defaultCells)}
                    className={cx(
                      'px-2 py-0.5 rounded text-[11px] font-mono border transition-all cursor-pointer',
                      selection2.includes(',')
                        ? 'bg-purple-600 text-white border-purple-600 font-bold shadow-2xs'
                        : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                    )}
                    title={`Discrete individual cells in column ${meta2.colLetter}`}
                  >
                    Cells ({meta2.defaultCells})
                  </button>
                </div>

                <div className="flex flex-wrap items-center justify-between text-[11px] text-slate-500 pt-1 border-t border-slate-100">
                  <div className="flex items-center gap-1.5">
                    <span className="font-semibold text-slate-600">Column Location:</span>
                    <span className="font-mono font-bold text-blue-700 bg-blue-50 px-1.5 py-0.5 rounded border border-blue-200">
                      Column {meta2.colLetter}
                    </span>
                    <span className="text-slate-400">
                      (Data rows: {meta2.startRow} to {meta2.endRow})
                    </span>
                  </div>
                  {ghost2 && (
                    <button
                      type="button"
                      onClick={() => setSelection2(selection2 + ghost2)}
                      className="text-primary-600 hover:text-primary-800 font-mono text-[11px] font-semibold cursor-pointer flex items-center gap-1"
                      title="Click or press Tab / → to fill"
                    >
                      <Sparkles className="h-3 w-3 text-amber-500" />
                      Autofill: <u>{selection2 + ghost2}</u> <span className="text-[10px] text-slate-400">([→] or [Tab])</span>
                    </button>
                  )}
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

          {/* Evaluation Preview Card (if tested) */}
          {previewResult && previewResult.success && (
            previewResult.isScalar ? (
              <div className="mt-4 p-4 bg-gradient-to-br from-blue-50/90 via-indigo-50/50 to-slate-50 rounded-xl border border-blue-200/90 shadow-xs space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2 border-b border-blue-200/60 pb-2.5">
                  <div className="flex items-center gap-2">
                    <span className="flex h-5 w-5 items-center justify-center rounded-full bg-blue-600 text-[10px] font-bold text-white shadow-2xs">∑</span>
                    <span className="text-xs font-bold text-blue-900 uppercase tracking-wider">
                      Total Column Aggregate Calculation Result
                    </span>
                  </div>
                  <div className="flex items-center gap-2">
                    <span className="text-[11px] font-mono px-2 py-0.5 rounded bg-blue-100 text-blue-800 font-semibold border border-blue-200">
                      {previewResult.formulaDesc}
                    </span>
                    <span className="text-[11px] text-emerald-700 font-bold bg-emerald-50 px-2 py-0.5 rounded border border-emerald-200">
                      Formula Validated
                    </span>
                  </div>
                </div>

                {/* Non-numeric warning if any */}
                {previewResult.warning && (
                  <div className="p-2.5 rounded-lg bg-amber-50 border border-amber-200 text-amber-800 text-xs flex items-center gap-2">
                    <span className="text-sm">⚠️</span>
                    <span>{previewResult.warning}</span>
                  </div>
                )}

                {/* Grand Calculation Flow / KPI Breakdown */}
                <div className="grid grid-cols-1 md:grid-cols-7 gap-2 items-center">
                  {/* Parameter 1 Box */}
                  <div className="md:col-span-3 bg-white p-3 rounded-lg border border-slate-200 shadow-2xs">
                    <div className="text-[11px] font-semibold text-slate-500 uppercase flex items-center justify-between">
                      <span className="truncate">{previewResult.col1Name || 'Parameter 1'}</span>
                      <span className="text-[10px] font-mono font-bold text-blue-700 bg-blue-50 px-1.5 py-0.5 rounded">
                        {previewResult.col1Op}
                      </span>
                    </div>
                    <div className="text-lg font-extrabold text-slate-900 font-mono mt-1 tabular-nums">
                      {previewResult.col1Total !== undefined
                        ? previewResult.col1Total.toLocaleString(undefined, { maximumFractionDigits: 2 })
                        : '0'}
                    </div>
                    <div className="text-[10px] text-slate-400 mt-0.5">
                      ∑ Total across {previewResult.col1Count?.toLocaleString() ?? 0} data rows
                    </div>
                  </div>

                  {/* Operator */}
                  <div className="flex flex-col items-center justify-center text-slate-500 font-bold text-base md:col-span-1">
                    <span className="h-7 w-7 rounded-full bg-slate-200/80 flex items-center justify-center text-slate-700 shadow-2xs">
                      {fn === 'divide' || fn === 'colSumRatio' || fn === 'ratio' || fn === 'pct' ? '÷' :
                       fn === 'multiply' ? '×' :
                       fn === 'subtract' || fn === 'colSumSubtract' ? '-' :
                       fn === 'min' ? 'min' :
                       fn === 'max' ? 'max' :
                       fn === 'avg' ? 'avg' : '+'}
                    </span>
                    <span className="text-[9px] uppercase tracking-wider text-slate-400 mt-0.5">
                      {fn === 'divide' || fn === 'colSumRatio' ? 'Ratio' : fn === 'multiply' ? 'Product' : fn === 'subtract' || fn === 'colSumSubtract' ? 'Difference' : 'Sum'}
                    </span>
                  </div>

                  {/* Parameter 2 Box (if present) */}
                  <div className="md:col-span-3 bg-white p-3 rounded-lg border border-slate-200 shadow-2xs">
                    <div className="text-[11px] font-semibold text-slate-500 uppercase flex items-center justify-between">
                      <span className="truncate">{previewResult.col2Name || 'Parameter 2'}</span>
                      <span className="text-[10px] font-mono font-bold text-violet-700 bg-violet-50 px-1.5 py-0.5 rounded">
                        {previewResult.col2Op}
                      </span>
                    </div>
                    <div className="text-lg font-extrabold text-slate-900 font-mono mt-1 tabular-nums">
                      {previewResult.col2Total !== undefined
                        ? previewResult.col2Total.toLocaleString(undefined, { maximumFractionDigits: 2 })
                        : '0'}
                    </div>
                    <div className="text-[10px] text-slate-400 mt-0.5">
                      ∑ Total across {previewResult.col2Count?.toLocaleString() ?? 0} data rows
                    </div>
                  </div>
                </div>

                {/* Grand Result Banner */}
                <div className="p-3.5 bg-gradient-to-r from-emerald-600 via-teal-600 to-blue-600 rounded-lg text-white shadow-xs flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <div className="text-[11px] uppercase tracking-wider font-semibold text-emerald-100">
                      Grand Aggregate Calculated Metric
                    </div>
                    <div className="text-2xl font-black font-mono tracking-tight text-white mt-0.5">
                      {previewResult.scalarResult !== null && previewResult.scalarResult !== undefined
                        ? (fn === 'pct' ? `${previewResult.scalarResult.toFixed(2)}%` : previewResult.scalarResult.toLocaleString(undefined, { maximumFractionDigits: 4 }))
                        : 'null'}
                    </div>
                  </div>
                  <div className="text-right text-xs text-emerald-100 max-w-xs">
                    {scalarPlacement === 'single' ? (
                      <span>Single cell answer. When saved, <strong>only 1 cell (Row 1)</strong> in target column <code>"{outputCol || formulaName}"</code> will receive this calculated metric.</span>
                    ) : (
                      <span>Broadcast across table. When saved, all <strong>{(previewResult.tableRowCount ?? previewResult.rowCount).toLocaleString()}</strong> rows in target column <code>"{outputCol || formulaName}"</code> will receive this calculated metric.</span>
                    )}
                  </div>
                </div>

                {/* Placement Options and Preview */}
                <div className="bg-white/95 p-3 rounded-lg border border-blue-200 shadow-2xs space-y-2.5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="text-xs font-bold text-slate-800">
                      Placement Option for Single Answer:
                    </span>
                    <div className="inline-flex rounded-lg border border-slate-200 bg-slate-100 p-0.5 text-xs font-semibold">
                      <button
                        type="button"
                        onClick={() => setScalarPlacement('single')}
                        className={cx(
                          'px-3 py-1 rounded-md transition-all cursor-pointer flex items-center gap-1.5',
                          scalarPlacement === 'single'
                            ? 'bg-white text-blue-700 shadow-2xs font-bold'
                            : 'text-slate-600 hover:text-slate-900'
                        )}
                      >
                        <span>🔘 Single Cell (Row 1 Only)</span>
                        <span className="text-[10px] bg-blue-50 text-blue-700 px-1.5 py-0.2 rounded border border-blue-100 font-bold">1 Cell</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => setScalarPlacement('broadcast')}
                        className={cx(
                          'px-3 py-1 rounded-md transition-all cursor-pointer flex items-center gap-1.5',
                          scalarPlacement === 'broadcast'
                            ? 'bg-white text-emerald-700 shadow-2xs font-bold'
                            : 'text-slate-600 hover:text-slate-900'
                        )}
                      >
                        <span>Populate All Rows (Broadcast)</span>
                        <span className="text-[10px] bg-emerald-50 text-emerald-700 px-1.5 py-0.2 rounded border border-emerald-100 font-bold">
                          {(previewResult.tableRowCount ?? previewResult.rowCount).toLocaleString()} Rows
                        </span>
                      </button>
                    </div>
                  </div>

                  {scalarPlacement === 'single' ? (
                    <div className="flex items-center gap-2.5 p-2.5 rounded-md bg-blue-50/70 border border-blue-200/80 text-xs">
                      <span className="font-semibold text-blue-900">1 Cell Output Preview:</span>
                      <span className="px-3 py-1 rounded-md bg-white text-blue-900 font-mono font-bold border border-blue-300 shadow-2xs text-sm">
                        Row 1: {previewResult.scalarResult !== null && previewResult.scalarResult !== undefined ? String(previewResult.scalarResult) : 'null'}
                      </span>
                      <span className="text-slate-500 text-[11px]">
                        (Row 1 has the answer; subsequent rows will remain blank/empty)
                      </span>
                    </div>
                  ) : (
                    <div className="flex flex-wrap items-center justify-between gap-2 text-xs p-2 rounded-md bg-slate-50 border border-slate-200">
                      <span className="text-slate-600 font-medium">Broadcast across all rows preview:</span>
                      <div className="flex flex-wrap gap-1.5 font-mono">
                        {[0, 1, 2, 3, 4, 5].map((i) => (
                          <span key={i} className="px-2 py-0.5 rounded bg-blue-50 text-blue-900 border border-blue-200 font-semibold text-[11px]">
                            R{i + 1}: {previewResult.scalarResult !== null && previewResult.scalarResult !== undefined ? String(previewResult.scalarResult) : 'null'}
                          </span>
                        ))}
                        <span className="text-slate-400 text-xs self-center">... ({(previewResult.tableRowCount ?? previewResult.rowCount).toLocaleString()} rows total)</span>
                      </div>
                    </div>
                  )}
                </div>
              </div>
            ) : (
              <div className="mt-3 p-3 bg-blue-50/60 rounded-lg border border-blue-200">
                <div className="text-xs font-bold text-blue-900 mb-2 flex items-center justify-between">
                  <span>Evaluation Sample (First 8 Rows):</span>
                  <span className="text-[11px] font-normal text-blue-700">Formula validated ({previewResult.rowCount} rows)</span>
                </div>
                <div className="flex flex-wrap gap-2">
                  {previewResult.values.slice(0, 8).map((val, idx) => (
                    <div key={idx} className="bg-white border border-blue-200 rounded px-2.5 py-1 text-xs font-mono text-slate-800 shadow-2xs">
                      <span className="text-slate-400 mr-1.5">R{idx + 1}:</span>
                      <span className="font-bold text-[#203650]">{val !== null ? String(val) : 'null'}</span>
                    </div>
                  ))}
                </div>
              </div>
            )
          )}
        </div>

        {/* Saved Custom Formulas List */}
        <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-xs space-y-4">
          <div className="flex items-center justify-between">
            <h3 className="font-bold text-sm text-[#203650] flex items-center gap-2">
              <FileCode className="h-4 w-4 text-blue-600" />
              <span>Saved Custom Formulas ({customFormulas.length})</span>
            </h3>
            <span className="text-xs text-slate-400">Exportable into a password-encrypted .tank file</span>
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
