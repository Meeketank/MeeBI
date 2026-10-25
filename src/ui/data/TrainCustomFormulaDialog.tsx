import { useState, useMemo } from 'react';
import { Sparkles, HardDrive, Globe, Laptop, Trash2, ArrowRight } from 'lucide-react';
import { Modal, Btn, TextInput } from '../common';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { isDesktop } from '../../desktop';
import {
  getTrainedFormulas,
  saveTrainedFormula,
  deleteTrainedFormula,
  getStorageConfig,
  type TrainedFormula
} from '../../io/persist';

export function TrainCustomFormulaDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const names = wb.names ?? [];
  const engine = useStore(s => s.engine);

  const [formulaName, setFormulaName] = useState('');
  const [paramsInput, setParamsInput] = useState('');
  const [expression, setExpression] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [savedFormulas, setSavedFormulas] = useState<TrainedFormula[]>(() => getTrainedFormulas());

  const desktopApp = isDesktop();
  const storageCfg = getStorageConfig();

  // Clean and parse parameters
  const parsedParams = useMemo(() => {
    return paramsInput
      .split(/[,;\s]+/)
      .map(p => p.trim().toUpperCase())
      .filter(p => p.length > 0 && /^[A-Z_][A-Z0-9_]*$/.test(p));
  }, [paramsInput]);

  // Clean formula name
  const cleanName = formulaName.trim().toUpperCase().replace(/[^A-Z0-9_]/g, '');

  // Preview call string
  const usageCall = useMemo(() => {
    const fn = cleanName || 'CUSTOM_NAME';
    const args = parsedParams.length > 0 ? parsedParams.join(', ') : 'param1, param2';
    return `=${fn}(${args})`;
  }, [cleanName, parsedParams]);

  // Construct LAMBDA body
  const lambdaRef = useMemo(() => {
    const cleanExpr = expression.trim().replace(/^=/, '');
    if (!cleanExpr) return '';
    if (parsedParams.length === 0) return `LAMBDA(${cleanExpr})`;
    return `LAMBDA(${parsedParams.join(', ')}, ${cleanExpr})`;
  }, [parsedParams, expression]);

  const handleSave = () => {
    setError(null);
    if (!cleanName) {
      setError('Please provide a valid formula name (e.g. MY_ROI).');
      return;
    }
    if (!/^[A-Z_][A-Z0-9_]*$/.test(cleanName)) {
      setError('Formula name must start with a letter or underscore and contain only letters, numbers, and underscores.');
      return;
    }
    if (!expression.trim()) {
      setError('Please provide a mathematical formula expression.');
      return;
    }

    try {
      // Test formula parsing
      engine.evaluateFormula(`=${lambdaRef}`, wb.sheets[0]?.id || 's1');
    } catch (err) {
      // Syntax check
      console.warn('Formula validation check:', err);
    }

    // 1. Save to persistent local storage
    const newTf: TrainedFormula = {
      name: cleanName,
      params: parsedParams,
      expr: expression.trim(),
      lambdaRef,
      createdAt: Date.now(),
    };
    const updated = saveTrainedFormula(newTf);
    setSavedFormulas(updated);

    // 2. Register into current workbook defined names
    const existing = names.filter(n => n.name.toUpperCase() !== cleanName);
    existing.push({
      name: cleanName,
      ref: lambdaRef,
      comment: `Trained Custom Formula: ${usageCall}`,
    });
    useStore.getState().setNames(existing);
    useStore.getState().toast(`Formula ${cleanName} trained and saved to local system storage!`, 'success');
    onClose();
  };

  const handleDelete = (name: string) => {
    const updated = deleteTrainedFormula(name);
    setSavedFormulas(updated);
    // Also remove from current workbook
    const filtered = names.filter(n => n.name.toUpperCase() !== name.toUpperCase());
    useStore.getState().setNames(filtered);
    useStore.getState().toast(`Removed custom formula ${name}`, 'info');
  };

  return (
    <Modal
      title={
        <div className="flex items-center gap-2 text-base font-bold text-slate-900">
          <Sparkles className="h-5 w-5 text-indigo-600" />
          <span>Train / Create Custom Excel Formula</span>
        </div>
      }
      onClose={onClose}
      width={600}
      footer={
        <div className="flex items-center justify-between w-full">
          <button
            type="button"
            onClick={() => useUi.getState().open('maintenance')}
            className="text-xs text-indigo-600 hover:text-indigo-800 flex items-center gap-1 font-medium"
          >
            <HardDrive className="h-3.5 w-3.5" />
            <span>Manage Storage Location & Data</span>
          </button>
          <div className="flex items-center gap-2">
            <Btn onClick={onClose} variant="ghost" className="text-slate-600">
              Cancel
            </Btn>
            <Btn
              variant="primary"
              onClick={handleSave}
              className="bg-[#583be8] hover:bg-[#4a2ed4] text-white font-semibold px-5 py-2 shadow-sm"
            >
              Save & Train Formula
            </Btn>
          </div>
        </div>
      }
    >
      <div className="space-y-4 text-xs">
        {/* Formula Name */}
        <div>
          <label className="block text-xs font-semibold text-slate-800 mb-1.5">
            Formula Name (e.g. MY_ROI):
          </label>
          <TextInput
            value={formulaName}
            onChange={e => setFormulaName(e.target.value)}
            placeholder="e.g. MY_ROI"
            className="w-full text-xs font-mono font-medium h-9 bg-slate-50/50 border-slate-300 focus:bg-white"
          />
        </div>

        {/* Parameters */}
        <div>
          <label className="block text-xs font-semibold text-slate-800 mb-1.5">
            Parameters (comma-separated, e.g. REVENUE, COST):
          </label>
          <TextInput
            value={paramsInput}
            onChange={e => setParamsInput(e.target.value)}
            placeholder="e.g. REVENUE, COST"
            className="w-full text-xs font-mono font-medium h-9 bg-slate-50/50 border-slate-300 focus:bg-white"
          />
        </div>

        {/* Mathematical Expression */}
        <div>
          <label className="block text-xs font-semibold text-slate-800 mb-1.5">
            Mathematical Formula Expression:
          </label>
          <TextInput
            value={expression}
            onChange={e => setExpression(e.target.value)}
            placeholder="e.g. (REVENUE - COST) / COST"
            className="w-full text-xs font-mono font-medium h-9 bg-slate-50/50 border-slate-300 focus:bg-white"
          />
        </div>

        {error && (
          <div className="p-2.5 rounded bg-red-50 border border-red-200 text-red-600 text-xs">
            {error}
          </div>
        )}

        {/* Usage Preview Box */}
        <div className="rounded-xl border border-indigo-200 bg-indigo-50/40 p-4">
          <div className="text-xs font-bold text-slate-700 mb-1.5">Usage Preview:</div>
          <div className="font-mono text-sm font-bold text-indigo-700 tracking-wide mb-2">
            {usageCall}
          </div>
          <p className="text-[11px] text-slate-600 leading-relaxed">
            Trained custom formulas are saved to local system storage and available everywhere in the spreadsheet.
          </p>

          {/* Local Storage Indicator & Option */}
          <div className="mt-3 pt-3 border-t border-indigo-100 flex items-center justify-between text-[11px] text-slate-500">
            <div className="flex items-center gap-1.5">
              {desktopApp ? (
                <Laptop className="h-3.5 w-3.5 text-indigo-600" />
              ) : (
                <Globe className="h-3.5 w-3.5 text-indigo-600" />
              )}
              <span>
                Storage:{' '}
                <strong className="text-slate-700">
                  {desktopApp
                    ? storageCfg.mode === 'portable-exe'
                      ? 'Local App Portable Directory (Next to MeeBI.exe)'
                      : 'Windows Local AppData (%LOCALAPPDATA%\\MeeBI)'
                    : 'Browser IndexedDB (Local System Device Storage)'}
                </strong>
              </span>
            </div>
            <button
              type="button"
              onClick={() => useUi.getState().open('maintenance')}
              className="text-indigo-600 hover:underline font-medium inline-flex items-center gap-0.5"
            >
              Configure
              <ArrowRight className="h-3 w-3" />
            </button>
          </div>
        </div>

        {/* Existing Trained Formulas */}
        {savedFormulas.length > 0 && (
          <div className="mt-4 pt-3 border-t border-slate-200">
            <div className="text-xs font-bold text-slate-700 mb-2">
              Existing Trained Formulas ({savedFormulas.length}):
            </div>
            <div className="max-h-36 overflow-y-auto space-y-1.5 pr-1">
              {savedFormulas.map(tf => (
                <div
                  key={tf.name}
                  className="flex items-center justify-between p-2 rounded-lg bg-slate-50 border border-slate-200 text-xs"
                >
                  <div className="flex items-center gap-2">
                    <span className="font-mono font-bold text-indigo-700">{tf.name}</span>
                    <span className="text-[11px] text-slate-500 font-mono">
                      ({tf.params.join(', ') || 'no params'}) &rarr; {tf.expr}
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={() => handleDelete(tf.name)}
                    className="p-1 text-slate-400 hover:text-red-600 rounded"
                    title={`Delete ${tf.name}`}
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
    </Modal>
  );
}
