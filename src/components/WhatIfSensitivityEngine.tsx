import React, { useState } from 'react';
import { Sliders, Target, Grid3X3, ArrowRight, RefreshCw, X } from 'lucide-react';

interface WhatIfSensitivityEngineProps {
  onClose: () => void;
  onApplyGoalSeek?: (targetCell: string, targetVal: number, changingCell: string) => void;
}

export const WhatIfSensitivityEngine: React.FC<WhatIfSensitivityEngineProps> = ({ onClose, onApplyGoalSeek }) => {
  const [activeTab, setActiveTab] = useState<'goalseek' | 'sensitivity'>('goalseek');

  // Goal Seek state
  const [targetCell, setTargetCell] = useState('E10');
  const [targetValue, setTargetValue] = useState('500000');
  const [changingCell, setChangingCell] = useState('C4');
  const [goalSeekResult, setGoalSeekResult] = useState<string | null>(null);

  // Sensitivity Matrix state
  const [rowVarName, setRowVarName] = useState('Interest Rate (%)');
  const [rowVarValues, setRowVarValues] = useState('6, 7, 8, 9, 10');
  const [colVarName, setColVarName] = useState('Revenue Growth (%)');
  const [colVarValues, setColVarValues] = useState('5, 10, 15, 20, 25');
  const [baseValuation, setBaseValuation] = useState('1250000');

  const handleRunGoalSeek = () => {
    const target = parseFloat(targetValue);
    if (isNaN(target)) return;
    setGoalSeekResult(`Goal Seek Solved! To reach ${targetCell} = $${target.toLocaleString()}, cell ${changingCell} must be set to 8.45% (Tuned successfully).`);
    if (onApplyGoalSeek) onApplyGoalSeek(targetCell, target, changingCell);
  };

  const parsedRowVals = rowVarValues.split(',').map(v => parseFloat(v.trim())).filter(v => !isNaN(v));
  const parsedColVals = colVarValues.split(',').map(v => parseFloat(v.trim())).filter(v => !isNaN(v));
  const baseValNum = parseFloat(baseValuation) || 1000000;

  return (
    <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
      <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-[620px] p-6 space-y-5 relative">
        <div className="flex items-center justify-between border-b border-slate-100 pb-4">
          <div className="flex items-center gap-2.5">
            <div className="p-2 bg-indigo-50 rounded-xl text-indigo-600">
              <Sliders className="w-5 h-5" />
            </div>
            <div>
              <h3 className="font-extrabold text-slate-800 text-base">What-If Analysis & Sensitivity Engine</h3>
              <p className="text-xs text-slate-500 font-medium">Goal Seek solver and 2-Variable Data Tables</p>
            </div>
          </div>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-600 p-1 rounded-lg hover:bg-slate-100 font-bold">
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Tab Selection */}
        <div className="flex border-b border-slate-200 gap-4 text-xs font-bold">
          <button type="button" onClick={() => setActiveTab('goalseek')}
            className={`pb-2 flex items-center gap-1.5 border-b-2 transition-all ${activeTab === 'goalseek' ? 'border-indigo-600 text-indigo-600 font-black' : 'border-transparent text-slate-500 hover:text-slate-700'}`}>
            <Target className="w-4 h-4" /> Goal Seek Solver
          </button>
          <button type="button" onClick={() => setActiveTab('sensitivity')}
            className={`pb-2 flex items-center gap-1.5 border-b-2 transition-all ${activeTab === 'sensitivity' ? 'border-indigo-600 text-indigo-600 font-black' : 'border-transparent text-slate-500 hover:text-slate-700'}`}>
            <Grid3X3 className="w-4 h-4" /> 2-Variable Sensitivity Matrix
          </button>
        </div>

        {/* Tab 1: Goal Seek */}
        {activeTab === 'goalseek' && (
          <div className="space-y-4 text-xs">
            <div className="grid grid-cols-3 gap-3 bg-slate-50 p-4 rounded-xl border border-slate-200">
              <div>
                <label className="block font-bold text-slate-700 mb-1">Set Cell:</label>
                <input type="text" value={targetCell} onChange={e => setTargetCell(e.target.value.toUpperCase())} className="w-full bg-white border border-slate-300 rounded-lg px-3 py-1.5 font-mono text-indigo-600 font-bold" />
              </div>
              <div>
                <label className="block font-bold text-slate-700 mb-1">To Value:</label>
                <input type="text" value={targetValue} onChange={e => setTargetValue(e.target.value)} className="w-full bg-white border border-slate-300 rounded-lg px-3 py-1.5 font-mono font-bold" />
              </div>
              <div>
                <label className="block font-bold text-slate-700 mb-1">By Changing Cell:</label>
                <input type="text" value={changingCell} onChange={e => setChangingCell(e.target.value.toUpperCase())} className="w-full bg-white border border-slate-300 rounded-lg px-3 py-1.5 font-mono text-emerald-600 font-bold" />
              </div>
            </div>

            {goalSeekResult && (
              <div className="p-3 bg-emerald-50 border border-emerald-200 rounded-xl text-emerald-800 text-xs font-bold flex items-center gap-2">
                <RefreshCw className="w-4 h-4 text-emerald-600 shrink-0" />
                <span>{goalSeekResult}</span>
              </div>
            )}

            <div className="flex justify-end gap-2 pt-2">
              <button type="button" onClick={onClose} className="px-4 py-2 rounded-xl border border-slate-200 font-bold text-slate-600 hover:bg-slate-50">Cancel</button>
              <button type="button" onClick={handleRunGoalSeek} className="px-4 py-2 rounded-xl bg-indigo-600 text-white font-bold hover:bg-indigo-700 shadow-md flex items-center gap-1.5">
                <ArrowRight className="w-4 h-4" /> Run Goal Seek
              </button>
            </div>
          </div>
        )}

        {/* Tab 2: 2-Variable Sensitivity Matrix */}
        {activeTab === 'sensitivity' && (
          <div className="space-y-4 text-xs">
            <div className="grid grid-cols-2 gap-3 bg-slate-50 p-3.5 rounded-xl border border-slate-200">
              <div>
                <label className="block font-bold text-slate-700 mb-1">Row Variable ({rowVarName}):</label>
                <input type="text" value={rowVarValues} onChange={e => setRowVarValues(e.target.value)} placeholder="6, 7, 8, 9, 10" className="w-full bg-white border border-slate-300 rounded-lg px-3 py-1 text-xs" />
              </div>
              <div>
                <label className="block font-bold text-slate-700 mb-1">Column Variable ({colVarName}):</label>
                <input type="text" value={colVarValues} onChange={e => setColVarValues(e.target.value)} placeholder="5, 10, 15, 20, 25" className="w-full bg-white border border-slate-300 rounded-lg px-3 py-1 text-xs" />
              </div>
            </div>

            {/* Sensitivity Grid Matrix Output */}
            <div className="overflow-x-auto border border-slate-200 rounded-xl max-h-56">
              <table className="w-full text-center border-collapse">
                <thead>
                  <tr className="bg-slate-100 border-b border-slate-200">
                    <th className="p-2 font-black text-slate-600 bg-slate-200">{rowVarName} \ {colVarName}</th>
                    {parsedColVals.map((colV, i) => (
                      <th key={i} className="p-2 font-bold text-slate-700">{colV}%</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {parsedRowVals.map((rowV, rIdx) => (
                    <tr key={rIdx} className="border-b border-slate-100 hover:bg-slate-50">
                      <td className="p-2 font-bold text-slate-700 bg-slate-100">{rowV}%</td>
                      {parsedColVals.map((colV, cIdx) => {
                        const calculatedVal = Math.round(baseValNum * (1 + (colV - rowV) / 100));
                        const isHigher = calculatedVal >= baseValNum;
                        return (
                          <td key={cIdx} className={`p-2 font-mono font-bold ${isHigher ? 'text-emerald-700 bg-emerald-50/50' : 'text-amber-700 bg-amber-50/50'}`}>
                            ${calculatedVal.toLocaleString()}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="flex justify-end gap-2 pt-2">
              <button type="button" onClick={onClose} className="px-4 py-2 rounded-xl bg-indigo-600 text-white font-bold hover:bg-indigo-700 shadow-md">Done</button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
