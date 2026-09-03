import React from 'react';
import { GitBranch, Layers, FileSpreadsheet, ArrowRight, X } from 'lucide-react';

interface WorkbookDependencyGraphProps {
  onClose: () => void;
  tables: any[];
}

export const WorkbookDependencyGraph: React.FC<WorkbookDependencyGraphProps> = ({ onClose, tables }) => {
  return (
    <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
      <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-[720px] p-6 space-y-5 relative">
        <div className="flex items-center justify-between border-b border-slate-100 pb-4">
          <div className="flex items-center gap-2.5">
            <div className="p-2 bg-purple-50 rounded-xl text-purple-600">
              <GitBranch className="w-5 h-5" />
            </div>
            <div>
              <h3 className="font-extrabold text-slate-800 text-base">Workbook Dependency Graph & Data Lineage</h3>
              <p className="text-xs text-slate-500 font-medium">Interactive flow topology mapping formula connections across sheets</p>
            </div>
          </div>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-600 p-1 rounded-lg hover:bg-slate-100 font-bold">
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Visual Lineage Nodes */}
        <div className="bg-slate-900 p-6 rounded-2xl border border-slate-800 text-white space-y-6">
          <div className="flex items-center justify-between text-xs font-mono text-purple-400 font-bold uppercase tracking-wider">
            <span>External Inputs</span>
            <span>Calculation Chains</span>
            <span>Dashboard / Metrics</span>
          </div>

          <div className="flex items-center justify-between gap-4">
            {/* Stage 1 */}
            <div className="space-y-3 shrink-0">
              <div className="bg-slate-800 border border-slate-700 p-3 rounded-xl flex items-center gap-2 w-44">
                <FileSpreadsheet className="w-4 h-4 text-emerald-400" />
                <div>
                  <p className="text-xs font-bold text-slate-200">Raw Data Sheet</p>
                  <p className="text-[10px] text-slate-400 font-mono">1,420 rows</p>
                </div>
              </div>
              <div className="bg-slate-800 border border-slate-700 p-3 rounded-xl flex items-center gap-2 w-44">
                <Layers className="w-4 h-4 text-blue-400" />
                <div>
                  <p className="text-xs font-bold text-slate-200">Power Query ETL</p>
                  <p className="text-[10px] text-slate-400 font-mono">Cleaned & Merged</p>
                </div>
              </div>
            </div>

            <ArrowRight className="w-6 h-6 text-purple-500 shrink-0" />

            {/* Stage 2 */}
            <div className="space-y-3 shrink-0">
              <div className="bg-purple-950/80 border border-purple-700/60 p-3 rounded-xl flex items-center gap-2 w-48 shadow-lg">
                <GitBranch className="w-4 h-4 text-purple-300" />
                <div>
                  <p className="text-xs font-extrabold text-purple-200">DAX Data Model</p>
                  <p className="text-[10px] text-purple-300 font-mono">=SUM(Sales[Revenue])</p>
                </div>
              </div>
              <div className="bg-slate-800 border border-slate-700 p-3 rounded-xl flex items-center gap-2 w-48">
                <FileSpreadsheet className="w-4 h-4 text-amber-400" />
                <div>
                  <p className="text-xs font-bold text-slate-200">Financial Ratios</p>
                  <p className="text-[10px] text-slate-400 font-mono">EBITDA & Debt Ratio</p>
                </div>
              </div>
            </div>

            <ArrowRight className="w-6 h-6 text-purple-500 shrink-0" />

            {/* Stage 3 */}
            <div className="shrink-0">
              <div className="bg-gradient-to-br from-indigo-900 to-purple-900 border border-indigo-500 p-4 rounded-xl flex items-center gap-3 w-48 shadow-xl">
                <div className="w-3 h-3 rounded-full bg-emerald-400 animate-pulse" />
                <div>
                  <p className="text-xs font-black text-white">Executive BI Dashboard</p>
                  <p className="text-[10px] text-indigo-200 font-mono">KPI Cards & Charts</p>
                </div>
              </div>
            </div>
          </div>
        </div>

        <div className="flex justify-between items-center text-xs text-slate-500 font-medium">
          <span>Active Tables Registered: <b>{tables?.length || 1}</b></span>
          <button type="button" onClick={onClose} className="px-4 py-2 rounded-xl bg-purple-600 text-white font-bold hover:bg-purple-700 shadow-md">Close Graph</button>
        </div>
      </div>
    </div>
  );
};
