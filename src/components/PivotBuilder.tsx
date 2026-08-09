import React, { useState, useMemo } from 'react';
import { Grid, Download, Calculator, SlidersHorizontal, RefreshCw } from 'lucide-react';
import { ParsedSheet } from '../types/debt';
import { formatCurrency, formatNumber } from '../utils/formatters';

interface PivotBuilderProps {
  masterSheet: ParsedSheet;
}

export const PivotBuilder: React.FC<PivotBuilderProps> = ({ masterSheet }) => {
  const headers = masterSheet.headers || [];
  
  // Default selections
  const [rowField, setRowField] = useState<string>('Banks / Institutions');
  const [colField, setColField] = useState<string>('Currecy for DM');
  const [valField, setValField] = useState<string>('Current O/s - Rs.');
  const [aggFunc, setAggFunc] = useState<'sum' | 'avg' | 'count' | 'max' | 'min'>('sum');

  // Initialize fields if exact names aren't present
  useMemo(() => {
    if (!headers.includes(rowField)) {
      const match = headers.find(h => h.includes('Bank') || h.includes('Company'));
      if (match) setRowField(match);
    }
    if (!headers.includes(colField)) {
      const match = headers.find(h => h.includes('Currecy') || h.includes('Currency') || h.includes('Type'));
      if (match) setColField(match);
    }
    if (!headers.includes(valField)) {
      const match = headers.find(h => h.includes('Current O/s') || h.includes('Sanctioned') || h.includes('Base O/s'));
      if (match) setValField(match);
    }
  }, [headers]);

  // Compute Pivot Table Matrix
  const pivotResult = useMemo(() => {
    const rows = masterSheet.rows || [];
    if (!rowField || !valField) return { rowValues: [], colValues: [], matrix: {}, colTotals: {}, rowTotals: {}, grandTotal: 0 };

    const rowValSet = new Set<string>();
    const colValSet = new Set<string>();

    const rawGroups: Record<string, Record<string, number[]>> = {};

    rows.forEach(r => {
      const rKey = String(r[rowField] || 'Unclassified').trim();
      const cKey = colField ? String(r[colField] || 'Total').trim() : 'Total';
      const numVal = Number(r[valField]) || 0;

      rowValSet.add(rKey);
      colValSet.add(cKey);

      if (!rawGroups[rKey]) rawGroups[rKey] = {};
      if (!rawGroups[rKey][cKey]) rawGroups[rKey][cKey] = [];
      rawGroups[rKey][cKey].push(numVal);
    });

    const rowValues = Array.from(rowValSet).sort();
    const colValues = Array.from(colValSet).sort();

    const aggregate = (nums: number[]) => {
      if (!nums || nums.length === 0) return 0;
      if (aggFunc === 'sum') return nums.reduce((a, b) => a + b, 0);
      if (aggFunc === 'avg') return nums.reduce((a, b) => a + b, 0) / nums.length;
      if (aggFunc === 'count') return nums.length;
      if (aggFunc === 'max') return Math.max(...nums);
      if (aggFunc === 'min') return Math.min(...nums);
      return 0;
    };

    const matrix: Record<string, Record<string, number>> = {};
    const rowTotals: Record<string, number> = {};
    const colTotals: Record<string, number> = {};
    let grandTotalArr: number[] = [];

    rowValues.forEach(rv => {
      matrix[rv] = {};
      let rNums: number[] = [];

      colValues.forEach(cv => {
        const nums = rawGroups[rv]?.[cv] || [];
        const aggVal = aggregate(nums);
        matrix[rv][cv] = aggVal;

        rNums.push(...nums);

        if (!colTotals[cv]) colTotals[cv] = 0;
      });

      rowTotals[rv] = aggregate(rNums);
      grandTotalArr.push(...rNums);
    });

    colValues.forEach(cv => {
      const cNums: number[] = [];
      rowValues.forEach(rv => {
        const nums = rawGroups[rv]?.[cv] || [];
        cNums.push(...nums);
      });
      colTotals[cv] = aggregate(cNums);
    });

    const grandTotal = aggregate(grandTotalArr);

    return {
      rowValues,
      colValues,
      matrix,
      rowTotals,
      colTotals,
      grandTotal
    };
  }, [masterSheet.rows, rowField, colField, valField, aggFunc]);

  const exportPivotCSV = () => {
    const { rowValues, colValues, matrix, rowTotals, colTotals, grandTotal } = pivotResult;
    
    let csv = `${rowField} \\ ${colField || 'Value'},${colValues.join(',')},Total\n`;

    rowValues.forEach(rv => {
      const line = [
        `"${rv}"`,
        ...colValues.map(cv => (matrix[rv]?.[cv] || 0).toFixed(2)),
        (rowTotals[rv] || 0).toFixed(2)
      ];
      csv += line.join(',') + '\n';
    });

    const totalLine = [
      '"Grand Total"',
      ...colValues.map(cv => (colTotals[cv] || 0).toFixed(2)),
      grandTotal.toFixed(2)
    ];
    csv += totalLine.join(',') + '\n';

    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `Pivot_${rowField}_by_${colField}.csv`;
    link.click();
  };

  return (
    <div className="space-y-6">

      {/* Control Panel Card */}
      <div className="bg-white rounded-xl p-5 border border-slate-200 shadow-soft">
        <div className="flex items-center justify-between mb-4 pb-3 border-b border-slate-100">
          <div className="flex items-center gap-2">
            <div className="p-2 bg-indigo-50 text-indigo-600 rounded-lg">
              <Calculator className="w-5 h-5" />
            </div>
            <div>
              <h2 className="text-base font-bold text-slate-900">Dynamic Pivot Table Generator</h2>
              <p className="text-xs text-slate-500">Cross-tabulate any dimension and metric from the Master sheet</p>
            </div>
          </div>

          <button
            onClick={exportPivotCSV}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-indigo-600 hover:bg-indigo-700 rounded-lg transition-all shadow-sm"
          >
            <Download className="w-3.5 h-3.5" />
            Export Pivot CSV
          </button>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-4 gap-4">
          
          {/* Row Field */}
          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1">Row Dimension</label>
            <select
              value={rowField}
              onChange={(e) => setRowField(e.target.value)}
              className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2 focus:bg-white focus:outline-none"
            >
              {headers.map(h => <option key={h} value={h}>{h}</option>)}
            </select>
          </div>

          {/* Column Field */}
          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1">Column Dimension</label>
            <select
              value={colField}
              onChange={(e) => setColField(e.target.value)}
              className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2 focus:bg-white focus:outline-none"
            >
              <option value="">(None - Single Column Summary)</option>
              {headers.map(h => <option key={h} value={h}>{h}</option>)}
            </select>
          </div>

          {/* Value Field */}
          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1">Value Field (Metric)</label>
            <select
              value={valField}
              onChange={(e) => setValField(e.target.value)}
              className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2 focus:bg-white focus:outline-none"
            >
              {headers.map(h => <option key={h} value={h}>{h}</option>)}
            </select>
          </div>

          {/* Aggregation Function */}
          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1">Aggregation Function</label>
            <select
              value={aggFunc}
              onChange={(e) => setAggFunc(e.target.value as any)}
              className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2 focus:bg-white focus:outline-none font-semibold text-indigo-700"
            >
              <option value="sum">SUM (Total)</option>
              <option value="avg">AVERAGE (Mean)</option>
              <option value="count">COUNT (Items)</option>
              <option value="max">MAX (Highest)</option>
              <option value="min">MIN (Lowest)</option>
            </select>
          </div>

        </div>
      </div>

      {/* Pivot Result Table */}
      <div className="bg-white rounded-xl p-5 border border-slate-200 shadow-soft">
        <div className="flex items-center justify-between mb-3">
          <h3 className="text-sm font-bold text-slate-900">
            Pivot Matrix: {rowField} vs {colField || 'Overall'} ({valField})
          </h3>
          <span className="badge badge-purple uppercase">
            Func: {aggFunc}
          </span>
        </div>

        <div className="table-container max-h-[500px] overflow-auto">
          <table className="table-modern">
            <thead>
              <tr>
                <th className="bg-slate-100 font-bold">{rowField}</th>
                {pivotResult.colValues.map(cv => (
                  <th key={cv} className="text-right bg-slate-100 font-semibold">{cv}</th>
                ))}
                <th className="text-right bg-indigo-50 text-indigo-900 font-bold">Total</th>
              </tr>
            </thead>
            <tbody>
              {pivotResult.rowValues.map(rv => (
                <tr key={rv} className="hover:bg-slate-50">
                  <td className="font-semibold text-slate-900">{rv}</td>
                  {pivotResult.colValues.map(cv => {
                    const val = pivotResult.matrix[rv]?.[cv] || 0;
                    return (
                      <td key={cv} className="font-mono text-right text-slate-700">
                        {val !== 0 ? (val > 10000 ? (val / 10000000).toFixed(2) + ' Cr' : val.toFixed(2)) : '0'}
                      </td>
                    );
                  })}
                  <td className="font-mono text-right font-bold text-indigo-900 bg-indigo-50/50">
                    {pivotResult.rowTotals[rv] !== 0 ? (pivotResult.rowTotals[rv] > 10000 ? (pivotResult.rowTotals[rv] / 10000000).toFixed(2) + ' Cr' : pivotResult.rowTotals[rv].toFixed(2)) : '0'}
                  </td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              <tr className="bg-indigo-100/70 font-bold text-slate-900 border-t-2 border-indigo-200">
                <td>Grand Total</td>
                {pivotResult.colValues.map(cv => (
                  <td key={cv} className="font-mono text-right text-indigo-950">
                    {pivotResult.colTotals[cv] > 10000 ? (pivotResult.colTotals[cv] / 10000000).toFixed(2) + ' Cr' : pivotResult.colTotals[cv].toFixed(2)}
                  </td>
                ))}
                <td className="font-mono text-right text-indigo-950 bg-indigo-200">
                  {pivotResult.grandTotal > 10000 ? (pivotResult.grandTotal / 10000000).toFixed(2) + ' Cr' : pivotResult.grandTotal.toFixed(2)}
                </td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>

    </div>
  );
};
