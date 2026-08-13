import React, { useMemo, useState } from 'react';
import { Database, TrendingUp, DollarSign, Calculator, HelpCircle, ArrowUpRight, ArrowDownRight, Layers, Table, Info } from 'lucide-react';
import { Bar, Line, Doughnut } from 'react-chartjs-2';
import {
  Chart as ChartJS,
  CategoryScale,
  LinearScale,
  PointElement,
  LineElement,
  BarElement,
  ArcElement,
  Title as ChartTitle,
  Tooltip,
  Legend,
  Filler
} from 'chart.js';

// Robust numeric parser. Handles Indian-comma-grouped strings ("7,66,70,235"),
// currency symbols, %, whitespace, and (parentheses) negatives. Does NOT guess
// or rescale magnitude — a column's values mean whatever the user says they mean.
const parseNumericValue = (val: any): number => {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (val === null || val === undefined) return 0;
  let s = String(val).trim();
  if (s === '') return 0;
  let negative = false;
  if (/^\(.*\)$/.test(s)) {
    negative = true;
    s = s.slice(1, -1);
  }
  s = s.replace(/[₹$,%\s]/g, '');
  const num = Number(s);
  if (isNaN(num)) return 0;
  return negative ? -num : num;
};

// Converts a "rate" cell to a percentage number, given an explicit (user-chosen)
// format — no silent magnitude-guessing.
const toRatePercent = (val: any, format: 'percent' | 'decimal'): number => {
  const num = parseNumericValue(val);
  return format === 'decimal' ? num * 100 : num;
};

interface WacdAnalyticsProps {
  allCleanedTables: Record<string, any>;
  slicerValues: Record<string, string>;
  activeSlicers: string[];
  onCreateCalculatedColumn?: (tableId: string, colName: string, colA: string, op: string, operandType: 'column' | 'constant', colB: string, constB: number) => void;
}

export const WacdAnalytics: React.FC<WacdAnalyticsProps> = ({
  allCleanedTables,
  slicerValues,
  activeSlicers,
  onCreateCalculatedColumn
}) => {
  const tableIds = Object.keys(allCleanedTables);
  const [selectedTableId, setSelectedTableId] = useState(tableIds[0] || '');

  // Calculated Column Builder State
  const [calcColName, setCalcColName] = useState('');
  const [calcColA, setCalcColA] = useState('');
  const [calcColOp, setCalcColOp] = useState<'*' | '/' | '+' | '-'>('*');
  const [calcColOperandType, setCalcColOperandType] = useState<'column' | 'constant'>('column');
  const [calcColB, setCalcColB] = useState('');
  const [calcColConstB, setCalcColConstB] = useState<string>('');

  const activeTable = allCleanedTables[selectedTableId];

  // User-selected columns for WACD
  const [selectedRateCol, setSelectedRateCol] = useState('');
  const [selectedOutstandingCol, setSelectedOutstandingCol] = useState('');

  // How to combine the two selected columns into a WACD %.
  // 'sumRatio'    -> Σ(numerator column) / Σ(denominator column) × 100
  //                  This is what Excel's [[#Totals]] ratio does, and is the
  //                  right mode when the "rate" column is actually an already
  //                  weighted amount in rupees (e.g. "Current WAI").
  // 'weightedRate' -> Σ(rate × weight) / Σ(weight)
  //                  Use this only when the selected rate column truly holds a
  //                  per-row interest rate (e.g. 8.5) that needs to be
  //                  multiplied by the outstanding amount to weight it.
  const [calcMode, setCalcMode] = useState<'sumRatio' | 'weightedRate'>('sumRatio');
  // Only relevant in 'weightedRate' mode: is the rate column stored as a
  // percent (8.5) or a decimal (0.085)?
  const [rateFormat, setRateFormat] = useState<'percent' | 'decimal'>('percent');

  // Auto-resolve when list changes
  React.useEffect(() => {
    if (tableIds.length > 0 && !tableIds.includes(selectedTableId)) {
      setSelectedTableId(tableIds[0]);
    }
  }, [tableIds, selectedTableId]);

  const tblMeasures = useMemo(() => {
    if (!activeTable) return [];
    return Object.keys(activeTable.schema).filter(h => activeTable.schema[h].classification === 'Measure');
  }, [activeTable]);

  React.useEffect(() => {
    if (tblMeasures.length > 0) {
      setCalcColA(tblMeasures[0]);
      setCalcColB(tblMeasures[0]);
    }
  }, [tblMeasures]);

  // User will select rate and outstanding columns via UI dropdowns


  const bankCol = useMemo(() => {
    if (!activeTable) return '';
    const cols = activeTable.headers;
    const match = cols.find((c: string) => {
      const lower = c.toLowerCase();
      return lower.includes('bank') || lower.includes('lender') || lower.includes('company') || lower.includes('name of');
    });
    return match || cols[0] || '';
  }, [activeTable]);

  const facilityTypeCol = useMemo(() => {
    if (!activeTable) return '';
    const cols = activeTable.headers;
    const match = cols.find((c: string) => {
      const lower = c.toLowerCase();
      return lower.includes('facility type') || lower.includes('facility_type') || lower.includes('type');
    });
    return match || '';
  }, [activeTable]);

  const tableNameCol = useMemo(() => {
    if (!activeTable) return '';
    const cols = activeTable.headers;
    const match = cols.find((c: string) => {
      const lower = c.toLowerCase();
      return lower.includes('table name') || lower.includes('table_name') || lower.includes('sheet');
    });
    return match || '';
  }, [activeTable]);

  const monthCol = useMemo(() => {
    if (!activeTable) return '';
    const cols = activeTable.headers;
    const match = cols.find((c: string) => {
      const lower = c.toLowerCase();
      return lower.includes('month') || lower.includes('date') || lower.includes('period');
    });
    return match || '';
  }, [activeTable]);

  // Compute filtered dataset
  const processedData = useMemo(() => {
    if (!activeTable || !selectedRateCol || !selectedOutstandingCol) {
      return {
        rows: [],
        weightedAverageRate: 0,
        simpleAverageRate: 0,
        totalOutstanding: 0,
        totalInterestContribution: 0,
        bankBreakdown: [],
        monthlyComparison: [],
        rateDecomposition: []
      };
    }

    // Apply basic cost of debt filters
    // - Facility Type2 = "Fund Based"
    // - Table Name != "Upfront Fees"
    // Use user-selected columns for calculations
    let filteredRows = activeTable.rows.filter((r: any) => {
      // facility type filter
      if (facilityTypeCol) {
        const val = String(r[facilityTypeCol] || '').trim().toLowerCase();
        if (val && !val.includes('fund based') && !val.includes('fund-based')) {
          return false;
        }
      }
      // Table Name != "Upfront Fees"
      if (tableNameCol) {
        const tblName = String(r[tableNameCol] || '').trim().toLowerCase();
        if (tblName.includes('upfront') || tblName.includes('fees') || tblName.includes('fee')) {
          return false;
        }
      }

      // Apply dynamic global slicer choices
      for (const compositeKey of activeSlicers) {
        const parts = compositeKey.split('::');
        const sTableId = parts[0];
        const sColName = parts[1] || compositeKey;
        if (sTableId === selectedTableId) {
          const sVal = slicerValues[compositeKey];
          if (sVal && String(r[sColName] || '').trim() !== sVal) {
            return false;
          }
        }
      }

      return true;
    });

    // 1. Calculations
    let totalOutstanding = 0;
    let rateWeightSum = 0;     // Σ(numerator) in sumRatio mode, or Σ(rate×weight) in weightedRate mode
    let rateSum = 0;           // for the per-row "simple average" comparison
    let validRateCount = 0;

    const banks: Record<string, { outstanding: number; weightedRateContribution: number; rawRates: number[] }> = {};
    const months: Record<string, { outstanding: number; rateWeightSum: number }> = {};

    filteredRows.forEach((r: any) => {
      const outstanding = parseNumericValue(r[selectedOutstandingCol]);
      totalOutstanding += outstanding;

      // "rowContribution" is what gets summed for the numerator (matches Excel's
      // Totals-row division in sumRatio mode). "rowRateForSimpleAvg" is only used
      // for the informational simple-average comparison below.
      let rowContribution: number;
      let rowRateForSimpleAvg: number;

      if (calcMode === 'sumRatio') {
        const numeratorVal = parseNumericValue(r[selectedRateCol]);
        rowContribution = numeratorVal;
        rowRateForSimpleAvg = outstanding !== 0 ? (numeratorVal / outstanding) * 100 : 0;
      } else {
        const ratePct = toRatePercent(r[selectedRateCol], rateFormat);
        rowContribution = ratePct * outstanding;
        rowRateForSimpleAvg = ratePct;
      }

      rateWeightSum += rowContribution;
      if (rowRateForSimpleAvg !== 0) {
        rateSum += rowRateForSimpleAvg;
        validRateCount++;
      }

      // Bank-wise
      const bankVal = String(r[bankCol] || 'Unspecified Bank').trim();
      if (!banks[bankVal]) {
        banks[bankVal] = { outstanding: 0, weightedRateContribution: 0, rawRates: [] };
      }
      banks[bankVal].outstanding += outstanding;
      banks[bankVal].weightedRateContribution += rowContribution;
      if (rowRateForSimpleAvg !== 0) {
        banks[bankVal].rawRates.push(rowRateForSimpleAvg);
      }

      // Monthly
      if (monthCol) {
        const monthVal = String(r[monthCol] || 'Unknown Month').trim();
        if (!months[monthVal]) {
          months[monthVal] = { outstanding: 0, rateWeightSum: 0 };
        }
        months[monthVal].outstanding += outstanding;
        months[monthVal].rateWeightSum += rowContribution;
      }
    });

    // sumRatio:    WACD = Σ(numerator) / Σ(denominator) × 100   — matches Excel's [[#Totals]] ratio
    // weightedRate: WACD = Σ(rate × weight) / Σ(weight)
    const weightedAverageRate = totalOutstanding > 0
      ? (calcMode === 'sumRatio' ? (rateWeightSum / totalOutstanding) * 100 : rateWeightSum / totalOutstanding)
      : 0;
    const simpleAverageRate = validRateCount > 0 ? (rateSum / validRateCount) : 0;
    // Rupee interest contribution: in sumRatio mode the numerator column already
    // *is* the rupee interest amount. In weightedRate mode, rateWeightSum is in
    // percent-rupee units (rate% × rupees), so divide by 100 to get rupees.
    const totalInterestContribution = calcMode === 'sumRatio' ? rateWeightSum : rateWeightSum / 100;

    const rateScale = calcMode === 'sumRatio' ? 100 : 1;

    // Form Bank Breakdown Array
    const bankBreakdown = Object.entries(banks).map(([bank, data]) => {
      const avgRawRate = data.rawRates.length > 0 ? (data.rawRates.reduce((a, b) => a + b, 0) / data.rawRates.length) : 0;
      const wAvgRate = data.outstanding !== 0 ? (data.weightedRateContribution / data.outstanding) * rateScale : 0;
      const contributionPercent = totalOutstanding > 0 ? (data.outstanding / totalOutstanding) * 100 : 0;
      const interestRupees = calcMode === 'sumRatio' ? data.weightedRateContribution : data.weightedRateContribution / 100;
      return {
        bank,
        outstanding: data.outstanding,
        rawRatesCount: data.rawRates.length,
        simpleAvgRate: avgRawRate,
        weightedAvgRate: wAvgRate,
        weightedInterestContribution: interestRupees,
        contributionPercent
      };
    }).sort((a, b) => b.outstanding - a.outstanding);

    // Form Monthly Comparison Array
    const monthlyComparison = Object.entries(months).map(([month, data]) => {
      const wAvg = data.outstanding !== 0 ? (data.rateWeightSum / data.outstanding) * rateScale : 0;
      return {
        month,
        outstanding: data.outstanding,
        wAvgRate: wAvg
      };
    }).sort((a, b) => a.month.localeCompare(b.month));

    // Rate Decomposition (Contribution of each lender to overall cost of debt rate)
    const rateDecomposition = bankBreakdown.map(b => ({
      name: b.bank,
      share: totalInterestContribution !== 0 ? (b.weightedInterestContribution / totalInterestContribution) * 100 : 0,
      weightedInterestContribution: b.weightedInterestContribution
    }));

    return {
      rows: filteredRows,
      weightedAverageRate,
      simpleAverageRate,
      totalOutstanding,
      totalInterestContribution,
      bankBreakdown,
      monthlyComparison,
      rateDecomposition
    };
  }, [activeTable, selectedRateCol, selectedOutstandingCol, calcMode, rateFormat, bankCol, facilityTypeCol, tableNameCol, monthCol, activeSlicers, slicerValues, selectedTableId]);

  const formatCurrency = (val: number) => {
    if (val >= 1e7) {
      return `₹${(val / 1e7).toFixed(2)} Cr`;
    }
    return `₹${val.toLocaleString(undefined, { maximumFractionDigits: 2 })}`;
  };

  const formatPercent = (val: number) => {
    return `${val.toFixed(2)}%`;
  };

  // Safe chart data rendering checks
  const hasMonthlyData = processedData.monthlyComparison.length > 0;
  const hasDecompData = processedData.rateDecomposition.length > 0;

  return (
    <div className="space-y-6">

      {/* Title Header */}
      <div className="bg-white border border-slate-200 rounded-2xl p-6 shadow-sm flex flex-wrap items-center justify-between gap-4">
        <div className="space-y-1">
          <div className="flex items-center gap-2">
            <TrendingUp className="w-5 h-5 text-blue-600 animate-pulse" />
            <h2 className="text-base font-black text-slate-800 tracking-tight">Weighted Average Cost of Debt (WACD)</h2>
          </div>
          <p className="text-xs text-slate-500 font-medium">
            Analyze borrow-rate exposure weighted by outstanding balances rather than simple mathematical averages.
          </p>
        </div>

        <div className="flex items-center gap-2 text-xs">
          <label className="font-bold text-slate-500 uppercase tracking-wider">Source table:</label>
          <select
            value={selectedTableId}
            onChange={(e) => setSelectedTableId(e.target.value)}
            className="bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-blue-500 font-semibold"
          >
            {tableIds.map(id => <option key={id} value={id}>{id}</option>)}
          </select>
        </div>
      </div>
      {/* Calculation mode + column selectors for WACD */}
      <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4 mb-4">
        <div className="space-y-1.5">
          <label className="text-[10px] font-black text-slate-500 uppercase tracking-wider">Calculation Mode</label>
          <div className="flex flex-wrap gap-2">
            <button
              type="button"
              onClick={() => setCalcMode('sumRatio')}
              className={`px-3 py-2 rounded-lg text-xs font-bold border transition-all ${calcMode === 'sumRatio' ? 'bg-blue-600 text-white border-blue-600 shadow-sm' : 'bg-slate-50 border-slate-200 text-slate-600 hover:bg-slate-100'}`}
            >
              Σ(Numerator) ÷ Σ(Denominator) × 100 — matches Excel Totals
            </button>
            <button
              type="button"
              onClick={() => setCalcMode('weightedRate')}
              className={`px-3 py-2 rounded-lg text-xs font-bold border transition-all ${calcMode === 'weightedRate' ? 'bg-blue-600 text-white border-blue-600 shadow-sm' : 'bg-slate-50 border-slate-200 text-slate-600 hover:bg-slate-100'}`}
            >
              Σ(Rate × Weight) ÷ Σ(Weight)
            </button>
          </div>
          <p className="text-[11px] text-slate-500">
            {calcMode === 'sumRatio'
              ? 'Use this when your "rate" column already holds a rupee amount per row (e.g. a pre-computed weighted interest column). This is the mode that reproduces =Total[Numerator]/Total[Denominator]*100 from Excel.'
              : 'Use this only when your "rate" column holds a genuine per-row percentage rate that needs to be multiplied by the weight column.'}
          </p>
        </div>

        <div className="flex flex-wrap gap-4 items-end">
          <div className="flex items-center space-x-2">
            <label className="text-sm font-medium text-slate-700">
              {calcMode === 'sumRatio' ? 'Numerator Column (e.g. WAI):' : 'Rate Column:'}
            </label>
            <select
              value={selectedRateCol}
              onChange={e => setSelectedRateCol(e.target.value)}
              className="bg-slate-50 border border-slate-200 rounded px-2 py-1 text-sm focus:outline-none"
            >
              <option value="">Select column...</option>
              {activeTable.headers.map(col => (
                <option key={col} value={col}>{col}</option>
              ))}
            </select>
          </div>
          <div className="flex items-center space-x-2">
            <label className="text-sm font-medium text-slate-700">
              {calcMode === 'sumRatio' ? 'Denominator Column (e.g. O/s):' : 'Weight / Outstanding Column:'}
            </label>
            <select
              value={selectedOutstandingCol}
              onChange={e => setSelectedOutstandingCol(e.target.value)}
              className="bg-slate-50 border border-slate-200 rounded px-2 py-1 text-sm focus:outline-none"
            >
              <option value="">Select column...</option>
              {activeTable.headers.map(col => (
                <option key={col} value={col}>{col}</option>
              ))}
            </select>
          </div>
          {calcMode === 'weightedRate' && (
            <div className="flex items-center space-x-2">
              <label className="text-sm font-medium text-slate-700">Rate is stored as:</label>
              <select
                value={rateFormat}
                onChange={e => setRateFormat(e.target.value as 'percent' | 'decimal')}
                className="bg-slate-50 border border-slate-200 rounded px-2 py-1 text-sm focus:outline-none"
              >
                <option value="percent">Percent (8.5 = 8.5%)</option>
                <option value="decimal">Decimal (0.085 = 8.5%)</option>
              </select>
            </div>
          )}
        </div>
      </div>
      {/* Dynamic Derived Column Creator */}
      {activeTable && (
        <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4">
          <div className="flex items-center gap-2 border-b border-slate-100 pb-3">
            <Calculator className="w-4.5 h-4.5 text-blue-600 animate-pulse" />
            <h3 className="text-xs font-black text-slate-800 uppercase tracking-wider">Create Calculated Column (For Custom WACD/KPI Metrics)</h3>
          </div>

          <form
            onSubmit={(e) => {
              e.preventDefault();
              if (onCreateCalculatedColumn && calcColName.trim()) {
                onCreateCalculatedColumn(
                  selectedTableId,
                  calcColName,
                  calcColA,
                  calcColOp,
                  calcColOperandType,
                  calcColB,
                  Number(calcColConstB) || 0
                );
                setCalcColName('');
                setCalcColConstB('');
              }
            }}
            className="grid grid-cols-1 md:grid-cols-6 gap-3 items-end text-xs"
          >
            {/* Column Name */}
            <div className="space-y-1 md:col-span-1">
              <label className="font-bold text-slate-500 text-[10px]">New Column Name</label>
              <input
                type="text"
                placeholder="e.g. Weighted_Exposure"
                value={calcColName}
                onChange={e => setCalcColName(e.target.value)}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500 font-semibold"
                required
              />
            </div>

            {/* Column A */}
            <div className="space-y-1 md:col-span-1">
              <label className="font-bold text-slate-500 text-[10px]">Column A</label>
              <select
                value={calcColA}
                onChange={e => setCalcColA(e.target.value)}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none"
              >
                {tblMeasures.map(m => <option key={m} value={m}>{m}</option>)}
              </select>
            </div>

            {/* Operator */}
            <div className="space-y-1 md:col-span-1">
              <label className="font-bold text-slate-500 text-[10px] block text-center">Operation</label>
              <div className="flex justify-center gap-1">
                {(['*', '/', '+', '-'] as const).map(op => (
                  <button
                    key={op}
                    type="button"
                    onClick={() => setCalcColOp(op)}
                    className={`w-8 h-8 rounded-lg font-black transition-all ${calcColOp === op ? 'bg-blue-600 text-white shadow-sm' : 'bg-slate-50 border border-slate-200 text-slate-600 hover:bg-slate-100'
                      }`}
                  >
                    {op === '*' ? '×' : op === '/' ? '÷' : op}
                  </button>
                ))}
              </div>
            </div>

            {/* Operand B Type */}
            <div className="space-y-1 md:col-span-1">
              <label className="font-bold text-slate-500 text-[10px]">Operate With</label>
              <select
                value={calcColOperandType}
                onChange={e => setCalcColOperandType(e.target.value as any)}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none font-semibold"
              >
                <option value="column">Another Column</option>
                <option value="constant">Constant Value</option>
              </select>
            </div>

            {/* Column B or Constant Value */}
            <div className="space-y-1 md:col-span-1">
              {calcColOperandType === 'column' ? (
                <>
                  <label className="font-bold text-slate-500 text-[10px]">Column B</label>
                  <select
                    value={calcColB}
                    onChange={e => setCalcColB(e.target.value)}
                    className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none"
                  >
                    {tblMeasures.map(m => <option key={m} value={m}>{m}</option>)}
                  </select>
                </>
              ) : (
                <>
                  <label className="font-bold text-slate-500 text-[10px]">Constant Value</label>
                  <input
                    type="number"
                    step="any"
                    placeholder="e.g. 0.01"
                    value={calcColConstB}
                    onChange={e => setCalcColConstB(e.target.value)}
                    className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none font-semibold"
                    required
                  />
                </>
              )}
            </div>

            {/* Create Button */}
            <div className="md:col-span-1">
              <button
                type="submit"
                className="w-full py-2 bg-blue-600 text-white font-extrabold rounded-lg hover:bg-blue-700 transition-all flex items-center justify-center gap-1.5 shadow"
              >
                Create Column
              </button>
            </div>
          </form>
        </div>
      )}

      {!activeTable ? (
        <div className="bg-white rounded-2xl p-8 border border-slate-200 text-center text-slate-400 italic text-xs">
          No clean tables uploaded yet. Go to Data Ingestion to get started.
        </div>
      ) : (
        <>
          {/* Default constraints alert */}
          <div className="bg-blue-50/60 border border-blue-100 rounded-xl p-3.5 flex items-start gap-2.5">
            <Info className="w-4.5 h-4.5 text-blue-600 shrink-0 mt-0.5" />
            <div className="text-[11px] text-slate-600 space-y-1">
              <span className="font-bold text-blue-800 block">Applied borrowing constraints:</span>
              <p>
                This board automatically restricts inputs to **Facility Type = Fund Based** and excludes **Upfront Fees** to reflect actual borrow cost. Dynamic dashboard slicers are fully respected.
              </p>
            </div>
          </div>

          {/* KPI Summary Cards */}
          <div className="grid grid-cols-1 md:grid-cols-3 gap-6">

            {/* Card 1: WACD Rate */}
            <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-3 relative overflow-hidden">
              <div className="flex items-center justify-between">
                <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Weighted Cost of Debt</span>
                <div className="p-2 bg-blue-50 text-blue-600 rounded-lg">
                  <TrendingUp className="w-4 h-4" />
                </div>
              </div>
              <div className="space-y-1">
                <h3 className="text-3xl font-black text-slate-800 tracking-tight">
                  {formatPercent(processedData.weightedAverageRate)}
                </h3>
                <p className="text-[10px] text-slate-400 font-semibold">
                  Effective cost of funding across active exposures
                </p>
              </div>
              <div className="absolute right-0 bottom-0 opacity-10 pointer-events-none">
                <TrendingUp className="w-32 h-32 text-blue-600" />
              </div>
            </div>

            {/* Card 2: Total Exposure */}
            <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-3 relative overflow-hidden">
              <div className="flex items-center justify-between">
                <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Total Weight Base</span>
                <div className="p-2 bg-emerald-50 text-emerald-600 rounded-lg">
                  <DollarSign className="w-4 h-4" />
                </div>
              </div>
              <div className="space-y-1">
                <h3 className="text-3xl font-black text-slate-800 tracking-tight">
                  {formatCurrency(processedData.totalOutstanding)}
                </h3>
                <p className="text-[10px] text-slate-400 font-semibold">
                  Total Fund-Based Outstanding Principal
                </p>
              </div>
              <div className="absolute right-0 bottom-0 opacity-10 pointer-events-none">
                <DollarSign className="w-32 h-32 text-emerald-600" />
              </div>
            </div>

            {/* Card 3: Weighted Interest Contribution */}
            <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-3 relative overflow-hidden">
              <div className="flex items-center justify-between">
                <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Est Annual Interest Charge</span>
                <div className="p-2 bg-purple-50 text-purple-600 rounded-lg">
                  <Calculator className="w-4 h-4" />
                </div>
              </div>
              <div className="space-y-1">
                <h3 className="text-3xl font-black text-slate-800 tracking-tight">
                  {formatCurrency(processedData.totalInterestContribution)}
                </h3>
                <p className="text-[10px] text-slate-400 font-semibold">
                  Outstanding Principal × Borrow Rate
                </p>
              </div>
              <div className="absolute right-0 bottom-0 opacity-10 pointer-events-none">
                <Calculator className="w-32 h-32 text-purple-600" />
              </div>
            </div>
          </div>

          {/* Simple vs Weighted explanation */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">

            <div className="bg-white border border-slate-200 rounded-2xl p-6 shadow-sm space-y-4">
              <div className="flex items-center gap-2 border-b border-slate-100 pb-3">
                <HelpCircle className="w-4.5 h-4.5 text-blue-600" />
                <h3 className="text-xs font-black text-slate-800 uppercase tracking-wider">Simple Average vs Weighted Average</h3>
              </div>

              <div className="text-xs text-slate-600 space-y-3 leading-relaxed">
                <p>
                  A <strong>Simple Average</strong> sums the nominal interest rates and divides by the count of facilities, ignoring how much money is borrowed at each rate. This is misleading for management.
                </p>
                <p>
                  A <strong>Weighted Average</strong> maps interest rates to the outstanding debt balances. It answers: <em>"What is the actual rate we are paying on every Rupee currently outstanding?"</em>
                </p>

                {/* Comparative example */}
                <div className="bg-slate-50 border border-slate-100 rounded-xl p-4 space-y-2">
                  <span className="font-black text-slate-700 block uppercase tracking-wider text-[10px]">Comparative Example:</span>
                  <div className="grid grid-cols-3 gap-2 text-[10px] border-b border-slate-200 pb-1.5 font-bold text-slate-500">
                    <span>Lender</span>
                    <span>Outstanding</span>
                    <span>Rate</span>
                  </div>
                  <div className="space-y-1 text-[11px]">
                    <div className="grid grid-cols-3 gap-2"><span>Bank A</span><span>₹100 Cr</span><span>8.00%</span></div>
                    <div className="grid grid-cols-3 gap-2"><span>Bank B</span><span>₹50 Cr</span><span>10.00%</span></div>
                    <div className="grid grid-cols-3 gap-2"><span>Bank C</span><span>₹25 Cr</span><span>12.00%</span></div>
                  </div>
                  <div className="pt-2 border-t border-slate-200 grid grid-cols-2 gap-4 text-[10px] font-black uppercase text-slate-700">
                    <div>Simple Avg: <span className="text-rose-600">10.00%</span></div>
                    <div>Weighted Avg: <span className="text-emerald-600">9.14%</span></div>
                  </div>
                </div>

                <div className="pt-2 flex items-center justify-between text-xs border-t border-slate-100">
                  <span className="font-bold text-slate-500">Current Dataset Simple Average:</span>
                  <span className="font-black text-rose-600 text-sm">{formatPercent(processedData.simpleAverageRate)}</span>
                </div>
                <div className="flex items-center justify-between text-xs">
                  <span className="font-bold text-slate-500">Current Dataset Weighted Average:</span>
                  <span className="font-black text-emerald-600 text-sm">{formatPercent(processedData.weightedAverageRate)}</span>
                </div>
              </div>
            </div>

            {/* Rate Decomposition Chart */}
            <div className="bg-white border border-slate-200 rounded-2xl p-6 shadow-sm space-y-4">
              <div className="flex items-center gap-2 border-b border-slate-100 pb-3">
                <Layers className="w-4.5 h-4.5 text-purple-600" />
                <h3 className="text-xs font-black text-slate-800 uppercase tracking-wider">Lender Cost Contribution</h3>
              </div>

              <div className="h-64 flex items-center justify-center">
                {hasDecompData ? (
                  <Doughnut
                    data={{
                      labels: processedData.rateDecomposition.map(d => d.name),
                      datasets: [{
                        data: processedData.rateDecomposition.map(d => d.share),
                        backgroundColor: [
                          'rgba(59, 130, 246, 0.8)',
                          'rgba(16, 185, 129, 0.8)',
                          'rgba(139, 92, 246, 0.8)',
                          'rgba(245, 158, 11, 0.8)',
                          'rgba(239, 68, 68, 0.8)',
                          'rgba(75, 85, 99, 0.8)'
                        ],
                        borderWidth: 1
                      }]
                    }}
                    options={{
                      responsive: true,
                      maintainAspectRatio: false,
                      plugins: {
                        legend: {
                          position: 'right' as const,
                          labels: { font: { size: 9 }, boxWidth: 12 }
                        }
                      }
                    }}
                  />
                ) : (
                  <span className="text-slate-400 italic">No breakdown available</span>
                )}
              </div>
            </div>
          </div>

          {/* Monthly Comparison Line Chart */}
          {hasMonthlyData && (
            <div className="bg-white border border-slate-200 rounded-2xl p-6 shadow-sm space-y-4">
              <div className="flex items-center justify-between border-b border-slate-100 pb-3">
                <div className="flex items-center gap-2">
                  <TrendingUp className="w-4.5 h-4.5 text-blue-600" />
                  <h3 className="text-xs font-black text-slate-800 uppercase tracking-wider">Monthly WACD Trend</h3>
                </div>
              </div>

              <div className="h-64">
                <Line
                  data={{
                    labels: processedData.monthlyComparison.map(m => m.month),
                    datasets: [{
                      label: 'Weighted Average Rate (%)',
                      data: processedData.monthlyComparison.map(m => m.wAvgRate),
                      borderColor: 'rgba(59, 130, 246, 1)',
                      backgroundColor: 'rgba(59, 130, 246, 0.1)',
                      borderWidth: 2,
                      pointBackgroundColor: 'rgba(59, 130, 246, 1)',
                      fill: true,
                      tension: 0.3
                    }]
                  }}
                  options={{
                    responsive: true,
                    maintainAspectRatio: false,
                    scales: {
                      y: {
                        ticks: { font: { size: 9 } },
                        title: { display: true, text: 'Percentage (%)', font: { size: 9 } }
                      },
                      x: { ticks: { font: { size: 9 } } }
                    }
                  }}
                />
              </div>
            </div>
          )}

          {/* Detailed Data Section */}
          <div className="bg-white border border-slate-200 rounded-2xl p-6 shadow-sm space-y-4">
            <div className="flex items-center gap-2 border-b border-slate-100 pb-3">
              <Table className="w-4.5 h-4.5 text-slate-700" />
              <h3 className="text-xs font-black text-slate-800 uppercase tracking-wider">Bank-Wise Cost of Debt Breakdown</h3>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-xs text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-[10px] font-black uppercase text-slate-500 tracking-wider">
                    <th className="py-2.5 px-4">Lender / Bank</th>
                    <th className="py-2.5 px-4 text-right">Outstanding Exposure</th>
                    <th className="py-2.5 px-4 text-right">Nominal Rate (Simple Avg)</th>
                    <th className="py-2.5 px-4 text-right">Weighted Rate</th>
                    <th className="py-2.5 px-4 text-right">Weighted Interest Contribution</th>
                    <th className="py-2.5 px-4 text-right">Share of Total Weight</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 font-semibold text-slate-700">
                  {processedData.bankBreakdown.map((row, idx) => (
                    <tr key={idx} className="hover:bg-slate-50/60 transition-colors">
                      <td className="py-3 px-4 text-slate-800 font-bold">{row.bank}</td>
                      <td className="py-3 px-4 text-right">{formatCurrency(row.outstanding)}</td>
                      <td className="py-3 px-4 text-right text-slate-500">{formatPercent(row.simpleAvgRate)}</td>
                      <td className="py-3 px-4 text-right text-blue-600 font-black">{formatPercent(row.weightedAvgRate)}</td>
                      <td className="py-3 px-4 text-right">{formatCurrency(row.weightedInterestContribution)}</td>
                      <td className="py-3 px-4 text-right text-slate-500">{row.contributionPercent.toFixed(1)}%</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}
    </div>
  );
};
