import React, { useMemo, useState, useEffect } from 'react';
import { 
  IndianRupee, 
  DollarSign, 
  Landmark, 
  Percent, 
  Filter, 
  RotateCcw,
  Sparkles,
  ArrowUp,
  ArrowDown,
  Trash2,
  Plus,
  BarChart2,
  PieChart as PieIcon,
  LayoutGrid
} from 'lucide-react';
import { 
  Chart as ChartJS, 
  CategoryScale, 
  LinearScale, 
  BarElement, 
  Title, 
  Tooltip, 
  Legend, 
  ArcElement,
  PointElement,
  LineElement
} from 'chart.js';
import { Bar, Doughnut, Line, Pie } from 'react-chartjs-2';
import { ParsedSheet } from '../types/debt';
import { MetricCard } from './MetricCard';
import { formatCurrency, formatPercent } from '../utils/formatters';
import { newExpression, newId, WaterfallStepDef } from '../utils/metricEngine';

const buildDefaultSteps = (
  outCurrentCol: string,
  drawalsCol: string,
  repaymentsCol: string,
  forexCol: string
): WaterfallStepDef[] => [
  { id: newId(), label: 'Opening Balance', kind: 'total', expression: newExpression(outCurrentCol) },
  { id: newId(), label: 'Drawals',         kind: 'delta', expression: newExpression(drawalsCol) },
  { id: newId(), label: 'Repayments',      kind: 'delta', expression: newExpression(repaymentsCol) },
  { id: newId(), label: 'Fx Movement',     kind: 'delta', expression: newExpression(forexCol) },
  { id: newId(), label: 'Closing Balance', kind: 'total', expression: newExpression(outCurrentCol) }
];

ChartJS.register(
  CategoryScale,
  LinearScale,
  BarElement,
  Title,
  Tooltip,
  Legend,
  ArcElement,
  PointElement,
  LineElement
);

// Standard Hierarchies for drill-down mapping
const HIERARCHIES: Record<string, string[]> = {
  'broad category': ['Broad Category', 'Banks / Institutions', 'Facility Type', 'Instrument', 'Facility'],
  'banks / institutions': ['Broad Category', 'Banks / Institutions', 'Facility Type', 'Instrument', 'Facility'],
  'facility type': ['Broad Category', 'Banks / Institutions', 'Facility Type', 'Instrument', 'Facility'],
  'instrument': ['Broad Category', 'Banks / Institutions', 'Facility Type', 'Instrument', 'Facility'],
  'facility': ['Broad Category', 'Banks / Institutions', 'Facility Type', 'Instrument', 'Facility'],
  
  'company type': ['Company Type', 'Name of Company', 'Subsidiaries', 'Banks / Institutions'],
  'name of company': ['Company Type', 'Name of Company', 'Subsidiaries', 'Banks / Institutions'],
  'subsidiaries': ['Company Type', 'Name of Company', 'Subsidiaries', 'Banks / Institutions'],
  
  'security': ['Security', 'Ty. Security'],
  'ty. security': ['Security', 'Ty. Security'],
  
  'reset': ['Reset', 'Interest terms', 'ROI_Current'],
  'interest terms': ['Reset', 'Interest terms', 'ROI_Current']
};

interface CustomChart {
  id: string;
  title: string;
  type: 'bar' | 'bullet' | 'line' | 'area' | 'pie' | 'doughnut' | 'treemap' | 'scatter' | 'histogram' | 'heatmap' | 'sankey' | 'funnel';
  groupByCol: string;
  metricCol: string;
  aggFunc: 'sum' | 'avg' | 'count';
}

interface StatefulDrillDownCardProps {
  chartId: string;
  title: string;
  type: 'bar' | 'bullet' | 'line' | 'area' | 'pie' | 'doughnut' | 'treemap' | 'scatter' | 'histogram' | 'heatmap' | 'sankey' | 'funnel';
  initialGroupBy: string;
  metricCol: string;
  aggFunc: 'sum' | 'avg' | 'count';
  rows: Record<string, any>[];
  headers: string[];
  isRepaymentProfile?: boolean;
  repaymentSheet?: ParsedSheet;
  onDelete?: () => void;
  onGlobalFilterChange?: (col: string, val: string) => void;
  globalCrossFilterEnabled?: boolean;
}

// Helper: Scale large raw rates safely
const scaleInterestRate = (val: any): number => {
  const num = Number(val);
  if (isNaN(num)) return 0;
  if (num > 1000) return num / 10000000; // e.g. 58453444 -> 5.8453%
  if (num > 1) return num; // e.g. 5.8 -> 5.8%
  return num * 100; // e.g. 0.058 -> 5.8%
};

// ----------------------------------------------------
// TREASURY SMART INSIGHTS COMPONENT
// ----------------------------------------------------
interface TreasurySmartInsightsProps {
  rows: Record<string, any>[];
  headers: string[];
  kpi: any;
  repaymentSheet?: ParsedSheet;
}

export const TreasurySmartInsights: React.FC<TreasurySmartInsightsProps> = ({
  rows,
  headers,
  kpi,
  repaymentSheet
}) => {
  const insights = useMemo(() => {
    const list: string[] = [];

    // Insight 1: Gross Debt & MoM change
    const gross = kpi.grossCurrent;
    const mom = kpi.grossPrev > 0 ? (((kpi.grossCurrent - kpi.grossPrev) / kpi.grossPrev) * 100) : 0;
    list.push(`Total Portfolio Outstanding stands at **₹${gross.toFixed(2)} Cr**, exhibiting a **${mom >= 0 ? '+' : ''}${mom.toFixed(1)}%** change over the previous month.`);

    // Insight 2: WAIR Rate exposure
    if (kpi.hasWAIR) {
      list.push(`Weighted Average Interest Rate (WAIR) is **${(kpi.wairCurrent * 100).toFixed(2)}%** (YTD base: **${(kpi.wairYtd * 100).toFixed(2)}%**).`);
    }

    // Insight 3: Fixed vs Floating share
    const resetCol = headers.find(h => h.toLowerCase().includes('reset')) || '';
    if (resetCol) {
      let fixed = 0, total = 0;
      const outCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('currentos') && h.toLowerCase().includes('rs')) || '';
      rows.forEach(r => {
        const amt = Number(r[outCol]) || 0;
        total += amt;
        if (String(r[resetCol]).toLowerCase().includes('fixed')) {
          fixed += amt;
        }
      });
      if (total > 0) {
        const pct = (fixed / total) * 100;
        list.push(`**${pct.toFixed(1)}%** of facilities are structured as **Fixed Interest Rate** debt, mitigating rate shift volatility.`);
      }
    }

    // Insight 4: Top Lender bank concentration
    const bankCol = headers.find(h => {
      const clean = h.toLowerCase().replace(/[^a-z0-9]/g, '');
      return clean.includes('bank') || clean.includes('institution') || clean.includes('lender');
    }) || '';
    if (bankCol) {
      const sums: Record<string, number> = {};
      const outCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('currentos') && h.toLowerCase().includes('rs')) || '';
      rows.forEach(r => {
        const bank = String(r[bankCol] || 'Other').trim();
        const amt = Number(r[outCol]) || 0;
        sums[bank] = (sums[bank] || 0) + amt;
      });
      const topBank = Object.entries(sums).sort((a, b) => b[1] - a[1])[0];
      if (topBank && kpi.grossCurrent > 0) {
        const pct = (topBank[1] / (kpi.grossCurrent * 10000000)) * 100;
        list.push(`Lender concentration is led by **${topBank[0]}** holding **₹${(topBank[1]/10000000).toFixed(2)} Cr** (**${pct.toFixed(1)}%** of outstanding portfolio).`);
      }
    }

    // Insight 5: Repayments profile peak
    if (repaymentSheet) {
      const rRows = repaymentSheet.rows || [];
      const monthCols = repaymentSheet.headers.filter(h => /[A-Za-z]{3}-\d{2}/.test(h));
      let maxMonth = '', maxVal = 0;
      monthCols.forEach(col => {
        let sum = 0;
        rRows.forEach(r => { sum += Number(r[col]) || 0; });
        if (sum > maxVal) {
          maxVal = sum;
          maxMonth = col;
        }
      });
      if (maxMonth) {
        list.push(`Peak repayment maturity occurs in **${maxMonth}** with an upcoming obligation chunk of **₹${(maxVal/10000000).toFixed(2)} Cr**.`);
      }
    }

    return list;
  }, [rows, headers, kpi, repaymentSheet]);

  return (
    <div className="bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white rounded-2xl p-5 shadow-xl border border-slate-700/60 space-y-3 flex flex-col justify-between h-[230px]">
      <div className="space-y-2">
        <h3 className="text-xs font-black text-indigo-400 uppercase tracking-widest flex items-center gap-2">
          <Sparkles className="w-4 h-4 text-indigo-400 animate-pulse" />
          <span>Treasury Smart Insights (AI Analyst)</span>
        </h3>
        <div className="overflow-y-auto max-h-[150px] pr-1 space-y-2 text-xs text-slate-200">
          {insights.map((insight, idx) => {
            const formatted = insight.split('**').map((part, i) => i % 2 === 1 ? `<strong class="text-indigo-300 font-extrabold">${part}</strong>` : part).join('');
            return (
              <div key={idx} className="flex gap-2 items-start leading-relaxed">
                <span className="text-indigo-400 font-extrabold">•</span>
                <span dangerouslySetInnerHTML={{ __html: formatted }} />
              </div>
            );
          })}
        </div>
      </div>
      <div className="text-[9px] text-slate-400 italic text-right border-t border-slate-800 pt-1">
        Generated dynamically from current sheet data.
      </div>
    </div>
  );
};

// ----------------------------------------------------
// STATEFUL DRILL-DOWN / DRILL-UP CHART WRAPPER CARD
// ----------------------------------------------------
export const StatefulDrillDownCard: React.FC<StatefulDrillDownCardProps> = ({
  chartId,
  title,
  type,
  initialGroupBy,
  metricCol,
  aggFunc,
  rows,
  headers,
  isRepaymentProfile = false,
  repaymentSheet,
  onDelete,
  onGlobalFilterChange,
  globalCrossFilterEnabled = false
}) => {
  const [levelIdx, setLevelIdx] = useState(0);
  const [drillFilters, setDrillFilters] = useState<Record<string, string>>({});
  const [drillLabels, setDrillLabels] = useState<string[]>([]);

  // Reset drill level when input dataset updates (prevent stale filter states)
  useEffect(() => {
    setLevelIdx(0);
    setDrillFilters({});
    setDrillLabels([]);
  }, [rows, initialGroupBy]);

  // Find hierarchy list based on group column name
  const hierarchy = useMemo(() => {
    if (isRepaymentProfile) {
      return ['Fiscal Year', 'Quarter', 'Month', 'Lender Details'];
    }
    const lowG = initialGroupBy.toLowerCase();
    return HIERARCHIES[lowG] || null;
  }, [initialGroupBy, isRepaymentProfile]);

  const currentGroupBy = useMemo(() => {
    if (hierarchy && levelIdx < hierarchy.length) {
      return hierarchy[levelIdx];
    }
    return initialGroupBy;
  }, [hierarchy, levelIdx, initialGroupBy]);

  const handleDrillDown = (label: string) => {
    // If global cross-filtering is active, apply the filter globally!
    if (globalCrossFilterEnabled && onGlobalFilterChange) {
      onGlobalFilterChange(currentGroupBy, label);
    }

    if (!hierarchy || levelIdx >= hierarchy.length - 1) return;
    
    const activeKey = hierarchy[levelIdx];
    setDrillFilters(prev => ({ ...prev, [activeKey]: label }));
    setDrillLabels(prev => [...prev, label]);
    setLevelIdx(prev => prev + 1);
  };

  const handleDrillUp = () => {
    if (levelIdx === 0) return;
    
    const prevKey = hierarchy ? hierarchy[levelIdx - 1] : '';
    setDrillFilters(prev => {
      const updated = { ...prev };
      delete updated[prevKey];
      return updated;
    });
    setDrillLabels(prev => prev.slice(0, -1));
    setLevelIdx(prev => prev - 1);
  };

  const getFiscalYearForMonth = (monthStr: string): string => {
    const parts = monthStr.split('-');
    if (parts.length !== 2) return 'Unknown';
    const monthIndex = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'].indexOf(parts[0].toLowerCase());
    const yr = parseInt(parts[1], 10) + 2000;
    return monthIndex >= 3 ? `FY${String(yr + 1).slice(-2)}` : `FY${String(yr).slice(-2)}`;
  };

  const getQuarterForMonth = (monthStr: string): string => {
    const parts = monthStr.split('-');
    const m = parts[0].toLowerCase();
    const idx = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'].indexOf(m);
    if (idx >= 3 && idx <= 5) return 'Q1';
    if (idx >= 6 && idx <= 8) return 'Q2';
    if (idx >= 9 && idx <= 11) return 'Q3';
    return 'Q4';
  };

  // Find standard defaults
  const defaultPlots = useMemo(() => {
    let bankCol = '';
    let currCol = '';
    let outCol = '';
    headers.forEach(h => {
      const clean = h.toLowerCase().replace(/[^a-z0-9]/g, '');
      if (clean.includes('bank') || clean.includes('institution') || clean.includes('lender')) {
        bankCol = h;
      } else if (clean.includes('currency') || clean.includes('dm')) {
        currCol = h;
      } else if ((clean.includes('currentos') || clean.includes('baseos')) && clean.includes('rs')) {
        outCol = h;
      }
    });
    return { bankCol, currCol, outCol };
  }, [headers]);

  // Dynamic breakdown tooltips for chart items
  const getTooltipBreakdown = (label: string) => {
    if (isRepaymentProfile && repaymentSheet) {
      const rRows = repaymentSheet.rows || [];
      const monthCols = repaymentSheet.headers.filter(h => /[A-Za-z]{3}-\d{2}/.test(h));

      if (levelIdx === 0) {
        const monthlySums: Record<string, number> = {};
        rRows.forEach(r => {
          monthCols.forEach(col => {
            if (getFiscalYearForMonth(col) === label) {
              monthlySums[col] = (monthlySums[col] || 0) + (Number(r[col]) || 0);
            }
          });
        });
        return Object.entries(monthlySums)
          .filter(([_, v]) => v > 0)
          .map(([m, v]) => `${m}: ₹${(v / 10000000).toFixed(3)} Cr`);
      }

      if (levelIdx === 1) {
        const targetFY = drillLabels[0];
        const targetQ = label.split(' ')[0];
        const monthlySums: Record<string, number> = {};
        rRows.forEach(r => {
          monthCols.forEach(col => {
            if (getFiscalYearForMonth(col) === targetFY && getQuarterForMonth(col) === targetQ) {
              monthlySums[col] = (monthlySums[col] || 0) + (Number(r[col]) || 0);
            }
          });
        });
        return Object.entries(monthlySums)
          .filter(([_, v]) => v > 0)
          .map(([m, v]) => `${m}: ₹${(v / 10000000).toFixed(3)} Cr`);
      }

      if (levelIdx === 2) {
        const list: string[] = [];
        rRows.forEach(r => {
          const bank = String(r['Banks / Institutions'] || r['Bank'] || 'Lender').trim();
          const val = Number(r[label]) || 0;
          if (val > 0) {
            list.push(`${bank}: ₹${(val / 10000000).toFixed(4)} Cr`);
          }
        });
        return list;
      }
    }

    const filtered = rows.filter(r => {
      return Object.entries(drillFilters).every(([key, val]) => {
        return String(r[key] || '').trim() === String(val).trim();
      });
    });

    const subFiltered = filtered.filter(r => String(r[currentGroupBy] || '').trim() === label.trim());
    const bankCol = defaultPlots.bankCol || headers[0];
    const outCol = metricCol;

    const list = subFiltered.map(r => {
      const name = String(r[bankCol] || r[headers[0]] || 'Item').trim();
      const val = Number(r[outCol]) || 0;
      const isCurrency = outCol.toLowerCase().includes('rs') || outCol.toLowerCase().includes('inr');
      return { name, val: isCurrency ? val / 10000000 : val, isCurrency };
    }).sort((a, b) => b.val - a.val);

    return list.slice(0, 15).map(c => `${c.name}: ${c.val.toFixed(2)}${c.isCurrency ? ' Cr' : ''}`);
  };

  const compiledData = useMemo(() => {
    const isCurrency = metricCol.toLowerCase().includes('rs') || metricCol.toLowerCase().includes('inr');

    // 1. REPAYMENT PROFILE CHRONOLOGICAL DRILL-DOWN
    if (isRepaymentProfile && repaymentSheet) {
      const rRows = repaymentSheet.rows || [];
      const monthCols = repaymentSheet.headers.filter(h => /[A-Za-z]{3}-\d{2}/.test(h));

      if (levelIdx === 0) {
        const fySums: Record<string, number> = {};
        rRows.forEach(r => {
          monthCols.forEach(col => {
            const val = Number(r[col]) || 0;
            const fy = getFiscalYearForMonth(col);
            fySums[fy] = (fySums[fy] || 0) + val;
          });
        });
        const labels = Object.keys(fySums).sort();
        const chartValues = labels.map(l => fySums[l] / 10000000); // in Cr
        return { labels, chartValues, isCurrency: true };
      }

      if (levelIdx === 1) {
        const targetFY = drillLabels[0];
        const qSums: Record<string, number> = { 'Q1': 0, 'Q2': 0, 'Q3': 0, 'Q4': 0 };
        rRows.forEach(r => {
          monthCols.forEach(col => {
            if (getFiscalYearForMonth(col) === targetFY) {
              const val = Number(r[col]) || 0;
              const q = getQuarterForMonth(col);
              qSums[q] = (qSums[q] || 0) + val;
            }
          });
        });
        const labels = ['Q1', 'Q2', 'Q3', 'Q4'].map(q => `${q} (${targetFY})`);
        const chartValues = ['Q1', 'Q2', 'Q3', 'Q4'].map(q => qSums[q] / 10000000);
        return { labels, chartValues, isCurrency: true };
      }

      if (levelIdx === 2) {
        const targetQStr = drillLabels[1];
        const targetFY = drillLabels[0];
        const targetQ = targetQStr.split(' ')[0];
        const mSums: Record<string, number> = {};
        monthCols.forEach(col => {
          if (getFiscalYearForMonth(col) === targetFY && getQuarterForMonth(col) === targetQ) {
            mSums[col] = 0;
            rRows.forEach(r => {
              mSums[col] += Number(r[col]) || 0;
            });
          }
        });
        const labels = Object.keys(mSums).sort();
        const chartValues = labels.map(l => mSums[l] / 10000000);
        return { labels, chartValues, isCurrency: true };
      }

      if (levelIdx === 3) {
        const targetMonth = drillLabels[2];
        const bankSums: Record<string, number> = {};
        rRows.forEach(r => {
          const bank = String(r['Banks / Institutions'] || r['Bank'] || 'Other Lenders').trim();
          const val = Number(r[targetMonth]) || 0;
          if (val > 0) {
            bankSums[bank] = (bankSums[bank] || 0) + val;
          }
        });
        const labels = Object.keys(bankSums).sort();
        const chartValues = labels.map(l => bankSums[l] / 10000000);
        return { labels, chartValues, isCurrency: true };
      }
    }

    // 2. STANDARD DRILL-DOWN FILTERS
    const filteredRows = rows.filter(r => {
      return Object.entries(drillFilters).every(([key, val]) => {
        return String(r[key] || '').trim() === String(val).trim();
      });
    });

    if (type === 'scatter') {
      const isXNum = typeof rows[0]?.[currentGroupBy] === 'number';
      const scatterPoints = filteredRows.map(r => {
        const rawX = r[currentGroupBy];
        const rawY = r[metricCol];
        return { 
          x: isXNum ? Number(rawX) || 0 : String(rawX || ''), 
          y: isCurrency ? (Number(rawY) || 0) / 10000000 : Number(rawY) || 0 
        };
      });
      return {
        labels: [],
        chartValues: [],
        data: {
          datasets: [{
            label: `${metricCol}${isCurrency ? ' (₹ Cr)' : ''} vs ${currentGroupBy}`,
            data: scatterPoints,
            backgroundColor: 'rgba(37, 99, 235, 0.85)',
            borderColor: '#1e40af',
            showLine: false,
            pointRadius: 6
          }]
        },
        isCurrency
      };
    }

    if (type === 'histogram') {
      const vals = filteredRows.map(r => Number(r[metricCol]) || 0);
      const min = Math.min(...vals) || 0;
      const max = Math.max(...vals) || 0;
      const range = max - min;
      const binWidth = range / 5 || 1;

      const bins = Array(5).fill(0).map((_, idx) => {
        const bStart = min + idx * binWidth;
        const bEnd = bStart + binWidth;
        const displayLabel = isCurrency
          ? `${(bStart / 10000000).toFixed(1)}-${(bEnd / 10000000).toFixed(1)} Cr`
          : `${bStart.toFixed(0)}-${bEnd.toFixed(0)}`;
        return { label: displayLabel, count: 0, start: bStart, end: bEnd };
      });

      vals.forEach(v => {
        for (let i = 0; i < 5; i++) {
          if (v >= bins[i].start && (i === 4 ? v <= bins[i].end : v < bins[i].end)) {
            bins[i].count++;
            break;
          }
        }
      });

      const labels = bins.map(b => b.label);
      return {
        labels,
        chartValues: bins.map(b => b.count),
        data: {
          labels,
          datasets: [{
            label: 'Frequency',
            data: bins.map(b => b.count),
            backgroundColor: 'rgba(37, 99, 235, 0.8)',
            borderColor: '#1d4ed8',
            borderWidth: 1,
            barPercentage: 1.0,
            categoryPercentage: 1.0
          }]
        },
        isCurrency: false
      };
    }

    const dataMap: Record<string, number[]> = {};
    filteredRows.forEach(r => {
      const labelVal = String(r[currentGroupBy] || 'Unclassified').trim();
      const val = Number(r[metricCol]) || 0;
      if (!dataMap[labelVal]) dataMap[labelVal] = [];
      dataMap[labelVal].push(val);
    });

    const labels = Object.keys(dataMap).sort();
    const rawValues = labels.map(label => {
      const nums = dataMap[label];
      if (aggFunc === 'sum') return nums.reduce((a, b) => a + b, 0);
      if (aggFunc === 'avg') return nums.reduce((a, b) => a + b, 0) / nums.length;
      return nums.length;
    });

    const chartValues = rawValues.map(v => isCurrency ? v / 10000000 : v);
    return { labels, chartValues, isCurrency };
  }, [rows, levelIdx, drillFilters, currentGroupBy, type, metricCol, aggFunc, isRepaymentProfile, repaymentSheet]);

  const chartJsData = useMemo(() => {
    const isArea = type === 'area';
    const isLine = type === 'line' || isArea;

    const backgroundColors = [
      'rgba(37, 99, 235, 0.8)',
      'rgba(16, 185, 129, 0.8)',
      'rgba(245, 158, 11, 0.8)',
      'rgba(139, 92, 246, 0.8)',
      'rgba(236, 72, 153, 0.8)',
      'rgba(6, 182, 212, 0.8)',
      'rgba(100, 116, 139, 0.8)'
    ];

    if (type === 'scatter' || type === 'histogram') {
      return compiledData.data;
    }

    return {
      labels: compiledData.labels,
      datasets: [
        {
          label: `${aggFunc.toUpperCase()} of ${metricCol}${compiledData.isCurrency ? ' (₹ Cr)' : ''}`,
          data: compiledData.chartValues,
          backgroundColor: isArea 
            ? 'rgba(37, 99, 235, 0.25)' 
            : (isLine ? 'rgba(37, 99, 235, 0.1)' : backgroundColors.slice(0, compiledData.labels.length)),
          borderColor: '#2563eb',
          borderWidth: 2,
          tension: 0.35,
          fill: isLine
        }
      ]
    };
  }, [compiledData, type, aggFunc, metricCol]);

  return (
    <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 flex flex-col justify-between h-[340px] relative shadow-sm">
      <div className="flex items-start justify-between pb-2 mb-2 border-b border-slate-200/60 shrink-0">
        <div className="space-y-0.5">
          <h4 className="text-xs font-bold text-slate-800 flex items-center gap-1.5">
            <span>{title}</span>
            {hierarchy && (
              <span className="text-[9px] bg-slate-200 text-slate-600 font-extrabold px-1.5 py-0.5 rounded">
                Drillable
              </span>
            )}
          </h4>
          <div className="flex items-center gap-1 text-[9px] text-slate-400 font-bold uppercase tracking-wider">
            <span>{isRepaymentProfile ? 'Timeline' : initialGroupBy}</span>
            {drillLabels.map((lbl, idx) => (
              <React.Fragment key={lbl}>
                <span className="text-slate-300">&gt;</span>
                <span className="text-indigo-600 truncate max-w-[80px]" title={lbl}>{lbl}</span>
              </React.Fragment>
            ))}
          </div>
        </div>

        <div className="flex items-center gap-1.5">
          {levelIdx > 0 && (
            <button
              onClick={handleDrillUp}
              className="p-1 hover:bg-slate-200 rounded-lg text-slate-500 hover:text-indigo-600 transition-colors flex items-center gap-1 text-[10px] font-extrabold uppercase tracking-wide border border-slate-300 bg-white shadow-sm"
            >
              <ArrowUp className="w-3.5 h-3.5" />
              <span>Drill Up</span>
            </button>
          )}
          {onDelete && (
            <button
              onClick={onDelete}
              className="p-1 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition-colors border border-slate-200 bg-white"
            >
              <Trash2 className="w-3.5 h-3.5" />
            </button>
          )}
        </div>
      </div>

      <div className="flex-1 relative min-h-0 w-full flex items-center justify-center">
        {type === 'bar' && (
          <Bar
            data={chartJsData as any}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              onClick: (_, elements, chart) => {
                if (elements.length > 0) {
                  const label = chart.data.labels?.[elements[0].index] as string;
                  handleDrillDown(label);
                }
              },
              plugins: {
                legend: { display: false },
                tooltip: {
                  callbacks: {
                    label: (ctx) => ` Value: ${ctx.parsed.y.toFixed(2)}${compiledData.isCurrency ? ' Cr' : ''}`,
                    afterBody: (context) => {
                      if (context.length > 0) {
                        const label = context[0].label;
                        const breakdown = getTooltipBreakdown(label);
                        return breakdown.length > 0 ? ['Breakdown:', ...breakdown] : [];
                      }
                      return [];
                    }
                  }
                }
              },
              scales: {
                x: { grid: { display: false }, ticks: { font: { size: 9 } } },
                y: { grid: { color: '#e2e8f0' }, ticks: { font: { size: 9 } } }
              }
            }}
          />
        )}

        {type === 'line' && (
          <Line
            data={chartJsData as any}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              onClick: (_, elements, chart) => {
                if (elements.length > 0) {
                  const label = chart.data.labels?.[elements[0].index] as string;
                  handleDrillDown(label);
                }
              },
              plugins: {
                legend: { display: false },
                tooltip: {
                  callbacks: {
                    afterBody: (context) => {
                      if (context.length > 0) {
                        return ['Breakdown:', ...getTooltipBreakdown(context[0].label)];
                      }
                      return [];
                    }
                  }
                }
              },
              scales: {
                x: { grid: { display: false }, ticks: { font: { size: 9 } } },
                y: { grid: { color: '#e2e8f0' }, ticks: { font: { size: 9 } } }
              }
            }}
          />
        )}

        {type === 'area' && (
          <Line
            data={chartJsData as any}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              onClick: (_, elements, chart) => {
                if (elements.length > 0) {
                  const label = chart.data.labels?.[elements[0].index] as string;
                  handleDrillDown(label);
                }
              },
              plugins: {
                legend: { display: false },
                tooltip: {
                  callbacks: {
                    afterBody: (context) => {
                      if (context.length > 0) {
                        return ['Breakdown:', ...getTooltipBreakdown(context[0].label)];
                      }
                      return [];
                    }
                  }
                }
              },
              scales: {
                x: { grid: { display: false }, ticks: { font: { size: 9 } } },
                y: { grid: { color: '#e2e8f0' }, ticks: { font: { size: 9 } } }
              }
            }}
          />
        )}

        {type === 'pie' && (
          <Pie
            data={chartJsData as any}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              onClick: (_, elements, chart) => {
                if (elements.length > 0) {
                  const label = chart.data.labels?.[elements[0].index] as string;
                  handleDrillDown(label);
                }
              },
              plugins: {
                legend: { position: 'right', labels: { boxWidth: 10, font: { size: 8 } } },
                tooltip: {
                  callbacks: {
                    afterBody: (context) => {
                      if (context.length > 0) {
                        return ['Breakdown:', ...getTooltipBreakdown(context[0].label)];
                      }
                      return [];
                    }
                  }
                }
              }
            }}
          />
        )}

        {type === 'doughnut' && (
          <Doughnut
            data={chartJsData as any}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              onClick: (_, elements, chart) => {
                if (elements.length > 0) {
                  const label = chart.data.labels?.[elements[0].index] as string;
                  handleDrillDown(label);
                }
              },
              plugins: {
                legend: { position: 'right', labels: { boxWidth: 10, font: { size: 8 } } },
                tooltip: {
                  callbacks: {
                    afterBody: (context) => {
                      if (context.length > 0) {
                        return ['Breakdown:', ...getTooltipBreakdown(context[0].label)];
                      }
                      return [];
                    }
                  }
                }
              },
              cutout: '65%'
            }}
          />
        )}

        {type === 'histogram' && (
          <Bar
            data={chartJsData as any}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              plugins: { legend: { display: false } },
              scales: {
                x: { grid: { display: false }, ticks: { font: { size: 9 } } },
                y: { grid: { color: '#e2e8f0' }, ticks: { font: { size: 9 } } }
              }
            }}
          />
        )}

        {type === 'scatter' && (
          <Line
            data={chartJsData as any}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              plugins: { legend: { display: false } },
              scales: {
                x: { 
                  type: 'linear', 
                  grid: { display: false }, 
                  ticks: { font: { size: 9 } } 
                },
                y: { grid: { color: '#e2e8f0' }, ticks: { font: { size: 9 } } }
              }
            }}
          />
        )}

        {type === 'bullet' && (
          <div className="w-full h-full overflow-y-auto pr-1 space-y-2">
            {compiledData.labels.map((lbl, idx) => {
              const val = compiledData.chartValues[idx] || 0;
              const maxVal = Math.max(...compiledData.chartValues, 1);
              const targetVal = maxVal * 0.85;
              const pct = Math.min((val / maxVal) * 100, 100);
              const targetPct = (targetVal / maxVal) * 100;
              return (
                <div 
                  key={lbl} 
                  className="space-y-0.5 cursor-pointer hover:bg-slate-100 p-1 rounded transition-colors"
                  onClick={() => handleDrillDown(lbl)}
                >
                  <div className="flex justify-between text-[9px] font-bold text-slate-700">
                    <span className="truncate max-w-[170px]">{lbl}</span>
                    <span>{val.toFixed(2)}{compiledData.isCurrency ? ' Cr' : ''}</span>
                  </div>
                  <div className="h-4 w-full bg-slate-200/50 border border-slate-200 rounded relative overflow-hidden flex items-center">
                    <div className="absolute left-0 top-0 bottom-0 w-[40%] bg-slate-300/20" />
                    <div className="absolute left-[40%] top-0 bottom-0 w-[30%] bg-slate-300/40" />
                    <div className="absolute left-[70%] top-0 bottom-0 w-[30%] bg-slate-400/20" />
                    <div className="absolute left-0 h-1.5 bg-blue-600 rounded-r shadow-sm transition-all" style={{ width: `${pct}%` }} />
                    <div className="absolute top-0 bottom-0 w-0.5 bg-rose-600 z-10" style={{ left: `${targetPct}%` }} />
                  </div>
                </div>
              );
            })}
          </div>
        )}

        {type === 'treemap' && (() => {
          const total = compiledData.chartValues.reduce((a, b) => a + b, 0) || 1;
          const sortedItems = compiledData.labels.map((l, i) => ({ label: l, val: compiledData.chartValues[i] }))
            .sort((a, b) => b.val - a.val);
          return (
            <div className="w-full h-full flex flex-wrap gap-1 p-0.5">
              {sortedItems.slice(0, 6).map((item, idx) => {
                const pct = (item.val / total) * 100;
                if (pct < 1) return null;
                const opacities = [0.9, 0.8, 0.7, 0.6, 0.5, 0.4];
                const op = opacities[idx % opacities.length];
                return (
                  <div 
                    key={item.label}
                    onClick={() => handleDrillDown(item.label)}
                    className="rounded-lg p-1.5 flex flex-col justify-between text-white shadow-sm transition-transform hover:scale-[1.01] cursor-pointer"
                    style={{
                      flexGrow: Math.max(1, Math.round(pct)),
                      flexBasis: `${Math.max(20, pct)}%`,
                      backgroundColor: `rgba(37, 99, 235, ${op})`,
                      minHeight: '55px'
                    }}
                  >
                    <span className="text-[8px] font-extrabold uppercase tracking-wider truncate w-full">{item.label}</span>
                    <span className="text-[10px] font-bold font-mono">{item.val.toFixed(1)}{compiledData.isCurrency ? ' Cr' : ''}</span>
                  </div>
                );
              })}
            </div>
          );
        })()}

        {type === 'heatmap' && (() => {
          const maxVal = Math.max(...compiledData.chartValues, 1);
          return (
            <div className="w-full h-full overflow-auto pr-1">
              <table className="w-full border-collapse text-[10px]">
                <thead>
                  <tr className="border-b border-slate-200">
                    <th className="text-left py-1 text-slate-400 uppercase font-bold">Grouping</th>
                    <th className="text-right py-1 text-slate-400 uppercase font-bold">Metric Value</th>
                  </tr>
                </thead>
                <tbody>
                  {compiledData.labels.slice(0, 8).map((lbl, idx) => {
                    const val = compiledData.chartValues[idx] || 0;
                    const intensity = Math.max(0.05, Math.min(val / maxVal, 1.0));
                    return (
                      <tr 
                        key={lbl} 
                        className="border-b border-slate-100 hover:bg-slate-100/50 cursor-pointer"
                        onClick={() => handleDrillDown(lbl)}
                      >
                        <td className="py-1.5 text-slate-700 font-semibold">{lbl}</td>
                        <td 
                          className="py-1.5 text-right font-mono font-bold text-slate-900 rounded"
                          style={{
                            backgroundColor: `rgba(37, 99, 235, ${intensity * 0.25})`,
                            color: intensity > 0.6 ? '#1e3a8a' : '#1e293b'
                          }}
                        >
                          {val.toFixed(2)}{compiledData.isCurrency ? ' Cr' : ''}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          );
        })()}

        {type === 'sankey' && (() => {
          const maxVal = Math.max(...compiledData.chartValues, 1);
          return (
            <div className="w-full h-full flex flex-col justify-center space-y-2.5 px-0.5">
              <div className="flex justify-between items-center text-[8px] text-slate-400 uppercase font-bold border-b border-slate-200 pb-0.5">
                <span>Source ({currentGroupBy})</span>
                <span>Flow Balance</span>
                <span>Value</span>
              </div>
              <div className="space-y-1.5 overflow-y-auto max-h-[190px] pr-1">
                {compiledData.labels.slice(0, 4).map((lbl, idx) => {
                  const val = compiledData.chartValues[idx] || 0;
                  const barPct = Math.max(10, (val / maxVal) * 100);
                  return (
                    <div 
                      key={lbl} 
                      className="flex items-center justify-between gap-2 text-[9px] cursor-pointer hover:bg-slate-100 p-0.5 rounded"
                      onClick={() => handleDrillDown(lbl)}
                    >
                      <div className="w-20 truncate font-bold text-slate-700 text-left">{lbl}</div>
                      <div className="flex-1 h-2 bg-slate-100 border border-slate-200 rounded-full relative overflow-hidden">
                        <div className="absolute top-0 bottom-0 left-0 bg-indigo-500 rounded-full" style={{ width: `${barPct}%` }} />
                      </div>
                      <div className="w-16 font-mono font-bold text-slate-800 text-right">{val.toFixed(1)}{compiledData.isCurrency ? ' Cr' : ''}</div>
                    </div>
                  );
                })}
              </div>
            </div>
          );
        })()}

        {type === 'funnel' && (() => {
          const sortedItems = compiledData.labels.map((l, i) => ({ label: l, val: compiledData.chartValues[i] }))
            .sort((a, b) => b.val - a.val);
          const maxVal = sortedItems[0]?.val || 1;
          return (
            <div className="w-full h-full flex flex-col justify-between p-0.5 space-y-1 overflow-y-auto">
              {sortedItems.slice(0, 4).map((item, idx) => {
                const pct = Math.max(15, (item.val / maxVal) * 100);
                const backgroundColors = ['#1e3a8a', '#2563eb', '#3b82f6', '#60a5fa'];
                return (
                  <div 
                    key={item.label} 
                    className="w-full flex flex-col items-center cursor-pointer hover:bg-slate-100 p-0.5 rounded"
                    onClick={() => handleDrillDown(item.label)}
                  >
                    <div className="flex justify-between w-full text-[8px] text-slate-500 font-semibold px-2">
                      <span className="truncate max-w-[150px]">{item.label}</span>
                      <span>{item.val.toFixed(1)}{compiledData.isCurrency ? ' Cr' : ''}</span>
                    </div>
                    <div 
                      className="h-4.5 text-[9px] text-white font-extrabold flex items-center justify-center rounded shadow-sm transition-all"
                      style={{
                        width: `${pct}%`,
                        backgroundColor: backgroundColors[idx % backgroundColors.length]
                      }}
                    >
                      {pct.toFixed(0)}%
                    </div>
                  </div>
                );
              })}
            </div>
          );
        })()}
      </div>
    </div>
  );
};

// ----------------------------------------------------
// STATEFUL DRILLABLE WATERFALL CHART CARD
// ----------------------------------------------------
interface DrillableWaterfallCardProps {
  title: string;
  data: {
    openingGross: number;
    openingCash: number;
    openingNet: number;
    drawals: number;
    repayments: number;
    forex: number;
    closingGross: number;
    closingCash: number;
    closingNet: number;
  };
  isYtd: boolean;
  rows: Record<string, any>[];
  headers: string[];
  bankCol: string;
  onGlobalFilterChange?: (col: string, val: string) => void;
  globalCrossFilterEnabled?: boolean;
}

export const DrillableWaterfallCard: React.FC<DrillableWaterfallCardProps> = ({
  title,
  data,
  isYtd,
  rows,
  headers,
  bankCol,
  onGlobalFilterChange,
  globalCrossFilterEnabled = false
}) => {
  const [drilledLabel, setDrilledLabel] = useState<string | null>(null);

  const drawalsCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes(isYtd ? 'drawalsytd' : 'drawalsincurrent')) || '';
  const repaymentsCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes(isYtd ? 'repaymentsytd' : 'repaymentincurrent')) || '';
  const forexCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes(isYtd ? 'fxytd' : 'exchagegainloss')) || '';
  const outCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('currentos') && h.toLowerCase().includes('rs')) || '';

  const getDrilldownData = () => {
    if (!drilledLabel) return null;

    const sums: Record<string, number> = {};
    let targetCol = '';
    let factor = 1;

    if (drilledLabel.includes('Drawals')) {
      targetCol = drawalsCol;
    } else if (drilledLabel.includes('Repay')) {
      targetCol = repaymentsCol;
      factor = -1; // make positive for clean charts
    } else if (drilledLabel.includes('Fx')) {
      targetCol = forexCol;
    } else if (drilledLabel.includes('Gross') || drilledLabel.includes('Net')) {
      targetCol = outCol;
    }

    if (!targetCol) return null;

    rows.forEach(r => {
      const bank = String(r[bankCol] || 'Other').trim();
      const val = Number(r[targetCol]) || 0;
      sums[bank] = (sums[bank] || 0) + (val * factor);
    });

    const labels = Object.keys(sums).filter(k => Math.abs(sums[k]) > 0).sort();
    const chartValues = labels.map(l => sums[l] / 10000000); // in Cr

    return {
      labels,
      datasets: [
        {
          label: `${drilledLabel} Breakdown (₹ Cr)`,
          data: chartValues,
          backgroundColor: '#4f46e5',
          borderRadius: 4
        }
      ]
    };
  };

  const drilledData = getDrilldownData();

  const handleReset = () => {
    setDrilledLabel(null);
  };

  const chartData = {
    labels: ['Op Gross', 'Op Cash', 'Op Net', 'Drawals', 'Repay', 'Fx', 'Cl Gross', 'Cl Cash', 'Cl Net'],
    datasets: [
      {
        label: 'Amount (₹ Cr)',
        data: [
          data.openingGross, data.openingCash, data.openingNet,
          data.drawals, data.repayments, data.forex,
          data.closingGross, data.closingCash, data.closingNet
        ],
        backgroundColor: [
          '#2563eb', '#4f46e5', '#312e81',
          '#10b981', '#ef4444', '#f59e0b',
          '#2563eb', '#4f46e5', '#312e81'
        ],
        borderRadius: 4
      }
    ]
  };

  return (
    <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-soft space-y-3 relative flex flex-col justify-between h-[360px]">
      <div className="flex items-center justify-between pb-2 border-b border-slate-100">
        <div>
          <h3 className="text-[10px] font-extrabold text-slate-400 uppercase tracking-wider flex items-center gap-1.5">
            <span>{title}</span>
            <span className="text-[8px] bg-slate-200 text-slate-600 font-extrabold px-1 rounded">Drillable</span>
          </h3>
          {drilledLabel && (
            <div className="text-[9px] text-indigo-600 font-extrabold uppercase mt-0.5">
              Drilling: {drilledLabel} Breakdown
            </div>
          )}
        </div>
        {drilledLabel && (
          <button
            onClick={handleReset}
            className="p-1 hover:bg-slate-200 rounded-lg text-slate-500 hover:text-indigo-600 transition-colors flex items-center gap-1 text-[9px] font-extrabold uppercase tracking-wide border border-slate-300 bg-white shadow-sm"
          >
            <ArrowUp className="w-3 h-3" />
            <span>Reset</span>
          </button>
        )}
      </div>

      <div className="flex-1 relative min-h-0 w-full flex items-center justify-center">
        {drilledLabel && drilledData ? (
          <Bar
            data={drilledData}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              onClick: (_, elements, chart) => {
                if (elements.length > 0 && globalCrossFilterEnabled && onGlobalFilterChange) {
                  const idx = elements[0].index;
                  const label = chart.data.labels?.[idx] as string;
                  onGlobalFilterChange(bankCol, label);
                }
              },
              plugins: { legend: { display: false } },
              scales: {
                x: { grid: { display: false }, ticks: { font: { size: 9 } } },
                y: { grid: { color: '#e2e8f0' }, ticks: { font: { size: 9 } } }
              }
            }}
          />
        ) : (
          <Bar
            data={chartData}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              onClick: (_, elements, chart) => {
                if (elements.length > 0) {
                  const idx = elements[0].index;
                  const label = chart.data.labels?.[idx] as string;
                  setDrilledLabel(label);
                }
              },
              plugins: { legend: { display: false } },
              scales: {
                x: { ticks: { font: { size: 9 } }, grid: { display: false } },
                y: { ticks: { font: { size: 9 } } }
              }
            }}
          />
        )}
      </div>
    </div>
  );
};

// ----------------------------------------------------
// MAIN DASHBOARD OVERVIEW COMPONENT
// ----------------------------------------------------
interface DashboardOverviewProps {
  activeSheet: ParsedSheet;
  searchQuery: string;
}

export const DashboardOverview: React.FC<DashboardOverviewProps> = ({
  activeSheet,
  searchQuery
}) => {
  const { headers, rows } = activeSheet;

  // Dynamic filters local state
  const [dynamicFilters, setDynamicFilters] = useState<Record<string, string>>({});
  const [hoveredCard, setHoveredCard] = useState<string | null>(null);
  const [globalCrossFilterEnabled, setGlobalCrossFilterEnabled] = useState<boolean>(true);

  // Reset filters when active sheet changes
  useMemo(() => {
    setDynamicFilters({});
  }, [activeSheet.name]);

  // Compute filter options for categorical columns dynamically
  const filterColumns = useMemo(() => {
    const list: { header: string; options: string[] }[] = [];
    headers.forEach(h => {
      const sample = rows.find(r => r[h] !== undefined && r[h] !== null && r[h] !== 0);
      const isNum = typeof (sample ? sample[h] : null) === 'number';
      
      const lowH = h.toLowerCase();
      const isSystemCol = lowH.includes('date') || lowH.includes('link') || lowH.includes('maturity') || lowH.includes('pmt') || lowH === 'r' || h.startsWith('Column_') || h.startsWith('Unnamed_');
      const isMonthCol = /[A-Za-z]{3}-\d{2}/.test(h);

      if (!isNum && !isSystemCol && !isMonthCol) {
        const unique = new Set<string>();
        rows.forEach(r => {
          const val = String(r[h] || '').trim();
          if (val && val !== '0') unique.add(val);
        });
        if (unique.size > 1 && unique.size < 30) {
          list.push({
            header: h,
            options: Array.from(unique).sort()
          });
        }
      }
    });
    return list;
  }, [headers, rows]);

  // Apply active filters to rows
  const filteredRows = useMemo(() => {
    return rows.filter(r => {
      const matchFilters = Object.entries(dynamicFilters).every(([col, val]) => {
        if (!val) return true;
        return String(r[col] || '').trim() === val;
      });

      const matchSearch = searchQuery
        ? Object.values(r).some(val => String(val).toLowerCase().includes(searchQuery.toLowerCase()))
        : true;

      return matchFilters && matchSearch;
    });
  }, [rows, dynamicFilters, searchQuery]);

  // Retrieve standard layout config indices
  const defaultPlots = useMemo(() => {
    let bankCol = '';
    let currCol = '';
    let outCol = '';
    let roiCol = '';

    headers.forEach(h => {
      const clean = h.toLowerCase().replace(/[^a-z0-9]/g, '');
      if (clean.includes('bank') || clean.includes('institution') || clean.includes('lender')) {
        bankCol = h;
      } else if (clean.includes('currency') || clean.includes('dm')) {
        currCol = h;
      } else if ((clean.includes('currentos') || clean.includes('baseos')) && clean.includes('rs')) {
        outCol = h;
      } else if (clean.includes('wair') || clean.includes('roi') || clean.includes('interest')) {
        roiCol = h;
      }
    });

    return { bankCol, currCol, outCol, roiCol };
  }, [headers]);

  // Handle global cross filter clicks
  const handleGlobalFilterChange = (col: string, val: string) => {
    setDynamicFilters(prev => ({
      ...prev,
      [col]: val
    }));
  };

  // Dynamic MoM and YTD KPI Calculations
  const kpiData = useMemo(() => {
    let grossCurrent = 0;
    let grossPrev = 0;
    let grossYtdBase = 0;

    let cashCurrent = 0;
    let cashPrev = 0;
    let cashYtdBase = 0;

    let rateWeightCurrent = 0;
    let weightSumCurrent = 0;
    
    let rateWeightPrev = 0;
    let weightSumPrev = 0;

    let rateWeightYtd = 0;
    let weightSumYtd = 0;

    const outCurrentCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('currentos') && h.toLowerCase().includes('rs')) || '';
    const outPrevCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('baseos') && h.toLowerCase().includes('rs') && !h.toLowerCase().includes('ytd')) || '';
    const outYtdCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('baseos') && h.toLowerCase().includes('rs') && h.toLowerCase().includes('ytd')) || '';

    const wairCurrentCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('currentwair')) || '';
    const wairPrevCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('basewair') && !h.toLowerCase().includes('ytd')) || '';
    const wairYtdCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('basewair') && h.toLowerCase().includes('ytd')) || '';

    filteredRows.forEach(r => {
      const isCashAsset = false; 

      const oc = Number(r[outCurrentCol]) || 0;
      const op = Number(r[outPrevCol]) || 0;
      const oy = Number(r[outYtdCol]) || 0;

      grossCurrent += oc;
      grossPrev += op;
      grossYtdBase += oy;

      if (isCashAsset) {
        cashCurrent += oc;
        cashPrev += op;
        cashYtdBase += oy;
      }

      // WAIR Calculation
      if (wairCurrentCol) {
        const rate = scaleInterestRate(r[wairCurrentCol]);
        rateWeightCurrent += (rate * oc);
        weightSumCurrent += oc;
      }
      if (wairPrevCol) {
        const rate = scaleInterestRate(r[wairPrevCol]);
        rateWeightPrev += (rate * op);
        weightSumPrev += op;
      }
      if (wairYtdCol) {
        const rate = scaleInterestRate(r[wairYtdCol]);
        rateWeightYtd += (rate * oy);
        weightSumYtd += oy;
      }
    });

    const wairValCurrent = weightSumCurrent > 0 ? (rateWeightCurrent / weightSumCurrent) : 0;
    const wairValPrev = weightSumPrev > 0 ? (rateWeightPrev / weightSumPrev) : 0;
    const wairValYtd = weightSumYtd > 0 ? (rateWeightYtd / weightSumYtd) : 0;

    return {
      grossCurrent,
      grossPrev,
      grossYtdBase,
      cashCurrent,
      cashPrev,
      cashYtdBase,
      netCurrent: grossCurrent - cashCurrent,
      netPrev: grossPrev - cashPrev,
      netYtdBase: grossYtdBase - cashYtdBase,
      wairCurrent: wairValCurrent,
      wairPrev: wairValPrev,
      wairYtd: wairValYtd,
      hasWAIR: !!wairCurrentCol
    };
  }, [filteredRows, headers]);

  // Compute Top Contributions for Hover Tooltips mathematically aligned with card totals
  const contributions = useMemo(() => {
    const bankCol = defaultPlots.bankCol || headers[0];
    const outCol = defaultPlots.outCol || '';

    if (!outCol) return { gross: [], cash: [], net: [] };

    // Group outstanding values by bank name to present aggregate exposure per Lender
    const grossSums: Record<string, number> = {};
    filteredRows.forEach(r => {
      const bank = String(r[bankCol] || 'Other').trim();
      const val = Number(r[outCol]) || 0;
      grossSums[bank] = (grossSums[bank] || 0) + val;
    });

    const grossList = Object.entries(grossSums)
      .map(([name, val]) => ({ name, value: val / 10000000 }))
      .sort((a, b) => b.value - a.value);

    // Cash is 0
    const cashList = grossList.map(item => ({
      name: item.name,
      value: 0
    }));

    // Net Debt = Gross Debt - Cash. Since Cash is 0, Net Debt contributions equal Gross Debt
    const netList = [...grossList];

    return {
      gross: grossList,
      cash: cashList,
      net: netList
    };
  }, [filteredRows, headers, defaultPlots]);

  // Dynamic Movement Waterfalls calculations
  const waterfallData = useMemo(() => {
    const drawalsCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('drawalsincurrent')) || '';
    const repaymentsCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('repaymentincurrent')) || '';
    const forexCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('exchagegainloss')) || '';

    const drawalsYtdCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('drawalsytd')) || '';
    const repaymentsYtdCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('repaymentsytd')) || '';
    const forexYtdCol = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').includes('fxytd')) || '';

    let drawalsSum = 0;
    let repaymentsSum = 0;
    let forexSum = 0;

    let drawalsYtdSum = 0;
    let repaymentsYtdSum = 0;
    let forexYtdSum = 0;

    filteredRows.forEach(r => {
      drawalsSum += Number(r[drawalsCol]) || 0;
      repaymentsSum += Number(r[repaymentsCol]) || 0;
      forexSum += Number(r[forexCol]) || 0;

      drawalsYtdSum += Number(r[drawalsYtdCol]) || 0;
      repaymentsYtdSum += Number(r[repaymentsYtdCol]) || 0;
      forexYtdSum += Number(r[forexYtdCol]) || 0;
    });

    const toCr = (v: number) => v / 10000000;

    const opGross = kpiData.grossCurrent - toCr(drawalsSum - repaymentsSum + forexSum);
    const opCash = 0;
    const opNet = opGross - opCash;

    const opGrossYtd = kpiData.grossCurrent - toCr(drawalsYtdSum - repaymentsYtdSum + forexYtdSum);
    const opCashYtd = 0;
    const opNetYtd = opGrossYtd - opCashYtd;

    return {
      monthly: {
        openingGross: opGross,
        openingCash: opCash,
        openingNet: opNet,
        drawals: toCr(drawalsSum),
        repayments: -toCr(repaymentsSum),
        forex: toCr(forexSum),
        closingGross: kpiData.grossCurrent,
        closingCash: kpiData.cashCurrent,
        closingNet: kpiData.netCurrent
      },
      ytd: {
        openingGross: opGrossYtd,
        openingCash: opCashYtd,
        openingNet: opNetYtd,
        drawals: toCr(drawalsYtdSum),
        repayments: -toCr(repaymentsYtdSum),
        forex: toCr(forexYtdSum),
        closingGross: kpiData.grossCurrent,
        closingCash: kpiData.cashCurrent,
        closingNet: kpiData.netCurrent
      }
    };
  }, [filteredRows, headers, kpiData]);

  const hasActiveFilters = Object.values(dynamicFilters).some(v => v !== '');

  // Find repayment sheet context for AI insights
  const repaySheet = activeSheet.name.toLowerCase().includes('repay') ? activeSheet : undefined;

  // ----------------------------------------------------
  // CUSTOM CHART BUILDER CONFIGURATION
  // ----------------------------------------------------
  const [chartType, setChartType] = useState<'bar' | 'bullet' | 'line' | 'area' | 'pie' | 'doughnut' | 'treemap' | 'scatter' | 'histogram' | 'heatmap' | 'sankey' | 'funnel'>('bar');
  const [groupByCol, setGroupByCol] = useState<string>('');
  const [metricCol, setMetricCol] = useState<string>('');
  const [aggFunc, setAggFunc] = useState<'sum' | 'avg' | 'count'>('sum');
  const [customTitle, setCustomTitle] = useState<string>('');
  const [savedCharts, setSavedCharts] = useState<CustomChart[]>([]);

  const categoricalHeaders = useMemo(() => {
    return headers.filter(h => {
      const sample = rows.find(r => r[h] !== undefined && r[h] !== null && r[h] !== 0);
      const firstVal = sample ? sample[h] : null;
      return typeof firstVal !== 'number' && !h.startsWith('Column_') && !h.startsWith('Unnamed_');
    }).sort();
  }, [headers, rows]);

  const numericalHeaders = useMemo(() => {
    return headers.filter(h => {
      const sample = rows.find(r => r[h] !== undefined && r[h] !== null && r[h] !== 0);
      const firstVal = sample ? sample[h] : null;
      
      const lowH = h.toLowerCase();
      const isDate = lowH.includes('date') || lowH.includes('link') || lowH.includes('maturity') || lowH.includes('pmt') || lowH === 'r';
      const isMonthCol = /[A-Za-z]{3}-\d{2}/.test(h);

      return typeof firstVal === 'number' && !isDate && !isMonthCol && !h.startsWith('Column_') && !h.startsWith('Unnamed_');
    }).sort();
  }, [headers, rows]);

  const groupByOptions = useMemo(() => {
    if (chartType === 'scatter') {
      return [...categoricalHeaders, ...numericalHeaders].sort();
    }
    return categoricalHeaders;
  }, [chartType, categoricalHeaders, numericalHeaders]);

  useMemo(() => {
    if (groupByOptions.length > 0) setGroupByCol(groupByOptions[0]);
    if (numericalHeaders.length > 0) setMetricCol(numericalHeaders[0]);
  }, [groupByOptions, numericalHeaders]);

  const handleAddChart = (e: React.FormEvent) => {
    e.preventDefault();
    if (!groupByCol || !metricCol) return;

    const title = customTitle.trim() || `${aggFunc.toUpperCase()} of ${metricCol} by ${groupByCol}`;
    const newChart: CustomChart = {
      id: Date.now().toString(),
      title,
      type: chartType,
      groupByCol,
      metricCol,
      aggFunc
    };
    setSavedCharts([...savedCharts, newChart]);
    setCustomTitle('');
  };

  const handleDeleteChart = (id: string) => {
    setSavedCharts(savedCharts.filter(c => c.id !== id));
  };

  return (
    <div className="space-y-6">

      {/* Sheet Banner */}
      <div className="bg-gradient-to-r from-blue-50 via-indigo-50 to-purple-50 border border-blue-200/60 rounded-2xl p-4 flex flex-wrap items-center justify-between gap-4 shadow-sm animate-fade-in">
        <div className="flex items-center gap-3">
          <div className="p-2 bg-blue-600 text-white rounded-xl shadow-md animate-pulse">
            <Sparkles className="w-5 h-5" />
          </div>
          <div>
            <h3 className="text-sm font-extrabold text-slate-900">
              Active Analytics Sheet: <span className="text-blue-600">{activeSheet.name}</span>
            </h3>
            <p className="text-xs text-slate-600 mt-0.5">
              Click elements inside chart bars to drill down. Turn on "Cross-Filter Mode" to filter other visual blocks by clicks.
            </p>
          </div>
        </div>
        <div className="flex items-center gap-2">
          <span className="badge badge-blue">
            {filteredRows.length} of {rows.length} Rows Filtered
          </span>
        </div>
      </div>

      {/* Slicers & Global Settings Panel */}
      <div className="bg-white rounded-2xl p-5 border border-slate-200 shadow-soft space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-4 pb-2 border-b border-slate-100">
          <div className="flex items-center gap-2">
            <Filter className="w-4 h-4 text-blue-600" />
            <h2 className="text-xs font-bold uppercase tracking-wider text-slate-600">Dynamic Filter Controls & Slicers</h2>
          </div>

          <div className="flex items-center gap-4">
            {/* Global Cross Filter Toggle */}
            <label className="flex items-center gap-2 text-xs font-bold text-slate-600 cursor-pointer select-none border border-slate-200 rounded-lg px-2.5 py-1.5 bg-slate-50 hover:bg-slate-100 shadow-sm transition-all">
              <input
                type="checkbox"
                checked={globalCrossFilterEnabled}
                onChange={(e) => setGlobalCrossFilterEnabled(e.target.checked)}
                className="w-4 h-4 rounded text-blue-600 border-slate-300 focus:ring-blue-500 cursor-pointer"
              />
              <span>Enable Cross-Filter Mode</span>
            </label>

            {hasActiveFilters && (
              <button
                onClick={() => setDynamicFilters({})}
                className="text-xs text-blue-600 hover:text-blue-800 font-semibold flex items-center gap-1 transition-colors border border-slate-200 px-2.5 py-1.5 rounded bg-slate-50 hover:bg-slate-100 shadow-sm"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Reset Filters
              </button>
            )}
          </div>
        </div>

        {filterColumns.length > 0 && (
          <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 lg:grid-cols-4 xl:grid-cols-6 gap-4">
            {filterColumns.map(col => (
              <div key={col.header} className="space-y-1">
                <label className="block text-[11px] font-semibold text-slate-500 truncate" title={col.header}>
                  {col.header}
                </label>
                <select
                  value={dynamicFilters[col.header] || ''}
                  onChange={(e) => setDynamicFilters(prev => ({ ...prev, [col.header]: e.target.value }))}
                  className="w-full text-xs bg-slate-50 border border-slate-200 hover:border-slate-300 rounded-lg px-2.5 py-1.5 focus:bg-white focus:border-blue-500 focus:outline-none transition-all shadow-sm font-medium"
                >
                  <option value="">All ({col.options.length})</option>
                  {col.options.map(opt => <option key={opt} value={opt}>{opt}</option>)}
                </select>
              </div>
            ))}
          </div>
        )}
      </div>

      {/* Top Section: KPIs & Smart Narrative Insights */}
      <div className="grid grid-cols-1 lg:grid-cols-3 xl:grid-cols-5 gap-6">
        
        {/* KPI Cards Grid */}
        <div className="lg:col-span-2 xl:col-span-4 grid grid-cols-1 sm:grid-cols-2 gap-6">
          
          {/* Gross Debt KPI */}
          <div 
            className="relative"
            onMouseEnter={() => setHoveredCard('gross')}
            onMouseLeave={() => setHoveredCard(null)}
          >
            <MetricCard
              title="Gross Debt"
              value={formatCurrency(kpiData.grossCurrent, '₹', true)}
              subtext={`MoM: ${kpiData.grossPrev > 0 ? (((kpiData.grossCurrent - kpiData.grossPrev)/kpiData.grossPrev)*100).toFixed(1) + '%' : '0%'}`}
              badge={kpiData.grossCurrent >= kpiData.grossPrev ? "Increased" : "Decreased"}
              badgeType={kpiData.grossCurrent >= kpiData.grossPrev ? "amber" : "emerald"}
              icon={IndianRupee}
              iconBgColor="bg-blue-50"
              iconTextColor="text-blue-600"
            />
            {hoveredCard === 'gross' && (
              <div className="absolute top-full left-0 mt-2 bg-slate-900 text-white rounded-xl p-4 shadow-xl z-50 min-w-[280px] text-xs space-y-2 border border-slate-700 animate-fade-in animate-duration-150">
                <h5 className="font-extrabold border-b border-slate-700 pb-1 text-slate-300 flex items-center justify-between">
                  <span>Top Facilities Breakdown</span>
                  <span className="text-[10px] text-slate-400">Sum: {formatCurrency(kpiData.grossCurrent, '₹', true)}</span>
                </h5>
                {contributions.gross.filter(item => item.value > 0).length > 0 ? (
                  contributions.gross.filter(item => item.value > 0).slice(0, 8).map((item, idx) => (
                    <div key={idx} className="flex justify-between gap-4 text-slate-200">
                      <span className="truncate max-w-[180px] font-medium">{item.name}</span>
                      <span className="font-mono font-bold">₹{item.value.toFixed(2)} Cr</span>
                    </div>
                  ))
                ) : (
                  <div className="text-slate-400 italic text-[11px] py-1 text-center">No active facilities</div>
                )}
              </div>
            )}
          </div>

          {/* Cash KPI */}
          <div 
            className="relative"
            onMouseEnter={() => setHoveredCard('cash')}
            onMouseLeave={() => setHoveredCard(null)}
          >
            <MetricCard
              title="Cash & Equivalents"
              value={formatCurrency(kpiData.cashCurrent, '₹', true)}
              subtext={`MoM: ${kpiData.cashPrev > 0 ? (((kpiData.cashCurrent - kpiData.cashPrev)/kpiData.cashPrev)*100).toFixed(1) + '%' : '0%'}`}
              badge="Calculated"
              badgeType="emerald"
              icon={DollarSign}
              iconBgColor="bg-emerald-50"
              iconTextColor="text-emerald-600"
            />
            {hoveredCard === 'cash' && (
              <div className="absolute top-full left-0 mt-2 bg-slate-900 text-white rounded-xl p-4 shadow-xl z-50 min-w-[280px] text-xs space-y-2 border border-slate-700 animate-fade-in animate-duration-150">
                <h5 className="font-extrabold border-b border-slate-700 pb-1 text-slate-300 flex items-center justify-between">
                  <span>Top Cash Accounts</span>
                  <span className="text-[10px] text-slate-400">Sum: {formatCurrency(kpiData.cashCurrent, '₹', true)}</span>
                </h5>
                {contributions.cash.filter(item => item.value > 0).length > 0 ? (
                  contributions.cash.filter(item => item.value > 0).slice(0, 8).map((item, idx) => (
                    <div key={idx} className="flex justify-between gap-4 text-slate-200">
                      <span className="truncate max-w-[180px] font-medium">{item.name}</span>
                      <span className="font-mono font-bold">₹{item.value.toFixed(2)} Cr</span>
                    </div>
                  ))
                ) : (
                  <div className="text-slate-400 italic text-[11px] py-1 text-center">No cash accounts available</div>
                )}
              </div>
            )}
          </div>

          {/* Net Debt KPI */}
          <div 
            className="relative"
            onMouseEnter={() => setHoveredCard('net')}
            onMouseLeave={() => setHoveredCard(null)}
          >
            <MetricCard
              title="Net Debt"
              value={formatCurrency(kpiData.netCurrent, '₹', true)}
              subtext={`MoM: ${kpiData.netPrev > 0 ? (((kpiData.netCurrent - kpiData.netPrev)/kpiData.netPrev)*100).toFixed(1) + '%' : '0%'}`}
              badge="Net Balance"
              badgeType="purple"
              icon={Landmark}
              iconBgColor="bg-purple-50"
              iconTextColor="text-purple-600"
            />
            {hoveredCard === 'net' && (
              <div className="absolute top-full left-0 mt-2 bg-slate-900 text-white rounded-xl p-4 shadow-xl z-50 min-w-[280px] text-xs space-y-2 border border-slate-700 animate-fade-in animate-duration-150">
                <h5 className="font-extrabold border-b border-slate-700 pb-1 text-slate-300 flex items-center justify-between">
                  <span>Net Debt Liabilities</span>
                  <span className="text-[10px] text-slate-400">Sum: {formatCurrency(kpiData.netCurrent, '₹', true)}</span>
                </h5>
                {contributions.net.filter(item => item.value > 0).length > 0 ? (
                  contributions.net.filter(item => item.value > 0).slice(0, 8).map((item, idx) => (
                    <div key={idx} className="flex justify-between gap-4 text-slate-200">
                      <span className="truncate max-w-[180px] font-medium">{item.name}</span>
                      <span className="font-mono font-bold">₹{item.value.toFixed(2)} Cr</span>
                    </div>
                  ))
                ) : (
                  <div className="text-slate-400 italic text-[11px] py-1 text-center">No net debt liabilities</div>
                )}
              </div>
            )}
          </div>

          {/* WAIR KPI */}
          <MetricCard
            title="Weighted Avg Rate (WAIR)"
            value={kpiData.hasWAIR ? formatPercent(kpiData.wairCurrent) : 'Not Available'}
            subtext={`YTD Base: ${kpiData.hasWAIR ? formatPercent(kpiData.wairYtd) : 'N/A'}`}
            badge={kpiData.wairCurrent <= kpiData.wairPrev ? "Decreased" : "Increased"}
            badgeType={kpiData.wairCurrent <= kpiData.wairPrev ? "emerald" : "amber"}
            icon={Percent}
            iconBgColor="bg-amber-50"
            iconTextColor="text-amber-600"
          />

        </div>

        {/* AI smart Insights Card */}
        <div className="lg:col-span-1 xl:col-span-1">
          <TreasurySmartInsights
            rows={filteredRows}
            headers={headers}
            kpi={kpiData}
            repaymentSheet={repaySheet}
          />
        </div>

      </div>

      {/* Section: Core Financial Movement & Mix Analytics (ALL DRILLABLE!) */}
      <div className="bg-slate-100/60 p-6 rounded-2xl border border-slate-200 space-y-4">
        <h3 className="text-xs font-black text-slate-500 uppercase tracking-widest flex items-center gap-2">
          <BarChart2 className="w-4 h-4 text-blue-600" />
          <span>Core Financial Movement & Mix Analytics (Click components to drill down)</span>
        </h3>
        
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
          
          {/* Monthly Waterfall (Drillable!) */}
          <DrillableWaterfallCard
            title="1. Debt Movement (Monthly Waterfall)"
            data={waterfallData.monthly}
            isYtd={false}
            rows={filteredRows}
            headers={headers}
            bankCol={defaultPlots.bankCol || headers[0]}
            onGlobalFilterChange={handleGlobalFilterChange}
            globalCrossFilterEnabled={globalCrossFilterEnabled}
          />

          {/* YTD Waterfall (Drillable!) */}
          <DrillableWaterfallCard
            title="2. Debt Movement YTD (Waterfall)"
            data={waterfallData.ytd}
            isYtd={true}
            rows={filteredRows}
            headers={headers}
            bankCol={defaultPlots.bankCol || headers[0]}
            onGlobalFilterChange={handleGlobalFilterChange}
            globalCrossFilterEnabled={globalCrossFilterEnabled}
          />

          {/* Currency Mix (Drillable!) */}
          {defaultPlots.currCol && defaultPlots.outCol && (
            <StatefulDrillDownCard
              chartId="currency-mix-core-drill"
              title="5. Currency Mix Outstanding (Drillable)"
              type="doughnut"
              initialGroupBy={defaultPlots.currCol}
              metricCol={defaultPlots.outCol}
              aggFunc="sum"
              rows={filteredRows}
              headers={headers}
              onGlobalFilterChange={handleGlobalFilterChange}
              globalCrossFilterEnabled={globalCrossFilterEnabled}
            />
          )}

          {/* Interest Rate Mix (Drillable!) */}
          {defaultPlots.outCol && headers.some(h => h.toLowerCase().includes('reset')) && (
            <StatefulDrillDownCard
              chartId="interest-mix-core-drill"
              title="6. Interest Rate Mix (Fixed vs Floating - Drillable)"
              type="bar"
              initialGroupBy={headers.find(h => h.toLowerCase().includes('reset')) || ''}
              metricCol={defaultPlots.outCol}
              aggFunc="sum"
              rows={filteredRows}
              headers={headers}
              onGlobalFilterChange={handleGlobalFilterChange}
              globalCrossFilterEnabled={globalCrossFilterEnabled}
            />
          )}

          {/* Security Type Mix (Drillable!) */}
          {defaultPlots.outCol && headers.some(h => h.toLowerCase().includes('security') && !h.toLowerCase().includes('type')) && (
            <StatefulDrillDownCard
              chartId="security-mix-core-drill"
              title="7. Security Type Mix (Secured vs Unsecured - Drillable)"
              type="bar"
              initialGroupBy={headers.find(h => h.toLowerCase().includes('security') && !h.toLowerCase().includes('type')) || ''}
              metricCol={defaultPlots.outCol}
              aggFunc="sum"
              rows={filteredRows}
              headers={headers}
              onGlobalFilterChange={handleGlobalFilterChange}
              globalCrossFilterEnabled={globalCrossFilterEnabled}
            />
          )}

          {/* Gross Debt by Instrument (Drillable!) */}
          {defaultPlots.outCol && headers.some(h => h.toLowerCase().includes('instrument')) && (
            <StatefulDrillDownCard
              chartId="instrument-mix-core-drill"
              title="4. Total Gross Debt by Instrument Type (Drillable)"
              type="pie"
              initialGroupBy={headers.find(h => h.toLowerCase().includes('instrument')) || ''}
              metricCol={defaultPlots.outCol}
              aggFunc="sum"
              rows={filteredRows}
              headers={headers}
              onGlobalFilterChange={handleGlobalFilterChange}
              globalCrossFilterEnabled={globalCrossFilterEnabled}
            />
          )}

        </div>
      </div>

      {/* Interactive Drill-Down Analytics Section */}
      <div className="bg-slate-100/60 p-6 rounded-2xl border border-slate-200 space-y-4">
        <h3 className="text-xs font-black text-slate-500 uppercase tracking-widest flex items-center gap-2">
          <PieIcon className="w-4 h-4 text-blue-600" />
          <span>Interactive Drill-Down Analysis (Click bars to drill down)</span>
        </h3>
        
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          {/* Lenders bar chart (drillable) */}
          {defaultPlots.bankCol && defaultPlots.outCol && (
            <div className="lg:col-span-2">
              <StatefulDrillDownCard
                chartId="lenders-outstanding-drill"
                title="Lenders & Banks Outstanding (Drillable)"
                type="bar"
                initialGroupBy={defaultPlots.bankCol}
                metricCol={defaultPlots.outCol}
                aggFunc="sum"
                rows={filteredRows}
                headers={headers}
                onGlobalFilterChange={handleGlobalFilterChange}
                globalCrossFilterEnabled={globalCrossFilterEnabled}
              />
            </div>
          )}

          {/* Currency mix share (drillable) */}
          {defaultPlots.currCol && defaultPlots.outCol && (
            <div>
              <StatefulDrillDownCard
                chartId="currency-mix-drill"
                title="Currency Mix Outstanding Share (Drillable)"
                type="doughnut"
                initialGroupBy={defaultPlots.currCol}
                metricCol={defaultPlots.outCol}
                aggFunc="sum"
                rows={filteredRows}
                headers={headers}
                onGlobalFilterChange={handleGlobalFilterChange}
                globalCrossFilterEnabled={globalCrossFilterEnabled}
              />
            </div>
          )}

          {/* Repayment Profile (drillable) */}
          {activeSheet.name.toLowerCase().includes('repay') && (
            <div className="lg:col-span-3">
              <StatefulDrillDownCard
                chartId="repayment-timeline-drill"
                title="3. Repayment Profile Timeline (Fiscal Year > Quarter > Month > Lender details)"
                type="bar"
                initialGroupBy="Fiscal Year"
                metricCol={headers[0]}
                aggFunc="sum"
                rows={filteredRows}
                headers={headers}
                isRepaymentProfile={true}
                repaymentSheet={activeSheet}
                onGlobalFilterChange={handleGlobalFilterChange}
                globalCrossFilterEnabled={globalCrossFilterEnabled}
              />
            </div>
          )}
        </div>
      </div>

      {/* Custom Report & Chart Builder Form */}
      <div className="bg-white rounded-2xl p-6 border border-slate-200 shadow-soft space-y-6">
        <div className="flex items-center justify-between pb-3 border-b border-slate-100">
          <div className="flex items-center gap-2">
            <div className="p-2 bg-indigo-50 text-indigo-600 rounded-lg">
              <LayoutGrid className="w-5 h-5" />
            </div>
            <div>
              <h3 className="text-sm font-bold text-slate-900">Custom Report & Chart Builder</h3>
              <p className="text-xs text-slate-500">Design, cross-tabulate, and append any customized visualizations to your dashboard</p>
            </div>
          </div>
        </div>

        {/* Wizard Form */}
        <form onSubmit={handleAddChart} className="grid grid-cols-1 md:grid-cols-4 gap-4 items-end">
          {/* Chart Type */}
          <div className="space-y-1">
            <label className="block text-xs font-semibold text-slate-600">1. Select Chart Type</label>
            <select
              value={chartType}
              onChange={(e: any) => setChartType(e.target.value)}
              className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2.5 focus:bg-white focus:outline-none focus:border-indigo-500 transition-all shadow-sm font-medium"
            >
              <optgroup label="Comparison Charts">
                <option value="bar">Bar/Column Chart</option>
                <option value="bullet">Bullet Chart</option>
              </optgroup>
              <optgroup label="Trend and Time">
                <option value="line">Line Chart</option>
                <option value="area">Area Chart</option>
              </optgroup>
              <optgroup label="Composition & Proportions">
                <option value="pie">Pie Chart</option>
                <option value="doughnut">Donut Chart</option>
                <option value="treemap">Treemap</option>
              </optgroup>
              <optgroup label="Relationship & Distribution">
                <option value="scatter">Scatter Plot</option>
                <option value="histogram">Histogram</option>
                <option value="heatmap">Heatmap Matrix</option>
              </optgroup>
              <optgroup label="Process & Flow">
                <option value="sankey">Sankey Flow</option>
                <option value="funnel">Funnel Chart</option>
              </optgroup>
            </select>
          </div>

          {/* Group By (X-Axis) */}
          <div className="space-y-1">
            <label className="block text-xs font-semibold text-slate-600">2. Select Grouping Column (X-Axis)</label>
            <select
              value={groupByCol}
              onChange={(e) => setGroupByCol(e.target.value)}
              className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2.5 focus:bg-white focus:outline-none focus:border-indigo-500 transition-all shadow-sm font-medium"
            >
              {groupByOptions.map(col => (
                <option key={col} value={col}>{col}</option>
              ))}
            </select>
          </div>

          {/* Metric (Y-Axis) */}
          <div className="space-y-1">
            <label className="block text-xs font-semibold text-slate-600">3. Select Metric Column (Y-Axis)</label>
            <select
              value={metricCol}
              onChange={(e) => setMetricCol(e.target.value)}
              className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2.5 focus:bg-white focus:outline-none focus:border-indigo-500 transition-all shadow-sm font-medium"
            >
              {numericalHeaders.map(col => (
                <option key={col} value={col}>{col}</option>
              ))}
            </select>
          </div>

          {/* Aggregation Function */}
          <div className="space-y-1">
            <label className="block text-xs font-semibold text-slate-600">4. Select Aggregation</label>
            <select
              value={aggFunc}
              onChange={(e: any) => setAggFunc(e.target.value)}
              className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2.5 focus:bg-white focus:outline-none focus:border-indigo-500 transition-all shadow-sm font-medium text-indigo-700"
            >
              <option value="sum">SUM (Total)</option>
              <option value="avg">AVERAGE (Mean)</option>
              <option value="count">COUNT (Items)</option>
            </select>
          </div>

          {/* Title and Submit */}
          <div className="md:col-span-4 flex flex-wrap md:flex-nowrap gap-4 items-end pt-2">
            <div className="flex-1 min-w-[200px] space-y-1">
              <label className="block text-xs font-semibold text-slate-600">Custom Title (Optional)</label>
              <input
                type="text"
                value={customTitle}
                onChange={(e) => setCustomTitle(e.target.value)}
                placeholder="e.g. Outstanding Debt by Subsidiary Group"
                className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2.5 focus:bg-white focus:outline-none focus:border-indigo-500 transition-all shadow-sm"
              />
            </div>
            
            <button
              type="submit"
              className="inline-flex items-center justify-center gap-2 px-5 py-2.5 bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold rounded-lg shadow-md shadow-indigo-500/20 transition-all h-10 shrink-0"
            >
              <Plus className="w-4 h-4" />
              Add Chart to Dashboard
            </button>
          </div>
        </form>

        {/* Dynamic Saved Custom Grid */}
        {savedCharts.length > 0 ? (
          <div className="grid grid-cols-1 md:grid-cols-2 gap-6 pt-4 border-t border-slate-100">
            {savedCharts.map(chart => (
              <StatefulDrillDownCard
                key={chart.id}
                chartId={chart.id}
                title={chart.title}
                type={chart.type}
                initialGroupBy={chart.groupByCol}
                metricCol={chart.metricCol}
                aggFunc={chart.aggFunc}
                rows={filteredRows}
                headers={headers}
                onDelete={() => handleDeleteChart(chart.id)}
                onGlobalFilterChange={handleGlobalFilterChange}
                globalCrossFilterEnabled={globalCrossFilterEnabled}
              />
            ))}
          </div>
        ) : (
          <div className="border border-dashed border-slate-300 rounded-xl p-8 text-center text-slate-400 text-xs">
            No custom charts configured yet. Choose variables in the wizard above to build custom views.
          </div>
        )}
      </div>

    </div>
  );
};
