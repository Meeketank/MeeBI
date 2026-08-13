import React, { useState, useMemo, useEffect } from 'react';
import { 
  Sparkles, 
  Plus, 
  Trash2, 
  LayoutGrid, 
  Info
} from 'lucide-react';
import { Bar, Doughnut, Line, Pie } from 'react-chartjs-2';
import { ParsedSheet } from '../types/debt';
import { ExpressionBuilder } from './ExpressionBuilder';
import {
  MetricExpression,
  evaluateExpression,
  newExpression,
  describeExpression
} from '../utils/metricEngine';

interface CustomChart {
  id: string;
  title: string;
  type: 'bar' | 'line' | 'doughnut' | 'pie';
  groupByCol: string;
  metricCol?: string;
  aggFunc?: 'sum' | 'avg' | 'count';
  expression?: MetricExpression;
}

interface CustomDashboardProps {
  masterSheet: ParsedSheet;
}

export const CustomDashboard: React.FC<CustomDashboardProps> = ({ masterSheet }) => {
  const headers = masterSheet.headers || [];
  const rows = masterSheet.rows || [];

  // Identify string columns for X-axis / grouping
  const categoricalColumns = useMemo(() => {
    if (rows.length === 0) return headers;
    return headers.filter(h => {
      // Find first non-null value to check type
      const firstVal = rows.find(r => r[h] !== undefined && r[h] !== null)?.[h];
      return typeof firstVal !== 'number';
    });
  }, [headers, rows]);

  // Identify numeric columns for Y-axis / values
  const numericColumns = useMemo(() => {
    if (rows.length === 0) return headers;
    return headers.filter(h => {
      const firstVal = rows.find(r => r[h] !== undefined && r[h] !== null)?.[h];
      return typeof firstVal === 'number';
    });
  }, [headers, rows]);

  // State for Chart Builder configuration
  const [chartType, setChartType] = useState<'bar' | 'line' | 'doughnut' | 'pie'>('bar');
  const [groupByCol, setGroupByCol] = useState<string>('Banks / Institutions');
  const [metricCol, setMetricCol] = useState<string>('Current O/s - Rs.');
  const [aggFunc, setAggFunc] = useState<'sum' | 'avg' | 'count'>('sum');
  const [customTitle, setCustomTitle] = useState<string>('');

  // Advanced Mode State
  const [isAdvanced, setIsAdvanced] = useState<boolean>(false);
  const [expression, setExpression] = useState<MetricExpression>({
    terms: [{ id: '1', kind: 'column', column: '', aggFunc: 'sum' }],
    operators: []
  });

  // List of saved custom charts
  const [savedCharts, setSavedCharts] = useState<CustomChart[]>([
    {
      id: 'default-1',
      title: 'Current Outstanding by Facility Type',
      type: 'doughnut',
      groupByCol: 'Facility Type',
      metricCol: 'Current O/s - Rs.',
      aggFunc: 'sum'
    },
    {
      id: 'default-2',
      title: 'WAIR by Reset Category',
      type: 'bar',
      groupByCol: 'Reset',
      metricCol: 'Current WAIR',
      aggFunc: 'avg'
    }
  ]);

  // Set default field values if initial names aren't in headers
  useMemo(() => {
    if (categoricalColumns.length > 0 && !categoricalColumns.includes(groupByCol)) {
      setGroupByCol(categoricalColumns[0]);
    }
    if (numericColumns.length > 0 && !numericColumns.includes(metricCol)) {
      setMetricCol(numericColumns[0]);
    }
  }, [categoricalColumns, numericColumns]);

  // Sync expression first term with numericColumns
  useEffect(() => {
    if (numericColumns.length > 0 && !expression.terms[0]?.column) {
      setExpression({
        terms: [{ id: '1', kind: 'column', column: numericColumns[0], aggFunc: 'sum' }],
        operators: []
      });
    }
  }, [numericColumns]);

  // Helper to compile data for a given chart configuration
  const compileChartData = (chart: CustomChart): { chartData: any; isCr: boolean } => {
    const dataMap: Record<string, any[]> = {};

    rows.forEach(r => {
      const gVal = String(r[chart.groupByCol] || 'Unclassified').trim();
      if (!dataMap[gVal]) {
        dataMap[gVal] = [];
      }
      dataMap[gVal].push(r);
    });

    const labels = Object.keys(dataMap).sort();
    const values = labels.map(label => {
      const groupRows = dataMap[label];
      if (chart.expression) {
        return evaluateExpression(groupRows, chart.expression);
      }
      
      const mCol = chart.metricCol || '';
      const nums = groupRows.map(r => Number(r[mCol]) || 0);
      if (chart.aggFunc === 'sum') {
        return nums.reduce((a, b) => a + b, 0);
      } else if (chart.aggFunc === 'avg') {
        return nums.reduce((a, b) => a + b, 0) / (nums.length || 1);
      } else {
        return nums.length; // count
      }
    });

    // Formatting for values (convert large totals to Crores if applicable)
    const isCr = chart.expression 
      ? chart.expression.terms.some(t => t.column?.includes('Rs.') || t.column?.includes('INR'))
      : !!(chart.metricCol?.includes('Rs.') || chart.metricCol?.includes('INR'));

    const formattedValues = values.map(v => {
      if (isCr) {
        return v / 10000000;
      }
      return v;
    });

    const backgroundColors = [
      'rgba(37, 99, 235, 0.8)',
      'rgba(16, 185, 129, 0.8)',
      'rgba(245, 158, 11, 0.8)',
      'rgba(139, 92, 246, 0.8)',
      'rgba(236, 72, 153, 0.8)',
      'rgba(6, 182, 212, 0.8)',
      'rgba(100, 116, 139, 0.8)',
      'rgba(20, 184, 166, 0.8)',
      'rgba(249, 115, 22, 0.8)',
      'rgba(234, 179, 8, 0.8)'
    ];

    const borderColors = backgroundColors.map(c => c.replace('0.8', '1'));
    const metricLabel = chart.expression
      ? describeExpression(chart.expression)
      : `${(chart.aggFunc || 'SUM').toUpperCase()} of ${chart.metricCol}`;

    return {
      chartData: {
        labels,
        datasets: [
          {
            label: `${metricLabel}${isCr ? ' (₹ Cr)' : ''}`,
            data: formattedValues,
            backgroundColor: chart.type === 'line' ? 'rgba(37, 99, 235, 0.1)' : backgroundColors.slice(0, labels.length),
            borderColor: chart.type === 'line' ? '#2563eb' : borderColors.slice(0, labels.length),
            borderWidth: 2,
            tension: 0.3,
            fill: chart.type === 'line'
          }
        ]
      },
      isCr
    };
  };

  const handleAddChart = (e: React.FormEvent) => {
    e.preventDefault();
    const title = customTitle.trim() || (
      isAdvanced 
        ? `${describeExpression(expression)} by ${groupByCol}`
        : `${aggFunc.toUpperCase()} of ${metricCol} by ${groupByCol}`
    );
    const newChart: CustomChart = {
      id: Date.now().toString(),
      title,
      type: chartType,
      groupByCol,
      ...(isAdvanced ? { expression } : { metricCol, aggFunc })
    };
    setSavedCharts([...savedCharts, newChart]);
    setCustomTitle('');
  };

  const handleDeleteChart = (id: string) => {
    setSavedCharts(savedCharts.filter(c => c.id !== id));
  };

  return (
    <div className="space-y-6">

      {/* Intro Header */}
      <div className="bg-white rounded-2xl p-5 border border-slate-200 shadow-soft flex flex-wrap items-center justify-between gap-4">
        <div className="flex items-center gap-3">
          <div className="p-3 bg-blue-600 text-white rounded-xl shadow-md shadow-blue-500/20">
            <LayoutGrid className="w-6 h-6" />
          </div>
          <div>
            <h2 className="text-lg font-bold text-slate-900">Custom Dashboard Builder</h2>
            <p className="text-xs text-slate-500">Design your own lines, bars, and pie charts dynamically on the fly</p>
          </div>
        </div>

        <div className="flex items-center gap-2 text-xs text-slate-500 font-medium">
          <Info className="w-4 h-4 text-slate-400" />
          <span>No coding required • Select fields and build</span>
        </div>
      </div>

      {/* Chart Configuration Panel */}
      <div className="bg-white rounded-xl p-5 border border-slate-200 shadow-soft">
        <div className="flex items-center gap-2 mb-4 pb-3 border-b border-slate-100">
          <Sparkles className="w-4.5 h-4.5 text-blue-600" />
          <h3 className="text-sm font-bold text-slate-800">Chart Creator Wizard</h3>
        </div>

        <form onSubmit={handleAddChart} className="grid grid-cols-1 md:grid-cols-5 gap-4 items-end">
          
          {/* Chart Type */}
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1.5">Chart Type</label>
            <select
              value={chartType}
              onChange={(e: any) => setChartType(e.target.value)}
              className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2.5 focus:bg-white focus:outline-none"
            >
              <option value="bar">Bar Chart</option>
              <option value="line">Line Chart</option>
              <option value="doughnut">Doughnut Chart</option>
              <option value="pie">Pie Chart</option>
            </select>
          </div>

          {/* Group By (X-axis) */}
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1.5">Group By (Categories)</label>
            <select
              value={groupByCol}
              onChange={(e) => setGroupByCol(e.target.value)}
              className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2.5 focus:bg-white focus:outline-none"
            >
              {categoricalColumns.map(col => (
                <option key={col} value={col}>{col}</option>
              ))}
            </select>
          </div>

          {/* Formula Mode Toggle */}
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1.5">Formula Mode</label>
            <select
              value={isAdvanced ? 'advanced' : 'simple'}
              onChange={(e) => setIsAdvanced(e.target.value === 'advanced')}
              className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2.5 focus:bg-white focus:outline-none text-blue-600 font-bold"
            >
              <option value="simple">Simple Column</option>
              <option value="advanced">Advanced Formula (Multi-column)</option>
            </select>
          </div>

          {!isAdvanced ? (
            <>
              {/* Metric (Y-axis) */}
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1.5">Metric Value (Numeric)</label>
                <select
                  value={metricCol}
                  onChange={(e) => setMetricCol(e.target.value)}
                  className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2.5 focus:bg-white focus:outline-none"
                >
                  {numericColumns.map(col => (
                    <option key={col} value={col}>{col}</option>
                  ))}
                </select>
              </div>

              {/* Aggregation */}
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1.5">Aggregation</label>
                <select
                  value={aggFunc}
                  onChange={(e: any) => setAggFunc(e.target.value)}
                  className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2.5 focus:bg-white focus:outline-none"
                >
                  <option value="sum">SUM (Total)</option>
                  <option value="avg">AVERAGE (Mean)</option>
                  <option value="count">COUNT (Items)</option>
                </select>
              </div>
            </>
          ) : (
            <div className="md:col-span-2">
              <label className="block text-xs font-semibold text-slate-600 mb-1.5">Advanced Formula Expression</label>
              <ExpressionBuilder
                measures={numericColumns}
                value={expression}
                onChange={setExpression}
                allowPercent={false}
                compact
              />
            </div>
          )}

          {/* Title and Submit */}
          <div className="md:col-span-5 grid grid-cols-1 md:grid-cols-4 gap-4 mt-2">
            <div className="md:col-span-3">
              <label className="block text-xs font-semibold text-slate-600 mb-1.5">Custom Chart Title (Optional)</label>
              <input
                type="text"
                value={customTitle}
                onChange={(e) => setCustomTitle(e.target.value)}
                placeholder="e.g. Outstanding Debt by Subsidiary Group"
                className="w-full text-xs bg-slate-50 border border-slate-200 rounded-lg p-2.5 focus:bg-white focus:outline-none"
              />
            </div>
            
            <button
              type="submit"
              className="inline-flex items-center justify-center gap-2 px-4 py-2.5 bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold rounded-lg shadow-sm transition-all h-10"
            >
              <Plus className="w-4 h-4" />
              Add Chart to Dashboard
            </button>
          </div>

        </form>
      </div>

      {/* Grid of Dashboard Charts */}
      {savedCharts.length > 0 ? (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
          {savedCharts.map((chart) => {
            const { chartData, isCr } = compileChartData(chart);
            return (
              <div key={chart.id} className="bg-white rounded-xl p-5 border border-slate-200 shadow-soft flex flex-col justify-between h-96 relative group">
                
                {/* Chart Header */}
                <div className="flex items-center justify-between mb-4 border-b border-slate-50 pb-2">
                  <div>
                    <h3 className="text-xs font-bold text-slate-900 tracking-tight">{chart.title}</h3>
                    <p className="text-[10px] text-slate-500 uppercase tracking-wider mt-0.5">
                      {chart.type} • {chart.groupByCol} vs {chart.expression ? describeExpression(chart.expression) : `${(chart.aggFunc || 'SUM').toUpperCase()}(${chart.metricCol})`}
                    </p>
                  </div>

                  <button
                    onClick={() => handleDeleteChart(chart.id)}
                    className="p-1.5 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition-all"
                    title="Remove chart"
                  >
                    <Trash2 className="w-4 h-4" />
                  </button>
                </div>

                {/* Chart Canvas Container */}
                <div className="flex-1 min-h-0 relative flex items-center justify-center">
                  {chart.type === 'bar' && (
                    <Bar
                      data={chartData}
                      options={{
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                          legend: { display: false },
                          tooltip: {
                            callbacks: {
                              label: (ctx) => ` Value: ${ctx.parsed.y.toFixed(2)}${isCr ? ' Cr' : ''}`
                            }
                          }
                        },
                        scales: {
                          x: { grid: { display: false }, ticks: { font: { size: 9 } } },
                          y: { grid: { color: '#f8fafc' }, ticks: { font: { size: 9 } } }
                        }
                      }}
                    />
                  )}
                  {chart.type === 'line' && (
                    <Line
                      data={chartData}
                      options={{
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                          legend: { display: false }
                        },
                        scales: {
                          x: { grid: { display: false }, ticks: { font: { size: 9 } } },
                          y: { grid: { color: '#f8fafc' }, ticks: { font: { size: 9 } } }
                        }
                      }}
                    />
                  )}
                  {chart.type === 'doughnut' && (
                    <Doughnut
                      data={chartData}
                      options={{
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                          legend: { position: 'right', labels: { boxWidth: 10, font: { size: 9 } } }
                        },
                        cutout: '60%'
                      }}
                    />
                  )}
                  {chart.type === 'pie' && (
                    <Pie
                      data={chartData}
                      options={{
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                          legend: { position: 'right', labels: { boxWidth: 10, font: { size: 9 } } }
                        }
                      }}
                    />
                  )}
                </div>

              </div>
            );
          })}
        </div>
      ) : (
        <div className="bg-white rounded-xl p-16 border border-slate-200 shadow-soft text-center space-y-3">
          <div className="w-12 h-12 rounded-full bg-slate-50 text-slate-400 mx-auto flex items-center justify-center">
            <LayoutGrid className="w-6 h-6" />
          </div>
          <div>
            <h4 className="text-sm font-semibold text-slate-800">Your Custom Dashboard is Empty</h4>
            <p className="text-xs text-slate-500 mt-1">Configure your chart selections above and add them to create your view.</p>
          </div>
        </div>
      )}

    </div>
  );
};
