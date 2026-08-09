import React, { useState, useMemo, useEffect } from 'react';
import { 
  Bar, 
  Line, 
  Doughnut, 
  Pie 
} from 'react-chartjs-2';
import { 
  Plus, 
  Trash2, 
  Layout, 
  Sparkles, 
  Filter,
  X,
  PlusCircle,
  Database,
  Printer,
  EyeOff,
  Eye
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
import { DashboardWidget } from '../types/debt';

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

interface CleanedTable {
  table_id: string;
  headers: string[];
  rows: any[];
  schema: Record<string, { data_type: string, classification: 'Measure' | 'Dimension', stats?: any, unique_values?: string[] }>;
  semanticMappings?: Record<string, { suggested_concept: string, confidence: number, matched_alias: string, status: string }>;
}

interface NoCodeDashboardProps {
  allCleanedTables: Record<string, CleanedTable>;
  activeSlicers: string[];
  setActiveSlicers: React.Dispatch<React.SetStateAction<string[]>>;
  slicerValues: Record<string, string>;
  setSlicerValues: React.Dispatch<React.SetStateAction<Record<string, string>>>;
  ignoredSheets?: Record<string, boolean>;
  setIgnoredSheets?: React.Dispatch<React.SetStateAction<Record<string, boolean>>>;
  widgets: DashboardWidget[];
  setWidgets: React.Dispatch<React.SetStateAction<DashboardWidget[]>>;
}

export const NoCodeDashboard: React.FC<NoCodeDashboardProps> = ({
  allCleanedTables,
  activeSlicers,
  setActiveSlicers,
  slicerValues,
  setSlicerValues,
  ignoredSheets = {},
  setIgnoredSheets,
  widgets,
  setWidgets
}) => {
  const getSheetNameForTable = (tableId: string): string => {
    if (tableId.startsWith('Clubbed_')) return 'Clubbed';
    const match = tableId.match(/^(.*)_Table_\d+$/);
    return match ? match[1] : 'Sheet';
  };

  // Filter out tables & sheets marked as ignored for visualization
  const validCleanedTables = useMemo(() => {
    const valid: Record<string, CleanedTable> = {};
    Object.entries(allCleanedTables).forEach(([tId, tbl]) => {
      const shName = getSheetNameForTable(tId);
      if (!ignoredSheets[shName] && !ignoredSheets[tId]) {
        valid[tId] = tbl;
      }
    });
    return valid;
  }, [allCleanedTables, ignoredSheets]);

  // Available non-ignored tables to select as widget source
  const tableIds = useMemo(() => Object.keys(validCleanedTables), [validCleanedTables]);

  const sheetsWithTables = useMemo(() => {
    const groups: Record<string, string[]> = {};
    Object.keys(validCleanedTables).forEach(tableId => {
      if (tableId.startsWith('Clubbed_')) {
        const groupName = 'Clubbed';
        if (!groups[groupName]) groups[groupName] = [];
        groups[groupName].push(tableId);
      } else {
        const match = tableId.match(/^(.*)_Table_\d+$/);
        const sheetName = match ? match[1] : 'Sheet';
        if (!groups[sheetName]) groups[sheetName] = [];
        groups[sheetName].push(tableId);
      }
    });
    return groups;
  }, [validCleanedTables]);

  const sheetNames = useMemo(() => Object.keys(sheetsWithTables), [sheetsWithTables]);
  
  // Dashboard view states
  const [dashboardViewMode, setDashboardViewMode] = useState<'current' | 'all'>('all');
  const [activeDashboardPage, setActiveDashboardPage] = useState<string>(sheetNames[0] || '');

  useEffect(() => {
    if (sheetNames.length > 0 && !sheetNames.includes(activeDashboardPage)) {
      setActiveDashboardPage(sheetNames[0]);
    }
  }, [sheetNames, activeDashboardPage]);

  // Widget builder form state
  const [widgetSourceTableId, setWidgetSourceTableId] = useState(tableIds[0] || '');
  const [widgetTitle, setWidgetTitle] = useState('');
  const [selectedMetric, setSelectedMetric] = useState('');
  const [selectedGroupBy, setSelectedGroupBy] = useState('');
  const [selectedAggFunc, setSelectedAggFunc] = useState<'sum' | 'avg' | 'count'>('sum');
  const [selectedChartType, setSelectedChartType] = useState<'bar' | 'line' | 'doughnut' | 'pie' | 'kpi'>('kpi');
  
  const [widgetFilterCol, setWidgetFilterCol] = useState('');
  const [widgetFilterVal, setWidgetFilterVal] = useState('');

  // Keep widgetSourceTableId valid if active choices change
  useEffect(() => {
    if (tableIds.length > 0 && !tableIds.includes(widgetSourceTableId)) {
      setWidgetSourceTableId(tableIds[0]);
    }
  }, [tableIds, widgetSourceTableId]);

  // Update source table details when table selection changes
  const activeTableInfo = useMemo(() => {
    return allCleanedTables[widgetSourceTableId];
  }, [allCleanedTables, widgetSourceTableId]);

  const dimensions = useMemo(() => {
    if (!activeTableInfo) return [];
    return Object.keys(activeTableInfo.schema).filter(h => activeTableInfo.schema[h].classification === 'Dimension');
  }, [activeTableInfo]);

  const measures = useMemo(() => {
    if (!activeTableInfo) return [];
    return Object.keys(activeTableInfo.schema).filter(h => activeTableInfo.schema[h].classification === 'Measure');
  }, [activeTableInfo]);

  // Set default dimensions/measures when changing table source
  useEffect(() => {
    if (widgetSourceTableId && activeTableInfo) {
      const tblMeasures = Object.keys(activeTableInfo.schema).filter(h => activeTableInfo.schema[h].classification === 'Measure');
      const tblDimensions = Object.keys(activeTableInfo.schema).filter(h => activeTableInfo.schema[h].classification === 'Dimension');
      setSelectedMetric(tblMeasures[0] || '');
      setSelectedGroupBy(tblDimensions[0] || '');
    }
  }, [widgetSourceTableId, activeTableInfo]);

  // Auto recommend chart types
  useEffect(() => {
    if (!selectedGroupBy) {
      setSelectedChartType('kpi');
    } else if (activeTableInfo) {
      const type = activeTableInfo.schema[selectedGroupBy]?.data_type;
      if (type === 'Date') {
        setSelectedChartType('line');
      } else if (type === 'Categorical' || type === 'Text') {
        setSelectedChartType('bar');
      } else {
        setSelectedChartType('bar');
      }
    }
  }, [selectedGroupBy, selectedMetric, activeTableInfo]);

  // Duplicate column name helpers
  const isColumnNameDuplicated = (colName: string): boolean => {
    let count = 0;
    for (const tbl of Object.values(allCleanedTables)) {
      if (tbl.headers.includes(colName)) {
        count++;
        if (count > 1) return true;
      }
    }
    return false;
  };

  const getColumnDisplayName = (colName: string, tableId: string): string => {
    if (isColumnNameDuplicated(colName)) {
      return `${colName} (${tableId})`;
    }
    return colName;
  };

  // Collect all unique categorical dimensions from all tables for Slicer dropdown selection
  const allCategoricalDimensions = useMemo(() => {
    const list: { tableId: string; colName: string }[] = [];
    Object.entries(allCleanedTables).forEach(([tblId, tbl]) => {
      Object.keys(tbl.schema).forEach(col => {
        if (tbl.schema[col].classification === 'Dimension' && tbl.schema[col].data_type === 'Categorical') {
          list.push({ tableId: tblId, colName: col });
        }
      });
    });
    return list;
  }, [allCleanedTables]);

  // Calculate unique values for active slicer columns
  const getSlicerOptions = (tableId: string, colName: string) => {
    const vals = new Set<string>();
    const tbl = allCleanedTables[tableId];
    if (tbl) {
      tbl.rows.forEach(r => {
        const val = String(r[colName] || '').trim();
        if (val) vals.add(val);
      });
    }
    return Array.from(vals).sort();
  };

  // Add Slicer Filter using composite key `tableId::colName`
  const handleAddSlicer = (compositeKey: string) => {
    if (!activeSlicers.includes(compositeKey)) {
      setActiveSlicers(prev => [...prev, compositeKey]);
      setSlicerValues(prev => ({ ...prev, [compositeKey]: '' }));
    }
  };

  const handleRemoveSlicer = (compositeKey: string) => {
    setActiveSlicers(prev => prev.filter(c => c !== compositeKey));
    setSlicerValues(prev => {
      const copy = { ...prev };
      delete copy[compositeKey];
      return copy;
    });
  };

  // Handle Adding Widget
  const handleAddWidget = (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedMetric) return;

    const defaultTitle = selectedGroupBy 
      ? `${selectedAggFunc.toUpperCase()} of ${selectedMetric} by ${selectedGroupBy} (${widgetSourceTableId})`
      : `Total ${selectedMetric} (${widgetSourceTableId})`;

    const newWidget: DashboardWidget = {
      id: Date.now().toString(),
      title: widgetTitle.trim() || defaultTitle,
      sourceTableId: widgetSourceTableId,
      chartType: selectedChartType,
      metric: selectedMetric,
      groupBy: selectedGroupBy,
      aggFunc: selectedAggFunc,
      filterCol: widgetFilterCol,
      filterVal: widgetFilterVal
    };

    setWidgets(prev => [...prev, newWidget]);
    setWidgetTitle('');
    setWidgetFilterCol('');
    setWidgetFilterVal('');
  };

  const deleteWidget = (id: string) => {
    setWidgets(prev => prev.filter(w => w.id !== id));
  };

  // Compute widget data on the fly with dynamic filters
  const getWidgetData = (w: DashboardWidget) => {
    const tbl = allCleanedTables[w.sourceTableId];
    if (!tbl) return { value: 0, suffix: '' };

    // 1. Apply global dashboard slicers (filter rows if column is present in this table)
    let widgetRows = tbl.rows;
    for (const [slicKey, slicVal] of Object.entries(slicerValues)) {
      if (slicVal === '') continue;
      const parts = slicKey.split('::');
      const slicTableId = parts.length > 1 ? parts[0] : null;
      const slicColName = parts.length > 1 ? parts[1] : slicKey;
      
      if (slicTableId) {
        if (tbl.table_id === slicTableId && tbl.headers.includes(slicColName)) {
          widgetRows = widgetRows.filter(r => String(r[slicColName] || '').trim() === slicVal);
        }
      } else {
        if (tbl.headers.includes(slicColName)) {
          widgetRows = widgetRows.filter(r => String(r[slicColName] || '').trim() === slicVal);
        }
      }
    }

    // Filter out total/subtotal rows and mostly empty/stray rows from visualization calculations
    widgetRows = widgetRows.filter(r => {
      // 1. Check if it's a total row
      const hasTotalKeyword = Object.values(r).some(val => {
        if (typeof val === 'string') {
          const lower = val.toLowerCase().trim();
          return lower === 'total' ||
                 lower === 'grand total' ||
                 lower === 'subtotal' ||
                 lower === 'group total' ||
                 lower === 'total/average' ||
                 lower === 'total / average' ||
                 lower.startsWith('total ') ||
                 lower.endsWith(' total') ||
                 lower === 'sum' ||
                 lower === 'group_total';
        }
        return false;
      });
      if (hasTotalKeyword) return false;

      // 2. Check if it's an invalid or mostly empty row (less than 2 non-empty fields)
      const nonEmptyFields = Object.values(r).filter(val => {
        if (val === null || val === undefined) return false;
        if (typeof val === 'string') return val.trim().length > 0;
        return true;
      });
      if (nonEmptyFields.length < 2) return false;

      return true;
    });

    // 2. Apply widget-specific filter
    if (w.filterCol && w.filterVal) {
      widgetRows = widgetRows.filter(r => String(r[w.filterCol] || '').trim() === w.filterVal);
    }

    // 3. Aggregate data
    if (w.chartType === 'kpi' || !w.groupBy) {
      const values = widgetRows.map(r => Number(r[w.metric]) || 0);
      let value = 0;
      if (w.aggFunc === 'sum') {
        value = values.reduce((a, b) => a + b, 0);
      } else if (w.aggFunc === 'avg') {
        value = values.length > 0 ? (values.reduce((a, b) => a + b, 0) / values.length) : 0;
      } else if (w.aggFunc === 'count') {
        value = widgetRows.length;
      }
      return { value, suffix: w.metric };
    }

    const groups: Record<string, number[]> = {};
    widgetRows.forEach(r => {
      const gVal = String(r[w.groupBy] || 'Unclassified').trim();
      const mVal = Number(r[w.metric]) || 0;
      if (!groups[gVal]) groups[gVal] = [];
      groups[gVal].push(mVal);
    });

    const labels = Object.keys(groups).sort();
    const data = labels.map(label => {
      const vals = groups[label];
      if (w.aggFunc === 'sum') {
        return vals.reduce((a, b) => a + b, 0);
      } else if (w.aggFunc === 'avg') {
        return vals.length > 0 ? (vals.reduce((a, b) => a + b, 0) / vals.length) : 0;
      } else {
        return vals.length;
      }
    });

    return { labels, data };
  };

  const formatVal = (v: number) => {
    return v.toLocaleString(undefined, { minimumFractionDigits: 0, maximumFractionDigits: 2 });
  };

  return (
    <div className="grid grid-cols-1 xl:grid-cols-4 gap-6">
      
      {/* Sidebar Panel: Dynamic Slicers drawer + Visual Builder */}
      <div className="xl:col-span-1 space-y-6">
        
        {/* Dynamic Slicers Filter Pane */}
        <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4">
          <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
            <div className="flex items-center gap-1.5">
              <Filter className="w-4 h-4 text-blue-600" />
              <h3 className="text-xs font-bold text-slate-700 uppercase tracking-wider">Dashboard Filters</h3>
            </div>
          </div>

          {/* Slicer Selector */}
          <div className="space-y-1 text-xs">
            <label className="font-bold text-slate-500 block">Add Filter Slicer</label>
            <select
              value=""
              onChange={(e) => {
                if (e.target.value) {
                  handleAddSlicer(e.target.value);
                  e.target.value = '';
                }
              }}
              className="w-full bg-slate-50 border border-slate-200 hover:border-slate-300 rounded-lg p-2 focus:outline-none focus:border-blue-500 font-medium"
            >
              <option value="" disabled>Select categorical column...</option>
              {allCategoricalDimensions
                .filter(d => !activeSlicers.includes(`${d.tableId}::${d.colName}`))
                .map(d => (
                  <option key={`${d.tableId}::${d.colName}`} value={`${d.tableId}::${d.colName}`}>
                    {getColumnDisplayName(d.colName, d.tableId)}
                  </option>
                ))}
            </select>
          </div>

          {/* Active Slicers List */}
          <div className="space-y-4 pt-2 border-t border-slate-100">
            {activeSlicers.length === 0 ? (
              <p className="text-[11px] text-slate-400 italic">No slicers active. Add one above to filter the dashboard.</p>
            ) : (
              activeSlicers.map(compositeKey => {
                const parts = compositeKey.split('::');
                const tableId = parts.length > 1 ? parts[0] : '';
                const col = parts.length > 1 ? parts[1] : compositeKey;
                const opts = getSlicerOptions(tableId, col);
                return (
                  <div key={compositeKey} className="p-3 bg-slate-50 rounded-xl border border-slate-200 space-y-1.5 relative">
                    <button
                      onClick={() => handleRemoveSlicer(compositeKey)}
                      className="absolute top-2.5 right-2.5 text-slate-400 hover:text-rose-600 p-0.5 rounded transition-all"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                    <label className="block text-[11px] font-black text-slate-600 uppercase tracking-wider truncate max-w-[85%]">
                      {getColumnDisplayName(col, tableId)}
                    </label>
                    <select
                      value={slicerValues[compositeKey] || ''}
                      onChange={(e) => setSlicerValues(prev => ({ ...prev, [compositeKey]: e.target.value }))}
                      className="w-full text-xs bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-blue-500 shadow-sm font-semibold"
                    >
                      <option value="">All ({opts.length})</option>
                      {opts.map(o => <option key={o} value={o}>{o}</option>)}
                    </select>
                  </div>
                );
              })
            )}
          </div>
        </div>

        {/* Visualization Builder */}
        <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4">
          <div className="flex items-center gap-2 border-b border-slate-100 pb-3">
            <Sparkles className="w-4.5 h-4.5 text-blue-600" />
            <h2 className="text-sm font-black text-slate-800 tracking-tight">Widget Builder</h2>
          </div>

          <form onSubmit={handleAddWidget} className="space-y-4 text-xs">
            {/* Widget Source Table */}
            <div className="space-y-1.5">
              <label className="font-bold text-slate-600">Source Table</label>
              <select
                value={widgetSourceTableId}
                onChange={(e) => setWidgetSourceTableId(e.target.value)}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
              >
                {tableIds.map(id => (
                  <option key={id} value={id}>{id}</option>
                ))}
              </select>
            </div>

             {/* Metric Selector */}
            <div className="space-y-1.5">
              <label className="font-bold text-slate-600">Metric (Measure)</label>
              <select
                value={selectedMetric}
                onChange={(e) => setSelectedMetric(e.target.value)}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
              >
                {measures.map(m => (
                  <option key={m} value={m}>
                    {getColumnDisplayName(m, widgetSourceTableId)} {activeTableInfo?.semanticMappings?.[m]?.suggested_concept ? `(${activeTableInfo.semanticMappings[m].suggested_concept})` : ''}
                  </option>
                ))}
              </select>
            </div>

            {/* Group By Selector */}
            <div className="space-y-1.5">
              <label className="font-bold text-slate-600">Group By (Dimension)</label>
              <select
                value={selectedGroupBy}
                onChange={(e) => setSelectedGroupBy(e.target.value)}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
              >
                <option value="">None (Single KPI Card)</option>
                {dimensions.map(d => (
                  <option key={d} value={d}>
                    {getColumnDisplayName(d, widgetSourceTableId)} ({activeTableInfo?.schema[d]?.data_type || ''})
                  </option>
                ))}
              </select>
            </div>

            {/* Aggregation */}
            <div className="space-y-1.5">
              <label className="font-bold text-slate-600">Aggregation</label>
              <select
                value={selectedAggFunc}
                onChange={(e) => setSelectedAggFunc(e.target.value as any)}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
              >
                <option value="sum">Sum</option>
                <option value="avg">Average</option>
                <option value="count">Record Count</option>
              </select>
            </div>

            {/* Chart Type Selector */}
            <div className="space-y-1.5">
              <label className="font-bold text-slate-600">Chart Type</label>
              <select
                value={selectedChartType}
                onChange={(e) => setSelectedChartType(e.target.value as any)}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
              >
                <option value="kpi">KPI Card</option>
                <option value="bar">Bar Chart</option>
                <option value="line">Line Chart</option>
                <option value="doughnut">Doughnut Chart</option>
                <option value="pie">Pie Chart</option>
              </select>
            </div>

            {/* Widget Filter (Column value filters) */}
            <div className="space-y-1.5 border-t border-slate-100 pt-3">
              <label className="font-bold text-slate-600">Filter Widget Row (Optional)</label>
              <div className="grid grid-cols-2 gap-2">
                <select
                  value={widgetFilterCol}
                  onChange={(e) => setWidgetFilterCol(e.target.value)}
                  className="bg-slate-50 border border-slate-200 rounded p-1 text-[11px]"
                >
                  <option value="">No Filter</option>
                  {dimensions.map(d => <option key={d} value={d}>{getColumnDisplayName(d, widgetSourceTableId)}</option>)}
                </select>
                <input
                  type="text"
                  placeholder="Value match"
                  value={widgetFilterVal}
                  onChange={(e) => setWidgetFilterVal(e.target.value)}
                  className="bg-slate-50 border border-slate-200 rounded p-1 text-[11px] focus:outline-none"
                />
              </div>
            </div>

            {/* Custom Title */}
            <div className="space-y-1.5 border-t border-slate-100 pt-3">
              <label className="font-bold text-slate-600">Custom Widget Title (Optional)</label>
              <input
                type="text"
                placeholder="e.g. Sales by Product Group"
                value={widgetTitle}
                onChange={(e) => setWidgetTitle(e.target.value)}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
              />
            </div>

            <button
              type="submit"
              className="w-full py-2.5 bg-blue-600 text-white font-extrabold rounded-lg hover:bg-blue-700 transition-all flex items-center justify-center gap-1.5 shadow-md shadow-blue-500/20"
            >
              <Plus className="w-4 h-4" />
              Pin Widget to Dashboard
            </button>
          </form>
        </div>

      </div>

      {/* Widgets Area */}
      <div className="xl:col-span-3 space-y-6">
        
        {/* Dashboard View Mode Selector */}
        <div className="flex flex-wrap items-center justify-between bg-white border border-slate-200 rounded-2xl p-4 shadow-sm gap-4">
          <div className="flex items-center gap-3">
            <div className="flex items-center gap-1.5">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest shrink-0">Dashboard View:</span>
              <div className="flex rounded-lg border border-slate-200 overflow-hidden text-xs shadow-inner">
                <button
                  type="button"
                  onClick={() => setDashboardViewMode('all')}
                  className={`px-3 py-1.5 font-bold transition-all ${
                    dashboardViewMode === 'all' 
                      ? 'bg-blue-600 text-white shadow-sm' 
                      : 'bg-white text-slate-600 hover:bg-slate-50'
                  }`}
                >
                  Multi-Page Combined
                </button>
                <button
                  type="button"
                  onClick={() => setDashboardViewMode('current')}
                  className={`px-3 py-1.5 font-bold transition-all ${
                    dashboardViewMode === 'current' 
                      ? 'bg-blue-600 text-white shadow-sm' 
                      : 'bg-white text-slate-600 hover:bg-slate-50'
                  }`}
                >
                  Page-Specific
                </button>
              </div>
            </div>

            <button
              type="button"
              onClick={() => {
                // Collect all visible chart canvases from .print-zone
                const zone = document.getElementById('dashboard-print-zone');
                if (!zone) { window.print(); return; }
                const cards = zone.querySelectorAll<HTMLElement>('.print-widget-card');
                let cardsHTML = '';
                cards.forEach(card => {
                  const title = card.querySelector('h4')?.innerText || '';
                  const sub = card.querySelector('p')?.innerText || '';
                  const canvas = card.querySelector('canvas');
                  const kpiValue = card.querySelector('.kpi-value');
                  if (kpiValue) {
                    cardsHTML += `<div class="card"><div class="card-header"><h4>${title}</h4><p>${sub}</p></div><div class="kpi">${kpiValue.innerHTML}</div></div>`;
                  } else if (canvas) {
                    const imgSrc = canvas.toDataURL('image/png', 1.0);
                    cardsHTML += `<div class="card"><div class="card-header"><h4>${title}</h4><p>${sub}</p></div><img src="${imgSrc}" /></div>`;
                  } else {
                    cardsHTML += `<div class="card"><div class="card-header"><h4>${title}</h4><p>${sub}</p></div></div>`;
                  }
                });
                const viewLabel = dashboardViewMode === 'all' ? 'Multi-Page Combined Dashboard' : `${activeDashboardPage} Dashboard`;
                const pw = window.open('', '_blank', 'width=1100,height=800');
                if (!pw) return;
                pw.document.write(`<!DOCTYPE html><html><head><title>${viewLabel}</title><style>
                  @page { size: A4 landscape; margin: 12mm 10mm; }
                  * { box-sizing: border-box; margin: 0; padding: 0; }
                  body { font-family: system-ui, sans-serif; background: #fff; color: #0f172a; }
                  h1 { font-size: 14px; font-weight: 800; color: #1e40af; margin-bottom: 16px; padding-bottom: 8px; border-bottom: 2px solid #bfdbfe; }
                  .grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 16px; }
                  .card { border: 1px solid #e2e8f0; border-radius: 12px; padding: 16px; break-inside: avoid; page-break-inside: avoid; background: #fff; }
                  .card-header h4 { font-size: 11px; font-weight: 700; color: #1e293b; margin-bottom: 2px; }
                  .card-header p { font-size: 9px; color: #94a3b8; margin-bottom: 10px; }
                  .card img { width: 100%; max-height: 220px; object-fit: contain; }
                  .kpi { font-size: 28px; font-weight: 900; color: #2563eb; text-align: center; padding: 20px 0; }
                </style></head><body>
                  <h1>${viewLabel}</h1>
                  <div class="grid">${cardsHTML}</div>
                  <script>window.onload = function() { window.print(); }<\/script>
                </body></html>`);
                pw.document.close();
              }}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-slate-700 bg-slate-100 hover:bg-slate-200 border border-slate-200 rounded-lg transition-all shadow-sm no-print"
              title="Save current dashboard view as PDF (charts only, no browser headers)"
            >
              <Printer className="w-3.5 h-3.5 text-slate-600" />
              <span>Export PDF</span>
            </button>
          </div>

          {/* Page Selector Tabs */}
          {dashboardViewMode === 'current' && (
            <div className="flex gap-1.5 overflow-x-auto scrollbar-none items-center">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-wider shrink-0 mr-1">Section:</span>
              {sheetNames.map(sheetName => (
                <button
                  key={sheetName}
                  type="button"
                  onClick={() => setActiveDashboardPage(sheetName)}
                  className={`px-2.5 py-1 text-xs font-bold rounded-lg transition-all border shrink-0 ${
                    activeDashboardPage === sheetName 
                      ? 'bg-blue-50 border-blue-200 text-blue-755' 
                      : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                  }`}
                >
                  {sheetName}
                </button>
              ))}
            </div>
          )}
        </div>

        <div id="dashboard-print-zone" className="print-zone">
        {widgets.length === 0 ? (
          <div className="bg-white border-2 border-dashed border-slate-300 rounded-3xl p-16 text-center space-y-4">
            <div className="w-16 h-16 bg-blue-50 text-blue-600 rounded-2xl mx-auto flex items-center justify-center">
              <Layout className="w-8 h-8" />
            </div>
            <div className="max-w-md mx-auto space-y-1">
              <h3 className="text-base font-extrabold text-slate-800">No Widgets Pinned</h3>
              <p className="text-xs text-slate-500 leading-relaxed">
                Use the left Widget Builder to select a source table, aggregate measures by dimensions, and add visual charts or summary cards to this panel.
              </p>
            </div>
          </div>
        ) : (
          <>
            {dashboardViewMode === 'current' ? (
              // Page-Specific View
              <div>
                {widgets.filter(w => getSheetNameForTable(w.sourceTableId) === activeDashboardPage).length === 0 ? (
                  <div className="bg-white border border-slate-200 rounded-3xl p-12 text-center text-slate-400 italic text-xs">
                    No dashboard widgets pinned for page "{activeDashboardPage}" yet. Build and pin a widget using the left panel.
                  </div>
                ) : (
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-6 print-widget-grid">
                    {widgets.filter(w => getSheetNameForTable(w.sourceTableId) === activeDashboardPage).map(w => {
                      const wData = getWidgetData(w);
                      return (
                        <div key={w.id} className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm flex flex-col justify-between space-y-4 print-widget-card">
                          
                          {/* Header */}
                          <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                            <div>
                              <h4 className="text-xs font-black text-slate-800">{w.title}</h4>
                              <p className="text-[10px] text-slate-400 capitalize flex items-center gap-1 mt-0.5">
                                <Database className="w-3 h-3 text-blue-500" />
                                <span>Source: {w.sourceTableId}</span>
                                <span>•</span>
                                <span>{w.aggFunc}({getColumnDisplayName(w.metric, w.sourceTableId)}) {w.groupBy ? `by ${getColumnDisplayName(w.groupBy, w.sourceTableId)}` : ''}</span>
                              </p>
                            </div>
                            <button
                              onClick={() => deleteWidget(w.id)}
                              className="text-slate-400 hover:text-rose-600 transition-colors p-1.5 hover:bg-rose-50 rounded-lg"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </div>

                          {/* Rendering Content */}
                          <div className="flex-1 flex items-center justify-center min-h-[220px]">
                            {w.chartType === 'kpi' ? (
                              <div className="text-center space-y-1.5 py-6">
                                <span className="text-3xl font-black text-blue-600 tracking-tight kpi-value">
                                  {formatVal((wData as any).value)}
                                </span>
                                <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">
                                  {(wData as any).suffix}
                                </p>
                              </div>
                            ) : (
                              <div className="w-full h-full max-h-[240px]">
                                {w.chartType === 'bar' && (
                                  <Bar
                                    data={{
                                      labels: (wData as any).labels || [],
                                      datasets: [{
                                        label: getColumnDisplayName(w.metric, w.sourceTableId),
                                        data: (wData as any).data || [],
                                        backgroundColor: 'rgba(59, 130, 246, 0.75)',
                                        borderColor: 'rgb(37, 99, 235)',
                                        borderWidth: 1.5,
                                        borderRadius: 6
                                      }]
                                    }}
                                    options={{
                                      responsive: true,
                                      maintainAspectRatio: false,
                                      plugins: { legend: { display: false } },
                                      scales: {
                                        y: { ticks: { font: { size: 9 } } },
                                        x: { ticks: { font: { size: 9 } } }
                                      }
                                    }}
                                  />
                                )}
                                {w.chartType === 'line' && (
                                  <Line
                                    data={{
                                      labels: (wData as any).labels || [],
                                      datasets: [{
                                        label: getColumnDisplayName(w.metric, w.sourceTableId),
                                        data: (wData as any).data || [],
                                        borderColor: 'rgb(59, 130, 246)',
                                        backgroundColor: 'rgba(59, 130, 246, 0.1)',
                                        fill: true,
                                        tension: 0.25,
                                        borderWidth: 2
                                      }]
                                    }}
                                    options={{
                                      responsive: true,
                                      maintainAspectRatio: false,
                                      plugins: { legend: { display: false } },
                                      scales: {
                                        y: { ticks: { font: { size: 9 } } },
                                        x: { ticks: { font: { size: 9 } } }
                                      }
                                    }}
                                  />
                                )}
                                {w.chartType === 'doughnut' && (
                                  <Doughnut
                                    data={{
                                      labels: (wData as any).labels || [],
                                      datasets: [{
                                        data: (wData as any).data || [],
                                        backgroundColor: [
                                          'rgba(59, 130, 246, 0.8)',
                                          'rgba(16, 185, 129, 0.8)',
                                          'rgba(245, 158, 11, 0.8)',
                                          'rgba(139, 92, 246, 0.8)',
                                          'rgba(244, 63, 94, 0.8)',
                                          'rgba(100, 116, 139, 0.8)'
                                        ]
                                      }]
                                    }}
                                    options={{
                                      responsive: true,
                                      maintainAspectRatio: false,
                                      plugins: { 
                                        legend: { 
                                          position: 'right',
                                          labels: { font: { size: 9 } }
                                        } 
                                      }
                                    }}
                                  />
                                )}
                                {w.chartType === 'pie' && (
                                  <Pie
                                    data={{
                                      labels: (wData as any).labels || [],
                                      datasets: [{
                                        data: (wData as any).data || [],
                                        backgroundColor: [
                                          'rgba(59, 130, 246, 0.8)',
                                          'rgba(16, 185, 129, 0.8)',
                                          'rgba(245, 158, 11, 0.8)',
                                          'rgba(139, 92, 246, 0.8)',
                                          'rgba(244, 63, 94, 0.8)'
                                        ]
                                      }]
                                    }}
                                    options={{
                                      responsive: true,
                                      maintainAspectRatio: false,
                                      plugins: { 
                                        legend: { 
                                          position: 'right',
                                          labels: { font: { size: 9 } }
                                        } 
                                      }
                                    }}
                                  />
                                )}
                              </div>
                            )}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            ) : (
              // Multi-Page Combined Sections View
              <div className="space-y-8">
                {sheetNames.map(sheetName => {
                  const sheetWidgets = widgets.filter(w => getSheetNameForTable(w.sourceTableId) === sheetName);
                  if (sheetWidgets.length === 0) return null;
                  
                  return (
                    <div key={sheetName} className="space-y-3 bg-white border border-slate-200 rounded-3xl p-5 shadow-sm">
                      <div className="flex items-center gap-2 border-b border-slate-100 pb-2 mb-4">
                        <Database className="w-4 h-4 text-blue-600" />
                        <h3 className="text-xs font-black text-slate-800 uppercase tracking-widest">{sheetName} Section</h3>
                        <span className="bg-slate-100 text-slate-500 px-2 py-0.5 rounded-full text-[9px] font-bold">
                          {sheetWidgets.length} widgets
                        </span>
                      </div>
                      
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-6 print-widget-grid">
                        {sheetWidgets.map(w => {
                          const wData = getWidgetData(w);
                          return (
                            <div key={w.id} className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm flex flex-col justify-between space-y-4 hover:border-slate-300 transition-all print-widget-card">
                              
                              {/* Header */}
                              <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                                <div>
                                  <h4 className="text-xs font-black text-slate-800">{w.title}</h4>
                                  <p className="text-[10px] text-slate-400 capitalize flex items-center gap-1 mt-0.5">
                                    <Database className="w-3 h-3 text-blue-500" />
                                    <span>{w.aggFunc}({getColumnDisplayName(w.metric, w.sourceTableId)}) {w.groupBy ? `by ${getColumnDisplayName(w.groupBy, w.sourceTableId)}` : ''}</span>
                                  </p>
                                </div>
                                <button
                                  onClick={() => deleteWidget(w.id)}
                                  className="text-slate-400 hover:text-rose-600 transition-colors p-1.5 hover:bg-rose-50 rounded-lg"
                                >
                                  <Trash2 className="w-4 h-4" />
                                </button>
                              </div>

                              {/* Rendering Content */}
                              <div className="flex-1 flex items-center justify-center min-h-[220px]">
                                {w.chartType === 'kpi' ? (
                                  <div className="text-center space-y-1.5 py-6">
                                    <span className="text-3xl font-black text-blue-600 tracking-tight kpi-value">
                                      {formatVal((wData as any).value)}
                                    </span>
                                    <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">
                                      {(wData as any).suffix}
                                    </p>
                                  </div>
                                ) : (
                                  <div className="w-full h-full max-h-[240px]">
                                    {w.chartType === 'bar' && (
                                      <Bar
                                        data={{
                                          labels: (wData as any).labels || [],
                                          datasets: [{
                                            label: getColumnDisplayName(w.metric, w.sourceTableId),
                                            data: (wData as any).data || [],
                                            backgroundColor: 'rgba(59, 130, 246, 0.75)',
                                            borderColor: 'rgb(37, 99, 235)',
                                            borderWidth: 1.5,
                                            borderRadius: 6
                                          }]
                                        }}
                                        options={{
                                          responsive: true,
                                          maintainAspectRatio: false,
                                          plugins: { legend: { display: false } },
                                          scales: {
                                            y: { ticks: { font: { size: 9 } } },
                                            x: { ticks: { font: { size: 9 } } }
                                          }
                                        }}
                                      />
                                    )}
                                    {w.chartType === 'line' && (
                                      <Line
                                        data={{
                                          labels: (wData as any).labels || [],
                                          datasets: [{
                                            label: getColumnDisplayName(w.metric, w.sourceTableId),
                                            data: (wData as any).data || [],
                                            borderColor: 'rgb(59, 130, 246)',
                                            backgroundColor: 'rgba(59, 130, 246, 0.1)',
                                            fill: true,
                                            tension: 0.25,
                                            borderWidth: 2
                                          }]
                                        }}
                                        options={{
                                          responsive: true,
                                          maintainAspectRatio: false,
                                          plugins: { legend: { display: false } },
                                          scales: {
                                            y: { ticks: { font: { size: 9 } } },
                                            x: { ticks: { font: { size: 9 } } }
                                          }
                                        }}
                                      />
                                    )}
                                    {w.chartType === 'doughnut' && (
                                      <Doughnut
                                        data={{
                                          labels: (wData as any).labels || [],
                                          datasets: [{
                                            data: (wData as any).data || [],
                                            backgroundColor: [
                                              'rgba(59, 130, 246, 0.8)',
                                              'rgba(16, 185, 129, 0.8)',
                                              'rgba(245, 158, 11, 0.8)',
                                              'rgba(139, 92, 246, 0.8)',
                                              'rgba(244, 63, 94, 0.8)',
                                              'rgba(100, 116, 139, 0.8)'
                                            ]
                                          }]
                                        }}
                                        options={{
                                          responsive: true,
                                          maintainAspectRatio: false,
                                          plugins: { 
                                            legend: { 
                                              position: 'right',
                                              labels: { font: { size: 9 } }
                                            } 
                                          }
                                        }}
                                      />
                                    )}
                                    {w.chartType === 'pie' && (
                                      <Pie
                                        data={{
                                          labels: (wData as any).labels || [],
                                          datasets: [{
                                            data: (wData as any).data || [],
                                            backgroundColor: [
                                              'rgba(59, 130, 246, 0.8)',
                                              'rgba(16, 185, 129, 0.8)',
                                              'rgba(245, 158, 11, 0.8)',
                                              'rgba(139, 92, 246, 0.8)',
                                              'rgba(244, 63, 94, 0.8)'
                                            ]
                                          }]
                                        }}
                                        options={{
                                          responsive: true,
                                          maintainAspectRatio: false,
                                          plugins: { 
                                            legend: { 
                                              position: 'right',
                                              labels: { font: { size: 9 } }
                                            } 
                                          }
                                        }}
                                      />
                                    )}
                                  </div>
                                )}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </>
        )}
        </div> {/* end print-zone */}
        
      </div>
      
    </div>
  );
};
