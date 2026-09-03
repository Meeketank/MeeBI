import React, { useState, useMemo, useEffect } from 'react';
import { Bar, Line, Doughnut, Pie, Radar, Scatter } from 'react-chartjs-2';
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
  Download,
  FolderOpen,
  ArrowUp,
  ArrowDown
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
  LineElement,
  RadialLinearScale,
  Filler
} from 'chart.js';
import { ExpressionBuilder } from './ExpressionBuilder';
import {
  MetricExpression,
  SeriesDef,
  WaterfallStepDef,
  newExpression,
  newId,
  evaluateExpression,
  computeGroupedSeries,
  computeWaterfall,
  describeExpression,
  parseNumericValue
} from '../utils/metricEngine';

ChartJS.register(
  CategoryScale,
  LinearScale,
  BarElement,
  Title,
  Tooltip,
  Legend,
  ArcElement,
  PointElement,
  LineElement,
  RadialLinearScale,
  Filler
);

import { DashboardWidget } from '../types/debt';

export type ChartKind =
  | 'kpi' | 'bar' | 'bar_horizontal' | 'bar_stacked' | 'line' | 'area'
  | 'doughnut' | 'pie' | 'radar' | 'scatter' | 'waterfall' | 'table';

interface CleanedTable {
  table_id: string;
  headers: string[];
  rows: any[];
  schema: Record<string, { data_type: string; classification: 'Measure' | 'Dimension'; stats?: any; unique_values?: string[] }>;
  semanticMappings?: Record<string, { suggested_concept: string; confidence: number; matched_alias: string; status: string }>;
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
  onSaveTemplate?: () => void;
  onLoadTemplate?: (file: File) => void;
  onCreateCalculatedColumn?: (
    tableId: string,
    colName: string,
    colA: string,
    op: string,
    operandType: 'column' | 'constant',
    colB: string,
    constB: number
  ) => void;
}

const SERIES_COLORS = [
  { bg: 'rgba(59, 130, 246, 0.75)', border: 'rgb(37, 99, 235)' },
  { bg: 'rgba(16, 185, 129, 0.75)', border: 'rgb(5, 150, 105)' },
  { bg: 'rgba(245, 158, 11, 0.75)', border: 'rgb(217, 119, 6)' },
  { bg: 'rgba(139, 92, 246, 0.75)', border: 'rgb(109, 40, 217)' },
  { bg: 'rgba(244, 63, 94, 0.75)', border: 'rgb(190, 18, 60)' },
  { bg: 'rgba(6, 182, 212, 0.75)', border: 'rgb(8, 145, 178)' }
];

const PIE_PALETTE = [
  'rgba(59, 130, 246, 0.8)', 'rgba(16, 185, 129, 0.8)', 'rgba(245, 158, 11, 0.8)',
  'rgba(139, 92, 246, 0.8)', 'rgba(244, 63, 94, 0.8)', 'rgba(100, 116, 139, 0.8)',
  'rgba(6, 182, 212, 0.8)', 'rgba(234, 179, 8, 0.8)'
];

const CHART_TYPE_OPTIONS: { value: ChartKind; label: string }[] = [
  { value: 'kpi', label: 'KPI Card' },
  { value: 'bar', label: 'Bar Chart (Vertical)' },
  { value: 'bar_horizontal', label: 'Bar Chart (Horizontal)' },
  { value: 'bar_stacked', label: 'Bar Chart (Stacked)' },
  { value: 'line', label: 'Line Chart' },
  { value: 'area', label: 'Area Chart' },
  { value: 'doughnut', label: 'Doughnut Chart' },
  { value: 'pie', label: 'Pie Chart' },
  { value: 'radar', label: 'Radar Chart' },
  { value: 'scatter', label: 'Scatter Chart' },
  { value: 'waterfall', label: 'Waterfall Chart (fully custom steps)' },
  { value: 'table', label: 'Derived Table' }
];

export const NoCodeDashboard: React.FC<NoCodeDashboardProps> = ({
  allCleanedTables,
  activeSlicers,
  setActiveSlicers,
  slicerValues,
  setSlicerValues,
  ignoredSheets = {},
  setIgnoredSheets = () => {},
  widgets,
  setWidgets,
  onSaveTemplate,
  onLoadTemplate,
  onCreateCalculatedColumn
}) => {
  const templateFileInputRef = React.useRef<HTMLInputElement>(null);

  const getSheetNameForTable = (tableId: string): string => {
    if (tableId.startsWith('Clubbed_')) return 'Clubbed';
    const match = tableId.match(/^(.*)_Table_\d+$/);
    return match ? match[1] : 'Sheet';
  };

  const validCleanedTables = useMemo(() => {
    const valid: Record<string, CleanedTable> = {};
    Object.entries(allCleanedTables).forEach(([tId, tbl]) => {
      const shName = getSheetNameForTable(tId);
      if (!ignoredSheets[shName] && !ignoredSheets[tId]) valid[tId] = tbl;
    });
    return valid;
  }, [allCleanedTables, ignoredSheets]);

  const tableIds = useMemo(() => Object.keys(validCleanedTables), [validCleanedTables]);

  const sheetsWithTables = useMemo(() => {
    const groups: Record<string, string[]> = {};
    Object.keys(validCleanedTables).forEach(tableId => {
      const sheetName = getSheetNameForTable(tableId);
      if (!groups[sheetName]) groups[sheetName] = [];
      groups[sheetName].push(tableId);
    });
    return groups;
  }, [validCleanedTables]);

  const sheetNames = useMemo(() => Object.keys(sheetsWithTables), [sheetsWithTables]);

  const [dashboardViewMode, setDashboardViewMode] = useState<'current' | 'all'>('all');
  const [activeDashboardPage, setActiveDashboardPage] = useState<string>(sheetNames[0] || '');

  useEffect(() => {
    if (sheetNames.length > 0 && !sheetNames.includes(activeDashboardPage)) {
      setActiveDashboardPage(sheetNames[0]);
    }
  }, [sheetNames, activeDashboardPage]);

  // ---------------- Widget builder form state ----------------
  const [widgetSourceTableId, setWidgetSourceTableId] = useState(tableIds[0] || '');
  const [widgetTitle, setWidgetTitle] = useState('');
  const [selectedGroupBy, setSelectedGroupBy] = useState('');
  const [selectedChartType, setSelectedChartType] = useState<ChartKind>('kpi');
  const [widgetFilterCol, setWidgetFilterCol] = useState('');
  const [widgetFilterVal, setWidgetFilterVal] = useState('');
  const [seriesList, setSeriesList] = useState<SeriesDef[]>([]);
  const [waterfallSteps, setWaterfallSteps] = useState<WaterfallStepDef[]>([]);
  const [kpiSubMetrics, setKpiSubMetrics] = useState<{ id: string; label: string; expression: MetricExpression }[]>([]);
  const [builderMode, setBuilderMode] = useState<'widget' | 'derived_column' | 'calculated_kpi'>('widget');

  // Calculated / Derived KPI builder states
  const [formulaType, setFormulaType] = useState<'custom_formula' | 'cross_kpi' | 'weighted_average'>('custom_formula');
  const [selectedMetric, setSelectedMetric] = useState('');
  const [selectedAggFunc, setSelectedAggFunc] = useState('sum');
  const [calcWeightMetric, setCalcWeightMetric] = useState('');
  const [crossKpiA, setCrossKpiA] = useState('');
  const [crossKpiB, setCrossKpiB] = useState('');
  const [calcOperator, setCalcOperator] = useState('+');
  const [calcMetricB, setCalcMetricB] = useState('');
  const [calcAggB, setCalcAggB] = useState('sum');
  const [calcConstantB, setCalcConstantB] = useState('0');
  const [operandBType, setOperandBType] = useState<'column' | 'constant'>('column');
  const [widgetHidden, setWidgetHidden] = useState(false);

  const isWidgetCalculated = builderMode === 'calculated_kpi';
  const isKpiType = selectedChartType === 'kpi' || isWidgetCalculated;
  const isWaterfallType = selectedChartType === 'waterfall';
  const isGroupedType = !isKpiType && !isWaterfallType;

  useEffect(() => {
    if (tableIds.length > 0 && !tableIds.includes(widgetSourceTableId)) {
      setWidgetSourceTableId(tableIds[0]);
    }
  }, [tableIds, widgetSourceTableId]);

  const activeTableInfo = useMemo(() => allCleanedTables[widgetSourceTableId], [allCleanedTables, widgetSourceTableId]);

  const dimensions = useMemo(() => {
    if (!activeTableInfo) return [];
    return Object.keys(activeTableInfo.schema).filter(h => activeTableInfo.schema[h].classification === 'Dimension');
  }, [activeTableInfo]);

  const measures = useMemo(() => {
    if (!activeTableInfo) return [];
    return Object.keys(activeTableInfo.schema).filter(h => activeTableInfo.schema[h].classification === 'Measure');
  }, [activeTableInfo]);

  const defaultWaterfallSteps = (m: string[]): WaterfallStepDef[] => {
    const col = m[0] || '';
    return [
      { id: newId(), label: 'Opening Balance', kind: 'total', expression: newExpression(col) },
      { id: newId(), label: 'Increase', kind: 'delta', expression: newExpression(col) },
      { id: newId(), label: 'Decrease', kind: 'delta', expression: newExpression(col) },
      { id: newId(), label: 'Closing Balance', kind: 'total', expression: newExpression(col) }
    ];
  };

  // Reset defaults whenever the source table changes
  useEffect(() => {
    if (!widgetSourceTableId || !activeTableInfo) return;
    const m = Object.keys(activeTableInfo.schema).filter(h => activeTableInfo.schema[h].classification === 'Measure');
    const d = Object.keys(activeTableInfo.schema).filter(h => activeTableInfo.schema[h].classification === 'Dimension');
    setSelectedGroupBy(prev => (d.includes(prev) ? prev : d[0] || ''));
    setSeriesList([{ id: newId(), label: 'Series 1', expression: newExpression(m[0] || '') }]);
    setWaterfallSteps(defaultWaterfallSteps(m));
    setWidgetFilterCol('');
    setWidgetFilterVal('');
    setSelectedMetric(m[0] || '');
    setCalcWeightMetric(m[1] || m[0] || '');
    setCalcMetricB(m[0] || '');
  }, [widgetSourceTableId]); // eslint-disable-line react-hooks/exhaustive-deps

  // ---------------- Table resolution (survives reloads AND sheet merges) ----------------
  // Resolves by exact id first, then falls back to "which table actually
  // contains this column", so widgets keep working after a merge/club.
  const resolveTableForWidget = (w: DashboardWidget): CleanedTable | null => {
    if (allCleanedTables[w.sourceTableId]) return allCleanedTables[w.sourceTableId];
    const firstCol = w.series?.[0]?.expression?.terms.find(t => t.kind === 'column')?.column
      || w.waterfallSteps?.[0]?.expression?.terms.find(t => t.kind === 'column')?.column
      || w.metric
      || w.weightMetric;
    if (firstCol) {
      for (const tbl of Object.values(allCleanedTables)) {
        if (tbl.headers.includes(firstCol)) return tbl;
      }
    }
    const sheetPrefix = getSheetNameForTable(w.sourceTableId);
    for (const [tid, tbl] of Object.entries(allCleanedTables)) {
      if (getSheetNameForTable(tid) === sheetPrefix) return tbl;
    }
    return null;
  };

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

  const getColumnDisplayName = (colName: string, tableId: string): string =>
    isColumnNameDuplicated(colName) ? `${colName} (${tableId})` : colName;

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

  const getSlicerOptions = (tableId: string, colName: string) => {
    const vals = new Set<string>();
    const tbl = allCleanedTables[tableId];
    if (tbl) {
      tbl.rows.forEach(r => {
        const v = String(r[colName] || '').trim();
        if (v) vals.add(v);
      });
    }
    return Array.from(vals).sort();
  };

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

  // ---------------- Row filtering: slicers + widget filter + junk-row guard ----------------
  const getFilteredRows = (targetTbl: CleanedTable, wFilterCol?: string, wFilterVal?: string) => {
    let rows = targetTbl.rows;
    for (const [slicKey, slicVal] of Object.entries(slicerValues)) {
      if (slicVal === '') continue;
      const parts = slicKey.split('::');
      const slicTableId = parts.length > 1 ? parts[0] : null;
      const slicColName = parts.length > 1 ? parts[1] : slicKey;
      if (slicTableId) {
        if (targetTbl.table_id === slicTableId && targetTbl.headers.includes(slicColName)) {
          rows = rows.filter(r => String(r[slicColName] || '').trim() === slicVal);
        }
      } else if (targetTbl.headers.includes(slicColName)) {
        rows = rows.filter(r => String(r[slicColName] || '').trim() === slicVal);
      }
    }
    rows = rows.filter(r => {
      const hasTotalKeyword = Object.values(r).some(val => {
        if (typeof val === 'string') {
          const lower = val.toLowerCase().trim();
          return (
            lower === 'total' || lower === 'grand total' || lower === 'subtotal' ||
            lower === 'group total' || lower === 'total/average' || lower === 'total / average' ||
            lower.startsWith('total ') || lower.endsWith(' total') || lower === 'sum' || lower === 'group_total'
          );
        }
        return false;
      });
      if (hasTotalKeyword) return false;
      const nonEmptyFields = Object.values(r).filter(v => v !== null && v !== undefined && (typeof v !== 'string' || v.trim().length > 0));
      return nonEmptyFields.length >= 2;
    });
    if (wFilterCol && wFilterVal) {
      rows = rows.filter(r => String(r[wFilterCol] || '').trim() === wFilterVal);
    }
    return rows;
  };

  // ---------------- Cross-widget KPI resolution (with cycle guard) ----------------
  const computeKpiScalarValue = (widgetId: string, visited: Set<string> = new Set()): number => {
    if (visited.has(widgetId)) return 0;
    const w = widgets.find(x => x.id === widgetId);
    if (!w) return 0;
    visited.add(widgetId);

    if (w.isCalculated) {
      if (w.formulaType === 'cross_kpi') {
        const valA = computeKpiScalarValue(w.crossKpiA || '', visited);
        const valB = computeKpiScalarValue(w.crossKpiB || '', visited);
        const op = w.operator || '+';
        if (op === '+') return valA + valB;
        if (op === '-') return valA - valB;
        if (op === '*') return valA * valB;
        if (op === '/') return valB !== 0 ? valA / valB : 0;
        return valA;
      }

      const tbl = resolveTableForWidget(w);
      if (!tbl) return 0;
      const rows = getFilteredRows(tbl, w.filterCol, w.filterVal);

      if (w.formulaType === 'weighted_average') {
        let rateSum = 0;
        let weightSum = 0;
        let productSum = 0;
        rows.forEach(r => {
          const rateVal = parseNumericValue(r[w.metric || '']);
          const weightVal = parseNumericValue(r[w.weightMetric || '']);
          rateSum += rateVal;
          weightSum += weightVal;
          productSum += rateVal * weightVal;
        });

        const avgRate = rows.length > 0 ? rateSum / rows.length : 0;
        let val = 0;
        if (avgRate > 100) {
          // The rate column contains pre-weighted amounts (e.g. WAI where average is a currency scale)
          // Formule: (SUM(rateCol) / SUM(weightCol)) * 100
          val = weightSum !== 0 ? (rateSum / weightSum) * 100 : 0;
        } else {
          // The rate column contains true rate percentages (e.g. 8.5% or 0.085)
          // Formule: SUM(rate * weight) / SUM(weight)
          val = weightSum !== 0 ? productSum / weightSum : 0;
          if (val > 0 && val < 1.0) {
            val *= 100;
          }
        }
        return val;
      }

      if (w.formulaType === 'custom_formula') {
        const valA = rows.reduce((sum, r) => sum + parseNumericValue(r[w.metric || '']), 0);
        const valB = w.constantB !== undefined ? w.constantB : (w.metricB ? rows.reduce((sum, r) => sum + parseNumericValue(r[w.metricB || '']), 0) : 0);
        const op = w.operator || '+';
        if (op === '+') return valA + valB;
        if (op === '-') return valA - valB;
        if (op === '*') return valA * valB;
        if (op === '/') return valB !== 0 ? valA / valB : 0;
        return valA;
      }
    }

    const tbl = resolveTableForWidget(w);
    if (!tbl) return 0;
    const rows = getFilteredRows(tbl, w.filterCol, w.filterVal);
    const expr = w.series?.[0]?.expression;
    return evaluateExpression(rows, expr, id => computeKpiScalarValue(id, visited));
  };

  const kpiWidgetOptions = useMemo(
    () => widgets.filter(w => w.chartType === 'kpi').map(w => ({ id: w.id, title: w.title })),
    [widgets]
  );
  const aiExecutiveStory = useMemo(() => {
    const tableKeys = Object.keys(allCleanedTables);
    if (tableKeys.length === 0) return null;

    let totalRows = 0;
    let totalCols = 0;
    let totalNumericSum = 0;
    let primaryMeasureCol = '';
    let maxVal = -Infinity;
    let maxRowCat = '';

    tableKeys.forEach(tId => {
      const tbl = allCleanedTables[tId];
      if (!tbl) return;
      totalRows += tbl.rows.length;
      totalCols += tbl.headers.length;

      const numCols = tbl.headers.filter(h => tbl.schema?.[h]?.classification === 'Measure');
      if (numCols.length > 0) {
        primaryMeasureCol = numCols[0];
        tbl.rows.forEach(r => {
          const val = Number(r[primaryMeasureCol]);
          if (!isNaN(val) && isFinite(val)) {
            totalNumericSum += val;
            if (val > maxVal) {
              maxVal = val;
              const catCol = tbl.headers.find(h => tbl.schema?.[h]?.classification === 'Dimension');
              if (catCol) maxRowCat = String(r[catCol] || '');
            }
          }
        });
      }
    });

    return {
      totalTables: tableKeys.length,
      totalRows,
      totalCols,
      totalNumericSum,
      primaryMeasureCol,
      maxVal: maxVal > -Infinity ? maxVal : 0,
      maxRowCat
    };
  }, [allCleanedTables]);

  // ---------------- Widget CRUD ----------------
  const handleAddWidget = (e: React.FormEvent) => {
    e.preventDefault();
    if (isWaterfallType && waterfallSteps.length === 0) return;
    if (!isWaterfallType && !isWidgetCalculated && seriesList.length === 0) return;
    if (isGroupedType && !selectedGroupBy) return;

    let defaultTitle = 'Untitled Widget';
    if (isWidgetCalculated) {
      if (formulaType === 'cross_kpi') {
        const wA = widgets.find(x => x.id === crossKpiA);
        const wB = widgets.find(x => x.id === crossKpiB);
        defaultTitle = `${wA?.title || 'KPI A'} ${calcOperator} ${wB?.title || 'KPI B'}`;
      } else if (formulaType === 'weighted_average') {
        defaultTitle = `Weighted Avg: ${selectedMetric} by ${calcWeightMetric}`;
      } else {
        defaultTitle = `Formula KPI: ${selectedMetric}`;
      }
    } else {
      defaultTitle = isKpiType
        ? describeExpression(seriesList[0]?.expression)
        : isWaterfallType
          ? `Waterfall: ${waterfallSteps.map(s => s.label).join(' → ')}`
          : `${seriesList.map(s => s.label).join(', ')} by ${selectedGroupBy}`;
    }

    const newWidget: DashboardWidget = {
      id: newId(),
      title: widgetTitle.trim() || defaultTitle,
      sourceTableId: widgetSourceTableId,
      chartType: isWidgetCalculated ? 'kpi' : selectedChartType,
      groupBy: isGroupedType ? selectedGroupBy : undefined,
      series: (isWaterfallType || isWidgetCalculated) ? [] : seriesList,
      waterfallSteps: isWaterfallType ? waterfallSteps : undefined,
      filterCol: isWidgetCalculated ? undefined : (widgetFilterCol || undefined),
      filterVal: isWidgetCalculated ? undefined : (widgetFilterVal || undefined),
      kpiSubMetrics: (isKpiType && !isWidgetCalculated && kpiSubMetrics.length > 0) ? kpiSubMetrics : undefined,
      hidden: (isKpiType && widgetHidden) ? true : undefined,
      // Calculated KPI properties
      isCalculated: isWidgetCalculated || undefined,
      formulaType: isWidgetCalculated ? formulaType : undefined,
      metric: isWidgetCalculated ? selectedMetric : undefined,
      weightMetric: (isWidgetCalculated && formulaType === 'weighted_average') ? calcWeightMetric : undefined,
      crossKpiA: (isWidgetCalculated && formulaType === 'cross_kpi') ? crossKpiA : undefined,
      crossKpiB: (isWidgetCalculated && formulaType === 'cross_kpi') ? crossKpiB : undefined,
      operator: (isWidgetCalculated && formulaType !== 'weighted_average') ? calcOperator : undefined,
      metricB: (isWidgetCalculated && formulaType === 'custom_formula' && operandBType === 'column') ? calcMetricB : undefined,
      constantB: (isWidgetCalculated && formulaType === 'custom_formula' && operandBType === 'constant') ? (Number(calcConstantB) || 0) : undefined
    };

    setWidgets(prev => [...prev, newWidget]);
    setWidgetTitle('');
    setWidgetFilterCol('');
    setWidgetFilterVal('');
    setKpiSubMetrics([]);
    setWidgetHidden(false);
  };

  const deleteWidget = (id: string) => setWidgets(prev => prev.filter(w => w.id !== id));

  // ---------------- Derived column builder (unchanged concept, still useful for
  // persisting a computed column onto the underlying table itself) ----------------
  const [calcColName, setCalcColName] = useState('');
  const [calcColA, setCalcColA] = useState('');
  const [calcColOp, setCalcColOp] = useState<'+' | '-' | '*' | '/'>('*');
  const [calcColOperandType, setCalcColOperandType] = useState<'column' | 'constant'>('column');
  const [calcColB, setCalcColB] = useState('');
  const [calcColConstB, setCalcColConstB] = useState('');

  useEffect(() => {
    if (measures.length > 0) {
      setCalcColA(prev => (measures.includes(prev) ? prev : measures[0]));
      setCalcColB(prev => (measures.includes(prev) ? prev : measures[0]));
    }
  }, [measures]);

  const handleBuilderSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (builderMode === 'derived_column') {
      if (onCreateCalculatedColumn && calcColName.trim()) {
        onCreateCalculatedColumn(widgetSourceTableId, calcColName, calcColA, calcColOp, calcColOperandType, calcColB, Number(calcColConstB) || 0);
        setCalcColName('');
        setCalcColConstB('');
      }
    } else {
      handleAddWidget(e);
    }
  };

  // ---------------- Series list editor (bar/line/pie/etc — multi-series support) ----------------
  const addSeries = () => {
    setSeriesList(prev => [...prev, { id: newId(), label: `Series ${prev.length + 1}`, expression: newExpression(measures[0] || '') }]);
  };
  const removeSeries = (id: string) => setSeriesList(prev => (prev.length > 1 ? prev.filter(s => s.id !== id) : prev));
  const updateSeriesLabel = (id: string, label: string) => setSeriesList(prev => prev.map(s => (s.id === id ? { ...s, label } : s)));
  const updateSeriesExpr = (id: string, expression: MetricExpression) => setSeriesList(prev => prev.map(s => (s.id === id ? { ...s, expression } : s)));

  // ---------------- Waterfall step editor ----------------
  const addWaterfallStep = () => {
    setWaterfallSteps(prev => [...prev, { id: newId(), label: `Step ${prev.length + 1}`, kind: 'delta', expression: newExpression(measures[0] || '') }]);
  };
  const removeWaterfallStep = (id: string) => setWaterfallSteps(prev => (prev.length > 1 ? prev.filter(s => s.id !== id) : prev));
  const updateWaterfallStep = (id: string, patch: Partial<WaterfallStepDef>) =>
    setWaterfallSteps(prev => prev.map(s => (s.id === id ? { ...s, ...patch } : s)));
  const moveWaterfallStep = (id: string, dir: -1 | 1) => {
    setWaterfallSteps(prev => {
      const idx = prev.findIndex(s => s.id === id);
      const newIdx = idx + dir;
      if (idx < 0 || newIdx < 0 || newIdx >= prev.length) return prev;
      const copy = [...prev];
      [copy[idx], copy[newIdx]] = [copy[newIdx], copy[idx]];
      return copy;
    });
  };

  // ---------------- KPI sub-metrics editor (MoM / YTD style, also fully custom) ----------------
  const addSubMetric = () => {
    if (kpiSubMetrics.length >= 3) return;
    setKpiSubMetrics(prev => [...prev, { id: newId(), label: '', expression: newExpression(measures[0] || '') }]);
  };
  const removeSubMetric = (id: string) => setKpiSubMetrics(prev => prev.filter(s => s.id !== id));
  const updateSubMetricLabel = (id: string, label: string) => setKpiSubMetrics(prev => prev.map(s => (s.id === id ? { ...s, label } : s)));
  const updateSubMetricExpr = (id: string, expression: MetricExpression) =>
    setKpiSubMetrics(prev => prev.map(s => (s.id === id ? { ...s, expression } : s)));

  const formatVal = (v: number) => v.toLocaleString(undefined, { minimumFractionDigits: 0, maximumFractionDigits: 2 });

  const exportTableCSV = (title: string, groupBy: string, labels: string[], series: any[], seriesData: any) => {
    let csv = `${groupBy},` + series.map(s => `"${s.label}"`).join(',') + '\n';
    labels.forEach((label, idx) => {
      csv += `"${label}",` + series.map(s => (seriesData[s.id]?.[idx] ?? 0).toFixed(2)).join(',') + '\n';
    });
    csv += `"Grand Total",` + series.map(s => {
      const sum = (seriesData[s.id] || []).reduce((a: number, b: number) => a + b, 0);
      return sum.toFixed(2);
    }).join(',') + '\n';

    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `${title.replace(/\s+/g, '_')}_derived_table.csv`;
    link.click();
  };

  // ---------------- Widget rendering ----------------
  const renderWidgetCard = (w: DashboardWidget) => {
    const tbl = resolveTableForWidget(w);
    const rows = tbl ? getFilteredRows(tbl, w.filterCol, w.filterVal) : [];
    const isKPI = w.chartType === 'kpi';
    const isWaterfall = w.chartType === 'waterfall';

    let labels: string[] = [];
    let seriesData: Record<string, number[]> = {};
    if (w.chartType === 'table' || (!isKPI && !isWaterfall)) {
      const res = computeGroupedSeries(rows, w.groupBy || '', w.series, id => computeKpiScalarValue(id));
      labels = res.labels;
      seriesData = res.seriesData;
    }

    let content: React.ReactNode = null;

    if (isKPI) {
      // For calculated KPIs (weighted avg, cross-kpi, custom formula) use the scalar resolver
      const value = w.isCalculated
        ? computeKpiScalarValue(w.id)
        : evaluateExpression(rows, w.series?.[0]?.expression, id => computeKpiScalarValue(id));

      const subVals = (w.kpiSubMetrics || []).map(sub => ({
        label: sub.label,
        value: evaluateExpression(rows, sub.expression, id => computeKpiScalarValue(id))
      }));

      // Build a human-readable description of what this KPI computes
      let kpiDesc = '';
      if (w.isCalculated) {
        if (w.formulaType === 'weighted_average') {
          kpiDesc = `Wtd Avg: ${w.metric} ÷ ${w.weightMetric}`;
        } else if (w.formulaType === 'cross_kpi') {
          const wA = widgets.find(x => x.id === w.crossKpiA);
          const wB = widgets.find(x => x.id === w.crossKpiB);
          kpiDesc = `${wA?.title || 'KPI A'} ${w.operator} ${wB?.title || 'KPI B'}`;
        } else if (w.formulaType === 'custom_formula') {
          kpiDesc = `${w.aggFunc?.toUpperCase() || 'SUM'}(${w.metric}) ${w.operator} ${w.metricB ? `${w.aggFuncB?.toUpperCase() || 'SUM'}(${w.metricB})` : w.constantB ?? 0}`;
        }
      } else {
        kpiDesc = describeExpression(w.series?.[0]?.expression);
      }

      content = (
        <div className="w-full px-2 py-1 space-y-3">
          <div className="text-center">
            <span className="text-4xl font-black text-blue-600 tracking-tight kpi-value leading-none">
              {formatVal(value)}
              {(!w.isCalculated && w.series?.[0]?.expression?.scalePercent) ? '%' : ''}
            </span>
            <p className="text-[9px] font-black text-slate-400 uppercase tracking-widest mt-1">{kpiDesc}</p>
          </div>
          {subVals.length > 0 && (
            <div className={`grid gap-px border border-slate-200 rounded-xl overflow-hidden ${subVals.length === 1 ? 'grid-cols-1' : subVals.length === 2 ? 'grid-cols-2' : 'grid-cols-3'}`}>
              {subVals.map((sub, si) => {
                const isNeg = sub.value < 0;
                return (
                  <div key={si} className="bg-slate-50 px-2 py-2 text-center border-r border-slate-200 last:border-r-0">
                    <p className="text-[9px] font-black text-slate-500 uppercase tracking-wider mb-0.5">{sub.label || `Sub ${si + 1}`}</p>
                    <span className={`text-sm font-black ${isNeg ? 'text-rose-600' : 'text-emerald-600'}`}>
                      {isNeg ? '▼' : '▲'} {formatVal(Math.abs(sub.value))}
                    </span>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      );
    } else if (isWaterfall) {
      const points = computeWaterfall(rows, w.waterfallSteps || [], id => computeKpiScalarValue(id));
      const labels = points.map(p => p.label);
      const floating = points.map(p => [p.rangeStart, p.rangeEnd]);
      const colors = points.map(p =>
        p.kind === 'total' ? 'rgba(59, 130, 246, 0.85)' : p.isIncrease ? 'rgba(16, 185, 129, 0.75)' : 'rgba(244, 63, 94, 0.75)'
      );
      content = (
        <div className="w-full h-full min-h-[220px] max-h-[240px]">
          <Bar
            data={{ labels, datasets: [{ label: w.title, data: floating as any, backgroundColor: colors, borderRadius: 4 }] }}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              plugins: {
                legend: { display: false },
                tooltip: { callbacks: { label: (ctx: any) => ` ${formatVal(points[ctx.dataIndex]?.value ?? 0)}` } }
              },
              scales: { y: { ticks: { font: { size: 9 } } }, x: { ticks: { font: { size: 9 } } } }
            }}
          />
        </div>
      );
    } else {
      const datasets = w.series.map((s, i) => ({
        label: s.label,
        data: seriesData[s.id] || [],
        backgroundColor: w.chartType === 'doughnut' || w.chartType === 'pie' ? PIE_PALETTE : SERIES_COLORS[i % SERIES_COLORS.length].bg,
        borderColor: SERIES_COLORS[i % SERIES_COLORS.length].border,
        borderWidth: 1.5,
        borderRadius: w.chartType.startsWith('bar') ? 6 : undefined,
        fill: w.chartType === 'area',
        tension: 0.25
      }));

      const showLegend = w.series.length > 1 || ['doughnut', 'pie', 'radar'].includes(w.chartType);
      const commonOptions: any = {
        responsive: true,
        maintainAspectRatio: false,
        onClick: (event: any, elements: any, chart: any) => {
          if (elements.length > 0 && w.groupBy) {
            const idx = elements[0].index;
            const label = chart.data.labels?.[idx] as string;
            if (label) {
              setSlicerValues(prev => ({
                ...prev,
                [w.groupBy!]: prev[w.groupBy!] === label ? '' : label
              }));
              setActiveSlicers(prev => (prev.includes(w.groupBy!) ? prev : [...prev, w.groupBy!]));
            }
          }
        },
        onHover: (event: any, chartElement: any) => {
          if (event.native && event.native.target) {
            event.native.target.style.cursor = chartElement[0] ? 'pointer' : 'default';
          }
        },
        plugins: { legend: { display: showLegend, position: 'right', labels: { font: { size: 9 } } } },
        scales: ['doughnut', 'pie', 'radar'].includes(w.chartType)
          ? undefined
          : {
              y: { stacked: w.chartType === 'bar_stacked', ticks: { font: { size: 9 } } },
              x: { stacked: w.chartType === 'bar_stacked', ticks: { font: { size: 9 } } }
            }
      };

      if (w.chartType === 'bar' || w.chartType === 'bar_stacked') {
        content = <Bar data={{ labels, datasets }} options={commonOptions} />;
      } else if (w.chartType === 'bar_horizontal') {
        content = <Bar data={{ labels, datasets }} options={{ ...commonOptions, indexAxis: 'y' }} />;
      } else if (w.chartType === 'line') {
        content = <Line data={{ labels, datasets: datasets.map(d => ({ ...d, fill: false })) }} options={commonOptions} />;
      } else if (w.chartType === 'area') {
        content = <Line data={{ labels, datasets }} options={commonOptions} />;
      } else if (w.chartType === 'doughnut') {
        content = <Doughnut data={{ labels, datasets: [datasets[0]] }} options={commonOptions} />;
      } else if (w.chartType === 'pie') {
        content = <Pie data={{ labels, datasets: [datasets[0]] }} options={commonOptions} />;
      } else if (w.chartType === 'radar') {
        content = <Radar data={{ labels, datasets }} options={commonOptions} />;
      } else if (w.chartType === 'scatter') {
        const scatterDatasets = w.series.map((s, i) => ({
          label: s.label,
          data: (seriesData[s.id] || []).map((v, idx) => ({ x: idx, y: v })),
          backgroundColor: SERIES_COLORS[i % SERIES_COLORS.length].border
        }));
        content = (
          <Scatter
            data={{ datasets: scatterDatasets }}
            options={{
              ...commonOptions,
              scales: { x: { ticks: { callback: (v: any) => labels[v] || v, font: { size: 9 } } }, y: { ticks: { font: { size: 9 } } } }
            }}
          />
        );
      } else if (w.chartType === 'table') {
        const seriesStats = w.series.reduce((acc, s) => {
          const vals = seriesData[s.id] || [];
          const sum = vals.reduce((a, b) => a + b, 0);
          const avg = vals.length > 0 ? sum / vals.length : 0;
          acc[s.id] = { sum, avg };
          return acc;
        }, {} as Record<string, { sum: number; avg: number }>);

        content = (
          <div className="w-full h-full min-h-[220px] max-h-[240px] overflow-auto border border-slate-100 rounded-xl shadow-inner scrollbar-thin">
            <table className="w-full border-collapse text-[10px] text-left">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 sticky top-0 font-bold text-slate-700">
                  <th className="p-2 font-black">{w.groupBy || 'Dimension'}</th>
                  {w.series.map(s => (
                    <th key={s.id} className="p-2 text-right font-black">{s.label}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {labels.map((label, idx) => (
                  <tr key={label} className="border-b border-slate-100 hover:bg-slate-50/70 transition-colors">
                    <td className="p-2 font-semibold text-slate-800">{label}</td>
                    {w.series.map(s => {
                      const val = seriesData[s.id]?.[idx] ?? 0;
                      const avg = seriesStats[s.id]?.avg ?? 0;
                      
                      let cellClass = "p-2 text-right font-mono text-slate-600";
                      if (val > avg) {
                        cellClass = "p-2 text-right font-mono text-emerald-700 bg-emerald-50/60 font-semibold";
                      } else if (val < avg && val !== 0) {
                        cellClass = "p-2 text-right font-mono text-rose-700 bg-rose-50/60 font-semibold";
                      }
                      
                      return (
                        <td key={s.id} className={cellClass}>
                          {formatVal(val)}
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="bg-slate-100/50 border-t-2 border-slate-200 font-bold text-slate-800 sticky bottom-0">
                  <td className="p-2 font-black">Grand Total</td>
                  {w.series.map(s => {
                    const totalVal = (seriesData[s.id] || []).reduce((a: number, b: number) => a + b, 0);
                    return (
                      <td key={s.id} className="p-2 text-right font-mono font-black text-slate-900 bg-slate-100">
                        {formatVal(totalVal)}
                      </td>
                    );
                  })}
                </tr>
              </tfoot>
            </table>
          </div>
        );
      }
      if (w.chartType !== 'table') {
        content = <div className="w-full h-full min-h-[220px] max-h-[240px] flex items-center justify-center">{content}</div>;
      }
    }

    return (
      <div
        key={w.id}
        className={`bg-white border border-slate-200 rounded-2xl p-5 shadow-sm flex flex-col justify-between space-y-4 hover:border-slate-300 transition-all print-widget-card ${
          isKPI ? 'min-h-[160px]' : 'min-h-[300px]'
        }`}
      >
        <div className="flex items-center justify-between border-b border-slate-100 pb-2">
          <div className="min-w-0">
            <h4 className="text-xs font-black text-slate-800 truncate">{w.title}</h4>
            {!tbl && <p className="text-[9px] text-rose-500 font-bold mt-0.5">Source columns not found in any current table</p>}
          </div>
          <div className="flex items-center gap-1 shrink-0">
            {w.chartType === 'table' && tbl && (
              <button
                onClick={() => exportTableCSV(w.title, w.groupBy || 'Dimension', labels, w.series, seriesData)}
                className="text-slate-400 hover:text-indigo-600 transition-colors p-1.5 hover:bg-indigo-50 rounded-lg no-print"
                title="Download CSV"
              >
                <Download className="w-3.5 h-3.5" />
              </button>
            )}
            <button onClick={() => deleteWidget(w.id)} className="text-slate-400 hover:text-rose-600 transition-colors p-1.5 hover:bg-rose-50 rounded-lg no-print shrink-0">
              <Trash2 className="w-4 h-4" />
            </button>
          </div>
        </div>
        <div className="flex-1 flex items-center justify-center">{content}</div>
      </div>
    );
  };

  return (
    <div className="grid grid-cols-1 xl:grid-cols-4 gap-6">
      {/* Sidebar: Slicers + Widget Builder */}
      <div className="xl:col-span-1 space-y-6">
        {/* Dynamic Slicers Filter Pane */}
        <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4">
          <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
            <div className="flex items-center gap-1.5">
              <Filter className="w-4 h-4 text-blue-600" />
              <h3 className="text-xs font-bold text-slate-700 uppercase tracking-wider">Dashboard Filters</h3>
            </div>
          </div>

          <div className="space-y-1 text-xs">
            <label className="font-bold text-slate-500 block">Add Filter Slicer</label>
            <select
              value=""
              onChange={e => {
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
                    <button onClick={() => handleRemoveSlicer(compositeKey)} className="absolute top-2.5 right-2.5 text-slate-400 hover:text-rose-600 p-0.5 rounded transition-all">
                      <X className="w-3.5 h-3.5" />
                    </button>
                    <label className="block text-[11px] font-black text-slate-600 uppercase tracking-wider truncate max-w-[85%]">
                      {getColumnDisplayName(col, tableId)}
                    </label>
                    <select
                      value={slicerValues[compositeKey] || ''}
                      onChange={e => setSlicerValues(prev => ({ ...prev, [compositeKey]: e.target.value }))}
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

        {/* Widget & Formula Builder */}
        <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4">
          <div className="flex items-center gap-2 border-b border-slate-100 pb-3">
            <Sparkles className="w-4.5 h-4.5 text-blue-600 animate-pulse" />
            <h2 className="text-sm font-black text-slate-800 tracking-tight">Widget & Formula Builder</h2>
          </div>

          <form onSubmit={handleBuilderSubmit} className="space-y-4 text-xs">
            <div className="flex bg-slate-100 rounded-xl p-1 shadow-inner gap-1">
              <button
                type="button"
                onClick={() => setBuilderMode('widget')}
                className={`flex-1 py-1.5 rounded-lg text-[10px] font-black uppercase tracking-wider transition-all ${
                  builderMode === 'widget' ? 'bg-white text-slate-800 shadow-sm' : 'text-slate-500 hover:bg-white/40'
                }`}
              >
                Widget
              </button>
              <button
                type="button"
                onClick={() => setBuilderMode('calculated_kpi')}
                className={`flex-1 py-1.5 rounded-lg text-[10px] font-black uppercase tracking-wider transition-all ${
                  builderMode === 'calculated_kpi' ? 'bg-white text-slate-800 shadow-sm' : 'text-slate-500 hover:bg-white/40'
                }`}
              >
                Calculated KPI
              </button>
              {onCreateCalculatedColumn && (
                <button
                  type="button"
                  onClick={() => setBuilderMode('derived_column')}
                  className={`flex-1 py-1.5 rounded-lg text-[10px] font-black uppercase tracking-wider transition-all ${
                    builderMode === 'derived_column' ? 'bg-white text-slate-800 shadow-sm' : 'text-slate-500 hover:bg-white/40'
                  }`}
                >
                  Derived Column
                </button>
              )}
            </div>

            {/* Source Table (shared by both modes) */}
            <div className="space-y-1.5">
              <label className="font-bold text-slate-600">Source Table</label>
              <select
                value={widgetSourceTableId}
                onChange={e => setWidgetSourceTableId(e.target.value)}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
              >
                {tableIds.map(id => <option key={id} value={id}>{id}</option>)}
              </select>
            </div>

            {builderMode === 'derived_column' ? (
              <div className="space-y-4 bg-slate-50/50 p-3 rounded-2xl border border-slate-200/80">
                <div className="space-y-1.5">
                  <label className="font-bold text-slate-600">New Column Name</label>
                  <input
                    type="text"
                    placeholder="e.g. Weighted_Exposure"
                    value={calcColName}
                    onChange={e => setCalcColName(e.target.value)}
                    className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500 font-semibold"
                    required
                  />
                </div>
                <div className="space-y-1.5">
                  <label className="font-bold text-slate-600">Column A (Measure)</label>
                  <select value={calcColA} onChange={e => setCalcColA(e.target.value)} className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:outline-none">
                    {measures.map(m => <option key={m} value={m}>{m}</option>)}
                  </select>
                </div>
                <div className="space-y-1.5 text-center">
                  <label className="font-bold text-slate-600 block text-left">Math Operation</label>
                  <div className="flex justify-center gap-2">
                    {(['*', '/', '+', '-'] as const).map(op => (
                      <button
                        key={op}
                        type="button"
                        onClick={() => setCalcColOp(op)}
                        className={`w-9 h-9 rounded-lg text-sm font-black transition-all ${
                          calcColOp === op ? 'bg-purple-600 text-white shadow shadow-purple-500/20 scale-105' : 'bg-white border border-slate-200 text-slate-600 hover:bg-slate-50'
                        }`}
                      >
                        {op === '*' ? '×' : op === '/' ? '÷' : op}
                      </button>
                    ))}
                  </div>
                </div>
                <div className="space-y-1.5">
                  <label className="font-bold text-slate-600">Operate With</label>
                  <select value={calcColOperandType} onChange={e => setCalcColOperandType(e.target.value as any)} className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:outline-none font-semibold">
                    <option value="column">Another Column</option>
                    <option value="constant">Constant Value</option>
                  </select>
                </div>
                <div className="space-y-1.5">
                  {calcColOperandType === 'column' ? (
                    <>
                      <label className="font-bold text-slate-600">Column B</label>
                      <select value={calcColB} onChange={e => setCalcColB(e.target.value)} className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:outline-none">
                        {measures.map(m => <option key={m} value={m}>{m}</option>)}
                      </select>
                    </>
                  ) : (
                    <>
                      <label className="font-bold text-slate-600">Constant Value</label>
                      <input
                        type="number"
                        step="any"
                        placeholder="e.g. 0.01"
                        value={calcColConstB}
                        onChange={e => setCalcColConstB(e.target.value)}
                        className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500 font-semibold"
                        required
                      />
                    </>
                  )}
                </div>
              </div>
            ) : builderMode === 'calculated_kpi' ? (
              <div className="space-y-4 bg-slate-50/50 p-3 rounded-2xl border border-slate-200/80">
                {/* Formula Type Selection */}
                <div className="space-y-1.5">
                  <label className="font-bold text-slate-600">Calculated Formula Type</label>
                  <select
                    value={formulaType}
                    onChange={e => setFormulaType(e.target.value as any)}
                    className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500 font-semibold"
                  >
                    <option value="custom_formula">Single KPI Math Formula</option>
                    <option value="cross_kpi">Cross-KPI Arithmetic Operation</option>
                    <option value="weighted_average">Weighted Average Cost (e.g. Debt Rate)</option>
                  </select>
                </div>

                {formulaType === 'weighted_average' ? (
                  <div className="space-y-3">
                    {/* Rate Column */}
                    <div className="space-y-1.5">
                      <label className="font-bold text-slate-600">Rate Column (e.g. ROI / Interest Rate)</label>
                      <select
                        value={selectedMetric}
                        onChange={e => setSelectedMetric(e.target.value)}
                        className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:outline-none"
                      >
                        {measures.map(m => (
                          <option key={m} value={m}>{m}</option>
                        ))}
                      </select>
                    </div>

                    {/* Weight Column */}
                    <div className="space-y-1.5">
                      <label className="font-bold text-slate-600">Weight Column (e.g. Current Outstanding)</label>
                      <select
                        value={calcWeightMetric}
                        onChange={e => setCalcWeightMetric(e.target.value)}
                        className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:outline-none"
                      >
                        {measures.map(m => (
                          <option key={m} value={m}>{m}</option>
                        ))}
                      </select>
                    </div>
                  </div>
                ) : formulaType === 'cross_kpi' ? (
                  <div className="space-y-3">
                    {/* Operand A (KPI) */}
                    <div className="space-y-1.5">
                      <label className="font-bold text-slate-600">First KPI (Operand A)</label>
                      <select
                        value={crossKpiA}
                        onChange={e => setCrossKpiA(e.target.value)}
                        className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:outline-none"
                      >
                        <option value="" disabled>Select a KPI...</option>
                        {widgets.filter(w => w.chartType === 'kpi').map(w => (
                          <option key={w.id} value={w.id}>{w.title}</option>
                        ))}
                      </select>
                    </div>

                    {/* Operator */}
                    <div className="space-y-1.5 text-center">
                      <label className="font-bold text-slate-600 block text-left">Math Operation</label>
                      <div className="flex justify-center gap-2">
                        {(['+', '-', '*', '/'] as const).map(op => (
                          <button
                            key={op}
                            type="button"
                            onClick={() => setCalcOperator(op)}
                            className={`w-9 h-9 rounded-lg text-sm font-black transition-all ${
                              calcOperator === op
                                ? 'bg-blue-600 text-white shadow shadow-blue-500/30 scale-105'
                                : 'bg-white border border-slate-200 text-slate-600 hover:bg-slate-50'
                            }`}
                          >
                            {op}
                          </button>
                        ))}
                      </div>
                    </div>

                    {/* Operand B (KPI) */}
                    <div className="space-y-1.5">
                      <label className="font-bold text-slate-600">Second KPI (Operand B)</label>
                      <select
                        value={crossKpiB}
                        onChange={e => setCrossKpiB(e.target.value)}
                        className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:outline-none"
                      >
                        <option value="" disabled>Select a KPI...</option>
                        {widgets.filter(w => w.chartType === 'kpi').map(w => (
                          <option key={w.id} value={w.id}>{w.title}</option>
                        ))}
                      </select>
                    </div>
                  </div>
                ) : (
                  <div className="space-y-3">
                    {/* Operand A Column & Aggregation */}
                    <div className="grid grid-cols-2 gap-2">
                      <div className="space-y-1">
                        <label className="font-bold text-slate-500 text-[10px]">Column A</label>
                        <select
                          value={selectedMetric}
                          onChange={e => setSelectedMetric(e.target.value)}
                          className="w-full bg-white border border-slate-200 rounded p-1 text-[11px]"
                        >
                          {measures.map(m => (
                            <option key={m} value={m}>{m}</option>
                          ))}
                        </select>
                      </div>
                      <div className="space-y-1">
                        <label className="font-bold text-slate-500 text-[10px]">Aggregation A</label>
                        <select
                          value={selectedAggFunc}
                          onChange={e => setSelectedAggFunc(e.target.value as any)}
                          className="w-full bg-white border border-slate-200 rounded p-1 text-[11px]"
                        >
                          <option value="sum">Sum</option>
                          <option value="avg">Avg</option>
                          <option value="count">Count</option>
                        </select>
                      </div>
                    </div>

                    {/* Operator */}
                    <div className="space-y-1.5 text-center">
                      <label className="font-bold text-slate-600 block text-left">Math Operation</label>
                      <div className="flex justify-center gap-2">
                        {(['+', '-', '*', '/'] as const).map(op => (
                          <button
                            key={op}
                            type="button"
                            onClick={() => setCalcOperator(op)}
                            className={`w-9 h-9 rounded-lg text-sm font-black transition-all ${
                              calcOperator === op
                                ? 'bg-blue-600 text-white shadow shadow-blue-500/30 scale-105'
                                : 'bg-white border border-slate-200 text-slate-600 hover:bg-slate-50'
                            }`}
                          >
                            {op}
                          </button>
                        ))}
                      </div>
                    </div>

                    {/* Operand B type */}
                    <div className="space-y-1.5">
                      <label className="font-bold text-slate-600">Compare With</label>
                      <div className="flex gap-2">
                        <button
                          type="button"
                          onClick={() => setOperandBType('column')}
                          className={`flex-1 py-1 rounded border text-[10px] font-bold transition-all ${
                            operandBType === 'column'
                              ? 'bg-slate-800 text-white border-slate-800 shadow-sm'
                              : 'bg-white text-slate-600 hover:bg-slate-50'
                          }`}
                        >
                          Another Column
                        </button>
                        <button
                          type="button"
                          onClick={() => setOperandBType('constant')}
                          className={`flex-1 py-1 rounded border text-[10px] font-bold transition-all ${
                            operandBType === 'constant'
                              ? 'bg-slate-800 text-white border-slate-800 shadow-sm'
                              : 'bg-white text-slate-600 hover:bg-slate-50'
                          }`}
                        >
                          Constant Value
                        </button>
                      </div>
                    </div>

                    {operandBType === 'column' ? (
                      <div className="grid grid-cols-2 gap-2 bg-white p-2 rounded-lg border border-slate-100 shadow-sm">
                        <div className="space-y-1">
                          <label className="font-bold text-slate-500 text-[10px]">Column B</label>
                          <select
                            value={calcMetricB}
                            onChange={e => setCalcMetricB(e.target.value)}
                            className="w-full bg-slate-50 border border-slate-200 rounded p-1 text-[11px]"
                          >
                            {measures.map(m => (
                              <option key={m} value={m}>{m}</option>
                            ))}
                          </select>
                        </div>
                        <div className="space-y-1">
                          <label className="font-bold text-slate-500 text-[10px]">Aggregation B</label>
                          <select
                            value={calcAggB}
                            onChange={e => setCalcAggB(e.target.value as any)}
                            className="w-full bg-slate-50 border border-slate-200 rounded p-1 text-[11px]"
                          >
                            <option value="sum">Sum</option>
                            <option value="avg">Avg</option>
                            <option value="count">Count</option>
                          </select>
                        </div>
                      </div>
                    ) : (
                      <div className="space-y-1 bg-white p-2 rounded-lg border border-slate-100 shadow-sm">
                        <label className="font-bold text-slate-500 text-[10px] block">Constant Value</label>
                        <input
                          type="number"
                          step="any"
                          placeholder="e.g. 100"
                          value={calcConstantB}
                          onChange={e => setCalcConstantB(e.target.value)}
                          className="w-full bg-slate-50 border border-slate-200 rounded p-1 text-[11px]"
                          required
                        />
                      </div>
                    )}
                  </div>
                )}

                {/* Hide KPI Option */}
                <div className="flex items-center gap-2 pt-2 border-t border-slate-100">
                  <input
                    type="checkbox"
                    id="widgetHidden"
                    checked={widgetHidden}
                    onChange={e => setWidgetHidden(e.target.checked)}
                    className="rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                  />
                  <label htmlFor="widgetHidden" className="font-bold text-slate-600 select-none">
                    Hide KPI from Dashboard Layout (Use as intermediate calculation)
                  </label>
                </div>
              </div>
            ) : (
              <>
                {/* Chart Type */}
                <div className="space-y-1.5">
                  <label className="font-bold text-slate-600">Chart Type</label>
                  <select
                    value={selectedChartType}
                    onChange={e => setSelectedChartType(e.target.value as ChartKind)}
                    className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
                  >
                    {CHART_TYPE_OPTIONS.map(o => <option key={o.value} value={o.value}>{o.label}</option>)}
                  </select>
                </div>

                {/* Group By (only for grouped charts) */}
                {isGroupedType && (
                  <div className="space-y-1.5">
                    <label className="font-bold text-slate-600">Group By (Dimension)</label>
                    <select
                      value={selectedGroupBy}
                      onChange={e => setSelectedGroupBy(e.target.value)}
                      className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
                    >
                      {dimensions.map(d => (
                        <option key={d} value={d}>
                          {getColumnDisplayName(d, widgetSourceTableId)} ({activeTableInfo?.schema[d]?.data_type || ''})
                        </option>
                      ))}
                    </select>
                  </div>
                )}

                {/* KPI: single expression */}
                {isKpiType && (
                  <div className="space-y-1.5">
                    <label className="font-bold text-slate-600">KPI Value = any combination of columns</label>
                    <ExpressionBuilder
                      measures={measures}
                      value={seriesList[0]?.expression || newExpression(measures[0] || '')}
                      onChange={expr => setSeriesList([{ id: seriesList[0]?.id || newId(), label: 'Value', expression: expr }])}
                      widgetRefOptions={kpiWidgetOptions}
                      allowWidgetRef
                    />
                    <p className="text-[9px] text-slate-400 leading-relaxed">
                      Examples: <span className="font-mono">SUM(Outstanding) ÷ SUM(Weight) × 100</span> for a weighted rate,
                      or <span className="font-mono">[Widget A] − [Widget B]</span> to compare two existing KPI cards.
                    </p>
                  </div>
                )}

                {/* Grouped charts: multi-series, each with its own expression */}
                {isGroupedType && (
                  <div className="space-y-2 border-t border-slate-100 pt-3">
                    <div className="flex items-center justify-between">
                      <label className="font-bold text-slate-600">Series (each can mix multiple columns)</label>
                      <button type="button" onClick={addSeries} className="text-[10px] font-bold text-blue-600 hover:text-blue-700 flex items-center gap-0.5">
                        <PlusCircle className="w-3 h-3" /> Add Series
                      </button>
                    </div>
                    {seriesList.map((s, idx) => (
                      <div key={s.id} className="bg-slate-50 rounded-lg p-2.5 space-y-2 border border-slate-200">
                        <div className="flex items-center justify-between gap-2">
                          <input
                            type="text"
                            value={s.label}
                            onChange={e => updateSeriesLabel(s.id, e.target.value)}
                            placeholder={`Series ${idx + 1} label`}
                            className="flex-1 bg-white border border-slate-200 rounded p-1.5 text-[11px] font-semibold focus:outline-none"
                          />
                          {seriesList.length > 1 && (
                            <button type="button" onClick={() => removeSeries(s.id)} className="text-slate-400 hover:text-rose-500">
                              <X className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </div>
                        <ExpressionBuilder measures={measures} value={s.expression} onChange={expr => updateSeriesExpr(s.id, expr)} compact allowPercent={false} />
                      </div>
                    ))}
                  </div>
                )}

                {/* Waterfall: fully custom ordered steps */}
                {isWaterfallType && (
                  <div className="space-y-2 border-t border-slate-100 pt-3">
                    <div className="flex items-center justify-between">
                      <label className="font-bold text-slate-600">Waterfall Steps (in order)</label>
                      <button type="button" onClick={addWaterfallStep} className="text-[10px] font-bold text-blue-600 hover:text-blue-700 flex items-center gap-0.5">
                        <PlusCircle className="w-3 h-3" /> Add Step
                      </button>
                    </div>
                    <p className="text-[9px] text-slate-400 leading-relaxed">
                      "Total" steps are absolute anchors (e.g. Opening / Closing balance). "Delta" steps move the running total up or down
                      and can themselves be any combination of columns — e.g. <span className="font-mono">SUM(Drawals) − SUM(Fees)</span>.
                    </p>
                    {waterfallSteps.map((step, idx) => (
                      <div key={step.id} className="bg-slate-50 rounded-lg p-2.5 space-y-2 border border-slate-200">
                        <div className="flex items-center justify-between gap-1.5">
                          <span className="text-[9px] font-black text-slate-400 w-4 shrink-0">{idx + 1}</span>
                          <input
                            type="text"
                            value={step.label}
                            onChange={e => updateWaterfallStep(step.id, { label: e.target.value })}
                            placeholder="Step label"
                            className="flex-1 bg-white border border-slate-200 rounded p-1.5 text-[11px] font-semibold focus:outline-none"
                          />
                          <select
                            value={step.kind}
                            onChange={e => updateWaterfallStep(step.id, { kind: e.target.value as 'total' | 'delta' })}
                            className="bg-white border border-slate-200 rounded p-1 text-[10px] font-bold"
                          >
                            <option value="delta">Delta</option>
                            <option value="total">Total</option>
                          </select>
                          <div className="flex flex-col gap-0.5 shrink-0">
                            <button type="button" onClick={() => moveWaterfallStep(step.id, -1)} disabled={idx === 0} className="text-slate-400 hover:text-blue-600 disabled:opacity-30">
                              <ArrowUp className="w-3 h-3" />
                            </button>
                            <button type="button" onClick={() => moveWaterfallStep(step.id, 1)} disabled={idx === waterfallSteps.length - 1} className="text-slate-400 hover:text-blue-600 disabled:opacity-30">
                              <ArrowDown className="w-3 h-3" />
                            </button>
                          </div>
                          {waterfallSteps.length > 1 && (
                            <button type="button" onClick={() => removeWaterfallStep(step.id)} className="text-slate-400 hover:text-rose-500 shrink-0">
                              <X className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </div>
                        <ExpressionBuilder measures={measures} value={step.expression} onChange={expr => updateWaterfallStep(step.id, { expression: expr })} compact allowPercent={false} />
                      </div>
                    ))}
                  </div>
                )}

                {/* KPI Sub-metrics (MoM/YTD style) */}
                {isKpiType && (
                  <div className="space-y-2 border-t border-slate-100 pt-3">
                    <div className="flex items-center justify-between">
                      <label className="font-bold text-slate-600">Sub-Metrics (MoM / YTD, optional)</label>
                      {kpiSubMetrics.length < 3 && (
                        <button type="button" onClick={addSubMetric} className="text-[10px] font-bold text-blue-600 hover:text-blue-700 flex items-center gap-0.5">
                          <PlusCircle className="w-3 h-3" /> Add
                        </button>
                      )}
                    </div>
                    {kpiSubMetrics.map((sub, idx) => (
                      <div key={sub.id} className="bg-slate-50 rounded-lg p-2.5 space-y-2 border border-slate-200">
                        <div className="flex items-center justify-between gap-2">
                          <input
                            type="text"
                            placeholder="Label (e.g. MoM, YTD)"
                            value={sub.label}
                            onChange={e => updateSubMetricLabel(sub.id, e.target.value)}
                            className="flex-1 bg-white border border-slate-200 rounded p-1.5 text-[11px] font-semibold focus:outline-none"
                          />
                          <button type="button" onClick={() => removeSubMetric(sub.id)} className="text-slate-400 hover:text-rose-500">
                            <X className="w-3.5 h-3.5" />
                          </button>
                        </div>
                        <ExpressionBuilder measures={measures} value={sub.expression} onChange={expr => updateSubMetricExpr(sub.id, expr)} compact allowPercent={false} />
                      </div>
                    ))}
                  </div>
                )}

                {isKpiType && (
                  <div className="flex items-center gap-2 pt-2 border-t border-slate-100">
                    <input
                      type="checkbox"
                      id="stdWidgetHidden"
                      checked={widgetHidden}
                      onChange={e => setWidgetHidden(e.target.checked)}
                      className="rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                    />
                    <label htmlFor="stdWidgetHidden" className="font-bold text-slate-600 select-none">
                      Hide KPI from Dashboard Layout (Use as intermediate calculation)
                    </label>
                  </div>
                )}

                {/* Widget-level row filter */}
                <div className="space-y-1.5 border-t border-slate-100 pt-3">
                  <label className="font-bold text-slate-600">Filter Widget Row (Optional)</label>
                  <div className="grid grid-cols-2 gap-2">
                    <select value={widgetFilterCol} onChange={e => setWidgetFilterCol(e.target.value)} className="bg-slate-50 border border-slate-200 rounded p-1 text-[11px]">
                      <option value="">No Filter</option>
                      {dimensions.map(d => <option key={d} value={d}>{getColumnDisplayName(d, widgetSourceTableId)}</option>)}
                    </select>
                    <input
                      type="text"
                      placeholder="Value match"
                      value={widgetFilterVal}
                      onChange={e => setWidgetFilterVal(e.target.value)}
                      className="bg-slate-50 border border-slate-200 rounded p-1 text-[11px] focus:outline-none"
                    />
                  </div>
                </div>

                <div className="space-y-1.5 border-t border-slate-100 pt-3">
                  <label className="font-bold text-slate-600">Custom Widget Title (Optional)</label>
                  <input
                    type="text"
                    placeholder="e.g. Sales by Product Group"
                    value={widgetTitle}
                    onChange={e => setWidgetTitle(e.target.value)}
                    className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
                  />
                </div>
              </>
            )}

            <button
              type="submit"
              className={`w-full py-2.5 text-white font-extrabold rounded-lg transition-all flex items-center justify-center gap-1.5 shadow-md ${
                builderMode === 'derived_column' ? 'bg-purple-600 hover:bg-purple-700 shadow-purple-500/20' : 'bg-blue-600 hover:bg-blue-700 shadow-blue-500/20'
              }`}
            >
              {builderMode === 'derived_column' ? (
                <>
                  <PlusCircle className="w-4 h-4" /> Create Column in Table
                </>
              ) : (
                <>
                  <Plus className="w-4 h-4" /> Pin Widget to Dashboard
                </>
              )}
            </button>
          </form>
        </div>
      </div>

      {/* Widgets Area */}
      <div className="xl:col-span-3 space-y-6">
        {/* AI Storytelling Executive Insights Banner */}
        {aiExecutiveStory && (
          <div className="bg-gradient-to-r from-slate-900 via-indigo-950 to-blue-950 text-white rounded-2xl p-5 shadow-xl border border-indigo-500/20 relative overflow-hidden">
            <div className="absolute right-0 top-0 translate-x-4 -translate-y-4 w-48 h-48 bg-blue-500/10 rounded-full blur-2xl pointer-events-none" />
            <div className="flex items-center gap-2 mb-3">
              <span className="p-1.5 bg-indigo-500/20 text-indigo-300 rounded-lg border border-indigo-400/30"><Sparkles className="w-4 h-4 animate-pulse" /></span>
              <h3 className="font-extrabold text-sm tracking-wide text-indigo-100 uppercase">AI Natural Language Insights & Data Storytelling</h3>
              <span className="text-[10px] bg-indigo-500/30 text-indigo-200 px-2 py-0.5 rounded-full font-bold border border-indigo-400/20 ml-auto">Automated PowerBI Story</span>
            </div>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs">
              <div className="bg-white/5 backdrop-blur-md rounded-xl p-3 border border-white/10 space-y-1">
                <p className="text-[10px] text-indigo-300 font-bold uppercase">Workspace Volume</p>
                <p className="text-base font-black text-white">{aiExecutiveStory.totalRows.toLocaleString()} Records across {aiExecutiveStory.totalTables} Table(s)</p>
                <p className="text-[10px] text-slate-300">Cleaned & profiled with {aiExecutiveStory.totalCols} active attributes.</p>
              </div>
              <div className="bg-white/5 backdrop-blur-md rounded-xl p-3 border border-white/10 space-y-1">
                <p className="text-[10px] text-indigo-300 font-bold uppercase">Aggregate Portfolio Exposure</p>
                <p className="text-base font-black text-emerald-400">₹{aiExecutiveStory.totalNumericSum.toLocaleString('en-IN', { maximumFractionDigits: 2 })}</p>
                <p className="text-[10px] text-slate-300">Computed for primary measure ({aiExecutiveStory.primaryMeasureCol || 'Numeric Value'}).</p>
              </div>
              <div className="bg-white/5 backdrop-blur-md rounded-xl p-3 border border-white/10 space-y-1">
                <p className="text-[10px] text-indigo-300 font-bold uppercase">Peak Value Concentration</p>
                <p className="text-base font-black text-amber-300">{aiExecutiveStory.maxRowCat || 'Top Driver'}</p>
                <p className="text-[10px] text-slate-300">Max single entry: ₹{aiExecutiveStory.maxVal.toLocaleString('en-IN', { maximumFractionDigits: 2 })}</p>
              </div>
            </div>
          </div>
        )}

        <div className="flex flex-wrap items-center justify-between bg-white border border-slate-200 rounded-2xl p-4 shadow-sm gap-4">
          <div className="flex items-center gap-3">
            <div className="flex items-center gap-1.5">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest shrink-0">Dashboard View:</span>
              <div className="flex rounded-lg border border-slate-200 overflow-hidden text-xs shadow-inner">
                <button
                  type="button"
                  onClick={() => setDashboardViewMode('all')}
                  className={`px-3 py-1.5 font-bold transition-all ${dashboardViewMode === 'all' ? 'bg-blue-600 text-white shadow-sm' : 'bg-white text-slate-600 hover:bg-slate-50'}`}
                >
                  Multi-Page Combined
                </button>
                <button
                  type="button"
                  onClick={() => setDashboardViewMode('current')}
                  className={`px-3 py-1.5 font-bold transition-all ${dashboardViewMode === 'current' ? 'bg-blue-600 text-white shadow-sm' : 'bg-white text-slate-600 hover:bg-slate-50'}`}
                >
                  Page-Specific
                </button>
              </div>
            </div>

            <button
              type="button"
              onClick={() => {
                const zone = document.getElementById('dashboard-print-zone');
                if (!zone) { window.print(); return; }
                const cards = zone.querySelectorAll<HTMLElement>('.print-widget-card');
                let cardsHTML = '';
                cards.forEach(card => {
                  const title = card.querySelector('h4')?.innerText || '';
                  const canvas = card.querySelector('canvas');
                  const kpiValue = card.querySelector('.kpi-value');
                  if (kpiValue) {
                    cardsHTML += `<div class="card"><div class="card-header"><h4>${title}</h4></div><div class="kpi">${kpiValue.innerHTML}</div></div>`;
                  } else if (canvas) {
                    const imgSrc = canvas.toDataURL('image/png', 1.0);
                    cardsHTML += `<div class="card"><div class="card-header"><h4>${title}</h4></div><img src="${imgSrc}" /></div>`;
                  } else {
                    cardsHTML += `<div class="card"><div class="card-header"><h4>${title}</h4></div></div>`;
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
                  .card-header h4 { font-size: 11px; font-weight: 700; color: #1e293b; margin-bottom: 10px; }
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
              title="Save current dashboard view as PDF"
            >
              <Printer className="w-3.5 h-3.5 text-slate-600" />
              <span>Export PDF</span>
            </button>

            <button
              type="button"
              onClick={onSaveTemplate}
              disabled={!onSaveTemplate || widgets.length === 0}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-emerald-700 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-lg transition-all shadow-sm no-print disabled:opacity-40 disabled:cursor-not-allowed"
              title="Save dashboard layout as a template (no data — just widget config)"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Save Layout</span>
            </button>

            <button
              type="button"
              onClick={() => templateFileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-violet-700 bg-violet-50 hover:bg-violet-100 border border-violet-200 rounded-lg transition-all shadow-sm no-print"
              title="Load a saved template onto the current data"
            >
              <FolderOpen className="w-3.5 h-3.5" />
              <span>Load Layout</span>
            </button>
            <input
              ref={templateFileInputRef}
              type="file"
              accept=".meebidash,.json"
              className="hidden"
              onChange={e => {
                const f = e.target.files?.[0];
                if (f && onLoadTemplate) onLoadTemplate(f);
                e.target.value = '';
              }}
            />
          </div>

          {dashboardViewMode === 'current' && (
            <div className="flex gap-1.5 overflow-x-auto scrollbar-none items-center">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-wider shrink-0 mr-1">Section:</span>
              {sheetNames.map(sheetName => (
                <button
                  key={sheetName}
                  type="button"
                  onClick={() => setActiveDashboardPage(sheetName)}
                  className={`px-2.5 py-1 text-xs font-bold rounded-lg transition-all border shrink-0 ${
                    activeDashboardPage === sheetName ? 'bg-blue-50 border-blue-200 text-blue-700' : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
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
                  Use the left Widget Builder to pick a source table, build a custom formula from any combination of columns, and pin KPIs,
                  charts, or fully custom waterfalls to this panel.
                </p>
              </div>
            </div>
          ) : dashboardViewMode === 'current' ? (
            (() => {
              const pageWidgets = widgets.filter(w => getSheetNameForTable(w.sourceTableId) === activeDashboardPage && !w.hidden);
              if (pageWidgets.length === 0) {
                return (
                  <div className="bg-white border border-slate-200 rounded-3xl p-12 text-center text-slate-400 italic text-xs">
                    No dashboard widgets pinned for page "{activeDashboardPage}" yet. Build and pin a widget using the left panel.
                  </div>
                );
              }
              const kpis = pageWidgets.filter(w => w.chartType === 'kpi');
              const charts = pageWidgets.filter(w => w.chartType !== 'kpi');
              return (
                <div className="space-y-6">
                  {kpis.length > 0 && <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6">{kpis.map(w => renderWidgetCard(w))}</div>}
                  {charts.length > 0 && <div className="grid grid-cols-1 md:grid-cols-2 gap-6 print-widget-grid">{charts.map(w => renderWidgetCard(w))}</div>}
                </div>
              );
            })()
          ) : (
            <div className="space-y-8">
              {sheetNames.map(sheetName => {
                const sheetWidgets = widgets.filter(w => getSheetNameForTable(w.sourceTableId) === sheetName && !w.hidden);
                if (sheetWidgets.length === 0) return null;
                const sheetKpis = sheetWidgets.filter(w => w.chartType === 'kpi');
                const sheetCharts = sheetWidgets.filter(w => w.chartType !== 'kpi');
                return (
                  <div key={sheetName} className="space-y-4 bg-white border border-slate-200 rounded-3xl p-5 shadow-sm">
                    <div className="flex items-center gap-2 border-b border-slate-100 pb-2 mb-2">
                      <Database className="w-4 h-4 text-blue-600" />
                      <h3 className="text-xs font-black text-slate-800 uppercase tracking-widest">{sheetName} Section</h3>
                      <span className="bg-slate-100 text-slate-500 px-2 py-0.5 rounded-full text-[9px] font-bold">{sheetWidgets.length} widgets</span>
                    </div>
                    {sheetKpis.length > 0 && <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6">{sheetKpis.map(w => renderWidgetCard(w))}</div>}
                    {sheetCharts.length > 0 && <div className="grid grid-cols-1 md:grid-cols-2 gap-6 print-widget-grid">{sheetCharts.map(w => renderWidgetCard(w))}</div>}
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
