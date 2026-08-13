import { SeriesDef, WaterfallStepDef, MetricExpression } from '../utils/metricEngine';

export interface ParsedSheet {
  name: string;
  headers: string[];
  rows: Record<string, any>[];
  numRows: number;
  numCols: number;
  tables?: ParsedSheet[]; // Sub-tables inside a sheet
}

export interface ParsedDebtData {
  Master: ParsedSheet;
  Inputs: ParsedSheet;
  Repayment: ParsedSheet;
  extraSheets?: Record<string, ParsedSheet>;
  fileName: string;
  lastUpdated: string;
}

export interface FilterState {
  searchQuery: string;
  company: string;
  companyType: string;
  consolidation: string;
  bank: string;
  broadCategory: string;
  currency: string;
  category: string;
  facilityType: string;
  facilityType2: string;
  security: string;
  reset: string;
}

export interface PivotConfig {
  rowField: string;
  colField: string;
  valField: string;
  aggFunc: 'sum' | 'avg' | 'count' | 'max' | 'min';
}

export interface KPISummary {
  totalCurrentOsINR: number; // Current O/s - Rs.
  totalCurrentOsUSD: number; // Current USD
  totalSanctionedRs: number; // Sanctioned - Rs.
  totalDisbursedOC: number; // Disbursed - OC
  totalBaseOsINR: number;    // Base O/s - Rs.
  currentWAIR: number;       // Weighted Average Interest Rate Current
  baseWAIR: number;          // Weighted Average Interest Rate Base
  drawalsCurrent: number;    // Drawals in Current
  repaymentsCurrent: number; // Repayment in Current
  totalFacilitiesCount: number;
  distinctBanksCount: number;
  distinctCompaniesCount: number;
}

export interface KpiSubMetric {
  label: string;      // e.g. "MoM", "YTD"
  metric: string;     // column name
  aggFunc: 'sum' | 'avg' | 'count';
  colorMode?: 'auto' | 'positive-green' | 'positive-red'; // auto = negative red, positive green
  // Custom formula support
  isCalculated?: boolean;
  metricB?: string;
  aggFuncB?: 'sum' | 'avg' | 'count';
  constantB?: number;
  operator?: '+' | '-' | '*' | '/';
}

export interface DashboardWidget {
  id: string;
  title: string;
  sourceTableId: string;
  chartType: 'bar' | 'bar_horizontal' | 'bar_stacked' | 'line' | 'area' | 'doughnut' | 'pie' | 'radar' | 'scatter' | 'waterfall' | 'kpi' | 'table';
  groupBy?: string;
  series: SeriesDef[];
  waterfallSteps?: WaterfallStepDef[];
  filterCol?: string;
  filterVal?: string;
  kpiSubMetrics?: { id: string; label: string; expression: MetricExpression }[];
  sourceColumnHint?: string;
  // Legacy / Derived KPI parameters
  metric?: string;
  metric2?: string;
  aggFunc?: string;
  aggFunc2?: string;
  isCalculated?: boolean;
  formulaType?: 'custom_formula' | 'cross_kpi' | 'weighted_average';
  weightMetric?: string;
  crossKpiA?: string;
  crossKpiB?: string;
  hidden?: boolean;
  operator?: string;
  metricB?: string;
  aggFuncB?: string;
  constantB?: number;
}

/** Saved dashboard layout — no data, just widget config + filter state */
export interface DashboardTemplate {
  __FORMAT__: 'MEEBIDASH_V1';
  version: string;
  savedAt: number;
  description?: string;
  widgets: DashboardWidget[];
  activeSlicers: string[];
  slicerValues: Record<string, string>;
  ignoredSheets: Record<string, boolean>;
}

export interface TankWorkspaceData {
  __TANK_FORMAT__: string;
  version: string;
  timestamp: number;
  uploadedFile: any;
  allCleanedTables: Record<string, any>;
  allProfiles: Record<string, any>;
  allTraces: Record<string, any>;
  schemaOverrides: Record<string, any>;
  mappingsApproved: Record<string, any>;
  ignoredSheets: Record<string, boolean>;
  relationships: any[];
  widgets: DashboardWidget[];
  activeSlicers: string[];
  slicerValues: Record<string, string>;
  activeTableId: string;
  activeSheetName: string;
  stage?: 'upload' | 'review_tables' | 'profile_clean' | 'dashboard';
}