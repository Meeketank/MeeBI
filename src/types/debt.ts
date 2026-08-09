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

export interface DashboardWidget {
  id: string;
  title: string;
  sourceTableId: string;
  chartType: 'bar' | 'line' | 'doughnut' | 'pie' | 'kpi';
  metric: string;
  groupBy: string;
  aggFunc: 'sum' | 'avg' | 'count';
  filterCol: string;
  filterVal: string;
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
