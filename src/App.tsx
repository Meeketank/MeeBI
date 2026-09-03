import React, { useState, useMemo, useEffect, useRef } from 'react';
import { MasterDataViewer } from './components/MasterDataViewer';
import { PivotBuilder } from './components/PivotBuilder';
import { NoCodeDashboard } from './components/NoCodeDashboard';
import { cleanTableName } from './utils/formatters';
import { processFileClientSide, profileTableClientSide } from './utils/clientProfiler';
import {
  Upload,
  FileSpreadsheet,
  AlertCircle,
  Database,
  Check,
  X,
  ArrowRight,
  Play,
  Settings,
  CheckCircle,
  HelpCircle,
  Sparkles,
  RefreshCw,
  LayoutGrid,
  TrendingUp,
  Table,
  Trash2,
  Download,
  FolderOpen,
  Eye,
  EyeOff,
  Save,
  RotateCcw
} from 'lucide-react';
import { ParsedSheet, DashboardWidget, TankWorkspaceData, DashboardTemplate } from './types/debt';

interface CleanedTable {
  table_id: string;
  headers: string[];
  rows: any[];
  schema: Record<string, { data_type: string, classification: 'Measure' | 'Dimension', stats?: any, unique_values?: string[] }>;
  semanticMappings?: Record<string, { suggested_concept: string, confidence: number, matched_alias: string, status: string }>;
  range?: string;
  mergedCells?: Array<{ startRow: number; startCol: number; endRow: number; endCol: number }>;
}
const API_BASE = (import.meta as any).env.VITE_API_BASE || ((import.meta as any).env.DEV ? 'http://localhost:8000/api' : '/api');

export function App() {
  const [loading, setLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [isDragging, setIsDragging] = useState(false);

  // Core Pipeline States
  const [uploadedFile, setUploadedFile] = useState<any>(null); // Results from /api/upload
  const [selectedTable, setSelectedTable] = useState<any>(null); // Active table previewed in review stage
  const [allCleanedTables, setAllCleanedTables] = useState<Record<string, CleanedTable>>({});
  const [allProfiles, setAllProfiles] = useState<Record<string, any>>({}); // table_id -> { schema, semantic_mappings }
  const [allTraces, setAllTraces] = useState<Record<string, any>>({}); // table_id -> traces
  const [activeTableId, setActiveTableId] = useState<string>(''); // Currently selected table page in dashboard
  const [activeSheetName, setActiveSheetName] = useState<string>(''); // Currently selected sheet/page name
  const [relationships, setRelationships] = useState<any[]>([]); // Table links
  const [stage, setStage] = useState<'upload' | 'review_tables' | 'profile_clean' | 'dashboard'>('upload');

  // Manual column data type overrides: table_id -> colName -> override
  const [schemaOverrides, setSchemaOverrides] = useState<Record<string, Record<string, { data_type: string, classification: 'Measure' | 'Dimension' }>>>({});
  // Accept/Reject states for semantic mapping recommendations: table_id -> colName -> approved
  const [mappingsApproved, setMappingsApproved] = useState<Record<string, Record<string, boolean>>>({});

  // Ignored sheets/pages for graphical visualization: sheetName -> boolean
  const [ignoredSheets, setIgnoredSheets] = useState<Record<string, boolean>>({});
  // Dashboard widgets list
  const [widgets, setWidgets] = useState<DashboardWidget[]>([]);
  // Session Feedback Toast
  const [sessionToast, setSessionToast] = useState<string | null>(null);

  const tankFileInputRef = useRef<HTMLInputElement>(null);

  const [activeTab, setActiveTab] = useState<string>('explorer');
  const [globalSearch, setGlobalSearch] = useState<string>('');

  // Global slicers state shared between dashboard and explorer
  const [activeSlicers, setActiveSlicers] = useState<string[]>([]);
  const [slicerValues, setSlicerValues] = useState<Record<string, string>>({});

  // Clubbed Dashboard Modal states
  const [showClubbedModal, setShowClubbedModal] = useState(false);
  const [clubLeftTable, setClubLeftTable] = useState('');
  const [clubLeftCol, setClubLeftCol] = useState('');
  const [clubRightTable, setClubRightTable] = useState('');
  const [clubRightCol, setClubRightCol] = useState('');

  // 1. LocalStorage Rehydration on mount
  useEffect(() => {
    try {
      const saved = localStorage.getItem('debt_mgmt_session_v1');
      if (saved) {
        const parsed: TankWorkspaceData = JSON.parse(saved);
        if (parsed && parsed.allCleanedTables && Object.keys(parsed.allCleanedTables).length > 0) {
          if (parsed.uploadedFile) setUploadedFile(parsed.uploadedFile);
          if (parsed.allCleanedTables) setAllCleanedTables(parsed.allCleanedTables);
          if (parsed.allProfiles) setAllProfiles(parsed.allProfiles);
          if (parsed.allTraces) setAllTraces(parsed.allTraces);
          if (parsed.stage) setStage(parsed.stage);
          if (parsed.activeTableId) setActiveTableId(parsed.activeTableId);
          if (parsed.activeSheetName) setActiveSheetName(parsed.activeSheetName);
          if (parsed.relationships) setRelationships(parsed.relationships);
          if (parsed.schemaOverrides) setSchemaOverrides(parsed.schemaOverrides);
          if (parsed.mappingsApproved) setMappingsApproved(parsed.mappingsApproved);
          if (parsed.ignoredSheets) setIgnoredSheets(parsed.ignoredSheets);
          if (parsed.widgets) setWidgets(parsed.widgets);
          if (parsed.activeSlicers) setActiveSlicers(parsed.activeSlicers);
          if (parsed.slicerValues) setSlicerValues(parsed.slicerValues);
        }
      }
    } catch (e) {
      console.warn('Failed to rehydrate session from LocalStorage:', e);
    }
  }, []);

  // 2. LocalStorage Auto-Save
  useEffect(() => {
    if (stage === 'upload' && Object.keys(allCleanedTables).length === 0) return;
    try {
      const sessionState: TankWorkspaceData = {
        __TANK_FORMAT__: "PRIVATE_TANK_V1",
        version: "1.0",
        timestamp: Date.now(),
        uploadedFile,
        allCleanedTables,
        allProfiles,
        allTraces,
        schemaOverrides,
        mappingsApproved,
        ignoredSheets,
        relationships,
        widgets,
        activeSlicers,
        slicerValues,
        activeTableId,
        activeSheetName
      };
      localStorage.setItem('debt_mgmt_session_v1', JSON.stringify(sessionState));
    } catch (err) {
      console.warn('LocalStorage save failed:', err);
    }
  }, [
    uploadedFile,
    allCleanedTables,
    allProfiles,
    allTraces,
    stage,
    activeTableId,
    activeSheetName,
    relationships,
    schemaOverrides,
    mappingsApproved,
    ignoredSheets,
    widgets,
    activeSlicers,
    slicerValues
  ]);

  const handleCreateCalculatedColumn = (tableId: string, colName: string, colA: string, op: string, operandType: 'column' | 'constant', colB: string, constB: number) => {
    if (!tableId || !colName.trim() || !colA) return;
    setAllCleanedTables(prev => {
      const targetTable = prev[tableId];
      if (!targetTable) return prev;

      const newHeaders = [...targetTable.headers];
      const name = colName.trim();
      if (!newHeaders.includes(name)) {
        newHeaders.push(name);
      }

      const newRows = targetTable.rows.map(r => {
        const valA = Number(r[colA]) || 0;
        const valB = operandType === 'column' ? (Number(r[colB]) || 0) : constB;
        let result = 0;
        if (op === '+') result = valA + valB;
        else if (op === '-') result = valA - valB;
        else if (op === '*') result = valA * valB;
        else if (op === '/') result = valB !== 0 ? valA / valB : 0;

        return {
          ...r,
          [name]: result
        };
      });

      const newSchema = {
        ...targetTable.schema,
        [name]: {
          data_type: 'Numeric',
          classification: 'Measure' as const
        }
      };

      return {
        ...prev,
        [tableId]: {
          ...targetTable,
          headers: newHeaders,
          rows: newRows,
          schema: newSchema
        }
      };
    });

    setSessionToast(`Calculated column "${colName}" successfully created and appended to ${tableId}!`);
    setTimeout(() => setSessionToast(null), 3000);
  };

  // ---------------- Smart Widget Column Remapping ----------------
  // After loading a .tank or .meebidash, widgets may have stale sourceTableIds.
  // This function re-maps each widget to the first table containing the widget's columns.
  const remapWidgetColumns = (loadedWidgets: DashboardWidget[], tables: Record<string, CleanedTable>): DashboardWidget[] => {
    const allTableIds = Object.keys(tables);
    return loadedWidgets.map(w => {
      // Collect all column references from this widget
      const colCandidates: string[] = [];
      if (w.metric) colCandidates.push(w.metric);
      if (w.weightMetric) colCandidates.push(w.weightMetric);
      if (w.metricB) colCandidates.push(w.metricB);
      if (w.series) {
        w.series.forEach(s => {
          s.expression?.terms?.forEach(t => {
            if (t.kind === 'column' && t.column) colCandidates.push(t.column);
          });
        });
      }
      if (w.waterfallSteps) {
        w.waterfallSteps.forEach(step => {
          step.expression?.terms?.forEach(t => {
            if (t.kind === 'column' && t.column) colCandidates.push(t.column);
          });
        });
      }

      // If the widget's current table already exists and has one of the columns — keep it
      if (tables[w.sourceTableId]) {
        const existingHeaders = tables[w.sourceTableId].headers;
        const hasAny = colCandidates.some(c => existingHeaders.includes(c));
        if (hasAny || colCandidates.length === 0) return w;
      }

      // Otherwise search all tables for the first one containing the most column candidates
      let bestTableId = w.sourceTableId;
      let bestScore = 0;
      for (const tid of allTableIds) {
        const headers = tables[tid].headers;
        const score = colCandidates.filter(c => headers.includes(c)).length;
        if (score > bestScore) {
          bestScore = score;
          bestTableId = tid;
        }
      }

      return bestScore > 0 ? { ...w, sourceTableId: bestTableId } : w;
    });
  };

  // ---------------- Auto Clean & Proceed (background) ----------------
  // Called after upload+profiling. Tries to call /api/clean. If backend is unavailable,
  // falls back to raw rows directly.
  const autoCleanAndProceed = async (
    uploadData: any,
    profiles: Record<string, any>
  ) => {
    setLoading(true);
    setSessionToast('Auto-cleaning data in background...');

    const allTables: any[] = [];
    Object.values(uploadData.tables as Record<string, any[]>).forEach(tables => allTables.push(...tables));

    const cleanedTablesDict: Record<string, CleanedTable> = {};
    const newTraces: Record<string, any> = {};

    await Promise.all(
      allTables.map(async (table) => {
        const tableId = table.table_id;
        const profileResult = profiles[tableId];
        const finalSchema = profileResult ? { ...profileResult.schema } : {};

        try {
          const cleanRes = await fetch(`${API_BASE}/clean`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              headers: table.headers,
              rows: table.all_rows,
              schema_definition: finalSchema
            })
          });
          if (cleanRes.ok) {
            const cleanData = await cleanRes.json();
            cleanedTablesDict[tableId] = {
              table_id: tableId,
              headers: table.headers,
              rows: cleanData.cleaned_rows,
              schema: finalSchema,
              semanticMappings: profileResult?.semantic_mappings,
              range: table.range
            };
            newTraces[tableId] = cleanData.traces;
            return;
          }
        } catch {
          // Backend unavailable — fall through to raw row fallback
        }

        // Fallback: use raw rows without cleaning
        cleanedTablesDict[tableId] = {
          table_id: tableId,
          headers: table.headers,
          rows: table.all_rows || [],
          schema: finalSchema,
          semanticMappings: profileResult?.semantic_mappings,
          range: table.range
        };
      })
    );

    setAllCleanedTables(cleanedTablesDict);
    setAllTraces(newTraces);

    const firstSheet = Object.keys(uploadData.tables)[0];
    if (firstSheet) {
      setActiveSheetName(firstSheet);
      const firstTable = (uploadData.tables[firstSheet] as any[])?.[0]?.table_id || '';
      setActiveTableId(firstTable);
    } else if (allTables.length > 0) {
      setActiveTableId(allTables[0].table_id);
    }

    setStage('dashboard');
    setActiveTab('explorer');
    setSessionToast('Data loaded! Table view is ready.');
    setTimeout(() => setSessionToast(null), 4000);
    setLoading(false);
  };

  // Export Dashboard Template (.meebidash) — layout only, no data
  const handleSaveDashboardTemplate = () => {
    try {
      const template: DashboardTemplate = {
        __FORMAT__: 'MEEBIDASH_V1',
        version: '1.0',
        savedAt: Date.now(),
        description: uploadedFile?.filename ? `Dashboard layout from ${uploadedFile.filename}` : 'MeeBI Dashboard Layout',
        widgets,
        activeSlicers,
        slicerValues,
        ignoredSheets
      };
      const blob = new Blob([JSON.stringify(template, null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      const baseName = uploadedFile?.filename ? uploadedFile.filename.replace(/\.[^/.]+$/, '') : 'MeeBI';
      link.href = url;
      link.download = `${baseName}_DashboardLayout.meebidash`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
      setSessionToast('Dashboard layout saved as .meebidash!');
      setTimeout(() => setSessionToast(null), 4000);
    } catch (err: any) {
      setErrorMsg(`Failed to save dashboard layout: ${err.message}`);
    }
  };

  // Load Dashboard Template (.meebidash) — applies layout onto current data (no data change)
  const handleLoadDashboardTemplate = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const content = e.target?.result as string;
        const parsed: DashboardTemplate = JSON.parse(content);
        if (parsed?.__FORMAT__ === 'MEEBIDASH_V1') {
          const remapped = parsed.widgets
            ? remapWidgetColumns(parsed.widgets, allCleanedTables)
            : [];
          setWidgets(remapped);
          if (parsed.activeSlicers) setActiveSlicers(parsed.activeSlicers);
          if (parsed.slicerValues) setSlicerValues(parsed.slicerValues);
          if (parsed.ignoredSheets) setIgnoredSheets(parsed.ignoredSheets);
          setSessionToast('Dashboard layout loaded! Widgets auto-remapped to your current data columns.');
          setTimeout(() => setSessionToast(null), 5000);
        } else {
          throw new Error('Invalid .meebidash file format');
        }
      } catch (err: any) {
        setErrorMsg(`Failed to load dashboard layout: ${err.message}`);
      }
    };
    reader.readAsText(file);
  };

  const handleExportTankFile = () => {
    try {
      const data: TankWorkspaceData = {
        __TANK_FORMAT__: "PRIVATE_TANK_V1",
        version: "1.0",
        timestamp: Date.now(),
        uploadedFile,
        allCleanedTables,
        allProfiles,
        allTraces,
        schemaOverrides,
        mappingsApproved,
        ignoredSheets,
        relationships,
        widgets,
        activeSlicers,
        slicerValues,
        activeTableId,
        activeSheetName
      };
      const jsonString = JSON.stringify(data, null, 2);
      const blob = new Blob([jsonString], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      const baseName = uploadedFile?.filename ? uploadedFile.filename.replace(/\.[^/.]+$/, "") : "Data_Analytics";
      link.href = url;
      link.download = `${baseName}_PrivateWorkspace.tank`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);

      setSessionToast('Saved private workbench (.tank) successfully!');
      setTimeout(() => setSessionToast(null), 4000);
    } catch (err: any) {
      setErrorMsg(`Exporting .tank file failed: ${err.message}`);
    }
  };

  // Import Private Workbench (.tank file)
  const handleLoadTankFile = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const content = e.target?.result as string;
        const parsed: TankWorkspaceData = JSON.parse(content);
        if (parsed && (parsed.__TANK_FORMAT__ === "PRIVATE_TANK_V1" || parsed.allCleanedTables)) {
          if (parsed.uploadedFile) setUploadedFile(parsed.uploadedFile);
          if (parsed.allCleanedTables) setAllCleanedTables(parsed.allCleanedTables);
          if (parsed.allProfiles) setAllProfiles(parsed.allProfiles);
          if (parsed.allTraces) setAllTraces(parsed.allTraces);
          if (parsed.relationships) setRelationships(parsed.relationships || []);
          if (parsed.schemaOverrides) setSchemaOverrides(parsed.schemaOverrides || {});
          if (parsed.mappingsApproved) setMappingsApproved(parsed.mappingsApproved || {});
          if (parsed.ignoredSheets) setIgnoredSheets(parsed.ignoredSheets || {});
          const remapped = (parsed.widgets && parsed.allCleanedTables)
            ? remapWidgetColumns(parsed.widgets, parsed.allCleanedTables)
            : (parsed.widgets || []);
          setWidgets(remapped);
          if (parsed.activeSlicers) setActiveSlicers(parsed.activeSlicers || []);
          if (parsed.slicerValues) setSlicerValues(parsed.slicerValues || {});

          const tables = Object.keys(parsed.allCleanedTables || {});
          const targetId = parsed.activeTableId || tables[0] || '';
          setActiveTableId(targetId);
          setActiveSheetName(parsed.activeSheetName || 'Sheet');
          setStage('dashboard');
          setActiveTab('explorer');
          setErrorMsg(null);

          setSessionToast('Loaded Private Workbench (.tank) file!');
          setTimeout(() => setSessionToast(null), 4000);
        } else {
          throw new Error('Invalid .tank workbench file format');
        }
      } catch (err: any) {
        setErrorMsg(`Failed to load .tank file: ${err.message}`);
      }
    };
    reader.readAsText(file);
  };

  // Clear Session & Reset
  const handleClearSession = () => {
    localStorage.removeItem('debt_mgmt_session_v1');
    setUploadedFile(null);
    setSelectedTable(null);
    setAllCleanedTables({});
    setAllProfiles({});
    setAllTraces({});
    setActiveTableId('');
    setActiveSheetName('');
    setRelationships([]);
    setSchemaOverrides({});
    setMappingsApproved({});
    setIgnoredSheets({});
    setWidgets([]);
    setActiveSlicers([]);
    setSlicerValues({});
    setStage('upload');
    setErrorMsg(null);
  };

  // ── Blank Analytics Workbook ──────────────────────────────────────────────
  // Creates an empty workspace with a single blank table so the user can
  // start building a dashboard from scratch (like "New Workbook" in Excel).
  const handleCreateBlankAnalytics = () => {
    const blankTableId = 'Blank_Sheet1_T1';
    const blankTable: CleanedTable = {
      table_id: blankTableId,
      headers: ['Column A', 'Column B', 'Column C', 'Column D', 'Column E'],
      rows: Array.from({ length: 20 }, (_, i) => ({
        'Column A': '',
        'Column B': '',
        'Column C': '',
        'Column D': '',
        'Column E': '',
      })),
      schema: {
        'Column A': { data_type: 'Text', classification: 'Dimension' },
        'Column B': { data_type: 'Numeric', classification: 'Measure' },
        'Column C': { data_type: 'Numeric', classification: 'Measure' },
        'Column D': { data_type: 'Text', classification: 'Dimension' },
        'Column E': { data_type: 'Numeric', classification: 'Measure' },
      },
      range: 'A1:E20',
    };
    setAllCleanedTables({ [blankTableId]: blankTable });
    setActiveTableId(blankTableId);
    setActiveSheetName('Sheet1');
    setWidgets([]);
    setRelationships([]);
    setStage('dashboard');
    setActiveTab('explorer');
    setSessionToast('Blank analytics workbook created! Double-click any cell to edit.');
    setTimeout(() => setSessionToast(null), 5000);
  };

  // ── Column & Schema management callbacks (for MasterDataViewer) ───────────
  const handleCellEdit = (rowIndex: number, colName: string, newValue: string) => {
    setAllCleanedTables(prev => {
      const tbl = prev[activeTableId];
      if (!tbl) return prev;
      const newRows = [...tbl.rows];
      if (newRows[rowIndex] !== undefined) {
        newRows[rowIndex] = { ...newRows[rowIndex], [colName]: newValue };
      }
      return { ...prev, [activeTableId]: { ...tbl, rows: newRows } };
    });
  };

  const handleSchemaOverride = (colName: string, dataType: string, classification: 'Measure' | 'Dimension') => {
    setAllCleanedTables(prev => {
      const tbl = prev[activeTableId];
      if (!tbl) return prev;
      return {
        ...prev,
        [activeTableId]: {
          ...tbl,
          schema: { ...tbl.schema, [colName]: { data_type: dataType, classification } }
        }
      };
    });
    setSchemaOverrides(prev => ({
      ...prev,
      [activeTableId]: {
        ...(prev[activeTableId] || {}),
        [colName]: { data_type: dataType, classification }
      }
    }));
    setSessionToast(`Column "${colName}" type set to ${dataType} (${classification})`);
    setTimeout(() => setSessionToast(null), 3000);
  };

  const handleAddColumn = (position: 'left' | 'right', nearColName: string, newName: string) => {
    const name = newName.trim() || 'NewCol';
    setAllCleanedTables(prev => {
      const tbl = prev[activeTableId];
      if (!tbl) return prev;
      const idx = tbl.headers.indexOf(nearColName);
      if (idx < 0) return prev;
      const newHeaders = [...tbl.headers];
      const insertAt = position === 'left' ? idx : idx + 1;
      newHeaders.splice(insertAt, 0, name);
      const newRows = tbl.rows.map(r => ({ ...r, [name]: '' }));
      const newSchema = { ...tbl.schema, [name]: { data_type: 'Text', classification: 'Dimension' as const } };
      return { ...prev, [activeTableId]: { ...tbl, headers: newHeaders, rows: newRows, schema: newSchema } };
    });
    setSessionToast(`Column "${name}" inserted ${position} of "${nearColName}"`);
    setTimeout(() => setSessionToast(null), 3000);
  };

  const handleDeleteColumn = (colName: string) => {
    setAllCleanedTables(prev => {
      const tbl = prev[activeTableId];
      if (!tbl) return prev;
      const newHeaders = tbl.headers.filter(h => h !== colName);
      const newRows = tbl.rows.map(r => { const copy = { ...r }; delete copy[colName]; return copy; });
      const newSchema = { ...tbl.schema }; delete newSchema[colName];
      return { ...prev, [activeTableId]: { ...tbl, headers: newHeaders, rows: newRows, schema: newSchema } };
    });
    setSessionToast(`Column "${colName}" deleted.`);
    setTimeout(() => setSessionToast(null), 3000);
  };

  const handleRenameColumn = (oldName: string, newName: string) => {
    if (!oldName || !newName || oldName === newName) return;
    setAllCleanedTables(prev => {
      const tbl = prev[activeTableId];
      if (!tbl) return prev;
      const newHeaders = tbl.headers.map(h => h === oldName ? newName : h);
      const newRows = tbl.rows.map(r => {
        const copy = { ...r };
        if (oldName in copy) {
          copy[newName] = copy[oldName];
          delete copy[oldName];
        }
        return copy;
      });
      const newSchema = { ...tbl.schema };
      if (oldName in newSchema) {
        newSchema[newName] = newSchema[oldName];
        delete newSchema[oldName];
      }
      return {
        ...prev,
        [activeTableId]: {
          ...tbl,
          headers: newHeaders,
          rows: newRows,
          schema: newSchema
        }
      };
    });
    setSessionToast(`Column renamed from "${oldName}" to "${newName}"`);
    setTimeout(() => setSessionToast(null), 3000);
  };

  const handleAppendRows = (count: number) => {
    setAllCleanedTables(prev => {
      const tbl = prev[activeTableId];
      if (!tbl) return prev;
      const newEmptyRows = Array.from({ length: count }, () => {
        const emptyRow: Record<string, string> = {};
        tbl.headers.forEach(h => {
          emptyRow[h] = '';
        });
        return emptyRow;
      });
      const newRows = [...tbl.rows, ...newEmptyRows];
      return {
        ...prev,
        [activeTableId]: {
          ...tbl,
          rows: newRows
        }
      };
    });
  };

  const handleRowsChange = (newRows: any[]) => {
    setAllCleanedTables(prev => {
      const tbl = prev[activeTableId];
      if (!tbl) return prev;
      return {
        ...prev,
        [activeTableId]: {
          ...tbl,
          rows: newRows
        }
      };
    });
  };

  const handleMergedCellsChange = (merged: Array<{ startRow: number; startCol: number; endRow: number; endCol: number }>) => {
    setAllCleanedTables(prev => {
      const tbl = prev[activeTableId];
      if (!tbl) return prev;
      return {
        ...prev,
        [activeTableId]: {
          ...tbl,
          mergedCells: merged
        }
      };
    });
  };

  // 1. Ingestion File Upload
  const handleFileChange = async (file: File) => {
    if (file.name.endsWith('.meebidash')) {
      handleLoadDashboardTemplate(file);
      return;
    }
    if (file.name.endsWith('.tank')) {
      handleLoadTankFile(file);
      return;
    }
    if (!file.name.endsWith('.xlsx') && !file.name.endsWith('.xls') && !file.name.endsWith('.csv')) {
      setErrorMsg('Please upload a valid Excel (.xlsx, .xls), CSV (.csv), Private Workbench (.tank), or Dashboard Layout (.meebidash) file');
      return;
    }

    setLoading(true);
    setErrorMsg(null);

    const formData = new FormData();
    formData.append('file', file);

    try {
      let data: any;

      try {
        const res = await fetch(`${API_BASE}/upload`, {
          method: 'POST',
          body: formData
        });
        if (!res.ok) {
          throw new Error(await res.text());
        }
        data = await res.json();
      } catch (fetchErr) {
        console.warn("API /upload unreachable, using in-browser Excel parser...", fetchErr);
        data = await processFileClientSide(file);
      }

      setUploadedFile(data);
      setRelationships(data.relationships || []);

      const initialIgnored: Record<string, boolean> = {};
      if (data.tables) {
        Object.keys(data.tables).forEach((sheetName) => {
          if (/index|content|summary|instruction|readme/i.test(sheetName)) {
            initialIgnored[sheetName] = true;
          }
        });
      }
      setIgnoredSheets(initialIgnored);

      const allTables: any[] = [];
      Object.values(data.tables).forEach((tables: any) => {
        allTables.push(...tables);
      });

      if (allTables.length === 0) {
        throw new Error("No tables detected in the uploaded file.");
      }

      // Profile in parallel automatically (with fallback)
      const profilePromises = allTables.map(async (table) => {
        try {
          const pRes = await fetch(`${API_BASE}/profile`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              headers: table.headers,
              rows: table.all_rows
            })
          });
          if (!pRes.ok) {
            throw new Error(`Profiling failed for table ${table.table_id}: ${await pRes.text()}`);
          }
          const pData = await pRes.json();
          return { tableId: table.table_id, data: pData };
        } catch {
          const pData = profileTableClientSide(table.headers, table.all_rows);
          return { tableId: table.table_id, data: pData };
        }
      });

      const results = await Promise.all(profilePromises);

      const newProfiles: Record<string, any> = {};
      const newMappingsApproved: Record<string, Record<string, boolean>> = {};

      results.forEach(({ tableId, data: pData }) => {
        newProfiles[tableId] = pData;

        const initialApproved: Record<string, boolean> = {};
        if (pData?.semantic_mappings) {
          Object.keys(pData.semantic_mappings).forEach(h => {
            if (pData.semantic_mappings[h].status === 'possible_match') {
              initialApproved[h] = true;
            }
          });
        }
        newMappingsApproved[tableId] = initialApproved;
      });

      setAllProfiles(newProfiles);
      setMappingsApproved(newMappingsApproved);

      // Auto-select first table if available
      const sheets = data.sheets_detected || [];
      if (sheets.length > 0 && data.tables[sheets[0]]?.length > 0) {
        setSelectedTable(data.tables[sheets[0]][0]);
      } else if (allTables.length > 0) {
        setSelectedTable(allTables[0]);
      }

      // Auto-clean in background — skip manual 'Column Schema & Data Cleaning' stage
      autoCleanAndProceed(data, newProfiles);
    } catch (err: any) {
      setErrorMsg(`Ingestion / Profiling failed: ${err.message || 'Error processing file.'}`);
    } finally {
      setLoading(false);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFileChange(e.dataTransfer.files[0]);
    }
  };

  // 2. Run Profiling Engine for ALL detected tables in parallel
  const handleProfileTable = async () => {
    if (!uploadedFile) return;
    setLoading(true);
    setErrorMsg(null);

    try {
      const allTables: any[] = [];
      Object.values(uploadedFile.tables).forEach((tables: any) => {
        allTables.push(...tables);
      });

      if (allTables.length === 0) {
        throw new Error("No tables detected in the uploaded file.");
      }

      // Profile in parallel
      const profilePromises = allTables.map(async (table) => {
        try {
          const res = await fetch(`${API_BASE}/profile`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              headers: table.headers,
              rows: table.all_rows
            })
          });
          if (!res.ok) {
            throw new Error(`Profiling failed for table ${table.table_id}: ${await res.text()}`);
          }
          const data = await res.json();
          return { tableId: table.table_id, data };
        } catch {
          const data = profileTableClientSide(table.headers, table.all_rows);
          return { tableId: table.table_id, data };
        }
      });

      const results = await Promise.all(profilePromises);

      const newProfiles: Record<string, any> = {};
      const newMappingsApproved: Record<string, Record<string, boolean>> = {};

      results.forEach(({ tableId, data }) => {
        newProfiles[tableId] = data;

        const initialApproved: Record<string, boolean> = {};
        if (data?.semantic_mappings) {
          Object.keys(data.semantic_mappings).forEach(h => {
            if (data.semantic_mappings[h].status === 'possible_match') {
              initialApproved[h] = true;
            }
          });
        }
        newMappingsApproved[tableId] = initialApproved;
      });

      setAllProfiles(newProfiles);
      setMappingsApproved(newMappingsApproved);

      // Auto-select first table for schema customization preview
      if (allTables.length > 0) {
        setSelectedTable(allTables[0]);
      }

      setStage('profile_clean');
    } catch (err: any) {
      setErrorMsg(`Profiling failed: ${err.message || err}`);
    } finally {
      setLoading(false);
    }
  };

  // 3. Apply Clean & Save Parquet for ALL tables in parallel
  const handleCleanAndSave = async () => {
    if (!uploadedFile || Object.keys(allProfiles).length === 0) return;
    setLoading(true);
    setErrorMsg(null);

    const allTables: any[] = [];
    Object.values(uploadedFile.tables).forEach((tables: any) => {
      allTables.push(...tables);
    });

    try {
      const cleanedTablesDict: Record<string, CleanedTable> = {};
      const newTraces: Record<string, any> = {};

      const cleanAndSavePromises = allTables.map(async (table) => {
        const tableId = table.table_id;
        const profileResult = allProfiles[tableId];
        if (!profileResult) return;

        // Merge overrides into schema definition
        const finalSchema = { ...profileResult.schema };
        const overrides = schemaOverrides[tableId] || {};
        Object.keys(overrides).forEach(col => {
          finalSchema[col] = {
            ...finalSchema[col],
            ...overrides[col]
          };
        });

        // Step A: Clean Data
        const cleanRes = await fetch(`${API_BASE}/clean`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            headers: table.headers,
            rows: table.all_rows,
            schema_definition: finalSchema
          })
        });
        if (!cleanRes.ok) {
          throw new Error(`Cleaning failed for ${tableId}: ${await cleanRes.text()}`);
        }
        const cleanData = await cleanRes.json();

        // Step B: Commit to Parquet
        const saveRes = await fetch(`${API_BASE}/save`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            table_id: tableId,
            headers: table.headers,
            rows: cleanData.cleaned_rows
          })
        });
        if (!saveRes.ok) {
          throw new Error(`Saving to Parquet failed for ${tableId}: ${await saveRes.text()}`);
        }

        cleanedTablesDict[tableId] = {
          table_id: tableId,
          headers: table.headers,
          rows: cleanData.cleaned_rows,
          schema: finalSchema,
          semanticMappings: profileResult.semantic_mappings,
          range: table.range
        };
        newTraces[tableId] = cleanData.traces;
      });

      await Promise.all(cleanAndSavePromises);

      setAllCleanedTables(cleanedTablesDict);
      setAllTraces(newTraces);

      // Select first sheet and its first table
      const firstSheet = Object.keys(uploadedFile.tables)[0];
      if (firstSheet) {
        setActiveSheetName(firstSheet);
        const firstTable = uploadedFile.tables[firstSheet]?.[0]?.table_id || '';
        setActiveTableId(firstTable);
      } else if (allTables.length > 0) {
        setActiveTableId(allTables[0].table_id);
      }

      setStage('dashboard');
      setActiveTab('dashboard');
    } catch (err: any) {
      setErrorMsg(`Cleaning / Save pipeline failed: ${err.message || err}`);
    } finally {
      setLoading(false);
    }
  };

  // Helper helper: link mapping lists
  const getLinkableLeftCols = (leftTable: string) => {
    const cols = new Set<string>();
    relationships.forEach(r => {
      if (r.left_table === leftTable) cols.add(r.left_col);
      if (r.right_table === leftTable) cols.add(r.right_col);
    });
    return Array.from(cols);
  };

  const getLinkableRightTablesAndCols = (leftTable: string, leftCol: string) => {
    const list: { table: string, col: string }[] = [];
    relationships.forEach(r => {
      if (r.left_table === leftTable && r.left_col === leftCol) {
        list.push({ table: r.right_table, col: r.right_col });
      }
      if (r.right_table === leftTable && r.right_col === leftCol) {
        list.push({ table: r.left_table, col: r.left_col });
      }
    });
    return list;
  };

  // 4. Create Clubbed Joined Dashboard
  const handleCreateClubbedDashboard = async () => {
    if (!clubLeftTable || !clubLeftCol || !clubRightTable || !clubRightCol) {
      setErrorMsg("Please select all table and key columns to join.");
      return;
    }

    setLoading(true);
    setErrorMsg(null);
    setShowClubbedModal(false);

    try {
      const leftTableData = allCleanedTables[clubLeftTable];
      const rightTableData = allCleanedTables[clubRightTable];

      if (!leftTableData || !rightTableData) {
        throw new Error("Source tables data not found.");
      }

      // Call API Join
      const joinRes = await fetch(`${API_BASE}/join`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          left_table_name: clubLeftTable,
          left_col: clubLeftCol,
          right_table_name: clubRightTable,
          right_col: clubRightCol,
          left_rows: leftTableData.rows,
          right_rows: rightTableData.rows
        })
      });

      if (!joinRes.ok) {
        throw new Error(`Failed to join tables: ${await joinRes.text()}`);
      }

      const joinedData = await joinRes.json();
      const clubbedTableId = joinedData.table_id;

      // Call API Clean
      const cleanRes = await fetch(`${API_BASE}/clean`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          headers: joinedData.headers,
          rows: joinedData.all_rows,
          schema_definition: joinedData.schema
        })
      });

      if (!cleanRes.ok) {
        throw new Error(`Failed to clean joined table: ${await cleanRes.text()}`);
      }

      const cleanedJoined = await cleanRes.json();

      // Call API Save
      const saveRes = await fetch(`${API_BASE}/save`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          table_id: clubbedTableId,
          headers: joinedData.headers,
          rows: cleanedJoined.cleaned_rows
        })
      });

      if (!saveRes.ok) {
        throw new Error(`Failed to save joined table: ${await saveRes.text()}`);
      }

      // Add to states
      setAllCleanedTables(prev => ({
        ...prev,
        [clubbedTableId]: {
          table_id: clubbedTableId,
          headers: joinedData.headers,
          rows: cleanedJoined.cleaned_rows,
          schema: joinedData.schema,
          semanticMappings: joinedData.semantic_mappings,
          range: "Joined Range"
        }
      }));

      setAllProfiles(prev => ({
        ...prev,
        [clubbedTableId]: {
          schema: joinedData.schema,
          semantic_mappings: joinedData.semantic_mappings
        }
      }));

      setAllTraces(prev => ({
        ...prev,
        [clubbedTableId]: cleanedJoined.traces
      }));

      setActiveSheetName('Clubbed');
      setActiveTableId(clubbedTableId);
      setActiveTab('dashboard');

      setClubLeftTable('');
      setClubLeftCol('');
      setClubRightTable('');
      setClubRightCol('');
    } catch (err: any) {
      setErrorMsg(`Failed to build clubbed dashboard: ${err.message || err}`);
    } finally {
      setLoading(false);
    }
  };

  // Format active cleaned table for child components (MasterDataViewer / PivotBuilder)
  const activeSheet = useMemo(() => {
    const table = allCleanedTables[activeTableId];
    if (!table) return null;
    return {
      name: table.table_id,
      headers: table.headers,
      rows: table.rows,
      numRows: table.rows.length,
      numCols: table.headers.length
    } as ParsedSheet;
  }, [allCleanedTables, activeTableId]);

  const sheetsWithTables = useMemo(() => {
    const groups: Record<string, string[]> = {};
    if (uploadedFile && uploadedFile.tables) {
      Object.entries(uploadedFile.tables).forEach(([sheetName, tables]: [string, any]) => {
        tables.forEach((t: any) => {
          if (allCleanedTables[t.table_id]) {
            if (!groups[sheetName]) groups[sheetName] = [];
            groups[sheetName].push(t.table_id);
          }
        });
      });
    }
    // Also include any clubbed tables
    Object.keys(allCleanedTables).forEach(tableId => {
      if (tableId.startsWith('Clubbed_')) {
        const groupName = 'Clubbed';
        if (!groups[groupName]) groups[groupName] = [];
        if (!groups[groupName].includes(tableId)) {
          groups[groupName].push(tableId);
        }
      }
    });
    return groups;
  }, [uploadedFile, allCleanedTables]);

  // STAGE RENDERERS

  // STAGE A: Upload Ingestion
  if (stage === 'upload') {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-6">
        <div className="bg-white rounded-3xl p-8 max-w-xl w-full border border-slate-200 shadow-2xl space-y-6">
          <div className="text-center space-y-2">
            <div className="w-16 h-16 bg-blue-50 text-blue-600 rounded-2xl mx-auto flex items-center justify-center shadow-inner">
              <FileSpreadsheet className="w-8 h-8" />
            </div>
            <h1 className="text-2xl font-extrabold text-slate-900 tracking-tight">MeeBI Data Analytics</h1>
            <p className="text-sm text-slate-500 max-w-md mx-auto leading-relaxed">
              Upload unstructured Excel or CSV files. The local ingestion engine will automatically isolate separate tables, infer profiles, and build clean dashboards offline.
            </p>
          </div>

          {errorMsg && (
            <div className="p-3.5 bg-rose-50 border border-rose-200 text-rose-700 text-xs rounded-xl flex items-center gap-2">
              <AlertCircle className="w-4 h-4 shrink-0" />
              <span>{errorMsg}</span>
            </div>
          )}

          <div
            onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDrop}
            className={`border-2 border-dashed rounded-2xl p-10 text-center transition-all cursor-pointer ${isDragging
              ? 'border-blue-500 bg-blue-50/50 scale-[0.98]'
              : 'border-slate-300 bg-slate-50 hover:bg-slate-100/70 hover:border-slate-400'
              }`}
          >
            <input
              type="file"
              accept=".xlsx,.xls,.csv,.tank,.meebidash"
              onChange={(e) => {
                if (e.target.files?.[0]) {
                  const file = e.target.files[0];
                  handleFileChange(file);
                  e.target.value = '';
                }
              }}
              className="hidden"
              id="start-upload-input"
            />
            <label htmlFor="start-upload-input" className="cursor-pointer space-y-4 block">
              <div className="w-12 h-12 rounded-full bg-blue-100 text-blue-600 mx-auto flex items-center justify-center">
                <Upload className="w-6 h-6" />
              </div>
              <div>
                <p className="text-sm font-bold text-slate-800">
                  {loading ? 'Ingesting Workbook...' : 'Click to select or drag & drop'}
                </p>
                <p className="text-xs text-slate-500 mt-1 font-medium">
                  <span className="text-blue-600">.xlsx / .xls</span> — Excel file<br />
                  <span className="text-teal-600">.csv</span> — CSV / comma-separated file<br />
                  <span className="text-indigo-600">.tank</span> — Full workspace (data + dashboards)<br />
                  <span className="text-violet-600">.meebidash</span> — Dashboard layout only
                </p>
              </div>
            </label>
          </div>

          <div className="pt-3 border-t border-slate-100 space-y-3">
            {/* Blank workbook option */}
            <button
              onClick={handleCreateBlankAnalytics}
              className="w-full flex items-center gap-3 p-3.5 bg-gradient-to-r from-emerald-50 to-teal-50 border border-emerald-200 rounded-xl hover:from-emerald-100 hover:to-teal-100 transition-all group"
            >
              <div className="w-9 h-9 bg-emerald-100 text-emerald-600 rounded-xl flex items-center justify-center shrink-0">
                <FileSpreadsheet className="w-5 h-5" />
              </div>
              <div className="text-left">
                <p className="text-xs font-black text-emerald-800">Start with a Blank Workbook</p>
                <p className="text-[10px] text-emerald-600">Create sheets, enter data manually, and build dashboards from scratch</p>
              </div>
            </button>
            <div className="text-[10px] text-slate-400 text-center uppercase tracking-wider font-semibold">
              🛡️ Local Execution • 100% Private Offline Processing
            </div>
          </div>
        </div>
      </div>
    );
  }

  // STAGE B: Review Detected Table Regions
  if (stage === 'review_tables') {
    return (
      <div className="min-h-screen bg-slate-50 p-6 flex flex-col justify-between">
        <div className="max-w-6xl w-full mx-auto space-y-6">

          {/* Header */}
          <div className="flex justify-between items-center bg-white border border-slate-200 rounded-2xl p-5 shadow-sm">
            <div className="space-y-1">
              <span className="text-[10px] font-black text-blue-600 uppercase tracking-widest">Step 1 of 3</span>
              <h1 className="text-lg font-black text-slate-800 tracking-tight">Review Detected Data Regions</h1>
              <p className="text-xs text-slate-500">
                The local parser isolated separate logical tables from your sheet. Click "Analyze & Profile All Tables" to proceed.
              </p>
            </div>
            <div className="flex gap-2">
              <button
                onClick={() => setStage('upload')}
                className="text-xs font-bold text-slate-600 hover:text-slate-800 border border-slate-200 bg-slate-50 hover:bg-slate-100 px-3.5 py-2 rounded-xl transition-all"
              >
                Back
              </button>
              <button
                onClick={handleProfileTable}
                disabled={loading}
                className="inline-flex items-center gap-1.5 px-4.5 py-2 text-xs font-black text-white bg-blue-600 hover:bg-blue-700 rounded-xl transition-all shadow-md shadow-blue-500/10"
              >
                {loading ? 'Profiling All Tables...' : 'Analyze & Profile All Tables'}
                <ArrowRight className="w-4 h-4" />
              </button>
            </div>
          </div>

          {errorMsg && (
            <div className="p-3.5 bg-rose-50 border border-rose-200 text-rose-700 text-xs rounded-xl flex items-center gap-2">
              <AlertCircle className="w-4 h-4 shrink-0" />
              <span>{errorMsg}</span>
            </div>
          )}

          {/* Table Grid Layout */}
          <div className="grid grid-cols-1 md:grid-cols-3 gap-6">

            {/* Left Column: List of Detected Tables */}
            <div className="md:col-span-1 space-y-4">
              <h3 className="text-[10px] font-black text-slate-400 uppercase tracking-wider">Detected Tables List</h3>

              <div className="space-y-3">
                {Object.entries(uploadedFile.tables).map(([sheet, tables]: any) => (
                  <div key={sheet} className="space-y-2">
                    <div className="text-xs font-black text-slate-700 border-b border-slate-200 pb-1 flex items-center gap-1.5">
                      <Database className="w-3.5 h-3.5 text-blue-600" />
                      <span>Sheet: {sheet}</span>
                    </div>

                    {tables.length === 0 ? (
                      <p className="text-slate-400 italic text-[11px] pl-3">No tables detected</p>
                    ) : (
                      tables.map((table: any) => {
                        const isSel = selectedTable?.table_id === table.table_id;
                        return (
                          <button
                            key={table.table_id}
                            onClick={() => setSelectedTable(table)}
                            className={`w-full text-left p-3.5 rounded-xl border text-xs font-medium transition-all ${isSel
                              ? 'bg-blue-600 border-blue-600 text-white shadow-md shadow-blue-500/20'
                              : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                              }`}
                          >
                            <div className="flex justify-between items-center mb-1.5">
                              <span className="font-extrabold truncate">{table.table_id}</span>
                              <span className={`px-2 py-0.5 rounded-full text-[9px] font-bold ${isSel ? 'bg-blue-700 text-white' : 'bg-slate-100 text-slate-500'
                                }`}>
                                {table.range}
                              </span>
                            </div>
                            <p className={`text-[10px] ${isSel ? 'text-blue-100' : 'text-slate-400'}`}>
                              {table.num_rows} rows • {table.num_cols} columns
                            </p>
                          </button>
                        );
                      })
                    )}
                  </div>
                ))}
              </div>
            </div>

            {/* Right Column: Preview of Selected Table */}
            <div className="md:col-span-2 space-y-4">
              <h3 className="text-[10px] font-black text-slate-400 uppercase tracking-wider">Table Content Preview</h3>

              {selectedTable ? (
                <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4">
                  <div className="flex justify-between items-center pb-3 border-b border-slate-100">
                    <div>
                      <h3 className="text-sm font-extrabold text-slate-800">{selectedTable.table_id}</h3>
                      <p className="text-xs text-slate-400">Bounding Box Range: {selectedTable.range}</p>
                    </div>
                  </div>

                  {/* Header list */}
                  <div className="space-y-1.5">
                    <p className="text-[11px] font-bold text-slate-400 uppercase">Columns ({selectedTable.headers.length})</p>
                    <div className="flex flex-wrap gap-1.5">
                      {selectedTable.headers.map((h: string) => (
                        <span key={h} className="text-[11px] font-semibold bg-slate-100 border border-slate-200 text-slate-700 px-2 py-0.5 rounded-md">
                          {h}
                        </span>
                      ))}
                    </div>
                  </div>

                  {/* Row Sample Grid */}
                  <div className="space-y-2">
                    <p className="text-[11px] font-bold text-slate-400 uppercase">Data Preview (First 5 Rows)</p>
                    <div className="overflow-x-auto border border-slate-200 rounded-xl">
                      <table className="min-w-full text-xs text-left text-slate-600">
                        <thead className="bg-slate-50 text-[10px] font-black text-slate-500 uppercase tracking-wider border-b border-slate-200">
                          <tr>
                            {selectedTable.headers.map((h: string) => (
                              <th key={h} className="px-4 py-2 border-r border-slate-200">{h}</th>
                            ))}
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
                          {selectedTable.rows_preview.map((r: any, rIdx: number) => (
                            <tr key={rIdx} className="hover:bg-slate-50/50">
                              {selectedTable.headers.map((h: string) => (
                                <td key={h} className="px-4 py-2 border-r border-slate-200 truncate max-w-[150px]">
                                  {r[h] !== null ? String(r[h]) : <span className="text-slate-300 italic">null</span>}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>

                </div>
              ) : (
                <div className="bg-white border-2 border-dashed border-slate-300 rounded-2xl p-16 text-center text-slate-400">
                  Select a table block from the left panel to preview.
                </div>
              )}
            </div>

          </div>

        </div>

        <footer className="max-w-6xl w-full mx-auto py-6 text-center text-[10px] text-slate-400 font-semibold uppercase tracking-widest">
          🔒 Private Ingestion • No Data Leaves This Machine
        </footer>
      </div>
    );
  }

  // STAGE C: Profiling, Mappings & Cleaning review
  if (stage === 'profile_clean') {
    return (
      <div className="min-h-screen bg-slate-50 p-6 flex flex-col justify-between">
        <div className="max-w-6xl w-full mx-auto space-y-6">

          {/* Header */}
          <div className="flex justify-between items-center bg-white border border-slate-200 rounded-2xl p-5 shadow-sm">
            <div className="space-y-1">
              <span className="text-[10px] font-black text-blue-600 uppercase tracking-widest">Step 2 of 3</span>
              <h1 className="text-lg font-black text-slate-800 tracking-tight">Column Schema & Data Cleaning</h1>
              <p className="text-xs text-slate-500">
                Review inferred column profiles across all tables, accept/reject concept tags, and verify cleaning settings.
              </p>
            </div>
            <div className="flex gap-2">
              <button
                onClick={() => setStage('upload')}
                className="text-xs font-bold text-slate-600 hover:text-slate-800 border border-slate-200 bg-slate-50 hover:bg-slate-100 px-3.5 py-2 rounded-xl transition-all"
              >
                Back
              </button>
              <button
                onClick={handleCleanAndSave}
                disabled={loading}
                className="inline-flex items-center gap-1.5 px-5 py-2 text-xs font-black text-white bg-blue-600 hover:bg-blue-700 rounded-xl transition-all shadow-md shadow-blue-500/10"
              >
                {loading ? 'Cleaning & Saving...' : 'Clean Data & Save to Parquet'}
                <CheckCircle className="w-4.5 h-4.5" />
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">

            {/* Left Columns: Column Profiler & Type Configuration (2 Cols) */}
            <div className="lg:col-span-2 space-y-6">
              {Object.keys(allProfiles).map((tableId) => {
                const tableProfile = allProfiles[tableId];
                const origTable = (Object.values(uploadedFile.tables)
                  .flat() as any[])
                  .find((t: any) => t.table_id === tableId);
                if (!origTable) return null;

                return (
                  <div key={tableId} className="space-y-3">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <h3 className="text-xs font-black text-blue-700 uppercase tracking-wider flex items-center gap-2">
                        <Database className="w-4 h-4 text-blue-600" />
                        Table: {cleanTableName(tableId)} ({origTable.range})
                      </h3>
                      <label className="flex items-center gap-2 cursor-pointer bg-white border border-slate-200 px-3 py-1.5 rounded-xl shadow-sm text-xs font-bold text-slate-700 hover:bg-slate-50">
                        <input
                          type="checkbox"
                          checked={!ignoredSheets[origTable.sheet_name] && !ignoredSheets[tableId]}
                          onChange={(e) => {
                            const isIncluded = e.target.checked;
                            setIgnoredSheets(prev => ({
                              ...prev,
                              [origTable.sheet_name]: !isIncluded,
                              [tableId]: !isIncluded
                            }));
                          }}
                          className="rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                        />
                        <span>Include in Graphical Visualizations</span>
                      </label>
                    </div>

                    <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4">
                      <div className="overflow-x-auto">
                        <table className="w-full text-xs text-left text-slate-700">
                          <thead className="bg-slate-50 font-black text-slate-500 uppercase tracking-wider border-b border-slate-200">
                            <tr>
                              <th className="px-4 py-2">Column Name</th>
                              <th className="px-4 py-2">Inferred Type</th>
                              <th className="px-4 py-2">Class</th>
                              <th className="px-4 py-2">Missing %</th>
                              <th className="px-4 py-2">Uniques</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200">
                            {origTable.headers.map((h: string) => {
                              const prof = (tableProfile.schema[h] || {}) as any;
                              const over = (schemaOverrides[tableId]?.[h] || {}) as any;
                              const currentType = over.data_type || prof.data_type || 'Text';
                              const currentClass = over.classification || prof.classification || 'Dimension';

                              return (
                                <tr key={h} className="hover:bg-slate-50/50">
                                  <td className="px-4 py-3 font-extrabold text-slate-800">{h}</td>

                                  {/* Type Dropdown */}
                                  <td className="px-4 py-3">
                                    <select
                                      value={currentType}
                                      onChange={(e) => setSchemaOverrides(prev => ({
                                        ...prev,
                                        [tableId]: {
                                          ...(prev[tableId] || {}),
                                          [h]: {
                                            data_type: e.target.value,
                                            classification: (e.target.value === 'Numeric' || e.target.value === 'Currency' || e.target.value === 'Percentage') ? 'Measure' : 'Dimension'
                                          }
                                        }
                                      }))}
                                      className="bg-slate-50 border border-slate-200 hover:border-slate-300 rounded p-1 text-[11px] font-bold focus:outline-none"
                                    >
                                      <option value="Text">Text</option>
                                      <option value="Categorical">Categorical</option>
                                      <option value="Numeric">Numeric</option>
                                      <option value="Currency">Currency</option>
                                      <option value="Percentage">Percentage</option>
                                      <option value="Date">Date</option>
                                      <option value="Identifier">Identifier</option>
                                    </select>
                                  </td>

                                  {/* Classification Dropdown */}
                                  <td className="px-4 py-3">
                                    <select
                                      value={currentClass}
                                      onChange={(e) => setSchemaOverrides(prev => ({
                                        ...prev,
                                        [tableId]: {
                                          ...(prev[tableId] || {}),
                                          [h]: {
                                            data_type: currentType,
                                            classification: e.target.value as any
                                          }
                                        }
                                      }))}
                                      className={`px-2 py-0.5 rounded text-[10px] font-bold focus:outline-none ${currentClass === 'Measure'
                                        ? 'bg-blue-50 text-blue-700 border border-blue-200'
                                        : 'bg-indigo-50 text-indigo-700 border border-indigo-200'
                                        }`}
                                    >
                                      <option value="Dimension">Dimension</option>
                                      <option value="Measure">Measure</option>
                                    </select>
                                  </td>

                                  {/* Missing Percent */}
                                  <td className="px-4 py-3 font-mono font-medium text-slate-500">
                                    {(prof.missing_pct || 0).toFixed(1)}%
                                  </td>

                                  {/* Cardinality */}
                                  <td className="px-4 py-3 font-mono font-medium text-slate-500">
                                    {prof.cardinality || 0}
                                  </td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>

            {/* Right Column: Normalization & Cleaning Rules (1 Col) */}
            <div className="lg:col-span-1 space-y-6">

              {/* Semantic Normalization */}
              <div className="space-y-3">
                <h3 className="text-[10px] font-black text-slate-400 uppercase tracking-wider">Semantic Mappings</h3>
                <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4 max-h-[400px] overflow-y-auto">
                  <p className="text-[11px] text-slate-500 leading-relaxed">
                    Map inconsistent headers to standardized concepts to build consistent dashboards.
                  </p>

                  <div className="space-y-4">
                    {Object.keys(allProfiles).map((tableId) => {
                      const tableProfile = allProfiles[tableId];
                      const mappings = tableProfile?.semantic_mappings || {};
                      const possibleMatches = Object.entries(mappings).filter(([col, map]: any) => map.status === 'possible_match');
                      if (possibleMatches.length === 0) return null;

                      return (
                        <div key={tableId} className="space-y-2">
                          <span className="text-[10px] font-black text-blue-700 uppercase tracking-wider block">
                            Table: {tableId}
                          </span>
                          <div className="space-y-3">
                            {possibleMatches.map(([col, map]: any) => {
                              const isApproved = !!(mappingsApproved[tableId]?.[col]);
                              return (
                                <div key={col} className="p-3 bg-slate-50 border border-slate-200 rounded-xl space-y-2">
                                  <div className="flex justify-between items-center">
                                    <span className="text-[11px] font-black text-slate-800 truncate max-w-[120px]">{col}</span>
                                    <span className="text-[10px] text-slate-400 font-medium">Confidence: {map.confidence}%</span>
                                  </div>
                                  <div className="flex items-center gap-1.5 text-xs">
                                    <span className="text-slate-400">Map to</span>
                                    <span className="font-extrabold bg-blue-50 border border-blue-200 text-blue-700 px-1.5 py-0.5 rounded text-[10px]">{map.suggested_concept}</span>
                                  </div>

                                  <div className="flex gap-2.5 pt-1">
                                    <button
                                      onClick={() => setMappingsApproved(prev => ({
                                        ...prev,
                                        [tableId]: {
                                          ...(prev[tableId] || {}),
                                          [col]: true
                                        }
                                      }))}
                                      className={`flex-1 py-1 rounded-md text-[10px] font-bold border transition-all ${isApproved
                                        ? 'bg-emerald-600 border-emerald-600 text-white'
                                        : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-100'
                                        }`}
                                    >
                                      Accept
                                    </button>
                                    <button
                                      onClick={() => setMappingsApproved(prev => ({
                                        ...prev,
                                        [tableId]: {
                                          ...(prev[tableId] || {}),
                                          [col]: false
                                        }
                                      }))}
                                      className={`flex-1 py-1 rounded-md text-[10px] font-bold border transition-all ${!isApproved
                                        ? 'bg-rose-50 border-rose-200 text-rose-700'
                                        : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-100'
                                        }`}
                                    >
                                      Reject
                                    </button>
                                  </div>
                                </div>
                              );
                            })}
                          </div>
                        </div>
                      );
                    })}

                    {Object.values(allProfiles).every(profile =>
                      Object.values(profile?.semantic_mappings || {}).every((map: any) => map.status !== 'possible_match')
                    ) && (
                        <div className="text-center py-6 text-slate-400 italic text-xs">
                          No standard concept matches found.
                        </div>
                      )}
                  </div>
                </div>
              </div>

              {/* Ingestion Cleaning Rules */}
              <div className="space-y-3">
                <h3 className="text-[10px] font-black text-slate-400 uppercase tracking-wider">Cleaning Checklist</h3>
                <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-3 text-xs">
                  <div className="flex items-center gap-2 text-slate-700">
                    <Check className="w-4 h-4 text-emerald-500 shrink-0" />
                    <span>Deduplicate rows (purge exact duplicates)</span>
                  </div>
                  <div className="flex items-center gap-2 text-slate-700">
                    <Check className="w-4 h-4 text-emerald-500 shrink-0" />
                    <span>Purge completely blank rows & columns</span>
                  </div>
                  <div className="flex items-center gap-2 text-slate-700">
                    <Check className="w-4 h-4 text-emerald-500 shrink-0" />
                    <span>Cast text-numbers to integers/floats</span>
                  </div>
                  <div className="flex items-center gap-2 text-slate-700">
                    <Check className="w-4 h-4 text-emerald-500 shrink-0" />
                    <span>Standardize Date formats to ISO (YYYY-MM-DD)</span>
                  </div>
                  <div className="flex items-center gap-2 text-slate-700">
                    <Check className="w-4 h-4 text-emerald-500 shrink-0" />
                    <span>Detect and isolate summary subtotal/total rows</span>
                  </div>
                </div>
              </div>

            </div>

          </div>

        </div>

        <footer className="max-w-6xl w-full mx-auto py-6 text-center text-[10px] text-slate-400 font-semibold uppercase tracking-widest">
          🔒 Private Ingestion • No Data Leaves This Machine
        </footer>
      </div>
    );
  }

  // STAGE D: Dynamically Created Dashboard
  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 flex flex-col font-sans">

      {/* Dynamic Context Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30 shadow-sm">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 pt-4 pb-3 flex flex-wrap items-center justify-between gap-4">
          <div className="flex items-center gap-3.5">
            <div className="p-2.5 bg-blue-600 text-white rounded-xl shadow-md shadow-blue-500/20">
              <Database className="w-6 h-6" />
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h1 className="text-xl font-bold text-slate-900 tracking-tight">MeeBI Analytics</h1>
                <span className="badge flex items-center gap-1 bg-emerald-50 text-emerald-700 px-2 py-0.5 rounded-full text-xs font-bold border border-emerald-200">
                  {cleanTableName(activeTableId)}
                </span>
              </div>
              <p className="text-xs text-slate-500 font-medium flex items-center gap-2 mt-0.5">
                <span>Range: {allCleanedTables[activeTableId]?.range || 'Parsed Data'}</span>
                <span>•</span>
                <span>{allCleanedTables[activeTableId]?.rows?.length || 0} Rows Ingested</span>
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            {/* Clubbed Dashboard Button */}
            {relationships.length > 0 && (
              <button
                onClick={() => setShowClubbedModal(true)}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-purple-750 bg-purple-50 hover:bg-purple-100 border border-purple-200 rounded-lg transition-all shadow-sm"
              >
                <Sparkles className="w-3.5 h-3.5 text-purple-600" />
                Create Clubbed Dashboard
              </button>
            )}

            {/* Save Workbench (.tank) File Button */}
            <button
              onClick={handleExportTankFile}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-white bg-purple-600 hover:bg-purple-700 rounded-lg transition-all shadow-sm"
              title="Save entire state & dashboard configuration to a private .tank file"
            >
              <Save className="w-3.5 h-3.5 text-white" />
              <span>Save Workbench (.tank)</span>
            </button>

            {/* Open .tank File Button */}
            <input
              type="file"
              accept=".tank"
              ref={tankFileInputRef}
              onChange={(e) => {
                if (e.target.files?.[0]) {
                  handleLoadTankFile(e.target.files[0]);
                  e.target.value = '';
                }
              }}
              className="hidden"
            />
            <button
              onClick={() => tankFileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 border border-slate-200 rounded-lg transition-all shadow-sm"
              title="Open a private .tank workspace file"
            >
              <FolderOpen className="w-3.5 h-3.5 text-slate-500" />
              <span>Open .tank</span>
            </button>

            {/* Reset Session & New File */}
            <button
              onClick={handleClearSession}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-rose-700 bg-rose-50 hover:bg-rose-100 border border-rose-200 rounded-lg transition-all shadow-sm"
              title="Reset workspace and upload a new file"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>Reset & New</span>
            </button>
          </div>
        </div>

        {/* Page Switcher Sub-Bar */}
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 border-t border-slate-100 flex gap-2 py-2 overflow-x-auto scrollbar-none items-center bg-slate-50/50">
          <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest shrink-0 mr-1.5">
            Active Data Page:
          </span>
          {Object.keys(sheetsWithTables).map((sheetName) => {
            const isActive = activeSheetName === sheetName;
            const isIgnored = !!ignoredSheets[sheetName];
            return (
              <div key={sheetName} className="flex items-center gap-1 shrink-0">
                <button
                  onClick={() => {
                    setActiveSheetName(sheetName);
                    const tables = sheetsWithTables[sheetName] || [];
                    if (tables.length > 0) {
                      setActiveTableId(tables[0]);
                    }
                  }}
                  className={`px-3 py-1 text-xs font-bold rounded-lg transition-all border shrink-0 flex items-center gap-1.5 ${isActive
                    ? 'bg-blue-600 border-blue-600 text-white shadow-sm'
                    : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                    }`}
                >
                  <span>{sheetName}</span>
                  {isIgnored && (
                    <span className="bg-amber-100 text-amber-800 text-[9px] font-black px-1.5 py-0.5 rounded-full">
                      Ignored
                    </span>
                  )}
                </button>
                <button
                  onClick={(e) => {
                    e.stopPropagation();
                    setIgnoredSheets(prev => ({
                      ...prev,
                      [sheetName]: !prev[sheetName]
                    }));
                  }}
                  title={isIgnored ? "Page is ignored for graphs. Click to include" : "Page is included in graphs. Click to ignore"}
                  className={`p-1 rounded-md text-[10px] font-bold transition-all border ${isIgnored
                    ? 'bg-amber-50 text-amber-700 border-amber-200'
                    : 'bg-white text-slate-400 border-slate-200 hover:text-slate-600'
                    }`}
                >
                  {isIgnored ? <EyeOff className="w-3.5 h-3.5 text-amber-600" /> : <Eye className="w-3.5 h-3.5 text-blue-500" />}
                </button>
                {isActive && sheetsWithTables[sheetName]?.length > 0 && (
                  <select
                    value={activeTableId}
                    onChange={(e) => setActiveTableId(e.target.value)}
                    className="bg-white border border-blue-200 rounded-lg px-2 py-1 text-xs font-semibold focus:outline-none focus:border-blue-500 shadow-sm ml-1"
                  >
                    {sheetsWithTables[sheetName].map((tId) => (
                      <option key={tId} value={tId}>
                        {cleanTableName(tId)}
                      </option>
                    ))}
                  </select>
                )}
                {isActive && sheetName === 'Clubbed' && (
                  <button
                    onClick={() => {
                      const toDelete = activeTableId;
                      setAllCleanedTables(prev => {
                        const copy = { ...prev };
                        delete copy[toDelete];
                        return copy;
                      });
                      setAllProfiles(prev => {
                        const copy = { ...prev };
                        delete copy[toDelete];
                        return copy;
                      });
                      setAllTraces(prev => {
                        const copy = { ...prev };
                        delete copy[toDelete];
                        return copy;
                      });

                      // Resolve new active selection
                      const remaining = Object.keys(allCleanedTables).filter(t => t !== toDelete);
                      if (remaining.length > 0) {
                        const nextId = remaining[0];
                        setActiveTableId(nextId);
                        if (nextId.startsWith('Clubbed_')) {
                          setActiveSheetName('Clubbed');
                        } else {
                          let foundSheet = '';
                          if (uploadedFile && uploadedFile.tables) {
                            Object.entries(uploadedFile.tables).forEach(([sh, tbls]: [string, any]) => {
                              if (tbls.some((t: any) => t.table_id === nextId)) {
                                foundSheet = sh;
                              }
                            });
                          }
                          setActiveSheetName(foundSheet || 'Sheet');
                        }
                      } else {
                        setActiveTableId('');
                        setActiveSheetName('');
                      }
                    }}
                    title="Delete this clubbed table"
                    className="p-1.5 text-slate-400 hover:text-rose-600 bg-white border border-slate-200 rounded-lg ml-1 transition-all flex items-center justify-center hover:bg-rose-50 shadow-sm"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>
            );
          })}
        </div>

        {/* Dynamic Navigation Tabs */}
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 border-t border-slate-100 flex gap-2 py-1.5 overflow-x-auto scrollbar-none">
          {[
            { id: 'explorer', label: 'Table', icon: Table },
            { id: 'dashboard', label: 'Dashboard', icon: Sparkles },
            { id: 'pivot', label: 'Pivot Builder', icon: LayoutGrid }
          ].map(t => {
            const Icon = t.icon;
            const active = activeTab === t.id;
            return (
              <button
                key={t.id}
                onClick={() => setActiveTab(t.id)}
                className={`flex items-center gap-2 px-4 py-2 rounded-lg text-xs font-bold transition-all border shrink-0 ${active
                  ? 'bg-blue-600 border-blue-600 text-white shadow-md'
                  : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                  }`}
              >
                <Icon className={`w-4 h-4 ${active ? 'text-white' : 'text-slate-400'}`} />
                <span>{t.label}</span>
              </button>
            );
          })}
        </div>
      </header>

      {/* Main workspace */}
      <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 lg:px-8 py-6 space-y-5">

        {/* Dynamic Search header bar */}
        {activeTab === 'explorer' && (
          <div className="bg-white border border-slate-200 rounded-xl p-3 flex flex-wrap items-center justify-between gap-4 shadow-sm">
            <span className="text-xs font-extrabold text-slate-700 uppercase tracking-wider">
              Sheet Context: {activeTableId} ({allCleanedTables[activeTableId]?.rows?.length || 0} rows)
            </span>

            <div className="relative w-64">
              <input
                type="text"
                placeholder={`Search rows in explorer...`}
                value={globalSearch}
                onChange={(e) => setGlobalSearch(e.target.value)}
                className="w-full text-xs pl-3 pr-3 py-1.5 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:border-blue-500 focus:bg-white transition-all shadow-sm"
              />
            </div>
          </div>
        )}

        {/* Selected View Router */}
        {activeTab === 'dashboard' && (
          <NoCodeDashboard
            allCleanedTables={allCleanedTables}
            activeSlicers={activeSlicers}
            setActiveSlicers={setActiveSlicers}
            slicerValues={slicerValues}
            setSlicerValues={setSlicerValues}
            ignoredSheets={ignoredSheets}
            setIgnoredSheets={setIgnoredSheets}
            widgets={widgets}
            setWidgets={setWidgets}
            onSaveTemplate={handleSaveDashboardTemplate}
            onLoadTemplate={handleLoadDashboardTemplate}
            onCreateCalculatedColumn={handleCreateCalculatedColumn}
          />
        )}

        {activeTab === 'explorer' && activeSheet && (
          <MasterDataViewer
            masterSheet={activeSheet}
            onExport={() => {}}
            activeSlicers={activeSlicers}
            setActiveSlicers={setActiveSlicers}
            slicerValues={slicerValues}
            setSlicerValues={setSlicerValues}
            onCellEdit={handleCellEdit}
            onSchemaOverride={handleSchemaOverride}
            onAddColumn={handleAddColumn}
            onDeleteColumn={handleDeleteColumn}
            onRowsChange={handleRowsChange}
            onRenameColumn={handleRenameColumn}
            onAddRows={handleAppendRows}
            onMergedCellsChange={handleMergedCellsChange}
          />
        )}

        {activeTab === 'pivot' && activeSheet && (
          <PivotBuilder
            masterSheet={activeSheet}
          />
        )}

      </main>

      {/* Clubbed Dashboard Modal */}
      {showClubbedModal && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-3xl p-8 max-w-lg w-full border border-slate-200 shadow-2xl space-y-6 flex flex-col justify-between">
            <div className="space-y-2">
              <div className="flex justify-between items-center">
                <h2 className="text-lg font-black text-slate-800 tracking-tight flex items-center gap-2">
                  <Sparkles className="w-5 h-5 text-purple-600 animate-pulse" />
                  Automated Clubbed Dashboard
                </h2>
                <button
                  onClick={() => setShowClubbedModal(false)}
                  className="text-slate-400 hover:text-slate-600 transition-colors p-1"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>
              <p className="text-xs text-slate-500">
                Join two data pages on a common key to create a consolidated multi-sheet dashboard view.
              </p>
            </div>

            {/* Suggestions */}
            <div className="space-y-2 bg-purple-50/50 border border-purple-100 rounded-2xl p-4">
              <span className="text-[10px] font-black text-purple-700 uppercase tracking-wider block">
                🤖 Auto-Detected Key Overlaps
              </span>
              {relationships.length === 0 ? (
                <p className="text-xs text-slate-400 italic">No key relationships detected in workbook.</p>
              ) : (
                <div className="space-y-2">
                  <select
                    onChange={(e) => {
                      const rel = relationships.find(r => r.id === e.target.value);
                      if (rel) {
                        setClubLeftTable(rel.left_table);
                        setClubLeftCol(rel.left_col);
                        setClubRightTable(rel.right_table);
                        setClubRightCol(rel.right_col);
                      }
                    }}
                    className="w-full bg-white border border-slate-200 rounded-lg p-2 text-xs font-semibold focus:outline-none focus:border-purple-500 shadow-sm"
                  >
                    <option value="">Select a suggested link to populate mapper...</option>
                    {relationships.map(r => (
                      <option key={r.id} value={r.id}>
                        {r.left_table}.{r.left_col} ↔ {r.right_table}.{r.right_col} ({r.confidence}% confidence)
                      </option>
                    ))}
                  </select>
                </div>
              )}
            </div>

            {/* Custom Join Selector */}
            <div className="space-y-4">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-wider block">
                Configure Mapping Details
              </span>

              <div className="grid grid-cols-2 gap-4 text-xs">
                {/* Left Table & Key */}
                <div className="space-y-2">
                  <label className="font-bold text-slate-600 block">Left Table</label>
                  <select
                    value={clubLeftTable}
                    onChange={(e) => {
                      setClubLeftTable(e.target.value);
                      setClubLeftCol('');
                      setClubRightTable('');
                      setClubRightCol('');
                    }}
                    className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
                  >
                    <option value="">Select Table...</option>
                    {Object.keys(allCleanedTables).map(t => (
                      <option key={t} value={t}>{t}</option>
                    ))}
                  </select>

                  {clubLeftTable && (
                    <>
                      <label className="font-bold text-slate-600 block mt-2">Left Key Column</label>
                      <select
                        value={clubLeftCol}
                        onChange={(e) => {
                          setClubLeftCol(e.target.value);
                          setClubRightTable('');
                          setClubRightCol('');
                        }}
                        className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
                      >
                        <option value="">Select Key...</option>
                        {(allCleanedTables[clubLeftTable]?.headers || []).map(col => (
                          <option key={col} value={col}>{col}</option>
                        ))}
                      </select>
                    </>
                  )}
                </div>

                {/* Right Table & Key */}
                <div className="space-y-2">
                  {clubLeftCol && (
                    <>
                      <label className="font-bold text-slate-600 block">Right Table</label>
                      <select
                        value={clubRightTable}
                        onChange={(e) => {
                          setClubRightTable(e.target.value);
                          setClubRightCol('');
                        }}
                        className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
                      >
                        <option value="">Select Table...</option>
                        {Object.keys(allCleanedTables).filter(t => t !== clubLeftTable).map(t => (
                          <option key={t} value={t}>{t}</option>
                        ))}
                      </select>
                    </>
                  )}

                  {clubRightTable && (
                    <>
                      <label className="font-bold text-slate-600 block mt-2">Right Key Column</label>
                      <select
                        value={clubRightCol}
                        onChange={(e) => setClubRightCol(e.target.value)}
                        className="w-full bg-slate-50 border border-slate-200 rounded-lg p-2 focus:outline-none focus:border-blue-500"
                      >
                        <option value="">Select Key...</option>
                        {(allCleanedTables[clubRightTable]?.headers || []).map(col => (
                          <option key={col} value={col}>{col}</option>
                        ))}
                      </select>
                    </>
                  )}
                </div>
              </div>
            </div>

            <div className="flex gap-3 pt-4 border-t border-slate-100">
              <button
                onClick={() => setShowClubbedModal(false)}
                className="flex-1 py-2 text-xs font-bold text-slate-600 hover:text-slate-800 border border-slate-200 bg-slate-50 hover:bg-slate-100 rounded-xl transition-all"
              >
                Cancel
              </button>
              <button
                onClick={handleCreateClubbedDashboard}
                disabled={!clubLeftTable || !clubLeftCol || !clubRightTable || !clubRightCol}
                className="flex-1 py-2 text-xs font-black text-white bg-purple-600 hover:bg-purple-700 disabled:bg-slate-200 disabled:text-slate-400 rounded-xl transition-all shadow-md shadow-purple-500/10"
              >
                Confirm Join & Create
              </button>
            </div>
          </div>
        </div>
      )}

      <footer className="bg-white border-t border-slate-200 py-4 text-center text-xs text-slate-500">
        <div className="max-w-7xl mx-auto px-4 flex flex-wrap items-center justify-between gap-2">
          <span>
            Private No-Code Business Data Analytics Platform - <b>Developed by{' '}</b>
            <a
              href="https://linkedin.com/in/meeketank"
              target="_blank"
              rel="noopener noreferrer"
              className="hover:underline font-bold"
            >
              Meeket Tank
            </a>{' '}
            (<a href="mailto:meeketketantank@gmail.com" className="hover:underline font-bold">meeketketantank@gmail.com</a>)
          </span>
          <span className="text-slate-400">Connected to Python Ingestion API • 100% Offline</span>
        </div>
      </footer>

      {sessionToast && (
        <div className="fixed bottom-5 right-5 z-50 bg-slate-900 text-white text-xs font-bold px-4 py-2.5 rounded-xl shadow-2xl flex items-center gap-2 animate-bounce">
          <CheckCircle className="w-4 h-4 text-emerald-400" />
          <span>{sessionToast}</span>
        </div>
      )}

    </div>
  );
}

export default App;
