// import React, { useState, useMemo, useCallback, useRef, useEffect } from 'react';
// import {
//   Search, Download, ArrowUpDown, Columns, ChevronLeft, ChevronRight,
//   Database, X, Hash, Type, Calendar, Edit3, TrendingUp, Save,
//   ArrowLeft, ArrowRight, Settings2, AlignLeft, Trash2, Plus, FileText,
//   Undo2, Redo2, Merge, Split
// } from 'lucide-react';
// import { ParsedSheet } from '../types/debt';
// import { cleanTableName } from '../utils/formatters';

// // ── Types ───────────────────────────────────────────────────────────────────
// interface MasterDataViewerProps {
//   masterSheet: ParsedSheet;
//   onExport: () => void;
//   activeSlicers: string[];
//   setActiveSlicers: React.Dispatch<React.SetStateAction<string[]>>;
//   slicerValues: Record<string, string>;
//   setSlicerValues: React.Dispatch<React.SetStateAction<Record<string, string>>>;
//   onCellEdit?: (rowIndex: number, colName: string, newValue: string) => void;
//   onSchemaOverride?: (colName: string, dataType: string, classification: 'Measure' | 'Dimension') => void;
//   onAddColumn?: (position: 'left' | 'right', nearColName: string, newName: string) => void;
//   onDeleteColumn?: (colName: string) => void;
//   onRowsChange?: (newRows: any[]) => void;
//   onRenameColumn?: (oldName: string, newName: string) => void;
//   onAddRows?: (count: number) => void;
//   onMergedCellsChange?: (merged: Array<{ startRow: number; startCol: number; endRow: number; endCol: number }>) => void;
// }

// type ColType = 'numeric' | 'date' | 'text';
// type ExcelFunc = 'SUM' | 'AVERAGE' | 'COUNT' | 'COUNTA' | 'MIN' | 'MAX' | 'MEDIAN' | 'STDEV' | 'VAR';
// const EXCEL_FUNCTIONS: ExcelFunc[] = ['SUM','AVERAGE','COUNT','COUNTA','MIN','MAX','MEDIAN','STDEV','VAR'];

// // ── Helpers ─────────────────────────────────────────────────────────────────
// function colIndexToLetter(idx: number): string {
//   let result = '';
//   let n = idx;
//   do {
//     result = String.fromCharCode(65 + (n % 26)) + result;
//     n = Math.floor(n / 26) - 1;
//   } while (n >= 0);
//   return result;
// }

// function detectColType(colName: string, schema: any, rows: any[]): ColType {
//   if (schema?.[colName]?.data_type) {
//     const dt = String(schema[colName].data_type).toLowerCase();
//     if (dt.includes('date') || dt.includes('time')) return 'date';
//     if (dt.includes('num') || dt.includes('int') || dt.includes('float') || dt.includes('decimal')) return 'numeric';
//   }
//   const sample = rows.slice(0, 15).map((r: any) => r[colName]).filter((v: any) => v != null && v !== '');
//   if (sample.length === 0) return 'text';
//   if (sample.every((v: any) => !isNaN(Number(v)))) return 'numeric';
//   if (sample.every((v: any) => /^\d{4}[-\/]\d{2}[-\/]\d{2}|^\d{1,2}[-\/]\d{1,2}[-\/]\d{2,4}/i.test(String(v)))) return 'date';
//   return 'text';
// }

// function computeExcelFunc(fn: ExcelFunc, values: number[]): number {
//   if (values.length === 0) return 0;
//   const sum = values.reduce((a, b) => a + b, 0);
//   switch (fn) {
//     case 'SUM': return sum;
//     case 'AVERAGE': return sum / values.length;
//     case 'COUNT': case 'COUNTA': return values.length;
//     case 'MIN': return Math.min(...values);
//     case 'MAX': return Math.max(...values);
//     case 'MEDIAN': {
//       const s = [...values].sort((a, b) => a - b);
//       const m = Math.floor(s.length / 2);
//       return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
//     }
//     case 'STDEV': {
//       const avg = sum / values.length;
//       return Math.sqrt(values.reduce((a, b) => a + Math.pow(b - avg, 2), 0) / values.length);
//     }
//     case 'VAR': {
//       const avg = sum / values.length;
//       return values.reduce((a, b) => a + Math.pow(b - avg, 2), 0) / values.length;
//     }
//     default: return 0;
//   }
// }

// function fmtNum(n: number): string {
//   if (!isFinite(n)) return '—';
//   return n.toLocaleString('en-IN', { maximumFractionDigits: 4 });
// }

// function ColTypeIcon({ type }: { type: ColType }) {
//   if (type === 'numeric') return <Hash className="w-3 h-3 text-blue-500 shrink-0" />;
//   if (type === 'date') return <Calendar className="w-3 h-3 text-violet-500 shrink-0" />;
//   return <Type className="w-3 h-3 text-slate-400 shrink-0" />;
// }

// // ── Main Component ──────────────────────────────────────────────────────────
// export const MasterDataViewer: React.FC<MasterDataViewerProps> = ({
//   masterSheet, onExport, activeSlicers, setActiveSlicers, slicerValues, setSlicerValues,
//   onCellEdit, onSchemaOverride, onAddColumn, onDeleteColumn,
//   onRowsChange, onRenameColumn, onAddRows, onMergedCellsChange
// }) => {
//   // Sub-table index
//   const [selectedTableIdx, setSelectedTableIdx] = useState(0);

//   // Slicer sidebar is OFF/HIDDEN by default
//   const [showFilterPanel, setShowFilterPanel] = useState(false);

//   // Search / sort / page
//   const [searchTerm, setSearchTerm] = useState('');
//   const [sortColumn, setSortColumn] = useState<string | null>(null);
//   const [sortDirection, setSortDirection] = useState<'asc' | 'desc'>('asc');
//   const [currentPage, setCurrentPage] = useState(1);
//   const [pageSize, setPageSize] = useState(50);

//   // Column toggles
//   const [columnDropdownOpen, setColumnDropdownOpen] = useState(false);
//   const [visibleColumns, setVisibleColumns] = useState<Record<string, boolean>>({});

//   // ── Excel Selection States ──
//   const [activeCell, setActiveCell] = useState<{ row: number; col: number } | null>(null); // row = pageRowIdx, col = colIdx
//   const [selectedCol, setSelectedCol] = useState<number | null>(null);
//   const [selectedRow, setSelectedRow] = useState<number | null>(null); // globalRowIdx

//   // Shift & Ctrl selection
//   const [selectedRange, setSelectedRange] = useState<{ startRow: number; startCol: number; endRow: number; endCol: number } | null>(null);
//   const [multiSelectedCells, setMultiSelectedCells] = useState<Set<string>>(new Set()); // Set of "pageRowIdx,colIdx"

//   // Editing state
//   const [editCell, setEditCell] = useState<{ row: number; col: number } | null>(null); // row = globalRowIdx, col = colIdx
//   const [editValue, setEditValue] = useState('');
//   const [cellEdits, setCellEdits] = useState<Record<number, Record<string, string>>>({});
//   const editInputRef = useRef<HTMLInputElement>(null);

//   // Undo / Redo stacks
//   const [undoStack, setUndoStack] = useState<any[][]>([]);
//   const [redoStack, setRedoStack] = useState<any[][]>([]);

//   // Column context menu
//   const [colMenu, setColMenu] = useState<{ col: number; x: number; y: number } | null>(null);
//   // Type override panel
//   const [typePanel, setTypePanel] = useState<{ colName: string; currentType: ColType; cls: 'Measure' | 'Dimension' } | null>(null);
//   // Local col type overrides
//   const [colTypeOverrides, setColTypeOverrides] = useState<Record<string, ColType>>({});
//   // Excel function
//   const [excelFunc, setExcelFunc] = useState<ExcelFunc>('SUM');

//   // Column Renaming inline
//   const [renameColIdx, setRenameColIdx] = useState<number | null>(null);
//   const [renameColValue, setRenameColValue] = useState('');

//   // Reset on sheet change
//   useEffect(() => {
//     setSelectedTableIdx(0);
//     setActiveCell(null); setSelectedCol(null); setSelectedRow(null);
//     setSelectedRange(null); setMultiSelectedCells(new Set());
//     setEditCell(null); setCellEdits({});
//     setColMenu(null); setTypePanel(null);
//     setColTypeOverrides({});
//     setUndoStack([]); setRedoStack([]);
//   }, [masterSheet.name]);

//   const activeTable = useMemo(() => {
//     if (masterSheet.tables && masterSheet.tables.length > 0) return masterSheet.tables[selectedTableIdx] || masterSheet.tables[0];
//     return masterSheet;
//   }, [masterSheet, selectedTableIdx]);

//   // Reset on table switch
//   useEffect(() => {
//     const init: Record<string, boolean> = {};
//     (activeTable.headers || []).forEach(h => { init[h] = true; });
//     setVisibleColumns(init);
//     setSearchTerm(''); setSortColumn(null); setCurrentPage(1);
//     setActiveCell(null); setSelectedCol(null); setSelectedRow(null);
//     setSelectedRange(null); setMultiSelectedCells(new Set());
//     setEditCell(null); setCellEdits({});
//     setColMenu(null); setTypePanel(null);
//     setUndoStack([]); setRedoStack([]);
//   }, [activeTable]);

//   const schema = (activeTable as any).schema;
//   const mergedCells: Array<{ startRow: number; startCol: number; endRow: number; endCol: number }> = (activeTable as any).mergedCells || [];

//   const colTypes = useMemo(() => {
//     const t: Record<string, ColType> = {};
//     (activeTable.headers || []).forEach(h => {
//       t[h] = colTypeOverrides[h] || detectColType(h, schema, activeTable.rows || []);
//     });
//     return t;
//   }, [activeTable, schema, colTypeOverrides]);

//   const categoricalHeaders = useMemo(() => {
//     const rows = activeTable.rows || [];
//     return (activeTable.headers || []).filter(h => {
//       const vals = new Set(rows.map((r: any) => String(r[h] || '').trim()).filter(Boolean));
//       return vals.size > 0 && vals.size < 20 && !/^(sno|s\.no\.|id|#)$/i.test(h);
//     });
//   }, [activeTable]);

//   const getSlicerOptions = (col: string): string[] => {
//     const vals = new Set<string>();
//     (activeTable.rows || []).forEach((r: any) => { const v = String(r[col] || '').trim(); if (v) vals.add(v); });
//     return Array.from(vals).sort();
//   };

//   // Processed rows (slicers + search + sort)
//   const processedRows = useMemo(() => {
//     let rows: any[] = activeTable.rows || [];
//     for (const [k, v] of Object.entries(slicerValues)) {
//       if (!v) continue;
//       const col = k.includes('::') ? k.split('::')[1] : k;
//       if (activeTable.headers.includes(col)) rows = rows.filter((r: any) => String(r[col] || '').trim() === v);
//     }
//     if (searchTerm) {
//       const t = searchTerm.toLowerCase();
//       rows = rows.filter((r: any) => Object.values(r).some(vv => String(vv).toLowerCase().includes(t)));
//     }
//     if (sortColumn) {
//       rows = [...rows].sort((a, b) => {
//         const va = a[sortColumn], vb = b[sortColumn];
//         if (typeof va === 'number' && typeof vb === 'number') return sortDirection === 'asc' ? va - vb : vb - va;
//         return sortDirection === 'asc' ? String(va || '').localeCompare(String(vb || '')) : String(vb || '').localeCompare(String(va || ''));
//       });
//     }
//     return rows;
//   }, [activeTable.rows, activeTable.headers, searchTerm, sortColumn, sortDirection, slicerValues]);

//   const totalPages = Math.ceil(processedRows.length / pageSize) || 1;
//   const paginatedRows = useMemo(() => {
//     const s = (currentPage - 1) * pageSize;
//     return processedRows.slice(s, s + pageSize);
//   }, [processedRows, currentPage, pageSize]);

//   const activeHeaders = (activeTable.headers || []).filter(h => visibleColumns[h]);

//   // Excel function calculation logic
//   const selectedValuesForFunc = useMemo(() => {
//     // 1. Column selection
//     if (selectedCol !== null && activeHeaders[selectedCol]) {
//       const colName = activeHeaders[selectedCol];
//       return processedRows.map((r: any) => Number(r[colName])).filter(v => !isNaN(v) && isFinite(v));
//     }
//     // 2. Row selection
//     if (selectedRow !== null && processedRows[selectedRow]) {
//       const rowObj = processedRows[selectedRow];
//       return activeHeaders.map(h => Number(rowObj[h])).filter(v => !isNaN(v) && isFinite(v));
//     }
//     // 3. Range selection
//     if (selectedRange) {
//       const minR = Math.min(selectedRange.startRow, selectedRange.endRow);
//       const maxR = Math.max(selectedRange.startRow, selectedRange.endRow);
//       const minC = Math.min(selectedRange.startCol, selectedRange.endCol);
//       const maxC = Math.max(selectedRange.startCol, selectedRange.endCol);
//       const vals: number[] = [];
//       for (let rIdx = minR; rIdx <= maxR; rIdx++) {
//         const globalRowIdx = (currentPage - 1) * pageSize + rIdx;
//         const rowObj = processedRows[globalRowIdx];
//         if (rowObj) {
//           for (let cIdx = minC; cIdx <= maxC; cIdx++) {
//             const h = activeHeaders[cIdx];
//             if (h) {
//               const numVal = Number(rowObj[h]);
//               if (!isNaN(numVal) && isFinite(numVal)) vals.push(numVal);
//             }
//           }
//         }
//       }
//       return vals;
//     }
//     return [];
//   }, [selectedCol, selectedRow, selectedRange, activeHeaders, processedRows, currentPage, pageSize]);

//   const funcResult = useMemo(() => computeExcelFunc(excelFunc, selectedValuesForFunc), [excelFunc, selectedValuesForFunc]);

//   // Cell address descriptor
//   const activeCellAddress = useMemo(() => {
//     if (selectedCol !== null) return `${colIndexToLetter(selectedCol)}:${colIndexToLetter(selectedCol)}`;
//     if (selectedRow !== null) return `${selectedRow + 1}:${selectedRow + 1}`;
//     if (selectedRange) {
//       const startAddress = `${colIndexToLetter(selectedRange.startCol)}${selectedRange.startRow + 1}`;
//       const endAddress = `${colIndexToLetter(selectedRange.endCol)}${selectedRange.endRow + 1}`;
//       return `${startAddress}:${endAddress}`;
//     }
//     if (!activeCell) return '';
//     const globalRow = (currentPage - 1) * pageSize + activeCell.row;
//     return `${colIndexToLetter(activeCell.col)}${globalRow + 1}`;
//   }, [activeCell, selectedCol, selectedRow, selectedRange, currentPage, pageSize]);

//   const getCellValue = useCallback((gi: number, col: string) => {
//     const orig = processedRows[gi]?.[col];
//     const ed = cellEdits[gi]?.[col];
//     return ed !== undefined ? ed : (orig != null ? String(orig) : '');
//   }, [processedRows, cellEdits]);

//   // Undo / Redo pushing
//   const pushToUndo = (currentRows: any[]) => {
//     setUndoStack(prev => [...prev, JSON.parse(JSON.stringify(currentRows))]);
//     setRedoStack([]);
//   };

//   const handleUndoClick = () => {
//     if (undoStack.length === 0) return;
//     const prevRows = undoStack[undoStack.length - 1];
//     setUndoStack(p => p.slice(0, -1));
//     setRedoStack(p => [...p, JSON.parse(JSON.stringify(activeTable.rows))]);
//     if (onRowsChange) onRowsChange(prevRows);
//   };

//   const handleRedoClick = () => {
//     if (redoStack.length === 0) return;
//     const nextRows = redoStack[redoStack.length - 1];
//     setRedoStack(p => p.slice(0, -1));
//     setUndoStack(p => [...p, JSON.parse(JSON.stringify(activeTable.rows))]);
//     if (onRowsChange) onRowsChange(nextRows);
//   };

//   // Expanding rows when user writes near the bottom (with 5-row backup/buffer)
//   const checkAndExpandRows = (rowIdx: number) => {
//     const total = (activeTable.rows || []).length;
//     if (rowIdx >= total - 5) {
//       if (onAddRows) onAddRows(20);
//     }
//   };

//   // Direct cell editing triggers
//   const startEdit = (gi: number, ci: number, col: string) => {
//     setEditCell({ row: gi, col: ci });
//     setEditValue(getCellValue(gi, col));
//     setTimeout(() => editInputRef.current?.focus(), 10);
//   };

//   const confirmEdit = (gi: number, col: string) => {
//     const currentRows = activeTable.rows || [];
//     pushToUndo(currentRows);

//     const updatedRows = [...currentRows];
//     if (updatedRows[gi]) {
//       updatedRows[gi] = { ...updatedRows[gi], [col]: editValue };
//     }
//     if (onRowsChange) onRowsChange(updatedRows);
//     if (onCellEdit) onCellEdit(gi, col, editValue);

//     setCellEdits(prev => ({ ...prev, [gi]: { ...(prev[gi] || {}), [col]: editValue } }));
//     setEditCell(null);

//     // Expand rows if near end
//     checkAndExpandRows(gi);
//   };

//   // Direct typing to start writing instantly (deletes old detail)
//   useEffect(() => {
//     const handleGlobalKeyDown = (e: KeyboardEvent) => {
//       if (editCell || !activeCell) return;
//       if (e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement) return;

//       const globalRowIdx = (currentPage - 1) * pageSize + activeCell.row;
//       const headerName = activeHeaders[activeCell.col];

//       // Printable single-character check and ignore control shortcuts
//       if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
//         e.preventDefault();
//         checkAndExpandRows(globalRowIdx);
//         setEditCell({ row: globalRowIdx, col: activeCell.col });
//         setEditValue(e.key); // starts writing directly with new typed char
//         setTimeout(() => editInputRef.current?.focus(), 10);
//       } else if (e.key === 'Backspace' || e.key === 'Delete') {
//         e.preventDefault();
//         const currentRows = activeTable.rows || [];
//         pushToUndo(currentRows);

//         const updatedRows = [...currentRows];
//         if (updatedRows[globalRowIdx]) {
//           updatedRows[globalRowIdx] = { ...updatedRows[globalRowIdx], [headerName]: '' };
//         }
//         if (onRowsChange) onRowsChange(updatedRows);
//         if (onCellEdit) onCellEdit(globalRowIdx, headerName, '');

//         setCellEdits(prev => ({
//           ...prev,
//           [globalRowIdx]: { ...(prev[globalRowIdx] || {}), [headerName]: '' }
//         }));
//       }
//     };

//     window.addEventListener('keydown', handleGlobalKeyDown);
//     return () => window.removeEventListener('keydown', handleGlobalKeyDown);
//   }, [activeCell, editCell, currentPage, pageSize, activeHeaders, activeTable.rows, onCellEdit, onRowsChange]);

//   const handleSort = (h: string) => {
//     if (sortColumn === h) setSortDirection(p => p === 'asc' ? 'desc' : 'asc');
//     else { setSortColumn(h); setSortDirection('asc'); }
//   };

//   const toggleAllColumns = (show: boolean) => {
//     const u: Record<string, boolean> = {};
//     (activeTable.headers || []).forEach(h => { u[h] = show; });
//     setVisibleColumns(u);
//   };

//   const handleExportCSV = () => {
//     const h = activeHeaders;
//     const csvRows = processedRows.map((row, i) =>
//       h.map(col => {
//         const v = cellEdits[i]?.[col] ?? row[col] ?? '';
//         return `"${String(v).replace(/"/g, '""')}"`;
//       }).join(',')
//     );
//     const csv = [h.map(c => `"${c}"`).join(','), ...csvRows].join('\n');
//     const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
//     const url = URL.createObjectURL(blob);
//     const link = document.createElement('a');
//     link.href = url;
//     link.download = `${cleanTableName(activeTable.name)}_export.csv`;
//     link.click();
//     URL.revokeObjectURL(url);
//   };

//   const applyTypeOverride = (colName: string, newType: ColType, cls: 'Measure' | 'Dimension') => {
//     setColTypeOverrides(p => ({ ...p, [colName]: newType }));
//     if (onSchemaOverride) onSchemaOverride(colName, newType, cls);
//     setTypePanel(null);
//   };

//   // Cell clicks (Shift + click, Ctrl + click, normal click)
//   const handleCellClick = (e: React.MouseEvent, pageRowIdx: number, colIdx: number) => {
//     const globalRowIdx = (currentPage - 1) * pageSize + pageRowIdx;
//     checkAndExpandRows(globalRowIdx);

//     if (e.shiftKey && activeCell) {
//       setSelectedRange({
//         startRow: activeCell.row,
//         startCol: activeCell.col,
//         endRow: pageRowIdx,
//         endCol: colIdx
//       });
//       setMultiSelectedCells(new Set());
//       setSelectedCol(null);
//       setSelectedRow(null);
//     } else if (e.ctrlKey || e.metaKey) {
//       setMultiSelectedCells(prev => {
//         const next = new Set(prev);
//         const key = `${pageRowIdx},${colIdx}`;
//         if (next.has(key)) next.delete(key);
//         else next.add(key);
//         return next;
//       });
//       setSelectedRange(null);
//       setSelectedCol(null);
//       setSelectedRow(null);
//     } else {
//       setActiveCell({ row: pageRowIdx, col: colIdx });
//       setSelectedRange(null);
//       setMultiSelectedCells(new Set());
//       setSelectedCol(null);
//       setSelectedRow(null);
//     }
//   };

//   // Merge selected range
//   const handleMergeRange = () => {
//     if (!selectedRange || !onMergedCellsChange) return;
//     const minR = Math.min(selectedRange.startRow, selectedRange.endRow);
//     const maxR = Math.max(selectedRange.startRow, selectedRange.endRow);
//     const minC = Math.min(selectedRange.startCol, selectedRange.endCol);
//     const maxC = Math.max(selectedRange.startCol, selectedRange.endCol);

//     const startGlobalRow = (currentPage - 1) * pageSize + minR;
//     const endGlobalRow = (currentPage - 1) * pageSize + maxR;

//     const newMerge = {
//       startRow: startGlobalRow,
//       startCol: minC,
//       endRow: endGlobalRow,
//       endCol: maxC
//     };

//     const currentRows = activeTable.rows || [];
//     pushToUndo(currentRows);

//     // Keey top-left value, clear other cells
//     const topColName = activeHeaders[minC];
//     const topVal = getCellValue(startGlobalRow, topColName);

//     const updatedRows = currentRows.map((rObj, rIdx) => {
//       if (rIdx >= startGlobalRow && rIdx <= endGlobalRow) {
//         const copy = { ...rObj };
//         for (let c = minC; c <= maxC; c++) {
//           const cName = activeHeaders[c];
//           if (cName) {
//             if (rIdx === startGlobalRow && c === minC) {
//               copy[cName] = topVal;
//             } else {
//               copy[cName] = '';
//             }
//           }
//         }
//         return copy;
//       }
//       return rObj;
//     });

//     if (onRowsChange) onRowsChange(updatedRows);
//     onMergedCellsChange([...mergedCells, newMerge]);
//     setSelectedRange(null);
//     alert('Selected cells successfully merged.');
//   };

//   // Split (unmerge) merged cell under active selection
//   const handleSplitRange = () => {
//     if (!activeCell || !onMergedCellsChange) return;
//     const globalRow = (currentPage - 1) * pageSize + activeCell.row;
//     const colIdx = activeCell.col;

//     const targetRange = mergedCells.find(m =>
//       globalRow >= m.startRow && globalRow <= m.endRow &&
//       colIdx >= m.startCol && colIdx <= m.endCol
//     );

//     if (targetRange) {
//       onMergedCellsChange(mergedCells.filter(m => m !== targetRange));
//       alert('Cell split successfully.');
//     }
//   };

//   const startRenameColumn = (ci: number, name: string) => {
//     setRenameColIdx(ci);
//     setRenameColValue(name);
//   };

//   // Column inline renaming
//   const handleColumnNameChange = (e: React.KeyboardEvent | React.FocusEvent, oldName: string) => {
//     const isEnter = e.type === 'keydown' && (e as React.KeyboardEvent).key === 'Enter';
//     const isBlur = e.type === 'blur';
//     if (isEnter || isBlur) {
//       const newName = renameColValue.trim();
//       if (newName && newName !== oldName && onRenameColumn) {
//         onRenameColumn(oldName, newName);
//       }
//       setRenameColIdx(null);
//     }
//   };

//   // Close col menu on click
//   useEffect(() => {
//     const h = (e: MouseEvent) => { if (colMenu) setColMenu(null); };
//     document.addEventListener('mousedown', h);
//     return () => document.removeEventListener('mousedown', h);
//   }, [colMenu]);

//   // Check if cell is covered by merge definition
//   const getMergedCellCover = useCallback((globalRow: number, colIdx: number) => {
//     const match = mergedCells.find(m =>
//       globalRow >= m.startRow && globalRow <= m.endRow &&
//       colIdx >= m.startCol && colIdx <= m.endCol
//     );
//     if (!match) return null;
//     const isTopLeft = globalRow === match.startRow && colIdx === match.startCol;
//     return {
//       isTopLeft,
//       rowSpan: match.endRow - match.startRow + 1,
//       colSpan: match.endCol - match.startCol + 1
//     };
//   }, [mergedCells]);

//   // Render
//   return (
//     <div className="space-y-3" onClick={() => { if (colMenu) setColMenu(null); }}>

//       {/* Multi-table selector */}
//       {masterSheet.tables && masterSheet.tables.length > 1 && (
//         <div className="bg-gradient-to-r from-blue-50 to-indigo-50 border border-blue-100 rounded-xl p-3 flex items-center gap-3 flex-wrap">
//           <div className="flex items-center gap-1.5 text-blue-800 font-bold text-xs uppercase tracking-wider">
//             <Database className="w-4 h-4" /><span>Tables</span>
//           </div>
//           {masterSheet.tables.map((t, ti) => (
//             <button key={ti} onClick={() => setSelectedTableIdx(ti)}
//               className={`px-3 py-1 rounded-lg text-xs font-bold border transition-all ${selectedTableIdx === ti ? 'bg-blue-600 border-blue-600 text-white' : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'}`}>
//               {cleanTableName(t.name)} ({t.rows.length}r)
//             </button>
//           ))}
//         </div>
//       )}

//       {/* Column Type / Insert panel */}
//       {typePanel && (
//         <div className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4" onClick={() => setTypePanel(null)}>
//           <div className="bg-white rounded-2xl p-6 shadow-2xl min-w-[320px] space-y-4 border border-slate-200" onClick={e => e.stopPropagation()}>
//             <div className="flex items-center justify-between">
//               <h3 className="font-black text-slate-800 text-sm">Change Column Type</h3>
//               <button onClick={() => setTypePanel(null)}><X className="w-4 h-4 text-slate-400 hover:text-slate-700" /></button>
//             </div>
//             <div className="text-xs text-slate-500 font-medium">Column: <span className="text-blue-700 font-black">{typePanel.colName}</span></div>
//             <div className="space-y-1.5">
//               <p className="text-[10px] font-black text-slate-500 uppercase tracking-wider">Data Type</p>
//               {(['numeric', 'text', 'date'] as ColType[]).map(t => (
//                 <button key={t} onClick={() => setTypePanel(p => p ? { ...p, currentType: t } : null)}
//                   className={`w-full flex items-center gap-2 px-3 py-2 rounded-lg border text-xs font-bold transition-all ${typePanel.currentType === t ? 'bg-blue-600 border-blue-600 text-white' : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'}`}>
//                   <ColTypeIcon type={t} />{t.charAt(0).toUpperCase() + t.slice(1)}
//                 </button>
//               ))}
//             </div>
//             <div className="space-y-1.5">
//               <p className="text-[10px] font-black text-slate-500 uppercase tracking-wider">Classification</p>
//               {(['Measure', 'Dimension'] as const).map(c => (
//                 <button key={c} onClick={() => setTypePanel(p => p ? { ...p, cls: c } : null)}
//                   className={`w-full px-3 py-2 rounded-lg border text-xs font-bold transition-all ${typePanel.cls === c ? 'bg-emerald-600 border-emerald-600 text-white' : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'}`}>
//                   {c === 'Measure' ? '# Measure (sums & avgs)' : 'A Dimension (groups & details)'}
//                 </button>
//               ))}
//             </div>
//             <button onClick={() => applyTypeOverride(typePanel.colName, typePanel.currentType, typePanel.cls)}
//               className="w-full bg-blue-600 text-white rounded-xl py-2 text-xs font-black hover:bg-blue-700 flex items-center justify-center gap-2">
//               <Save className="w-3.5 h-3.5" />Apply Changes
//             </button>
//           </div>
//         </div>
//       )}

//       {/* Header context menu */}
//       {colMenu && (
//         <div className="fixed bg-white border border-slate-200 rounded-xl shadow-2xl z-50 py-1 min-w-[200px]"
//           style={{ top: colMenu.y, left: colMenu.x }}
//           onClick={e => e.stopPropagation()}>
//           {[
//             { label: 'Sort A → Z', icon: ArrowUpDown, action: () => { setSortColumn(activeHeaders[colMenu.col]); setSortDirection('asc'); setColMenu(null); } },
//             { label: 'Sort Z → A', icon: ArrowUpDown, action: () => { setSortColumn(activeHeaders[colMenu.col]); setSortDirection('desc'); setColMenu(null); } },
//             { label: 'Insert Column Left', icon: ArrowLeft, action: () => { if (onAddColumn) onAddColumn('left', activeHeaders[colMenu.col], 'NewCol'); setColMenu(null); } },
//             { label: 'Insert Column Right', icon: ArrowRight, action: () => { if (onAddColumn) onAddColumn('right', activeHeaders[colMenu.col], 'NewCol'); setColMenu(null); } },
//             { label: 'Change Column Type', icon: Settings2, action: () => { const col = activeHeaders[colMenu.col]; setTypePanel({ colName: col, currentType: colTypes[col], cls: (schema?.[col]?.classification) || 'Measure' }); setColMenu(null); } },
//             { label: 'Rename Column', icon: Edit3, action: () => { setRenameColIdx(colMenu.col); setRenameColValue(activeHeaders[colMenu.col]); setColMenu(null); } },
//             { label: 'Hide Column', icon: AlignLeft, action: () => { setVisibleColumns(p => ({ ...p, [activeHeaders[colMenu.col]]: false })); setColMenu(null); } },
//             { label: 'Delete Column', icon: Trash2, action: () => { if (onDeleteColumn) onDeleteColumn(activeHeaders[colMenu.col]); setColMenu(null); } },
//           ].map(item => (
//             <button key={item.label} onClick={item.action}
//               className="w-full flex items-center gap-2.5 px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 transition-colors text-left">
//               <item.icon className="w-3.5 h-3.5 text-slate-400" />{item.label}
//             </button>
//           ))}
//         </div>
//       )}

//       <div className="flex flex-col lg:flex-row gap-4 items-start">
//         {/* Sidebar filters (collapsed by default) */}
//         {showFilterPanel && (
//           <div className="w-full lg:w-52 shrink-0 bg-white border border-slate-200 rounded-2xl p-4 shadow-sm space-y-3">
//             <div className="flex items-center justify-between border-b border-slate-100 pb-2">
//               <span className="text-xs font-black text-slate-700 uppercase tracking-wider">Slicers</span>
//               {activeSlicers.filter(s => activeTable.headers.includes(s)).length > 0 && (
//                 <button onClick={() => {
//                   setActiveSlicers(p => p.filter(s => !activeTable.headers.includes(s)));
//                   setSlicerValues(p => { const c = { ...p }; activeTable.headers.forEach(h => delete c[h]); return c; });
//                 }} className="text-[10px] text-rose-500 hover:underline font-bold">Clear All</button>
//               )}
//             </div>
//             <select value="" onChange={e => {
//               if (e.target.value && !activeSlicers.includes(e.target.value)) {
//                 setActiveSlicers(p => [...p, e.target.value]);
//                 setSlicerValues(p => ({ ...p, [e.target.value]: '' }));
//               }
//               e.target.value = '';
//             }} className="w-full bg-slate-50 border border-slate-200 rounded-lg p-1.5 text-[11px] focus:outline-none focus:border-blue-500">
//               <option value="" disabled>Add filter column...</option>
//               {categoricalHeaders.filter(c => !activeSlicers.includes(c)).map(c => <option key={c} value={c}>{c}</option>)}
//             </select>
//             <div className="space-y-2 pt-1 border-t border-slate-100">
//               {activeSlicers.filter(s => activeTable.headers.includes(s)).length === 0
//                 ? <p className="text-[10px] text-slate-400 italic">No active filters</p>
//                 : activeSlicers.filter(col => activeTable.headers.includes(col)).map(col => {
//                   const opts = getSlicerOptions(col);
//                   return (
//                     <div key={col} className="p-2 bg-slate-50 rounded-xl border border-slate-200 relative space-y-1">
//                       <button onClick={() => { setActiveSlicers(p => p.filter(c => c !== col)); setSlicerValues(p => { const c2 = { ...p }; delete c2[col]; return c2; }); }}
//                         className="absolute top-2 right-2 text-slate-400 hover:text-rose-600"><X className="w-3 h-3" /></button>
//                       <label className="block text-[10px] font-black text-slate-600 uppercase truncate max-w-[80%]">{col}</label>
//                       <select value={slicerValues[col] || ''} onChange={e => setSlicerValues(p => ({ ...p, [col]: e.target.value }))}
//                         className="w-full text-[10px] bg-white border border-slate-200 rounded px-2 py-1 focus:outline-none focus:border-blue-500 font-semibold">
//                         <option value="">All ({opts.length})</option>
//                         {opts.map(o => <option key={o} value={o}>{o}</option>)}
//                       </select>
//                     </div>
//                   );
//                 })
//               }
//             </div>
//           </div>
//         )}

//         {/* Excel Grid Card */}
//         <div className="flex-1 bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden w-full">
//           {/* Toolbar */}
//           <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2.5 border-b border-slate-100 bg-slate-50/50">
//             <div className="flex items-center gap-2 flex-wrap">
//               {/* Address indicator */}
//               <div className="bg-white border border-slate-200 rounded-lg px-2.5 py-1 min-w-[70px] text-center shadow-inner">
//                 <span className="text-xs font-mono font-black text-blue-600">{activeCellAddress || '—'}</span>
//               </div>
//               {/* Formula fx input bar */}
//               <div className="flex items-center gap-1.5 bg-white border border-slate-200 rounded-lg px-3 py-1 min-w-[140px] max-w-[240px]">
//                 <span className="text-[10px] text-slate-400 font-bold italic select-none">fx</span>
//                 <span className="text-xs text-slate-700 truncate flex-1 font-medium">
//                   {activeCell ? getCellValue((currentPage - 1) * pageSize + activeCell.row, activeHeaders[activeCell.col]) : ''}
//                 </span>
//               </div>

//               {/* Undo / Redo controls */}
//               <div className="flex items-center border border-slate-200 rounded-lg bg-white overflow-hidden shadow-sm">
//                 <button onClick={handleUndoClick} disabled={undoStack.length === 0} title="Undo"
//                   className="p-1.5 hover:bg-slate-50 border-r border-slate-150 disabled:opacity-30 transition-all">
//                   <Undo2 className="w-3.5 h-3.5 text-slate-600" />
//                 </button>
//                 <button onClick={handleRedoClick} disabled={redoStack.length === 0} title="Redo"
//                   className="p-1.5 hover:bg-slate-50 disabled:opacity-30 transition-all">
//                   <Redo2 className="w-3.5 h-3.5 text-slate-600" />
//                 </button>
//               </div>

//               {/* Cell Merge / Split buttons */}
//               {onMergedCellsChange && (
//                 <div className="flex items-center border border-slate-200 rounded-lg bg-white overflow-hidden shadow-sm">
//                   <button onClick={handleMergeRange} disabled={!selectedRange} title="Merge Selected Range"
//                     className="p-1.5 hover:bg-slate-50 border-r border-slate-150 disabled:opacity-30 transition-all flex items-center gap-1 text-[10px] font-black text-slate-700">
//                     <Merge className="w-3.5 h-3.5 text-slate-600" />Merge
//                   </button>
//                   <button onClick={handleSplitRange} title="Split Merged Cell"
//                     className="p-1.5 hover:bg-slate-50 disabled:opacity-30 transition-all flex items-center gap-1 text-[10px] font-black text-slate-700">
//                     <Split className="w-3.5 h-3.5 text-slate-600" />Split
//                   </button>
//                 </div>
//               )}

//               {/* Excel auto calculations (SUM / AVERAGE...) */}
//               {(selectedCol !== null || selectedRow !== null || selectedRange !== null) && (
//                 <div className="flex items-center gap-1.5 bg-emerald-50 border border-emerald-255 rounded-lg px-3 py-1 animate-fadeIn">
//                   <TrendingUp className="w-3 h-3 text-emerald-600 shrink-0" />
//                   <select value={excelFunc} onChange={e => setExcelFunc(e.target.value as ExcelFunc)}
//                     className="text-[10px] font-black text-emerald-700 bg-transparent border-0 outline-none cursor-pointer">
//                     {EXCEL_FUNCTIONS.map(f => <option key={f} value={f}>{f}</option>)}
//                   </select>
//                   <span className="text-[10px] font-bold text-emerald-600">=</span>
//                   <span className="text-xs font-black text-emerald-800">{fmtNum(funcResult)}</span>
//                   <span className="text-[9px] text-emerald-500 ml-0.5">({selectedValuesForFunc.length} values)</span>
//                 </div>
//               )}

//               {/* Slicers sidebar toggle */}
//               <button onClick={() => setShowFilterPanel(!showFilterPanel)}
//                 className={`inline-flex items-center gap-1 px-2.5 py-1.5 text-[10px] font-bold rounded-lg border transition-all shadow-sm ${showFilterPanel ? 'bg-blue-50 border-blue-200 text-blue-700' : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'}`}>
//                 <Search className="w-3 h-3" />Slicers ({activeSlicers.filter(s => activeTable.headers.includes(s)).length})
//               </button>
//             </div>
//             <div className="flex items-center gap-2">
//               <div className="relative">
//                 <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
//                 <input type="text" placeholder="Search..." value={searchTerm}
//                   onChange={e => { setSearchTerm(e.target.value); setCurrentPage(1); }}
//                   className="text-xs pl-8 pr-3 py-1.5 bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-blue-500 w-32" />
//               </div>
//               <div className="relative">
//                 <button onClick={() => setColumnDropdownOpen(!columnDropdownOpen)}
//                   className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[10px] font-bold text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50">
//                   <Columns className="w-3 h-3 text-slate-500" />Cols ({activeHeaders.length}/{(activeTable.headers || []).length})
//                 </button>
//                 {columnDropdownOpen && (
//                   <div className="absolute right-0 mt-1 w-56 bg-white border border-slate-200 rounded-xl shadow-xl z-50 p-3 max-h-72 overflow-y-auto">
//                     <div className="flex items-center justify-between pb-2 mb-2 border-b border-slate-100 text-xs font-bold text-slate-700">
//                       <span>Columns</span>
//                       <div className="flex gap-2">
//                         <button onClick={() => toggleAllColumns(true)} className="text-blue-600 hover:underline">All</button>
//                         <button onClick={() => toggleAllColumns(false)} className="text-slate-400 hover:underline">None</button>
//                       </div>
//                     </div>
//                     {(activeTable.headers || []).map(h => (
//                       <label key={h} className="flex items-center gap-2 text-xs text-slate-700 hover:bg-slate-50 p-1 rounded cursor-pointer">
//                         <input type="checkbox" checked={!!visibleColumns[h]} onChange={() => setVisibleColumns(p => ({ ...p, [h]: !p[h] }))}
//                           className="rounded border-slate-300 text-blue-600" />
//                         <ColTypeIcon type={colTypes[h]} /><span className="truncate">{h}</span>
//                       </label>
//                     ))}
//                   </div>
//                 )}
//               </div>
//               <button onClick={handleExportCSV}
//                 className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[10px] font-bold text-white bg-blue-600 hover:bg-blue-700 rounded-lg shadow-sm">
//                 <Download className="w-3 h-3" />Export CSV
//               </button>
//             </div>
//           </div>

//           {/* Table metadata bar */}
//           <div className="flex items-center gap-3 px-4 py-1 bg-slate-50 border-b border-slate-100 text-[10px] text-slate-500 font-semibold flex-wrap">
//             <span className="flex items-center gap-1"><Database className="w-3 h-3" />{processedRows.length.toLocaleString()} rows × {activeHeaders.length} cols</span>
//             {selectedCol !== null && <span className="text-blue-600 font-black">Column {colIndexToLetter(selectedCol)} selected</span>}
//             {selectedRow !== null && <span className="text-blue-600 font-black">Row {selectedRow + 1} selected</span>}
//             {selectedRange && <span className="text-indigo-600 font-black">Range selected</span>}
//             {editCell !== null && <span className="text-amber-600 flex items-center gap-1"><Edit3 className="w-3 h-3 text-slate-600" />Editing {activeCellAddress} — Enter/Tab confirm · Esc cancel</span>}
//             {Object.keys(cellEdits).length > 0 && <span className="text-emerald-600">{Object.keys(cellEdits).length} row(s) edited</span>}
//           </div>

//           {/* Grid table container */}
//           <div className="overflow-auto" style={{ maxHeight: '60vh' }}>
//             <table className="text-xs border-collapse" style={{ tableLayout: 'fixed', minWidth: '100%' }}>
//               <thead style={{ position: 'sticky', top: 0, zIndex: 20 }}>
//                 {/* Column letter row */}
//                 <tr className="bg-slate-100 border-b border-slate-300">
//                   <th className="min-w-[48px] w-12 bg-slate-200 border-r border-b border-slate-300 text-center text-slate-500 font-black text-[9px] select-none"
//                     style={{ position: 'sticky', left: 0, zIndex: 30 }}>
//                     {cleanTableName(activeTable.name).slice(0, 3).toUpperCase()}
//                   </th>
//                   {activeHeaders.map((h, ci) => (
//                     <th key={h} style={{ width: 160 }}
//                       className={`min-w-[130px] px-2 py-1 text-center font-black text-[9px] border-r border-slate-300 cursor-pointer select-none transition-all ${selectedCol === ci ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-500 hover:bg-blue-100 hover:text-blue-700'}`}
//                       onClick={() => { setSelectedCol(p => p === ci ? null : ci); setSelectedRow(null); setSelectedRange(null); }}
//                       onContextMenu={e => { e.preventDefault(); setColMenu({ col: ci, x: e.clientX, y: e.clientY }); }}>
//                       {colIndexToLetter(ci)}
//                     </th>
//                   ))}
//                 </tr>
//                 {/* Column Name row */}
//                 <tr className="bg-white border-b border-slate-200">
//                   <th className="min-w-[48px] w-12 bg-slate-50 border-r border-slate-200 text-center text-slate-400 font-black text-[9px] select-none"
//                     style={{ position: 'sticky', left: 0, zIndex: 30 }}>#</th>
//                   {activeHeaders.map((h, ci) => {
//                     const isRenaming = renameColIdx === ci;
//                     return (
//                       <th key={h} style={{ width: 160 }}
//                         onDoubleClick={() => startRenameColumn(ci, h)}
//                         onContextMenu={e => { e.preventDefault(); setColMenu({ col: ci, x: e.clientX, y: e.clientY }); }}
//                         className={`min-w-[130px] px-2 py-1.5 text-left text-[10px] font-black border-r border-slate-200 cursor-pointer group select-none transition-all ${selectedCol === ci ? 'bg-blue-50 text-blue-800' : 'text-slate-700 hover:bg-slate-50'}`}>
//                         {isRenaming ? (
//                           <input value={renameColValue} onChange={e => setRenameColValue(e.target.value)}
//                             onKeyDown={e => handleColumnNameChange(e, h)} onBlur={e => handleColumnNameChange(e, h)}
//                             className="w-full text-xs font-black border border-blue-400 rounded px-1 outline-none text-slate-900"
//                             autoFocus />
//                         ) : (
//                           <div className="flex items-center gap-1.5 min-w-0">
//                             <ColTypeIcon type={colTypes[h]} />
//                             <span className="truncate flex-1" title={h}>{h}</span>
//                             <ArrowUpDown className="w-2.5 h-2.5 text-slate-300 group-hover:text-blue-500 shrink-0" />
//                           </div>
//                         )}
//                         {sortColumn === h && <div className="w-full h-0.5 bg-blue-500 mt-0.5 rounded" />}
//                       </th>
//                     );
//                   })}
//                 </tr>
//               </thead>
//               <tbody>
//                 {paginatedRows.length > 0 ? paginatedRows.map((row, pri) => {
//                   const gi = (currentPage - 1) * pageSize + pri;
//                   const isRowSel = selectedRow === gi;

//                   return (
//                     <tr key={pri} className={`border-b border-slate-100 transition-colors ${isRowSel ? 'bg-blue-50/40' : 'hover:bg-slate-50/50'}`}>
//                       {/* Row index / header (click to select entire row) */}
//                       <td className={`min-w-[48px] w-12 text-center font-mono font-black text-[10px] border-r border-slate-200 cursor-pointer select-none transition-all ${isRowSel ? 'bg-blue-600 text-white' : 'bg-slate-50 text-slate-400 hover:bg-slate-200 hover:text-slate-800'}`}
//                         style={{ position: 'sticky', left: 0, zIndex: 10, height: 26 }}
//                         onClick={() => { setSelectedRow(p => p === gi ? null : gi); setSelectedCol(null); setSelectedRange(null); }}>
//                         {gi + 1}
//                       </td>
//                       {activeHeaders.map((h, ci) => {
//                         const isCellActive = activeCell?.row === pri && activeCell?.col === ci;
//                         const isEditing = editCell?.row === gi && editCell?.col === ci;
//                         const hasEdit = cellEdits[gi]?.[h] !== undefined;

//                         // Selection checks
//                         const inRange = selectedRange && (
//                           (() => {
//                             const minR = Math.min(selectedRange.startRow, selectedRange.endRow);
//                             const maxR = Math.max(selectedRange.startRow, selectedRange.endRow);
//                             const minC = Math.min(selectedRange.startCol, selectedRange.endCol);
//                             const maxC = Math.max(selectedRange.startCol, selectedRange.endCol);
//                             return pri >= minR && pri <= maxR && ci >= minC && ci <= maxC;
//                           })()
//                         );
//                         const inMulti = multiSelectedCells.has(`${pri},${ci}`);
//                         const isColSel = selectedCol === ci;

//                         const isHighlighted = isCellActive || isRowSel || isColSel || inRange || inMulti;

//                         // Merge details
//                         const mergeCover = getMergedCellCover(gi, ci);
//                         if (mergeCover && !mergeCover.isTopLeft) {
//                           return null; // Skip non-top-left cells of a merged cell
//                         }

//                         const rawVal = getCellValue(gi, h);
//                         const isNum = colTypes[h] === 'numeric';

//                         return (
//                           <td key={h} style={{ width: 160, height: 26, ...(hasEdit ? { borderTop: '2px solid #10b981' } : {}) }}
//                             rowSpan={mergeCover?.rowSpan} colSpan={mergeCover?.colSpan}
//                             className={`min-w-[130px] px-2 py-0 border-r border-slate-100 cursor-cell select-none transition-all ${isCellActive ? 'outline outline-2 outline-blue-500 outline-offset-[-2px] bg-blue-50/40 relative z-10' : ''} ${isHighlighted && !isCellActive ? 'bg-blue-50/20' : ''} ${isNum ? 'text-right font-mono' : 'text-left'}`}
//                             onClick={e => handleCellClick(e, pri, ci)}
//                             onDoubleClick={() => startEdit(gi, ci, h)}>
//                             {isEditing ? (
//                               <input ref={editInputRef} value={editValue} onChange={e => setEditValue(e.target.value)}
//                                 onKeyDown={e => {
//                                   if (e.key === 'Enter') confirmEdit(gi, h);
//                                   if (e.key === 'Escape') setEditCell(null);
//                                   if (e.key === 'Tab') { e.preventDefault(); confirmEdit(gi, h); const nc = ci + 1; if (nc < activeHeaders.length) startEdit(gi, nc, activeHeaders[nc]); }
//                                 }}
//                                 onBlur={() => confirmEdit(gi, h)}
//                                 className="w-full bg-white border-0 outline-none text-xs font-medium text-slate-900 px-0"
//                                 style={{ height: 24 }} />
//                             ) : (
//                               <span className={`block truncate text-[11px] py-1 ${isNum ? 'text-slate-800 font-semibold' : 'text-slate-700'} ${hasEdit ? 'text-emerald-700 font-semibold' : ''}`}>
//                                 {isNum && rawVal !== '' && !isNaN(Number(rawVal))
//                                   ? Number(rawVal).toLocaleString('en-IN', { maximumFractionDigits: 4 })
//                                   : rawVal}
//                               </span>
//                             )}
//                           </td>
//                         );
//                       })}
//                     </tr>
//                   );
//                 }) : (
//                   <tr><td colSpan={activeHeaders.length + 1} className="py-12 text-center text-slate-400 text-xs italic">No records match your search.</td></tr>
//                 )}
//               </tbody>
//             </table>
//           </div>

//           {/* Pagination */}
//           <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2 border-t border-slate-100 bg-slate-50/50">
//             <div className="text-[10px] text-slate-500">
//               Rows{' '}
//               <span className="font-bold text-slate-700">{processedRows.length === 0 ? 0 : (currentPage - 1) * pageSize + 1}</span>
//               {'\u2013'}
//               <span className="font-bold text-slate-700">{Math.min(currentPage * pageSize, processedRows.length)}</span>
//               {' of '}<span className="font-bold text-slate-700">{processedRows.length.toLocaleString()}</span>
//             </div>
//             <div className="flex items-center gap-3">
//               <div className="flex items-center gap-1.5 text-[10px] text-slate-600">
//                 <span>Per page:</span>
//                 <select value={pageSize} onChange={e => { setPageSize(Number(e.target.value)); setCurrentPage(1); }}
//                   className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[10px] focus:outline-none">
//                   {[25, 50, 100, 200, 500].map(s => <option key={s} value={s}>{s}</option>)}
//                 </select>
//               </div>
//               <div className="flex items-center gap-1">
//                 <button disabled={currentPage === 1} onClick={() => setCurrentPage(p => Math.max(p - 1, 1))}
//                   className="p-1 rounded border border-slate-200 text-slate-500 hover:bg-slate-100 disabled:opacity-40"><ChevronLeft className="w-3.5 h-3.5" /></button>
//                 <span className="text-[10px] text-slate-600 px-1"><span className="font-bold">{currentPage}</span> / <span className="font-bold">{totalPages}</span></span>
//                 <button disabled={currentPage === totalPages} onClick={() => setCurrentPage(p => Math.min(p + 1, totalPages))}
//                   className="p-1 rounded border border-slate-200 text-slate-500 hover:bg-slate-100 disabled:opacity-40"><ChevronRight className="w-3.5 h-3.5" /></button>
//               </div>
//             </div>
//           </div>
//         </div>
//       </div>
//     </div>
//   );
// };
import React, { useState, useMemo, useCallback, useRef, useEffect } from 'react';
import {
  Search, Download, ArrowUpDown, Columns, ChevronLeft, ChevronRight,
  Database, X, Hash, Type, Calendar, Edit3, TrendingUp, Save,
  ArrowLeft, ArrowRight, Settings2, AlignLeft, Trash2, Plus, FileText,
  Undo2, Redo2, Merge, Split, Sigma, AlertTriangle
} from 'lucide-react';
import { ParsedSheet } from '../types/debt';
import { cleanTableName } from '../utils/formatters';

// ── Types ───────────────────────────────────────────────────────────────────
interface MasterDataViewerProps {
  masterSheet: ParsedSheet;
  onExport: () => void;
  activeSlicers: string[];
  setActiveSlicers: React.Dispatch<React.SetStateAction<string[]>>;
  slicerValues: Record<string, string>;
  setSlicerValues: React.Dispatch<React.SetStateAction<Record<string, string>>>;
  onCellEdit?: (rowIndex: number, colName: string, newValue: string) => void;
  onSchemaOverride?: (colName: string, dataType: string, classification: 'Measure' | 'Dimension') => void;
  onAddColumn?: (position: 'left' | 'right', nearColName: string, newName: string) => void;
  onDeleteColumn?: (colName: string) => void;
  onRowsChange?: (newRows: any[]) => void;
  onRenameColumn?: (oldName: string, newName: string) => void;
  onAddRows?: (count: number) => void;
  onMergedCellsChange?: (merged: Array<{ startRow: number; startCol: number; endRow: number; endCol: number }>) => void;
}

type ColType = 'numeric' | 'date' | 'text';
type ExcelFunc = 'SUM' | 'AVERAGE' | 'COUNT' | 'COUNTA' | 'MIN' | 'MAX' | 'MEDIAN' | 'STDEV' | 'VAR';
const EXCEL_FUNCTIONS: ExcelFunc[] = ['SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MIN', 'MAX', 'MEDIAN', 'STDEV', 'VAR'];

type EffectiveSelection = { minR: number; maxR: number; minC: number; maxC: number };

// Function catalog used for the "=" formula-bar autocomplete
const FUNCTION_LIST: { name: string; hint: string }[] = [
  { name: 'SUM', hint: 'SUM(range) — adds numbers' },
  { name: 'AVERAGE', hint: 'AVERAGE(range) — mean value' },
  { name: 'COUNT', hint: 'COUNT(range) — counts numbers' },
  { name: 'COUNTA', hint: 'COUNTA(range) — counts non-blank cells' },
  { name: 'MIN', hint: 'MIN(range)' },
  { name: 'MAX', hint: 'MAX(range)' },
  { name: 'MEDIAN', hint: 'MEDIAN(range)' },
  { name: 'STDEV', hint: 'STDEV(range)' },
  { name: 'VAR', hint: 'VAR(range)' },
  { name: 'IF', hint: 'IF(condition, then, else)' },
  { name: 'ROUND', hint: 'ROUND(number, digits)' },
  { name: 'ABS', hint: 'ABS(number)' },
  { name: 'CONCAT', hint: 'CONCAT(a, b, ...)' },
  { name: 'CONCATENATE', hint: 'CONCATENATE(a, b, ...)' },
  { name: 'AND', hint: 'AND(a, b, ...)' },
  { name: 'OR', hint: 'OR(a, b, ...)' },
  { name: 'NOT', hint: 'NOT(value)' },
  { name: 'LEN', hint: 'LEN(text)' },
  { name: 'UPPER', hint: 'UPPER(text)' },
  { name: 'LOWER', hint: 'LOWER(text)' },
  { name: 'TRIM', hint: 'TRIM(text)' },
  { name: 'TODAY', hint: "TODAY() — today's date" },
];

// ── Helpers ─────────────────────────────────────────────────────────────────
function colIndexToLetter(idx: number): string {
  let result = '';
  let n = idx;
  do {
    result = String.fromCharCode(65 + (n % 26)) + result;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return result;
}

function letterToColIndex(letters: string): number {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    n = n * 26 + (letters.charCodeAt(i) - 64);
  }
  return n - 1;
}

function parseCellRef(ref: string): { col: number; row: number } | null {
  const m = /^([A-Za-z]{1,3})(\d+)$/.exec(ref);
  if (!m) return null;
  return { col: letterToColIndex(m[1].toUpperCase()), row: parseInt(m[2], 10) };
}

function detectColType(colName: string, schema: any, rows: any[]): ColType {
  if (schema?.[colName]?.data_type) {
    const dt = String(schema[colName].data_type).toLowerCase();
    if (dt.includes('date') || dt.includes('time')) return 'date';
    if (dt.includes('num') || dt.includes('int') || dt.includes('float') || dt.includes('decimal')) return 'numeric';
  }
  const sample = rows.slice(0, 15).map((r: any) => r[colName]).filter((v: any) => v != null && v !== '');
  if (sample.length === 0) return 'text';
  if (sample.every((v: any) => !isNaN(Number(v)))) return 'numeric';
  if (sample.every((v: any) => /^\d{4}[-\/]\d{2}[-\/]\d{2}|^\d{1,2}[-\/]\d{1,2}[-\/]\d{2,4}/i.test(String(v)))) return 'date';
  return 'text';
}

function computeExcelFunc(fn: ExcelFunc, values: number[]): number {
  if (values.length === 0) return 0;
  const sum = values.reduce((a, b) => a + b, 0);
  switch (fn) {
    case 'SUM': return sum;
    case 'AVERAGE': return sum / values.length;
    case 'COUNT': case 'COUNTA': return values.length;
    case 'MIN': return Math.min(...values);
    case 'MAX': return Math.max(...values);
    case 'MEDIAN': {
      const s = [...values].sort((a, b) => a - b);
      const m = Math.floor(s.length / 2);
      return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
    }
    case 'STDEV': {
      const avg = sum / values.length;
      return Math.sqrt(values.reduce((a, b) => a + Math.pow(b - avg, 2), 0) / values.length);
    }
    case 'VAR': {
      const avg = sum / values.length;
      return values.reduce((a, b) => a + Math.pow(b - avg, 2), 0) / values.length;
    }
    default: return 0;
  }
}

function fmtNum(n: number): string {
  if (!isFinite(n)) return '—';
  return n.toLocaleString('en-IN', { maximumFractionDigits: 4 });
}

function ColTypeIcon({ type }: { type: ColType }) {
  if (type === 'numeric') return <Hash className="w-3 h-3 text-blue-500 shrink-0" />;
  if (type === 'date') return <Calendar className="w-3 h-3 text-violet-500 shrink-0" />;
  return <Type className="w-3 h-3 text-slate-400 shrink-0" />;
}

// ── Formula Engine ──────────────────────────────────────────────────────────
// Supports: + - * / ^ ( ), comparisons (= <> < > <= >=), cell refs (A1),
// ranges (A1:B10) as function args, string literals "like this",
// and functions: SUM AVERAGE COUNT COUNTA MIN MAX MEDIAN STDEV VAR IF ROUND
// ABS CONCAT CONCATENATE AND OR NOT LEN UPPER LOWER TRIM TODAY

class FormulaError extends Error { }

type FToken = { type: 'NUMBER' | 'STRING' | 'CELLREF' | 'IDENT' | 'OP'; value: string };

function tokenizeFormula(src: string): FToken[] {
  const tokens: FToken[] = [];
  const re = /\s*(?:("([^"]*)")|(\d+\.\d+|\d+)|([A-Za-z]{1,3}\d+)|([A-Za-z_][A-Za-z0-9_]*)|(<=|>=|<>|[+\-*/^(),:=<>]))/y;
  let idx = 0;
  while (idx < src.length) {
    re.lastIndex = idx;
    const m = re.exec(src);
    if (!m) {
      // Unrecognized character (likely trailing whitespace or stray char) — stop tokenizing.
      break;
    }
    idx = re.lastIndex;
    if (m[1] !== undefined) tokens.push({ type: 'STRING', value: m[2] });
    else if (m[3] !== undefined) tokens.push({ type: 'NUMBER', value: m[3] });
    else if (m[4] !== undefined) tokens.push({ type: 'CELLREF', value: m[4].toUpperCase() });
    else if (m[5] !== undefined) tokens.push({ type: 'IDENT', value: m[5].toUpperCase() });
    else if (m[6] !== undefined) tokens.push({ type: 'OP', value: m[6] });
  }
  return tokens;
}

type FNode =
  | { type: 'num'; value: number }
  | { type: 'str'; value: string }
  | { type: 'cell'; ref: string }
  | { type: 'range'; start: string; end: string }
  | { type: 'unary'; op: string; node: FNode }
  | { type: 'bin'; op: string; left: FNode; right: FNode }
  | { type: 'call'; name: string; args: FNode[] };

class FormulaParser {
  tokens: FToken[];
  pos = 0;
  constructor(tokens: FToken[]) { this.tokens = tokens; }
  peek() { return this.tokens[this.pos]; }
  next() { return this.tokens[this.pos++]; }
  expectOp(v: string) {
    const t = this.next();
    if (!t || t.type !== 'OP' || t.value !== v) throw new FormulaError('#ERROR!');
  }

  parseExpression(): FNode { return this.parseComparison(); }

  parseComparison(): FNode {
    let left = this.parseAdd();
    const t = this.peek();
    if (t && t.type === 'OP' && ['=', '<>', '<', '>', '<=', '>='].includes(t.value)) {
      this.next();
      const right = this.parseAdd();
      return { type: 'bin', op: t.value, left, right };
    }
    return left;
  }

  parseAdd(): FNode {
    let node = this.parseMul();
    while (true) {
      const t = this.peek();
      if (t && t.type === 'OP' && (t.value === '+' || t.value === '-')) {
        this.next();
        const right = this.parseMul();
        node = { type: 'bin', op: t.value, left: node, right };
      } else break;
    }
    return node;
  }

  parseMul(): FNode {
    let node = this.parsePow();
    while (true) {
      const t = this.peek();
      if (t && t.type === 'OP' && (t.value === '*' || t.value === '/')) {
        this.next();
        const right = this.parsePow();
        node = { type: 'bin', op: t.value, left: node, right };
      } else break;
    }
    return node;
  }

  parsePow(): FNode {
    const node = this.parseUnary();
    if (this.peek() && this.peek().type === 'OP' && this.peek().value === '^') {
      this.next();
      const right = this.parsePow();
      return { type: 'bin', op: '^', left: node, right };
    }
    return node;
  }

  parseUnary(): FNode {
    const t = this.peek();
    if (t && t.type === 'OP' && t.value === '-') {
      this.next();
      return { type: 'unary', op: '-', node: this.parseUnary() };
    }
    if (t && t.type === 'OP' && t.value === '+') {
      this.next();
      return this.parseUnary();
    }
    return this.parsePrimary();
  }

  parsePrimary(): FNode {
    const t = this.next();
    if (!t) throw new FormulaError('#ERROR!');
    if (t.type === 'NUMBER') return { type: 'num', value: parseFloat(t.value) };
    if (t.type === 'STRING') return { type: 'str', value: t.value };
    if (t.type === 'CELLREF') {
      if (this.peek() && this.peek().type === 'OP' && this.peek().value === ':') {
        this.next();
        const endTok = this.next();
        if (!endTok || endTok.type !== 'CELLREF') throw new FormulaError('#ERROR!');
        return { type: 'range', start: t.value, end: endTok.value };
      }
      return { type: 'cell', ref: t.value };
    }
    if (t.type === 'IDENT') {
      if (this.peek() && this.peek().type === 'OP' && this.peek().value === '(') {
        this.next();
        const args: FNode[] = [];
        if (!(this.peek() && this.peek().type === 'OP' && this.peek().value === ')')) {
          args.push(this.parseExpression());
          while (this.peek() && this.peek().type === 'OP' && this.peek().value === ',') {
            this.next();
            args.push(this.parseExpression());
          }
        }
        this.expectOp(')');
        return { type: 'call', name: t.value, args };
      }
      // Bare identifier with no matching cell/function — unsupported (named range).
      throw new FormulaError('#NAME?');
    }
    if (t.type === 'OP' && t.value === '(') {
      const node = this.parseExpression();
      this.expectOp(')');
      return node;
    }
    throw new FormulaError('#ERROR!');
  }
}

interface FormulaCtx {
  numCols: number;
  numRows: number;
  getCellValue: (rowNum: number, colIdx: number) => any;
}

function makeFormulaContext(getRawCell: (rowNum: number, colIdx: number) => string, numCols: number, numRows: number): FormulaCtx {
  const memo = new Map<string, any>();
  const visiting = new Set<string>();
  const ctx: FormulaCtx = {
    numCols,
    numRows,
    getCellValue: () => undefined,
  };
  ctx.getCellValue = (rowNum: number, colIdx: number): any => {
    const key = `${rowNum},${colIdx}`;
    if (memo.has(key)) return memo.get(key);
    if (visiting.has(key)) throw new FormulaError('#CIRC!');
    if (colIdx < 0 || colIdx >= numCols || rowNum < 1 || rowNum > numRows) throw new FormulaError('#REF!');
    visiting.add(key);
    try {
      const raw = getRawCell(rowNum, colIdx);
      let result: any;
      if (typeof raw === 'string' && raw.trim().startsWith('=')) {
        const tokens = tokenizeFormula(raw.trim().slice(1));
        const ast = new FormulaParser(tokens).parseExpression();
        result = evalFNode(ast, ctx);
      } else if (raw === '' || raw == null) {
        result = '';
      } else if (!isNaN(Number(raw)) && String(raw).trim() !== '') {
        result = Number(raw);
      } else {
        result = raw;
      }
      memo.set(key, result);
      return result;
    } finally {
      visiting.delete(key);
    }
  };
  return ctx;
}

function fToNumber(v: any): number {
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v === '' || v == null) return 0;
  if (Array.isArray(v)) return v.length ? fToNumber(v[0]) : 0;
  const n = Number(v);
  return isNaN(n) ? 0 : n;
}

function fToStr(v: any): string {
  if (v == null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (Array.isArray(v)) return v.map(fToStr).join(',');
  return String(v);
}

function fTruthy(v: any): boolean {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v === '' || v == null) return false;
  return true;
}

function fLooseEq(a: any, b: any): boolean {
  if (typeof a === 'number' || typeof b === 'number') return fToNumber(a) === fToNumber(b);
  return fToStr(a) === fToStr(b);
}

function evalFNode(node: FNode, ctx: FormulaCtx): any {
  switch (node.type) {
    case 'num': return node.value;
    case 'str': return node.value;
    case 'cell': {
      const ref = parseCellRef(node.ref);
      if (!ref) throw new FormulaError('#REF!');
      return ctx.getCellValue(ref.row, ref.col);
    }
    case 'range': {
      const s = parseCellRef(node.start), e = parseCellRef(node.end);
      if (!s || !e) throw new FormulaError('#REF!');
      const r1 = Math.min(s.row, e.row), r2 = Math.max(s.row, e.row);
      const c1 = Math.min(s.col, e.col), c2 = Math.max(s.col, e.col);
      const vals: any[] = [];
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) vals.push(ctx.getCellValue(r, c));
      return vals;
    }
    case 'unary': {
      const v = fToNumber(evalFNode(node.node, ctx));
      return node.op === '-' ? -v : v;
    }
    case 'bin': {
      const l = evalFNode(node.left, ctx), r = evalFNode(node.right, ctx);
      switch (node.op) {
        case '+': return fToNumber(l) + fToNumber(r);
        case '-': return fToNumber(l) - fToNumber(r);
        case '*': return fToNumber(l) * fToNumber(r);
        case '/': { const rn = fToNumber(r); if (rn === 0) throw new FormulaError('#DIV/0!'); return fToNumber(l) / rn; }
        case '^': return Math.pow(fToNumber(l), fToNumber(r));
        case '=': return fLooseEq(l, r);
        case '<>': return !fLooseEq(l, r);
        case '<': return fToNumber(l) < fToNumber(r);
        case '>': return fToNumber(l) > fToNumber(r);
        case '<=': return fToNumber(l) <= fToNumber(r);
        case '>=': return fToNumber(l) >= fToNumber(r);
      }
      throw new FormulaError('#ERROR!');
    }
    case 'call': return evalFCall(node.name, node.args, ctx);
  }
}

function flattenNumeric(args: FNode[], ctx: FormulaCtx): number[] {
  const out: number[] = [];
  for (const a of args) {
    const v = evalFNode(a, ctx);
    if (Array.isArray(v)) {
      for (const x of v) {
        if (typeof x === 'number') out.push(x);
        else if (typeof x === 'string' && x !== '' && !isNaN(Number(x))) out.push(Number(x));
      }
    } else if (typeof v === 'number') out.push(v);
    else if (typeof v === 'string' && v !== '' && !isNaN(Number(v))) out.push(Number(v));
  }
  return out;
}

function flattenAll(args: FNode[], ctx: FormulaCtx): any[] {
  const out: any[] = [];
  for (const a of args) {
    const v = evalFNode(a, ctx);
    if (Array.isArray(v)) out.push(...v); else out.push(v);
  }
  return out;
}

function evalFCall(name: string, args: FNode[], ctx: FormulaCtx): any {
  switch (name) {
    case 'SUM': return flattenNumeric(args, ctx).reduce((a, b) => a + b, 0);
    case 'AVERAGE': { const v = flattenNumeric(args, ctx); return v.length ? v.reduce((a, b) => a + b, 0) / v.length : 0; }
    case 'COUNT': return flattenNumeric(args, ctx).length;
    case 'COUNTA': return flattenAll(args, ctx).filter(v => v !== '' && v != null).length;
    case 'MIN': { const v = flattenNumeric(args, ctx); return v.length ? Math.min(...v) : 0; }
    case 'MAX': { const v = flattenNumeric(args, ctx); return v.length ? Math.max(...v) : 0; }
    case 'MEDIAN': {
      const v = [...flattenNumeric(args, ctx)].sort((a, b) => a - b);
      if (!v.length) return 0;
      const m = Math.floor(v.length / 2);
      return v.length % 2 ? v[m] : (v[m - 1] + v[m]) / 2;
    }
    case 'STDEV': {
      const v = flattenNumeric(args, ctx);
      if (!v.length) return 0;
      const avg = v.reduce((a, b) => a + b, 0) / v.length;
      return Math.sqrt(v.reduce((a, b) => a + Math.pow(b - avg, 2), 0) / v.length);
    }
    case 'VAR': {
      const v = flattenNumeric(args, ctx);
      if (!v.length) return 0;
      const avg = v.reduce((a, b) => a + b, 0) / v.length;
      return v.reduce((a, b) => a + Math.pow(b - avg, 2), 0) / v.length;
    }
    case 'IF': {
      if (args.length < 2) throw new FormulaError('#ERROR!');
      const cond = fTruthy(evalFNode(args[0], ctx));
      if (cond) return evalFNode(args[1], ctx);
      return args[2] !== undefined ? evalFNode(args[2], ctx) : false;
    }
    case 'ROUND': {
      const num = fToNumber(evalFNode(args[0], ctx));
      const digits = args[1] !== undefined ? fToNumber(evalFNode(args[1], ctx)) : 0;
      const f = Math.pow(10, digits);
      return Math.round(num * f) / f;
    }
    case 'ABS': return Math.abs(fToNumber(evalFNode(args[0], ctx)));
    case 'CONCAT': case 'CONCATENATE': return flattenAll(args, ctx).map(fToStr).join('');
    case 'AND': return flattenAll(args, ctx).every(fTruthy);
    case 'OR': return flattenAll(args, ctx).some(fTruthy);
    case 'NOT': return !fTruthy(evalFNode(args[0], ctx));
    case 'LEN': return fToStr(evalFNode(args[0], ctx)).length;
    case 'UPPER': return fToStr(evalFNode(args[0], ctx)).toUpperCase();
    case 'LOWER': return fToStr(evalFNode(args[0], ctx)).toLowerCase();
    case 'TRIM': return fToStr(evalFNode(args[0], ctx)).trim();
    case 'TODAY': return new Date().toLocaleDateString('en-IN');
    default: throw new FormulaError('#NAME?');
  }
}

// ── Main Component ──────────────────────────────────────────────────────────
export const MasterDataViewer: React.FC<MasterDataViewerProps> = ({
  masterSheet, onExport, activeSlicers, setActiveSlicers, slicerValues, setSlicerValues,
  onCellEdit, onSchemaOverride, onAddColumn, onDeleteColumn,
  onRowsChange, onRenameColumn, onAddRows, onMergedCellsChange
}) => {
  // Sub-table index
  const [selectedTableIdx, setSelectedTableIdx] = useState(0);

  // Slicer sidebar is OFF/HIDDEN by default
  const [showFilterPanel, setShowFilterPanel] = useState(false);

  // Search / sort / page
  const [searchTerm, setSearchTerm] = useState('');
  const [sortColumn, setSortColumn] = useState<string | null>(null);
  const [sortDirection, setSortDirection] = useState<'asc' | 'desc'>('asc');
  const [currentPage, setCurrentPage] = useState(1);
  const [pageSize, setPageSize] = useState(50);

  // Column toggles
  const [columnDropdownOpen, setColumnDropdownOpen] = useState(false);
  const [visibleColumns, setVisibleColumns] = useState<Record<string, boolean>>({});

  // ── Excel Selection States ──
  const [activeCell, setActiveCell] = useState<{ row: number; col: number } | null>(null); // row = pageRowIdx, col = colIdx
  const [selectedCols, setSelectedCols] = useState<Set<number>>(new Set()); // multi whole-column select
  const [selectedRows, setSelectedRows] = useState<Set<number>>(new Set()); // multi whole-row select (globalRowIdx)

  // Shift & Ctrl selection
  const [selectedRange, setSelectedRange] = useState<{ startRow: number; startCol: number; endRow: number; endCol: number } | null>(null);
  const [multiSelectedCells, setMultiSelectedCells] = useState<Set<string>>(new Set()); // Set of "pageRowIdx,colIdx"

  // Editing state
  const [editCell, setEditCell] = useState<{ row: number; col: number } | null>(null); // row = globalRowIdx, col = colIdx
  const [editValue, setEditValue] = useState('');
  const [cellEdits, setCellEdits] = useState<Record<number, Record<string, string>>>({});
  const editInputRef = useRef<HTMLInputElement>(null);

  // Autocomplete / formula suggestions while typing
  const [suggestions, setSuggestions] = useState<string[]>([]);
  const [suggestionIndex, setSuggestionIndex] = useState<number>(-1);
  const [suggestionMode, setSuggestionMode] = useState<'function' | 'value' | null>(null);

  // Undo / Redo stacks
  const [undoStack, setUndoStack] = useState<any[][]>([]);
  const [redoStack, setRedoStack] = useState<any[][]>([]);

  // Column context menu
  const [colMenu, setColMenu] = useState<{ col: number; x: number; y: number } | null>(null);
  // Type override panel
  const [typePanel, setTypePanel] = useState<{ colName: string; currentType: ColType; cls: 'Measure' | 'Dimension' } | null>(null);
  // Local col type overrides
  const [colTypeOverrides, setColTypeOverrides] = useState<Record<string, ColType>>({});
  // Excel function
  const [excelFunc, setExcelFunc] = useState<ExcelFunc>('SUM');

  // Column Renaming inline
  const [renameColIdx, setRenameColIdx] = useState<number | null>(null);
  const [renameColValue, setRenameColValue] = useState('');

  const clearAllSelections = () => {
    setActiveCell(null); setSelectedCols(new Set()); setSelectedRows(new Set());
    setSelectedRange(null); setMultiSelectedCells(new Set());
  };

  const closeSuggestions = () => { setSuggestions([]); setSuggestionMode(null); setSuggestionIndex(-1); };

  // Reset on sheet change
  useEffect(() => {
    setSelectedTableIdx(0);
    clearAllSelections();
    setEditCell(null); setCellEdits({});
    setColMenu(null); setTypePanel(null);
    setColTypeOverrides({});
    setUndoStack([]); setRedoStack([]);
    closeSuggestions();
  }, [masterSheet.name]);

  const activeTable = useMemo(() => {
    if (masterSheet.tables && masterSheet.tables.length > 0) return masterSheet.tables[selectedTableIdx] || masterSheet.tables[0];
    return masterSheet;
  }, [masterSheet, selectedTableIdx]);

  // Reset on table switch
  useEffect(() => {
    const init: Record<string, boolean> = {};
    (activeTable.headers || []).forEach(h => { init[h] = true; });
    setVisibleColumns(init);
    setSearchTerm(''); setSortColumn(null); setCurrentPage(1);
    clearAllSelections();
    setEditCell(null); setCellEdits({});
    setColMenu(null); setTypePanel(null);
    setUndoStack([]); setRedoStack([]);
    closeSuggestions();
  }, [activeTable]);

  const schema = (activeTable as any).schema;
  const mergedCells: Array<{ startRow: number; startCol: number; endRow: number; endCol: number }> = (activeTable as any).mergedCells || [];

  const colTypes = useMemo(() => {
    const t: Record<string, ColType> = {};
    (activeTable.headers || []).forEach(h => {
      t[h] = colTypeOverrides[h] || detectColType(h, schema, activeTable.rows || []);
    });
    return t;
  }, [activeTable, schema, colTypeOverrides]);

  const categoricalHeaders = useMemo(() => {
    const rows = activeTable.rows || [];
    return (activeTable.headers || []).filter(h => {
      const vals = new Set(rows.map((r: any) => String(r[h] || '').trim()).filter(Boolean));
      return vals.size > 0 && vals.size < 20 && !/^(sno|s\.no\.|id|#)$/i.test(h);
    });
  }, [activeTable]);

  const getSlicerOptions = (col: string): string[] => {
    const vals = new Set<string>();
    (activeTable.rows || []).forEach((r: any) => { const v = String(r[col] || '').trim(); if (v) vals.add(v); });
    return Array.from(vals).sort();
  };

  // Pool of existing values per column, used for typing autocomplete (Excel-style fill suggestions)
  const columnValuePool = useMemo(() => {
    const pool: Record<string, string[]> = {};
    (activeTable.headers || []).forEach(h => {
      if (colTypes[h] === 'numeric') { pool[h] = []; return; }
      const set = new Set<string>();
      (activeTable.rows || []).forEach((r: any) => {
        const v = r[h];
        if (v != null && String(v).trim() !== '') set.add(String(v));
      });
      pool[h] = Array.from(set);
    });
    return pool;
  }, [activeTable, colTypes]);

  // Processed rows (slicers + search + sort)
  const processedRows = useMemo(() => {
    let rows: any[] = activeTable.rows || [];
    for (const [k, v] of Object.entries(slicerValues)) {
      if (!v) continue;
      const col = k.includes('::') ? k.split('::')[1] : k;
      if (activeTable.headers.includes(col)) rows = rows.filter((r: any) => String(r[col] || '').trim() === v);
    }
    if (searchTerm) {
      const t = searchTerm.toLowerCase();
      rows = rows.filter((r: any) => Object.values(r).some(vv => String(vv).toLowerCase().includes(t)));
    }
    if (sortColumn) {
      rows = [...rows].sort((a, b) => {
        const va = a[sortColumn], vb = b[sortColumn];
        if (typeof va === 'number' && typeof vb === 'number') return sortDirection === 'asc' ? va - vb : vb - va;
        return sortDirection === 'asc' ? String(va || '').localeCompare(String(vb || '')) : String(vb || '').localeCompare(String(va || ''));
      });
    }
    return rows;
  }, [activeTable.rows, activeTable.headers, searchTerm, sortColumn, sortDirection, slicerValues]);

  const totalPages = Math.ceil(processedRows.length / pageSize) || 1;
  const paginatedRows = useMemo(() => {
    const s = (currentPage - 1) * pageSize;
    return processedRows.slice(s, s + pageSize);
  }, [processedRows, currentPage, pageSize]);

  const activeHeaders = (activeTable.headers || []).filter(h => visibleColumns[h]);

  const getCellValue = useCallback((gi: number, col: string) => {
    const orig = processedRows[gi]?.[col];
    const ed = cellEdits[gi]?.[col];
    return ed !== undefined ? ed : (orig != null ? String(orig) : '');
  }, [processedRows, cellEdits]);

  // ── Formula engine wiring ──
  // Row numbers used inside formulas match the on-screen address bar (1-based
  // position within processedRows), so a formula like =SUM(B1:B10) always
  // refers to the same rows the grid is currently showing.
  const formulaCtx = useMemo(() => {
    return makeFormulaContext(
      (rowNum: number, colIdx: number) => {
        const h = activeHeaders[colIdx];
        if (!h) return '';
        return getCellValue(rowNum - 1, h);
      },
      activeHeaders.length,
      processedRows.length
    );
  }, [activeHeaders, processedRows, getCellValue]);

  const resolveDisplayValue = useCallback((gi: number, ci: number): any => {
    if (ci < 0 || ci >= activeHeaders.length) return '';
    try {
      return formulaCtx.getCellValue(gi + 1, ci);
    } catch (e) {
      return e instanceof FormulaError ? e.message : '#ERROR!';
    }
  }, [formulaCtx, activeHeaders.length]);

  // Excel function calculation logic (toolbar SUM/AVERAGE/etc — respects formulas)
  const selectedValuesForFunc = useMemo(() => {
    const vals: number[] = [];
    const pushFromGi = (gi: number, ci: number) => {
      const v = resolveDisplayValue(gi, ci);
      const n = typeof v === 'number' ? v : Number(v);
      if (v !== '' && !isNaN(n) && isFinite(n)) vals.push(n);
    };
    if (selectedCols.size > 0) {
      const cols = Array.from(selectedCols);
      processedRows.forEach((_, gi) => cols.forEach(ci => pushFromGi(gi, ci)));
      return vals;
    }
    if (selectedRows.size > 0) {
      selectedRows.forEach(gi => activeHeaders.forEach((_, ci) => pushFromGi(gi, ci)));
      return vals;
    }
    if (selectedRange) {
      const minR = Math.min(selectedRange.startRow, selectedRange.endRow);
      const maxR = Math.max(selectedRange.startRow, selectedRange.endRow);
      const minC = Math.min(selectedRange.startCol, selectedRange.endCol);
      const maxC = Math.max(selectedRange.startCol, selectedRange.endCol);
      for (let rIdx = minR; rIdx <= maxR; rIdx++) {
        const globalRowIdx = (currentPage - 1) * pageSize + rIdx;
        if (!processedRows[globalRowIdx]) continue;
        for (let cIdx = minC; cIdx <= maxC; cIdx++) pushFromGi(globalRowIdx, cIdx);
      }
      return vals;
    }
    if (multiSelectedCells.size > 0) {
      multiSelectedCells.forEach(key => {
        const [pri, ci] = key.split(',').map(Number);
        pushFromGi((currentPage - 1) * pageSize + pri, ci);
      });
      return vals;
    }
    return vals;
  }, [selectedCols, selectedRows, selectedRange, multiSelectedCells, activeHeaders, processedRows, currentPage, pageSize, resolveDisplayValue]);

  const funcResult = useMemo(() => computeExcelFunc(excelFunc, selectedValuesForFunc), [excelFunc, selectedValuesForFunc]);

  // Bounding-box selection used for actions that need a rectangular block (merge)
  const getEffectiveSelection = useCallback((): EffectiveSelection | null => {
    if (selectedRange) {
      return {
        minR: Math.min(selectedRange.startRow, selectedRange.endRow),
        maxR: Math.max(selectedRange.startRow, selectedRange.endRow),
        minC: Math.min(selectedRange.startCol, selectedRange.endCol),
        maxC: Math.max(selectedRange.startCol, selectedRange.endCol),
      };
    }
    if (selectedCols.size > 0 && paginatedRows.length > 0) {
      const cols = Array.from(selectedCols);
      return { minR: 0, maxR: paginatedRows.length - 1, minC: Math.min(...cols), maxC: Math.max(...cols) };
    }
    if (selectedRows.size > 0) {
      const rows = Array.from(selectedRows)
        .map(gi => gi - (currentPage - 1) * pageSize)
        .filter(r => r >= 0 && r < paginatedRows.length);
      if (rows.length === 0) return null;
      return { minR: Math.min(...rows), maxR: Math.max(...rows), minC: 0, maxC: Math.max(activeHeaders.length - 1, 0) };
    }
    if (multiSelectedCells.size > 0) {
      let minR = Infinity, maxR = -Infinity, minC = Infinity, maxC = -Infinity;
      multiSelectedCells.forEach(k => {
        const [r, c] = k.split(',').map(Number);
        minR = Math.min(minR, r); maxR = Math.max(maxR, r);
        minC = Math.min(minC, c); maxC = Math.max(maxC, c);
      });
      return { minR, maxR, minC, maxC };
    }
    return null;
  }, [selectedRange, selectedCols, selectedRows, multiSelectedCells, paginatedRows.length, activeHeaders.length, currentPage, pageSize]);

  // Cell address descriptor
  const activeCellAddress = useMemo(() => {
    if (selectedCols.size > 0) {
      const cols = Array.from(selectedCols).sort((a, b) => a - b);
      if (cols.length === 1) return `${colIndexToLetter(cols[0])}:${colIndexToLetter(cols[0])}`;
      return cols.map(c => colIndexToLetter(c)).join(',');
    }
    if (selectedRows.size > 0) {
      const rows = Array.from(selectedRows).sort((a, b) => a - b);
      if (rows.length === 1) return `${rows[0] + 1}:${rows[0] + 1}`;
      return rows.map(r => r + 1).join(',');
    }
    if (selectedRange) {
      const startAddress = `${colIndexToLetter(selectedRange.startCol)}${selectedRange.startRow + 1}`;
      const endAddress = `${colIndexToLetter(selectedRange.endCol)}${selectedRange.endRow + 1}`;
      return `${startAddress}:${endAddress}`;
    }
    if (!activeCell) return '';
    const globalRow = (currentPage - 1) * pageSize + activeCell.row;
    return `${colIndexToLetter(activeCell.col)}${globalRow + 1}`;
  }, [activeCell, selectedCols, selectedRows, selectedRange, currentPage, pageSize]);

  // Undo / Redo pushing
  const pushToUndo = (currentRows: any[]) => {
    setUndoStack(prev => [...prev, JSON.parse(JSON.stringify(currentRows))]);
    setRedoStack([]);
  };

  const handleUndoClick = () => {
    if (undoStack.length === 0) return;
    const prevRows = undoStack[undoStack.length - 1];
    setUndoStack(p => p.slice(0, -1));
    setRedoStack(p => [...p, JSON.parse(JSON.stringify(activeTable.rows))]);
    if (onRowsChange) onRowsChange(prevRows);
  };

  const handleRedoClick = () => {
    if (redoStack.length === 0) return;
    const nextRows = redoStack[redoStack.length - 1];
    setRedoStack(p => p.slice(0, -1));
    setUndoStack(p => [...p, JSON.parse(JSON.stringify(activeTable.rows))]);
    if (onRowsChange) onRowsChange(nextRows);
  };

  // Expanding rows when user writes near the bottom (with 5-row backup/buffer)
  const checkAndExpandRows = (rowIdx: number) => {
    const total = (activeTable.rows || []).length;
    if (rowIdx >= total - 5) {
      if (onAddRows) onAddRows(20);
    }
  };

  // ── Autocomplete / formula suggestion logic ──
  const updateSuggestions = useCallback((val: string, colName: string) => {
    if (val.startsWith('=')) {
      const trailing = val.match(/[A-Za-z]+$/)?.[0] || '';
      const endsWithDigit = /\d$/.test(val);
      if (trailing.length > 0 && !endsWithDigit) {
        const upper = trailing.toUpperCase();
        const matches = FUNCTION_LIST.filter(f => f.name.startsWith(upper) && f.name !== upper).map(f => f.name);
        setSuggestions(matches);
        setSuggestionMode(matches.length ? 'function' : null);
        setSuggestionIndex(matches.length ? 0 : -1);
        return;
      }
      closeSuggestions();
      return;
    }
    if (val.trim().length > 0) {
      const pool = columnValuePool[colName] || [];
      const lower = val.toLowerCase();
      const matches = pool.filter(v => v.toLowerCase().startsWith(lower) && v.toLowerCase() !== lower).slice(0, 6);
      setSuggestions(matches);
      setSuggestionMode(matches.length ? 'value' : null);
      setSuggestionIndex(matches.length ? 0 : -1);
      return;
    }
    closeSuggestions();
  }, [columnValuePool]);

  const acceptSuggestion = (idx: number) => {
    if (idx < 0 || idx >= suggestions.length) return;
    const chosen = suggestions[idx];
    if (suggestionMode === 'function') {
      const trailing = editValue.match(/[A-Za-z]+$/)?.[0] || '';
      const newVal = editValue.slice(0, editValue.length - trailing.length) + chosen + '(';
      setEditValue(newVal);
    } else {
      setEditValue(chosen);
    }
    closeSuggestions();
    setTimeout(() => editInputRef.current?.focus(), 10);
  };

  // Direct cell editing triggers
  const startEdit = (gi: number, ci: number, col: string) => {
    setEditCell({ row: gi, col: ci });
    setEditValue(getCellValue(gi, col));
    closeSuggestions();
    setTimeout(() => editInputRef.current?.focus(), 10);
  };

  const confirmEdit = (gi: number, col: string) => {
    const currentRows = activeTable.rows || [];
    pushToUndo(currentRows);

    const updatedRows = [...currentRows];
    if (updatedRows[gi]) {
      updatedRows[gi] = { ...updatedRows[gi], [col]: editValue };
    }
    if (onRowsChange) onRowsChange(updatedRows);
    if (onCellEdit) onCellEdit(gi, col, editValue);

    setCellEdits(prev => ({ ...prev, [gi]: { ...(prev[gi] || {}), [col]: editValue } }));
    setEditCell(null);
    closeSuggestions();

    // Expand rows if near end
    checkAndExpandRows(gi);
  };

  // Direct typing to start writing instantly (deletes old detail)
  useEffect(() => {
    const handleGlobalKeyDown = (e: KeyboardEvent) => {
      if (editCell || !activeCell) return;
      if (e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement) return;

      const globalRowIdx = (currentPage - 1) * pageSize + activeCell.row;
      const headerName = activeHeaders[activeCell.col];

      // Printable single-character check and ignore control shortcuts
      if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
        e.preventDefault();
        checkAndExpandRows(globalRowIdx);
        setEditCell({ row: globalRowIdx, col: activeCell.col });
        setEditValue(e.key); // starts writing directly with new typed char
        updateSuggestions(e.key, headerName);
        setTimeout(() => editInputRef.current?.focus(), 10);
      } else if (e.key === 'Backspace' || e.key === 'Delete') {
        e.preventDefault();
        const currentRows = activeTable.rows || [];
        pushToUndo(currentRows);

        const updatedRows = [...currentRows];
        if (updatedRows[globalRowIdx]) {
          updatedRows[globalRowIdx] = { ...updatedRows[globalRowIdx], [headerName]: '' };
        }
        if (onRowsChange) onRowsChange(updatedRows);
        if (onCellEdit) onCellEdit(globalRowIdx, headerName, '');

        setCellEdits(prev => ({
          ...prev,
          [globalRowIdx]: { ...(prev[globalRowIdx] || {}), [headerName]: '' }
        }));
      }
    };

    window.addEventListener('keydown', handleGlobalKeyDown);
    return () => window.removeEventListener('keydown', handleGlobalKeyDown);
  }, [activeCell, editCell, currentPage, pageSize, activeHeaders, activeTable.rows, onCellEdit, onRowsChange, updateSuggestions]);

  const handleSort = (h: string) => {
    if (sortColumn === h) setSortDirection(p => p === 'asc' ? 'desc' : 'asc');
    else { setSortColumn(h); setSortDirection('asc'); }
  };

  const toggleAllColumns = (show: boolean) => {
    const u: Record<string, boolean> = {};
    (activeTable.headers || []).forEach(h => { u[h] = show; });
    setVisibleColumns(u);
  };

  const handleExportCSV = () => {
    const h = activeHeaders;
    const csvRows = processedRows.map((row, i) =>
      h.map((col, ci) => {
        const v = resolveDisplayValue(i, ci);
        return `"${String(v).replace(/"/g, '""')}"`;
      }).join(',')
    );
    const csv = [h.map(c => `"${c}"`).join(','), ...csvRows].join('\n');
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `${cleanTableName(activeTable.name)}_export.csv`;
    link.click();
    URL.revokeObjectURL(url);
  };

  const applyTypeOverride = (colName: string, newType: ColType, cls: 'Measure' | 'Dimension') => {
    setColTypeOverrides(p => ({ ...p, [colName]: newType }));
    if (onSchemaOverride) onSchemaOverride(colName, newType, cls);
    setTypePanel(null);
  };

  // Cell clicks (Shift + click, Ctrl + click, normal click)
  const handleCellClick = (e: React.MouseEvent, pageRowIdx: number, colIdx: number) => {
    const globalRowIdx = (currentPage - 1) * pageSize + pageRowIdx;
    checkAndExpandRows(globalRowIdx);

    if (e.shiftKey && activeCell) {
      setSelectedRange({
        startRow: activeCell.row,
        startCol: activeCell.col,
        endRow: pageRowIdx,
        endCol: colIdx
      });
      setMultiSelectedCells(new Set());
      setSelectedCols(new Set());
      setSelectedRows(new Set());
    } else if (e.ctrlKey || e.metaKey) {
      setMultiSelectedCells(prev => {
        const next = new Set(prev);
        const key = `${pageRowIdx},${colIdx}`;
        if (next.has(key)) next.delete(key);
        else next.add(key);
        return next;
      });
      setSelectedRange(null);
      setSelectedCols(new Set());
      setSelectedRows(new Set());
    } else {
      setActiveCell({ row: pageRowIdx, col: colIdx });
      setSelectedRange(null);
      setMultiSelectedCells(new Set());
      setSelectedCols(new Set());
      setSelectedRows(new Set());
    }
  };

  // Whole-column header click — supports ctrl-click (add/remove) and shift-click (range)
  const handleColHeaderClick = (e: React.MouseEvent, ci: number) => {
    if (e.ctrlKey || e.metaKey) {
      setSelectedCols(prev => {
        const next = new Set(prev);
        if (next.has(ci)) next.delete(ci); else next.add(ci);
        return next;
      });
    } else if (e.shiftKey && selectedCols.size > 0) {
      const arr = Array.from(selectedCols);
      const anchor = arr[arr.length - 1];
      const lo = Math.min(anchor, ci), hi = Math.max(anchor, ci);
      const next = new Set<number>();
      for (let k = lo; k <= hi; k++) next.add(k);
      setSelectedCols(next);
    } else {
      setSelectedCols(prev => (prev.size === 1 && prev.has(ci)) ? new Set() : new Set([ci]));
    }
    setSelectedRows(new Set());
    setSelectedRange(null);
    setMultiSelectedCells(new Set());
    setActiveCell(null);
  };

  // Whole-row header click — supports ctrl-click (add/remove) and shift-click (range)
  const handleRowHeaderClick = (e: React.MouseEvent, gi: number) => {
    if (e.ctrlKey || e.metaKey) {
      setSelectedRows(prev => {
        const next = new Set(prev);
        if (next.has(gi)) next.delete(gi); else next.add(gi);
        return next;
      });
    } else if (e.shiftKey && selectedRows.size > 0) {
      const arr = Array.from(selectedRows);
      const anchor = arr[arr.length - 1];
      const lo = Math.min(anchor, gi), hi = Math.max(anchor, gi);
      const next = new Set<number>();
      for (let k = lo; k <= hi; k++) next.add(k);
      setSelectedRows(next);
    } else {
      setSelectedRows(prev => (prev.size === 1 && prev.has(gi)) ? new Set() : new Set([gi]));
    }
    setSelectedCols(new Set());
    setSelectedRange(null);
    setMultiSelectedCells(new Set());
    setActiveCell(null);
  };

  // Merge selected block (works for drag-range, whole columns, whole rows, or ctrl-picked cells)
  const handleMergeRange = () => {
    const eff = getEffectiveSelection();
    if (!eff || !onMergedCellsChange) return;
    const { minR, maxR, minC, maxC } = eff;

    const startGlobalRow = (currentPage - 1) * pageSize + minR;
    const endGlobalRow = (currentPage - 1) * pageSize + maxR;

    const newMerge = {
      startRow: startGlobalRow,
      startCol: minC,
      endRow: endGlobalRow,
      endCol: maxC
    };

    const currentRows = activeTable.rows || [];
    pushToUndo(currentRows);

    // Keep top-left value, clear other cells
    const topColName = activeHeaders[minC];
    const topVal = getCellValue(startGlobalRow, topColName);

    const updatedRows = currentRows.map((rObj, rIdx) => {
      if (rIdx >= startGlobalRow && rIdx <= endGlobalRow) {
        const copy = { ...rObj };
        for (let c = minC; c <= maxC; c++) {
          const cName = activeHeaders[c];
          if (cName) {
            if (rIdx === startGlobalRow && c === minC) {
              copy[cName] = topVal;
            } else {
              copy[cName] = '';
            }
          }
        }
        return copy;
      }
      return rObj;
    });

    if (onRowsChange) onRowsChange(updatedRows);
    onMergedCellsChange([...mergedCells, newMerge]);
    clearAllSelections();
    alert('Selected cells successfully merged.');
  };

  // Split (unmerge) merged cell under active selection
  const handleSplitRange = () => {
    if (!activeCell || !onMergedCellsChange) return;
    const globalRow = (currentPage - 1) * pageSize + activeCell.row;
    const colIdx = activeCell.col;

    const targetRange = mergedCells.find(m =>
      globalRow >= m.startRow && globalRow <= m.endRow &&
      colIdx >= m.startCol && colIdx <= m.endCol
    );

    if (targetRange) {
      onMergedCellsChange(mergedCells.filter(m => m !== targetRange));
      alert('Cell split successfully.');
    }
  };

  const startRenameColumn = (ci: number, name: string) => {
    setRenameColIdx(ci);
    setRenameColValue(name);
  };

  // Column inline renaming
  const handleColumnNameChange = (e: React.KeyboardEvent | React.FocusEvent, oldName: string) => {
    const isEnter = e.type === 'keydown' && (e as React.KeyboardEvent).key === 'Enter';
    const isBlur = e.type === 'blur';
    if (isEnter || isBlur) {
      const newName = renameColValue.trim();
      if (newName && newName !== oldName && onRenameColumn) {
        onRenameColumn(oldName, newName);
      }
      setRenameColIdx(null);
    }
  };

  // Close col menu on click
  useEffect(() => {
    const h = (e: MouseEvent) => { if (colMenu) setColMenu(null); };
    document.addEventListener('mousedown', h);
    return () => document.removeEventListener('mousedown', h);
  }, [colMenu]);

  // Check if cell is covered by merge definition
  const getMergedCellCover = useCallback((globalRow: number, colIdx: number) => {
    const match = mergedCells.find(m =>
      globalRow >= m.startRow && globalRow <= m.endRow &&
      colIdx >= m.startCol && colIdx <= m.endCol
    );
    if (!match) return null;
    const isTopLeft = globalRow === match.startRow && colIdx === match.startCol;
    return {
      isTopLeft,
      rowSpan: match.endRow - match.startRow + 1,
      colSpan: match.endCol - match.startCol + 1
    };
  }, [mergedCells]);

  const hasActiveSelection = selectedCols.size > 0 || selectedRows.size > 0 || selectedRange !== null || multiSelectedCells.size > 0;

  // Render
  return (
    <div className="space-y-3" onClick={() => { if (colMenu) setColMenu(null); }}>

      {/* Multi-table selector */}
      {masterSheet.tables && masterSheet.tables.length > 1 && (
        <div className="bg-gradient-to-r from-blue-50 to-indigo-50 border border-blue-100 rounded-xl p-3 flex items-center gap-3 flex-wrap">
          <div className="flex items-center gap-1.5 text-blue-800 font-bold text-xs uppercase tracking-wider">
            <Database className="w-4 h-4" /><span>Tables</span>
          </div>
          {masterSheet.tables.map((t, ti) => (
            <button key={ti} onClick={() => setSelectedTableIdx(ti)}
              className={`px-3 py-1 rounded-lg text-xs font-bold border transition-all ${selectedTableIdx === ti ? 'bg-blue-600 border-blue-600 text-white' : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'}`}>
              {cleanTableName(t.name)} ({t.rows.length}r)
            </button>
          ))}
        </div>
      )}

      {/* Column Type / Insert panel */}
      {typePanel && (
        <div className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4" onClick={() => setTypePanel(null)}>
          <div className="bg-white rounded-2xl p-6 shadow-2xl min-w-[320px] space-y-4 border border-slate-200" onClick={e => e.stopPropagation()}>
            <div className="flex items-center justify-between">
              <h3 className="font-black text-slate-800 text-sm">Change Column Type</h3>
              <button onClick={() => setTypePanel(null)}><X className="w-4 h-4 text-slate-400 hover:text-slate-700" /></button>
            </div>
            <div className="text-xs text-slate-500 font-medium">Column: <span className="text-blue-700 font-black">{typePanel.colName}</span></div>
            <div className="space-y-1.5">
              <p className="text-[10px] font-black text-slate-500 uppercase tracking-wider">Data Type</p>
              {(['numeric', 'text', 'date'] as ColType[]).map(t => (
                <button key={t} onClick={() => setTypePanel(p => p ? { ...p, currentType: t } : null)}
                  className={`w-full flex items-center gap-2 px-3 py-2 rounded-lg border text-xs font-bold transition-all ${typePanel.currentType === t ? 'bg-blue-600 border-blue-600 text-white' : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'}`}>
                  <ColTypeIcon type={t} />{t.charAt(0).toUpperCase() + t.slice(1)}
                </button>
              ))}
            </div>
            <div className="space-y-1.5">
              <p className="text-[10px] font-black text-slate-500 uppercase tracking-wider">Classification</p>
              {(['Measure', 'Dimension'] as const).map(c => (
                <button key={c} onClick={() => setTypePanel(p => p ? { ...p, cls: c } : null)}
                  className={`w-full px-3 py-2 rounded-lg border text-xs font-bold transition-all ${typePanel.cls === c ? 'bg-emerald-600 border-emerald-600 text-white' : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'}`}>
                  {c === 'Measure' ? '# Measure (sums & avgs)' : 'A Dimension (groups & details)'}
                </button>
              ))}
            </div>
            <button onClick={() => applyTypeOverride(typePanel.colName, typePanel.currentType, typePanel.cls)}
              className="w-full bg-blue-600 text-white rounded-xl py-2 text-xs font-black hover:bg-blue-700 flex items-center justify-center gap-2">
              <Save className="w-3.5 h-3.5" />Apply Changes
            </button>
          </div>
        </div>
      )}

      {/* Header context menu */}
      {colMenu && (
        <div className="fixed bg-white border border-slate-200 rounded-xl shadow-2xl z-50 py-1 min-w-[200px]"
          style={{ top: colMenu.y, left: colMenu.x }}
          onClick={e => e.stopPropagation()}>
          {[
            { label: 'Sort A → Z', icon: ArrowUpDown, action: () => { setSortColumn(activeHeaders[colMenu.col]); setSortDirection('asc'); setColMenu(null); } },
            { label: 'Sort Z → A', icon: ArrowUpDown, action: () => { setSortColumn(activeHeaders[colMenu.col]); setSortDirection('desc'); setColMenu(null); } },
            { label: 'Insert Column Left', icon: ArrowLeft, action: () => { if (onAddColumn) onAddColumn('left', activeHeaders[colMenu.col], 'NewCol'); setColMenu(null); } },
            { label: 'Insert Column Right', icon: ArrowRight, action: () => { if (onAddColumn) onAddColumn('right', activeHeaders[colMenu.col], 'NewCol'); setColMenu(null); } },
            { label: 'Change Column Type', icon: Settings2, action: () => { const col = activeHeaders[colMenu.col]; setTypePanel({ colName: col, currentType: colTypes[col], cls: (schema?.[col]?.classification) || 'Measure' }); setColMenu(null); } },
            { label: 'Rename Column', icon: Edit3, action: () => { setRenameColIdx(colMenu.col); setRenameColValue(activeHeaders[colMenu.col]); setColMenu(null); } },
            { label: 'Hide Column', icon: AlignLeft, action: () => { setVisibleColumns(p => ({ ...p, [activeHeaders[colMenu.col]]: false })); setColMenu(null); } },
            { label: 'Delete Column', icon: Trash2, action: () => { if (onDeleteColumn) onDeleteColumn(activeHeaders[colMenu.col]); setColMenu(null); } },
          ].map(item => (
            <button key={item.label} onClick={item.action}
              className="w-full flex items-center gap-2.5 px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 transition-colors text-left">
              <item.icon className="w-3.5 h-3.5 text-slate-400" />{item.label}
            </button>
          ))}
        </div>
      )}

      <div className="flex flex-col lg:flex-row gap-4 items-start">
        {/* Sidebar filters (collapsed by default) */}
        {showFilterPanel && (
          <div className="w-full lg:w-52 shrink-0 bg-white border border-slate-200 rounded-2xl p-4 shadow-sm space-y-3">
            <div className="flex items-center justify-between border-b border-slate-100 pb-2">
              <span className="text-xs font-black text-slate-700 uppercase tracking-wider">Slicers</span>
              {activeSlicers.filter(s => activeTable.headers.includes(s)).length > 0 && (
                <button onClick={() => {
                  setActiveSlicers(p => p.filter(s => !activeTable.headers.includes(s)));
                  setSlicerValues(p => { const c = { ...p }; activeTable.headers.forEach(h => delete c[h]); return c; });
                }} className="text-[10px] text-rose-500 hover:underline font-bold">Clear All</button>
              )}
            </div>
            <select value="" onChange={e => {
              if (e.target.value && !activeSlicers.includes(e.target.value)) {
                setActiveSlicers(p => [...p, e.target.value]);
                setSlicerValues(p => ({ ...p, [e.target.value]: '' }));
              }
              e.target.value = '';
            }} className="w-full bg-slate-50 border border-slate-200 rounded-lg p-1.5 text-[11px] focus:outline-none focus:border-blue-500">
              <option value="" disabled>Add filter column...</option>
              {categoricalHeaders.filter(c => !activeSlicers.includes(c)).map(c => <option key={c} value={c}>{c}</option>)}
            </select>
            <div className="space-y-2 pt-1 border-t border-slate-100">
              {activeSlicers.filter(s => activeTable.headers.includes(s)).length === 0
                ? <p className="text-[10px] text-slate-400 italic">No active filters</p>
                : activeSlicers.filter(col => activeTable.headers.includes(col)).map(col => {
                  const opts = getSlicerOptions(col);
                  return (
                    <div key={col} className="p-2 bg-slate-50 rounded-xl border border-slate-200 relative space-y-1">
                      <button onClick={() => { setActiveSlicers(p => p.filter(c => c !== col)); setSlicerValues(p => { const c2 = { ...p }; delete c2[col]; return c2; }); }}
                        className="absolute top-2 right-2 text-slate-400 hover:text-rose-600"><X className="w-3 h-3" /></button>
                      <label className="block text-[10px] font-black text-slate-600 uppercase truncate max-w-[80%]">{col}</label>
                      <select value={slicerValues[col] || ''} onChange={e => setSlicerValues(p => ({ ...p, [col]: e.target.value }))}
                        className="w-full text-[10px] bg-white border border-slate-200 rounded px-2 py-1 focus:outline-none focus:border-blue-500 font-semibold">
                        <option value="">All ({opts.length})</option>
                        {opts.map(o => <option key={o} value={o}>{o}</option>)}
                      </select>
                    </div>
                  );
                })
              }
            </div>
          </div>
        )}

        {/* Excel Grid Card */}
        <div className="flex-1 bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden w-full">
          {/* Toolbar */}
          <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2.5 border-b border-slate-100 bg-slate-50/50">
            <div className="flex items-center gap-2 flex-wrap">
              {/* Address indicator */}
              <div className="bg-white border border-slate-200 rounded-lg px-2.5 py-1 min-w-[70px] text-center shadow-inner">
                <span className="text-xs font-mono font-black text-blue-600">{activeCellAddress || '—'}</span>
              </div>
              {/* Formula fx input bar */}
              <div className="flex items-center gap-1.5 bg-white border border-slate-200 rounded-lg px-3 py-1 min-w-[160px] max-w-[280px]">
                <span className="text-[10px] text-slate-400 font-bold italic select-none">fx</span>
                <span className="text-xs text-slate-700 truncate flex-1 font-medium">
                  {activeCell ? getCellValue((currentPage - 1) * pageSize + activeCell.row, activeHeaders[activeCell.col]) : ''}
                </span>
                {activeCell && String(getCellValue((currentPage - 1) * pageSize + activeCell.row, activeHeaders[activeCell.col])).trim().startsWith('=') && (
                  <span className="text-[10px] font-black text-emerald-600 shrink-0 flex items-center gap-0.5">
                    <Sigma className="w-2.5 h-2.5" />
                    {(() => {
                      const v = resolveDisplayValue((currentPage - 1) * pageSize + activeCell.row, activeCell.col);
                      return typeof v === 'number' ? fmtNum(v) : String(v);
                    })()}
                  </span>
                )}
              </div>

              {/* Undo / Redo controls */}
              <div className="flex items-center border border-slate-200 rounded-lg bg-white overflow-hidden shadow-sm">
                <button onClick={handleUndoClick} disabled={undoStack.length === 0} title="Undo"
                  className="p-1.5 hover:bg-slate-50 border-r border-slate-150 disabled:opacity-30 transition-all">
                  <Undo2 className="w-3.5 h-3.5 text-slate-600" />
                </button>
                <button onClick={handleRedoClick} disabled={redoStack.length === 0} title="Redo"
                  className="p-1.5 hover:bg-slate-50 disabled:opacity-30 transition-all">
                  <Redo2 className="w-3.5 h-3.5 text-slate-600" />
                </button>
              </div>

              {/* Cell Merge / Split buttons */}
              {onMergedCellsChange && (
                <div className="flex items-center border border-slate-200 rounded-lg bg-white overflow-hidden shadow-sm">
                  <button onClick={handleMergeRange} disabled={!hasActiveSelection} title="Merge Selected Cells (range, whole columns, or whole rows)"
                    className="p-1.5 hover:bg-slate-50 border-r border-slate-150 disabled:opacity-30 transition-all flex items-center gap-1 text-[10px] font-black text-slate-700">
                    <Merge className="w-3.5 h-3.5 text-slate-600" />Merge
                  </button>
                  <button onClick={handleSplitRange} title="Split Merged Cell"
                    className="p-1.5 hover:bg-slate-50 disabled:opacity-30 transition-all flex items-center gap-1 text-[10px] font-black text-slate-700">
                    <Split className="w-3.5 h-3.5 text-slate-600" />Split
                  </button>
                </div>
              )}

              {/* Excel auto calculations (SUM / AVERAGE...) */}
              {hasActiveSelection && (
                <div className="flex items-center gap-1.5 bg-emerald-50 border border-emerald-200 rounded-lg px-3 py-1 animate-fadeIn">
                  <TrendingUp className="w-3 h-3 text-emerald-600 shrink-0" />
                  <select value={excelFunc} onChange={e => setExcelFunc(e.target.value as ExcelFunc)}
                    className="text-[10px] font-black text-emerald-700 bg-transparent border-0 outline-none cursor-pointer">
                    {EXCEL_FUNCTIONS.map(f => <option key={f} value={f}>{f}</option>)}
                  </select>
                  <span className="text-[10px] font-bold text-emerald-600">=</span>
                  <span className="text-xs font-black text-emerald-800">{fmtNum(funcResult)}</span>
                  <span className="text-[9px] text-emerald-500 ml-0.5">({selectedValuesForFunc.length} values)</span>
                </div>
              )}

              {/* Slicers sidebar toggle */}
              <button onClick={() => setShowFilterPanel(!showFilterPanel)}
                className={`inline-flex items-center gap-1 px-2.5 py-1.5 text-[10px] font-bold rounded-lg border transition-all shadow-sm ${showFilterPanel ? 'bg-blue-50 border-blue-200 text-blue-700' : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'}`}>
                <Search className="w-3 h-3" />Slicers ({activeSlicers.filter(s => activeTable.headers.includes(s)).length})
              </button>
            </div>
            <div className="flex items-center gap-2">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                <input type="text" placeholder="Search..." value={searchTerm}
                  onChange={e => { setSearchTerm(e.target.value); setCurrentPage(1); }}
                  className="text-xs pl-8 pr-3 py-1.5 bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-blue-500 w-32" />
              </div>
              <div className="relative">
                <button onClick={() => setColumnDropdownOpen(!columnDropdownOpen)}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[10px] font-bold text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50">
                  <Columns className="w-3 h-3 text-slate-500" />Cols ({activeHeaders.length}/{(activeTable.headers || []).length})
                </button>
                {columnDropdownOpen && (
                  <div className="absolute right-0 mt-1 w-56 bg-white border border-slate-200 rounded-xl shadow-xl z-50 p-3 max-h-72 overflow-y-auto">
                    <div className="flex items-center justify-between pb-2 mb-2 border-b border-slate-100 text-xs font-bold text-slate-700">
                      <span>Columns</span>
                      <div className="flex gap-2">
                        <button onClick={() => toggleAllColumns(true)} className="text-blue-600 hover:underline">All</button>
                        <button onClick={() => toggleAllColumns(false)} className="text-slate-400 hover:underline">None</button>
                      </div>
                    </div>
                    {(activeTable.headers || []).map(h => (
                      <label key={h} className="flex items-center gap-2 text-xs text-slate-700 hover:bg-slate-50 p-1 rounded cursor-pointer">
                        <input type="checkbox" checked={!!visibleColumns[h]} onChange={() => setVisibleColumns(p => ({ ...p, [h]: !p[h] }))}
                          className="rounded border-slate-300 text-blue-600" />
                        <ColTypeIcon type={colTypes[h]} /><span className="truncate">{h}</span>
                      </label>
                    ))}
                  </div>
                )}
              </div>
              <button onClick={handleExportCSV}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[10px] font-bold text-white bg-blue-600 hover:bg-blue-700 rounded-lg shadow-sm">
                <Download className="w-3 h-3" />Export CSV
              </button>
            </div>
          </div>

          {/* Table metadata bar */}
          <div className="flex items-center gap-3 px-4 py-1 bg-slate-50 border-b border-slate-100 text-[10px] text-slate-500 font-semibold flex-wrap">
            <span className="flex items-center gap-1"><Database className="w-3 h-3" />{processedRows.length.toLocaleString()} rows × {activeHeaders.length} cols</span>
            {selectedCols.size > 0 && <span className="text-blue-600 font-black">{selectedCols.size} column{selectedCols.size > 1 ? 's' : ''} selected</span>}
            {selectedRows.size > 0 && <span className="text-blue-600 font-black">{selectedRows.size} row{selectedRows.size > 1 ? 's' : ''} selected</span>}
            {selectedRange && <span className="text-indigo-600 font-black">Range selected</span>}
            {multiSelectedCells.size > 0 && <span className="text-indigo-600 font-black">{multiSelectedCells.size} cell{multiSelectedCells.size > 1 ? 's' : ''} selected</span>}
            {editCell !== null && <span className="text-amber-600 flex items-center gap-1"><Edit3 className="w-3 h-3 text-slate-600" />Editing {activeCellAddress} — Enter/Tab confirm · Esc cancel{suggestions.length > 0 ? ' · ↑↓ to pick a suggestion' : ''}</span>}
            {Object.keys(cellEdits).length > 0 && <span className="text-emerald-600">{Object.keys(cellEdits).length} row(s) edited</span>}
            <span className="text-slate-400 italic ml-auto hidden md:inline">Tip: type = to start a formula, e.g. =SUM(B1:B10) or =A1*2</span>
          </div>

          {/* Grid table container */}
          <div className="overflow-auto" style={{ maxHeight: '60vh' }}>
            <table className="text-xs border-collapse" style={{ tableLayout: 'fixed', minWidth: '100%' }}>
              <thead style={{ position: 'sticky', top: 0, zIndex: 20 }}>
                {/* Column letter row */}
                <tr className="bg-slate-100 border-b border-slate-300">
                  <th className="min-w-[48px] w-12 bg-slate-200 border-r border-b border-slate-300 text-center text-slate-500 font-black text-[9px] select-none"
                    style={{ position: 'sticky', left: 0, zIndex: 30 }}>
                    {cleanTableName(activeTable.name).slice(0, 3).toUpperCase()}
                  </th>
                  {activeHeaders.map((h, ci) => (
                    <th key={h} style={{ width: 160 }}
                      className={`min-w-[130px] px-2 py-1 text-center font-black text-[9px] border-r border-slate-300 cursor-pointer select-none transition-all ${selectedCols.has(ci) ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-500 hover:bg-blue-100 hover:text-blue-700'}`}
                      onClick={e => handleColHeaderClick(e, ci)}
                      onContextMenu={e => { e.preventDefault(); setColMenu({ col: ci, x: e.clientX, y: e.clientY }); }}>
                      {colIndexToLetter(ci)}
                    </th>
                  ))}
                </tr>
                {/* Column Name row */}
                <tr className="bg-white border-b border-slate-200">
                  <th className="min-w-[48px] w-12 bg-slate-50 border-r border-slate-200 text-center text-slate-400 font-black text-[9px] select-none"
                    style={{ position: 'sticky', left: 0, zIndex: 30 }}>#</th>
                  {activeHeaders.map((h, ci) => {
                    const isRenaming = renameColIdx === ci;
                    return (
                      <th key={h} style={{ width: 160 }}
                        onDoubleClick={() => startRenameColumn(ci, h)}
                        onContextMenu={e => { e.preventDefault(); setColMenu({ col: ci, x: e.clientX, y: e.clientY }); }}
                        className={`min-w-[130px] px-2 py-1.5 text-left text-[10px] font-black border-r border-slate-200 cursor-pointer group select-none transition-all ${selectedCols.has(ci) ? 'bg-blue-50 text-blue-800' : 'text-slate-700 hover:bg-slate-50'}`}>
                        {isRenaming ? (
                          <input value={renameColValue} onChange={e => setRenameColValue(e.target.value)}
                            onKeyDown={e => handleColumnNameChange(e, h)} onBlur={e => handleColumnNameChange(e, h)}
                            className="w-full text-xs font-black border border-blue-400 rounded px-1 outline-none text-slate-900"
                            autoFocus />
                        ) : (
                          <div className="flex items-center gap-1.5 min-w-0" onClick={e => e.stopPropagation()}>
                            <ColTypeIcon type={colTypes[h]} />
                            <span className="truncate flex-1 cursor-pointer" title={h} onClick={() => handleSort(h)}>{h}</span>
                            <ArrowUpDown className="w-2.5 h-2.5 text-slate-300 group-hover:text-blue-500 shrink-0 cursor-pointer" onClick={() => handleSort(h)} />
                          </div>
                        )}
                        {sortColumn === h && <div className="w-full h-0.5 bg-blue-500 mt-0.5 rounded" />}
                      </th>
                    );
                  })}
                </tr>
              </thead>
              <tbody>
                {paginatedRows.length > 0 ? paginatedRows.map((row, pri) => {
                  const gi = (currentPage - 1) * pageSize + pri;
                  const isRowSel = selectedRows.has(gi);

                  return (
                    <tr key={pri} className={`border-b border-slate-100 transition-colors ${isRowSel ? 'bg-blue-50/40' : 'hover:bg-slate-50/50'}`}>
                      {/* Row index / header (click to select entire row) */}
                      <td className={`min-w-[48px] w-12 text-center font-mono font-black text-[10px] border-r border-slate-200 cursor-pointer select-none transition-all ${isRowSel ? 'bg-blue-600 text-white' : 'bg-slate-50 text-slate-400 hover:bg-slate-200 hover:text-slate-800'}`}
                        style={{ position: 'sticky', left: 0, zIndex: 10, height: 26 }}
                        onClick={e => handleRowHeaderClick(e, gi)}>
                        {gi + 1}
                      </td>
                      {activeHeaders.map((h, ci) => {
                        const isCellActive = activeCell?.row === pri && activeCell?.col === ci;
                        const isEditing = editCell?.row === gi && editCell?.col === ci;
                        const hasEdit = cellEdits[gi]?.[h] !== undefined;

                        // Selection checks
                        const inRange = selectedRange && (
                          (() => {
                            const minR = Math.min(selectedRange.startRow, selectedRange.endRow);
                            const maxR = Math.max(selectedRange.startRow, selectedRange.endRow);
                            const minC = Math.min(selectedRange.startCol, selectedRange.endCol);
                            const maxC = Math.max(selectedRange.startCol, selectedRange.endCol);
                            return pri >= minR && pri <= maxR && ci >= minC && ci <= maxC;
                          })()
                        );
                        const inMulti = multiSelectedCells.has(`${pri},${ci}`);
                        const isColSel = selectedCols.has(ci);

                        const isHighlighted = isCellActive || isRowSel || isColSel || inRange || inMulti;

                        // Merge details
                        const mergeCover = getMergedCellCover(gi, ci);
                        if (mergeCover && !mergeCover.isTopLeft) {
                          return null; // Skip non-top-left cells of a merged cell
                        }

                        const rawVal = getCellValue(gi, h);
                        const isFormulaCell = typeof rawVal === 'string' && rawVal.trim().startsWith('=');
                        const resolved = resolveDisplayValue(gi, ci);
                        const isErrorVal = typeof resolved === 'string' && resolved.startsWith('#') && resolved.endsWith('!') || resolved === '#NAME?';
                        const isNum = typeof resolved === 'number' || (!isFormulaCell && colTypes[h] === 'numeric');

                        let displayStr: string;
                        if (typeof resolved === 'number') displayStr = resolved.toLocaleString('en-IN', { maximumFractionDigits: 4 });
                        else if (typeof resolved === 'boolean') displayStr = resolved ? 'TRUE' : 'FALSE';
                        else displayStr = resolved == null ? '' : String(resolved);

                        return (
                          <td key={h} style={{ width: 160, height: 26, ...(hasEdit ? { borderTop: '2px solid #10b981' } : {}) }}
                            rowSpan={mergeCover?.rowSpan} colSpan={mergeCover?.colSpan}
                            className={`min-w-[130px] px-2 py-0 border-r border-slate-100 cursor-cell select-none transition-all relative ${isCellActive ? 'outline outline-2 outline-blue-500 outline-offset-[-2px] bg-blue-50/40 z-10' : ''} ${isHighlighted && !isCellActive ? 'bg-blue-50/20' : ''} ${isNum ? 'text-right font-mono' : 'text-left'}`}
                            onClick={e => handleCellClick(e, pri, ci)}
                            onDoubleClick={() => startEdit(gi, ci, h)}>
                            {isEditing ? (
                              <div className="relative">
                                <input ref={editInputRef} value={editValue}
                                  onChange={e => { setEditValue(e.target.value); updateSuggestions(e.target.value, h); }}
                                  onKeyDown={e => {
                                    if (suggestions.length > 0) {
                                      if (e.key === 'ArrowDown') { e.preventDefault(); setSuggestionIndex(i => Math.min(i + 1, suggestions.length - 1)); return; }
                                      if (e.key === 'ArrowUp') { e.preventDefault(); setSuggestionIndex(i => Math.max(i - 1, 0)); return; }
                                      if ((e.key === 'Tab' || e.key === 'Enter') && suggestionIndex >= 0) { e.preventDefault(); acceptSuggestion(suggestionIndex); return; }
                                      if (e.key === 'Escape') { closeSuggestions(); return; }
                                    }
                                    if (e.key === 'Enter') confirmEdit(gi, h);
                                    if (e.key === 'Escape') setEditCell(null);
                                    if (e.key === 'Tab') { e.preventDefault(); confirmEdit(gi, h); const nc = ci + 1; if (nc < activeHeaders.length) startEdit(gi, nc, activeHeaders[nc]); }
                                  }}
                                  onBlur={() => confirmEdit(gi, h)}
                                  className="w-full bg-white border-0 outline-none text-xs font-medium text-slate-900 px-0"
                                  style={{ height: 24 }} />
                                {suggestions.length > 0 && (
                                  <div className="absolute left-0 top-full z-40 mt-0.5 bg-white border border-slate-200 rounded-lg shadow-xl text-[11px] max-h-40 overflow-y-auto" style={{ minWidth: 160 }}>
                                    {suggestions.map((s, si) => (
                                      <div key={s} onMouseDown={e => { e.preventDefault(); acceptSuggestion(si); }}
                                        className={`px-2 py-1 cursor-pointer whitespace-nowrap ${si === suggestionIndex ? 'bg-blue-100 text-blue-800' : 'hover:bg-slate-50 text-slate-700'}`}>
                                        {suggestionMode === 'function'
                                          ? <span className="font-mono font-bold text-violet-700">{s}(...)</span>
                                          : <span>{s}</span>}
                                      </div>
                                    ))}
                                  </div>
                                )}
                              </div>
                            ) : (
                              <span className={`block truncate text-[11px] py-1 ${isErrorVal ? 'text-rose-600 font-bold' : isFormulaCell ? 'text-violet-700 font-semibold' : isNum ? 'text-slate-800 font-semibold' : 'text-slate-700'} ${hasEdit && !isFormulaCell ? 'text-emerald-700 font-semibold' : ''}`}
                                title={isFormulaCell ? rawVal : undefined}>
                                {displayStr}
                              </span>
                            )}
                          </td>
                        );
                      })}
                    </tr>
                  );
                }) : (
                  <tr><td colSpan={activeHeaders.length + 1} className="py-12 text-center text-slate-400 text-xs italic">No records match your search.</td></tr>
                )}
              </tbody>
            </table>
          </div>

          {/* Pagination */}
          <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2 border-t border-slate-100 bg-slate-50/50">
            <div className="text-[10px] text-slate-500">
              Rows{' '}
              <span className="font-bold text-slate-700">{processedRows.length === 0 ? 0 : (currentPage - 1) * pageSize + 1}</span>
              {'\u2013'}
              <span className="font-bold text-slate-700">{Math.min(currentPage * pageSize, processedRows.length)}</span>
              {' of '}<span className="font-bold text-slate-700">{processedRows.length.toLocaleString()}</span>
            </div>
            <div className="flex items-center gap-3">
              <div className="flex items-center gap-1.5 text-[10px] text-slate-600">
                <span>Per page:</span>
                <select value={pageSize} onChange={e => { setPageSize(Number(e.target.value)); setCurrentPage(1); }}
                  className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[10px] focus:outline-none">
                  {[25, 50, 100, 200, 500].map(s => <option key={s} value={s}>{s}</option>)}
                </select>
              </div>
              <div className="flex items-center gap-1">
                <button disabled={currentPage === 1} onClick={() => setCurrentPage(p => Math.max(p - 1, 1))}
                  className="p-1 rounded border border-slate-200 text-slate-500 hover:bg-slate-100 disabled:opacity-40"><ChevronLeft className="w-3.5 h-3.5" /></button>
                <span className="text-[10px] text-slate-600 px-1"><span className="font-bold">{currentPage}</span> / <span className="font-bold">{totalPages}</span></span>
                <button disabled={currentPage === totalPages} onClick={() => setCurrentPage(p => Math.min(p + 1, totalPages))}
                  className="p-1 rounded border border-slate-200 text-slate-500 hover:bg-slate-100 disabled:opacity-40"><ChevronRight className="w-3.5 h-3.5" /></button>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
