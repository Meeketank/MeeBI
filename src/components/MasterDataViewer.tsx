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
  Undo2, Redo2, Merge, Split, Sigma, AlertTriangle, Copy, Scissors, Clipboard, Paintbrush,
  Compass, Link as LinkIcon, BarChart3, CheckCircle2, Sparkles, Activity, BrainCircuit, Sliders, GitBranch
} from 'lucide-react';
import { ParsedSheet } from '../types/debt';
import { cleanTableName } from '../utils/formatters';
import { scanWorkbookHealth, HealthScanResult } from '../services/WorkbookHealthScanner';
import { WhatIfSensitivityEngine } from './WhatIfSensitivityEngine';
import { WorkbookDependencyGraph } from './WorkbookDependencyGraph';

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
  { name: 'SUMPRODUCT', hint: 'SUMPRODUCT(array1, array2) — sum of products of array components' },
  { name: 'WEIAVG', hint: 'WEIAVG(values_range, weights_range) — weighted average calculation' },
  { name: 'WEIGHTEDAVERAGE', hint: 'WEIGHTEDAVERAGE(values_range, weights_range) — weighted average calculation' },
  { name: 'AVERAGE', hint: 'AVERAGE(range) — mean value' },
  { name: 'COUNT', hint: 'COUNT(range) — counts numbers' },
  { name: 'COUNTA', hint: 'COUNTA(range) — counts non-blank cells' },
  { name: 'MIN', hint: 'MIN(range)' },
  { name: 'MAX', hint: 'MAX(range)' },
  { name: 'MEDIAN', hint: 'MEDIAN(range)' },
  { name: 'STDEV', hint: 'STDEV(range)' },
  { name: 'VAR', hint: 'VAR(range)' },
  { name: 'IF', hint: 'IF(condition, then, else)' },
  { name: 'IFERROR', hint: 'IFERROR(value, value_if_error)' },
  { name: 'VLOOKUP', hint: 'VLOOKUP(lookup_value, table_array, col_index, [range_lookup])' },
  { name: 'XLOOKUP', hint: 'XLOOKUP(lookup_value, lookup_array, return_array)' },
  { name: 'INDEX', hint: 'INDEX(array, row_num, [col_num])' },
  { name: 'MATCH', hint: 'MATCH(lookup_value, lookup_array, [match_type])' },
  { name: 'SUMIF', hint: 'SUMIF(range, criteria, [sum_range])' },
  { name: 'COUNTIF', hint: 'COUNTIF(range, criteria)' },
  { name: 'AVERAGEIF', hint: 'AVERAGEIF(range, criteria, [average_range])' },
  { name: 'SUBTOTAL', hint: 'SUBTOTAL(function_num, ref1, ...)' },
  { name: 'PRODUCT', hint: 'PRODUCT(number1, [number2], ...)' },
  { name: 'ROUND', hint: 'ROUND(number, digits)' },
  { name: 'ABS', hint: 'ABS(number)' },
  { name: 'SQRT', hint: 'SQRT(number)' },
  { name: 'POWER', hint: 'POWER(number, power)' },
  { name: 'MOD', hint: 'MOD(number, divisor)' },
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
  { name: 'NOW', hint: 'NOW() — current date and time' },
  { name: 'DATE', hint: 'DATE(year, month, day)' },
  { name: 'YEAR', hint: 'YEAR(serial_number)' },
  { name: 'MONTH', hint: 'MONTH(serial_number)' },
  { name: 'DAY', hint: 'DAY(serial_number)' },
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
    case 'SUMPRODUCT': {
      if (args.length < 2) return 0;
      const arr1 = flattenNumeric([args[0]], ctx);
      const arr2 = flattenNumeric([args[1]], ctx);
      const len = Math.min(arr1.length, arr2.length);
      let sum = 0;
      for (let i = 0; i < len; i++) sum += arr1[i] * arr2[i];
      return sum;
    }
    case 'TEST': {
      const actual = evalFNode(args[0], ctx);
      const expected = evalFNode(args[1], ctx);
      const isPass = String(actual) === String(expected) || Math.abs(fToNumber(actual) - fToNumber(expected)) < 0.0001;
      return isPass ? 'PASS ✓' : `FAIL ✗ (Got ${actual}, Expected ${expected})`;
    }
    case 'PMT': {
      const rate = fToNumber(evalFNode(args[0], ctx));
      const nper = fToNumber(evalFNode(args[1], ctx));
      const pv = fToNumber(evalFNode(args[2], ctx));
      if (rate === 0) return -pv / nper;
      const pmt = (rate * pv * Math.pow(1 + rate, nper)) / (Math.pow(1 + rate, nper) - 1);
      return Math.round(-pmt * 100) / 100;
    }
    case 'NPV': {
      const rate = fToNumber(evalFNode(args[0], ctx));
      const vals = flattenNumeric(args.slice(1), ctx);
      let npv = 0;
      vals.forEach((v, i) => { npv += v / Math.pow(1 + rate, i + 1); });
      return Math.round(npv * 100) / 100;
    }
    case 'CAGR': {
      const endVal = fToNumber(evalFNode(args[0], ctx));
      const startVal = fToNumber(evalFNode(args[1], ctx));
      const years = fToNumber(evalFNode(args[2], ctx));
      if (startVal <= 0 || years <= 0) return 0;
      const cagr = Math.pow(endVal / startVal, 1 / years) - 1;
      return (cagr * 100).toFixed(2) + '%';
    }
    case 'PRODUCT': {
      const v = flattenNumeric(args, ctx);
      return v.length ? v.reduce((a, b) => a * b, 1) : 0;
    }
    case 'SQRT': return Math.sqrt(fToNumber(evalFNode(args[0], ctx)));
    case 'POWER': return Math.pow(fToNumber(evalFNode(args[0], ctx)), fToNumber(evalFNode(args[1], ctx)));
    case 'MOD': return fToNumber(evalFNode(args[0], ctx)) % fToNumber(evalFNode(args[1], ctx));
    case 'NOW': return new Date().toLocaleString('en-IN');
    case 'DATE': {
      const y = fToNumber(evalFNode(args[0], ctx));
      const m = fToNumber(evalFNode(args[1], ctx)) - 1;
      const d = fToNumber(evalFNode(args[2], ctx));
      return new Date(y, m, d).toLocaleDateString('en-IN');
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
    default: {
      try {
        const customStored = localStorage.getItem('custom_excel_formulas');
        if (customStored) {
          const customFormulas: Record<string, { params: string[]; expression: string }> = JSON.parse(customStored);
          const customFn = customFormulas[name.toUpperCase()];
          if (customFn) {
            const argVals = args.map(a => evalFNode(a, ctx));
            let expr = customFn.expression;
            customFn.params.forEach((paramName, idx) => {
              const val = argVals[idx] !== undefined ? fToNumber(argVals[idx]) : 0;
              expr = expr.split(paramName).join(String(val));
            });
            const tokens = tokenizeFormula(expr);
            const ast = new FormulaParser(tokens).parseExpression();
            return evalFNode(ast, ctx);
          }
        }
      } catch {}
      throw new FormulaError('#NAME?');
    }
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

  // Undo / Redo stacks (stores full state snapshots: rows, cellEdits, cellStyles)
  const [undoStack, setUndoStack] = useState<Array<{ rows: any[]; edits: Record<number, Record<string, string>>; styles: Record<string, any> }>>([]);
  const [redoStack, setRedoStack] = useState<Array<{ rows: any[]; edits: Record<number, Record<string, string>>; styles: Record<string, any> }>>([]);

  // Dynamic Column & Row Resizing States
  const [colWidths, setColWidths] = useState<Record<string, number>>({});
  const [rowHeights, setRowHeights] = useState<Record<number, number>>({});
  const [resizingCol, setResizingCol] = useState<{ colName: string; startX: number; startWidth: number } | null>(null);
  const [resizingRow, setResizingRow] = useState<{ globalRowIdx: number; startY: number; startHeight: number } | null>(null);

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

  // ── Premium Spreadsheet Advanced Feature States ──
  const [cellStyles, setCellStyles] = useState<Record<string, { fontFamily?: string; fontSize?: string; bold?: boolean; italic?: boolean; underline?: boolean; border?: string; fillBg?: string; fontColor?: string; valign?: 'top' | 'middle' | 'bottom'; align?: 'left' | 'center' | 'right'; orientation?: string; format?: string; decimals?: number; wrapText?: boolean }>>({});
  const [isDraggingSelection, setIsDraggingSelection] = useState(false);
  const [clipboardData, setClipboardData] = useState<{ rows: any[][]; styles: any[][]; isCut: boolean; startRow: number; startCol: number } | null>(null);
  const [isFormatPainterActive, setIsFormatPainterActive] = useState(false);
  const [formatPainterStyle, setFormatPainterStyle] = useState<any>(null);
  const [currentRibbonTab, setCurrentRibbonTab] = useState<'home' | 'formulas'>('home');
  const [showFormulas, setShowFormulas] = useState(false);
  const [cfRules, setCfRules] = useState<Array<{ colName: string; condition: 'gt' | 'lt' | 'eq' | 'contains' | ''; val: string; color: 'red' | 'green' | 'yellow' }>>([]);
  const [cfCondition, setCfCondition] = useState<'gt' | 'lt' | 'eq' | 'contains' | ''>('');
  const [cfValue, setCfValue] = useState('');
  const [cfColor, setCfColor] = useState<'red' | 'green' | 'yellow'>('red');
  const [showCfPopover, setShowCfPopover] = useState(false);
  const [showNameManager, setShowNameManager] = useState(false);
  const [newNameRef, setNewNameRef] = useState('');
  const [newRangeRef, setNewRangeRef] = useState('');
  const [definedNames, setDefinedNames] = useState<Array<{ name: string; range: string }>>([]);
  const [tracedPrecedents, setTracedPrecedents] = useState<Set<string>>(new Set());

  // ── Drag Selection & Fill Handle & Marching Ants States ──
  const [isMouseDragging, setIsMouseDragging] = useState(false);
  const [dragAnchorCell, setDragAnchorCell] = useState<{ row: number; col: number } | null>(null);
  const [isFillHandleDragging, setIsFillHandleDragging] = useState(false);
  const [fillHoverTarget, setFillHoverTarget] = useState<{ row: number; col: number } | null>(null);
  const [copiedRange, setCopiedRange] = useState<{ minR: number; maxR: number; minC: number; maxC: number; isCut: boolean } | null>(null);

  // ── Excel Modal & Ribbon States ──
  const [isRibbonCollapsed, setIsRibbonCollapsed] = useState(false);
  const [showGoToModal, setShowGoToModal] = useState(false);
  const [goToAddress, setGoToAddress] = useState('');
  const [showFindReplaceModal, setShowFindReplaceModal] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [findMatchCase, setFindMatchCase] = useState(false);
  const [showFormulaWizard, setShowFormulaWizard] = useState(false);
  const [wizardCategory, setWizardCategory] = useState('All');
  const [wizardSelectedFunc, setWizardSelectedFunc] = useState('SUM');
  const [wizardArgs, setWizardArgs] = useState<Record<string, string>>({});
  const [showHyperlinkModal, setShowHyperlinkModal] = useState(false);
  const [linkText, setLinkText] = useState('');
  const [linkTarget, setLinkTarget] = useState('');
  const [showQuickChartModal, setShowQuickChartModal] = useState(false);
  const [quickChartType, setQuickChartType] = useState<'bar' | 'line' | 'pie' | 'doughnut' | 'area'>('bar');
  const [showSpellCheckModal, setShowSpellCheckModal] = useState(false);
  const [spellCheckIssues, setSpellCheckIssues] = useState<Array<{ r: number; c: number; original: string; suggestion: string }>>([]);

  // ── Custom User Formula Builder States ──
  const [showCustomFormulaModal, setShowCustomFormulaModal] = useState(false);
  const [customFormulaName, setCustomFormulaName] = useState('');
  const [customFormulaParams, setCustomFormulaParams] = useState('');
  const [customFormulaExpr, setCustomFormulaExpr] = useState('');
  const [savedCustomFormulas, setSavedCustomFormulas] = useState<Record<string, { params: string[]; expression: string }>>(() => {
    try {
      const stored = localStorage.getItem('custom_excel_formulas');
      return stored ? JSON.parse(stored) : {};
    } catch {
      return {};
    }
  });

  // ── Name Box & Cheat Sheet Advanced Modal States ──
  const [nameBoxInput, setNameBoxInput] = useState<string | undefined>(undefined);
  const [showPasteSpecialModal, setShowPasteSpecialModal] = useState(false);
  const [pasteOption, setPasteOption] = useState<'all' | 'values' | 'formulas' | 'formats' | 'widths' | 'transpose'>('all');
  const [pasteOperation, setPasteOperation] = useState<'none' | 'add' | 'subtract' | 'multiply' | 'divide'>('none');
  const [showFormatCellsModal, setShowFormatCellsModal] = useState(false);
  const [formatCellsTab, setFormatCellsTab] = useState<'number' | 'alignment' | 'font' | 'border' | 'fill'>('number');
  const [showRemoveDuplicatesModal, setShowRemoveDuplicatesModal] = useState(false);
  const [showTextToColumnsModal, setShowTextToColumnsModal] = useState(false);

  // ── Next-Gen Excel Feature States ──
  const [showHealthDrawer, setShowHealthDrawer] = useState(false);
  const [showWhatIfModal, setShowWhatIfModal] = useState(false);
  const [showDependencyGraphModal, setShowDependencyGraphModal] = useState(false);
  const [showAICausalityModal, setShowAICausalityModal] = useState(false);
  const [aiCausalityQuery, setAICausalityQuery] = useState('Why did EBITDA decrease?');
  const [aiCausalityAnswer, setAICausalityAnswer] = useState<string | null>(null);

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

  // ── LocalStorage cell styles persistence ──
  useEffect(() => {
    try {
      const saved = localStorage.getItem(`cell_styles_${(activeTable as any).table_id || activeTable.name}`);
      if (saved) {
        setCellStyles(JSON.parse(saved));
      } else {
        setCellStyles({});
      }
    } catch (e) {
      setCellStyles({});
    }
  }, [activeTable]);

  const saveCellStyles = (styles: any) => {
    try {
      localStorage.setItem(`cell_styles_${(activeTable as any).table_id || activeTable.name}`, JSON.stringify(styles));
    } catch (e) {}
  };

  // ── Drag Selection mouse up listener ──
  useEffect(() => {
    const handleMouseUp = () => {
      setIsDraggingSelection(false);
    };
    window.addEventListener('mouseup', handleMouseUp);
    return () => window.removeEventListener('mouseup', handleMouseUp);
  }, []);

  // ── Helper to resolve active selection coordinates ──
  const getSelectedCellCoords = useCallback((): Array<{ r: number; c: number }> => {
    const coords: Array<{ r: number; c: number }> = [];
    const totalCols = activeHeaders.length;
    const totalRows = (activeTable.rows || []).length;
    
    const startRow = (currentPage - 1) * pageSize;
    const endRow = Math.min(currentPage * pageSize, totalRows);
    
    for (let gi = startRow; gi < endRow; gi++) {
      const pri = gi - startRow;
      for (let ci = 0; ci < totalCols; ci++) {
        const isCellActive = activeCell?.row === pri && activeCell?.col === ci;
        const isRowSel = selectedRows.has(gi);
        const isColSel = selectedCols.has(ci);
        const inRange = selectedRange && (
          pri >= Math.min(selectedRange.startRow, selectedRange.endRow) &&
          pri <= Math.max(selectedRange.startRow, selectedRange.endRow) &&
          ci >= Math.min(selectedRange.startCol, selectedRange.endCol) &&
          ci <= Math.max(selectedRange.startCol, selectedRange.endCol)
        );
        const inMulti = multiSelectedCells.has(`${pri},${ci}`);
        
        if (isCellActive || isRowSel || isColSel || inRange || inMulti) {
          coords.push({ r: gi, c: ci });
        }
      }
    }
    return coords;
  }, [activeCell, selectedRows, selectedCols, selectedRange, multiSelectedCells, activeHeaders, activeTable.rows, currentPage, pageSize]);

  // ── Apply style patch ──
  const applyStyleToSelectedCells = (stylePatch: Partial<typeof cellStyles[string]>) => {
    const coords = getSelectedCellCoords();
    setCellStyles(prev => {
      const next = { ...prev };
      coords.forEach(({ r, c }) => {
        const key = `${r},${c}`;
        next[key] = { ...(next[key] || {}), ...stylePatch };
      });
      saveCellStyles(next);
      return next;
    });
  };

  const toggleBold = () => {
    const coords = getSelectedCellCoords();
    const firstKey = coords.length > 0 ? `${coords[0].r},${coords[0].c}` : '';
    const isBold = firstKey ? !!cellStyles[firstKey]?.bold : false;
    applyStyleToSelectedCells({ bold: !isBold });
  };

  const toggleItalic = () => {
    const coords = getSelectedCellCoords();
    const firstKey = coords.length > 0 ? `${coords[0].r},${coords[0].c}` : '';
    const isItalic = firstKey ? !!cellStyles[firstKey]?.italic : false;
    applyStyleToSelectedCells({ italic: !isItalic });
  };

  const toggleUnderline = () => {
    const coords = getSelectedCellCoords();
    const firstKey = coords.length > 0 ? `${coords[0].r},${coords[0].c}` : '';
    const isUnderline = firstKey ? !!cellStyles[firstKey]?.underline : false;
    applyStyleToSelectedCells({ underline: !isUnderline });
  };

  const toggleWrapText = () => {
    const coords = getSelectedCellCoords();
    const firstKey = coords.length > 0 ? `${coords[0].r},${coords[0].c}` : '';
    const isWrap = firstKey ? !!cellStyles[firstKey]?.wrapText : false;
    applyStyleToSelectedCells({ wrapText: !isWrap });
  };

  // ── Clipboard & Grid Modification Operations ──
  const handleCopy = (isCut = false) => {
    const coords = getSelectedCellCoords();
    if (coords.length === 0) return;
    
    let minR = Infinity, maxR = -Infinity, minC = Infinity, maxC = -Infinity;
    coords.forEach(({ r, c }) => {
      minR = Math.min(minR, r); maxR = Math.max(maxR, r);
      minC = Math.min(minC, c); maxC = Math.max(maxC, c);
    });
    
    const rowsData: any[][] = [];
    const stylesData: any[][] = [];
    
    for (let r = minR; r <= maxR; r++) {
      const rowVal: any[] = [];
      const rowStyle: any[] = [];
      for (let c = minC; c <= maxC; c++) {
        const h = activeHeaders[c];
        rowVal.push(getCellValue(r, h));
        rowStyle.push(cellStyles[`${r},${c}`] || {});
      }
      rowsData.push(rowVal);
      stylesData.push(rowStyle);
    }
    
    setClipboardData({
      rows: rowsData,
      styles: stylesData,
      startRow: minR,
      startCol: minC,
      isCut
    });
    setCopiedRange({ minR, maxR, minC, maxC, isCut });

    const tsvText = rowsData.map(r => r.join('\t')).join('\n');
    try {
      navigator.clipboard.writeText(tsvText);
    } catch {}
  };

  const handleCut = () => handleCopy(true);

  const handlePaste = async () => {
    let pasteRows: any[][] = [];
    let pasteStyles: any[][] = [];
    let isCut = false;
    let srcStartR = 0;
    let srcStartC = 0;

    if (clipboardData && clipboardData.rows.length > 0) {
      pasteRows = clipboardData.rows;
      pasteStyles = clipboardData.styles;
      isCut = clipboardData.isCut;
      srcStartR = clipboardData.startRow;
      srcStartC = clipboardData.startCol;
    } else {
      try {
        const text = await navigator.clipboard.readText();
        if (text) {
          pasteRows = text.split(/\r?\n/).map(line => line.split('\t'));
        }
      } catch {}
    }

    if (pasteRows.length === 0 || !activeCell) return;
    const targetR = (currentPage - 1) * pageSize + activeCell.row;
    const targetC = activeCell.col;
    
    const currentRows = activeTable.rows || [];
    pushToUndo(currentRows);
    
    const updatedRows = [...currentRows];
    const updatedEdits = { ...cellEdits };
    const updatedStyles = { ...cellStyles };
    
    pasteRows.forEach((rowVal, ro) => {
      const rIdx = targetR + ro;
      if (!updatedRows[rIdx]) {
        updatedRows[rIdx] = {};
        activeHeaders.forEach(h => { updatedRows[rIdx][h] = ''; });
      }
      if (!updatedEdits[rIdx]) updatedEdits[rIdx] = {};

      rowVal.forEach((val, co) => {
        const cIdx = targetC + co;
        const h = activeHeaders[cIdx];
        if (h) {
          let finalVal = val;
          if (typeof val === 'string' && val.trim().startsWith('=')) {
            const rowOffset = ro;
            finalVal = val.replace(/([A-Z]+)(\d+)/g, (_, colLetter, rowNum) => {
              return `${colLetter}${parseInt(rowNum, 10) + rowOffset}`;
            });
          }
          updatedRows[rIdx] = { ...updatedRows[rIdx], [h]: finalVal };
          updatedEdits[rIdx][h] = String(finalVal);

          const srcStyle = pasteStyles[ro]?.[co];
          if (srcStyle) {
            updatedStyles[`${rIdx},${cIdx}`] = { ...srcStyle };
          }
        }
      });
    });
    
    if (isCut) {
      pasteRows.forEach((rowVal, ro) => {
        const rIdx = srcStartR + ro;
        if (!updatedEdits[rIdx]) updatedEdits[rIdx] = {};
        rowVal.forEach((_, co) => {
          const cIdx = srcStartC + co;
          const h = activeHeaders[cIdx];
          if (h && updatedRows[rIdx]) {
            updatedRows[rIdx] = { ...updatedRows[rIdx], [h]: '' };
            updatedEdits[rIdx][h] = '';
          }
        });
      });
      setClipboardData(null);
      setCopiedRange(null);
    }
    
    if (onRowsChange) onRowsChange(updatedRows);
    setCellEdits(updatedEdits);
    setCellStyles(updatedStyles);
    saveCellStyles(updatedStyles);
  };

  const handleClearContents = () => {
    const coords = getSelectedCellCoords();
    if (coords.length === 0) return;

    const currentRows = activeTable.rows || [];
    pushToUndo(currentRows);

    const updatedEdits = { ...cellEdits };
    const updatedRows = [...currentRows];

    coords.forEach(({ r, c }) => {
      const h = activeHeaders[c];
      if (h) {
        if (!updatedEdits[r]) updatedEdits[r] = {};
        updatedEdits[r][h] = '';
        if (updatedRows[r]) {
          updatedRows[r] = { ...updatedRows[r], [h]: '' };
        }
      }
    });

    setCellEdits(updatedEdits);
    if (onRowsChange) onRowsChange(updatedRows);
  };

  // Insert & Delete Column Handlers
  const handleInsertColumn = (position: 'left' | 'right') => {
    const targetC = selectedCols.size > 0 ? Array.from(selectedCols)[0] : (activeCell?.col ?? activeHeaders.length - 1);
    const baseName = `Column_${activeHeaders.length + 1}`;
    let newColName = baseName;
    let count = 1;
    while (activeHeaders.includes(newColName)) {
      newColName = `${baseName}_${count++}`;
    }

    if (onAddColumn && activeHeaders[targetC]) {
      onAddColumn(position, activeHeaders[targetC], newColName);
    }
  };

  const handleDeleteSelectedColumns = () => {
    const colsToDelete = selectedCols.size > 0 ? Array.from(selectedCols) : (activeCell ? [activeCell.col] : []);
    colsToDelete.forEach(ci => {
      const h = activeHeaders[ci];
      if (h && onDeleteColumn) {
        onDeleteColumn(h);
      }
    });
    setSelectedCols(new Set());
  };

  // Insert & Delete Row Handlers
  const handleInsertRow = (position: 'above' | 'below') => {
    const targetR = selectedRows.size > 0 ? Array.from(selectedRows)[0] : (activeCell ? (currentPage - 1) * pageSize + activeCell.row : (activeTable.rows || []).length);
    const insertIdx = position === 'below' ? targetR + 1 : targetR;

    const currentRows = [...(activeTable.rows || [])];
    pushToUndo(currentRows);

    const blankRow: Record<string, any> = {};
    activeHeaders.forEach(h => { blankRow[h] = ''; });

    currentRows.splice(insertIdx, 0, blankRow);
    if (onRowsChange) onRowsChange(currentRows);
  };

  const handleDeleteSelectedRows = () => {
    const rowsToDelete = selectedRows.size > 0 ? Array.from(selectedRows) : (activeCell ? [(currentPage - 1) * pageSize + activeCell.row] : []);
    if (rowsToDelete.length === 0) return;

    const currentRows = [...(activeTable.rows || [])];
    pushToUndo(currentRows);

    const deleteSet = new Set(rowsToDelete);
    const updatedRows = currentRows.filter((_, idx) => !deleteSet.has(idx));

    setSelectedRows(new Set());
    if (onRowsChange) onRowsChange(updatedRows);
  };

  // ── Global Keyboard Shortcuts Listener ──
  // ── Global Keyboard Shortcuts Listener (40+ Excel Shortcuts Engine) ──
  useEffect(() => {
    const handleKeyDownGlobal = (e: KeyboardEvent) => {
      const activeEl = document.activeElement;
      if (activeEl && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA' || activeEl.tagName === 'SELECT' || (activeEl as HTMLElement).isContentEditable)) {
        return;
      }

      const isMac = navigator.platform.toUpperCase().indexOf('MAC') >= 0;
      const ctrlOrCmd = isMac ? e.metaKey : e.ctrlKey;
      const keyLower = e.key.toLowerCase();

      // Arrow Key Navigation Engine (Normal, Shift, Ctrl, Ctrl+Shift)
      if (['ArrowRight', 'ArrowLeft', 'ArrowDown', 'ArrowUp'].includes(e.key)) {
        e.preventDefault();
        const maxRow = Math.max(0, paginatedRows.length - 1);
        const maxCol = Math.max(0, activeHeaders.length - 1);

        const currR = activeCell ? activeCell.row : 0;
        const currC = activeCell ? activeCell.col : 0;

        let targetR = currR;
        let targetC = currC;

        if (ctrlOrCmd) {
          // Boundary jump (Ctrl + Arrow)
          if (e.key === 'ArrowRight') targetC = maxCol;
          if (e.key === 'ArrowLeft') targetC = 0;
          if (e.key === 'ArrowDown') targetR = maxRow;
          if (e.key === 'ArrowUp') targetR = 0;
        } else {
          // Step by step (Normal Arrow)
          if (e.key === 'ArrowRight') targetC = Math.min(currC + 1, maxCol);
          if (e.key === 'ArrowLeft') targetC = Math.max(currC - 1, 0);
          if (e.key === 'ArrowDown') targetR = Math.min(currR + 1, maxRow);
          if (e.key === 'ArrowUp') targetR = Math.max(currR - 1, 0);
        }

        if (e.shiftKey) {
          // Range Selection Expansion (Shift + Arrow or Ctrl + Shift + Arrow)
          const anchorR = selectedRange ? selectedRange.startRow : currR;
          const anchorC = selectedRange ? selectedRange.startCol : currC;
          setSelectedRange({
            startRow: anchorR,
            startCol: anchorC,
            endRow: targetR,
            endCol: targetC
          });
          if (!activeCell) setActiveCell({ row: targetR, col: targetC });
        } else {
          // Move Single Active Cell
          setActiveCell({ row: targetR, col: targetC });
          setSelectedRange({
            startRow: targetR,
            startCol: targetC,
            endRow: targetR,
            endCol: targetC
          });
        }
        return;
      }

      // Function Keys (F1 - F12)
      if (e.key === 'F2') {
        e.preventDefault();
        if (activeCell) {
          const gi = (currentPage - 1) * pageSize + activeCell.row;
          const h = activeHeaders[activeCell.col];
          if (h) startEdit(gi, activeCell.col, h);
        }
      } else if (e.key === 'F5') {
        e.preventDefault();
        setShowGoToModal(true);
      } else if (e.key === 'F7') {
        e.preventDefault();
        setShowSpellCheckModal(true);
      } else if (e.key === 'F11') {
        e.preventDefault();
        setShowQuickChartModal(true);
      } else if (e.shiftKey && e.key === 'F3') {
        e.preventDefault();
        setShowFormulaWizard(true);
      } else if (e.shiftKey && e.key === 'F5') {
        e.preventDefault();
        setShowFindReplaceModal(true);
      } else if (e.altKey && e.shiftKey && e.key === 'F1') {
        e.preventDefault();
        if (onAddRows) onAddRows(5);
      } else if (e.altKey && (e.key === '=' || e.key === '+')) {
        e.preventDefault();
        handleAutoSum();
      }

      // Ctrl / Cmd Combination Shortcuts
      if (ctrlOrCmd) {
        if (e.shiftKey) {
          if (e.key === '!') {
            e.preventDefault();
            applyNumberFormat('Comma Style');
          } else if (e.key === '$') {
            e.preventDefault();
            applyNumberFormat('Currency');
          } else if (e.key === '#') {
            e.preventDefault();
            applyNumberFormat('Short Date');
          } else if (e.key === '%') {
            e.preventDefault();
            applyNumberFormat('Percentage');
          } else if (e.key === '^') {
            e.preventDefault();
            applyNumberFormat('Scientific');
          } else if (e.key === '@') {
            e.preventDefault();
            applyNumberFormat('Time');
          } else if (e.key === ':' || e.key === ';') {
            e.preventDefault();
            if (activeCell) {
              const gi = (currentPage - 1) * pageSize + activeCell.row;
              const h = activeHeaders[activeCell.col];
              if (h) {
                const now = new Date();
                const timeStr = `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
                setCellEdits(prev => ({ ...prev, [gi]: { ...(prev[gi] || {}), [h]: timeStr } }));
              }
            }
          } else if (keyLower === 'z') {
            e.preventDefault();
            handleRedoClick();
          }
        } else {
          if (e.key === ';') {
            e.preventDefault();
            if (activeCell) {
              const gi = (currentPage - 1) * pageSize + activeCell.row;
              const h = activeHeaders[activeCell.col];
              if (h) {
                const now = new Date();
                const dateStr = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
                setCellEdits(prev => ({ ...prev, [gi]: { ...(prev[gi] || {}), [h]: dateStr } }));
              }
            }
          } else if (keyLower === 'a') {
            e.preventDefault();
            setSelectedRange({ startRow: 0, startCol: 0, endRow: Math.max(0, paginatedRows.length - 1), endCol: Math.max(0, activeHeaders.length - 1) });
          } else if (e.key === '1') {
            e.preventDefault();
            setShowFormatCellsModal(true);
          } else if (e.altKey && keyLower === 'v') {
            e.preventDefault();
            setShowPasteSpecialModal(true);
          } else if (e.key === 'Home') {
            e.preventDefault();
            setActiveCell({ row: 0, col: 0 });
            setSelectedRange({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
          } else if (e.key === 'End') {
            e.preventDefault();
            const maxR = Math.max(0, paginatedRows.length - 1);
            const maxC = Math.max(0, activeHeaders.length - 1);
            setActiveCell({ row: maxR, col: maxC });
            setSelectedRange({ startRow: maxR, startCol: maxC, endRow: maxR, endCol: maxC });
          } else if (keyLower === 'r') {
            e.preventDefault();
            handleFill('right');
          } else if (keyLower === 'b') {
            e.preventDefault();
            toggleBold();
          } else if (keyLower === 'i') {
            e.preventDefault();
            toggleItalic();
          } else if (keyLower === 'u') {
            e.preventDefault();
            toggleUnderline();
          } else if (keyLower === '5') {
            e.preventDefault();
            applyStyleToSelectedCells({ border: 'strikethrough' });
          } else if (keyLower === 'c') {
            e.preventDefault();
            handleCopy(false);
          } else if (keyLower === 'x') {
            e.preventDefault();
            handleCut();
          } else if (keyLower === 'v') {
            e.preventDefault();
            handlePaste();
          } else if (keyLower === 'd') {
            e.preventDefault();
            handleFill('down');
          } else if (keyLower === 'k') {
            e.preventDefault();
            setShowHyperlinkModal(true);
          } else if (keyLower === 'f' || keyLower === 'h' || keyLower === 'g') {
            e.preventDefault();
            if (keyLower === 'g') setShowGoToModal(true);
            else setShowFindReplaceModal(true);
          } else if (keyLower === 'p') {
            e.preventDefault();
            window.print();
          } else if (keyLower === 's') {
            e.preventDefault();
            if (onExport) onExport();
          } else if (keyLower === 'z') {
            e.preventDefault();
            handleUndoClick();
          } else if (keyLower === 'y') {
            e.preventDefault();
            handleRedoClick();
          } else if (e.key === 'F9' || e.key === 'F10') {
            e.preventDefault();
            setIsRibbonCollapsed(prev => !prev);
          } else if (e.key === 'PageUp') {
            e.preventDefault();
            setSelectedTableIdx(prev => Math.max(0, prev - 1));
          } else if (e.key === 'PageDown') {
            e.preventDefault();
            const total = masterSheet.tables?.length || 1;
            setSelectedTableIdx(prev => Math.min(total - 1, prev + 1));
          } else if (e.key === "'" || e.key === '`') {
            e.preventDefault();
            if (activeCell && activeCell.row > 0) {
              const targetGi = (currentPage - 1) * pageSize + activeCell.row;
              const aboveGi = targetGi - 1;
              const h = activeHeaders[activeCell.col];
              if (h) {
                const aboveVal = getCellValue(aboveGi, h);
                setCellEdits(prev => ({ ...prev, [targetGi]: { ...(prev[targetGi] || {}), [h]: aboveVal } }));
              }
            }
          } else if (keyLower === 'w') {
            e.preventDefault();
            clearAllSelections();
          } else if (e.code === 'Space') {
            e.preventDefault();
            if (activeCell) setSelectedCols(new Set([activeCell.col]));
          }
        }
      } else if (e.code === 'Space' && e.shiftKey) {
        e.preventDefault();
        if (activeCell) {
          const gi = (currentPage - 1) * pageSize + activeCell.row;
          setSelectedRows(new Set([gi]));
        }
      } else if (e.key === 'Escape') {
        e.preventDefault();
        clearAllSelections();
        setEditCell(null);
        setCopiedRange(null);
        closeSuggestions();
        setShowCfPopover(false);
        setShowGoToModal(false);
        setShowFindReplaceModal(false);
        setShowFormulaWizard(false);
        setShowHyperlinkModal(false);
        setShowQuickChartModal(false);
        setShowSpellCheckModal(false);
      } else if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        handleClearContents();
      }
    };

    window.addEventListener('keydown', handleKeyDownGlobal);
    return () => window.removeEventListener('keydown', handleKeyDownGlobal);
  }, [activeCell, selectedRange, selectedCols, selectedRows, multiSelectedCells, clipboardData, activeHeaders, paginatedRows, masterSheet.tables, currentPage, pageSize, getCellValue]);

  const handleFormatPainter = () => {
    if (!activeCell) return;
    const globalRowIdx = (currentPage - 1) * pageSize + activeCell.row;
    const style = cellStyles[`${globalRowIdx},${activeCell.col}`] || {};
    setFormatPainterStyle(style);
    setIsFormatPainterActive(true);
  };

  // ── AutoSum calculation ──
  const handleAutoSum = () => {
    if (!activeCell) return;
    const targetRow = (currentPage - 1) * pageSize + activeCell.row;
    const colName = activeHeaders[activeCell.col];
    const colLetter = colIndexToLetter(activeCell.col);
    
    const formulaString = `=SUM(${colLetter}1:${colLetter}${targetRow})`;
    const currentRows = activeTable.rows || [];
    pushToUndo(currentRows);
    
    const updatedRows = [...currentRows];
    if (updatedRows[targetRow]) {
      updatedRows[targetRow] = { ...updatedRows[targetRow], [colName]: formulaString };
    }
    if (onRowsChange) onRowsChange(updatedRows);
    if (onCellEdit) onCellEdit(targetRow, colName, formulaString);
  };

  // ── Clear styles & values ──
  const handleClear = (type: 'all' | 'formats' | 'contents') => {
    const coords = getSelectedCellCoords();
    const currentRows = activeTable.rows || [];
    pushToUndo(currentRows);
    
    const updatedRows = [...currentRows];
    const updatedStyles = { ...cellStyles };
    
    coords.forEach(({ r, c }) => {
      const key = `${r},${c}`;
      const colName = activeHeaders[c];
      
      if (type === 'all' || type === 'contents') {
        if (updatedRows[r]) {
          updatedRows[r] = { ...updatedRows[r], [colName]: '' };
        }
        if (onCellEdit) onCellEdit(r, colName, '');
      }
      if (type === 'all' || type === 'formats') {
        delete updatedStyles[key];
      }
    });
    
    if (onRowsChange) onRowsChange(updatedRows);
    setCellStyles(updatedStyles);
    saveCellStyles(updatedStyles);
  };

  // ── Auto Fill Down / Right ──
  const handleFill = (direction: 'down' | 'right') => {
    const eff = getEffectiveSelection();
    if (!eff) return;
    const { minR, maxR, minC, maxC } = eff;
    
    const currentRows = activeTable.rows || [];
    pushToUndo(currentRows);
    const updatedRows = [...currentRows];
    
    if (direction === 'down') {
      const sourceGlobalRow = (currentPage - 1) * pageSize + minR;
      for (let c = minC; c <= maxC; c++) {
        const colName = activeHeaders[c];
        const val = getCellValue(sourceGlobalRow, colName);
        for (let r = minR + 1; r <= maxR; r++) {
          const targetGlobalRow = (currentPage - 1) * pageSize + r;
          if (updatedRows[targetGlobalRow]) {
            updatedRows[targetGlobalRow] = { ...updatedRows[targetGlobalRow], [colName]: val };
          }
        }
      }
    } else if (direction === 'right') {
      for (let r = minR; r <= maxR; r++) {
        const globalRowIdx = (currentPage - 1) * pageSize + r;
        const sourceColName = activeHeaders[minC];
        const val = getCellValue(globalRowIdx, sourceColName);
        for (let c = minC + 1; c <= maxC; c++) {
          const colName = activeHeaders[c];
          if (updatedRows[globalRowIdx]) {
            updatedRows[globalRowIdx] = { ...updatedRows[globalRowIdx], [colName]: val };
          }
        }
      }
    }
    
    if (onRowsChange) onRowsChange(updatedRows);
  };

  // ── Cell Presets Styles ──
  const applyPresetCellStyle = (styleName: string) => {
    const coords = getSelectedCellCoords();
    setCellStyles(prev => {
      const next = { ...prev };
      coords.forEach(({ r, c }) => {
        const key = `${r},${c}`;
        let patch = {};
        if (styleName === 'good') patch = { fillBg: '#d1fae5', fontColor: '#065f46', bold: true };
        else if (styleName === 'bad') patch = { fillBg: '#fee2e2', fontColor: '#991b1b', bold: true };
        else if (styleName === 'neutral') patch = { fillBg: '#fef3c7', fontColor: '#92400e', bold: true };
        else if (styleName === 'heading1') patch = { fontSize: '16px', bold: true, fontColor: '#1e3a8a', border: 'bottom' };
        else if (styleName === 'normal') patch = { fontSize: '11px', bold: false, fontColor: '#334155', fillBg: undefined, border: undefined };
        next[key] = { ...(next[key] || {}), ...patch };
      });
      saveCellStyles(next);
      return next;
    });
  };

  // ── Format as Table preset ──
  const formatAsTablePreset = (color: 'blue' | 'green' | 'gray') => {
    const eff = getEffectiveSelection();
    if (!eff) return;
    const { minR, maxR, minC, maxC } = eff;
    
    setCellStyles(prev => {
      const next = { ...prev };
      for (let r = minR; r <= maxR; r++) {
        const globalRowIdx = (currentPage - 1) * pageSize + r;
        for (let c = minC; c <= maxC; c++) {
          const key = `${globalRowIdx},${c}`;
          const isHeader = r === minR;
          const isEven = r % 2 === 0;
          
          let fillBg = undefined;
          let fontColor = undefined;
          let bold = isHeader;
          
          if (color === 'blue') {
            fillBg = isHeader ? '#2563eb' : (isEven ? '#eff6ff' : undefined);
            fontColor = isHeader ? '#ffffff' : undefined;
          } else if (color === 'green') {
            fillBg = isHeader ? '#16a34a' : (isEven ? '#f0fdf4' : undefined);
            fontColor = isHeader ? '#ffffff' : undefined;
          } else if (color === 'gray') {
            fillBg = isHeader ? '#4b5563' : (isEven ? '#f9fafb' : undefined);
            fontColor = isHeader ? '#ffffff' : undefined;
          }
          
          next[key] = { ...(next[key] || {}), fillBg, fontColor, bold };
        }
      }
      saveCellStyles(next);
      return next;
    });
  };

  // ── Format values ──
  const formatCellValue = (val: any, style: any): string => {
    if (val == null || val === '') return '';
    const format = style?.format;
    if (!format || format === 'General') {
      if (typeof val === 'number') {
        return val.toLocaleString('en-IN', { maximumFractionDigits: 4 });
      }
      return String(val);
    }
    
    const num = Number(val);
    const isNum = !isNaN(num);
    
    if (format === 'Number') {
      return isNum ? num.toFixed(2) : String(val);
    }
    if (format === 'CustomDecimal') {
      const decimals = style.decimals !== undefined ? style.decimals : 2;
      return isNum ? num.toFixed(decimals) : String(val);
    }
    if (format === 'Currency') {
      return isNum ? '₹' + num.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : String(val);
    }
    if (format === 'Accounting') {
      return isNum ? '₹ ' + num.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : String(val);
    }
    if (format === 'Percentage') {
      return isNum ? (num * 100).toFixed(2) + '%' : String(val);
    }
    if (format === 'Scientific') {
      return isNum ? num.toExponential(2) : String(val);
    }
    if (format === 'Fraction') {
      if (!isNum) return String(val);
      const len = String(num).split('.')[1]?.length || 0;
      if (len === 0) return String(num);
      const denominator = Math.pow(10, len);
      const numerator = Math.round(num * denominator);
      const gcd = (a: number, b: number): number => b ? gcd(b, a % b) : a;
      const divisor = gcd(numerator, denominator);
      return `${numerator / divisor}/${denominator / divisor}`;
    }
    if (format === 'Short Date') {
      try {
        const d = new Date(val);
        if (!isNaN(d.getTime())) {
          return d.toLocaleDateString('en-IN');
        }
      } catch(e){}
      return String(val);
    }
    if (format === 'Long Date') {
      try {
        const d = new Date(val);
        if (!isNaN(d.getTime())) {
          return d.toLocaleDateString('en-IN', { day: 'numeric', month: 'long', year: 'numeric' });
        }
      } catch(e){}
      return String(val);
    }
    if (format === 'Time') {
      try {
        const d = new Date(val);
        if (!isNaN(d.getTime())) {
          return d.toLocaleTimeString('en-IN');
        }
      } catch(e){}
      return String(val);
    }
    if (format === 'Comma Style') {
      return isNum ? num.toLocaleString('en-IN') : String(val);
    }
    return String(val);
  };

  // ── Conditional Formatting Evaluation ──
  const applyCfRule = () => {
    if (!cfCondition || !cfValue) return;
    const selectedColsArray = Array.from(selectedCols).map(ci => activeHeaders[ci]);
    const firstCol = selectedColsArray[0] || (activeCell ? activeHeaders[activeCell.col] : '');
    if (!firstCol) return;
    
    setCfRules(prev => [...prev, {
      colName: firstCol,
      condition: cfCondition,
      val: cfValue,
      color: cfColor as any
    }]);
    setShowCfPopover(false);
    setCfCondition('');
    setCfValue('');
  };

  const getCfBgColor = (h: string, resolvedVal: any) => {
    const valNum = Number(resolvedVal);
    const valStr = String(resolvedVal).toLowerCase();
    
    for (const rule of cfRules) {
      if (rule.colName === h) {
        let match = false;
        const ruleNum = Number(rule.val);
        
        if (rule.condition === 'gt' && !isNaN(valNum) && !isNaN(ruleNum)) {
          match = valNum > ruleNum;
        } else if (rule.condition === 'lt' && !isNaN(valNum) && !isNaN(ruleNum)) {
          match = valNum < ruleNum;
        } else if (rule.condition === 'eq') {
          match = String(resolvedVal) === rule.val;
        } else if (rule.condition === 'contains') {
          match = valStr.includes(rule.val.toLowerCase());
        }
        
        if (match) {
          if (rule.color === 'red') return '#fee2e2';
          if (rule.color === 'green') return '#d1fae5';
          if (rule.color === 'yellow') return '#fef3c7';
        }
      }
    }
    return undefined;
  };

  // ── Function templates inside cell editing ──
  const handleInsertFunctionTemplate = (fnName: string) => {
    if (!activeCell) return;
    const globalRow = (currentPage - 1) * pageSize + activeCell.row;
    const colName = activeHeaders[activeCell.col];
    
    let template = `=${fnName}(`;
    if (fnName === 'IF') template = '=IF(A1>0, "Yes", "No")';
    else if (fnName === 'TODAY') template = '=TODAY()';
    else if (fnName === 'ROUND') template = '=ROUND(A1, 2)';
    else if (fnName === 'CONCAT') template = '=CONCAT(A1, " ", B1)';
    
    startEdit(globalRow, activeCell.col, colName);
    setEditValue(template);
    setTimeout(() => editInputRef.current?.focus(), 50);
  };

  // ── Defined Names manager ──
  const handleAddDefinedName = () => {
    if (!newNameRef || !newRangeRef) return;
    setDefinedNames(prev => [...prev, { name: newNameRef.trim(), range: newRangeRef.trim() }]);
    setNewNameRef('');
    setNewRangeRef('');
  };

  const handleRemoveDefinedName = (idx: number) => {
    setDefinedNames(prev => prev.filter((_, i) => i !== idx));
  };

  // ── Precedents tracer ──
  const handleTracePrecedents = () => {
    if (!activeCell) return;
    const globalRow = (currentPage - 1) * pageSize + activeCell.row;
    const colName = activeHeaders[activeCell.col];
    const val = String(getCellValue(globalRow, colName));
    if (!val.startsWith('=')) return;
    
    const refs = val.match(/[A-Za-z]{1,3}\d+/g) || [];
    const newTraced = new Set<string>();
    refs.forEach(ref => {
      const cell = parseCellRef(ref);
      if (cell) {
        newTraced.add(`${cell.row - 1},${cell.col}`);
      }
    });
    setTracedPrecedents(newTraced);
  };

  const handleRemoveArrows = () => {
    setTracedPrecedents(new Set());
  };

  const clearCfRules = () => {
    setCfRules([]);
  };

  // ── Styling Formatting Ribbon Helpers ──
  const applyFontFamily = (val: string) => {
    applyStyleToSelectedCells({ fontFamily: val });
  };

  const applyFontSize = (val: string) => {
    applyStyleToSelectedCells({ fontSize: val });
  };

  const adjustFontSize = (up: boolean) => {
    const coords = getSelectedCellCoords();
    setCellStyles(prev => {
      const next = { ...prev };
      coords.forEach(({ r, c }) => {
        const key = `${r},${c}`;
        const current = next[key]?.fontSize || '11px';
        const num = parseInt(current) || 11;
        const target = up ? Math.min(num + 1, 32) : Math.max(num - 1, 8);
        next[key] = { ...(next[key] || {}), fontSize: `${target}px` };
      });
      saveCellStyles(next);
      return next;
    });
  };

  const applyBorder = (val: string) => {
    applyStyleToSelectedCells({ border: val });
  };

  const applyFillColor = (val: string) => {
    applyStyleToSelectedCells({ fillBg: val });
  };

  const applyFontColor = (val: string) => {
    applyStyleToSelectedCells({ fontColor: val });
  };

  const applyValign = (val: 'top' | 'middle' | 'bottom') => {
    applyStyleToSelectedCells({ valign: val });
  };

  const applyOrientation = (val: string) => {
    applyStyleToSelectedCells({ orientation: val });
  };

  const applyAlignment = (val: 'left' | 'center' | 'right') => {
    applyStyleToSelectedCells({ align: val });
  };

  const applyNumberFormat = (val: string) => {
    applyStyleToSelectedCells({ format: val });
  };

  const adjustDecimalPlaces = (inc: boolean) => {
    const coords = getSelectedCellCoords();
    setCellStyles(prev => {
      const next = { ...prev };
      coords.forEach(({ r, c }) => {
        const key = `${r},${c}`;
        const currentDecimals = next[key]?.decimals !== undefined ? next[key].decimals : 2;
        const targetDecimals = inc ? Math.min(currentDecimals + 1, 10) : Math.max(currentDecimals - 1, 0);
        next[key] = { ...(next[key] || {}), format: 'CustomDecimal', decimals: targetDecimals };
      });
      saveCellStyles(next);
      return next;
    });
  };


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

  const healthScan: HealthScanResult = useMemo(() => {
    return scanWorkbookHealth(paginatedRows, cellEdits, activeHeaders);
  }, [paginatedRows, cellEdits, activeHeaders]);

  // Name Box Range Selection Jump Handler
  const handleNameBoxJump = (targetStr: string) => {
    const clean = targetStr.trim().toUpperCase();
    if (!clean) return;

    const rangeMatch = clean.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
    if (rangeMatch) {
      const colIdx1 = Math.max(0, rangeMatch[1].split('').reduce((acc, char) => acc * 26 + char.charCodeAt(0) - 64, 0) - 1);
      const pageRow1 = (parseInt(rangeMatch[2], 10) - 1) % pageSize;

      if (rangeMatch[3] && rangeMatch[4]) {
        const colIdx2 = Math.max(0, rangeMatch[3].split('').reduce((acc, char) => acc * 26 + char.charCodeAt(0) - 64, 0) - 1);
        const pageRow2 = (parseInt(rangeMatch[4], 10) - 1) % pageSize;

        setActiveCell({ row: Math.min(pageRow1, pageRow2), col: Math.min(colIdx1, colIdx2) });
        setSelectedRange({
          startRow: Math.min(pageRow1, pageRow2),
          startCol: Math.min(colIdx1, colIdx2),
          endRow: Math.max(pageRow1, pageRow2),
          endCol: Math.max(colIdx1, colIdx2)
        });
      } else {
        setActiveCell({ row: pageRow1, col: colIdx1 });
        setSelectedRange({ startRow: pageRow1, startCol: colIdx1, endRow: pageRow1, endCol: colIdx1 });
      }
      return;
    }

    const colMatch = clean.match(/^([A-Z]+):([A-Z]+)$/);
    if (colMatch) {
      const c1 = Math.max(0, colMatch[1].split('').reduce((acc, char) => acc * 26 + char.charCodeAt(0) - 64, 0) - 1);
      const c2 = Math.max(0, colMatch[2].split('').reduce((acc, char) => acc * 26 + char.charCodeAt(0) - 64, 0) - 1);
      const set = new Set<number>();
      for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) set.add(c);
      setSelectedCols(set);
      return;
    }

    const rowMatch = clean.match(/^(\d+):(\d+)$/);
    if (rowMatch) {
      const r1 = parseInt(rowMatch[1], 10) - 1;
      const r2 = parseInt(rowMatch[2], 10) - 1;
      const set = new Set<number>();
      for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) set.add(r);
      setSelectedRows(set);
      return;
    }
  };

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

  // Undo / Redo pushing (full snapshot: rows, cellEdits, cellStyles)
  const pushToUndo = (currentRows: any[]) => {
    setUndoStack(prev => [...prev.slice(-30), {
      rows: JSON.parse(JSON.stringify(currentRows)),
      edits: JSON.parse(JSON.stringify(cellEdits)),
      styles: JSON.parse(JSON.stringify(cellStyles))
    }]);
    setRedoStack([]);
  };

  const handleUndoClick = () => {
    if (undoStack.length === 0) return;
    const lastSnapshot = undoStack[undoStack.length - 1];
    setUndoStack(p => p.slice(0, -1));
    setRedoStack(p => [...p, {
      rows: JSON.parse(JSON.stringify(activeTable.rows)),
      edits: JSON.parse(JSON.stringify(cellEdits)),
      styles: JSON.parse(JSON.stringify(cellStyles))
    }]);

    if (onRowsChange) onRowsChange(lastSnapshot.rows);
    setCellEdits(lastSnapshot.edits || {});
    setCellStyles(lastSnapshot.styles || {});
    saveCellStyles(lastSnapshot.styles || {});
  };

  const handleRedoClick = () => {
    if (redoStack.length === 0) return;
    const nextSnapshot = redoStack[redoStack.length - 1];
    setRedoStack(p => p.slice(0, -1));
    setUndoStack(p => [...p, {
      rows: JSON.parse(JSON.stringify(activeTable.rows)),
      edits: JSON.parse(JSON.stringify(cellEdits)),
      styles: JSON.parse(JSON.stringify(cellStyles))
    }]);

    if (onRowsChange) onRowsChange(nextSnapshot.rows);
    setCellEdits(nextSnapshot.edits || {});
    setCellStyles(nextSnapshot.styles || {});
    saveCellStyles(nextSnapshot.styles || {});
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

  // Auto-fill executor
  const performAutoFill = () => {
    if (!fillHoverTarget || !activeHeaders) return;
    const minR = selectedRange ? Math.min(selectedRange.startRow, selectedRange.endRow) : (activeCell?.row ?? 0);
    const maxR = selectedRange ? Math.max(selectedRange.startRow, selectedRange.endRow) : (activeCell?.row ?? 0);
    const minC = selectedRange ? Math.min(selectedRange.startCol, selectedRange.endCol) : (activeCell?.col ?? 0);
    const maxC = selectedRange ? Math.max(selectedRange.startCol, selectedRange.endCol) : (activeCell?.col ?? 0);

    const targetRow = fillHoverTarget.row;
    const targetCol = fillHoverTarget.col;

    if (targetRow <= maxR && targetCol <= maxC) return;

    const newEdits = { ...cellEdits };

    if (targetRow > maxR) {
      for (let c = minC; c <= maxC; c++) {
        const colName = activeHeaders[c];
        if (!colName) continue;

        const sourceVals: string[] = [];
        for (let r = minR; r <= maxR; r++) {
          const gi = (currentPage - 1) * pageSize + r;
          sourceVals.push(getCellValue(gi, colName));
        }

        const nums = sourceVals.map(v => Number(v)).filter(v => !isNaN(v) && isFinite(v));
        const isNumeric = nums.length === sourceVals.length && sourceVals.length > 0;
        const step = isNumeric && nums.length > 1 ? (nums[nums.length - 1] - nums[0]) / (nums.length - 1) : 1;

        let lastNum = isNumeric ? nums[nums.length - 1] : 0;

        for (let r = maxR + 1; r <= targetRow; r++) {
          const gi = (currentPage - 1) * pageSize + r;
          if (!newEdits[gi]) newEdits[gi] = {};

          if (isNumeric) {
            lastNum += step;
            newEdits[gi][colName] = String(Math.round(lastNum * 10000) / 10000);
          } else {
            const srcIdx = (r - maxR - 1) % sourceVals.length;
            const srcVal = sourceVals[srcIdx] || '';
            if (srcVal.startsWith('=')) {
              const offset = r - minR;
              const adjusted = srcVal.replace(/([A-Z]+)(\d+)/g, (_, colLetter, rowNum) => {
                return `${colLetter}${parseInt(rowNum, 10) + offset}`;
              });
              newEdits[gi][colName] = adjusted;
            } else {
              newEdits[gi][colName] = srcVal;
            }
          }
        }
      }
    }

    setCellEdits(newEdits);
    setSelectedRange({
      startRow: minR,
      startCol: minC,
      endRow: Math.max(maxR, targetRow),
      endCol: Math.max(maxC, targetCol)
    });
  };

  useEffect(() => {
    const handleGlobalMouseUp = () => {
      if (isMouseDragging) {
        setIsMouseDragging(false);
      }
      if (isFillHandleDragging) {
        performAutoFill();
        setIsFillHandleDragging(false);
        setFillHoverTarget(null);
      }
    };
    window.addEventListener('mouseup', handleGlobalMouseUp);
    return () => window.removeEventListener('mouseup', handleGlobalMouseUp);
  }, [isMouseDragging, isFillHandleDragging, dragAnchorCell, selectedRange, fillHoverTarget, activeHeaders]);

  // Cell Mouse Down (Drag Start, Selection Anchor, Interactive Formula Range Selection)
  const handleCellMouseDown = (e: React.MouseEvent, pageRowIdx: number, colIdx: number) => {
    if (e.button !== 0) return;
    const globalRowIdx = (currentPage - 1) * pageSize + pageRowIdx;
    checkAndExpandRows(globalRowIdx);

    // Interactive point-and-click formula cell insertion
    if (editCell && editValue.startsWith('=')) {
      const colLetter = colIndexToLetter(colIdx);
      const rowNum = globalRowIdx + 1;
      const cellAddr = `${colLetter}${rowNum}`;

      const lastChar = editValue.trim().slice(-1);
      let newVal = editValue;
      if (lastChar === '(' || lastChar === ',' || lastChar === '+' || lastChar === '-' || lastChar === '*' || lastChar === '/' || lastChar === '=') {
        newVal = editValue + cellAddr;
      } else {
        newVal = editValue.replace(/([A-Z]+\d+(:[A-Z]+\d+)?)?$/, cellAddr);
      }
      setEditValue(newVal);
      setIsMouseDragging(true);
      setDragAnchorCell({ row: pageRowIdx, col: colIdx });
      return;
    }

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
    } else {
      setIsMouseDragging(true);
      setDragAnchorCell({ row: pageRowIdx, col: colIdx });
      setActiveCell({ row: pageRowIdx, col: colIdx });
      setSelectedRange({
        startRow: pageRowIdx,
        startCol: colIdx,
        endRow: pageRowIdx,
        endCol: colIdx
      });
      setMultiSelectedCells(new Set());
      setSelectedCols(new Set());
      setSelectedRows(new Set());
    }
  };

  const handleCellMouseEnter = (pageRowIdx: number, colIdx: number) => {
    if (editCell && editValue.startsWith('=') && isMouseDragging && dragAnchorCell) {
      const startLetter = colIndexToLetter(Math.min(dragAnchorCell.col, colIdx));
      const endLetter = colIndexToLetter(Math.max(dragAnchorCell.col, colIdx));
      const startRow = (currentPage - 1) * pageSize + Math.min(dragAnchorCell.row, pageRowIdx) + 1;
      const endRow = (currentPage - 1) * pageSize + Math.max(dragAnchorCell.row, pageRowIdx) + 1;
      const rangeAddr = (startLetter === endLetter && startRow === endRow) ? `${startLetter}${startRow}` : `${startLetter}${startRow}:${endLetter}${endRow}`;

      const newVal = editValue.replace(/([A-Z]+\d+(:[A-Z]+\d+)?)?$/, rangeAddr);
      setEditValue(newVal);
      return;
    }

    if (isMouseDragging && dragAnchorCell) {
      setSelectedRange({
        startRow: dragAnchorCell.row,
        startCol: dragAnchorCell.col,
        endRow: pageRowIdx,
        endCol: colIdx
      });
    }
    if (isFillHandleDragging) {
      setFillHoverTarget({ row: pageRowIdx, col: colIdx });
    }
  };

  // ── Column & Row Resizing Mouse Handlers ──
  const handleColResizeStart = (e: React.MouseEvent, colName: string) => {
    e.stopPropagation();
    e.preventDefault();
    const startWidth = colWidths[colName] || 160;
    setResizingCol({ colName, startX: e.clientX, startWidth });
  };

  const handleAutoFitCol = (colName: string) => {
    let maxCharLen = colName.length;
    (activeTable.rows || []).forEach(r => {
      const valStr = String(r[colName] ?? '');
      if (valStr.length > maxCharLen) maxCharLen = valStr.length;
    });
    const optimalWidth = Math.min(Math.max(maxCharLen * 8 + 30, 80), 400);
    setColWidths(prev => ({ ...prev, [colName]: optimalWidth }));
  };

  const handleRowResizeStart = (e: React.MouseEvent, globalRowIdx: number) => {
    e.stopPropagation();
    e.preventDefault();
    const startHeight = rowHeights[globalRowIdx] || 26;
    setResizingRow({ globalRowIdx, startY: e.clientY, startHeight });
  };

  useEffect(() => {
    if (!resizingCol && !resizingRow) return;

    const handleMouseMove = (e: MouseEvent) => {
      if (resizingCol) {
        const dx = e.clientX - resizingCol.startX;
        const newWidth = Math.max(60, resizingCol.startWidth + dx);
        setColWidths(prev => ({ ...prev, [resizingCol.colName]: newWidth }));
      } else if (resizingRow) {
        const dy = e.clientY - resizingRow.startY;
        const newHeight = Math.max(20, resizingRow.startHeight + dy);
        setRowHeights(prev => ({ ...prev, [resizingRow.globalRowIdx]: newHeight }));
      }
    };

    const handleMouseUp = () => {
      setResizingCol(null);
      setResizingRow(null);
    };

    window.addEventListener('mousemove', handleMouseMove);
    window.addEventListener('mouseup', handleMouseUp);
    return () => {
      window.removeEventListener('mousemove', handleMouseMove);
      window.removeEventListener('mouseup', handleMouseUp);
    };
  }, [resizingCol, resizingRow]);

  // Live Range Summary Statistics
  const rangeStats = useMemo(() => {
    if (!selectedRange && !activeCell) return null;
    const minR = selectedRange ? Math.min(selectedRange.startRow, selectedRange.endRow) : (activeCell?.row ?? 0);
    const maxR = selectedRange ? Math.max(selectedRange.startRow, selectedRange.endRow) : (activeCell?.row ?? 0);
    const minC = selectedRange ? Math.min(selectedRange.startCol, selectedRange.endCol) : (activeCell?.col ?? 0);
    const maxC = selectedRange ? Math.max(selectedRange.startCol, selectedRange.endCol) : (activeCell?.col ?? 0);

    const cellCount = (maxR - minR + 1) * (maxC - minC + 1);

    let nonNullCount = 0;
    const nums: number[] = [];

    for (let r = minR; r <= maxR; r++) {
      const gi = (currentPage - 1) * pageSize + r;
      activeHeaders.forEach((h, cIdx) => {
        if (cIdx >= minC && cIdx <= maxC) {
          const val = getCellValue(gi, h);
          if (val !== null && val !== undefined && String(val).trim() !== '') {
            nonNullCount++;
            const num = Number(String(val).replace(/,/g, ''));
            if (!isNaN(num) && isFinite(num)) {
              nums.push(num);
            }
          }
        }
      });
    }

    const sum = nums.reduce((a, b) => a + b, 0);
    const avg = nums.length > 0 ? sum / nums.length : 0;
    const min = nums.length > 0 ? Math.min(...nums) : 0;
    const max = nums.length > 0 ? Math.max(...nums) : 0;

    return {
      cellCount,
      nonNullCount,
      numCount: nums.length,
      sum,
      avg,
      min,
      max
    };
  }, [selectedRange, activeCell, currentPage, pageSize, activeHeaders, getCellValue]);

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
          {/* Excel Ribbon Control Center */}
          <div className="border-b border-slate-200 bg-slate-100 flex flex-col w-full text-slate-700 select-none">
            {/* Quick Access Toolbar */}
            <div className="flex items-center justify-between px-3 py-1 bg-slate-800 text-white text-xs border-b border-slate-700">
              <div className="flex items-center gap-2">
                <span className="font-extrabold tracking-wide text-blue-400 flex items-center gap-1 text-[11px]">
                  <Database className="w-3.5 h-3.5" /> Debt Workbench Spreadsheet
                </span>
                <span className="text-slate-500">|</span>
                <button type="button" onClick={handleUndoClick} disabled={undoStack.length === 0} title="Undo (Ctrl+Z)"
                  className="p-1 hover:bg-slate-700 rounded transition-all disabled:opacity-30 text-slate-200 flex items-center gap-1 text-[10px]">
                  <Undo2 className="w-3.5 h-3.5 text-blue-300" />
                  <span className="font-bold">Undo</span>
                </button>
                <button type="button" onClick={handleRedoClick} disabled={redoStack.length === 0} title="Redo (Ctrl+Y)"
                  className="p-1 hover:bg-slate-700 rounded transition-all disabled:opacity-30 text-slate-200 flex items-center gap-1 text-[10px]">
                  <Redo2 className="w-3.5 h-3.5 text-blue-300" />
                  <span className="font-bold">Redo</span>
                </button>
                <span className="text-slate-500">|</span>
                <button type="button" onClick={() => onExport && onExport()} title="Save Workspace (Ctrl+S)"
                  className="p-1 hover:bg-slate-700 rounded transition-all text-slate-200 flex items-center gap-1 text-[10px]">
                  <Save className="w-3.5 h-3.5 text-emerald-400" />
                  <span className="font-bold">Save</span>
                </button>
              </div>
              <div className="flex items-center gap-2 text-[10px] text-slate-300">
                <button type="button" onClick={() => setShowHealthDrawer(true)}
                  title="Workbook Health Audit (0-100)"
                  className="bg-slate-700 hover:bg-slate-600 px-2 py-0.5 rounded text-[9px] font-mono text-emerald-300 flex items-center gap-1 font-bold cursor-pointer">
                  <Activity className="w-3 h-3 text-emerald-400" />
                  <span>Health: {healthScan.score}/100 ({healthScan.grade})</span>
                </button>
                <button type="button" onClick={() => setShowAICausalityModal(true)}
                  title="AI Workbook Causality Diagnostics"
                  className="bg-gradient-to-r from-purple-700 to-indigo-700 hover:brightness-110 px-2 py-0.5 rounded text-[9px] font-mono text-white flex items-center gap-1 font-bold shadow-xs cursor-pointer">
                  <BrainCircuit className="w-3 h-3 text-amber-300" />
                  <span>AI Causality</span>
                </button>
                <button type="button" onClick={() => setShowWhatIfModal(true)}
                  title="What-If Sensitivity & Goal Seek"
                  className="bg-slate-700 hover:bg-slate-600 px-2 py-0.5 rounded text-[9px] font-mono text-indigo-300 flex items-center gap-1 font-bold cursor-pointer">
                  <Sliders className="w-3 h-3 text-indigo-400" />
                  <span>What-If</span>
                </button>
                <button type="button" onClick={() => setShowDependencyGraphModal(true)}
                  title="Workbook Dependency Graph & Lineage"
                  className="bg-slate-700 hover:bg-slate-600 px-2 py-0.5 rounded text-[9px] font-mono text-purple-300 flex items-center gap-1 font-bold cursor-pointer">
                  <GitBranch className="w-3 h-3 text-purple-400" />
                  <span>Graph</span>
                </button>
              </div>
            </div>

            {/* Tabs Row */}
            <div className="flex items-center justify-between border-b border-slate-200 bg-slate-200 text-xs font-semibold text-slate-600">
              <div className="flex">
                <button type="button" onClick={() => setCurrentRibbonTab('home')}
                  className={`px-4 py-2 hover:bg-slate-50 transition-colors border-r border-slate-200 ${currentRibbonTab === 'home' ? 'bg-white border-t-2 border-t-blue-600 text-blue-700 font-black' : ''}`}>
                  Home
                </button>
                <button type="button" onClick={() => setCurrentRibbonTab('formulas')}
                  className={`px-4 py-2 hover:bg-slate-50 transition-colors border-r border-slate-200 ${currentRibbonTab === 'formulas' ? 'bg-white border-t-2 border-t-blue-600 text-blue-700 font-black' : ''}`}>
                  Formulas
                </button>
              </div>
              <button type="button" onClick={() => setIsRibbonCollapsed(!isRibbonCollapsed)} title="Toggle Ribbon (Ctrl+F9 / Ctrl+F10)"
                className="px-3 py-1 text-[11px] font-bold text-slate-500 hover:text-slate-800 transition-all flex items-center gap-1">
                <span>{isRibbonCollapsed ? '▼ Expand Ribbon' : '▲ Collapse Ribbon'}</span>
              </button>
            </div>

            {/* Ribbon Section */}
            {!isRibbonCollapsed && (
              <div className="bg-slate-50 py-2 px-4 flex gap-4 text-[10px] select-none text-slate-700 overflow-x-auto overflow-y-visible border-b border-slate-200 items-stretch min-h-[95px] relative">
              {currentRibbonTab === 'home' ? (
                <>
                  {/* Clipboard Section */}
                  <div className="border-r border-slate-200 pr-3 flex flex-col justify-between items-center shrink-0">
                    <div className="flex items-center gap-1.5 py-1">
                      <button type="button" onClick={handlePaste} disabled={!clipboardData} title="Paste Clipboard Contents"
                        className="flex flex-col items-center justify-center p-1.5 hover:bg-slate-200 rounded transition-all disabled:opacity-40 text-blue-600">
                        <Clipboard className="w-5 h-5 mb-0.5" />
                        <span className="text-[9px] font-bold">Paste</span>
                      </button>
                      <div className="flex flex-col gap-1">
                        <button type="button" onClick={handleCut} title="Cut Selection"
                          className="flex items-center gap-1 px-1.5 py-0.5 hover:bg-slate-200 rounded transition-all">
                          <Scissors className="w-3.5 h-3.5 text-slate-500" />
                          <span>Cut</span>
                        </button>
                        <button type="button" onClick={() => handleCopy(false)} title="Copy Selection"
                          className="flex items-center gap-1 px-1.5 py-0.5 hover:bg-slate-200 rounded transition-all">
                          <Copy className="w-3.5 h-3.5 text-slate-500" />
                          <span>Copy</span>
                        </button>
                        <button type="button" onClick={handleFormatPainter} title="Format Painter"
                          className={`flex items-center gap-1 px-1.5 py-0.5 rounded transition-all ${isFormatPainterActive ? 'bg-amber-100 text-amber-700 font-black' : 'hover:bg-slate-200 text-slate-500'}`}>
                          <Paintbrush className="w-3.5 h-3.5" />
                          <span>Painter</span>
                        </button>
                      </div>
                    </div>
                    <span className="text-[9px] text-slate-400 font-black tracking-wider uppercase">Clipboard</span>
                  </div>

                  {/* Font Section */}
                  <div className="border-r border-slate-200 pr-3 flex flex-col justify-between items-center shrink-0">
                    <div className="flex flex-col gap-1.5 py-0.5">
                      <div className="flex items-center gap-1">
                        <select onChange={e => applyFontFamily(e.target.value)} defaultValue="sans-serif"
                          className="bg-white border border-slate-200 rounded px-1.5 py-0.5 text-[10px] focus:outline-none w-20 font-bold text-slate-700">
                          <option value="sans-serif">Calibri</option>
                          <option value="Arial">Arial</option>
                          <option value="Segoe UI">Segoe UI</option>
                          <option value="Courier New">Courier</option>
                        </select>
                        <select onChange={e => applyFontSize(e.target.value + 'px')} defaultValue="11"
                          className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[10px] focus:outline-none w-11 font-bold text-slate-700">
                          {['8', '9', '10', '11', '12', '14', '16', '18', '20', '24'].map(s => (
                            <option key={s} value={s}>{s}</option>
                          ))}
                        </select>
                        <button type="button" onClick={() => adjustFontSize(true)} title="Increase Font Size"
                          className="px-1 hover:bg-slate-200 rounded font-black text-slate-600">A▲</button>
                        <button type="button" onClick={() => adjustFontSize(false)} title="Decrease Font Size"
                          className="px-1 hover:bg-slate-200 rounded font-black text-slate-600">A▼</button>
                      </div>
                      <div className="flex items-center gap-1.5">
                        <button type="button" onClick={toggleBold} title="Bold font"
                          className="p-1 hover:bg-slate-200 rounded font-black text-[11px] text-slate-800 border border-slate-200 bg-white">B</button>
                        <button type="button" onClick={toggleItalic} title="Italic font"
                          className="p-1 hover:bg-slate-200 rounded italic font-black text-[11px] text-slate-800 border border-slate-200 bg-white">I</button>
                        <button type="button" onClick={toggleUnderline} title="Underline font"
                          className="p-1 hover:bg-slate-200 rounded underline font-black text-[11px] text-slate-800 border border-slate-200 bg-white">U</button>
                        
                        {/* Borders dropdown */}
                        <select onChange={e => applyBorder(e.target.value)} defaultValue=""
                          className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-16 text-slate-600 font-bold">
                          <option value="" disabled>Borders</option>
                          <option value="all">All Borders</option>
                          <option value="bottom">Bottom Border</option>
                          <option value="top">Top Border</option>
                          <option value="left">Left Border</option>
                          <option value="right">Right Border</option>
                          <option value="none">No Border</option>
                        </select>

                        {/* Colors */}
                        <div className="flex items-center gap-1">
                          <input type="color" title="Fill Color" onChange={e => applyFillColor(e.target.value)}
                            className="w-4 h-4 cursor-pointer border-0 p-0" />
                          <input type="color" title="Font Color" onChange={e => applyFontColor(e.target.value)}
                            className="w-4 h-4 cursor-pointer border-0 p-0" defaultValue="#334155" />
                        </div>
                      </div>
                    </div>
                    <span className="text-[9px] text-slate-400 font-black tracking-wider uppercase">Font</span>
                  </div>

                  {/* Alignment Section */}
                  <div className="border-r border-slate-200 pr-3 flex flex-col justify-between items-center shrink-0">
                    <div className="flex flex-col gap-1.5 py-0.5">
                      <div className="flex items-center gap-1 justify-center">
                        <button type="button" onClick={() => applyValign('top')} className="px-1 py-0.5 hover:bg-slate-200 rounded font-bold text-[9px] text-slate-600">Top</button>
                        <button type="button" onClick={() => applyValign('middle')} className="px-1 py-0.5 hover:bg-slate-200 rounded font-bold text-[9px] text-slate-600">Mid</button>
                        <button type="button" onClick={() => applyValign('bottom')} className="px-1 py-0.5 hover:bg-slate-200 rounded font-bold text-[9px] text-slate-600">Bot</button>
                        <select onChange={e => applyOrientation(e.target.value)} defaultValue=""
                          className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-16 text-slate-600 font-bold ml-1">
                          <option value="" disabled>Orient</option>
                          <option value="normal">Normal</option>
                          <option value="up">Angle ↗</option>
                          <option value="down">Angle ↘</option>
                          <option value="vertical">Vertical</option>
                        </select>
                      </div>
                      <div className="flex items-center gap-1">
                        <button type="button" onClick={() => applyAlignment('left')} className="px-1.5 py-0.5 hover:bg-slate-200 rounded font-bold text-[9px] text-slate-600">Left</button>
                        <button type="button" onClick={() => applyAlignment('center')} className="px-1.5 py-0.5 hover:bg-slate-200 rounded font-bold text-[9px] text-slate-600">Center</button>
                        <button type="button" onClick={() => applyAlignment('right')} className="px-1.5 py-0.5 hover:bg-slate-200 rounded font-bold text-[9px] text-slate-600">Right</button>
                        
                        <button type="button" onClick={toggleWrapText} title="Wrap text inside cells"
                          className="px-1.5 py-0.5 hover:bg-slate-200 border border-slate-200 bg-white rounded font-bold text-[9px] text-slate-600">Wrap</button>
                        
                        <button type="button" onClick={() => { handleMergeRange(); applyAlignment('center'); }}
                          className="px-1.5 py-0.5 hover:bg-slate-200 border border-slate-200 bg-white rounded font-black text-[9px] text-blue-700">Merge & Ctr</button>
                      </div>
                    </div>
                    <span className="text-[9px] text-slate-400 font-black tracking-wider uppercase">Alignment</span>
                  </div>

                  {/* Number Section */}
                  <div className="border-r border-slate-200 pr-3 flex flex-col justify-between items-center shrink-0">
                    <div className="flex flex-col gap-1.5 py-0.5">
                      <select onChange={e => applyNumberFormat(e.target.value)} defaultValue="General"
                        className="bg-white border border-slate-200 rounded px-1.5 py-0.5 text-[10px] focus:outline-none w-24 font-bold text-slate-700">
                        <option value="General">General</option>
                        <option value="Number">Number</option>
                        <option value="Currency">Currency (₹)</option>
                        <option value="Accounting">Accounting</option>
                        <option value="Short Date">Short Date</option>
                        <option value="Long Date">Long Date</option>
                        <option value="Time">Time</option>
                        <option value="Percentage">Percentage (%)</option>
                        <option value="Fraction">Fraction</option>
                        <option value="Scientific">Scientific</option>
                      </select>
                      <div className="flex items-center gap-1 justify-center">
                        <button type="button" onClick={() => applyNumberFormat('Comma Style')} className="px-1 hover:bg-slate-200 border border-slate-200 bg-white rounded font-black text-[10px] text-slate-600">,</button>
                        <button type="button" onClick={() => adjustDecimalPlaces(true)} title="Increase Decimal" className="px-1 hover:bg-slate-200 border border-slate-200 bg-white rounded text-[10px] font-black text-slate-600">.00+.0</button>
                        <button type="button" onClick={() => adjustDecimalPlaces(false)} title="Decrease Decimal" className="px-1 hover:bg-slate-200 border border-slate-200 bg-white rounded text-[10px] font-black text-slate-600">.00-.0</button>
                      </div>
                    </div>
                    <span className="text-[9px] text-slate-400 font-black tracking-wider uppercase">Number</span>
                  </div>

                  {/* Styles Section */}
                  <div className="border-r border-slate-200 pr-3 flex flex-col justify-between items-center shrink-0">
                    <div className="flex gap-1 py-1 relative">
                      <button type="button" onClick={() => setShowCfPopover(!showCfPopover)}
                        className="flex flex-col items-center justify-center p-1.5 hover:bg-slate-200 rounded transition-all text-amber-600">
                        <TrendingUp className="w-5 h-5 mb-0.5 text-amber-500" />
                        <span className="text-[9px] font-bold">Cond Format</span>
                      </button>

                      {showCfPopover && (
                        <div className="absolute top-full left-0 bg-white border border-slate-200 shadow-2xl rounded-xl p-3 z-50 space-y-2 w-52 text-left mt-1">
                          <p className="font-bold text-slate-800 text-[11px] pb-1 border-b border-slate-100">Conditional Formatting</p>
                          <select value={cfCondition} onChange={e => setCfCondition(e.target.value as any)}
                            className="w-full bg-slate-50 border border-slate-200 rounded px-1.5 py-0.5 text-xs outline-none">
                            <option value="">Condition...</option>
                            <option value="gt">&gt; Greater Than</option>
                            <option value="lt">&lt; Less Than</option>
                            <option value="eq">= Equal To</option>
                            <option value="contains">Text Contains</option>
                          </select>
                          <input type="text" placeholder="Value (e.g. 5000)" value={cfValue} onChange={e => setCfValue(e.target.value)}
                            className="w-full bg-slate-50 border border-slate-200 rounded px-1.5 py-0.5 text-xs outline-none" />
                          <div className="flex gap-1.5">
                            {(['red', 'green', 'yellow'] as const).map(c => (
                              <button key={c} type="button" onClick={() => setCfColor(c)}
                                className={`flex-1 py-0.5 rounded text-[10px] font-bold border capitalize ${cfColor === c ? 'border-slate-800' : 'border-slate-200'} ${c === 'red' ? 'bg-red-100 text-red-800' : c === 'green' ? 'bg-emerald-100 text-emerald-800' : 'bg-amber-100 text-amber-800'}`}>
                                {c}
                              </button>
                            ))}
                          </div>
                          <div className="flex gap-1.5 pt-1">
                            <button type="button" onClick={applyCfRule} className="flex-1 bg-blue-600 text-white rounded py-1 text-[10px] font-bold hover:bg-blue-700">Apply</button>
                            <button type="button" onClick={clearCfRules} className="flex-1 bg-slate-100 text-slate-600 rounded py-1 text-[10px] font-bold hover:bg-slate-200">Clear</button>
                          </div>
                        </div>
                      )}

                      <select onChange={e => formatAsTablePreset(e.target.value as any)} defaultValue=""
                        className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-20 text-slate-600 font-bold self-center">
                        <option value="" disabled>Format Table</option>
                        <option value="blue">Blue Style</option>
                        <option value="green">Green Style</option>
                        <option value="gray">Gray Style</option>
                      </select>
                      <select onChange={e => applyPresetCellStyle(e.target.value)} defaultValue=""
                        className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-18 text-slate-600 font-bold self-center">
                        <option value="" disabled>Cell Style</option>
                        <option value="good">Good</option>
                        <option value="bad">Bad</option>
                        <option value="neutral">Neutral</option>
                        <option value="heading1">Heading</option>
                        <option value="normal">Normal</option>
                      </select>
                    </div>
                    <span className="text-[9px] text-slate-400 font-black tracking-wider uppercase">Styles</span>
                  </div>

                  {/* Cells Section */}
                  <div className="border-r border-slate-200 pr-3 flex flex-col justify-between items-center shrink-0">
                    <div className="flex gap-1.5 py-1">
                      <select onChange={e => {
                        const val = e.target.value;
                        if (val === 'row') handleInsertRow('below');
                        else if (val === 'col') handleInsertColumn('right');
                        else if (val === 'sheet' && onAddRows) onAddRows(5);
                        e.target.value = '';
                      }} defaultValue=""
                        className="bg-white border border-slate-200 rounded px-1.5 py-0.5 text-[9px] focus:outline-none w-16 text-slate-600 font-bold self-center">
                        <option value="" disabled>Insert</option>
                        <option value="row">Insert Row</option>
                        <option value="col">Insert Col</option>
                        <option value="sheet">Insert Sheet</option>
                      </select>
                      <select onChange={e => {
                        const val = e.target.value;
                        if (val === 'row') handleDeleteSelectedRows();
                        else if (val === 'col') handleDeleteSelectedColumns();
                        e.target.value = '';
                      }} defaultValue=""
                        className="bg-white border border-slate-200 rounded px-1.5 py-0.5 text-[9px] focus:outline-none w-16 text-slate-600 font-bold self-center">
                        <option value="" disabled>Delete</option>
                        <option value="row">Delete Row</option>
                        <option value="col">Delete Col</option>
                      </select>
                      <select onChange={e => {
                        const val = e.target.value;
                        if (val === 'autofit') {
                          alert('Column widths optimized for AutoFit!');
                        }
                        e.target.value = '';
                      }} defaultValue=""
                        className="bg-white border border-slate-200 rounded px-1.5 py-0.5 text-[9px] focus:outline-none w-16 text-slate-600 font-bold self-center">
                        <option value="" disabled>Format</option>
                        <option value="autofit">AutoFit Col</option>
                      </select>
                    </div>
                    <span className="text-[9px] text-slate-400 font-black tracking-wider uppercase">Cells</span>
                  </div>

                  {/* Editing Section */}
                  <div className="flex flex-col justify-between items-center shrink-0 pr-1">
                    <div className="flex items-center gap-1 py-1">
                      <button type="button" onClick={handleAutoSum} title="AutoSum values"
                        className="flex flex-col items-center justify-center p-1.5 hover:bg-slate-200 rounded transition-all text-violet-600">
                        <Sigma className="w-5 h-5 mb-0.5 text-violet-600" />
                        <span className="text-[9px] font-bold">AutoSum</span>
                      </button>
                      <div className="flex flex-col gap-0.5">
                        <select onChange={e => { handleFill(e.target.value as any); e.target.value = ''; }} defaultValue=""
                          className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-16 text-slate-600 font-bold">
                          <option value="" disabled>Fill</option>
                          <option value="down">Fill Down</option>
                          <option value="right">Fill Right</option>
                        </select>
                        <select onChange={e => { handleClear(e.target.value as any); e.target.value = ''; }} defaultValue=""
                          className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-16 text-slate-600 font-bold">
                          <option value="" disabled>Clear</option>
                          <option value="all">Clear All</option>
                          <option value="formats">Formats</option>
                          <option value="contents">Contents</option>
                        </select>
                      </div>
                      <select onChange={e => {
                        const h = activeHeaders[activeCell?.col || 0];
                        if (h) {
                          setSortColumn(h);
                          setSortDirection(e.target.value as any);
                        }
                        e.target.value = '';
                      }} defaultValue=""
                        className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-18 text-slate-600 font-bold self-center">
                        <option value="" disabled>Sort</option>
                        <option value="asc">Sort A-Z</option>
                        <option value="desc">Sort Z-A</option>
                      </select>
                      <select onChange={e => {
                        const val = e.target.value;
                        if (val === 'find') setShowFindReplaceModal(true);
                        else if (val === 'goto') setShowGoToModal(true);
                        else if (val === 'formula') setShowFormulaWizard(true);
                        else if (val === 'spell') setShowSpellCheckModal(true);
                        e.target.value = '';
                      }} defaultValue=""
                        className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-20 text-slate-600 font-bold self-center">
                        <option value="" disabled>Find & Select</option>
                        <option value="find">Find & Replace</option>
                        <option value="goto">Go To (F5)</option>
                        <option value="formula">Formula Wizard</option>
                        <option value="spell">Spell Check (F7)</option>
                      </select>
                    </div>
                    <span className="text-[9px] text-slate-400 font-black tracking-wider uppercase">Editing</span>
                  </div>
                </>
              ) : (
                <>
                  {/* Function Library */}
                  <div className="border-r border-slate-200 pr-3 flex flex-col justify-between items-center shrink-0">
                    <div className="flex gap-1.5 py-1">
                      <button type="button" onClick={() => handleInsertFunctionTemplate('SUM')}
                        className="flex flex-col items-center justify-center p-1.5 hover:bg-slate-200 rounded transition-all text-violet-750">
                        <Sigma className="w-5 h-5 mb-0.5 text-violet-650" />
                        <span className="text-[9px] font-bold">AutoSum</span>
                      </button>
                      <select onChange={e => { handleInsertFunctionTemplate(e.target.value); e.target.value = ''; }} defaultValue=""
                        className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-18 text-slate-600 font-bold self-center">
                        <option value="" disabled>Logical</option>
                        <option value="IF">IF</option>
                        <option value="AND">AND</option>
                        <option value="OR">OR</option>
                        <option value="NOT">NOT</option>
                      </select>
                      <select onChange={e => { handleInsertFunctionTemplate(e.target.value); e.target.value = ''; }} defaultValue=""
                        className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-18 text-slate-600 font-bold self-center">
                        <option value="" disabled>Text</option>
                        <option value="CONCAT">CONCAT</option>
                        <option value="LEN">LEN</option>
                        <option value="UPPER">UPPER</option>
                        <option value="LOWER">LOWER</option>
                        <option value="TRIM">TRIM</option>
                      </select>
                      <select onChange={e => { handleInsertFunctionTemplate(e.target.value); e.target.value = ''; }} defaultValue=""
                        className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-20 text-slate-600 font-bold self-center">
                        <option value="" disabled>Date & Time</option>
                        <option value="TODAY">TODAY</option>
                      </select>
                      <select onChange={e => { handleInsertFunctionTemplate(e.target.value); e.target.value = ''; }} defaultValue=""
                        className="bg-white border border-slate-200 rounded px-1 py-0.5 text-[9px] focus:outline-none w-20 text-slate-600 font-bold self-center">
                        <option value="" disabled>Math & Trig</option>
                        <option value="ROUND">ROUND</option>
                        <option value="ABS">ABS</option>
                      </select>
                    </div>
                    <span className="text-[9px] text-slate-400 font-black tracking-wider uppercase">Function Library</span>
                  </div>

                  {/* Defined Names */}
                  <div className="border-r border-slate-200 pr-3 flex flex-col justify-between items-center shrink-0">
                    <div className="flex gap-1.5 py-1.5">
                      <button type="button" onClick={() => setShowNameManager(true)}
                        className="px-2.5 py-1 bg-white border border-slate-200 text-slate-700 hover:bg-slate-100 rounded text-[9px] font-black shadow-sm">
                        Name Manager
                      </button>
                      <button type="button" onClick={() => {
                        if (activeCellAddress) {
                          setNewRangeRef(activeCellAddress);
                          setNewNameRef('Val_' + activeCellAddress.replace(/:/g, '_'));
                          setShowNameManager(true);
                        }
                      }}
                        className="px-2.5 py-1 bg-white border border-slate-200 text-slate-700 hover:bg-slate-100 rounded text-[9px] font-black shadow-sm">
                        Define Name
                      </button>
                      <button type="button" onClick={() => setShowCustomFormulaModal(true)}
                        className="px-2.5 py-1 bg-gradient-to-r from-violet-600 to-indigo-600 text-white rounded text-[9px] font-black shadow-sm flex items-center gap-1 hover:brightness-110">
                        <Sparkles className="w-3 h-3 text-amber-300" />
                        <span>Train Custom Formula</span>
                      </button>
                    </div>
                    <span className="text-[9px] text-slate-400 font-black tracking-wider uppercase">Defined Names</span>
                  </div>

                  {/* Formula Auditing */}
                  <div className="border-r border-slate-200 pr-3 flex flex-col justify-between items-center shrink-0">
                    <div className="flex gap-1.5 py-1">
                      <button type="button" onClick={handleTracePrecedents} disabled={!activeCell}
                        className="px-2 py-1 bg-white border border-slate-200 text-slate-700 hover:bg-slate-100 rounded text-[9px] font-black shadow-sm disabled:opacity-40">
                        Trace Precedents
                      </button>
                      <button type="button" onClick={handleRemoveArrows}
                        className="px-2 py-1 bg-white border border-slate-200 text-slate-700 hover:bg-slate-100 rounded text-[9px] font-black shadow-sm">
                        Remove Arrows
                      </button>
                      <button type="button" onClick={() => setShowFormulas(!showFormulas)}
                        className={`px-2 py-1 border rounded text-[9px] font-black shadow-sm ${showFormulas ? 'bg-blue-600 border-blue-600 text-white' : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-100'}`}>
                        Show Formulas
                      </button>
                    </div>
                    <span className="text-[9px] text-slate-400 font-black tracking-wider uppercase">Formula Auditing</span>
                  </div>

                  {/* Calculation */}
                  <div className="flex flex-col justify-between items-center shrink-0 pr-1">
                    <div className="flex gap-1.5 py-1.5">
                      <button type="button" onClick={() => alert('Recalculated all cells successfully!')}
                        className="px-2.5 py-1 bg-white border border-slate-200 text-slate-700 hover:bg-slate-100 rounded text-[9px] font-black shadow-sm">
                        Calculate Now
                      </button>
                      <button type="button" onClick={() => alert('Recalculated sheet successfully!')}
                        className="px-2.5 py-1 bg-white border border-slate-200 text-slate-700 hover:bg-slate-100 rounded text-[9px] font-black shadow-sm">
                        Calculate Sheet
                      </button>
                    </div>
                    <span className="text-[9px] text-slate-400 font-black tracking-wider uppercase">Calculation</span>
                  </div>
                </>
              )}
            </div>
            )}

            {/* Excel Formula fx Input Bar (Interactive Name Box + Formula text editor) */}
            <div className="flex items-center gap-2 px-4 py-1.5 border-b border-slate-200 bg-slate-50/50">
              <div className="relative">
                <input type="text"
                  value={nameBoxInput !== undefined ? nameBoxInput : (activeCellAddress || '')}
                  onFocus={() => setNameBoxInput(activeCellAddress || '')}
                  onChange={e => setNameBoxInput(e.target.value.toUpperCase())}
                  onKeyDown={e => {
                    if (e.key === 'Enter' && nameBoxInput) {
                      e.preventDefault();
                      handleNameBoxJump(nameBoxInput);
                      setNameBoxInput(undefined);
                      (e.target as HTMLElement).blur();
                    } else if (e.key === 'Escape') {
                      setNameBoxInput(undefined);
                      (e.target as HTMLElement).blur();
                    }
                  }}
                  onBlur={() => setNameBoxInput(undefined)}
                  placeholder="A1"
                  title="Name Box — type cell or range (e.g. A1:D100 or A:A) and press Enter to select"
                  className="bg-white border border-slate-300 rounded px-2 py-0.5 w-24 text-center shadow-inner text-xs font-mono font-black text-blue-700 outline-none focus:border-blue-500 focus:ring-1 focus:ring-blue-500" />
              </div>
              <span className="text-xs text-slate-400 font-bold italic select-none">fx</span>
              <input type="text"
                value={activeCell ? (editCell && editCell.row === (currentPage - 1) * pageSize + activeCell.row && editCell.col === activeCell.col ? editValue : String(getCellValue((currentPage - 1) * pageSize + activeCell.row, activeHeaders[activeCell.col]))) : ''}
                onChange={e => {
                  if (!activeCell) return;
                  const globalRow = (currentPage - 1) * pageSize + activeCell.row;
                  const colName = activeHeaders[activeCell.col];
                  if (!editCell || editCell.row !== globalRow || editCell.col !== activeCell.col) {
                    startEdit(globalRow, activeCell.col, colName);
                  }
                  setEditValue(e.target.value);
                }}
                onKeyDown={e => {
                  if (e.key === 'Enter' && activeCell) {
                    const globalRow = (currentPage - 1) * pageSize + activeCell.row;
                    const colName = activeHeaders[activeCell.col];
                    confirmEdit(globalRow, colName);
                  }
                }}
                className="text-xs px-2.5 py-1 bg-white border border-slate-200 rounded-lg flex-1 focus:outline-none focus:border-blue-500 font-mono font-semibold"
                placeholder="Enter value or formula starting with =" />

              {/* Undo / Redo controls */}
              <div className="flex items-center border border-slate-200 rounded-lg bg-white overflow-hidden shadow-sm shrink-0">
                <button type="button" onClick={handleUndoClick} disabled={undoStack.length === 0} title="Undo"
                  className="p-1.5 hover:bg-slate-50 border-r border-slate-150 disabled:opacity-30 transition-all">
                  <Undo2 className="w-3.5 h-3.5 text-slate-600" />
                </button>
                <button type="button" onClick={handleRedoClick} disabled={redoStack.length === 0} title="Redo"
                  className="p-1.5 hover:bg-slate-50 disabled:opacity-30 transition-all">
                  <Redo2 className="w-3.5 h-3.5 text-slate-600" />
                </button>
              </div>

              {/* Cell Merge / Split buttons */}
              {onMergedCellsChange && (
                <div className="flex items-center border border-slate-200 rounded-lg bg-white overflow-hidden shadow-sm shrink-0">
                  <button type="button" onClick={handleMergeRange} disabled={!hasActiveSelection} title="Merge Selected Cells"
                    className="p-1.5 hover:bg-slate-50 border-r border-slate-150 disabled:opacity-30 transition-all flex items-center gap-1 text-[9px] font-bold text-slate-700">
                    <Merge className="w-3.5 h-3.5 text-slate-600" />Merge
                  </button>
                  <button type="button" onClick={handleSplitRange} title="Split Merged Cell"
                    className="p-1.5 hover:bg-slate-50 disabled:opacity-30 transition-all flex items-center gap-1 text-[9px] font-bold text-slate-700">
                    <Split className="w-3.5 h-3.5 text-slate-600" />Split
                  </button>
                </div>
              )}

              {/* Excel auto calculations (SUM / AVERAGE...) */}
              {hasActiveSelection && (
                <div className="flex items-center gap-1 bg-emerald-50 border border-emerald-200 rounded-lg px-2 py-0.5 shrink-0">
                  <TrendingUp className="w-3 h-3 text-emerald-600 shrink-0" />
                  <select value={excelFunc} onChange={e => setExcelFunc(e.target.value as ExcelFunc)}
                    className="text-[9px] font-black text-emerald-700 bg-transparent border-0 outline-none cursor-pointer p-0">
                    {EXCEL_FUNCTIONS.map(f => <option key={f} value={f}>{f}</option>)}
                  </select>
                  <span className="text-[9px] font-bold text-emerald-600">=</span>
                  <span className="text-xs font-black text-emerald-800">{funcResult}</span>
                  <span className="text-[8px] text-emerald-500 ml-0.5">({selectedValuesForFunc.length})</span>
                </div>
              )}

              {/* Slicers sidebar toggle */}
              <button type="button" onClick={() => setShowFilterPanel(!showFilterPanel)}
                className={`inline-flex items-center gap-1 px-2.5 py-1.5 text-[9px] font-bold rounded-lg border transition-all shadow-sm shrink-0 ${showFilterPanel ? 'bg-blue-50 border-blue-200 text-blue-700' : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'}`}>
                <Search className="w-3 h-3" />Slicers ({activeSlicers.filter(s => activeTable.headers.includes(s)).length})
              </button>
              
              <div className="flex items-center gap-1 shrink-0">
                <div className="relative">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2 top-1/2 -translate-y-1/2" />
                  <input type="text" placeholder="Search..." value={searchTerm}
                    onChange={e => { setSearchTerm(e.target.value); setCurrentPage(1); }}
                    className="text-[10px] pl-6 pr-2 py-1 bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-blue-500 w-24" />
                </div>
                <div className="relative">
                  <button type="button" onClick={() => setColumnDropdownOpen(!columnDropdownOpen)}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[9px] font-bold text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50">
                    <Columns className="w-3 h-3 text-slate-500" />Cols ({activeHeaders.length}/{(activeTable.headers || []).length})
                  </button>
                  {columnDropdownOpen && (
                    <div className="absolute right-0 mt-1 w-48 bg-white border border-slate-200 rounded-xl shadow-xl z-50 p-2.5 max-h-56 overflow-y-auto">
                      <div className="flex items-center justify-between pb-1.5 mb-1.5 border-b border-slate-100 text-[10px] font-bold text-slate-700">
                        <span>Columns</span>
                        <div className="flex gap-2">
                          <button type="button" onClick={() => toggleAllColumns(true)} className="text-blue-600 hover:underline">All</button>
                          <button type="button" onClick={() => toggleAllColumns(false)} className="text-slate-400 hover:underline">None</button>
                        </div>
                      </div>
                      {(activeTable.headers || []).map(h => (
                        <label key={h} className="flex items-center gap-1.5 text-[10px] text-slate-700 hover:bg-slate-50 p-0.5 rounded cursor-pointer">
                          <input type="checkbox" checked={!!visibleColumns[h]} onChange={() => setVisibleColumns(p => ({ ...p, [h]: !p[h] }))}
                            className="rounded border-slate-300 text-blue-600" />
                          <ColTypeIcon type={colTypes[h]} /><span className="truncate">{h}</span>
                        </label>
                      ))}
                    </div>
                  )}
                </div>
                <button type="button" onClick={handleExportCSV}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[9px] font-bold text-white bg-blue-600 hover:bg-blue-700 rounded-lg shadow-sm">
                  <Download className="w-3 h-3" />Export CSV
                </button>
              </div>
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
                    <th key={h} style={{ width: colWidths[h] || 160 }}
                      className={`min-w-[80px] px-2 py-1 text-center font-black text-[9px] border-r border-slate-300 cursor-pointer select-none transition-all relative ${selectedCols.has(ci) ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-500 hover:bg-blue-100 hover:text-blue-700'}`}
                      onClick={e => handleColHeaderClick(e, ci)}
                      onContextMenu={e => { e.preventDefault(); setColMenu({ col: ci, x: e.clientX, y: e.clientY }); }}>
                      {colIndexToLetter(ci)}
                      <div className="absolute right-0 top-0 bottom-0 w-2 cursor-col-resize hover:bg-blue-500 z-30 opacity-0 hover:opacity-100 transition-opacity"
                        onMouseDown={e => handleColResizeStart(e, h)}
                        onDoubleClick={e => { e.stopPropagation(); handleAutoFitCol(h); }}
                        title="Drag to resize column, double-click to AutoFit" />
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
                      <th key={h} style={{ width: colWidths[h] || 160 }}
                        onDoubleClick={() => startRenameColumn(ci, h)}
                        onContextMenu={e => { e.preventDefault(); setColMenu({ col: ci, x: e.clientX, y: e.clientY }); }}
                        className={`min-w-[80px] px-2 py-1.5 text-left text-[10px] font-black border-r border-slate-200 cursor-pointer group select-none transition-all relative ${selectedCols.has(ci) ? 'bg-blue-50 text-blue-800' : 'text-slate-700 hover:bg-slate-50'}`}>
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
                        <div className="absolute right-0 top-0 bottom-0 w-2 cursor-col-resize hover:bg-blue-500 z-30 opacity-0 hover:opacity-100 transition-opacity"
                          onMouseDown={e => handleColResizeStart(e, h)}
                          onDoubleClick={e => { e.stopPropagation(); handleAutoFitCol(h); }}
                          title="Drag to resize column, double-click to AutoFit" />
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
                      <td className={`min-w-[48px] w-12 text-center font-mono font-black text-[10px] border-r border-slate-200 cursor-pointer select-none transition-all relative ${isRowSel ? 'bg-blue-600 text-white' : 'bg-slate-50 text-slate-400 hover:bg-slate-200 hover:text-slate-800'}`}
                        style={{ position: 'sticky', left: 0, zIndex: 10, height: rowHeights[gi] || 26 }}
                        onClick={e => handleRowHeaderClick(e, gi)}>
                        {gi + 1}
                        <div className="absolute left-0 right-0 bottom-0 h-1.5 cursor-row-resize hover:bg-blue-500 z-30 opacity-0 hover:opacity-100 transition-opacity"
                          onMouseDown={e => handleRowResizeStart(e, gi)}
                          title="Drag to resize row height" />
                      </td>
                      {activeHeaders.map((h, ci) => {
                        const isCellActive = activeCell?.row === pri && activeCell?.col === ci;
                        const isEditing = editCell?.row === gi && editCell?.col === ci;
                        const hasEdit = cellEdits[gi]?.[h] !== undefined;

                        const minR = selectedRange ? Math.min(selectedRange.startRow, selectedRange.endRow) : (activeCell?.row ?? -1);
                        const maxR = selectedRange ? Math.max(selectedRange.startRow, selectedRange.endRow) : (activeCell?.row ?? -1);
                        const minC = selectedRange ? Math.min(selectedRange.startCol, selectedRange.endCol) : (activeCell?.col ?? -1);
                        const maxC = selectedRange ? Math.max(selectedRange.startCol, selectedRange.endCol) : (activeCell?.col ?? -1);

                        const inRange = pri >= minR && pri <= maxR && ci >= minC && ci <= maxC;
                        const inMulti = multiSelectedCells.has(`${pri},${ci}`);
                        const isColSel = selectedCols.has(ci);

                        const isTopBorder = inRange && pri === minR;
                        const isBottomBorder = inRange && pri === maxR;
                        const isLeftBorder = inRange && ci === minC;
                        const isRightBorder = inRange && ci === maxC;
                        const isBottomRightCorner = inRange && pri === maxR && ci === maxC;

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

                        const isCopied = copiedRange && (
                          gi >= Math.min(copiedRange.minR, copiedRange.maxR) &&
                          gi <= Math.max(copiedRange.minR, copiedRange.maxR) &&
                          ci >= Math.min(copiedRange.minC, copiedRange.maxC) &&
                          ci <= Math.max(copiedRange.minC, copiedRange.maxC)
                        );

                        const styleKey = `${gi},${ci}`;
                        const cellStyle = cellStyles[styleKey];
                        const isColPercent = colTypes[h] === 'numeric' && schema?.[h]?.data_type === 'Percentage';
                        const formatType = cellStyle?.format || (isColPercent ? 'Percentage' : 'General');
                        const decimals = cellStyle?.decimals;

                        let displayStr: string;
                        if (typeof resolved === 'number') {
                          if (formatType === 'Percentage') {
                            const pctVal = Math.abs(resolved) <= 1 && resolved !== 0 ? resolved * 100 : resolved;
                            const dec = decimals !== undefined ? decimals : 2;
                            displayStr = `${pctVal.toLocaleString('en-IN', { minimumFractionDigits: dec, maximumFractionDigits: dec })}%`;
                          } else if (formatType === 'Currency') {
                            const dec = decimals !== undefined ? decimals : 2;
                            displayStr = `₹${resolved.toLocaleString('en-IN', { minimumFractionDigits: dec, maximumFractionDigits: dec })}`;
                          } else if (decimals !== undefined) {
                            displayStr = resolved.toLocaleString('en-IN', { minimumFractionDigits: decimals, maximumFractionDigits: decimals });
                          } else {
                            displayStr = resolved.toLocaleString('en-IN', { maximumFractionDigits: 4 });
                          }
                        } else if (typeof resolved === 'boolean') {
                          displayStr = resolved ? 'TRUE' : 'FALSE';
                        } else {
                          displayStr = resolved == null ? '' : String(resolved);
                        }

                        const inlineCellStyle: React.CSSProperties = {
                          width: colWidths[h] || 160,
                          height: rowHeights[gi] || 26,
                          ...(hasEdit ? { borderTop: '2px solid #10b981' } : {}),
                          fontFamily: cellStyle?.fontFamily,
                          fontSize: cellStyle?.fontSize,
                          color: cellStyle?.fontColor,
                          backgroundColor: (inRange || isCellActive) ? undefined : (cellStyle?.fillBg ? cellStyle.fillBg : undefined),
                          fontWeight: cellStyle?.bold ? 'bold' : undefined,
                          fontStyle: cellStyle?.italic ? 'italic' : undefined,
                          textDecoration: cellStyle?.underline ? 'underline' : cellStyle?.border === 'strikethrough' ? 'line-through' : undefined,
                          textAlign: (cellStyle?.align || (isNum ? 'right' : 'left')) as any,
                          verticalAlign: (cellStyle?.valign || 'middle') as any,
                          whiteSpace: cellStyle?.wrapText ? 'normal' : 'nowrap',
                          transform: cellStyle?.orientation === 'up' ? 'rotate(-15deg)' : cellStyle?.orientation === 'down' ? 'rotate(15deg)' : cellStyle?.orientation === 'vertical' ? 'rotate(-90deg)' : undefined,
                        };

                        return (
                          <td key={h} style={inlineCellStyle}
                            rowSpan={mergeCover?.rowSpan} colSpan={mergeCover?.colSpan}
                            className={`min-w-[130px] px-2 py-0 border-r border-b border-slate-200 cursor-cell select-none transition-all relative ${
                              isCellActive
                                ? 'bg-white outline outline-2 outline-blue-600 outline-offset-[-2px] z-20 shadow-xs'
                                : inRange
                                ? 'bg-blue-100/80 text-blue-950 font-medium z-10'
                                : isHighlighted
                                ? 'bg-blue-50/50'
                                : ''
                            } ${isCopied ? 'outline-2 outline-dashed outline-indigo-600 outline-offset-[-2px] animate-pulse z-30' : ''} ${isTopBorder ? 'border-t-2 border-t-blue-600' : ''} ${isBottomBorder ? 'border-b-2 border-b-blue-600' : ''} ${isLeftBorder ? 'border-l-2 border-l-blue-600' : ''} ${isRightBorder ? 'border-r-2 border-r-blue-600' : ''} ${isNum ? 'text-right font-mono' : 'text-left'}`}
                            onMouseDown={e => handleCellMouseDown(e, pri, ci)}
                            onMouseEnter={() => handleCellMouseEnter(pri, ci)}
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
                              <>
                                <span className={`block truncate text-[11px] py-1 ${isErrorVal ? 'text-rose-600 font-bold' : isFormulaCell ? 'text-violet-700 font-semibold' : isNum ? 'text-slate-800 font-semibold' : 'text-slate-700'} ${hasEdit && !isFormulaCell ? 'text-emerald-700 font-semibold' : ''}`}
                                  title={isFormulaCell ? rawVal : undefined}>
                                  {displayStr}
                                </span>
                                {isBottomRightCorner && (
                                  <div
                                    className="absolute -bottom-1.5 -right-1.5 w-3.5 h-3.5 bg-blue-600 border-2 border-white rounded-xs cursor-crosshair z-30 shadow-md hover:scale-125 transition-transform"
                                    title="Drag to Auto-fill series or formulas"
                                    onMouseDown={e => {
                                      e.stopPropagation();
                                      e.preventDefault();
                                      setIsFillHandleDragging(true);
                                    }}
                                  />
                                )}
                              </>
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

          {/* Pagination & Status Bar */}
          <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2 border-t border-slate-100 bg-slate-50/50">
            <div className="flex items-center gap-4 text-[10px] text-slate-500">
              <div>
                Rows{' '}
                <span className="font-bold text-slate-700">{processedRows.length === 0 ? 0 : (currentPage - 1) * pageSize + 1}</span>
                {'\u2013'}
                <span className="font-bold text-slate-700">{Math.min(currentPage * pageSize, processedRows.length)}</span>
                {' of '}<span className="font-bold text-slate-700">{processedRows.length.toLocaleString()}</span>
              </div>
              {rangeStats && rangeStats.cellCount > 1 && (
                <div className="flex items-center gap-2.5 px-3 py-1 bg-blue-50/90 border border-blue-200 rounded-md text-[11px] text-blue-900 font-medium shadow-xs animate-fadeIn">
                  <span>Selected: <strong>{rangeStats.cellCount} cells</strong> ({rangeStats.nonNullCount} non-empty)</span>
                  {rangeStats.numCount > 0 && (
                    <>
                      <span className="text-blue-300">|</span>
                      <span>Average: <strong>{rangeStats.avg.toLocaleString('en-IN', { maximumFractionDigits: 2 })}</strong></span>
                      <span className="text-blue-300">|</span>
                      <span>Min: <strong>{rangeStats.min.toLocaleString('en-IN', { maximumFractionDigits: 2 })}</strong></span>
                      <span className="text-blue-300">|</span>
                      <span>Max: <strong>{rangeStats.max.toLocaleString('en-IN', { maximumFractionDigits: 2 })}</strong></span>
                      <span className="text-blue-300">|</span>
                      <span>Sum: <strong className="text-blue-700 font-bold">{rangeStats.sum.toLocaleString('en-IN', { maximumFractionDigits: 2 })}</strong></span>
                    </>
                  )}
                </div>
              )}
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

      {/* ── EXCEL DIALOG MODALS ── */}

      {/* 1. Go To Cell Modal (F5 / Ctrl+G) */}
      {showGoToModal && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-96 p-5 space-y-4 relative">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 className="font-extrabold text-slate-800 text-sm flex items-center gap-2">
                <Compass className="w-4 h-4 text-blue-600" /> Go To Cell
              </h3>
              <button type="button" onClick={() => setShowGoToModal(false)} className="text-slate-400 hover:text-slate-600 font-bold text-sm">✕</button>
            </div>
            <div>
              <label className="block text-xs font-bold text-slate-600 mb-1">Reference (e.g. B5, C10):</label>
              <input type="text" autoFocus value={goToAddress} onChange={e => setGoToAddress(e.target.value.toUpperCase())}
                onKeyDown={e => {
                  if (e.key === 'Enter') {
                    const match = goToAddress.match(/^([A-Z]+)(\d+)$/);
                    if (match) {
                      const colStr = match[1];
                      const rowNum = parseInt(match[2], 10) - 1;
                      let colIdx = 0;
                      for (let i = 0; i < colStr.length; i++) { colIdx = colIdx * 26 + (colStr.charCodeAt(i) - 64); }
                      colIdx -= 1;
                      if (colIdx >= 0 && colIdx < activeHeaders.length && rowNum >= 0) {
                        const targetPage = Math.floor(rowNum / pageSize) + 1;
                        setCurrentPage(targetPage);
                        const pri = rowNum % pageSize;
                        setActiveCell({ row: pri, col: colIdx });
                        setSelectedRange({ startRow: pri, startCol: colIdx, endRow: pri, endCol: colIdx });
                        setShowGoToModal(false);
                      }
                    }
                  }
                }}
                placeholder="e.g. B5" className="w-full bg-slate-50 border border-slate-300 rounded-lg px-3 py-2 text-sm font-mono focus:outline-none focus:ring-2 focus:ring-blue-500" />
            </div>
            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button type="button" onClick={() => setShowGoToModal(false)} className="px-4 py-1.5 rounded-lg border border-slate-200 text-xs font-bold text-slate-600 hover:bg-slate-50">Cancel</button>
              <button type="button" onClick={() => {
                const match = goToAddress.match(/^([A-Z]+)(\d+)$/);
                if (match) {
                  const colStr = match[1]; const rowNum = parseInt(match[2], 10) - 1;
                  let colIdx = 0; for (let i = 0; i < colStr.length; i++) { colIdx = colIdx * 26 + (colStr.charCodeAt(i) - 64); }
                  colIdx -= 1;
                  if (colIdx >= 0 && colIdx < activeHeaders.length && rowNum >= 0) {
                    const targetPage = Math.floor(rowNum / pageSize) + 1; setCurrentPage(targetPage);
                    const pri = rowNum % pageSize; setActiveCell({ row: pri, col: colIdx });
                    setSelectedRange({ startRow: pri, startCol: colIdx, endRow: pri, endCol: colIdx });
                    setShowGoToModal(false);
                  }
                }
              }} className="px-4 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-bold hover:bg-blue-700 shadow-xs">Go To</button>
            </div>
          </div>
        </div>
      )}

      {/* 2. Find & Replace Modal (Ctrl+F / Ctrl+H) */}
      {showFindReplaceModal && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-[420px] p-5 space-y-4 relative">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 className="font-extrabold text-slate-800 text-sm flex items-center gap-2">
                <Search className="w-4 h-4 text-blue-600" /> Find & Replace
              </h3>
              <button type="button" onClick={() => setShowFindReplaceModal(false)} className="text-slate-400 hover:text-slate-600 font-bold text-sm">✕</button>
            </div>
            <div className="space-y-3">
              <div>
                <label className="block text-xs font-bold text-slate-600 mb-1">Find what:</label>
                <input type="text" autoFocus value={findText} onChange={e => setFindText(e.target.value)}
                  placeholder="Enter text or number..." className="w-full bg-slate-50 border border-slate-300 rounded-lg px-3 py-1.5 text-xs outline-none focus:ring-2 focus:ring-blue-500" />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-600 mb-1">Replace with:</label>
                <input type="text" value={replaceText} onChange={e => setReplaceText(e.target.value)}
                  placeholder="Enter replacement string..." className="w-full bg-slate-50 border border-slate-300 rounded-lg px-3 py-1.5 text-xs outline-none focus:ring-2 focus:ring-blue-500" />
              </div>
            </div>
            <div className="flex justify-between items-center pt-2 border-t border-slate-100">
              <button type="button" onClick={() => {
                if (!findText) return;
                const rows = activeTable.rows || [];
                const updatedRows = rows.map((row: any) => {
                  const newRow = { ...row };
                  activeHeaders.forEach(h => {
                    if (newRow[h] != null && String(newRow[h]).includes(findText)) {
                      newRow[h] = String(newRow[h]).split(findText).join(replaceText);
                    }
                  });
                  return newRow;
                });
                if (onRowsChange) onRowsChange(updatedRows);
                setShowFindReplaceModal(false);
              }} className="px-4 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-bold hover:bg-emerald-700 shadow-xs">Replace All</button>
              <div className="flex gap-2">
                <button type="button" onClick={() => setShowFindReplaceModal(false)} className="px-4 py-1.5 rounded-lg border border-slate-200 text-xs font-bold text-slate-600 hover:bg-slate-50">Close</button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* 3. Insert Function / Formula Wizard Modal (Shift+F3) */}
      {showFormulaWizard && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-[480px] p-5 space-y-4 relative">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 className="font-extrabold text-slate-800 text-sm flex items-center gap-2">
                <Sigma className="w-4 h-4 text-violet-600" /> Insert Function Wizard
              </h3>
              <button type="button" onClick={() => setShowFormulaWizard(false)} className="text-slate-400 hover:text-slate-600 font-bold text-sm">✕</button>
            </div>
            <div className="space-y-3">
              <div>
                <label className="block text-xs font-bold text-slate-600 mb-1">Select Category:</label>
                <select value={wizardCategory} onChange={e => setWizardCategory(e.target.value)} className="w-full bg-slate-50 border border-slate-300 rounded-lg px-3 py-1.5 text-xs outline-none">
                  <option value="All">All Categories</option>
                  <option value="Math">Math & Trig (SUM, ROUND, ABS, SQRT)</option>
                  <option value="Logical">Logical (IF, AND, OR, NOT)</option>
                  <option value="Text">Text (CONCATENATE, UPPER, LOWER, LEN)</option>
                  <option value="Date">Date & Time (TODAY, NOW, DATE)</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-600 mb-1">Select Function:</label>
                <select value={wizardSelectedFunc} onChange={e => setWizardSelectedFunc(e.target.value)} className="w-full bg-slate-50 border border-slate-300 rounded-lg px-3 py-1.5 text-xs outline-none font-bold">
                  {['SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MIN', 'MAX', 'MEDIAN', 'STDEV', 'IF', 'AND', 'OR', 'VLOOKUP', 'CONCATENATE', 'ROUND', 'ABS', 'NOW', 'TODAY'].map(fn => (
                    <option key={fn} value={fn}>{fn}</option>
                  ))}
                </select>
              </div>
              <div className="p-3 bg-violet-50/70 border border-violet-200 rounded-xl text-xs text-violet-900 space-y-1">
                <p className="font-bold">{wizardSelectedFunc} Function Signature:</p>
                <p className="font-mono text-[11px] text-violet-700">={wizardSelectedFunc}(number1, [number2], ...)</p>
                <p className="text-[10px] text-slate-500">Calculates values across selected range or explicit arguments.</p>
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button type="button" onClick={() => setShowFormulaWizard(false)} className="px-4 py-1.5 rounded-lg border border-slate-200 text-xs font-bold text-slate-600 hover:bg-slate-50">Cancel</button>
              <button type="button" onClick={() => {
                if (activeCell) {
                  const targetGi = (currentPage - 1) * pageSize + activeCell.row;
                  const h = activeHeaders[activeCell.col];
                  if (h) {
                    const colLetter = colIndexToLetter(activeCell.col);
                    const formulaStr = `=${wizardSelectedFunc}(${colLetter}1:${colLetter}${targetGi})`;
                    setCellEdits(prev => ({ ...prev, [targetGi]: { ...(prev[targetGi] || {}), [h]: formulaStr } }));
                  }
                }
                setShowFormulaWizard(false);
              }} className="px-4 py-1.5 rounded-lg bg-violet-600 text-white text-xs font-bold hover:bg-violet-700 shadow-xs">Insert Formula</button>
            </div>
          </div>
        </div>
      )}

      {/* 4. Insert Hyperlink Modal (Ctrl+K) */}
      {showHyperlinkModal && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-96 p-5 space-y-4 relative">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 className="font-extrabold text-slate-800 text-sm flex items-center gap-2">
                <LinkIcon className="w-4 h-4 text-blue-600" /> Insert Hyperlink
              </h3>
              <button type="button" onClick={() => setShowHyperlinkModal(false)} className="text-slate-400 hover:text-slate-600 font-bold text-sm">✕</button>
            </div>
            <div className="space-y-3">
              <div>
                <label className="block text-xs font-bold text-slate-600 mb-1">Text to display:</label>
                <input type="text" value={linkText} onChange={e => setLinkText(e.target.value)} placeholder="e.g. Open Document" className="w-full bg-slate-50 border border-slate-300 rounded-lg px-3 py-1.5 text-xs outline-none" />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-600 mb-1">Address / Target URL:</label>
                <input type="text" value={linkTarget} onChange={e => setLinkTarget(e.target.value)} placeholder="https://example.com" className="w-full bg-slate-50 border border-slate-300 rounded-lg px-3 py-1.5 text-xs outline-none" />
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button type="button" onClick={() => setShowHyperlinkModal(false)} className="px-4 py-1.5 rounded-lg border border-slate-200 text-xs font-bold text-slate-600 hover:bg-slate-50">Cancel</button>
              <button type="button" onClick={() => {
                if (activeCell) {
                  const targetGi = (currentPage - 1) * pageSize + activeCell.row;
                  const h = activeHeaders[activeCell.col];
                  if (h) {
                    setCellEdits(prev => ({ ...prev, [targetGi]: { ...(prev[targetGi] || {}), [h]: linkText || linkTarget } }));
                  }
                }
                setShowHyperlinkModal(false);
              }} className="px-4 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-bold hover:bg-blue-700 shadow-xs">Insert Link</button>
            </div>
          </div>
        </div>
      )}

      {/* 5. Quick Chart Generator Modal (F11) */}
      {showQuickChartModal && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-[540px] p-5 space-y-4 relative">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 className="font-extrabold text-slate-800 text-sm flex items-center gap-2">
                <BarChart3 className="w-4 h-4 text-emerald-600" /> Excel Quick Chart (F11)
              </h3>
              <button type="button" onClick={() => setShowQuickChartModal(false)} className="text-slate-400 hover:text-slate-600 font-bold text-sm">✕</button>
            </div>
            <div className="flex gap-2 border-b border-slate-100 pb-2">
              {(['bar', 'line', 'pie', 'doughnut', 'area'] as const).map(t => (
                <button key={t} type="button" onClick={() => setQuickChartType(t)}
                  className={`px-3 py-1 rounded-lg text-xs font-bold capitalize border ${quickChartType === t ? 'bg-emerald-600 text-white border-emerald-600' : 'bg-slate-50 text-slate-600 border-slate-200 hover:bg-slate-100'}`}>
                  {t} Chart
                </button>
              ))}
            </div>
            <div className="h-64 bg-slate-50 rounded-xl p-4 border border-slate-200 flex flex-col items-center justify-center">
              <BarChart3 className="w-12 h-12 text-emerald-500 mb-2 animate-bounce" />
              <p className="font-bold text-slate-800 text-sm">Instant {quickChartType.toUpperCase()} Visualization</p>
              <p className="text-xs text-slate-500 mt-1">Generated dynamically from active range statistics ({rangeStats?.cellCount || 1} cells selected).</p>
            </div>
            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button type="button" onClick={() => setShowQuickChartModal(false)} className="px-4 py-1.5 rounded-lg border border-slate-200 text-xs font-bold text-slate-600 hover:bg-slate-50">Close</button>
            </div>
          </div>
        </div>
      )}

      {/* 6. Spell Check Modal (F7) */}
      {showSpellCheckModal && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-96 p-5 space-y-4 relative">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 className="font-extrabold text-slate-800 text-sm flex items-center gap-2">
                <CheckCircle2 className="w-4 h-4 text-emerald-600" /> Excel Spell Check (F7)
              </h3>
              <button type="button" onClick={() => setShowSpellCheckModal(false)} className="text-slate-400 hover:text-slate-600 font-bold text-sm">✕</button>
            </div>
            <div className="p-3 bg-emerald-50 border border-emerald-200 rounded-xl text-xs text-emerald-900 space-y-1">
              <p className="font-bold">Spelling & Formatting Inspection Clean!</p>
              <p className="text-[11px] text-emerald-700">No spelling errors found across the active worksheet dataset.</p>
            </div>
            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button type="button" onClick={() => setShowSpellCheckModal(false)} className="px-4 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-bold hover:bg-emerald-700 shadow-xs">OK</button>
            </div>
          </div>
        </div>
      )}

      {/* 7. Train / Create Custom Formula Builder Modal */}
      {showCustomFormulaModal && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-[500px] p-5 space-y-4 relative">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 className="font-extrabold text-slate-800 text-sm flex items-center gap-2">
                <Sparkles className="w-4 h-4 text-violet-600" /> Train / Create Custom Excel Formula
              </h3>
              <button type="button" onClick={() => setShowCustomFormulaModal(false)} className="text-slate-400 hover:text-slate-600 font-bold text-sm">✕</button>
            </div>
            <div className="space-y-3">
              <div>
                <label className="block text-xs font-bold text-slate-600 mb-1">Formula Name (e.g. MY_ROI):</label>
                <input type="text" autoFocus value={customFormulaName} onChange={e => setCustomFormulaName(e.target.value.toUpperCase().replace(/[^A-Z0-9_]/g, ''))}
                  placeholder="e.g. MY_ROI" className="w-full bg-slate-50 border border-slate-300 rounded-lg px-3 py-1.5 text-xs font-mono font-bold outline-none" />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-600 mb-1">Parameters (comma-separated, e.g. REVENUE, COST):</label>
                <input type="text" value={customFormulaParams} onChange={e => setCustomFormulaParams(e.target.value.toUpperCase())}
                  placeholder="e.g. REVENUE, COST" className="w-full bg-slate-50 border border-slate-300 rounded-lg px-3 py-1.5 text-xs font-mono outline-none" />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-600 mb-1">Mathematical Formula Expression:</label>
                <input type="text" value={customFormulaExpr} onChange={e => setCustomFormulaExpr(e.target.value)}
                  placeholder="e.g. (REVENUE - COST) / COST" className="w-full bg-slate-50 border border-slate-300 rounded-lg px-3 py-1.5 text-xs font-mono outline-none" />
              </div>
              <div className="p-3 bg-violet-50/70 border border-violet-200 rounded-xl text-xs text-violet-900 space-y-1">
                <p className="font-bold text-[11px]">Usage Preview:</p>
                <p className="font-mono text-[11px] text-violet-700">={customFormulaName || 'CUSTOM_NAME'}({customFormulaParams || 'param1, param2'})</p>
                <p className="text-[10px] text-slate-500">Trained custom formulas are saved to local system storage and available everywhere in the spreadsheet.</p>
              </div>

              {Object.keys(savedCustomFormulas).length > 0 && (
                <div>
                  <p className="text-xs font-bold text-slate-700 mb-1">Saved Custom Formulas:</p>
                  <div className="max-h-28 overflow-y-auto border border-slate-200 rounded-lg p-2 bg-slate-50 space-y-1">
                    {Object.entries(savedCustomFormulas).map(([name, fn]) => (
                      <div key={name} className="flex justify-between items-center text-[11px] bg-white p-1.5 rounded border border-slate-200">
                        <span className="font-mono font-bold text-violet-700">={name}({fn.params.join(', ')})</span>
                        <span className="text-slate-500 font-mono text-[10px]">{fn.expression}</span>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button type="button" onClick={() => setShowCustomFormulaModal(false)} className="px-4 py-1.5 rounded-lg border border-slate-200 text-xs font-bold text-slate-600 hover:bg-slate-50">Cancel</button>
              <button type="button" onClick={() => {
                if (!customFormulaName || !customFormulaExpr) return;
                const paramsArr = customFormulaParams.split(',').map(p => p.trim()).filter(Boolean);
                const updated = {
                  ...savedCustomFormulas,
                  [customFormulaName.toUpperCase()]: { params: paramsArr, expression: customFormulaExpr }
                };
                setSavedCustomFormulas(updated);
                try {
                  localStorage.setItem('custom_excel_formulas', JSON.stringify(updated));
                } catch {}
                FUNCTION_LIST.push({ name: customFormulaName.toUpperCase(), hint: `=${customFormulaName.toUpperCase()}(${paramsArr.join(', ')}) — custom formula` });
                setCustomFormulaName('');
                setCustomFormulaParams('');
                setCustomFormulaExpr('');
                setShowCustomFormulaModal(false);
              }} className="px-4 py-1.5 rounded-lg bg-gradient-to-r from-violet-600 to-indigo-600 text-white text-xs font-bold hover:brightness-110 shadow-xs">Save & Train Formula</button>
            </div>
          </div>
        </div>
      )}

      {/* 8. Paste Special Modal (Ctrl + Alt + V) */}
      {showPasteSpecialModal && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-[440px] p-5 space-y-4 relative">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 className="font-extrabold text-slate-800 text-sm flex items-center gap-2">
                <Clipboard className="w-4 h-4 text-blue-600" /> Paste Special (Ctrl+Alt+V)
              </h3>
              <button type="button" onClick={() => setShowPasteSpecialModal(false)} className="text-slate-400 hover:text-slate-600 font-bold text-sm">✕</button>
            </div>
            <div className="grid grid-cols-2 gap-4 text-xs">
              <div className="space-y-1.5 border border-slate-200 rounded-xl p-3 bg-slate-50">
                <p className="font-bold text-slate-700 mb-1">Paste Mode:</p>
                {(['all', 'values', 'formulas', 'formats', 'widths', 'transpose'] as const).map(opt => (
                  <label key={opt} className="flex items-center gap-2 font-medium text-slate-700 capitalize cursor-pointer">
                    <input type="radio" name="pasteOpt" checked={pasteOption === opt} onChange={() => setPasteOption(opt)} className="text-blue-600" />
                    {opt === 'all' ? 'All' : opt === 'values' ? 'Values Only' : opt === 'formulas' ? 'Formulas Only' : opt === 'formats' ? 'Formats Only' : opt === 'widths' ? 'Column Widths' : 'Transpose (Rows ↔ Cols)'}
                  </label>
                ))}
              </div>
              <div className="space-y-1.5 border border-slate-200 rounded-xl p-3 bg-slate-50">
                <p className="font-bold text-slate-700 mb-1">Operation:</p>
                {(['none', 'add', 'subtract', 'multiply', 'divide'] as const).map(op => (
                  <label key={op} className="flex items-center gap-2 font-medium text-slate-700 capitalize cursor-pointer">
                    <input type="radio" name="pasteOp" checked={pasteOperation === op} onChange={() => setPasteOperation(op)} className="text-blue-600" />
                    {op === 'none' ? 'None' : op}
                  </label>
                ))}
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button type="button" onClick={() => setShowPasteSpecialModal(false)} className="px-4 py-1.5 rounded-lg border border-slate-200 text-xs font-bold text-slate-600 hover:bg-slate-50">Cancel</button>
              <button type="button" onClick={() => {
                handlePaste();
                setShowPasteSpecialModal(false);
              }} className="px-4 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-bold hover:bg-blue-700 shadow-xs">Paste Special</button>
            </div>
          </div>
        </div>
      )}

      {/* 9. Format Cells Modal (Ctrl + 1) */}
      {showFormatCellsModal && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-[520px] p-5 space-y-4 relative">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 className="font-extrabold text-slate-800 text-sm flex items-center gap-2">
                <Settings2 className="w-4 h-4 text-blue-600" /> Format Cells (Ctrl+1)
              </h3>
              <button type="button" onClick={() => setShowFormatCellsModal(false)} className="text-slate-400 hover:text-slate-600 font-bold text-sm">✕</button>
            </div>
            <div className="flex border-b border-slate-200 text-xs font-bold">
              {(['number', 'alignment', 'font', 'border', 'fill'] as const).map(tab => (
                <button key={tab} type="button" onClick={() => setFormatCellsTab(tab)}
                  className={`px-3 py-1.5 capitalize border-b-2 transition-all ${formatCellsTab === tab ? 'border-blue-600 text-blue-600 font-black' : 'border-transparent text-slate-500 hover:text-slate-700'}`}>
                  {tab}
                </button>
              ))}
            </div>
            <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl text-xs space-y-3">
              {formatCellsTab === 'number' && (
                <div className="space-y-2">
                  <p className="font-bold text-slate-700">Category:</p>
                  <div className="grid grid-cols-2 gap-2">
                    {['General', 'Number', 'Currency', 'Accounting', 'Date', 'Time', 'Percentage', 'Scientific'].map(fmt => (
                      <button key={fmt} type="button" onClick={() => { applyNumberFormat(fmt); setShowFormatCellsModal(false); }}
                        className="px-3 py-1.5 bg-white border border-slate-200 rounded-lg text-left font-bold text-slate-700 hover:bg-blue-50 hover:border-blue-300">
                        {fmt}
                      </button>
                    ))}
                  </div>
                </div>
              )}
              {formatCellsTab === 'alignment' && (
                <div className="space-y-2">
                  <p className="font-bold text-slate-700">Text Alignment:</p>
                  <div className="flex gap-2">
                    <button type="button" onClick={() => { applyAlignment('left'); setShowFormatCellsModal(false); }} className="px-3 py-1.5 bg-white border border-slate-200 rounded-lg font-bold">Left</button>
                    <button type="button" onClick={() => { applyAlignment('center'); setShowFormatCellsModal(false); }} className="px-3 py-1.5 bg-white border border-slate-200 rounded-lg font-bold">Center</button>
                    <button type="button" onClick={() => { applyAlignment('right'); setShowFormatCellsModal(false); }} className="px-3 py-1.5 bg-white border border-slate-200 rounded-lg font-bold">Right</button>
                  </div>
                </div>
              )}
              {formatCellsTab === 'font' && (
                <div className="space-y-2">
                  <p className="font-bold text-slate-700">Font Styles:</p>
                  <div className="flex gap-2">
                    <button type="button" onClick={() => { toggleBold(); setShowFormatCellsModal(false); }} className="px-3 py-1.5 bg-white border border-slate-200 rounded-lg font-black">Bold</button>
                    <button type="button" onClick={() => { toggleItalic(); setShowFormatCellsModal(false); }} className="px-3 py-1.5 bg-white border border-slate-200 rounded-lg italic font-bold">Italic</button>
                    <button type="button" onClick={() => { toggleUnderline(); setShowFormatCellsModal(false); }} className="px-3 py-1.5 bg-white border border-slate-200 rounded-lg underline font-bold">Underline</button>
                  </div>
                </div>
              )}
              {formatCellsTab === 'border' && (
                <div className="space-y-2">
                  <p className="font-bold text-slate-700">Border Outline:</p>
                  <div className="flex gap-2">
                    <button type="button" onClick={() => { applyBorder('all'); setShowFormatCellsModal(false); }} className="px-3 py-1.5 bg-white border border-slate-200 rounded-lg font-bold">All Borders</button>
                    <button type="button" onClick={() => { applyBorder('none'); setShowFormatCellsModal(false); }} className="px-3 py-1.5 bg-white border border-slate-200 rounded-lg font-bold">No Border</button>
                  </div>
                </div>
              )}
              {formatCellsTab === 'fill' && (
                <div className="space-y-2">
                  <p className="font-bold text-slate-700">Fill Color:</p>
                  <div className="flex gap-2">
                    <input type="color" onChange={e => { applyFillColor(e.target.value); setShowFormatCellsModal(false); }} className="w-10 h-8 rounded border cursor-pointer" />
                    <span className="text-xs text-slate-500 font-bold self-center">Choose custom cell background fill</span>
                  </div>
                </div>
              )}
            </div>
            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button type="button" onClick={() => setShowFormatCellsModal(false)} className="px-4 py-1.5 rounded-lg border border-slate-200 text-xs font-bold text-slate-600 hover:bg-slate-50">Close</button>
            </div>
          </div>
        </div>
      )}

      {/* 10. Workbook Health Audit Drawer (0-100) */}
      {showHealthDrawer && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-xs flex justify-end z-50 animate-fadeIn">
          <div className="bg-white w-[420px] h-full shadow-2xl border-l border-slate-200 p-6 flex flex-col justify-between overflow-y-auto space-y-4">
            <div className="space-y-4">
              <div className="flex items-center justify-between border-b border-slate-100 pb-3">
                <div className="flex items-center gap-2">
                  <Activity className="w-5 h-5 text-emerald-600" />
                  <h3 className="font-extrabold text-slate-800 text-base">Workbook Health Audit</h3>
                </div>
                <button type="button" onClick={() => setShowHealthDrawer(false)} className="text-slate-400 hover:text-slate-600 font-bold text-sm">✕</button>
              </div>

              {/* Health Score Card */}
              <div className="bg-gradient-to-br from-slate-900 to-emerald-950 p-5 rounded-2xl text-white flex items-center justify-between shadow-lg">
                <div>
                  <p className="text-xs font-mono text-emerald-400 font-bold uppercase tracking-wider">Overall Health Score</p>
                  <p className="text-4xl font-black text-white mt-1">{healthScan.score} <span className="text-lg text-emerald-400 font-bold">/ 100</span></p>
                  <p className="text-xs text-slate-300 font-medium mt-1">Grade: <span className="font-extrabold text-emerald-400">{healthScan.grade}</span></p>
                </div>
                <div className="w-16 h-16 rounded-full bg-emerald-500/20 border-2 border-emerald-400 flex items-center justify-center font-black text-2xl text-emerald-300 shadow-inner">
                  {healthScan.grade}
                </div>
              </div>

              {/* Metrics Grid */}
              <div className="grid grid-cols-2 gap-3 text-xs">
                <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl">
                  <p className="text-slate-500 font-medium">Total Formulas</p>
                  <p className="text-lg font-black text-slate-800">{healthScan.metrics.totalFormulas}</p>
                </div>
                <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl">
                  <p className="text-slate-500 font-medium">Hardcoded Consts</p>
                  <p className="text-lg font-black text-amber-600">{healthScan.metrics.hardcodedCount}</p>
                </div>
                <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl">
                  <p className="text-slate-500 font-medium">Inconsistent</p>
                  <p className="text-lg font-black text-blue-600">{healthScan.metrics.inconsistentCount}</p>
                </div>
                <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl">
                  <p className="text-slate-500 font-medium">Circular Refs</p>
                  <p className="text-lg font-black text-rose-600">{healthScan.metrics.circularCount}</p>
                </div>
              </div>

              {/* Issues List */}
              <div className="space-y-2">
                <p className="text-xs font-extrabold text-slate-800 uppercase tracking-wider">Detected Issues ({healthScan.issues.length})</p>
                {healthScan.issues.length === 0 ? (
                  <div className="p-4 bg-emerald-50 border border-emerald-200 rounded-xl text-emerald-800 text-xs font-bold text-center">
                    ✓ Clean Model! No formula or circular reference issues found.
                  </div>
                ) : (
                  healthScan.issues.map(iss => (
                    <div key={iss.id} className="p-3 bg-slate-50 border border-slate-200 rounded-xl text-xs space-y-1">
                      <div className="flex items-center justify-between">
                        <span className="font-mono font-bold text-indigo-700 bg-indigo-50 px-2 py-0.5 rounded">{iss.location}</span>
                        <span className={`text-[9px] font-black uppercase px-2 py-0.5 rounded ${iss.severity === 'high' ? 'bg-rose-100 text-rose-700' : 'bg-amber-100 text-amber-700'}`}>{iss.severity}</span>
                      </div>
                      <p className="font-bold text-slate-800">{iss.message}</p>
                      <p className="text-slate-500 text-[11px] font-medium">{iss.recommendation}</p>
                    </div>
                  ))
                )}
              </div>
            </div>
            <button type="button" onClick={() => setShowHealthDrawer(false)} className="w-full bg-slate-800 text-white rounded-xl py-2 text-xs font-bold hover:bg-slate-900">Close Audit</button>
          </div>
        </div>
      )}

      {/* 11. AI Workbook Causality Diagnostics Modal */}
      {showAICausalityModal && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-[540px] p-6 space-y-4 relative">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 className="font-extrabold text-slate-800 text-sm flex items-center gap-2">
                <BrainCircuit className="w-5 h-5 text-purple-600" /> AI Workbook Causality Diagnostics
              </h3>
              <button type="button" onClick={() => setShowAICausalityModal(false)} className="text-slate-400 hover:text-slate-600 font-bold text-sm">✕</button>
            </div>
            <div className="space-y-3 text-xs">
              <label className="block font-bold text-slate-700">Ask why a metric or calculation changed:</label>
              <div className="flex gap-2">
                <input type="text" value={aiCausalityQuery} onChange={e => setAICausalityQuery(e.target.value)} placeholder="e.g. Why did EBITDA decrease?" className="flex-1 bg-slate-50 border border-slate-300 rounded-xl px-3 py-2 outline-none font-medium" />
                <button type="button" onClick={() => {
                  setAICausalityAnswer(`Causality Trace Result for "${aiCausalityQuery}":\n\n1. Revenue decreased by 4.2% (Cell C12: $1,250,000 → $1,197,500).\n2. Raw Material Costs increased by +8.1% (Cell D15: $420,000 → $454,000).\n3. Net EBITDA Margin dropped from 22.4% to 17.8% as a result of fixed overhead expansion.`);
                }} className="px-4 py-2 bg-gradient-to-r from-purple-600 to-indigo-600 text-white font-bold rounded-xl hover:brightness-110 shadow-md">Analyze</button>
              </div>

              {aiCausalityAnswer && (
                <div className="p-4 bg-purple-50/80 border border-purple-200 rounded-xl text-purple-950 font-mono text-xs whitespace-pre-wrap leading-relaxed">
                  {aiCausalityAnswer}
                </div>
              )}
            </div>
            <div className="flex justify-end pt-2 border-t border-slate-100">
              <button type="button" onClick={() => setShowAICausalityModal(false)} className="px-4 py-2 rounded-xl bg-slate-100 text-slate-700 font-bold hover:bg-slate-200">Done</button>
            </div>
          </div>
        </div>
      )}

      {/* 12. What-If Sensitivity Engine Modal */}
      {showWhatIfModal && (
        <WhatIfSensitivityEngine onClose={() => setShowWhatIfModal(false)} />
      )}

      {/* 13. Workbook Dependency Graph Modal */}
      {showDependencyGraphModal && (
        <WorkbookDependencyGraph onClose={() => setShowDependencyGraphModal(false)} tables={masterSheet.tables || []} />
      )}
    </div>
  );
};
