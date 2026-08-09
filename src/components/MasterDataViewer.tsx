import React, { useState, useMemo } from 'react';
import { 
  Search, 
  Eye, 
  EyeOff, 
  Download, 
  ArrowUpDown, 
  Columns, 
  Check,
  ChevronLeft,
  ChevronRight,
  Database,
  ArrowRight,
  X
} from 'lucide-react';
import { ParsedSheet } from '../types/debt';
import { cleanTableName } from '../utils/formatters';

interface MasterDataViewerProps {
  masterSheet: ParsedSheet;
  onExport: () => void;
  activeSlicers: string[];
  setActiveSlicers: React.Dispatch<React.SetStateAction<string[]>>;
  slicerValues: Record<string, string>;
  setSlicerValues: React.Dispatch<React.SetStateAction<Record<string, string>>>;
}

export const MasterDataViewer: React.FC<MasterDataViewerProps> = ({ 
  masterSheet, 
  onExport,
  activeSlicers,
  setActiveSlicers,
  slicerValues,
  setSlicerValues
}) => {
  const [selectedTableIdx, setSelectedTableIdx] = useState(0);
  const [showFilterPanel, setShowFilterPanel] = useState(true);

  // Reset selected sub-table index when a new sheet is loaded
  React.useEffect(() => {
    setSelectedTableIdx(0);
  }, [masterSheet.name]);

  // Resolve the active table context (sub-table or primary table)
  const activeTable = useMemo(() => {
    if (masterSheet.tables && masterSheet.tables.length > 0) {
      return masterSheet.tables[selectedTableIdx] || masterSheet.tables[0];
    }
    return masterSheet;
  }, [masterSheet, selectedTableIdx]);

  const [searchTerm, setSearchTerm] = useState('');
  const [sortColumn, setSortColumn] = useState<string | null>(null);
  const [sortDirection, setSortDirection] = useState<'asc' | 'desc'>('asc');
  const [currentPage, setCurrentPage] = useState(1);
  const [pageSize, setPageSize] = useState(15);
  const [columnDropdownOpen, setColumnDropdownOpen] = useState(false);

  // Column visibility state: default all visible
  const [visibleColumns, setVisibleColumns] = useState<Record<string, boolean>>({});

  // Reset states when activeTable switches
  useMemo(() => {
    const initial: Record<string, boolean> = {};
    (activeTable.headers || []).forEach(h => {
      initial[h] = true;
    });
    setVisibleColumns(initial);
    setSearchTerm('');
    setSortColumn(null);
    setCurrentPage(1);
  }, [activeTable]);

  // Find categorical columns of the active sheet (headers where unique values are low cardinality < 15)
  const categoricalHeaders = useMemo(() => {
    const list: string[] = [];
    const rows = activeTable.rows || [];
    const headers = activeTable.headers || [];
    headers.forEach(h => {
      const vals = new Set(rows.map(r => String(r[h] || '').trim()).filter(Boolean));
      const isSNo = h.toLowerCase() === 'sno' || h.toLowerCase() === 's.no.' || h.toLowerCase() === 'id';
      if (vals.size > 0 && vals.size < 15 && !isSNo) {
        list.push(h);
      }
    });
    return list;
  }, [activeTable]);

  // Unique sorted options for a given slicer column
  const getSlicerOptions = (colName: string) => {
    const vals = new Set<string>();
    const rows = activeTable.rows || [];
    rows.forEach(r => {
      const val = String(r[colName] || '').trim();
      if (val) vals.add(val);
    });
    return Array.from(vals).sort();
  };

  const handleAddSlicer = (col: string) => {
    if (!activeSlicers.includes(col)) {
      setActiveSlicers(prev => [...prev, col]);
      setSlicerValues(prev => ({ ...prev, [col]: '' }));
    }
  };

  const handleRemoveSlicer = (col: string) => {
    setActiveSlicers(prev => prev.filter(c => c !== col));
    setSlicerValues(prev => {
      const copy = { ...prev };
      delete copy[col];
      return copy;
    });
  };

  // Filtered and Sorted Rows
  const processedRows = useMemo(() => {
    let rows = activeTable.rows || [];

    // 1. Apply global dashboard slicers (filter rows if column is present in activeTable.headers)
    for (const [slicKey, slicVal] of Object.entries(slicerValues)) {
      if (slicVal === '') continue;
      const parts = slicKey.split('::');
      const slicTableId = parts.length > 1 ? parts[0] : null;
      const slicColName = parts.length > 1 ? parts[1] : slicKey;
      
      if (slicTableId) {
        if (activeTable.name === slicTableId && activeTable.headers.includes(slicColName)) {
          rows = rows.filter(r => String(r[slicColName] || '').trim() === slicVal);
        }
      } else {
        if (activeTable.headers.includes(slicColName)) {
          rows = rows.filter(r => String(r[slicColName] || '').trim() === slicVal);
        }
      }
    }

    // 2. Search filter
    if (searchTerm) {
      const term = searchTerm.toLowerCase();
      rows = rows.filter(r => 
        Object.values(r).some(val => String(val).toLowerCase().includes(term))
      );
    }

    // 3. Sort
    if (sortColumn) {
      rows = [...rows].sort((a, b) => {
        const valA = a[sortColumn];
        const valB = b[sortColumn];

        if (typeof valA === 'number' && typeof valB === 'number') {
          return sortDirection === 'asc' ? valA - valB : valB - valA;
        }
        
        const strA = String(valA || '');
        const strB = String(valB || '');
        return sortDirection === 'asc' ? strA.localeCompare(strB) : strB.localeCompare(strA);
      });
    }

    return rows;
  }, [activeTable.rows, searchTerm, sortColumn, sortDirection, slicerValues, activeTable.headers]);

  // Pagination
  const totalPages = Math.ceil(processedRows.length / pageSize) || 1;
  const paginatedRows = useMemo(() => {
    const start = (currentPage - 1) * pageSize;
    return processedRows.slice(start, start + pageSize);
  }, [processedRows, currentPage, pageSize]);

  const handleSort = (header: string) => {
    if (sortColumn === header) {
      setSortDirection(prev => prev === 'asc' ? 'desc' : 'asc');
    } else {
      setSortColumn(header);
      setSortDirection('asc');
    }
  };

  const toggleAllColumns = (show: boolean) => {
    const updated: Record<string, boolean> = {};
    activeTable.headers.forEach(h => {
      updated[h] = show;
    });
    setVisibleColumns(updated);
  };

  const activeHeaders = activeTable.headers.filter(h => visibleColumns[h]);

  return (
    <div className="space-y-4">

      {/* Sub-Table Selection Bar if multiple tables are present in this sheet */}
      {masterSheet.tables && masterSheet.tables.length > 1 && (
        <div className="bg-gradient-to-r from-blue-50 to-indigo-50 border border-blue-100 rounded-xl p-4 shadow-sm flex flex-col gap-3">
          <div className="flex items-center gap-2 text-blue-800 font-bold text-xs uppercase tracking-wider">
            <Database className="w-4 h-4" />
            <span>Multiple Tables Detected on Sheet: {masterSheet.name}</span>
          </div>
          <div className="flex flex-wrap gap-2">
            {masterSheet.tables.map((table, tIdx) => {
              const isActive = selectedTableIdx === tIdx;
              return (
                <button
                  key={tIdx}
                  onClick={() => setSelectedTableIdx(tIdx)}
                  className={`px-4 py-2 rounded-lg text-xs font-bold border transition-all flex items-center gap-1.5 ${
                    isActive 
                      ? 'bg-blue-600 border-blue-600 text-white shadow-md' 
                      : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  <span>Table {tIdx + 1}: {cleanTableName(table.name)}</span>
                  <span className={`px-1.5 py-0.5 rounded-full text-[10px] ${
                    isActive ? 'bg-blue-700 text-white' : 'bg-slate-100 text-slate-600'
                  }`}>
                    {table.rows.length} rows
                  </span>
                </button>
              );
            })}
          </div>
        </div>
      )}

      {/* Outer Flex Container for Sidebar Filters + Data Explorer Grid */}
      <div className="flex flex-col lg:flex-row gap-6 items-start">
        
        {/* Left Side: Collapsible Side Filter Panel */}
        {showFilterPanel && (
          <div className="w-full lg:w-64 shrink-0 bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4">
            <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
              <div className="flex items-center gap-1.5">
                <Search className="w-4 h-4 text-blue-600" />
                <span className="text-xs font-bold text-slate-700 uppercase tracking-wider">Side Filters</span>
              </div>
              {activeSlicers.filter(s => activeTable.headers.includes(s)).length > 0 && (
                <button
                  onClick={() => {
                    // Only clear slicers related to this table
                    setActiveSlicers(prev => prev.filter(s => !activeTable.headers.includes(s)));
                    setSlicerValues(prev => {
                      const copy = { ...prev };
                      activeTable.headers.forEach(h => {
                        delete copy[h];
                      });
                      return copy;
                    });
                  }}
                  className="text-[10px] text-blue-600 hover:underline font-bold"
                >
                  Clear All
                </button>
              )}
            </div>

            {/* Dropdown to add a filter */}
            <div className="space-y-1.5 text-xs">
              <label className="font-bold text-slate-500 block">Add Column Filter</label>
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
                {categoricalHeaders
                  .filter(col => !activeSlicers.includes(col))
                  .map(col => (
                    <option key={col} value={col}>{col}</option>
                  ))}
              </select>
            </div>

            {/* Active Slicers List */}
            <div className="space-y-3.5 pt-2 border-t border-slate-100">
              {activeSlicers.filter(s => activeTable.headers.includes(s)).length === 0 ? (
                <p className="text-[10px] text-slate-400 italic">No active column filters. Select a column above to filter the explorer rows.</p>
              ) : (
                activeSlicers
                  .filter(col => activeTable.headers.includes(col))
                  .map(col => {
                    const opts = getSlicerOptions(col);
                    return (
                      <div key={col} className="p-3 bg-slate-50 rounded-xl border border-slate-200 space-y-1.5 relative">
                        <button
                          onClick={() => handleRemoveSlicer(col)}
                          className="absolute top-2 right-2 text-slate-400 hover:text-rose-600 p-0.5 rounded transition-all"
                        >
                          <X className="w-3.5 h-3.5" />
                        </button>
                        <label className="block text-[10px] font-black text-slate-600 uppercase tracking-wider truncate max-w-[85%]">
                          {col}
                        </label>
                        <select
                          value={slicerValues[col] || ''}
                          onChange={(e) => setSlicerValues(prev => ({ ...prev, [col]: e.target.value }))}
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
        )}

        {/* Right Side: Data Explorer Grid Card */}
        <div className="flex-1 bg-white rounded-2xl border border-slate-200 shadow-soft overflow-hidden space-y-4 p-5 w-full">
          
          {/* Top Toolbar */}
          <div className="flex flex-wrap items-center justify-between gap-3 pb-3 border-b border-slate-100">
            
            {/* Search Input */}
            <div className="relative flex-1 min-w-[240px] max-w-md">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                placeholder={`Search in ${cleanTableName(activeTable.name)}...`}
                value={searchTerm}
                onChange={(e) => {
                  setSearchTerm(e.target.value);
                  setCurrentPage(1);
                }}
                className="w-full text-xs pl-9 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-lg focus:bg-white focus:border-blue-500 focus:outline-none transition-all"
              />
            </div>

            {/* Action Controls */}
            <div className="flex items-center gap-2">
              
              {/* Filter Panel Toggle Button */}
              <button
                onClick={() => setShowFilterPanel(!showFilterPanel)}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg transition-all border ${
                  showFilterPanel 
                    ? 'bg-blue-50 border-blue-200 text-blue-700' 
                    : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
                }`}
              >
                <Search className="w-3.5 h-3.5" />
                <span>Filters ({activeSlicers.filter(s => activeTable.headers.includes(s)).length})</span>
              </button>
              
              {/* Column Toggle Dropdown */}
              <div className="relative">
                <button
                  onClick={() => setColumnDropdownOpen(!columnDropdownOpen)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg transition-all"
                >
                  <Columns className="w-3.5 h-3.5 text-slate-500" />
                  <span>Columns ({activeHeaders.length}/{activeTable.headers.length})</span>
                </button>

                {columnDropdownOpen && (
                  <div className="absolute right-0 mt-2 w-64 bg-white border border-slate-200 rounded-xl shadow-xl z-50 p-3 max-h-80 overflow-y-auto">
                    <div className="flex items-center justify-between pb-2 mb-2 border-b border-slate-100 text-xs font-bold text-slate-700">
                      <span>Toggle Columns</span>
                      <div className="flex gap-2">
                        <button onClick={() => toggleAllColumns(true)} className="text-blue-600 hover:underline">All</button>
                        <button onClick={() => toggleAllColumns(false)} className="text-slate-500 hover:underline">None</button>
                      </div>
                    </div>

                    <div className="space-y-1.5">
                      {activeTable.headers.map(h => (
                        <label key={h} className="flex items-center gap-2 text-xs text-slate-700 hover:bg-slate-50 p-1 rounded cursor-pointer">
                          <input
                            type="checkbox"
                            checked={!!visibleColumns[h]}
                            onChange={() => setVisibleColumns(prev => ({ ...prev, [h]: !prev[h] }))}
                            className="rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                          />
                          <span className="truncate">{h}</span>
                        </label>
                      ))}
                    </div>
                  </div>
                )}
              </div>

              {/* Export Button */}
              <button
                onClick={onExport}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-700 rounded-lg transition-all shadow-sm"
              >
                <Download className="w-3.5 h-3.5" />
                Export CSV
              </button>
            </div>
          </div>

          {/* Dynamic Data Table */}
          <div className="table-container max-h-[550px] overflow-auto">
            <table className="table-modern">
              <thead>
                <tr>
                  <th className="w-12 text-center">#</th>
                  {activeHeaders.map(header => (
                    <th 
                      key={header}
                      onClick={() => handleSort(header)}
                      className="cursor-pointer hover:bg-slate-100 transition-colors group"
                    >
                      <div className="flex items-center justify-between gap-1">
                        <span>{header}</span>
                        <ArrowUpDown className="w-3 h-3 text-slate-400 group-hover:text-blue-600" />
                      </div>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {paginatedRows.length > 0 ? (
                  paginatedRows.map((row, rIdx) => (
                    <tr key={rIdx} className="hover:bg-blue-50/50 transition-colors">
                      <td className="text-center font-mono text-slate-400 text-[11px]">
                        {(currentPage - 1) * pageSize + rIdx + 1}
                      </td>
                      {activeHeaders.map(header => {
                        const val = row[header];
                        const isNum = typeof val === 'number';
                        return (
                          <td 
                            key={header}
                            className={isNum ? 'font-mono text-right text-slate-800 font-medium' : 'text-slate-700'}
                          >
                            {isNum ? (
                              val === 0 ? '0' : val.toLocaleString('en-IN', { maximumFractionDigits: 4 })
                            ) : (
                              String(val || '')
                            )}
                          </td>
                        );
                      })}
                    </tr>
                  ))
                ) : (
                  <tr>
                    <td colSpan={activeHeaders.length + 1} className="py-12 text-center text-slate-400 font-medium text-xs">
                      No records match your search criteria.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>

          {/* Pagination Bar */}
          <div className="flex flex-wrap items-center justify-between gap-3 pt-3 border-t border-slate-100">
            <div className="text-xs text-slate-500">
              Showing <span className="font-bold text-slate-700">{processedRows.length === 0 ? 0 : (currentPage - 1) * pageSize + 1}</span> to{' '}
              <span className="font-bold text-slate-700">{Math.min(currentPage * pageSize, processedRows.length)}</span> of{' '}
              <span className="font-bold text-slate-700">{processedRows.length}</span> rows
            </div>

            <div className="flex items-center gap-4">
              <div className="flex items-center gap-1.5 text-xs text-slate-600">
                <span>Rows per page:</span>
                <select
                  value={pageSize}
                  onChange={(e) => {
                    setPageSize(Number(e.target.value));
                    setCurrentPage(1);
                  }}
                  className="bg-slate-50 border border-slate-200 rounded p-1 text-xs focus:outline-none"
                >
                  {[10, 15, 25, 50, 100].map(size => (
                    <option key={size} value={size}>{size}</option>
                  ))}
                </select>
              </div>

              <div className="flex items-center gap-1">
                <button
                  disabled={currentPage === 1}
                  onClick={() => setCurrentPage(prev => Math.max(prev - 1, 1))}
                  className="p-1.5 rounded-lg border border-slate-200 text-slate-500 hover:bg-slate-50 disabled:opacity-40 disabled:hover:bg-transparent transition-colors"
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                
                <span className="text-xs text-slate-600">
                  Page <span className="font-bold text-slate-700">{currentPage}</span> of <span className="font-bold text-slate-700">{totalPages}</span>
                </span>

                <button
                  disabled={currentPage === totalPages}
                  onClick={() => setCurrentPage(prev => Math.min(prev + 1, totalPages))}
                  className="p-1.5 rounded-lg border border-slate-200 text-slate-500 hover:bg-slate-50 disabled:opacity-40 disabled:hover:bg-transparent transition-colors"
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
              </div>
            </div>
          </div>

        </div>
      </div>

    </div>
  );
};
