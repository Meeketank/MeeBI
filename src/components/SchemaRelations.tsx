import React, { useMemo } from 'react';
import { Link2, Sparkles, HelpCircle, Database, CheckCircle2, AlertCircle, BarChart3, HelpCircle as HelpIcon, Network, ArrowRight } from 'lucide-react';
import { ParsedDebtData, ParsedSheet } from '../types/debt';

interface SchemaRelationsProps {
  debtData: ParsedDebtData;
  allSheets: ParsedSheet[];
}

export const SchemaRelations: React.FC<SchemaRelationsProps> = ({ debtData, allSheets }) => {
  
  // 1. Analyze and map schema relationships dynamically
  const analysis = useMemo(() => {
    const sheetsInfo = allSheets.map(sheet => {
      const rowCount = sheet.rows.length;
      const colCount = sheet.headers.length;
      const numericCols = sheet.headers.filter(h => {
        const sample = sheet.rows.find(r => r[h] !== undefined && r[h] !== null && r[h] !== 0);
        return typeof (sample ? sample[h] : null) === 'number';
      });
      const categoricalCols = sheet.headers.filter(h => !numericCols.includes(h));

      return {
        name: sheet.name,
        rowCount,
        colCount,
        numericCols,
        categoricalCols,
        headers: sheet.headers
      };
    });

    // Find links between sheets based on common column headers
    const links: { source: string; target: string; commonField: string }[] = [];
    for (let i = 0; i < sheetsInfo.length; i++) {
      for (let j = i + 1; j < sheetsInfo.length; j++) {
        const s1 = sheetsInfo[i];
        const s2 = sheetsInfo[j];
        
        // Find common fields (case insensitive, space insensitive)
        s1.headers.forEach(h1 => {
          const cleanH1 = h1.toLowerCase().replace(/[^a-z0-9]/g, '');
          s2.headers.forEach(h2 => {
            const cleanH2 = h2.toLowerCase().replace(/[^a-z0-9]/g, '');
            if (cleanH1 === cleanH2 && cleanH1.length > 2 && !cleanH1.includes('column') && !cleanH1.includes('unnamed')) {
              links.push({
                source: s1.name,
                target: s2.name,
                commonField: h1 // Show original header
              });
            }
          });
        });
      }
    }

    // Determine the Primary "Fact" Table (highest row count and metric count)
    let factTable = sheetsInfo[0]?.name || 'None';
    let maxFactScore = -1;
    sheetsInfo.forEach(s => {
      const score = s.rowCount * 2 + s.numericCols.length * 5;
      if (score > maxFactScore) {
        maxFactScore = score;
        factTable = s.name;
      }
    });

    // Dimension tables are others
    const dimTables = sheetsInfo.filter(s => s.name !== factTable).map(s => s.name);

    return {
      sheetsInfo,
      links,
      factTable,
      dimTables
    };
  }, [allSheets]);

  return (
    <div className="space-y-6">

      {/* Intro Header */}
      <div className="bg-gradient-to-r from-blue-700 via-indigo-700 to-purple-800 rounded-3xl p-6 text-white shadow-xl space-y-3">
        <div className="flex items-center gap-3">
          <div className="p-2.5 bg-white/10 rounded-2xl">
            <Network className="w-6 h-6" />
          </div>
          <div>
            <h2 className="text-xl font-black tracking-tight">Active Schema Relations & ERD</h2>
            <p className="text-xs text-indigo-100 mt-0.5">
              PowerBI-grade dynamic relation mapper. Auto-detects keys, fact/dimension structures, and connects sheets in real-time.
            </p>
          </div>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">

        {/* Column 1 & 2: ERD Diagram & Table Details */}
        <div className="lg:col-span-2 space-y-6">
          
          {/* Dynamic ERD Visualizer */}
          <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-soft space-y-4">
            <div className="flex items-center justify-between pb-3 border-b border-slate-100">
              <h3 className="text-sm font-bold text-slate-800 flex items-center gap-1.5">
                <Link2 className="w-4 h-4 text-blue-600" />
                <span>Interactive Entity Relationship Diagram (ERD)</span>
              </h3>
              <span className="text-[10px] bg-emerald-50 text-emerald-700 font-bold uppercase px-2 py-0.5 rounded-full">
                Active Relation State
              </span>
            </div>

            <div className="bg-slate-50 border border-slate-200/60 rounded-xl p-6 min-h-[280px] flex flex-wrap items-center justify-center gap-12 relative overflow-hidden">
              
              {analysis.sheetsInfo.map(sheet => {
                const isFact = sheet.name === analysis.factTable;
                return (
                  <div 
                    key={sheet.name} 
                    className={`min-w-[190px] bg-white border rounded-xl shadow-md p-4 transition-all z-10 hover:scale-[1.02] ${
                      isFact ? 'border-blue-500 ring-2 ring-blue-500/10' : 'border-slate-200'
                    }`}
                  >
                    {/* Header */}
                    <div className={`pb-2 mb-2 border-b text-xs font-extrabold flex items-center justify-between ${
                      isFact ? 'border-blue-100 text-blue-800' : 'border-slate-100 text-slate-800'
                    }`}>
                      <div className="flex items-center gap-1">
                        <Database className="w-3.5 h-3.5" />
                        <span className="truncate max-w-[110px]">{sheet.name}</span>
                      </div>
                      <span className={`px-1.5 py-0.5 rounded text-[8px] uppercase tracking-wider font-bold ${
                        isFact ? 'bg-blue-100 text-blue-700' : 'bg-slate-100 text-slate-600'
                      }`}>
                        {isFact ? 'Fact' : 'Dim'}
                      </span>
                    </div>

                    {/* Columns List Preview */}
                    <div className="space-y-1 text-[10px] text-slate-600">
                      {sheet.headers.slice(0, 5).map(header => {
                        const isKey = analysis.links.some(l => l.commonField === header && (l.source === sheet.name || l.target === sheet.name));
                        return (
                          <div key={header} className="flex items-center justify-between gap-1">
                            <span className={`truncate ${isKey ? 'font-bold text-blue-700' : ''}`} title={header}>
                              {header}
                            </span>
                            {isKey && (
                              <span className="text-[8px] bg-blue-50 text-blue-600 font-extrabold px-1 rounded">FK</span>
                            )}
                          </div>
                        );
                      })}
                      {sheet.headers.length > 5 && (
                        <div className="text-[9px] text-slate-400 italic mt-0.5 text-center">
                          + {sheet.headers.length - 5} more columns
                        </div>
                      )}
                    </div>
                  </div>
                );
              })}

            </div>

            {/* List of Relationships discovered */}
            {analysis.links.length > 0 ? (
              <div className="space-y-2">
                <h4 className="text-[11px] font-bold text-slate-400 uppercase tracking-wider">Detected Joins & Links</h4>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                  {analysis.links.map((link, idx) => (
                    <div key={idx} className="p-3 bg-slate-50 border border-slate-200 rounded-xl flex items-center justify-between text-xs text-slate-700">
                      <div className="flex items-center gap-1.5 font-bold">
                        <span className="text-blue-700">{link.source}</span>
                        <ArrowRight className="w-3 h-3 text-slate-400" />
                        <span className="text-indigo-700">{link.target}</span>
                      </div>
                      <div className="bg-white border border-slate-200 rounded px-2 py-0.5 text-[10px] font-mono font-semibold text-slate-600">
                        on {link.commonField}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            ) : (
              <div className="p-3.5 bg-amber-50 border border-amber-200 rounded-xl text-xs text-amber-700 flex items-center gap-2">
                <AlertCircle className="w-4 h-4" />
                <span>No common column keys detected across sheets. Try uploading a sheet with aligned company or lender columns.</span>
              </div>
            )}

          </div>

          {/* Details of Column Analysis */}
          <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-soft space-y-4">
            <h3 className="text-sm font-bold text-slate-800 flex items-center gap-2">
              <Database className="w-4 h-4 text-indigo-600" />
              <span>Workbook Columns & Measures Directory</span>
            </h3>

            <div className="space-y-4">
              {analysis.sheetsInfo.map(sheet => (
                <div key={sheet.name} className="border border-slate-100 rounded-xl p-4 space-y-2.5">
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-extrabold text-slate-800">{sheet.name} Table ({sheet.rowCount} rows)</span>
                    <span className="text-[10px] text-slate-500">{sheet.colCount} Columns</span>
                  </div>
                  
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
                    <div>
                      <span className="block text-[10px] font-bold text-slate-400 uppercase mb-1">Numerical Measures (Aggregates)</span>
                      <div className="flex flex-wrap gap-1">
                        {sheet.numericCols.length > 0 ? (
                          sheet.numericCols.map(c => (
                            <span key={c} className="bg-emerald-50 text-emerald-800 text-[10px] px-2 py-0.5 rounded-md font-medium border border-emerald-100">
                              {c}
                            </span>
                          ))
                        ) : (
                          <span className="text-slate-400 italic">None</span>
                        )}
                      </div>
                    </div>

                    <div>
                      <span className="block text-[10px] font-bold text-slate-400 uppercase mb-1">Categorical Attributes</span>
                      <div className="flex flex-wrap gap-1">
                        {sheet.categoricalCols.length > 0 ? (
                          sheet.categoricalCols.map(c => (
                            <span key={c} className="bg-blue-50 text-blue-800 text-[10px] px-2 py-0.5 rounded-md font-medium border border-blue-100">
                              {c}
                            </span>
                          ))
                        ) : (
                          <span className="text-slate-400 italic">None</span>
                        )}
                      </div>
                    </div>
                  </div>
                </div>
              ))}
            </div>

          </div>

        </div>

        {/* Column 3: AI Insights & Recommendations */}
        <div className="space-y-6">

          {/* Key Metrics Indicators */}
          <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-soft space-y-4">
            <h3 className="text-sm font-bold text-slate-800 flex items-center gap-1.5">
              <Sparkles className="w-4 h-4 text-purple-600" />
              <span>Key Indicator Analysis</span>
            </h3>

            <div className="space-y-3">
              <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl space-y-1">
                <span className="text-[10px] font-bold text-slate-400 uppercase">Primary Data Model (Fact Table)</span>
                <p className="text-xs font-extrabold text-blue-900">{analysis.factTable}</p>
                <p className="text-[10px] text-slate-500 mt-1">
                  Holds core transactional records and quantitative parameters. All filters apply downward from this context.
                </p>
              </div>

              <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl space-y-1">
                <span className="text-[10px] font-bold text-slate-400 uppercase">Dimension Tables (Attributes)</span>
                <p className="text-xs font-bold text-indigo-900">
                  {analysis.dimTables.length > 0 ? analysis.dimTables.join(', ') : 'None'}
                </p>
                <p className="text-[10px] text-slate-500 mt-1">
                  Contain static reference properties (lenders list, repayment boundaries) linked dynamically.
                </p>
              </div>

              <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl space-y-1">
                <span className="text-[10px] font-bold text-slate-400 uppercase">Discovered Core Indicators</span>
                <ul className="text-[11px] text-slate-700 space-y-1 list-disc pl-4 mt-1 font-medium">
                  {allSheets.some(s => s.name.toLowerCase().includes('master')) && (
                    <li>Outstanding Balances (`Base O/s`, `Current O/s`)</li>
                  )}
                  {allSheets.some(s => s.name.toLowerCase().includes('master')) && (
                    <li>Weighted Interest rates (`WAIR`, `ROI`)</li>
                  )}
                  {allSheets.some(s => s.name.toLowerCase().includes('repay')) && (
                    <li>Repayment Retirement cashflows</li>
                  )}
                </ul>
              </div>
            </div>
          </div>

          {/* Join recommendations */}
          <div className="bg-gradient-to-br from-indigo-900 to-slate-900 rounded-2xl p-5 text-white shadow-lg space-y-4">
            <h3 className="text-xs font-black uppercase tracking-wider text-indigo-200">
              PowerBI Schema Insights
            </h3>

            <div className="space-y-3.5 text-xs">
              <div className="space-y-1">
                <span className="font-bold text-white block"> Lenders Consolidated View</span>
                <p className="text-slate-300 text-[11px]">
                  Join <span className="font-semibold text-indigo-200">{analysis.factTable}</span> and <span className="font-semibold text-indigo-200">Category Master</span> on the shared key column to align facility definitions with bank classifications.
                </p>
              </div>

              <div className="space-y-1">
                <span className="font-bold text-white block">Cashflow Retirement Forecast</span>
                <p className="text-slate-300 text-[11px]">
                  Connecting transactional balances with chronological repayment dates allows you to predict liquidity requirements by fiscal year bounds.
                </p>
              </div>

              <div className="space-y-1">
                <span className="font-bold text-white block">Multi-Table Layout Flexibility</span>
                <p className="text-slate-300 text-[11px]">
                  Side-by-side or stacked tables in custom sheets are parsed as distinct relational entities automatically—no hardcoding required.
                </p>
              </div>
            </div>
          </div>

        </div>

      </div>

    </div>
  );
};
