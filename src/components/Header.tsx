import React from 'react';
import { 
  Building2, 
  BarChart3, 
  Table2, 
  CalendarRange, 
  Grid, 
  Layers, 
  Upload, 
  Download, 
  FileSpreadsheet,
  Network
} from 'lucide-react';
import { ParsedDebtData, ParsedSheet } from '../types/debt';

interface HeaderProps {
  debtData: ParsedDebtData;
  allSheets: ParsedSheet[];
  activeSheetName: string;
  setActiveSheetName: (name: string) => void;
  activeTab: string;
  setActiveTab: (tab: string) => void;
  onOpenUploadModal: () => void;
  onExportCurrentView: () => void;
}

export const Header: React.FC<HeaderProps> = ({
  debtData,
  allSheets,
  activeSheetName,
  setActiveSheetName,
  activeTab,
  setActiveTab,
  onOpenUploadModal,
  onExportCurrentView
}) => {
  
  // Check if it looks like a Debt MIS workbook
  const isDebtMIS = React.useMemo(() => {
    if (!debtData || !debtData.Master) return false;
    const master = debtData.Master;
    const debtKeywords = ['currentos', 'baseos', 'outstanding', 'sanctioned', 'lender', 'bank', 'institution'];
    return master.headers.some(h => {
      const clean = h.toLowerCase().replace(/[^a-z0-9]/g, '');
      return debtKeywords.some(kw => clean.includes(kw));
    });
  }, [debtData]);

  // Build tabs dynamically. 
  // Tab 1: Executive Dashboard (only if Debt MIS workbook)
  // Followed by dynamically discovered workbook sheet tabs
  // Followed by Pivot Analytics
  const tabs: { id: string; label: string; icon: any }[] = [];
  if (isDebtMIS) {
    tabs.push({ id: 'overview', label: 'Executive Dashboard', icon: BarChart3 });
  }

  allSheets.forEach(s => {
    let label = s.name;
    let icon = Table2;
    const cleanName = s.name.toLowerCase().replace(/[^a-z0-9]/g, '');

    if (cleanName.includes('master') || cleanName.includes('mis')) {
      label = `Master Data (${s.rows.length})`;
      icon = Table2;
    } else if (cleanName.includes('repay')) {
      label = 'Repayment Schedule';
      icon = CalendarRange;
    } else if (cleanName.includes('input')) {
      label = 'Category Master';
      icon = Layers;
    }

    tabs.push({
      id: `sheet-${s.name}`,
      label,
      icon
    });
  });

  tabs.push({ id: 'pivot', label: 'Pivot Analytics', icon: Grid });

  return (
    <header className="bg-white border-b border-slate-200 sticky top-0 z-30 shadow-sm">
      {/* Top Banner */}
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 pt-4 pb-3 flex flex-wrap items-center justify-between gap-4">
        
        {/* Title & File Info */}
        <div className="flex items-center gap-3.5">
          <div className="p-2.5 bg-blue-600 text-white rounded-xl shadow-md shadow-blue-500/20">
            <Building2 className="w-6 h-6" />
          </div>
          <div>
            <div className="flex items-center gap-2">
              <h1 className="text-xl font-bold text-slate-900 tracking-tight">Debt Analytics System</h1>
              <span className="badge badge-emerald flex items-center gap-1">
                <FileSpreadsheet className="w-3.5 h-3.5" />
                {debtData.fileName}
              </span>
            </div>
            <p className="text-xs text-slate-500 font-medium flex items-center gap-2 mt-0.5">
              <span>Updated: {debtData.lastUpdated}</span>
              <span>•</span>
              <span>{allSheets.length} Sheets Loaded</span>
            </p>
          </div>
        </div>

        {/* Header Action Buttons */}
        <div className="flex items-center gap-2.5">
          <button
            onClick={onOpenUploadModal}
            className="inline-flex items-center gap-2 px-3.5 py-2 text-xs font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded-lg transition-all shadow-sm"
          >
            <Upload className="w-4 h-4" />
            Upload New Excel
          </button>

          <button
            onClick={onExportCurrentView}
            className="inline-flex items-center gap-2 px-3.5 py-2 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-700 rounded-lg transition-all shadow-sm shadow-blue-500/20"
          >
            <Download className="w-4 h-4" />
            Export CSV
          </button>
        </div>

      </div>

      {/* Navigation Tabs (With scrollbar support for overflow) */}
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 border-t border-slate-100 flex overflow-x-auto whitespace-nowrap scrollbar-none">
        <nav className="flex gap-1 py-1.5">
          {tabs.map((tab) => {
            const Icon = tab.icon;
            
            // Check active state
            let isActive = false;
            if (tab.id.startsWith('sheet-')) {
              const sName = tab.id.replace('sheet-', '');
              isActive = activeTab.startsWith('sheet-') && activeSheetName === sName;
            } else {
              isActive = activeTab === tab.id;
            }

            return (
              <button
                key={tab.id}
                onClick={() => {
                  if (tab.id.startsWith('sheet-')) {
                    const sName = tab.id.replace('sheet-', '');
                    setActiveSheetName(sName);
                    setActiveTab(tab.id);
                  } else {
                    setActiveTab(tab.id);
                  }
                }}
                className={`tab-btn flex items-center gap-2 shrink-0 ${isActive ? 'active' : ''}`}
              >
                <Icon className={`w-4 h-4 ${isActive ? 'text-blue-600' : 'text-slate-400'}`} />
                <span>{tab.label}</span>
              </button>
            );
          })}
        </nav>
      </div>
    </header>
  );
};
