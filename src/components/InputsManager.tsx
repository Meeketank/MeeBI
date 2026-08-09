import React, { useState, useMemo } from 'react';
import { Layers, Plus, CheckCircle, AlertCircle, Search, Sparkles } from 'lucide-react';
import { ParsedSheet } from '../types/debt';
import { getValueByFlexibleKey } from '../utils/excelParser';

interface InputsManagerProps {
  inputsSheet: ParsedSheet;
  masterSheet: ParsedSheet;
}

export const InputsManager: React.FC<InputsManagerProps> = ({ inputsSheet, masterSheet }) => {
  const [searchTerm, setSearchTerm] = useState('');
  const [activeCategory, setActiveCategory] = useState<string>('');

  // Input columns / categories
  const categories = useMemo(() => {
    const rawHeaders = inputsSheet.headers || [];
    const filtered = rawHeaders.filter(h => !h.startsWith('Column_') && !h.startsWith('Unnamed_'));
    if (filtered.length > 0) return filtered;
    return [
      'Instruments',
      'Banks / Institutions',
      'Currecy for DM',
      'Category',
      'Security',
      'Reset',
      'Facility Type2'
    ];
  }, [inputsSheet.headers]);

  // Set first category as active once loaded
  React.useEffect(() => {
    if (categories.length > 0 && (!activeCategory || !categories.includes(activeCategory))) {
      setActiveCategory(categories[0]);
    }
  }, [categories]);

  // Extract known items per category from Inputs sheet
  const knownCategoryItems = useMemo(() => {
    const map: Record<string, Set<string>> = {};
    categories.forEach(cat => {
      map[cat] = new Set<string>();
    });

    (inputsSheet.rows || []).forEach(r => {
      categories.forEach(cat => {
        const val = String(r[cat] || '').trim();
        if (val && val !== '0' && val !== 'Column_1') {
          map[cat].add(val);
        }
      });
    });

    return map;
  }, [inputsSheet, categories]);

  // Extract items discovered in Master data to check for auto-classified items
  const autoClassifiedItems = useMemo(() => {
    const map: Record<string, { total: Set<string>; newDetected: Set<string> }> = {};
    categories.forEach(cat => {
      map[cat] = { total: new Set<string>(), newDetected: new Set<string>() };
    });

    (masterSheet.rows || []).forEach(r => {
      categories.forEach(cat => {
        const val = String(getValueByFlexibleKey(r, [cat, cat.replace(/ /g, '')])).trim();
        if (val && val !== '0') {
          map[cat].total.add(val);
          if (!knownCategoryItems[cat]?.has(val)) {
            map[cat].newDetected.add(val);
          }
        }
      });
    });

    return map;
  }, [masterSheet, categories, knownCategoryItems]);

  const currentKnownList = Array.from(knownCategoryItems[activeCategory] || []).sort();
  const currentNewlyDetectedList = Array.from(autoClassifiedItems[activeCategory]?.newDetected || []).sort();

  const filteredKnown = currentKnownList.filter(item => item.toLowerCase().includes(searchTerm.toLowerCase()));
  const filteredNew = currentNewlyDetectedList.filter(item => item.toLowerCase().includes(searchTerm.toLowerCase()));

  return (
    <div className="space-y-6">

      {/* Auto Classification Status Card */}
      <div className="bg-gradient-to-r from-emerald-50 via-teal-50 to-blue-50 border border-emerald-200/70 rounded-2xl p-5 shadow-soft flex flex-wrap items-center justify-between gap-4">
        <div className="flex items-center gap-3">
          <div className="p-2.5 bg-emerald-600 text-white rounded-xl shadow-md shadow-emerald-500/20">
            <Sparkles className="w-5 h-5" />
          </div>
          <div>
            <h2 className="text-base font-bold text-slate-900">Dynamic Classification Engine</h2>
            <p className="text-xs text-slate-600 mt-0.5">
              Input category options auto-expand as new records, banks, or facilities arrive in updated Excel files.
            </p>
          </div>
        </div>

        <div className="flex items-center gap-3">
          <div className="bg-white border border-emerald-200 rounded-xl px-3.5 py-1.5 text-center">
            <div className="text-[10px] font-bold text-slate-500 uppercase">Input Master Items</div>
            <div className="text-sm font-extrabold text-emerald-800">
              {currentKnownList.length} Items
            </div>
          </div>
          <div className="bg-white border border-blue-200 rounded-xl px-3.5 py-1.5 text-center">
            <div className="text-[10px] font-bold text-slate-500 uppercase">Auto-Classified New</div>
            <div className="text-sm font-extrabold text-blue-800">
              +{currentNewlyDetectedList.length} Detected
            </div>
          </div>
        </div>
      </div>

      {/* Category Tab Selector & List View */}
      <div className="grid grid-cols-1 md:grid-cols-4 gap-6">
        
        {/* Category Side Selector */}
        <div className="bg-white rounded-xl p-4 border border-slate-200 shadow-soft space-y-1">
          <h3 className="text-xs font-bold text-slate-400 uppercase tracking-wider px-3 mb-2">Input Master Categories</h3>
          {categories.map(cat => {
            const isActive = activeCategory === cat;
            const newCount = autoClassifiedItems[cat]?.newDetected.size || 0;
            return (
              <button
                key={cat}
                onClick={() => setActiveCategory(cat)}
                className={`w-full flex items-center justify-between px-3 py-2 rounded-lg text-xs font-medium transition-all ${
                  isActive ? 'bg-blue-50 text-blue-700 font-semibold shadow-sm' : 'text-slate-700 hover:bg-slate-50'
                }`}
              >
                <span className="truncate">{cat}</span>
                {newCount > 0 && (
                  <span className="badge badge-emerald text-[10px]">+{newCount}</span>
                )}
              </button>
            );
          })}
        </div>

        {/* Category Items List */}
        <div className="md:col-span-3 bg-white rounded-xl p-5 border border-slate-200 shadow-soft space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3 pb-3 border-b border-slate-100">
            <div>
              <h3 className="text-base font-bold text-slate-900">{activeCategory}</h3>
              <p className="text-xs text-slate-500">Master options and auto-discovered entities</p>
            </div>

            <div className="relative w-60">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                placeholder={`Search ${activeCategory}...`}
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                className="w-full text-xs pl-8 pr-3 py-1.5 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none"
              />
            </div>
          </div>

          {/* Auto-Classified Newly Detected Items (if any) */}
          {filteredNew.length > 0 && (
            <div className="bg-blue-50/60 border border-blue-200 rounded-xl p-4 space-y-2">
              <h4 className="text-xs font-bold text-blue-900 flex items-center gap-1.5">
                <CheckCircle className="w-4 h-4 text-blue-600" />
                Auto-Classified from Master Data (+{filteredNew.length} New Entities)
              </h4>
              <p className="text-[11px] text-blue-700">
                These entities were automatically parsed from the Master sheet and integrated without manual re-coding:
              </p>
              <div className="flex flex-wrap gap-2 pt-1">
                {filteredNew.map(item => (
                  <span key={item} className="badge badge-blue text-xs py-1 px-2.5">
                    {item}
                  </span>
                ))}
              </div>
            </div>
          )}

          {/* Master Known Items List */}
          <div className="space-y-2">
            <h4 className="text-xs font-bold text-slate-700 uppercase tracking-wider">Input Master Pre-Defined Options ({filteredKnown.length})</h4>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5 max-h-96 overflow-y-auto pr-1">
              {filteredKnown.map(item => (
                <div key={item} className="p-2.5 bg-slate-50 border border-slate-200 rounded-lg text-xs font-medium text-slate-800 flex items-center gap-2">
                  <div className="w-2 h-2 rounded-full bg-blue-500"></div>
                  <span className="truncate">{item}</span>
                </div>
              ))}
            </div>
          </div>

        </div>

      </div>

    </div>
  );
};
