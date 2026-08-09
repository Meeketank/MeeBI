import React, { useState } from 'react';
import { Upload, FileSpreadsheet, X, Check, AlertCircle } from 'lucide-react';
import { parseWorkbookData } from '../utils/excelParser';
import { ParsedDebtData } from '../types/debt';

interface FileUploadModalProps {
  isOpen: boolean;
  onClose: () => void;
  onDataParsed: (data: ParsedDebtData) => void;
}

export const FileUploadModal: React.FC<FileUploadModalProps> = ({ isOpen, onClose, onDataParsed }) => {
  const [isDragging, setIsDragging] = useState(false);
  const [loading, setLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  if (!isOpen) return null;

  const handleFileChange = (file: File) => {
    if (!file.name.endsWith('.xlsx') && !file.name.endsWith('.xls')) {
      setErrorMsg('Please upload a valid Excel file (.xlsx or .xls)');
      return;
    }

    setLoading(true);
    setErrorMsg(null);

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const buffer = e.target?.result as ArrayBuffer;
        const parsed = parseWorkbookData(buffer, file.name);
        onDataParsed(parsed);
        setLoading(false);
        onClose();
      } catch (err: any) {
        setLoading(false);
        setErrorMsg(`Parsing failed: ${err?.message || 'Invalid Excel format'}`);
      }
    };
    reader.onerror = () => {
      setLoading(false);
      setErrorMsg('Failed to read file from disk.');
    };
    reader.readAsArrayBuffer(file);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFileChange(e.dataTransfer.files[0]);
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-white rounded-2xl max-w-lg w-full p-6 shadow-2xl border border-slate-200 animate-fade-in relative">
        
        {/* Close Button */}
        <button
          onClick={onClose}
          className="absolute right-4 top-4 text-slate-400 hover:text-slate-600 p-1.5 rounded-lg hover:bg-slate-100 transition-colors"
        >
          <X className="w-5 h-5" />
        </button>

        {/* Modal Header */}
        <div className="flex items-center gap-3 mb-4">
          <div className="p-3 bg-blue-100 text-blue-700 rounded-xl">
            <FileSpreadsheet className="w-6 h-6" />
          </div>
          <div>
            <h2 className="text-lg font-bold text-slate-900">Upload Debt Excel File</h2>
            <p className="text-xs text-slate-500">Supports any sheets, custom columns, and data rows dynamically</p>
          </div>
        </div>

        {/* Error Alert */}
        {errorMsg && (
          <div className="mb-4 p-3 bg-rose-50 border border-rose-200 text-rose-700 text-xs rounded-xl flex items-center gap-2">
            <AlertCircle className="w-4 h-4 shrink-0" />
            <span>{errorMsg}</span>
          </div>
        )}

        {/* Drag and Drop Zone */}
        <div
          onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={handleDrop}
          className={`border-2 border-dashed rounded-xl p-8 text-center transition-all cursor-pointer ${
            isDragging 
              ? 'border-blue-500 bg-blue-50/50 scale-[0.99]' 
              : 'border-slate-300 bg-slate-50 hover:bg-slate-100/70 hover:border-slate-400'
          }`}
        >
          <input
            type="file"
            accept=".xlsx, .xls"
            onChange={(e) => {
              if (e.target.files?.[0]) {
                handleFileChange(e.target.files[0]);
                e.target.value = '';
              }
            }}
            className="hidden"
            id="file-upload-input"
          />

          <label htmlFor="file-upload-input" className="cursor-pointer space-y-3 block">
            <div className="w-12 h-12 rounded-full bg-blue-50 text-blue-600 mx-auto flex items-center justify-center shadow-sm">
              <Upload className="w-6 h-6" />
            </div>
            <div>
              <p className="text-sm font-semibold text-slate-800">
                {loading ? 'Parsing Excel Sheets...' : 'Click to browse or drag & drop Excel file'}
              </p>
              <p className="text-xs text-slate-500 mt-1">
                Auto-detects headers, columns, spacing, 0s, and sheet pages
              </p>
            </div>
          </label>
        </div>

        {/* Notes */}
        <div className="mt-4 pt-3 border-t border-slate-100 text-[11px] text-slate-500 space-y-1">
          <p>• Flexible column auto-detection handles new banks, facilities, or date columns without code updates.</p>
          <p>• Clean numeric parsing guarantees zero crashing on missing values or 0 entries.</p>
        </div>

      </div>
    </div>
  );
};
