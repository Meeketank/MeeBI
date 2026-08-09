import React, { useMemo, useState } from 'react';
import { 
  CalendarRange, 
  Search, 
  TrendingUp, 
  DollarSign, 
  Building2, 
  Landmark,
  ArrowRight
} from 'lucide-react';
import { Bar, Line } from 'react-chartjs-2';
import { ParsedSheet } from '../types/debt';
import { formatCurrency } from '../utils/formatters';
import { getValueByFlexibleKey } from '../utils/excelParser';

interface RepaymentScheduleProps {
  repaymentSheet: ParsedSheet;
}

export const RepaymentSchedule: React.FC<RepaymentScheduleProps> = ({ repaymentSheet }) => {
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedBank, setSelectedBank] = useState('');

  // Extract date / month headers (e.g. Mar-25, Apr-25 ... Sep-51)
  const dateColumns = useMemo(() => {
    const headers = repaymentSheet.headers || [];
    // Date columns start after 'Till Current Period Repayment' or 'Balance in FY'
    const startIdx = headers.findIndex(h => h.includes('Mar-25') || h.includes('Apr-25') || h.includes('Balance in FY'));
    if (startIdx !== -1) {
      return headers.slice(startIdx);
    }
    // Fallback: look for columns matching month format e.g. Mon-YY
    return headers.filter(h => /[A-Za-z]{3}-\d{2}/.test(h));
  }, [repaymentSheet.headers]);

  // Non-date standard metadata columns (Company, Bank, Facility, etc.)
  const metaColumns = useMemo(() => {
    const headers = repaymentSheet.headers || [];
    return headers.filter(h => !dateColumns.includes(h));
  }, [repaymentSheet.headers, dateColumns]);

  // Unique Banks in Repayment Sheet
  const availableBanks = useMemo(() => {
    const banks = new Set<string>();
    (repaymentSheet.rows || []).forEach(r => {
      const bank = String(getValueByFlexibleKey(r, ['Banks / Institutions', 'Bank'])).trim();
      if (bank && bank !== '0') banks.add(bank);
    });
    return Array.from(banks).sort();
  }, [repaymentSheet.rows]);

  // Filtered rows
  const filteredRows = useMemo(() => {
    let rows = repaymentSheet.rows || [];
    if (selectedBank) {
      rows = rows.filter(r => String(getValueByFlexibleKey(r, ['Banks / Institutions', 'Bank'])).trim() === selectedBank);
    }
    if (searchTerm) {
      const term = searchTerm.toLowerCase();
      rows = rows.filter(r => Object.values(r).some(val => String(val).toLowerCase().includes(term)));
    }
    return rows;
  }, [repaymentSheet.rows, selectedBank, searchTerm]);

  // Monthly aggregated totals for cashflow chart
  const monthlyTimelineData = useMemo(() => {
    const monthTotals: Record<string, number> = {};
    
    // Take first 36 monthly columns for smooth timeline chart visualization
    const chartCols = dateColumns.filter(c => /[A-Za-z]{3}-\d{2}/.test(c)).slice(0, 36);

    chartCols.forEach(col => {
      monthTotals[col] = 0;
    });

    filteredRows.forEach(r => {
      chartCols.forEach(col => {
        const val = Number(r[col]) || 0;
        monthTotals[col] += val;
      });
    });

    return {
      labels: chartCols,
      datasets: [
        {
          label: 'Repayment Obligation (₹ Cr)',
          data: chartCols.map(c => (monthTotals[c] || 0) / 10000000), // convert to Cr
          backgroundColor: 'rgba(16, 185, 129, 0.85)',
          hoverBackgroundColor: 'rgba(5, 150, 105, 1)',
          borderRadius: 4
        }
      ]
    };
  }, [filteredRows, dateColumns]);

  // Total repayment upcoming sum
  const totalRepaymentSum = useMemo(() => {
    let total = 0;
    filteredRows.forEach(r => {
      dateColumns.forEach(c => {
        total += Number(r[c]) || 0;
      });
    });
    return total;
  }, [filteredRows, dateColumns]);

  return (
    <div className="space-y-6">

      {/* Header Banner */}
      <div className="bg-white rounded-xl p-5 border border-slate-200 shadow-soft flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 className="text-lg font-bold text-slate-900 flex items-center gap-2">
            <CalendarRange className="w-5 h-5 text-emerald-600" />
            Debt Repayment Cashflow Schedule
          </h2>
          <p className="text-xs text-slate-500 mt-1">
            Tracking monthly debt redemptions, principal repayments, and facility maturity dates from 2025 to 2051.
          </p>
        </div>

        <div className="flex items-center gap-3">
          <div className="bg-emerald-50 border border-emerald-200 rounded-xl px-4 py-2 text-right">
            <div className="text-[11px] font-semibold text-emerald-700 uppercase">Filtered Total Repayments</div>
            <div className="text-base font-extrabold text-emerald-900">
              {formatCurrency(totalRepaymentSum, '₹', true)}
            </div>
          </div>
        </div>
      </div>

      {/* Monthly Timeline Cashflow Chart */}
      <div className="bg-white rounded-xl p-5 border border-slate-200 shadow-soft">
        <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
          <div>
            <h3 className="text-sm font-bold text-slate-900 flex items-center gap-2">
              <TrendingUp className="w-4 h-4 text-emerald-600" />
              Monthly Repayment Curve (Next 3 Years)
            </h3>
            <p className="text-xs text-slate-500">Upcoming principal and facility redemptions (in ₹ Crores)</p>
          </div>

          {/* Bank Filter */}
          <div className="flex items-center gap-2">
            <select
              value={selectedBank}
              onChange={(e) => setSelectedBank(e.target.value)}
              className="text-xs bg-slate-50 border border-slate-200 rounded-lg px-3 py-1.5 focus:bg-white focus:outline-none"
            >
              <option value="">All Lenders ({availableBanks.length})</option>
              {availableBanks.map(b => <option key={b} value={b}>{b}</option>)}
            </select>
          </div>
        </div>

        <div className="h-64">
          <Bar
            data={monthlyTimelineData}
            options={{
              responsive: true,
              maintainAspectRatio: false,
              plugins: {
                legend: { display: false },
                tooltip: {
                  callbacks: {
                    label: (ctx) => ` Repayment: ₹${ctx.parsed.y.toFixed(2)} Cr`
                  }
                }
              },
              scales: {
                x: { grid: { display: false }, ticks: { font: { size: 9 }, maxRotation: 45 } },
                y: { grid: { color: '#f1f5f9' }, ticks: { font: { size: 10 } } }
              }
            }}
          />
        </div>
      </div>

      {/* Repayment Table */}
      <div className="bg-white rounded-xl p-5 border border-slate-200 shadow-soft space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <h3 className="text-sm font-bold text-slate-900">Comprehensive Repayment Matrix</h3>
          
          <div className="relative w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              placeholder="Search company or facility..."
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              className="w-full text-xs pl-8 pr-3 py-1.5 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none"
            />
          </div>
        </div>

        <div className="table-container max-h-[500px] overflow-auto">
          <table className="table-modern">
            <thead>
              <tr>
                <th className="w-10 text-center">#</th>
                <th className="min-w-[180px]">Company</th>
                <th className="min-w-[180px]">Bank / Institution</th>
                <th className="min-w-[120px]">Facility</th>
                {dateColumns.map(col => (
                  <th key={col} className="text-right min-w-[100px]">{col}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {filteredRows.length > 0 ? (
                filteredRows.map((row, rIdx) => {
                  const company = String(getValueByFlexibleKey(row, ['Name of Company', 'Company']) || '-');
                  const bank = String(getValueByFlexibleKey(row, ['Banks / Institutions', 'Bank']) || '-');
                  const facility = String(getValueByFlexibleKey(row, ['Facility', 'Facility Type']) || '-');

                  return (
                    <tr key={rIdx} className="hover:bg-slate-50">
                      <td className="text-center font-mono text-slate-400 text-[11px]">{rIdx + 1}</td>
                      <td className="font-semibold text-slate-900">{company}</td>
                      <td className="text-slate-700">{bank}</td>
                      <td className="text-slate-600">{facility}</td>
                      {dateColumns.map(col => {
                        const val = Number(row[col]) || 0;
                        return (
                          <td 
                            key={col} 
                            className={`font-mono text-right ${val > 0 ? 'font-semibold text-emerald-700 bg-emerald-50/40' : 'text-slate-400'}`}
                          >
                            {val > 0 ? (val / 10000000).toFixed(2) + ' Cr' : '0'}
                          </td>
                        );
                      })}
                    </tr>
                  );
                })
              ) : (
                <tr>
                  <td colSpan={dateColumns.length + 4} className="py-8 text-center text-slate-400 text-xs">
                    No repayment records found.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

    </div>
  );
};
