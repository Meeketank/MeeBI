import { KPISummary, ParsedSheet } from '../types/debt';
import { getValueByFlexibleKey } from './excelParser';

/**
 * Format currency numbers safely (in Rs. Cr or USD Millions or standard locale format).
 */
export function formatCurrency(value: number, currencySymbol: string = '₹', isCrores: boolean = true): string {
  if (value === null || value === undefined || isNaN(value)) return `${currencySymbol}0.00`;
  
  if (isCrores) {
    // 1 Crore = 10,000,000 or 10 Million
    const valInCr = value / 10000000;
    return `${currencySymbol}${valInCr.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} Cr`;
  }

  return `${currencySymbol}${value.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

export function formatNumber(value: number): string {
  if (value === null || value === undefined || isNaN(value)) return '0';
  return value.toLocaleString('en-IN');
}

export function formatPercent(value: number): string {
  if (value === null || value === undefined || isNaN(value)) return '0.00%';
  // If rate is provided as decimal e.g. 0.085 -> 8.5%
  const pct = value > 0 && value < 1 ? value * 100 : value;
  return `${pct.toFixed(2)}%`;
}

/**
 * Calculate KPI summary statistics dynamically from Master sheet.
 */
export function computeKPISummary(masterSheet: ParsedSheet): KPISummary {
  const rows = masterSheet.rows || [];

  let totalCurrentOsINR = 0;
  let totalCurrentOsUSD = 0;
  let totalSanctionedRs = 0;
  let totalDisbursedOC = 0;
  let totalBaseOsINR = 0;
  let drawalsCurrent = 0;
  let repaymentsCurrent = 0;

  let weightedInterestSumCurrent = 0;
  let weightedInterestDenominatorCurrent = 0;

  let weightedInterestSumBase = 0;
  let weightedInterestDenominatorBase = 0;

  const banks = new Set<string>();
  const companies = new Set<string>();

  for (const r of rows) {
    const curOsRs = Number(getValueByFlexibleKey(r, ['Current O/s - Rs.', 'Current O/s - Rs', 'Current_Os_Rs'])) || 0;
    const curOsUsd = Number(getValueByFlexibleKey(r, ['Current USD', 'Current_USD', 'CurrentUSD'])) || 0;
    const baseOsRs = Number(getValueByFlexibleKey(r, ['Base O/s - Rs.', 'Base O/s - Rs', 'Base_Os_Rs'])) || 0;
    const sancRs = Number(getValueByFlexibleKey(r, ['Sanctioned - Rs.', 'Sanctioned - Rs', 'Sanctioned_Rs'])) || 0;
    const disbOc = Number(getValueByFlexibleKey(r, ['Disbursed - OC', 'Disbursed_OC'])) || 0;

    const roiCurr = Number(getValueByFlexibleKey(r, ['ROI_Current', 'ROI Current', 'ROI_Current_Rate'])) || 0;
    const roiBase = Number(getValueByFlexibleKey(r, ['ROI_Base', 'ROI Base', 'ROI_Base_Rate'])) || 0;

    const drawals = Number(getValueByFlexibleKey(r, ['Drawals in Current', 'Drawals_in_Current'])) || 0;
    const repay = Number(getValueByFlexibleKey(r, ['Repayment in Current', 'Repayment_in_Current'])) || 0;

    const bank = String(getValueByFlexibleKey(r, ['Banks / Institutions', 'Banks/Institutions', 'Bank'])).trim();
    const comp = String(getValueByFlexibleKey(r, ['Name of Company', 'Company', 'Name_of_Company'])).trim();

    if (bank && bank !== '0') banks.add(bank);
    if (comp && comp !== '0') companies.add(comp);

    totalCurrentOsINR += curOsRs;
    totalCurrentOsUSD += curOsUsd;
    totalBaseOsINR += baseOsRs;
    totalSanctionedRs += sancRs;
    totalDisbursedOC += disbOc;
    drawalsCurrent += drawals;
    repaymentsCurrent += repay;

    if (curOsRs > 0 && roiCurr > 0) {
      const pct = roiCurr > 0 && roiCurr < 1 ? roiCurr * 100 : roiCurr;
      weightedInterestSumCurrent += curOsRs * pct;
      weightedInterestDenominatorCurrent += curOsRs;
    }

    if (baseOsRs > 0 && roiBase > 0) {
      const pct = roiBase > 0 && roiBase < 1 ? roiBase * 100 : roiBase;
      weightedInterestSumBase += baseOsRs * pct;
      weightedInterestDenominatorBase += baseOsRs;
    }
  }

  const currentWAIR = weightedInterestDenominatorCurrent > 0 
    ? weightedInterestSumCurrent / weightedInterestDenominatorCurrent 
    : 0;

  const baseWAIR = weightedInterestDenominatorBase > 0 
    ? weightedInterestSumBase / weightedInterestDenominatorBase 
    : 0;

  return {
    totalCurrentOsINR,
    totalCurrentOsUSD,
    totalSanctionedRs,
    totalDisbursedOC,
    totalBaseOsINR,
    currentWAIR,
    baseWAIR,
    drawalsCurrent,
    repaymentsCurrent,
    totalFacilitiesCount: rows.length,
    distinctBanksCount: banks.size,
    distinctCompaniesCount: companies.size
  };
}

/**
 * Format raw table IDs and sheet names into clean, capitalized display names (e.g. Master_Table_1 -> Master, Inputs_Table_1 -> Input).
 */
export function cleanTableName(name: string): string {
  if (!name) return '';
  // If it starts with Clubbed_, handle it specially
  if (name.startsWith('Clubbed_')) {
    const parts = name.substring(8).split('_&_');
    const cleanedParts = parts.map(p => cleanTableName(p));
    return `Clubbed ${cleanedParts.join(' & ')}`;
  }
  
  let cleaned = name.replace(/_Table_\d+/gi, '')
                    .replace(/_Table/gi, '')
                    .replace(/_table_\d+/gi, '')
                    .replace(/_table/gi, '');
                    
  // Replace any underscores with spaces
  cleaned = cleaned.replace(/_/g, ' ');
  
  // Trim spaces
  cleaned = cleaned.trim();
  
  // Standardize common cases:
  if (cleaned.toLowerCase() === 'inputs') {
    cleaned = 'Input';
  }
  
  // Title Case capitalization
  cleaned = cleaned.split(' ')
    .map(word => {
      if (!word) return '';
      return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
    })
    .join(' ');
    
  return cleaned;
}
