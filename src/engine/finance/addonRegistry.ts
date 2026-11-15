// Department add-ons: the toolkits beyond the core financial models, each one installed on its own.
//
// The core Finance tab (financial models and analysis tools) ships with the app. Treasury and the other
// departments' toolkits are add-ons: their sheet builders live in their own files (toolkits.ts for treasury,
// one file per department under departments/), which the build splits into separate
// chunks. Nothing of an add-on is downloaded or run until the person installs it; once installed, its code
// is loaded when the app starts, and it registers its builders here.

import type { Sheet } from '../types';
import type { TemplateGroup, TemplateKind } from './templates';

export type AddonId = 'treasury' | 'hr' | 'sales' | 'marketing' | 'operations' | 'projects';

export interface AddonDef {
  id: AddonId;
  name: string;
  /** the template group whose sheets this add-on brings */
  group: TemplateGroup;
  /** the ribbon tab its buttons appear on once installed */
  tab: 'Finance' | 'Departments';
  about: string;
  /** its name in the Plug-ins panel ("HR Department") */
  plugin: string;
  /** the ribbon tab it adds once installed ("HR"); treasury adds a group to the Finance tab instead */
  tabLabel?: string;
}

export const ADDONS: AddonDef[] = [
  { id: 'treasury', name: 'Treasury and close', group: 'treasury', tab: 'Finance', about: '13-week cash flow, bank reconciliation, payables ageing, lease accounting (IFRS 16 / ASC 842) and a month-end close checklist. Adds a group to the Finance tab.', plugin: 'Treasury & Close (Finance)' },
  { id: 'hr', name: 'HR and people', group: 'hr', tab: 'Departments', about: 'Headcount and attrition, and a payroll register with deductions and employer cost.', plugin: 'HR Department', tabLabel: 'HR' },
  { id: 'sales', name: 'Sales and revenue', group: 'sales', tab: 'Departments', about: 'Sales pipeline and forecast, tiered commission with accelerators, and SaaS metrics (MRR, churn, NRR, CAC and LTV).', plugin: 'Sales Department', tabLabel: 'Sales' },
  { id: 'marketing', name: 'Marketing', group: 'marketing', tab: 'Departments', about: 'Campaign ROI from impressions to customers, with CAC, ROAS, LTV to CAC and payback.', plugin: 'Marketing Department', tabLabel: 'Marketing' },
  { id: 'operations', name: 'Operations and procurement', group: 'operations', tab: 'Departments', about: 'Inventory planning (EOQ, safety stock, reorder points, ABC) and a weighted vendor scorecard.', plugin: 'Operations & Procurement Department', tabLabel: 'Operations' },
  { id: 'projects', name: 'Projects', group: 'projects', tab: 'Departments', about: 'A project tracker with earned value: SPI, CPI, estimate at completion and overdue tasks.', plugin: 'Projects Department', tabLabel: 'Projects' },
];

/** The installed department that a ribbon tab label names ("HR" → hr), if any. */
export const addonByTab = (label: string): AddonDef | undefined => ADDONS.find(a => a.tabLabel === label);
export const addonById = (id: string): AddonDef | undefined => ADDONS.find(a => a.id === id);
export const addonForGroup = (group: TemplateGroup): AddonDef | undefined => ADDONS.find(a => a.group === group);

type BuildFn = (o: Record<string, unknown>, name: string) => Sheet;
const builders = new Map<TemplateKind, BuildFn>();

/** Called by an add-on's own file when it is loaded. */
export function registerBuilders(map: Partial<Record<TemplateKind, BuildFn>>) {
  for (const [k, f] of Object.entries(map)) if (f) builders.set(k as TemplateKind, f);
}
export const addonBuilder = (kind: TemplateKind): BuildFn | undefined => builders.get(kind);

/** Download and run an add-on's code (a separate chunk of the build); it registers its builders. */
export async function loadAddonCode(id: AddonId): Promise<void> {
  switch (id) {
    case 'treasury': await import('./toolkits'); break;
    case 'hr': await import('./departments/hr'); break;
    case 'sales': await import('./departments/sales'); break;
    case 'marketing': await import('./departments/marketing'); break;
    case 'operations': await import('./departments/operations'); break;
    case 'projects': await import('./departments/projects'); break;
  }
}
