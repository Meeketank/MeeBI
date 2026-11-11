// One icon per ready-made sheet, shared by the Finance and Departments tabs, the
// Templates dialog and the start screen.

import type { ReactNode } from 'react';
import { Landmark, LineChart, Banknote, Building2, PieChart, Percent, Calculator, Receipt, Hourglass, TrendingUp, BarChart3, Wallet, Scale, Clock, FileSignature, ListChecks, Users, Coins, Target, BadgePercent, Repeat, Megaphone, Package, Truck, GanttChartSquare } from 'lucide-react';
import type { TemplateKind } from '../../engine/finance/templates';

export const TEMPLATE_ICON: Record<TemplateKind, ReactNode> = {
  threeStatement: <Landmark className="h-4 w-4" />, dcf: <LineChart className="h-4 w-4" />, loan: <Banknote className="h-4 w-4" />,
  depreciation: <Building2 className="h-4 w-4" />, capTable: <PieChart className="h-4 w-4" />,
  ratioAnalysis: <Percent className="h-4 w-4" />, breakEven: <Calculator className="h-4 w-4" />, budgetVariance: <BarChart3 className="h-4 w-4" />,
  gstSummary: <Receipt className="h-4 w-4" />, receivablesAgeing: <Hourglass className="h-4 w-4" />, capitalBudgeting: <TrendingUp className="h-4 w-4" />,
  cashFlow13: <Wallet className="h-4 w-4" />, bankReconciliation: <Scale className="h-4 w-4" />, payablesAgeing: <Clock className="h-4 w-4" />,
  leaseSchedule: <FileSignature className="h-4 w-4" />, monthEndClose: <ListChecks className="h-4 w-4" />,
  headcount: <Users className="h-4 w-4" />, payroll: <Coins className="h-4 w-4" />,
  salesPipeline: <Target className="h-4 w-4" />, commission: <BadgePercent className="h-4 w-4" />, saasMetrics: <Repeat className="h-4 w-4" />,
  marketingRoi: <Megaphone className="h-4 w-4" />, inventoryPlanning: <Package className="h-4 w-4" />, vendorScorecard: <Truck className="h-4 w-4" />,
  projectTracker: <GanttChartSquare className="h-4 w-4" />,
};
