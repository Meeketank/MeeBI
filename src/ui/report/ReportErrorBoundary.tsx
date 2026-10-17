import React from 'react';
import { BarChart3, RefreshCw, LayoutGrid } from 'lucide-react';
import { useStore } from '../../store/store';
import { Btn } from '../common';

export class DashboardErrorBoundary extends React.Component<
  { children: React.ReactNode; onReset?: () => void },
  { error: Error | null }
> {
  override state: { error: Error | null } = { error: null };

  static getDerivedStateFromError(error: Error) {
    return { error };
  }

  override componentDidCatch(error: Error, info: React.ErrorInfo) {
    console.error('Dashboard view error caught by boundary:', error, info);
  }

  handleReset = () => {
    this.setState({ error: null });
    const s = useStore.getState();
    const firstRep = s.wb.reports[0];
    if (firstRep) {
      s.setActiveReport(firstRep.id, firstRep.pages[0]?.id);
    } else {
      s.addReport();
    }
    this.props.onReset?.();
  };

  handleGoToSheet = () => {
    this.setState({ error: null });
    useStore.getState().setView('sheet');
  };

  override render() {
    if (this.state.error) {
      return (
        <div className="flex flex-1 flex-col items-center justify-center p-8 text-center bg-slate-50 min-h-0 w-full h-full select-none">
          <div className="mb-4 rounded-2xl bg-amber-50 p-4 text-amber-600 shadow-sm border border-amber-200">
            <BarChart3 className="h-10 w-10 stroke-[1.5]" />
          </div>
          <h2 className="text-lg font-bold text-slate-800">Dashboard View Recovered</h2>
          <p className="mt-2 max-w-md text-sm text-slate-600 leading-relaxed">
            {this.state.error.message || 'An unexpected issue occurred while rendering the dashboard visuals.'}
          </p>
          <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
            <Btn variant="primary" onClick={this.handleReset}>
              <RefreshCw className="h-4 w-4" />
              Reset Dashboard
            </Btn>
            <Btn variant="secondary" onClick={this.handleGoToSheet}>
              <LayoutGrid className="h-4 w-4" />
              Go to Sheets
            </Btn>
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}
