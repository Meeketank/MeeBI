// A safety net around each main view (sheet, data, pivots, report): if something in it fails to draw,
// the rest of the app keeps working, the workbook stays saved, and the view can be tried again.
import React from 'react';
import { AlertTriangle } from 'lucide-react';
import { useStore } from '../store/store';
import { useUi } from '../store/ui';

export class ViewErrorBoundary extends React.Component<{ children: React.ReactNode; name: string }, { error: Error | null }> {
  override state: { error: Error | null } = { error: null };
  static getDerivedStateFromError(error: Error) { return { error }; }
  override componentDidCatch(error: Error, info: React.ErrorInfo) { console.error(`${this.props.name} view failed:`, error, info); }
  retry = () => this.setState({ error: null });
  normal = () => {
    // the views that change how a sheet is drawn are switched off, the likeliest cause
    const ui = useUi.getState();
    ui.setPageLayoutView(false); ui.setPageBreakPreview(false);
    if (ui.zoom !== 1) ui.setZoom(1);
    this.setState({ error: null });
  };
  override render() {
    if (!this.state.error) return this.props.children;
    return (
      <div className="flex min-h-0 flex-1 flex-col items-center justify-center gap-2 bg-slate-50 p-8 text-center">
        <AlertTriangle className="h-8 w-8 text-amber-500" />
        <div className="text-sm font-semibold text-slate-800">The {this.props.name} view hit a problem and was stopped.</div>
        <p className="max-w-md text-xs text-slate-500">Your workbook is safe and still saved. {this.state.error.message ? `Details: ${this.state.error.message}` : ''}</p>
        <div className="mt-1 flex gap-2">
          <button type="button" className="rounded border border-slate-300 bg-white px-3 py-1 text-xs font-medium hover:bg-slate-100" onClick={this.retry}>Try again</button>
          <button type="button" className="rounded border border-slate-300 bg-white px-3 py-1 text-xs font-medium hover:bg-slate-100" onClick={this.normal}>Normal view, 100%</button>
          <button type="button" className="rounded border border-slate-300 bg-white px-3 py-1 text-xs font-medium hover:bg-slate-100" onClick={() => { this.setState({ error: null }); useStore.getState().undo(); }}>Undo last change</button>
        </div>
      </div>
    );
  }
}
