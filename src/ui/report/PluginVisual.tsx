// A report visual drawn by an installed plug-in. The visual's fields come in as columns and rows;
// the plug-in returns an SVG, which is shown in a sandboxed frame where no script can run.

import { useMemo } from 'react';
import { useStore } from '../../store/store';
import { usePlugins } from '../../store/plugins';
import { formatValue } from '../../engine/format';
import type { Value } from '../../engine/types';
import { renderPluginVisual, sandboxPage, PLUGIN_VISUALS } from '../../engine/plugins';
import { pythonDataset, type DatasetField } from '../../python/visual';
import { useVisualQuery, visualQueryInput } from './visualData';
import { VisualSkeleton, TableVisual, type BodyProps } from './VisualBody';
import { useBox, Note } from './extraParts';

const isDark = () => typeof document !== 'undefined' && document.documentElement.classList.contains('dark');

export function PluginVisualBody({ visual: v, filters, showTable, cross, onCross }: BodyProps) {
  const model = useStore(s => s.model);
  // re-render when plug-ins are switched on or off
  usePlugins(s => s.list);
  const { res, pending } = useVisualQuery(v, filters);
  const [box, size] = useBox();
  const q = visualQueryInput(model, v, filters);
  const fields: DatasetField[] = q ? [
    ...q.category.map(f => ({ name: model.fieldLabel({ ...f, agg: undefined }), type: f.dateLevel && f.dateLevel !== 'day' ? 'text' : model.columnType(f) ?? 'text', kind: 'key' as const })),
    ...q.values.map(f => ({ name: model.fieldLabel({ ...f, agg: undefined }), type: 'number', kind: 'value' as const })),
  ] : [];
  const w = Math.max(80, Math.round(size.w)), h = Math.max(60, Math.round(size.h));
  const id = v.format.plugin ?? '';
  const drawn = useMemo(() => {
    if (!res || res.error || !id) return null;
    const d = pythonDataset(res, fields);
    const n = d.cols[0]?.length ?? 0;
    const rows = Array.from({ length: n }, (_, i) => d.cols.map(c => (c[i] ?? null) as string | number | boolean | null));
    const dark = isDark();
    const out = renderPluginVisual(id, { headers: d.headers, rows, width: w, height: h, dark });
    return out.svg ? { page: sandboxPage(out.svg, dark) } : { error: out.error };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [res, id, w, h, PLUGIN_VISUALS.get(id)]);
  const fmt = (x: Value) => (x === null ? '' : formatValue(x, '#,##0.##').text);
  return (
    <div ref={box} className="relative h-full w-full overflow-hidden">
      {pending && <div className="pointer-events-none absolute inset-x-0 top-0 z-10 h-0.5 overflow-hidden"><div className="mb-progress h-full w-1/3 bg-blue-500/70" /></div>}
      {!id ? <Note text="Pick which plug-in visual to show in the Format pane." />
        : !PLUGIN_VISUALS.has(id) ? <Note warn text="The plug-in that draws this visual is not installed or is switched off. Open MeeLabs, Plug-ins to install it." />
          : res === undefined ? <VisualSkeleton v={v} />
            : !res ? <Note text="Add fields to Values in the pane on the right. The plug-in gets them as columns." />
              : res.error ? <Note warn text={res.error} />
                : showTable ? <TableVisual v={{ ...v, type: 'table' }} res={res} fmt={fmt} labels={fields.map(f => f.name)} cross={cross} onCross={onCross} />
                  : drawn?.error ? <Note warn text={drawn.error} />
                    : drawn?.page ? <iframe title={v.title ?? 'Plug-in visual'} sandbox="" srcDoc={drawn.page} className="pointer-events-none h-full w-full border-0" />
                      : null}
    </div>
  );
}
