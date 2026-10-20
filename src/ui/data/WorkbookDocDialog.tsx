import { useMemo, useState } from 'react';
import { BookOpen, Download } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, cx } from '../common';
import { buildWorkbookDoc } from '../../engine/workbookDoc';
import { DOC_FORMATS, docFile, type DocFormat } from '../../io/workbookDocExport';
import { downloadBlob } from '../../io/exporter';
import { VISUAL_LABEL } from '../report/visualData';

const FORMAT_KEY = 'meebi.docFormat';
const savedFormat = (): DocFormat => {
  try { const f = localStorage.getItem(FORMAT_KEY); return f === 'pdf' || f === 'md' ? f : 'xlsx'; } catch { return 'xlsx'; }
};

/** Workbook documentation: every formula, measure, query step, relationship, visual and macro, in plain English, as a download. */
export function WorkbookDocDialog({ onClose, format: initial }: { onClose: () => void; format?: DocFormat }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const engine = useStore(s => s.engine);
  const gen = useStore(s => s.gen);
  const [format, setFormat] = useState<DocFormat>(initial ?? savedFormat);
  const [busy, setBusy] = useState(false);
  const doc = useMemo(() => buildWorkbookDoc(wb, model, engine, { visualLabel: t => VISUAL_LABEL[t] ?? t }), [wb, model, engine, gen]); // eslint-disable-line react-hooks/exhaustive-deps

  const download = async () => {
    setBusy(true);
    try {
      try { localStorage.setItem(FORMAT_KEY, format); } catch { /* remembered for this session only */ }
      const { blob, filename } = await docFile(buildWorkbookDoc(wb, model, engine, { visualLabel: t => VISUAL_LABEL[t] ?? t }), format, wb.name);
      downloadBlob(blob, filename);
      useStore.getState().toast(`Downloaded ${filename}.`, 'success');
      onClose();
    } catch (e) {
      useStore.getState().toast(`The documentation could not be made: ${(e as Error).message}`, 'error');
    } finally { setBusy(false); }
  };

  return (
    <Modal title={<span className="flex items-center gap-2"><BookOpen className="h-4 w-4 text-blue-600" />Workbook documentation</span>} onClose={onClose} width={560}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={busy} onClick={() => { void download(); }}><Download className="h-3.5 w-3.5" />{busy ? 'Making it...' : 'Download'}</Btn></>}>
      <p className="mb-3 text-sm text-slate-600">Every formula, measure, query step, relationship, column type, report visual and automation in this workbook, each with what it does in plain English.</p>
      <ul className="mb-3 grid grid-cols-2 gap-x-4 gap-y-1 rounded-lg bg-slate-50 p-3 text-xs text-slate-700">
        {doc.sections.map(s => <li key={s.id} className="flex justify-between gap-2"><span>{s.title}</span><span className="tabular-nums text-slate-500">{s.rows.length.toLocaleString('en-US')}</span></li>)}
      </ul>
      <div role="radiogroup" aria-label="File format" className="space-y-1.5">
        {DOC_FORMATS.map(f => (
          <label key={f.id} className={cx('flex cursor-pointer items-start gap-2 rounded-md border px-3 py-2 text-sm', format === f.id ? 'border-blue-500 bg-blue-50' : 'border-slate-200 hover:bg-slate-50')}>
            <input type="radio" name="doc-format" className="mt-1" checked={format === f.id} onChange={() => setFormat(f.id)} />
            <span><span className="font-medium text-slate-800">{f.label} (.{f.ext})</span><span className="block text-xs text-slate-500">{f.hint}</span></span>
          </label>
        ))}
      </div>
    </Modal>
  );
}
