// Two more things that float over the cells: SmartArt diagrams (items laid out as
// a list, process, cycle or hierarchy, drawn with the sheet's shapes) and camera
// pictures (a live picture of a range, redrawn whenever its cells change).
// SheetObjects.tsx places, moves and deletes them like every other object.

import { useEffect, useMemo, useRef, useState } from 'react';
import { useStore } from '../../store/store';
import type { SheetObject } from '../../engine/types';
import { shapePath } from '../../engine/objects';
import { layoutSmartArt, levelFill, nodeTextColor, parseSmartArtText } from '../../engine/smartart';
import { cameraPicture, cameraRef, parseSheetRange } from '../../engine/camera';
import { rangeToA1, quoteSheetName } from '../../engine/address';
import { displayText } from './geometry';
import { buildCondFormats } from './condFormat';
import { borderCss, fillCss, textAlignCss, textDecoCss } from './cellCss';
import { TABLE_THEMES } from './Grid';
import { Modal, Btn, Field, Select, TextInput } from '../common';

// ── SmartArt ─────────────────────────────────────────────────────────────

export function SmartArtBody({ o, w, h, zoom, editing, onDone }: { o: SheetObject; w: number; h: number; zoom: number; editing: boolean; onDone: (text: string) => void }) {
  const ref = useRef<HTMLTextAreaElement>(null);
  useEffect(() => { if (editing) ref.current?.focus({ preventScroll: true }); }, [editing]);
  const items = useMemo(() => parseSmartArtText(o.text ?? ''), [o.text]);
  const { nodes, links } = useMemo(() => layoutSmartArt(o.layout ?? 'list', items, w / zoom, h / zoom), [o.layout, items, w, h, zoom]);
  const base = o.fill ?? '#4472c4';
  const fs = (o.fontSize ?? 12) * 1.2 * zoom;
  return (
    <div className="relative h-full w-full">
      <svg className="absolute inset-0 overflow-visible" width={w} height={h} aria-hidden="true">
        <g transform={`scale(${zoom})`}>
          {links.map((l, i) => (l.arrow
            ? <path key={i} d={l.d} fill={levelFill(base, 1)} />
            : <path key={i} d={l.d} fill="none" stroke={levelFill(base, 1)} strokeWidth={2} />))}
          {nodes.map((n, i) => <path key={i} d={shapePath(n.shape, n.w, n.h)} transform={`translate(${n.x},${n.y})`} fill={levelFill(base, n.level)} stroke={o.stroke ?? '#ffffff'} strokeWidth={1.5} />)}
        </g>
      </svg>
      {nodes.map((n, i) => (
        <div key={i} className="pointer-events-none absolute flex flex-col items-center justify-center overflow-hidden px-1 text-center leading-tight"
          style={{ left: n.x * zoom, top: n.y * zoom, width: n.w * zoom, height: n.h * zoom, fontSize: fs, color: nodeTextColor(levelFill(base, n.level), o.color ?? '#ffffff'), fontWeight: o.bold ? 700 : undefined, fontStyle: o.italic ? 'italic' : undefined }}>
          <span className="break-words">{n.text}</span>
          {n.sub?.map((s, k) => <span key={k} className="break-words" style={{ fontSize: fs * 0.85 }}>• {s}</span>)}
        </div>
      ))}
      {!nodes.length && !editing && <div className="absolute inset-0 flex items-center justify-center text-sm text-slate-400">Double-click to type the items</div>}
      {editing && (
        <div className="absolute inset-x-0 top-0 z-[2] rounded-md border border-blue-300 bg-white p-1.5 shadow-lg" style={{ minHeight: Math.min(h, 160) }}>
          <div className="mb-1 text-[11px] text-slate-500">One item per line. Tab moves an item down a level, Shift+Tab up. Esc or click away when done.</div>
          <textarea ref={ref} defaultValue={o.text ?? ''} aria-label="SmartArt text" rows={Math.max(4, Math.min(12, (o.text ?? '').split('\n').length + 1))}
            className="w-full resize-y rounded border border-slate-200 p-1 font-mono text-xs outline-none focus:border-blue-400"
            onPointerDown={e => e.stopPropagation()} onMouseDown={e => e.stopPropagation()}
            onKeyDown={e => {
              e.stopPropagation();
              const t = e.currentTarget;
              if (e.key === 'Escape') { e.preventDefault(); onDone(t.value); return; }
              if (e.key !== 'Tab') return;
              e.preventDefault();
              const start = t.value.lastIndexOf('\n', t.selectionStart - 1) + 1;
              const caret = t.selectionStart;
              if (e.shiftKey) {
                if (t.value[start] !== '\t') return;
                t.value = t.value.slice(0, start) + t.value.slice(start + 1);
                t.selectionStart = t.selectionEnd = Math.max(start, caret - 1);
              } else {
                t.value = t.value.slice(0, start) + '\t' + t.value.slice(start);
                t.selectionStart = t.selectionEnd = caret + 1;
              }
            }}
            onBlur={e => onDone(e.currentTarget.value)} />
        </div>
      )}
    </div>
  );
}

// ── camera (linked picture) ──────────────────────────────────────────────

export function CameraBody({ o, zoom }: { o: SheetObject; zoom: number }) {
  const wb = useStore(s => s.wb);
  const engine = useStore(s => s.engine);
  const gen = useStore(s => s.gen);
  const src = wb.sheets.find(s => s.id === o.source);
  const pic = useMemo(() => {
    if (!src || !o.range) return null;
    const value = (r: number, c: number) => engine.getValue(src.id, r, c);
    const cf = buildCondFormats(src, value);
    const p = cameraPicture(src, o.range, value, (r, c) => displayText(src, r, c, value(r, c)));
    const tables = wb.tables.filter(t => t.sheetId === src.id && t.banded !== false);
    return {
      ...p,
      cells: p.cells.map(c => {
        const t = tables.find(x => c.r >= x.headerRow && c.r <= x.endRow && c.c >= x.c1 && c.c <= x.c2);
        const th = t ? TABLE_THEMES[t.color ?? 'blue'] ?? TABLE_THEMES.blue : undefined;
        const band = !t || !th ? undefined : c.r === t.headerRow ? { bg: th.head, fc: '#ffffff', b: true } : (c.r - t.headerRow) % 2 === 1 ? { bg: th.band } : undefined;
        return { ...c, style: { ...(band ?? {}), ...(c.style ?? {}), ...(cf(c.r, c.c, value(c.r, c.c))?.style ?? {}) } };
      }),
    };
    // gen: the picture redraws whenever any cell recalculates
  }, [src, o.range, engine, wb.tables, gen]);
  if (!src || !o.range || !pic) {
    return <div className="flex h-full w-full items-center justify-center border border-dashed border-red-300 bg-white text-xs text-red-600">#REF! The pictured sheet was deleted.</div>;
  }
  const sx = (o.w * zoom) / pic.width, sy = (o.h * zoom) / pic.height;
  const grid = src.showGridlines !== false ? `1px solid ${src.gridColor ?? '#d5dbe3'}` : undefined;
  return (
    <div className="h-full w-full overflow-hidden bg-white" style={{ outline: o.stroke ? `2px solid ${o.stroke}` : '1px solid #cbd5e1' }} title={cameraRef(src.name, o.range)}>
      <div className="relative origin-top-left" style={{ width: pic.width, height: pic.height, transform: `scale(${sx},${sy})` }}>
        {pic.cells.map(c => {
          const st = c.style ?? {};
          return (
            <div key={`${c.r}:${c.c}`} className="absolute flex overflow-hidden px-[3px]"
              style={{
                left: c.x, top: c.y, width: c.w, height: c.h, boxSizing: 'border-box',
                backgroundColor: st.bg, ...fillCss(st), color: st.fc ?? '#111827', fontWeight: st.b ? 700 : undefined, fontStyle: st.i ? 'italic' : undefined, ...textDecoCss(st),
                fontSize: (st.fs ?? 11) * 1.2, fontFamily: st.ff, whiteSpace: st.wrap ? 'pre-wrap' : 'pre',
                alignItems: st.va === 'top' ? 'flex-start' : st.va === 'middle' ? 'center' : 'flex-end',
                justifyContent: (textAlignCss(st.ha) ?? (c.num ? 'right' : 'left')) === 'right' ? 'flex-end' : textAlignCss(st.ha) === 'center' ? 'center' : 'flex-start',
                borderTop: st.bd?.t ? borderCss(st.bd.t, st.bds?.t) : undefined, borderBottom: st.bd?.b ? borderCss(st.bd.b, st.bds?.b) : grid,
                borderLeft: st.bd?.l ? borderCss(st.bd.l, st.bds?.l) : undefined, borderRight: st.bd?.r ? borderCss(st.bd.r, st.bds?.r) : grid,
              }}>
              <span>{c.text}</span>
            </div>
          );
        })}
      </div>
    </div>
  );
}

/** Insert > Camera: which cells to picture, and the sheet the picture goes on. */
export function CameraDialog({ onClose, onInsert }: { onClose: () => void; onInsert: (sourceId: string, range: import('../../engine/types').Range, targetId: string) => void }) {
  const s = useStore.getState();
  const sheet = s.wb.sheets.find(x => x.id === s.activeSheetId)!;
  const sel = s.selectedRange(sheet.id);
  const [ref, setRef] = useState(`${quoteSheetName(sheet.name)}!${rangeToA1(sel)}`);
  const [target, setTarget] = useState(sheet.id);
  const [err, setErr] = useState('');
  const ok = () => {
    const p = parseSheetRange(ref, s.wb.sheets, sheet.id);
    if (typeof p === 'string') { setErr(p); return; }
    onInsert(p.sheetId, p.range, target);
    onClose();
  };
  return (
    <Modal title="Camera: linked picture" onClose={onClose} width={420}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={ok}>Insert picture</Btn></>}>
      <div className="space-y-3">
        <p className="text-sm text-slate-600">A live picture of a range. When those cells change, the picture changes with them. Move and resize it like any picture.</p>
        <Field label="Cells to picture" hint="For example B2:F12, or Summary!A1:D8 for another sheet.">
          <TextInput className="font-mono" value={ref} onChange={e => { setRef(e.target.value); setErr(''); }} onKeyDown={e => { if (e.key === 'Enter') ok(); }} />
        </Field>
        <Field label="Put the picture on">
          <Select value={target} onChange={setTarget} options={s.wb.sheets.filter(x => !x.hidden).map(x => ({ value: x.id, label: x.name }))} />
        </Field>
        {err && <p className="text-sm text-red-600">{err}</p>}
      </div>
    </Modal>
  );
}
