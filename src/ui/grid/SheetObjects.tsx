// Things that float over the cells besides charts: shapes, text boxes,
// WordArt, pictures, slicers and timelines. Each can be moved, resized,
// styled and deleted like a chart. Slicers and timelines drive the sheet's
// filter, so the rows they leave out are hidden the same way a filter hides them.

import { useEffect, useMemo, useRef, useState } from 'react';
import { imageSizeOk } from '../../security/limits';
import { Trash2, FilterX, BringToFront, SendToBack, Bold, Italic, AlignLeft, AlignCenter, AlignRight, Crosshair, Maximize2 } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import type { Range, Sheet, SheetObject, ShapeKind, Sparkline, Value, VisualFilter } from '../../engine/types';
import { distinctValues } from '../../engine/query';
import { newId, rangeToA1, parseRange, colToLetters } from '../../engine/address';
import { isDateFormat } from '../../engine/format';
import { currentRegion, getStyle, usedExtent, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../../engine/workbook';
import { shapePath, slicerValues, timelinePeriods, slicerSource, sparkGeometry, sparkValues, planSparklines, type SparkMark, type TimelineLevel } from '../../engine/objects';
import { displayText } from './geometry';
import { panesFor, toolbarTop, toolbarRight, placeInView, type ObjPane } from './objectPanes';
import { Modal, Btn, TextInput, Field, Select, Checkbox, cx } from '../common';
import { useEdit } from './edit';
import { HeaderFooterDialog } from './SheetPrint';
import { SheetButton } from './SheetButton';
import { SmartArtBody, CameraBody, CameraDialog } from './ObjectExtras';
import { SMARTART_LAYOUTS, type SmartArtLayout } from '../../engine/smartart';
import { cameraPicture, cameraRef } from '../../engine/camera';

const SWATCHES = ['#ffffff', '#f2f2f2', '#000000', '#1f3864', '#4472c4', '#5b9bd5', '#70ad47', '#ffc000', '#ed7d31', '#c00000', '#7030a0', 'transparent'];

// ── inserting ────────────────────────────────────────────────────────────

function active() {
  const s = useStore.getState();
  const sheet = s.wb.sheets.find(x => x.id === s.activeSheetId)!;
  return { s, sheet };
}

/** A free spot in view, near the active cell. */
function spot(sheet: Sheet, w: number, h: number) {
  const a = useStore.getState().selectedRange(sheet.id);
  let x = 0, y = 0;
  for (let c = 0; c <= a.c2; c++) if (!sheet.hiddenCols[c]) x += sheet.colWidths[c] ?? DEFAULT_COL_WIDTH;
  for (let r = 0; r < a.r1; r++) if (!sheet.hiddenRows[r]) y += sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
  const at = placeInView(x + 16, y, w, h);
  return { x: at.x, y: at.y };
}

function addObject(o: Omit<SheetObject, 'id' | 'x' | 'y'>, label: string) {
  const { s, sheet } = active();
  const obj: SheetObject = { ...o, id: newId('ob'), ...spot(sheet, o.w, o.h) };
  s.updateSheet(sheet.id, sh => ({ ...sh, objects: [...(sh.objects ?? []), obj] }), label);
  setTimeout(() => window.dispatchEvent(new CustomEvent('meebi:object-selected', { detail: obj.id })), 30);
  return obj;
}

export function insertShape(shape: ShapeKind) {
  const line = shape === 'line';
  addObject({ kind: 'shape', shape, w: line ? 200 : 160, h: line ? 20 : 100, fill: line ? undefined : '#4472c4', stroke: line ? '#4472c4' : '#2f528f', color: '#ffffff', align: 'center' }, 'Insert shape');
}

export function insertTextBox() {
  const o = addObject({ kind: 'textbox', w: 220, h: 70, text: '', fill: '#ffffff', stroke: '#94a3b8', color: '#0f172a', fontSize: 12, align: 'left' }, 'Insert text box');
  setTimeout(() => window.dispatchEvent(new CustomEvent('meebi:object-edit', { detail: o.id })), 60);
}

export const WORDART_STYLES: { label: string; style: Partial<SheetObject> }[] = [
  { label: 'Fill: blue', style: { color: '#2f5597', stroke: undefined } },
  { label: 'Fill: orange, outline', style: { color: '#ed7d31', stroke: '#843c0c' } },
  { label: 'Fill: black, shadow', style: { color: '#262626', stroke: '#bfbfbf' } },
  { label: 'Gradient: green', style: { color: '#548235', stroke: '#a9d18e' } },
  { label: 'Outline: purple', style: { color: '#ffffff', stroke: '#7030a0' } },
];

export function insertWordArt(style: Partial<SheetObject> = WORDART_STYLES[0].style) {
  addObject({ kind: 'wordart', w: 360, h: 90, text: 'Your text here', fontSize: 40, bold: true, align: 'center', ...style }, 'Insert WordArt');
}

export function insertPicture() {
  const input = document.createElement('input');
  input.type = 'file';
  input.accept = 'image/*';
  input.onchange = () => {
    const f = input.files?.[0];
    if (!f) return;
    if (f.size > 4 * 1024 * 1024) { useStore.getState().toast('Pictures up to 4 MB can go in a sheet.', 'error'); return; }
    const reader = new FileReader();
    reader.onload = () => {
      const src = String(reader.result);
      const img = new Image();
      img.onload = () => {
        // a tiny file can still declare a huge picture that would use gigabytes to draw
        if (!imageSizeOk(img.width, img.height)) { useStore.getState().toast(`That picture is ${img.width.toLocaleString()} x ${img.height.toLocaleString()} pixels, bigger than a sheet can draw safely.`, 'error'); return; }
        const k = Math.min(1, 420 / img.width, 320 / img.height);
        addObject({ kind: 'picture', src, w: Math.round(img.width * k), h: Math.round(img.height * k), title: f.name }, 'Insert picture');
      };
      img.src = src;
    };
    reader.readAsDataURL(f);
  };
  input.click();
}

/** Insert > SmartArt: a diagram with sample items, ready to type over. */
export function insertSmartArt(layout: SmartArtLayout) {
  const def = SMARTART_LAYOUTS.find(x => x.layout === layout) ?? SMARTART_LAYOUTS[0];
  const o = addObject({ kind: 'smartart', layout, text: def.sample, w: layout === 'list' ? 320 : 460, h: layout === 'process' ? 140 : layout === 'list' ? 200 : 280, fill: '#4472c4', color: '#ffffff', fontSize: 12 }, 'Insert SmartArt');
  setTimeout(() => window.dispatchEvent(new CustomEvent('meebi:object-edit', { detail: o.id })), 60);
}

/** Insert > Camera: a live picture of `range` on `sourceId`, placed on `targetId` at the range's own size. */
export function insertCamera(sourceId: string, range: Range, targetId: string) {
  const s = useStore.getState();
  const src = s.wb.sheets.find(x => x.id === sourceId);
  const target = s.wb.sheets.find(x => x.id === targetId);
  if (!src || !target) return;
  const pic = cameraPicture(src, range, () => null, () => '');
  const k = Math.min(1, 900 / pic.width, 700 / pic.height);
  const w = Math.max(40, Math.round(pic.width * k)), h = Math.max(20, Math.round(pic.height * k));
  if (target.id !== s.activeSheetId) s.setActiveSheet(target.id);
  const at = spot(target, w, h);
  const obj: SheetObject = { id: newId('ob'), kind: 'camera', source: src.id, range, w, h, ...at, title: cameraRef(src.name, range) };
  s.updateSheet(target.id, sh => ({ ...sh, objects: [...(sh.objects ?? []), obj] }), 'Insert linked picture');
  if (pic.clipped) s.toast('The range is large, so the picture shows only its first few thousand cells.', 'info');
  setTimeout(() => window.dispatchEvent(new CustomEvent('meebi:object-selected', { detail: obj.id })), 30);
}

/** The table or data region around the selection, header row first. */
export function slicerRange(): Range | null {
  const { s, sheet } = active();
  const sel = s.selectedRange(sheet.id);
  const region = sel.r1 === sel.r2 && sel.c1 === sel.c2 ? currentRegion(sheet, sel.r1, sel.c1) : sel;
  const used = usedExtent(sheet);
  const rg = slicerSource(sheet, s.wb.tables, { ...region, r2: Math.min(region.r2, Math.max(region.r1, used.rows - 1)) });
  return rg.r2 > rg.r1 ? rg : null;
}

export function insertSlicers(range: Range, cols: number[], kind: 'slicer' | 'timeline') {
  const { s, sheet } = active();
  const base = spot(sheet, 200, 260);
  const objs: SheetObject[] = cols.map((col, i) => ({
    id: newId('ob'), kind, range, col, x: base.x + i * 24, y: base.y + i * 24,
    w: kind === 'timeline' ? 460 : 190, h: kind === 'timeline' ? 130 : 250,
    title: String(s.engine.getValue(sheet.id, range.r1, col) ?? colToLetters(col)),
  }));
  s.updateSheet(sheet.id, sh => ({ ...sh, objects: [...(sh.objects ?? []), ...objs] }), kind === 'timeline' ? 'Insert timeline' : 'Insert slicer');
}

/** Slicers for a PivotTable, next to it: each lists a source column and filters the pivot. */
export function insertPivotSlicers(pivotId: string, columns: string[]) {
  const s = useStore.getState();
  const def = s.wb.pivots.find(p => p.id === pivotId);
  const sheet = def?.place && s.wb.sheets.find(x => x.id === def.place!.sheetId);
  if (!def?.place || !sheet || !columns.length) return;
  const right = def.out?.c2 ?? def.place.c;
  let x = 24, y = 0;
  for (let c = 0; c <= right; c++) if (!sheet.hiddenCols[c]) x += sheet.colWidths[c] ?? DEFAULT_COL_WIDTH;
  for (let r = 0; r < def.place.r; r++) if (!sheet.hiddenRows[r]) y += sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
  const objs: SheetObject[] = columns.map((col, i) => ({ id: newId('ob'), kind: 'slicer', pivot: pivotId, field: col, title: col, x: x + i * 24, y: y + i * 24, w: 190, h: 250 }));
  s.updateSheet(sheet.id, sh => ({ ...sh, objects: [...(sh.objects ?? []), ...objs] }), 'Insert slicer');
}

/** A pivot slicer's filter: the keys it keeps, or null for all. */
function pivotSlicerFilter(o: SheetObject, values: string[] | null) {
  const s = useStore.getState();
  const def = s.wb.pivots.find(p => p.id === o.pivot);
  if (!def || !o.field) return;
  const mine = (f: VisualFilter) => !!f.slicer && f.field.table === def.tableId && f.field.column === o.field && !f.field.dateLevel;
  const rest = def.filters.filter(f => !mine(f));
  s.updatePivot(def.id, { filters: values ? [...rest, { field: { table: def.tableId, column: o.field }, values, slicer: true }] : rest });
}

/** Point the sheet's filter at the slicer's data (keeping other columns' filters when it already covers it). */
function setSlicerFilter(sheetId: string, o: SheetObject, values: string[] | null) {
  if (o.pivot) { pivotSlicerFilter(o, values); return; }
  if (!o.range || o.col === undefined) return;
  const col = o.col, rg = o.range;
  useStore.getState().updateSheet(sheetId, sh => {
    const same = sh.filter && sh.filter.range.r1 === rg.r1 && sh.filter.range.c1 <= col && sh.filter.range.c2 >= col;
    const range = same ? sh.filter!.range : { ...rg, r2: Math.max(rg.r2, usedExtent(sh).rows - 1) };
    const criteria = { ...(same ? sh.filter!.criteria : {}) };
    if (values) criteria[col] = { kind: 'values', values }; else delete criteria[col];
    return { ...sh, filter: { range, criteria } };
  }, o.kind === 'timeline' ? 'Timeline' : 'Slicer');
}

// ── layer ────────────────────────────────────────────────────────────────

interface LayerProps { sheet: Sheet; zoom: number; panes: ObjPane[] }

export function SheetObjectLayer({ sheet, zoom, panes }: LayerProps) {
  const [selected, setSelected] = useState<string | null>(null);
  const [editing, setEditing] = useState<string | null>(null);
  useEffect(() => {
    const sel = (e: Event) => setSelected((e as CustomEvent<string>).detail);
    const ed = (e: Event) => { const id = (e as CustomEvent<string>).detail; setSelected(id); setEditing(id); };
    window.addEventListener('meebi:object-selected', sel);
    window.addEventListener('meebi:object-edit', ed);
    return () => { window.removeEventListener('meebi:object-selected', sel); window.removeEventListener('meebi:object-edit', ed); };
  }, []);
  useEffect(() => {
    if (!selected) return;
    const h = (e: PointerEvent) => { if (!(e.target as HTMLElement).closest('[data-sheet-object], [role="dialog"], [role="menu"]')) { setSelected(null); setEditing(null); } };
    window.addEventListener('pointerdown', h, true);
    return () => window.removeEventListener('pointerdown', h, true);
  }, [selected]);
  const objects = sheet.objects ?? [];
  if (!objects.length) return null;
  return (
    <>
      {panes.map(p => (
        <div key={p.key} className="pointer-events-none absolute z-[10] overflow-hidden" style={{ left: p.left, top: p.top, width: p.width, height: p.height }}>
          {objects.map(o => {
            // like charts: always in the scrolling pane, in a frozen pane only while some of it shows there
            const shown = panesFor(panes, { x: o.x * zoom, y: o.y * zoom, w: o.w * zoom, h: o.h * zoom });
            if (p.key !== 'main' && !shown.includes(p)) return null;
            const primary = (shown[0] ?? panes[0]) === p;
            return (
              <ObjectBox key={o.id} o={o} sheet={sheet} zoom={zoom} pane={p} primary={primary} selected={selected === o.id} editing={primary && editing === o.id}
                onSelect={() => setSelected(o.id)} onEdit={b => setEditing(b ? o.id : null)} />
            );
          })}
        </div>
      ))}
    </>
  );
}

type Box = { x: number; y: number; w: number; h: number };

function ObjectBox({ o, sheet, zoom, pane, primary, selected, editing, onSelect, onEdit }: { o: SheetObject; sheet: Sheet; zoom: number; pane: ObjPane; primary: boolean; selected: boolean; editing: boolean; onSelect: () => void; onEdit: (on: boolean) => void }) {
  const [draft, setDraft] = useState<Box | null>(null);
  const drag = useRef<{ mode: 'move' | 'size'; sx: number; sy: number; orig: Box } | null>(null);
  const boxRef = useRef<HTMLDivElement>(null);
  const g = draft ?? o;
  const pos = { left: g.x * zoom - pane.dx, top: g.y * zoom - pane.dy, width: g.w * zoom, height: g.h * zoom };
  const update = (patch: Partial<SheetObject>, label: string) => useStore.getState().updateSheet(sheet.id, s => ({ ...s, objects: (s.objects ?? []).map(x => (x.id === o.id ? { ...x, ...patch } : x)) }), label);
  const remove = () => {
    useStore.getState().updateSheet(sheet.id, s => {
      const next = { ...s, objects: (s.objects ?? []).filter(x => x.id !== o.id) };
      // deleting a slicer drops the filter it set
      if ((o.kind === 'slicer' || o.kind === 'timeline') && o.col !== undefined && next.filter?.criteria[o.col]) {
        const criteria = { ...next.filter.criteria }; delete criteria[o.col];
        next.filter = { ...next.filter, criteria };
      }
      return next;
    }, 'Delete object');
  };
  const order = (front: boolean) => useStore.getState().updateSheet(sheet.id, s => {
    const rest = (s.objects ?? []).filter(x => x.id !== o.id);
    return { ...s, objects: front ? [...rest, o] : [o, ...rest] };
  }, front ? 'Bring to front' : 'Send to back');
  const interactive = o.kind === 'slicer' || o.kind === 'timeline';

  const onPointerDown = (e: React.PointerEvent, mode: 'move' | 'size') => {
    if (e.button !== 0 || editing) return;
    if ((interactive || o.kind === 'button') && mode === 'move' && (e.target as HTMLElement).closest('[data-slicer-item]')) return;
    e.stopPropagation();
    if (!selected) onSelect();
    boxRef.current?.focus({ preventScroll: true });
    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    drag.current = { mode, sx: e.clientX, sy: e.clientY, orig: { x: o.x, y: o.y, w: o.w, h: o.h } };
  };
  const onPointerMove = (e: React.PointerEvent) => {
    const d = drag.current; if (!d) return;
    const dx = (e.clientX - d.sx) / zoom, dy = (e.clientY - d.sy) / zoom;
    setDraft(d.mode === 'move' ? { ...d.orig, x: Math.max(0, d.orig.x + dx), y: Math.max(0, d.orig.y + dy) } : { ...d.orig, w: Math.max(30, d.orig.w + dx), h: Math.max(o.shape === 'line' ? 8 : 24, d.orig.h + dy) });
  };
  const onPointerUp = () => {
    const d = drag.current; drag.current = null;
    if (d && draft && (draft.x !== o.x || draft.y !== o.y || draft.w !== o.w || draft.h !== o.h)) update(draft, d.mode === 'move' ? 'Move object' : 'Resize object');
    setDraft(null);
  };
  const textual = o.kind === 'shape' || o.kind === 'textbox' || o.kind === 'wordart';
  const editable = textual || o.kind === 'smartart';

  return (
    <div ref={boxRef} data-sheet-object tabIndex={0} role="figure" aria-label={o.title ?? o.text ?? o.kind}
      className={cx('pointer-events-auto absolute outline-none', selected && 'ring-2 ring-blue-500/60')}
      style={{ ...pos, cursor: editing ? 'text' : selected ? 'move' : interactive ? 'default' : 'pointer', touchAction: selected ? 'none' : 'auto' }}
      onMouseDown={e => e.stopPropagation()} onTouchStart={e => e.stopPropagation()} onTouchEnd={e => e.stopPropagation()} onContextMenu={e => e.stopPropagation()}
      onDoubleClick={e => { e.stopPropagation(); if (editable) onEdit(true); else if (o.kind === 'camera') goToSource(o); }}
      onPointerDown={e => onPointerDown(e, 'move')} onPointerMove={onPointerMove} onPointerUp={onPointerUp} onPointerCancel={onPointerUp}
      onKeyDown={e => {
        if (editing) return;
        e.stopPropagation();
        if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); remove(); window.dispatchEvent(new Event('meebi:focus-grid')); }
        else if (e.key === 'Escape') window.dispatchEvent(new Event('meebi:focus-grid'));
        else if ((e.key === 'Enter' || e.key === 'F2') && editable) { e.preventDefault(); onEdit(true); }
        else if (e.key.startsWith('Arrow')) { e.preventDefault(); const st = e.shiftKey ? 1 : 10; update({ x: Math.max(0, o.x + (e.key === 'ArrowLeft' ? -st : e.key === 'ArrowRight' ? st : 0)), y: Math.max(0, o.y + (e.key === 'ArrowUp' ? -st : e.key === 'ArrowDown' ? st : 0)) }, 'Move object'); }
        else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') { e.preventDefault(); if (e.shiftKey) useStore.getState().redo(); else useStore.getState().undo(); }
      }}>
      {o.kind === 'picture' && o.src && <img src={o.src} alt={o.alt ?? o.title ?? 'Picture'} draggable={false} className="h-full w-full select-none object-fill" style={{ border: o.stroke ? `2px solid ${o.stroke}` : undefined }} />}
      {textual && <TextObject o={o} w={g.w * zoom} h={g.h * zoom} zoom={zoom} editing={editing} onDone={text => { onEdit(false); if (text !== (o.text ?? '')) update({ text }, 'Edit text'); }} />}
      {o.kind === 'slicer' && (o.pivot ? <PivotSlicerBody o={o} zoom={zoom} /> : <SlicerBody o={o} sheet={sheet} zoom={zoom} />)}
      {o.kind === 'timeline' && <TimelineBody o={o} sheet={sheet} zoom={zoom} />}
      {o.kind === 'button' && <SheetButton o={o} zoom={zoom} />}
      {o.kind === 'smartart' && <SmartArtBody o={o} w={g.w * zoom} h={g.h * zoom} zoom={zoom} editing={editing} onDone={text => { onEdit(false); if (text !== (o.text ?? '')) update({ text }, 'Edit SmartArt text'); }} />}
      {o.kind === 'camera' && <CameraBody o={draft ? { ...o, ...draft } : o} zoom={zoom} />}
      {selected && primary && !editing && (
        <>
          <div className="absolute z-[1] flex items-center gap-0.5 whitespace-nowrap rounded-md border border-slate-200 bg-white p-0.5 shadow" style={{ top: toolbarTop(pane, pos.top, pos.height), right: toolbarRight(pane, pos.left, pos.width, 300) }} onPointerDown={e => e.stopPropagation()}>
            {(textual || o.kind === 'picture') && (
              <>
                {o.kind !== 'picture' && o.shape !== 'line' && <Swatch title="Fill" value={o.fill} onPick={c => update({ fill: c }, 'Shape fill')} />}
                {o.kind !== 'wordart' && <Swatch title="Outline" value={o.stroke} onPick={c => update({ stroke: c }, 'Shape outline')} ring />}
                {o.kind !== 'picture' && o.shape !== 'line' && (
                  <>
                    <Swatch title="Text colour" value={o.color} onPick={c => update({ color: c }, 'Text colour')} letter />
                    <select aria-label="Font size" className="h-7 rounded bg-slate-50 px-1 text-xs" value={o.fontSize ?? (o.kind === 'wordart' ? 40 : 12)} onChange={e => update({ fontSize: +e.target.value }, 'Font size')}>
                      {[9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 40, 48, 60, 72].map(n => <option key={n} value={n}>{n}</option>)}
                    </select>
                    <MiniBtn title="Bold" on={o.bold} onClick={() => update({ bold: !o.bold }, 'Bold')}><Bold className="h-3.5 w-3.5" /></MiniBtn>
                    <MiniBtn title="Italic" on={o.italic} onClick={() => update({ italic: !o.italic }, 'Italic')}><Italic className="h-3.5 w-3.5" /></MiniBtn>
                    <MiniBtn title="Align left" on={o.align === 'left'} onClick={() => update({ align: 'left' }, 'Align')}><AlignLeft className="h-3.5 w-3.5" /></MiniBtn>
                    <MiniBtn title="Centre" on={(o.align ?? 'center') === 'center'} onClick={() => update({ align: 'center' }, 'Align')}><AlignCenter className="h-3.5 w-3.5" /></MiniBtn>
                    <MiniBtn title="Align right" on={o.align === 'right'} onClick={() => update({ align: 'right' }, 'Align')}><AlignRight className="h-3.5 w-3.5" /></MiniBtn>
                  </>
                )}
              </>
            )}
            {o.kind === 'smartart' && (
              <>
                <select aria-label="SmartArt layout" className="h-7 rounded bg-slate-50 px-1 text-xs" value={o.layout ?? 'list'} onChange={e => update({ layout: e.target.value as SmartArtLayout }, 'Change SmartArt layout')}>
                  {SMARTART_LAYOUTS.map(l => <option key={l.layout} value={l.layout}>{l.label}</option>)}
                </select>
                <Swatch title="Colour" value={o.fill} onPick={c => update({ fill: c ?? '#4472c4' }, 'SmartArt colour')} />
                <Swatch title="Text colour" value={o.color} onPick={c => update({ color: c }, 'Text colour')} letter />
                <select aria-label="Font size" className="h-7 rounded bg-slate-50 px-1 text-xs" value={o.fontSize ?? 12} onChange={e => update({ fontSize: +e.target.value }, 'Font size')}>
                  {[8, 9, 10, 11, 12, 14, 16, 18, 20, 24].map(n => <option key={n} value={n}>{n}</option>)}
                </select>
                <MiniBtn title="Bold" on={o.bold} onClick={() => update({ bold: !o.bold }, 'Bold')}><Bold className="h-3.5 w-3.5" /></MiniBtn>
                <MiniBtn title="Edit text (Enter)" onClick={() => onEdit(true)}><span className="px-0.5 text-[11px] font-semibold">Text</span></MiniBtn>
              </>
            )}
            {o.kind === 'camera' && (
              <>
                <Swatch title="Outline" value={o.stroke} onPick={c => update({ stroke: c }, 'Picture outline')} ring />
                <MiniBtn title="Go to the pictured cells" onClick={() => goToSource(o)}><Crosshair className="h-3.5 w-3.5" /></MiniBtn>
                <MiniBtn title="Reset to the cells' size" onClick={() => resetCameraSize(sheet.id, o)}><Maximize2 className="h-3.5 w-3.5" /></MiniBtn>
              </>
            )}
            {interactive && <MiniBtn title="Clear filter" onClick={() => setSlicerFilter(sheet.id, o, null)}><FilterX className="h-3.5 w-3.5" /></MiniBtn>}
            <MiniBtn title="Bring to front" onClick={() => order(true)}><BringToFront className="h-3.5 w-3.5" /></MiniBtn>
            <MiniBtn title="Send to back" onClick={() => order(false)}><SendToBack className="h-3.5 w-3.5" /></MiniBtn>
            <MiniBtn title="Delete (Del)" danger onClick={remove}><Trash2 className="h-3.5 w-3.5" /></MiniBtn>
          </div>
          <div title="Drag to resize" className="absolute -bottom-1.5 -right-1.5 h-4 w-4 cursor-nwse-resize rounded-full border-2 border-blue-600 bg-white" style={{ touchAction: 'none' }}
            onPointerDown={e => onPointerDown(e, 'size')} onPointerMove={onPointerMove} onPointerUp={onPointerUp} />
        </>
      )}
    </div>
  );
}

/** Select the cells a linked picture shows (on their own sheet). */
function goToSource(o: SheetObject) {
  const s = useStore.getState();
  if (!o.range || !o.source || !s.wb.sheets.some(x => x.id === o.source)) return;
  s.setActiveSheet(o.source);
  s.select(o.source, { r: o.range.r1, c: o.range.c1 }, { r: o.range.r2, c: o.range.c2 });
  window.dispatchEvent(new Event('meebi:focus-grid'));
}

function resetCameraSize(sheetId: string, o: SheetObject) {
  const s = useStore.getState();
  const src = s.wb.sheets.find(x => x.id === o.source);
  if (!src || !o.range) return;
  const pic = cameraPicture(src, o.range, () => null, () => '');
  s.updateSheet(sheetId, sh => ({ ...sh, objects: (sh.objects ?? []).map(x => (x.id === o.id ? { ...x, w: pic.width, h: pic.height } : x)) }), 'Reset picture size');
}

function MiniBtn({ title, on, danger, onClick, children }: { title: string; on?: boolean; danger?: boolean; onClick: () => void; children: React.ReactNode }) {
  return <button type="button" title={title} aria-label={title} aria-pressed={on} className={cx('rounded p-1.5 text-slate-600', on ? 'bg-blue-50 text-blue-700' : danger ? 'hover:bg-red-50 hover:text-red-600' : 'hover:bg-slate-100')} onClick={onClick}>{children}</button>;
}

function Swatch({ title, value, onPick, ring, letter }: { title: string; value?: string; onPick: (c: string | undefined) => void; ring?: boolean; letter?: boolean }) {
  const [open, setOpen] = useState(false);
  return (
    <div className="relative">
      <button type="button" title={title} aria-label={title} className="flex h-7 w-7 items-center justify-center rounded hover:bg-slate-100" onClick={() => setOpen(v => !v)}>
        {letter ? <span className="text-sm font-bold" style={{ color: value ?? '#0f172a', textShadow: value === '#ffffff' ? '0 0 1px #000' : undefined }}>A</span>
          : <span className="block h-4 w-4 rounded-sm" style={ring ? { border: `3px solid ${value ?? 'transparent'}`, outline: '1px solid #cbd5e1' } : { background: value ?? 'transparent', outline: '1px solid #cbd5e1' }} />}
      </button>
      {open && (
        <div role="menu" className="absolute right-0 top-8 z-50 grid w-[132px] grid-cols-6 gap-1 rounded-md border border-slate-200 bg-white p-1.5 shadow-lg">
          {SWATCHES.map(c => (
            <button key={c} type="button" title={c === 'transparent' ? 'None' : c} className="h-4 w-4 rounded-sm border border-slate-300" style={{ background: c === 'transparent' ? 'repeating-linear-gradient(45deg,#fff 0 3px,#f87171 3px 4px)' : c }}
              onClick={() => { onPick(c === 'transparent' ? undefined : c); setOpen(false); }} />
          ))}
          <input type="color" aria-label="More colours" className="col-span-6 mt-1 h-6 w-full cursor-pointer" value={value && value.startsWith('#') ? value : '#000000'} onChange={e => onPick(e.target.value)} />
        </div>
      )}
    </div>
  );
}

function TextObject({ o, w, h, zoom, editing, onDone }: { o: SheetObject; w: number; h: number; zoom: number; editing: boolean; onDone: (text: string) => void }) {
  const ref = useRef<HTMLTextAreaElement>(null);
  useEffect(() => { if (editing) { ref.current?.focus({ preventScroll: true }); ref.current?.select(); } }, [editing]);
  const fs = (o.fontSize ?? (o.kind === 'wordart' ? 40 : 12)) * zoom * (o.kind === 'wordart' ? 1 : 1.2);
  const font: React.CSSProperties = {
    fontSize: fs, color: o.color ?? '#0f172a', fontWeight: o.bold ? 700 : undefined, fontStyle: o.italic ? 'italic' : undefined, textAlign: o.align ?? 'center',
    ...(o.kind === 'wordart' ? { fontFamily: 'Georgia, "Times New Roman", serif', WebkitTextStroke: o.stroke ? `${Math.max(1, fs / 28)}px ${o.stroke}` : undefined, textShadow: '2px 3px 3px rgba(0,0,0,0.25)', letterSpacing: '0.02em' } : {}),
  };
  const isLine = o.shape === 'line';
  const sw = 1.5 * zoom;
  return (
    <div className="relative h-full w-full">
      {o.kind === 'shape' && o.shape && (
        <svg className="absolute inset-0 overflow-visible" width={w} height={h} aria-hidden="true">
          {isLine
            ? <><path d={`M0,${h / 2} L${w - 8 * zoom},${h / 2}`} stroke={o.stroke ?? '#4472c4'} strokeWidth={2 * zoom} /><path d={`M${w - 10 * zoom},${h / 2 - 5 * zoom} L${w},${h / 2} L${w - 10 * zoom},${h / 2 + 5 * zoom} Z`} fill={o.stroke ?? '#4472c4'} /></>
            : <path d={shapePath(o.shape, Math.max(1, w - sw * 2), Math.max(1, h - sw * 2))} transform={`translate(${sw},${sw})`} fill={o.fill ?? 'none'} stroke={o.stroke ?? 'none'} strokeWidth={sw} />}
        </svg>
      )}
      {o.kind === 'textbox' && <div className="absolute inset-0" style={{ background: o.fill, border: o.stroke ? `1px solid ${o.stroke}` : undefined }} />}
      {!isLine && (editing ? (
        <textarea ref={ref} defaultValue={o.text ?? ''} aria-label="Text"
          className="absolute inset-0 resize-none bg-transparent p-2 outline-none"
          style={{ ...font, WebkitTextStroke: undefined }}
          onPointerDown={e => e.stopPropagation()} onMouseDown={e => e.stopPropagation()}
          onKeyDown={e => { e.stopPropagation(); if (e.key === 'Escape') { e.preventDefault(); onDone(e.currentTarget.value); } }}
          onBlur={e => onDone(e.currentTarget.value)} />
      ) : (
        <div className={cx('absolute inset-0 flex overflow-hidden whitespace-pre-wrap break-words p-2', o.kind === 'textbox' ? 'items-start' : 'items-center')}
          style={{ ...font, justifyContent: o.align === 'left' ? 'flex-start' : o.align === 'right' ? 'flex-end' : 'center' }}>
          <span className="w-full">{o.text || (o.kind === 'textbox' ? <span className="text-slate-400">Double-click to type</span> : '')}</span>
        </div>
      ))}
    </div>
  );
}

function useCellReaders(sheetId: string) {
  const engine = useStore(s => s.engine);
  const wb = useStore(s => s.wb);
  const gen = useStore(s => s.gen);
  return useMemo(() => {
    const sh = wb.sheets.find(x => x.id === sheetId)!;
    const value = (r: number, c: number): Value => engine.getValue(sheetId, r, c);
    const text = (r: number, c: number) => displayText(sh, r, c, value(r, c));
    return { value, text, gen };
  }, [engine, wb, gen, sheetId]);
}

/** A slicer connected to a PivotTable: the items of a source column; picking some filters the pivot. */
function PivotSlicerBody({ o, zoom }: { o: SheetObject; zoom: number }) {
  const def = useStore(s => s.wb.pivots.find(p => p.id === o.pivot));
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const field = useMemo(() => (def && o.field ? { table: def.tableId, column: o.field } : null), [def?.tableId, o.field]); // eslint-disable-line react-hooks/exhaustive-deps
  const items = useMemo(() => (field ? distinctValues(model, field) : []), [model, field, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  const crit = def?.filters.find(f => f.slicer && f.field.column === o.field && !f.field.dateLevel && f.values);
  const picked = crit?.values ? new Set(crit.values) : null;
  const [multi, setMulti] = useState(false);
  const toggle = (k: string, add: boolean) => {
    let next: Set<string>;
    if (add || multi) { next = new Set(picked ?? items.map(i => i.key)); if (next.has(k)) next.delete(k); else next.add(k); }
    else next = picked && picked.size === 1 && picked.has(k) ? new Set() : new Set([k]);
    pivotSlicerFilter(o, next.size && next.size < items.length ? [...next] : null);
  };
  const fs = Math.max(10, 12 * zoom);
  if (!def) return <div className="flex h-full items-center justify-center rounded-md border border-slate-300 bg-white p-2 text-center text-xs text-slate-500">The PivotTable for this slicer was deleted.</div>;
  return (
    <div className="flex h-full flex-col overflow-hidden rounded-md border border-slate-300 bg-white shadow-sm" style={{ fontSize: fs }}>
      <div className="flex shrink-0 items-center gap-1 border-b border-slate-200 px-2 py-1">
        <span className="min-w-0 flex-1 truncate font-semibold text-slate-700" title={`Filters ${def.name}`}>{o.title}</span>
        <button type="button" data-slicer-item title="Multi-select" aria-pressed={multi} className={cx('rounded px-1 text-[11px]', multi ? 'bg-blue-600 text-white' : 'text-slate-500 hover:bg-slate-100')} onClick={() => setMulti(m => !m)}>☰</button>
        <button type="button" data-slicer-item title="Clear filter" disabled={!picked} className="rounded p-0.5 text-slate-500 hover:bg-slate-100 disabled:opacity-30" onClick={() => pivotSlicerFilter(o, null)}><FilterX className="h-3.5 w-3.5" /></button>
      </div>
      <div className="min-h-0 flex-1 space-y-1 overflow-auto p-1.5">
        {items.map(it => {
          const on = !picked || picked.has(it.key);
          return (
            <button key={it.key} type="button" data-slicer-item onClick={e => toggle(it.key, e.ctrlKey || e.metaKey)}
              className={cx('block w-full truncate rounded border px-2 py-1 text-left', on ? 'border-blue-300 bg-blue-100 text-blue-900' : 'border-slate-200 bg-white text-slate-400')}>
              {it.label || '(Blank)'}
            </button>
          );
        })}
      </div>
    </div>
  );
}

function SlicerBody({ o, sheet, zoom }: { o: SheetObject; sheet: Sheet; zoom: number }) {
  const { text } = useCellReaders(sheet.id);
  const values = useMemo(() => (o.range && o.col !== undefined ? slicerValues(o.range, o.col, text) : []), [o.range, o.col, text]);
  const crit = o.col !== undefined && sheet.filter && sheet.filter.range.r1 === o.range?.r1 ? sheet.filter.criteria[o.col] : undefined;
  const picked = crit?.kind === 'values' ? new Set(crit.values) : null;
  const [multi, setMulti] = useState(false);
  const toggle = (v: string, add: boolean) => {
    let next: Set<string>;
    if (add || multi) { next = new Set(picked ?? []); if (next.has(v)) next.delete(v); else next.add(v); }
    else next = picked && picked.size === 1 && picked.has(v) ? new Set() : new Set([v]);
    setSlicerFilter(sheet.id, o, next.size && next.size < values.length ? [...next] : null);
  };
  const fs = Math.max(10, 12 * zoom);
  return (
    <div className="flex h-full flex-col overflow-hidden rounded-md border border-slate-300 bg-white shadow-sm" style={{ fontSize: fs }}>
      <div className="flex shrink-0 items-center gap-1 border-b border-slate-200 px-2 py-1">
        <span className="min-w-0 flex-1 truncate font-semibold text-slate-700">{o.title}</span>
        <button type="button" data-slicer-item title="Multi-select" aria-pressed={multi} className={cx('rounded px-1 text-[11px]', multi ? 'bg-blue-600 text-white' : 'text-slate-500 hover:bg-slate-100')} onClick={() => setMulti(m => !m)}>☰</button>
        <button type="button" data-slicer-item title="Clear filter" disabled={!picked} className="rounded p-0.5 text-slate-500 hover:bg-slate-100 disabled:opacity-30" onClick={() => setSlicerFilter(sheet.id, o, null)}><FilterX className="h-3.5 w-3.5" /></button>
      </div>
      <div className="min-h-0 flex-1 space-y-1 overflow-auto p-1.5">
        {values.map(v => {
          const on = !picked || picked.has(v);
          return (
            <button key={v} type="button" data-slicer-item onClick={e => toggle(v, e.ctrlKey || e.metaKey)}
              className={cx('block w-full truncate rounded border px-2 py-1 text-left', on ? 'border-blue-300 bg-blue-100 text-blue-900' : 'border-slate-200 bg-white text-slate-400')}>
              {v || '(Blank)'}
            </button>
          );
        })}
      </div>
    </div>
  );
}

function TimelineBody({ o, sheet, zoom }: { o: SheetObject; sheet: Sheet; zoom: number }) {
  const { value, text } = useCellReaders(sheet.id);
  const [level, setLevel] = useState<TimelineLevel>('months');
  const [anchor, setAnchor] = useState<number | null>(null);
  const periods = useMemo(() => (o.range && o.col !== undefined ? timelinePeriods(o.range, o.col, value, text, level) : []), [o.range, o.col, value, text, level]);
  const crit = o.col !== undefined && sheet.filter && sheet.filter.range.r1 === o.range?.r1 ? sheet.filter.criteria[o.col] : undefined;
  const picked = crit?.kind === 'values' ? new Set(crit.values) : null;
  const isOn = (i: number) => !picked || periods[i].texts.some(t => picked.has(t));
  const pick = (i: number, extend: boolean) => {
    const a = extend && anchor !== null ? anchor : i;
    if (!extend) setAnchor(i);
    const [lo, hi] = a < i ? [a, i] : [i, a];
    const texts = periods.slice(lo, hi + 1).flatMap(p => p.texts);
    setSlicerFilter(sheet.id, o, lo === 0 && hi === periods.length - 1 ? null : texts);
  };
  const onIdx = periods.map((_, i) => i).filter(i => picked && isOn(i));
  const span = picked && onIdx.length ? `${periods[onIdx[0]].label} ${periods[onIdx[0]].year}${onIdx.length > 1 ? ` to ${periods[onIdx[onIdx.length - 1]].label} ${periods[onIdx[onIdx.length - 1]].year}` : ''}` : 'All periods';
  const fs = Math.max(10, 12 * zoom);
  return (
    <div className="flex h-full flex-col overflow-hidden rounded-md border border-slate-300 bg-white shadow-sm" style={{ fontSize: fs }}>
      <div className="flex shrink-0 items-center gap-2 border-b border-slate-200 px-2 py-1">
        <span className="truncate font-semibold text-slate-700">{o.title}</span>
        <span className="min-w-0 flex-1 truncate text-slate-500">{level === 'years' ? span.replace(/^(\d{4}) \1/, '$1').replace(/(\d{4}) (\d{4})/g, '$1') : span}</span>
        <select data-slicer-item aria-label="Time level" className="rounded border border-slate-200 bg-white px-1 text-[11px]" value={level} onChange={e => { setLevel(e.target.value as TimelineLevel); setAnchor(null); }}>
          <option value="years">Years</option><option value="quarters">Quarters</option><option value="months">Months</option>
        </select>
        <button type="button" data-slicer-item title="Clear filter" disabled={!picked} className="rounded p-0.5 text-slate-500 hover:bg-slate-100 disabled:opacity-30" onClick={() => setSlicerFilter(sheet.id, o, null)}><FilterX className="h-3.5 w-3.5" /></button>
      </div>
      {periods.length ? (
        <div className="min-h-0 flex-1 overflow-x-auto overflow-y-hidden px-2 pb-1 pt-1">
          <div className="flex h-full gap-px">
            {periods.map((p, i) => (
              <div key={p.key} className="flex min-w-[38px] flex-1 flex-col">
                <div className="h-4 text-[10px] text-slate-500">{level !== 'years' && (i === 0 || periods[i - 1].year !== p.year) ? p.year : ''}</div>
                <button type="button" data-slicer-item title={`${p.label} ${level === 'years' ? '' : p.year}`.trim()} onClick={e => pick(i, e.shiftKey)}
                  className={cx('mt-auto h-6 rounded-sm text-[10px]', isOn(i) ? 'bg-blue-500 text-white hover:bg-blue-600' : 'bg-slate-200 text-slate-500 hover:bg-slate-300')}>{p.label}</button>
              </div>
            ))}
          </div>
        </div>
      ) : <div className="flex flex-1 items-center justify-center px-3 text-center text-slate-500">This column has no dates.</div>}
    </div>
  );
}

// ── sparklines in cells ──────────────────────────────────────────────────

export function SparklineSvg({ sp, w, h, value }: { sp: Sparkline; w: number; h: number; value: (r: number, c: number) => Value }) {
  const vals = sparkValues(sp, value);
  const geo = sparkGeometry(sp.type, vals, w, h, 3);
  const color = sp.color ?? '#2f5597';
  const firstI = vals.findIndex(v => v !== null);
  let lastI = -1;
  for (let i = vals.length - 1; i >= 0; i--) if (vals[i] !== null) { lastI = i; break; }
  // the points Excel's Sparkline > Show options pick out, in its default colours
  const special = (m: SparkMark): string | null =>
    (sp.high && m.kind === 'high') ? '#00b050'
      : (sp.low && m.kind === 'low') ? '#c00000'
        : (sp.first && m.i === firstI) ? '#7030a0'
          : (sp.last && m.i === lastI) ? '#ed7d31'
            : (m.v < 0 && (sp.negative || sp.type !== 'line')) ? '#c00000'
              : null;
  return (
    <svg className="pointer-events-none absolute inset-0" width={w} height={h} aria-hidden="true">
      {sp.axis && geo.zeroY !== undefined && <line x1={2} x2={w - 2} y1={geo.zeroY} y2={geo.zeroY} stroke="#64748b" strokeWidth={0.75} />}
      {geo.path && <path d={geo.path} fill="none" stroke={color} strokeWidth={1.4} strokeLinejoin="round" />}
      {sp.type === 'line'
        ? geo.marks.filter(m => sp.markers || special(m)).map((m, i) => <circle key={i} cx={m.x} cy={m.y} r={2} fill={special(m) ?? color} />)
        : geo.marks.map((m, i) => <rect key={i} x={m.x} y={m.y} width={Math.max(1, m.w)} height={m.h} fill={special(m) ?? color} />)}
    </svg>
  );
}

// ── dialogs ──────────────────────────────────────────────────────────────

export function SparklineDialog({ onClose, type }: { onClose: () => void; type: Sparkline['type'] }) {
  const { s, sheet } = active();
  const sel = s.selectedRange(sheet.id);
  const used = usedExtent(sheet);
  const data0 = { ...sel, r2: Math.min(sel.r2, Math.max(sel.r1, used.rows - 1)) };
  const at0 = data0.r1 === data0.r2 ? { r1: data0.r1, c1: data0.c2 + 1, r2: data0.r1, c2: data0.c2 + 1 } : data0.c1 === data0.c2 ? { r1: data0.r2 + 1, c1: data0.c1, r2: data0.r2 + 1, c2: data0.c1 } : { r1: data0.r1, c1: data0.c2 + 1, r2: data0.r2, c2: data0.c2 + 1 };
  const [kind, setKind] = useState<Sparkline['type']>(type);
  const [dataText, setDataText] = useState(rangeToA1(data0));
  const [atText, setAtText] = useState(rangeToA1(at0));
  const [color, setColor] = useState('#2f5597');
  const [high, setHigh] = useState(false);
  const [low, setLow] = useState(false);
  const [markers, setMarkers] = useState(false);
  const [err, setErr] = useState('');
  const ok = () => {
    const data = parseRange(dataText.trim()), at = parseRange(atText.trim());
    if (!data || !at) { setErr('Type ranges like B2:M2 and N2.'); return; }
    const plan = planSparklines(data, at, kind, color, () => newId('sp'));
    if (typeof plan === 'string') { setErr(plan); return; }
    const withOpts = plan.map(p => ({ ...p, high: high || undefined, low: low || undefined, markers: markers || undefined }));
    const keys = new Set(withOpts.map(p => `${p.at.r}:${p.at.c}`));
    s.updateSheet(sheet.id, sh => ({ ...sh, sparklines: [...(sh.sparklines ?? []).filter(x => !keys.has(`${x.at.r}:${x.at.c}`)), ...withOpts] }), 'Insert sparklines');
    s.toast(`Added ${withOpts.length} sparkline${withOpts.length > 1 ? 's' : ''}.`, 'success');
    onClose();
  };
  return (
    <Modal title="Create sparklines" onClose={onClose} width={440}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={ok}>OK</Btn></>}>
      <div className="space-y-3">
        <Field label="Type"><Select value={kind} onChange={v => setKind(v as Sparkline['type'])} options={[{ value: 'line', label: 'Line' }, { value: 'column', label: 'Column' }, { value: 'winloss', label: 'Win/Loss' }]} /></Field>
        <Field label="Data range" hint="The numbers to draw: one row (or column) per sparkline."><TextInput className="font-mono" value={dataText} onChange={e => { setDataText(e.target.value); setErr(''); }} /></Field>
        <Field label="Location range" hint="Where the sparklines go: one cell per row of data."><TextInput className="font-mono" value={atText} onChange={e => { setAtText(e.target.value); setErr(''); }} /></Field>
        <div className="flex flex-wrap items-center gap-3">
          <label className="flex items-center gap-2 text-sm text-slate-700">Colour <input type="color" aria-label="Sparkline colour" value={color} onChange={e => setColor(e.target.value)} className="h-7 w-10 cursor-pointer" /></label>
          <Checkbox checked={high} onChange={setHigh} label="High point" />
          <Checkbox checked={low} onChange={setLow} label="Low point" />
          {kind === 'line' && <Checkbox checked={markers} onChange={setMarkers} label="Markers" />}
        </div>
        {err && <p className="text-sm text-red-600">{err}</p>}
      </div>
    </Modal>
  );
}

export function SlicerDialog({ onClose, kind }: { onClose: () => void; kind: 'slicer' | 'timeline' }) {
  const { s, sheet } = active();
  const range = useMemo(() => slicerRange(), []);
  const cols = useMemo(() => {
    if (!range) return [];
    const out: { col: number; name: string; dates: boolean }[] = [];
    for (let c = range.c1; c <= range.c2; c++) {
      const name = String(s.engine.getValue(sheet.id, range.r1, c) ?? '') || colToLetters(c);
      let dates = 0, n = 0;
      for (let r = range.r1 + 1; r <= Math.min(range.r2, range.r1 + 200); r++) {
        const v = s.engine.getValue(sheet.id, r, c);
        if (v === null || v === '') continue;
        n++;
        if (typeof v === 'number' && isDateFormat(getStyle(sheet, r, c)?.nf)) dates++;
      }
      out.push({ col: c, name, dates: n > 0 && dates / n > 0.6 });
    }
    return out;
  }, [range, s, sheet]);
  const options = kind === 'timeline' ? cols.filter(c => c.dates) : cols;
  const [picked, setPicked] = useState<Set<number>>(() => new Set(kind === 'timeline' && options[0] ? [options[0].col] : []));
  const ok = () => { if (range && picked.size) insertSlicers(range, [...picked].sort((a, b) => a - b), kind); onClose(); };
  return (
    <Modal title={kind === 'timeline' ? 'Insert timelines' : 'Insert slicers'} onClose={onClose} width={380}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={!picked.size} onClick={ok}>OK</Btn></>}>
      {!range ? <p className="text-sm text-slate-600">Click inside a table or a block of data with a header row first.</p>
        : !options.length ? <p className="text-sm text-slate-600">{kind === 'timeline' ? 'This data has no date column. A timeline needs dates.' : 'No columns found.'}</p>
          : (
            <div className="space-y-1">
              <p className="mb-2 text-xs text-slate-500">{rangeToA1(range)} · pick the columns to filter with {kind === 'timeline' ? 'a timeline' : 'buttons'}.</p>
              <div className="grid max-h-72 grid-cols-2 gap-x-4 gap-y-1.5 overflow-auto">
                {options.map(c => <Checkbox key={c.col} checked={picked.has(c.col)} onChange={b => setPicked(p => { const n = new Set(p); if (b) n.add(c.col); else n.delete(c.col); return n; })} label={c.name} />)}
              </div>
            </div>
          )}
    </Modal>
  );
}

const SYMBOLS: Record<string, string> = {
  'Common': '©®™°±×÷≠≈≤≥∞√∑∏πµ¶§•…‰′″‹›«»¡¿',
  'Currency': '₹$€£¥¢₩₽₺₫₦₱₪฿₴₸₿¤',
  'Arrows': '←↑→↓↔↕⇐⇑⇒⇓⇔↖↗↘↙➔➜➤▲▼◀▶△▽',
  'Maths': '∀∂∃∅∇∈∉∋∩∪∫∴∵∼≅≡⊂⊃⊆⊇⊕⊗⊥⋅½⅓⅔¼¾⅛¹²³ⁿ',
  'Greek': 'αβγδεζηθικλμνξοπρστυφχψωΑΒΓΔΘΛΞΠΣΦΨΩ',
  'Shapes and marks': '✓✔✗✘★☆●○◆◇■□▪▫◉◎♠♣♥♦☀☁☂☎✉✈⚑⚐⚠',
};

export function SymbolDialog({ onClose }: { onClose: () => void }) {
  const [cat, setCat] = useState('Common');
  const [recent, setRecent] = useState<string[]>(() => { try { return JSON.parse(localStorage.getItem('meebi:symbols') ?? '[]'); } catch { return []; } });
  const put = (ch: string) => {
    const s = useStore.getState();
    const ed = useEdit.getState();
    if (ed.active) { ed.setText(ed.text.slice(0, ed.caret) + ch + ed.text.slice(ed.caret), ed.caret + ch.length); }
    else {
      const sel = s.selectedRange();
      const raw = s.wb.sheets.find(x => x.id === s.activeSheetId)?.rows[sel.r1]?.[sel.c1];
      ed.start(s.activeSheetId, sel.r1, sel.c1, (raw === null || raw === undefined ? '' : String(raw)) + ch, 'edit');
    }
    const next = [ch, ...recent.filter(x => x !== ch)].slice(0, 16);
    setRecent(next);
    try { localStorage.setItem('meebi:symbols', JSON.stringify(next)); } catch { /* storage off */ }
  };
  return (
    <Modal title="Symbol" onClose={onClose} width={460} footer={<Btn onClick={onClose}>Close</Btn>}>
      <div className="mb-2 flex flex-wrap gap-1">
        {Object.keys(SYMBOLS).map(k => <button key={k} type="button" onClick={() => setCat(k)} className={cx('rounded-md px-2 py-1 text-xs', cat === k ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200')}>{k}</button>)}
      </div>
      <div className="grid grid-cols-10 gap-1">
        {[...SYMBOLS[cat]].map(ch => <button key={ch} type="button" title={`U+${ch.codePointAt(0)!.toString(16).toUpperCase().padStart(4, '0')}`} onClick={() => put(ch)} className="h-9 rounded border border-slate-200 text-lg hover:border-blue-400 hover:bg-blue-50">{ch}</button>)}
      </div>
      {!!recent.length && (
        <div className="mt-3">
          <div className="mb-1 text-xs text-slate-500">Recently used</div>
          <div className="flex flex-wrap gap-1">{recent.map(ch => <button key={ch} type="button" onClick={() => put(ch)} className="h-8 w-8 rounded border border-slate-200 text-base hover:bg-blue-50">{ch}</button>)}</div>
        </div>
      )}
      <p className="mt-3 text-xs text-slate-500">Each click types the symbol into the active cell. Press Enter in the sheet to keep it.</p>
    </Modal>
  );
}

/** Opens the matching dialog from Insert (kept here so the ribbon only fires events). */
export function ObjectDialogs() {
  const [d, setD] = useState<{ kind: 'sparkline'; type: Sparkline['type'] } | { kind: 'slicer' | 'timeline' | 'symbol' | 'headerFooter' | 'camera' } | null>(null);
  useEffect(() => {
    const h = (e: Event) => setD((e as CustomEvent).detail);
    window.addEventListener('meebi:object-dialog', h);
    return () => window.removeEventListener('meebi:object-dialog', h);
  }, []);
  useUi(x => x.dialog);
  if (!d) return null;
  const close = () => setD(null);
  if (d.kind === 'sparkline') return <SparklineDialog type={d.type} onClose={close} />;
  if (d.kind === 'symbol') return <SymbolDialog onClose={close} />;
  if (d.kind === 'headerFooter') return <HeaderFooterDialog onClose={close} />;
  if (d.kind === 'camera') return <CameraDialog onClose={close} onInsert={insertCamera} />;
  return <SlicerDialog kind={d.kind} onClose={close} />;
}

export function openObjectDialog(detail: { kind: 'sparkline'; type: Sparkline['type'] } | { kind: 'slicer' | 'timeline' | 'symbol' | 'headerFooter' | 'camera' }) {
  window.dispatchEvent(new CustomEvent('meebi:object-dialog', { detail }));
}
