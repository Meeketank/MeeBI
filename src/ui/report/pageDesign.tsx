// Page design: page size, page background and wallpaper, like the canvas settings in
// Power BI's Format pane when no visual is selected.

import { useRef, type CSSProperties, type ReactNode } from 'react';
import { ImagePlus, X } from 'lucide-react';
import type { PageCanvas, PageSize, ReportPage, ReportTheme } from '../../engine/types';
import { useStore } from '../../store/store';
import { Btn, Field, Select, TextInput } from '../common';

export const PAGE_SIZES: { value: PageSize; label: string; w?: number; h?: number }[] = [
  { value: 'dynamic', label: 'Dynamic (fills the screen)' },
  { value: '16:9', label: '16:9 (1280 x 720)', w: 1280, h: 720 },
  { value: '4:3', label: '4:3 (960 x 720)', w: 960, h: 720 },
  { value: 'letter', label: 'Letter (816 x 1056)', w: 816, h: 1056 },
  { value: 'custom', label: 'Custom' },
];

export function pageDims(c?: PageCanvas): { w: number; h: number } | null {
  if (!c?.size || c.size === 'dynamic') return null;
  if (c.size === 'custom') return { w: Math.max(200, c.width ?? 1280), h: Math.max(200, c.height ?? 720) };
  const p = PAGE_SIZES.find(x => x.value === c.size);
  return p?.w && p.h ? { w: p.w, h: p.h } : null;
}

const FIT: Record<NonNullable<PageCanvas['fit']>, Pick<CSSProperties, 'backgroundSize' | 'backgroundRepeat' | 'backgroundPosition'>> = {
  normal: { backgroundSize: 'auto', backgroundRepeat: 'no-repeat', backgroundPosition: 'center' },
  fit: { backgroundSize: 'contain', backgroundRepeat: 'no-repeat', backgroundPosition: 'center' },
  fill: { backgroundSize: 'cover', backgroundRepeat: 'no-repeat', backgroundPosition: 'center' },
};

const layer = (color?: string, image?: string, transparency = 0, fit: PageCanvas['fit'] = 'fill'): CSSProperties | null => {
  if (!color && !image) return null;
  return { backgroundColor: color, backgroundImage: image ? `url("${image}")` : undefined, ...(image ? FIT[fit] : {}), opacity: 1 - Math.min(100, Math.max(0, transparency)) / 100 };
};

/** What sits behind the visuals: the wallpaper around a sized page, or on a page that
 *  fills the screen its own background (falling back to the wallpaper). */
export function CanvasLayers({ canvas }: { canvas?: PageCanvas }) {
  const page = layer(canvas?.color, canvas?.image, canvas?.transparency, canvas?.fit);
  const wall = layer(canvas?.wallpaper, canvas?.wallpaperImage, canvas?.wallpaperTransparency, 'fill');
  const st = pageDims(canvas) ? wall : page ?? wall;
  return st ? <div aria-hidden className="pointer-events-none absolute inset-0 -z-10" style={st} /> : null;
}

/** The page itself: sized to the chosen page size (or the whole width), with its background. */
export function PageFrame({ canvas, theme, children }: { canvas?: PageCanvas; theme: ReportTheme; children: ReactNode }) {
  const dims = pageDims(canvas);
  const bg = dims ? layer(canvas?.color, canvas?.image, canvas?.transparency, canvas?.fit) : null;
  const sized: CSSProperties = dims ? { width: `min(100%, ${dims.w}px)`, aspectRatio: `${dims.w} / ${dims.h}`, background: canvas?.color || canvas?.image ? undefined : theme.background, boxShadow: '0 1px 3px rgb(15 23 42 / 0.15)' } : {};
  return (
    <div className={dims ? 'relative mx-auto' : 'relative'} style={{ ...sized, marginTop: dims && canvas?.align === 'middle' ? 'auto' : undefined, marginBottom: dims && canvas?.align === 'middle' ? 'auto' : undefined }} data-page-size={canvas?.size ?? 'dynamic'}>
      {bg && <div aria-hidden className="pointer-events-none absolute inset-0" style={bg} />}
      <div className={dims ? 'relative p-2' : 'relative'}>{children}</div>
    </div>
  );
}

function readImage(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result));
    r.onerror = () => reject(r.error);
    r.readAsDataURL(file);
  });
}

function ImagePick({ value, onChange, label }: { value?: string; onChange: (url: string | undefined) => void; label: string }) {
  const ref = useRef<HTMLInputElement>(null);
  const s = useStore.getState;
  return (
    <div className="flex items-center gap-2">
      {value && <span className="h-8 w-12 rounded border border-slate-200 bg-cover bg-center" style={{ backgroundImage: `url("${value}")` }} />}
      <Btn size="sm" onClick={() => ref.current?.click()}><ImagePlus className="h-3.5 w-3.5" />{value ? 'Change image' : label}</Btn>
      {value && <Btn size="sm" variant="ghost" onClick={() => onChange(undefined)} title="Remove the image"><X className="h-3.5 w-3.5" /></Btn>}
      <input ref={ref} type="file" accept="image/*" className="hidden" onChange={async e => {
        const f = e.target.files?.[0]; e.target.value = '';
        if (!f) return;
        if (f.size > 3_000_000) { s().toast('That image is over 3 MB. Pick a smaller one so the report stays quick to open.', 'error'); return; }
        onChange(await readImage(f));
      }} />
    </div>
  );
}

function ColorPick({ value, fallback, onChange, label }: { value?: string; fallback: string; onChange: (c: string | undefined) => void; label: string }) {
  return (
    <div className="flex items-center justify-between gap-2 text-xs text-slate-700">
      <span>{label}</span>
      <span className="flex items-center gap-1">
        {value && <button type="button" className="text-[11px] text-blue-600 hover:underline" onClick={() => onChange(undefined)}>Reset</button>}
        <span className="relative h-6 w-10 overflow-hidden rounded border border-slate-200" style={{ background: value ?? fallback }}>
          <input type="color" value={value ?? fallback} onChange={e => onChange(e.target.value)} className="absolute inset-0 cursor-pointer opacity-0" aria-label={label} />
        </span>
      </span>
    </div>
  );
}

function Transparency({ value, onChange, label }: { value?: number; onChange: (n: number) => void; label: string }) {
  return (
    <label className="flex items-center justify-between gap-2 text-xs text-slate-700">
      <span>{label}</span>
      <span className="flex items-center gap-2">
        <input type="range" min={0} max={100} step={5} value={value ?? 0} onChange={e => onChange(Number(e.target.value))} className="w-24" aria-label={label} />
        <span className="w-8 text-right tabular-nums">{value ?? 0}%</span>
      </span>
    </label>
  );
}

const Section = ({ title, children }: { title: string; children: ReactNode }) => (
  <div className="space-y-1.5">
    <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">{title}</div>
    {children}
  </div>
);

/** Page size, page background and wallpaper of one page, with a button to use them on every page. */
export function PageDesign({ page, theme }: { page: ReportPage; theme: ReportTheme }) {
  const s = useStore.getState;
  const c = page.canvas ?? {};
  const set = (patch: Partial<PageCanvas>, label = 'Page design') => s().updatePage(p => {
    const next: PageCanvas = { ...p.canvas, ...patch };
    for (const k of Object.keys(next) as (keyof PageCanvas)[]) if (next[k] === undefined) delete next[k];
    return { ...p, canvas: Object.keys(next).length ? next : undefined };
  }, label);
  const report = useStore(st => st.wb.reports.find(r => r.pages.some(p => p.id === page.id)));
  const toAll = () => {
    if (!report) return;
    s().updateReport(report.id, r => ({ ...r, pages: r.pages.map(p => ({ ...p, canvas: page.canvas ? { ...page.canvas } : undefined })) }), 'Page design on every page');
    s().toast('Every page now uses this page size, background and wallpaper.', 'success');
  };
  return (
    <div className="space-y-4">
      <Section title="Canvas settings">
        <Field label="Page size"><Select value={c.size ?? 'dynamic'} onChange={v => set({ size: v as PageSize }, 'Page size')} options={PAGE_SIZES.map(p => ({ value: p.value, label: p.label }))} /></Field>
        {c.size === 'custom' && (
          <div className="grid grid-cols-2 gap-2">
            <Field label="Width (px)"><TextInput type="number" min={200} max={4000} value={c.width ?? 1280} onChange={e => set({ width: Number(e.target.value) || undefined }, 'Page size')} /></Field>
            <Field label="Height (px)"><TextInput type="number" min={200} max={8000} value={c.height ?? 720} onChange={e => set({ height: Number(e.target.value) || undefined }, 'Page size')} /></Field>
          </div>
        )}
        {c.size && c.size !== 'dynamic' && (
          <Field label="Vertical alignment"><Select value={c.align ?? 'top'} onChange={v => set({ align: v as 'top' })} options={[{ value: 'top', label: 'Top' }, { value: 'middle', label: 'Middle' }]} /></Field>
        )}
      </Section>
      <Section title="Canvas background">
        <ColorPick label="Colour" value={c.color} fallback={theme.background} onChange={v => set({ color: v }, 'Page background')} />
        <ImagePick label="Add image" value={c.image} onChange={v => set({ image: v }, 'Page background image')} />
        {c.image && <Field label="Image fit"><Select value={c.fit ?? 'fill'} onChange={v => set({ fit: v as 'fill' })} options={[{ value: 'normal', label: 'Normal' }, { value: 'fit', label: 'Fit' }, { value: 'fill', label: 'Fill' }]} /></Field>}
        <Transparency label="Transparency" value={c.transparency} onChange={n => set({ transparency: n || undefined }, 'Page background transparency')} />
      </Section>
      <Section title="Wallpaper">
        <ColorPick label="Colour" value={c.wallpaper} fallback={theme.background} onChange={v => set({ wallpaper: v }, 'Wallpaper')} />
        <ImagePick label="Add image" value={c.wallpaperImage} onChange={v => set({ wallpaperImage: v }, 'Wallpaper image')} />
        <Transparency label="Transparency" value={c.wallpaperTransparency} onChange={n => set({ wallpaperTransparency: n || undefined }, 'Wallpaper transparency')} />
      </Section>
      <div className="flex flex-wrap gap-2">
        <Btn size="sm" onClick={toAll} disabled={!report || report.pages.length < 2}>Use on every page</Btn>
        {page.canvas && <Btn size="sm" variant="ghost" onClick={() => s().updatePage(p => ({ ...p, canvas: undefined }), 'Reset page design')}>Reset page design</Btn>}
      </div>
    </div>
  );
}
