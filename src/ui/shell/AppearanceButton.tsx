// The Appearance button in the title bar (and on the home screen): mode, accent colour and density.

import { useRef, useState } from 'react';
import { Check, Monitor, Moon, Palette, Sun } from 'lucide-react';
import { Popover, cx, type AnchorRect } from '../common';
import { ACCENTS, DENSITIES, isDark, useAppearance, type Mode } from './appearance';

const MODES: { id: Mode; name: string; icon: typeof Sun }[] = [
  { id: 'light', name: 'Light', icon: Sun },
  { id: 'dark', name: 'Dark', icon: Moon },
  { id: 'system', name: 'System', icon: Monitor },
];

function Segments<T extends string>({ label, value, options, onPick }: { label: string; value: T; options: { id: T; name: string; icon?: typeof Sun }[]; onPick: (v: T) => void }) {
  return (
    <div role="radiogroup" aria-label={label} className="grid auto-cols-fr grid-flow-col gap-1 rounded-lg bg-slate-100 p-1">
      {options.map(o => (
        <button key={o.id} type="button" role="radio" aria-checked={value === o.id} onClick={() => onPick(o.id)}
          className={cx('flex items-center justify-center gap-1.5 rounded-md px-2 py-1.5 text-xs font-medium transition-colors', value === o.id ? 'bg-white text-blue-700 shadow-sm' : 'text-slate-600 hover:text-slate-900')}>
          {o.icon && <o.icon className="h-3.5 w-3.5" />}{o.name}
        </button>
      ))}
    </div>
  );
}

export function AppearancePanel() {
  const a = useAppearance();
  return (
    <div className="w-72 space-y-3 p-3">
      <div>
        <div className="mb-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Mode</div>
        <Segments label="Mode" value={a.mode} options={MODES} onPick={mode => a.set({ mode })} />
      </div>
      <div>
        <div className="mb-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Accent colour</div>
        <div role="radiogroup" aria-label="Accent colour" className="flex items-center justify-between">
          {ACCENTS.map(c => (
            <button key={c.id} type="button" role="radio" aria-checked={a.accent === c.id} aria-label={c.name} title={c.name} onClick={() => a.set({ accent: c.id })}
              className={cx('flex h-7 w-7 items-center justify-center rounded-full text-white transition-transform hover:scale-110', a.accent === c.id && 'ring-2 ring-slate-400 ring-offset-2 ring-offset-white')} style={{ background: c.swatch }}>
              {a.accent === c.id && <Check className="h-3.5 w-3.5" />}
            </button>
          ))}
        </div>
      </div>
      <div>
        <div className="mb-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Density</div>
        <Segments label="Density" value={a.density} options={DENSITIES} onPick={density => a.set({ density })} />
      </div>
      <p className="text-[11px] leading-snug text-slate-500">Kept on this device. Sheet cells and report pages keep their own colours, so what you export looks the same.</p>
    </div>
  );
}

/** `paletteClass` applies to the Appearance (palette) button alone; the light/dark toggle beside it is the quick path. */
export function AppearanceButton({ className, paletteClass }: { className?: string; paletteClass?: string }) {
  const [rect, setRect] = useState<AnchorRect | null>(null);
  const btn = useRef<HTMLButtonElement>(null);
  const a = useAppearance();
  const dark = isDark(a);
  return (
    <>
      {/* shows where a click goes: a sun in dark mode (to light), a moon in light mode (to dark) */}
      <button type="button" title={dark ? 'Switch to light mode' : 'Switch to dark mode'} aria-label={dark ? 'Switch to light mode' : 'Switch to dark mode'} onClick={() => a.set({ mode: dark ? 'light' : 'dark' })}
        className={cx('inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-600 transition-colors hover:bg-slate-100 hover:text-slate-900', className)}>
        {dark ? <Sun className="h-4 w-4" /> : <Moon className="h-4 w-4" />}
      </button>
      <button ref={btn} type="button" title="Appearance: light or dark, accent colour, density" aria-label="Appearance" aria-expanded={!!rect}
        onClick={() => setRect(rect ? null : btn.current!.getBoundingClientRect())}
        className={cx('inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-600 transition-colors hover:bg-slate-100 hover:text-slate-900 max-sm:hidden', className, paletteClass)}>
        <Palette className="h-4 w-4" />
      </button>
      {rect && <Popover anchor={rect} align="end" ignore={btn} onClose={() => setRect(null)}><AppearancePanel /></Popover>}
    </>
  );
}
