/** @type {import('tailwindcss').Config} */
import colors from 'tailwindcss/colors';
import plugin from 'tailwindcss/plugin';

// ── App themes ────────────────────────────────────────────────────────────
// Every utility colour reads a CSS variable, so the whole app can change mode (light or dark) and
// accent colour without touching a single component. Three sets of variables per colour, because a
// shade means something different depending on where it is used:
//   --c-*  fills (backgrounds, gradients, svg fills)
//   --t-*  text
//   --b-*  lines (borders, dividers, rings, outlines)
// In dark mode light fills turn dark, dark text turns light and light lines turn dark, while
// strong fills (a blue button) and text meant for dark fills (text-slate-200) stay as they are.

const SHADES = [50, 100, 200, 300, 400, 500, 600, 700, 800, 900, 950];
const HUES = ['red', 'orange', 'amber', 'yellow', 'lime', 'green', 'emerald', 'teal', 'cyan', 'sky', 'blue', 'indigo', 'violet', 'purple', 'fuchsia', 'pink', 'rose'];
export const ACCENTS = ['blue', 'indigo', 'violet', 'rose', 'orange', 'emerald', 'teal'];

const rgb = hex => [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16));
const triplet = c => (Array.isArray(c) ? c : rgb(c)).map(n => Math.round(n)).join(' ');
const mix = (a, b, t) => rgb(a).map((n, i) => n + (rgb(b)[i] - n) * t);

const DARK = {
  surface: '#151a25',
  fill: { 50: '#0e121a', 100: '#1d2331', 200: '#272e3e', 300: '#343c4e', 400: '#4b5569', 500: '#64748b', 600: '#3f495d', 700: '#373f52', 800: '#30384a', 900: '#2a3142', 950: '#0a0d13' },
  text: { 50: '#f8fafc', 100: '#eef2f7', 200: '#d5dce6', 300: '#7c899e', 400: '#8b98ac', 500: '#9ba8bb', 600: '#b4c0d0', 700: '#cdd6e2', 800: '#e4e9f0', 900: '#f3f6fa', 950: '#ffffff' },
  line: { 50: '#1a202c', 100: '#202735', 200: '#2b3344', 300: '#3b4559', 400: '#566279', 500: '#64748b', 600: '#7c899e', 700: '#94a3b8', 800: '#cbd5e1', 900: '#e2e8f0', 950: '#f8fafc' },
};

/** The variables for one hue (named `as`, drawn from Tailwind's `from` scale) in one mode. */
function hueVars(as, from, dark) {
  const out = {}, scale = colors[from];
  for (const s of SHADES) {
    let c = scale[s], t = scale[s], b = scale[s];
    if (dark) {
      if (s <= 300) c = mix(DARK.surface, scale[500], { 50: 0.12, 100: 0.2, 200: 0.3, 300: 0.42 }[s]);
      if (s >= 500) t = scale[{ 500: 400, 600: 400, 700: 300, 800: 200, 900: 100, 950: 50 }[s]];
      if (s <= 300) b = mix(DARK.surface, scale[500], { 50: 0.16, 100: 0.24, 200: 0.36, 300: 0.5 }[s]);
    }
    out[`--c-${as}-${s}`] = triplet(c); out[`--t-${as}-${s}`] = triplet(t); out[`--b-${as}-${s}`] = triplet(b);
  }
  return out;
}

function neutralVars(dark) {
  const out = { '--surface': triplet(dark ? DARK.surface : '#ffffff') };
  for (const s of SHADES) {
    out[`--c-slate-${s}`] = triplet(dark ? DARK.fill[s] : colors.slate[s]);
    // light mode: the two lightest text greys are darkened until small text passes WCAG AA (4.5:1) on white and slate-50/100 fills
    out[`--t-slate-${s}`] = triplet(dark ? DARK.text[s] : s === 400 ? colors.slate[500] : s === 500 ? '#526071' : colors.slate[s]);
    out[`--b-slate-${s}`] = triplet(dark ? DARK.line[s] : colors.slate[s]);
  }
  return out;
}

function modeVars(dark) {
  const out = neutralVars(dark);
  for (const h of HUES) Object.assign(out, hueVars(h, h, dark));
  out['color-scheme'] = dark ? 'dark' : 'light';
  return out;
}

const themeVars = plugin(({ addBase }) => {
  const base = {
    ':root': modeVars(false),
    ':root.dark': modeVars(true),
    // islands that keep their own look whatever the app's mode: the sheet's cells and light report pages
    // stay light, dark report pages stay dark
    '.theme-light, .rv-themed:not(.rv-dark)': modeVars(false),
    '.rv-dark': modeVars(true),
  };
  // an accent swaps the blue scale for another hue, everywhere blue is used
  for (const a of ACCENTS) {
    if (a === 'blue') continue;
    base[`:root[data-accent="${a}"]`] = hueVars('blue', a, false);
    base[`:root.dark[data-accent="${a}"]`] = hueVars('blue', a, true);
    base[`:root[data-accent="${a}"] .theme-light, :root[data-accent="${a}"] .rv-themed:not(.rv-dark)`] = hueVars('blue', a, false);
    base[`:root[data-accent="${a}"] .rv-dark`] = hueVars('blue', a, true);
  }
  addBase(base);
});

const scale = (kind, hue) => Object.fromEntries(SHADES.map(s => [s, `rgb(var(--${kind}-${hue}-${s}) / <alpha-value>)`]));
const palette = kind => ({ ...Object.fromEntries(['slate', ...HUES].map(h => [h, scale(kind, h)])), brand: scale(kind, 'blue') });
const surface = 'rgb(var(--surface) / <alpha-value>)';

export default {
  // dark: utilities follow the app's mode, except inside light islands (report pages, print paper)
  darkMode: ['variant', '&:is(.dark *):not(:is(.theme-light, .theme-light *))'],
  content: [
    "./index.html",
    "./src/**/*.{js,ts,jsx,tsx}",
  ],
  theme: {
    extend: {
      colors: palette('c'),
      textColor: palette('t'),
      placeholderColor: palette('t'),
      caretColor: palette('t'),
      textDecorationColor: palette('t'),
      borderColor: { ...palette('b'), DEFAULT: 'rgb(var(--b-slate-200) / 1)' },
      divideColor: { ...palette('b'), DEFAULT: 'rgb(var(--b-slate-200) / 1)' },
      ringColor: palette('b'),
      outlineColor: palette('b'),
      stroke: palette('b'),
      backgroundColor: { white: surface },
      gradientColorStops: { white: surface },
      ringOffsetColor: { white: surface },
      boxShadow: {
        'soft': '0 4px 20px -2px rgba(15, 23, 42, 0.05), 0 2px 6px -1px rgba(15, 23, 42, 0.03)',
        'card-hover': '0 10px 25px -5px rgba(15, 23, 42, 0.08), 0 8px 10px -6px rgba(15, 23, 42, 0.04)'
      }
    },
  },
  plugins: [themeVars],
}
