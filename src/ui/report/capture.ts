// Pictures of report pages and visuals: PNG, SVG and PDF files made in the browser, offline.

import { toCanvas, toSvg, getFontEmbedCSS } from 'html-to-image';
import { Chart } from 'chart.js';
import { buildPdf, type PdfImage } from '../../io/pdf';
import { downloadBlob } from '../../io/exporter';

type Opts = Parameters<typeof toCanvas>[1];

/** Leave out buttons and other screen-only controls. */
const keep = (n: HTMLElement) => !(n.classList?.contains('no-print') || n.classList?.contains('react-resizable-handle'));

let fontCss: Promise<string> | undefined;
async function options(node: HTMLElement, background: string): Promise<Opts> {
  fontCss ??= getFontEmbedCSS(node).catch(() => '');
  return { backgroundColor: background, filter: keep, pixelRatio: Math.min(2, Math.max(1, window.devicePixelRatio || 1) * 1.5), fontEmbedCSS: await fontCss, cacheBust: false };
}

/** The visible background of an element (its own, or the nearest painted ancestor's). */
function backgroundOf(node: HTMLElement): string {
  for (let el: HTMLElement | null = node; el; el = el.parentElement) {
    const bg = getComputedStyle(el).backgroundColor;
    if (bg && bg !== 'transparent' && !/rgba\(.*,\s*0\)$/.test(bg)) return bg;
  }
  return '#ffffff';
}

/** Charts animate when drawn; pictures are taken after they settle. */
export async function settle(ms = 120) {
  await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
  await new Promise(r => setTimeout(r, ms));
}

/** Run fn with chart animations off, so every chart is fully drawn when the picture is taken. */
export async function withoutAnimation<T>(fn: () => Promise<T>): Promise<T> {
  const prev = Chart.defaults.animation;
  Chart.defaults.animation = false;
  try { return await fn(); } finally { Chart.defaults.animation = prev; }
}

export async function captureCanvas(node: HTMLElement): Promise<HTMLCanvasElement> {
  return toCanvas(node, await options(node, backgroundOf(node)));
}

const safe = (name: string) => (name.replace(/[\\/:*?"<>|]+/g, '_').trim() || 'report');

export async function exportPng(node: HTMLElement, name: string) {
  const canvas = await withoutAnimation(async () => { await settle(); return captureCanvas(node); });
  const blob = await new Promise<Blob | null>(r => canvas.toBlob(r, 'image/png'));
  if (!blob) throw new Error('The picture could not be made.');
  downloadBlob(blob, `${safe(name)}.png`);
}

export async function exportSvg(node: HTMLElement, name: string) {
  const url = await withoutAnimation(async () => { await settle(); return toSvg(node, await options(node, backgroundOf(node))); });
  const svg = decodeURIComponent(url.slice(url.indexOf(',') + 1));
  downloadBlob(new Blob([svg], { type: 'image/svg+xml' }), `${safe(name)}.svg`);
}

async function jpegOf(canvas: HTMLCanvasElement): Promise<PdfImage> {
  const blob = await new Promise<Blob | null>(r => canvas.toBlob(r, 'image/jpeg', 0.92));
  if (!blob) throw new Error('The page picture could not be made.');
  return { jpeg: new Uint8Array(await blob.arrayBuffer()), width: canvas.width, height: canvas.height };
}

/**
 * Save report pages as one PDF. `show(i)` switches the screen to page i and returns the element to
 * capture; each page is captured once it has drawn.
 */
export async function exportPdf(count: number, show: (i: number) => Promise<HTMLElement | null>, name: string, onProgress?: (i: number) => void) {
  const images: PdfImage[] = [];
  await withoutAnimation(async () => {
    for (let i = 0; i < count; i++) {
      onProgress?.(i);
      const node = await show(i);
      if (!node) continue;
      await settle(250);
      images.push(await jpegOf(await captureCanvas(node)));
    }
  });
  if (!images.length) throw new Error('There was nothing to export.');
  const bytes = buildPdf(images, name);
  downloadBlob(new Blob([bytes as BlobPart], { type: 'application/pdf' }), `${safe(name)}.pdf`);
}

/**
 * Save finished document pages (each already drawn at its paper size) as one PDF: every page is
 * pictured exactly as it shows on screen and fills a PDF page of the same size, so the file matches
 * the preview whatever browser or phone makes it.
 */
export async function exportPagesPdf(pages: { node: HTMLElement; widthMm: number; heightMm: number }[], name: string, onProgress?: (i: number) => void) {
  const images: PdfImage[] = [];
  const pt = (mm: number) => (mm * 72) / 25.4;
  await withoutAnimation(async () => {
    await settle(150);
    // Safari sometimes leaves the charts out of the first picture it takes; a throwaway first picture fixes it
    if (pages.length && /AppleWebKit/.test(navigator.userAgent) && !/Chrome|Chromium|Android/.test(navigator.userAgent)) {
      try { await toCanvas(pages[0].node, await options(pages[0].node, '#ffffff')); } catch { /* the real pass reports any error */ }
    }
    for (let i = 0; i < pages.length; i++) {
      onProgress?.(i);
      const { node, widthMm, heightMm } = pages[i];
      const opts = await options(node, '#ffffff');
      // the page's screen frame (shadow, border, rounded corners, gap below) is not part of the paper
      const canvas = await toCanvas(node, { ...opts, pixelRatio: 2, style: { margin: '0', border: 'none', borderRadius: '0', boxShadow: 'none', transform: 'none' } });
      images.push({ ...(await jpegOf(canvas)), page: { w: pt(widthMm), h: pt(heightMm) } });
      // let the screen breathe between pages on a phone
      await new Promise(r => setTimeout(r, 0));
    }
  });
  if (!images.length) throw new Error('There was nothing to export.');
  const bytes = buildPdf(images, name);
  downloadBlob(new Blob([bytes as BlobPart], { type: 'application/pdf' }), `${safe(name)}.pdf`);
}
