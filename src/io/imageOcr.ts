// Image to table: clean the picture, read the words with Tesseract (bundled in the app, so it works
// offline), then rebuild the rows, columns and merged headings from where each word sits.

import { wordsToTable, trimTable, type OcrTable, type OcrWord, type RuledLines } from '../engine/tools/ocrTable';
import { eraseLines, findRuledLines, invert, mean, stretch, toGray } from '../engine/tools/pixels';
import { skewAngle } from '../engine/tools/ocrNumbers';
import { FILE_LIMITS, imageSizeOk } from '../security/limits';

export interface OcrProgress { stage: string; done: number }
export interface ImageTable {
  table: OcrTable;
  words: OcrWord[];
  /** the text as one block, in reading order */
  text: string;
  /** the clean-up picture, as a data URL, for showing beside the result */
  cleaned: string;
  cleanedW: number;
  cleanedH: number;
  /** average confidence 0-100 */
  confidence: number;
  /** the scale the picture was enlarged by */
  scale: number;
  hadLines: boolean;
  /** degrees the photo was turned to make it straight (0 when it already was) */
  angle: number;
}

export type ImageSource = Blob | File | HTMLCanvasElement | HTMLImageElement | ImageBitmap;

const isHeic = (b: Blob) => /hei[cf]/i.test(b.type) || /\.hei[cf]$/i.test((b as File).name ?? '');

/** The picture's size, read without decoding the whole of it (the browser reads just the header). */
function imageElement(b: Blob): Promise<HTMLImageElement> {
  return new Promise((ok, fail) => {
    const url = URL.createObjectURL(b);
    const img = new Image();
    img.onload = () => { URL.revokeObjectURL(url); ok(img); };
    img.onerror = () => { URL.revokeObjectURL(url); fail(new Error('decode')); };
    img.src = url;
  });
}

/** The longest side Image to Excel works at; bigger pictures are shrunk while they are decoded. */
export const OCR_MAX_SIDE = 4200;

async function toBitmap(src: ImageSource): Promise<{ draw: CanvasImageSource; w: number; h: number }> {
  if (src instanceof HTMLCanvasElement) return { draw: src, w: src.width, h: src.height };
  if (src instanceof HTMLImageElement) return { draw: src, w: src.naturalWidth, h: src.naturalHeight };
  if (typeof ImageBitmap !== 'undefined' && src instanceof ImageBitmap) return { draw: src, w: src.width, h: src.height };
  const blob = src as Blob;
  if (blob.size > FILE_LIMITS.picture) throw new Error(`this picture is ${(blob.size / 1048576).toFixed(0)} MB, more than the ${(FILE_LIMITS.picture / 1048576).toFixed(0)} MB that can be read safely. Save a smaller copy or crop it to the table`);
  // the size first, so a huge scan or panorama is shrunk while it is decoded, not after
  const el = await imageElement(blob).catch(() => null);
  if (!el) {
    if (isHeic(blob)) throw new Error('this browser cannot open HEIC photos (the iPhone camera format). On the iPhone, share the photo as JPEG, or set Settings > Camera > Formats to Most Compatible, then try again');
    throw new Error('this file could not be opened as a picture. Use a PNG, JPEG or WebP image');
  }
  const w = el.naturalWidth, h = el.naturalHeight;
  if (!w || !h) throw new Error('this picture has no size');
  const longest = Math.max(w, h);
  if (longest <= OCR_MAX_SIDE && imageSizeOk(w, h)) {
    const bmp = await createImageBitmap(blob).catch(() => null);
    return bmp ? { draw: bmp, w: bmp.width, h: bmp.height } : { draw: el, w, h };
  }
  const k = OCR_MAX_SIDE / longest;
  const rw = Math.max(1, Math.round(w * k)), rh = Math.max(1, Math.round(h * k));
  const bmp = await createImageBitmap(blob, { resizeWidth: rw, resizeHeight: rh, resizeQuality: 'high' }).catch(() => null);
  if (bmp) return { draw: bmp, w: bmp.width, h: bmp.height };
  if (!imageSizeOk(w, h)) throw new Error(`this picture is ${w.toLocaleString()} x ${h.toLocaleString()} pixels, too big to read safely. Crop it to the table and try again`);
  return { draw: el, w, h };
}

/** Enlarge small pictures (text should be about 25 pixels tall for the best reading), grey, light, stretched. */
export async function prepareImage(src: ImageSource): Promise<{ canvas: HTMLCanvasElement; lines: RuledLines; scale: number; gray: Uint8Array; angle: number }> {
  const { draw, w, h } = await toBitmap(src);
  const longest = Math.max(w, h);
  const scale = longest < 900 ? 3 : longest < 1800 ? 2 : longest > 4200 ? 4200 / longest : 1;
  const W = Math.max(1, Math.round(w * scale)), H = Math.max(1, Math.round(h * scale));
  const c = document.createElement('canvas');
  c.width = W; c.height = H;
  const ctx = c.getContext('2d', { willReadFrequently: true })!;
  ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, W, H);
  ctx.imageSmoothingEnabled = true; ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(draw, 0, 0, W, H);
  let img = ctx.getImageData(0, 0, W, H);
  let g = toGray({ data: img.data, width: W, height: H });
  let dark = mean(g) < 110;
  // a photo taken at a slight angle: turn it straight, or the rows and columns would not line up
  const angle = skewAngle(dark ? invert(g) : g, W, H);
  if (angle) {
    ctx.fillStyle = dark ? '#000' : '#fff'; ctx.fillRect(0, 0, W, H);
    ctx.save(); ctx.translate(W / 2, H / 2); ctx.rotate((-angle * Math.PI) / 180); ctx.drawImage(draw, -W / 2, -H / 2, W, H); ctx.restore();
    img = ctx.getImageData(0, 0, W, H);
    g = toGray({ data: img.data, width: W, height: H });
    dark = mean(g) < 110;
  }
  if (dark) g = invert(g);          // light text on a dark background (a dark-mode screenshot)
  g = stretch(g);
  const lines = findRuledLines(g, W, H);
  const hasGrid = lines.hs.length >= 3 && lines.vs.length >= 3;
  const clean = hasGrid ? eraseLines(g, W, H, lines) : g;
  for (let i = 0, j = 0; i < clean.length; i++, j += 4) { img.data[j] = img.data[j + 1] = img.data[j + 2] = clean[i]; img.data[j + 3] = 255; }
  ctx.putImageData(img, 0, 0);
  return { canvas: c, lines: hasGrid ? lines : { hs: [], vs: [] }, scale, gray: g, angle };
}

interface TessWorker { recognize(img: unknown, opts?: object, out?: object): Promise<{ data: { blocks?: { paragraphs: { lines: { words: { text: string; confidence: number; bbox: { x0: number; y0: number; x1: number; y1: number } }[] }[] }[] }[] | null; text: string; confidence: number } }>; setParameters(p: Record<string, string>): Promise<unknown>; terminate(): Promise<unknown> }

let worker: Promise<TessWorker> | null = null;
let progressCb: ((p: OcrProgress) => void) | null = null;

/** Where the bundled engine files are served from: next to the app, so no network is needed. */
export function ocrBase(): string {
  return new URL('ocr', document.baseURI).href.replace(/\/$/, '');
}

async function getWorker(): Promise<TessWorker> {
  if (!worker) {
    worker = (async () => {
      const { createWorker } = await import('tesseract.js');
      const base = ocrBase();
      const w = await createWorker('eng', 1, {
        workerPath: `${base}/worker.min.js`,
        corePath: base,
        langPath: base,
        gzip: true,
        workerBlobURL: false,
        logger: m => { if (progressCb && typeof m.progress === 'number') progressCb({ stage: String(m.status), done: m.progress }); },
      });
      await w.setParameters({ preserve_interword_spaces: '1', user_defined_dpi: '300' });
      return w as unknown as TessWorker;
    })().catch(e => { worker = null; throw e; });
  }
  return worker;
}

export async function stopOcr() { if (worker) { const w = await worker.catch(() => null); worker = null; await w?.terminate(); } }

export async function readWords(canvas: HTMLCanvasElement, psm: '3' | '4' | '6' | '11' = '6', onProgress?: (p: OcrProgress) => void): Promise<{ words: OcrWord[]; text: string; confidence: number }> {
  progressCb = onProgress ?? null;
  const w = await getWorker();
  await w.setParameters({ tessedit_pageseg_mode: psm });
  const { data } = await w.recognize(canvas, {}, { blocks: true, text: true });
  const words: OcrWord[] = [];
  for (const b of data.blocks ?? []) for (const p of b.paragraphs) for (const l of p.lines) for (const wd of l.words) {
    if (wd.text.trim()) words.push({ text: wd.text.trim(), x0: wd.bbox.x0, y0: wd.bbox.y0, x1: wd.bbox.x1, y1: wd.bbox.y1, conf: wd.confidence });
  }
  return { words, text: data.text, confidence: data.confidence };
}

/**
 * Read the doubtful cells of a ruled table again, one at a time, from a close crop of just that cell.
 * A cell read alone is far more accurate than the same words inside a whole page.
 */
export async function refineCells(canvas: HTMLCanvasElement, table: OcrTable, onProgress?: (p: OcrProgress) => void): Promise<number> {
  if (!table.boxes) return 0;
  const todo: [number, number][] = [];
  table.boxes.forEach((row, r) => row.forEach((b, c) => { if (b && (b.conf < 92 || /[^\w\s.,:;()+\-/&%$₹€£'"#@!?]/.test(table.cells[r][c]))) todo.push([r, c]); }));
  const w = await getWorker();
  await w.setParameters({ tessedit_pageseg_mode: '6' });
  let changed = 0;
  for (let i = 0; i < todo.length; i++) {
    const [r, c] = todo[i];
    const b = table.boxes[r][c]!;
    const pad = 10;
    const inset = table.tight ? -4 : 3;
    const x0 = Math.max(0, Math.floor(b.x0) + inset), y0 = Math.max(0, Math.floor(b.y0) + inset), x1 = Math.min(canvas.width, Math.ceil(b.x1) - inset), y1 = Math.min(canvas.height, Math.ceil(b.y1) - inset);
    if (x1 - x0 < 8 || y1 - y0 < 8) continue;
    const crop = document.createElement('canvas');
    crop.width = x1 - x0 + pad * 2; crop.height = y1 - y0 + pad * 2;
    const ctx = crop.getContext('2d')!;
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, crop.width, crop.height);
    ctx.drawImage(canvas, x0, y0, x1 - x0, y1 - y0, pad, pad, x1 - x0, y1 - y0);
    const { data } = await w.recognize(crop, {}, { blocks: true, text: true });
    const words = (data.blocks ?? []).flatMap(bl => bl.paragraphs.flatMap(p => p.lines.flatMap(l => l.words))).filter(x => x.text.trim());
    const text = words.map(x => x.text).join(' ').replace(/\s+/g, ' ').trim();
    const conf = words.length ? words.reduce((a, x) => a + x.confidence, 0) / words.length : 0;
    // a cell read alone must not come back with much of its text missing
    const shorter = text.length < table.cells[r][c].length * 0.75 && b.conf >= 50;
    if (text && conf >= b.conf && !shorter) { if (text !== table.cells[r][c]) changed++; table.cells[r][c] = text; b.conf = conf; table.doubtful = table.doubtful.filter(k => k !== `${r},${c}`); }
    onProgress?.({ stage: 'Checking unclear cells', done: (i + 1) / todo.length });
  }
  return changed;
}

/** Read a table from a picture. */
export async function imageToTable(src: ImageSource, onProgress?: (p: OcrProgress) => void): Promise<ImageTable> {
  onProgress?.({ stage: 'Cleaning up the picture', done: 0 });
  const { canvas, lines, scale, angle } = await prepareImage(src);
  // one bar for the whole job: each step of the reader fills its own share of it
  const r = await readWords(canvas, '6', p => {
    if (p.stage === 'recognizing text') onProgress?.({ stage: 'Reading the text', done: 0.2 + 0.65 * p.done });
    else if (/traineddata/.test(p.stage)) onProgress?.({ stage: 'Loading the English model', done: 0.05 + 0.1 * p.done });
    else onProgress?.({ stage: 'Starting the text reader', done: 0.05 + 0.1 * p.done });
  });
  onProgress?.({ stage: 'Finding rows and columns', done: 0.88 });
  const table = wordsToTable(r.words, lines);
  // trimming moves cells, so read the unclear ones before the empty rows and columns are dropped
  if (table.boxes) await refineCells(canvas, table, p => onProgress?.({ stage: p.stage, done: 0.9 + 0.1 * p.done }));
  const final = trimTable(table);
  return { table: final, words: r.words, text: r.text, cleaned: canvas.toDataURL('image/png'), cleanedW: canvas.width, cleanedH: canvas.height, confidence: r.confidence, scale, hadLines: lines.hs.length >= 3, angle };
}
