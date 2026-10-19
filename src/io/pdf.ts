// A small PDF writer: one JPEG picture per page, scaled to fit A4. Enough for dashboard
// exports, with no library to keep up to date.

export interface PdfImage {
  jpeg: Uint8Array; width: number; height: number;
  /** A page of this exact size in points, filled edge to edge by the picture (a picture of a whole printed page). */
  page?: { w: number; h: number };
}

const A4 = { long: 842, short: 595 };   // points
const MARGIN = 18;

const enc = new TextEncoder();

/** Build a PDF with one page per picture. Wide pictures get landscape pages, tall ones portrait. */
export function buildPdf(images: PdfImage[], title = 'MeeBI report'): Uint8Array {
  const parts: Uint8Array[] = [];
  const offsets: number[] = [];
  let size = 0;
  const push = (b: Uint8Array | string) => { const u = typeof b === 'string' ? enc.encode(b) : b; parts.push(u); size += u.length; };
  const obj = (n: number, body: () => void) => { offsets[n] = size; push(`${n} 0 obj\n`); body(); push('\nendobj\n'); };

  push('%PDF-1.4\n%\xe2\xe3\xcf\xd3\n');
  const pageObjs = images.map((_, i) => 4 + i * 3);
  obj(1, () => push(`<< /Type /Catalog /Pages 2 0 R >>`));
  obj(2, () => push(`<< /Type /Pages /Kids [${pageObjs.map(n => `${n} 0 R`).join(' ')}] /Count ${images.length} >>`));
  obj(3, () => push(`<< /Title (${pdfText(title)}) /Producer (MeeBI) >>`));
  images.forEach((img, i) => {
    const pageN = pageObjs[i], contentN = pageN + 1, imageN = pageN + 2;
    const landscape = img.width >= img.height * 0.9;
    const pw = img.page ? img.page.w : landscape ? A4.long : A4.short, ph = img.page ? img.page.h : landscape ? A4.short : A4.long;
    const margin = img.page ? 0 : MARGIN;
    const scale = Math.min((pw - margin * 2) / img.width, (ph - margin * 2) / img.height);
    const w = img.width * scale, h = img.height * scale;
    const x = (pw - w) / 2, y = ph - margin - h;   // top aligned, centred across
    const content = `q ${fix(w)} 0 0 ${fix(h)} ${fix(x)} ${fix(y)} cm /Im0 Do Q`;
    obj(pageN, () => push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${fix(pw)} ${fix(ph)}] /Resources << /XObject << /Im0 ${imageN} 0 R >> >> /Contents ${contentN} 0 R >>`));
    obj(contentN, () => { push(`<< /Length ${content.length} >>\nstream\n`); push(content); push('\nendstream'); });
    obj(imageN, () => {
      push(`<< /Type /XObject /Subtype /Image /Width ${img.width} /Height ${img.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${img.jpeg.length} >>\nstream\n`);
      push(img.jpeg);
      push('\nendstream');
    });
  });
  const count = 4 + images.length * 3;
  const xref = size;
  push(`xref\n0 ${count}\n0000000000 65535 f \n`);
  for (let n = 1; n < count; n++) push(`${String(offsets[n]).padStart(10, '0')} 00000 n \n`);
  push(`trailer\n<< /Size ${count} /Root 1 0 R /Info 3 0 R >>\nstartxref\n${xref}\n%%EOF\n`);

  const out = new Uint8Array(size);
  let at = 0;
  for (const p of parts) { out.set(p, at); at += p.length; }
  return out;
}

const fix = (n: number) => (Math.round(n * 100) / 100).toString();

/** Text for a PDF string: plain ASCII, with the special characters escaped. */
function pdfText(s: string): string {
  return s.replace(/[^\x20-\x7e]/g, '').replace(/[\\()]/g, m => '\\' + m).slice(0, 200);
}

/** Width and height of a JPEG, read from its start-of-frame marker. */
export function jpegSize(b: Uint8Array): { width: number; height: number } | null {
  if (b[0] !== 0xff || b[1] !== 0xd8) return null;
  let i = 2;
  while (i + 9 < b.length) {
    if (b[i] !== 0xff) { i++; continue; }
    const marker = b[i + 1];
    const len = (b[i + 2] << 8) | b[i + 3];
    if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
      return { height: (b[i + 5] << 8) | b[i + 6], width: (b[i + 7] << 8) | b[i + 8] };
    }
    i += 2 + len;
  }
  return null;
}
