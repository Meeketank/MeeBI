// Writes the workbook documentation (engine/workbookDoc) as an Excel workbook
// with one filterable tab per section, as a PDF, or as Markdown.

import type { WorkbookDoc, DocSection, DocCell } from '../engine/workbookDoc';
import { TextPdf } from './textPdf';

export type DocFormat = 'xlsx' | 'pdf' | 'md';
export const DOC_FORMATS: { id: DocFormat; label: string; ext: string; mime: string; hint: string }[] = [
  { id: 'xlsx', label: 'Excel workbook', ext: 'xlsx', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', hint: 'One tab per section, each with filter buttons.' },
  { id: 'pdf', label: 'PDF', ext: 'pdf', mime: 'application/pdf', hint: 'To read, print or send.' },
  { id: 'md', label: 'Markdown', ext: 'md', mime: 'text/markdown', hint: 'Plain text for a wiki, a repository or a chat.' },
];

const str = (v: DocCell) => (typeof v === 'number' ? v.toLocaleString('en-US') : v);

// ── Markdown ──────────────────────────────────────────────────────────────

const mdCell = (v: DocCell) => str(v).replace(/\\/g, '\\\\').replace(/\|/g, '\\|').replace(/\r?\n/g, '<br>');

export function docToMarkdown(doc: WorkbookDoc): string {
  const out = [`# ${doc.title}`, '', `Made on ${doc.generated}.`, '', ...doc.summary.map(s => `- ${s}`), '', '## Contents', ''];
  for (const s of doc.sections) out.push(`- [${s.title}](#${s.title.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '')}) (${s.rows.length})`);
  for (const s of doc.sections) {
    out.push('', `## ${s.title}`, '', s.intro, '');
    if (!s.rows.length) { out.push('_None in this workbook._'); continue; }
    out.push(`| ${s.columns.map(mdCell).join(' | ')} |`, `| ${s.columns.map(() => '---').join(' | ')} |`);
    for (const r of s.rows) out.push(`| ${s.columns.map((_, i) => mdCell(r[i] ?? '')).join(' | ')} |`);
  }
  return out.join('\n') + '\n';
}

// ── PDF ───────────────────────────────────────────────────────────────────

export function docToPdf(doc: WorkbookDoc): Uint8Array {
  const pdf = new TextPdf({ footer: doc.title });
  pdf.text(doc.title, { size: 18, bold: true }).text(`Made on ${doc.generated}`, { size: 9, color: [0.4, 0.43, 0.5] }).gap(6);
  for (const s of doc.summary) pdf.text(s, { size: 10 });
  pdf.gap(4).text('Contents', { size: 12, bold: true });
  for (const s of doc.sections) pdf.text(`${s.title} (${s.rows.length})`, { size: 10, indent: 12 });
  for (const s of doc.sections) {
    pdf.newPage().text(s.title, { size: 15, bold: true }).text(s.intro, { size: 9.5, color: [0.35, 0.38, 0.45] }).gap(4);
    if (!s.rows.length) { pdf.text('None in this workbook.', { size: 10 }); continue; }
    // each row as a short record: its first two columns as the heading, the rest as labelled lines
    for (const r of s.rows) {
      pdf.rule().text([r[0], r[1]].map(str).filter(Boolean).join(', '), { size: 10.5, bold: true, keepWith: 24 });
      s.columns.slice(2).forEach((c, i) => pdf.field(c, str(r[i + 2] ?? '')));
    }
  }
  return pdf.toBytes();
}

// ── Excel ─────────────────────────────────────────────────────────────────

const tabName = (title: string, taken: Set<string>) => {
  let base = title.replace(/[\\/?*[\]:]/g, ' ').slice(0, 31).trim(), name = base, i = 2;
  while (taken.has(name.toLowerCase())) name = `${base.slice(0, 28)} ${i++}`;
  taken.add(name.toLowerCase());
  return name;
};

/** Column width in characters: fits the header and typical values, long text wraps. */
function widthOf(s: DocSection, i: number): number {
  const lens = s.rows.slice(0, 400).map(r => Math.max(...str(r[i] ?? '').split('\n').map(x => x.length)));
  lens.sort((a, b) => a - b);
  const typical = lens.length ? lens[Math.floor(lens.length * 0.9)] : 0;
  return Math.max(10, Math.min(60, Math.max(s.columns[i].length + 4, typical + 2)));
}

export async function docToXlsx(doc: WorkbookDoc): Promise<Blob> {
  const mod = await import('exceljs');
  const ExcelJS = (mod as unknown as { default?: typeof mod }).default ?? mod;
  const book = new ExcelJS.Workbook();
  book.creator = 'MeeBI';
  const taken = new Set<string>();

  const about = book.addWorksheet(tabName('About', taken));
  about.getColumn(1).width = 34;
  about.getColumn(2).width = 90;
  about.addRow([doc.title]).font = { bold: true, size: 14 };
  about.addRow([`Made on ${doc.generated}`]).font = { color: { argb: 'FF64748B' } };
  about.addRow([]);
  for (const s of doc.summary) about.addRow([s]);
  about.addRow([]);
  about.addRow(['Tab', 'What it lists']).font = { bold: true };

  for (const s of doc.sections) {
    const name = tabName(s.title, taken);
    about.addRow([`${name} (${s.rows.length})`, s.intro]).getCell(2).alignment = { wrapText: true, vertical: 'top' };
    const ws = book.addWorksheet(name);
    s.columns.forEach((_, i) => { ws.getColumn(i + 1).width = widthOf(s, i); });
    const head = ws.addRow(s.columns);
    head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    head.eachCell(c => { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2A5BD7' } }; c.alignment = { vertical: 'middle', wrapText: true }; });
    for (const r of s.rows) {
      const row = ws.addRow(s.columns.map((_, i) => r[i] ?? ''));
      row.alignment = { vertical: 'top', wrapText: true };
    }
    if (s.rows.length) ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: s.rows.length + 1, column: s.columns.length } };
    else ws.addRow(['None in this workbook.']);
  }
  const buf = await book.xlsx.writeBuffer();
  return new Blob([buf], { type: DOC_FORMATS[0].mime });
}

/** The documentation as a downloadable file in the chosen format. */
export async function docFile(doc: WorkbookDoc, format: DocFormat, baseName: string): Promise<{ blob: Blob; filename: string }> {
  const f = DOC_FORMATS.find(x => x.id === format)!;
  const filename = `${baseName.replace(/[\\/:*?"<>|]/g, ' ').trim() || 'Workbook'} documentation.${f.ext}`;
  if (format === 'xlsx') return { blob: await docToXlsx(doc), filename };
  if (format === 'pdf') return { blob: new Blob([docToPdf(doc) as BlobPart], { type: f.mime }), filename };
  return { blob: new Blob([docToMarkdown(doc)], { type: `${f.mime};charset=utf-8` }), filename };
}
