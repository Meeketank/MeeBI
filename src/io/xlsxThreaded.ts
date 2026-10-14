// Threaded comments as Excel's own threaded comments (Excel 365), both ways.
//
// Export: each sheet with comment threads gets a threadedComments part (the first message, the
// replies, who wrote them and when, @mentions and whether the thread is resolved) and the
// workbook gets a persons part with everyone in them. The plain note ExcelJS already wrote for the
// cell stays as the fallback older Excel versions show, tied to its thread the way Excel ties them
// ("tc=" and the thread's id as its author). Who a thread is assigned to goes in an extension of
// the first message, which Excel leaves alone.
//
// Import: the same parts are read back into comment threads, in place of the fallback notes.

import type { CommentThread, Sheet } from '../engine/types';
import { cellKey, colToLetters, parseA1 } from '../engine/address';
import { mentionSpans } from '../engine/comments';
import { addRel, addOverride } from './xlsxCharts';

type Zip = import('jszip');
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unxml = (t: string) => t.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&#(\d+);/g, (_, d) => String.fromCharCode(+d)).replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCharCode(parseInt(h, 16))).replace(/&amp;/g, '&');
const attr = (tag: string, name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];

const TC_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const REL_THREADED = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
const REL_PERSON = 'http://schemas.microsoft.com/office/2017/10/relationships/person';
const CT_THREADED = 'application/vnd.ms-excel.threadedcomments+xml';
const CT_PERSON = 'application/vnd.ms-excel.person+xml';
/** The extension holding who a thread is assigned to (MeeBI's own; Excel keeps unknown extensions). */
const ASSIGN_EXT = '{7B2F4C1E-6A35-4E0B-9C84-3D52A9E1B7F6}';
const ASSIGN_NS = 'urn:meebi:comments';

/** A stable GUID for a MeeBI id or a person's name (the same input gives the same GUID). */
export function guidOf(s: string): string {
  let h1 = 0x811c9dc5, h2 = 0x01000193, h3 = 0x9e3779b9, h4 = 0x7f4a7c15;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    h1 = Math.imul(h1 ^ c, 16777619); h2 = Math.imul(h2 ^ c, 2246822519); h3 = Math.imul(h3 ^ c, 3266489917); h4 = Math.imul(h4 ^ c, 668265263);
  }
  const hex = [h1, h2, h3, h4].map(x => (x >>> 0).toString(16).padStart(8, '0')).join('').toUpperCase();
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-4${hex.slice(13, 16)}-${'89AB'[parseInt(hex[16], 16) % 4]}${hex.slice(17, 20)}-${hex.slice(20, 32)}}`;
}

const isoTime = (at: number) => new Date(at).toISOString().replace(/Z$/, '').replace(/(\.\d{2})\d$/, '$1');

/** Write threaded comments into a finished .xlsx (sheets in workbook order, sheetN.xml). */
export async function addThreadedComments(zip: Zip, sheets: Sheet[]) {
  const persons = new Map<string, string>();   // name (lower case) → display name
  const person = (n: string) => { const k = n.trim().toLowerCase() || 'you'; if (!persons.has(k)) persons.set(k, n.trim() || 'You'); return guidOf('person:' + k); };
  let n = 0;
  for (const [i, sheet] of sheets.entries()) {
    const threads = Object.entries(sheet.comments ?? {}).filter(([, th]) => th.replies.length);
    if (!threads.length) continue;
    const sheetPath = `xl/worksheets/sheet${i + 1}.xml`;
    if (!zip.file(sheetPath)) continue;
    n++;
    let body = '';
    const roots = new Map<string, string>();   // A1 ref → root GUID
    for (const [k, th] of threads) {
      const [r, c] = k.split(':').map(Number);
      const ref = colToLetters(c) + (r + 1);
      const rootId = guidOf('comment:' + th.id + ':' + th.replies[0].id);
      roots.set(ref, rootId);
      th.replies.forEach((rp, j) => {
        const id = j === 0 ? rootId : guidOf('reply:' + th.id + ':' + rp.id);
        const spans = mentionSpans(rp.text, rp.mentions ?? []);
        const mentions = spans.length ? `<mentions>${spans.map((sp, m) => `<mention mentionpersonId="${person(sp.name)}" mentionId="${guidOf(`mention:${rp.id}:${m}`)}" startIndex="${sp.start}" length="${sp.length}"/>`).join('')}</mentions>` : '';
        const ext = j === 0 && th.assignee ? `<extLst><ext uri="${ASSIGN_EXT}" xmlns:mb="${ASSIGN_NS}"><mb:assign to="${esc(th.assignee)}"/></ext></extLst>` : '';
        if (j === 0 && th.assignee) person(th.assignee);
        body += `<threadedComment ref="${ref}" dT="${isoTime(rp.at)}" personId="${person(rp.author)}" id="${id}"${j ? ` parentId="${rootId}"` : th.resolved ? ' done="1"' : ''}><text>${esc(rp.text)}</text>${mentions}${ext}</threadedComment>`;
      });
    }
    const part = `xl/threadedComments/threadedComment${n}.xml`;
    zip.file(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<ThreadedComments xmlns="${TC_NS}" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${body}</ThreadedComments>`);
    await addOverride(zip, '/' + part, CT_THREADED);
    const relsPath = `xl/worksheets/_rels/sheet${i + 1}.xml.rels`;
    await addRel(zip, relsPath, REL_THREADED, `../threadedComments/threadedComment${n}.xml`, 'rIdTc');
    // tie the fallback notes to their threads
    const rels = (await zip.file(relsPath)?.async('string')) ?? '';
    const target = /<Relationship\b[^>]*Type="[^"]*\/comments"[^>]*>/.exec(rels)?.[0];
    const legacy = target && attr(target, 'Target');
    if (legacy) {
      const path = legacy.startsWith('/') ? legacy.slice(1) : 'xl/' + legacy.replace(/^\.\.\//, '');
      const f = zip.file(path);
      if (f) {
        let xml = await f.async('string');
        const authors = [...(/<authors>([\s\S]*?)<\/authors>/.exec(xml)?.[1] ?? '').matchAll(/<author>([\s\S]*?)<\/author>/g)].map(m => m[1]);
        xml = xml.replace(/<comment\b([^>]*)>/g, (tag, attrs: string) => {
          const ref = attr(tag, 'ref');
          const root = ref && roots.get(ref);
          if (!root) return tag;
          let a = authors.indexOf(`tc=${root}`);
          if (a < 0) { authors.push(`tc=${root}`); a = authors.length - 1; }
          return `<comment${attrs.replace(/\bauthorId="\d+"/, `authorId="${a}"`)}>`;
        });
        xml = xml.replace(/<authors>[\s\S]*?<\/authors>/, `<authors>${authors.map(x => `<author>${x}</author>`).join('')}</authors>`);
        zip.file(path, xml);
      }
    }
  }
  if (!n) return;
  const list = [...persons.entries()].map(([k, name]) => `<person displayName="${esc(name)}" id="${guidOf('person:' + k)}" userId="${esc(name)}" providerId="None"/>`).join('');
  zip.file('xl/persons/person.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<personList xmlns="${TC_NS}" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${list}</personList>`);
  await addOverride(zip, '/xl/persons/person.xml', CT_PERSON);
  await addRel(zip, 'xl/_rels/workbook.xml.rels', REL_PERSON, 'persons/person.xml', 'rIdPrs');
}

/** The people of a persons part, by id. */
export function readPersons(xml: string | null): Map<string, string> {
  const out = new Map<string, string>();
  for (const m of xml?.matchAll(/<person\b[^>]*>/g) ?? []) {
    const id = attr(m[0], 'id'), name = attr(m[0], 'displayName');
    if (id) out.set(id, unxml(name ?? 'Unknown'));
  }
  return out;
}

/** Comment threads of one sheet's threadedComments part, by "r:c". */
export function readThreadedComments(xml: string, persons: Map<string, string>): Record<string, CommentThread> {
  const out: Record<string, CommentThread> = {};
  const byId = new Map<string, CommentThread>();
  const re = /<threadedComment\b([^>]*?)(?:\/>|>([\s\S]*?)<\/threadedComment>)/g;
  let m: RegExpExecArray | null;
  let n = 0;
  while ((m = re.exec(xml))) {
    const head = m[0].slice(0, m[0].indexOf('>') + 1), body = m[2] ?? '';
    const ref = attr(head, 'ref'), id = attr(head, 'id') ?? `t${n}`, parent = attr(head, 'parentId');
    const a = ref ? parseA1(ref) : null;
    if (!a) continue;
    const text = unxml(/<text>([\s\S]*?)<\/text>/.exec(body)?.[1] ?? '');
    const at = Date.parse((attr(head, 'dT') ?? '') + (/Z|[+-]\d\d:\d\d$/.test(attr(head, 'dT') ?? '') ? '' : 'Z'));
    const mentions = [...new Set([...body.matchAll(/<mention\b[^>]*>/g)].map(x => persons.get(attr(x[0], 'mentionpersonId') ?? '')).filter((x): x is string => !!x))];
    const reply = { id: `re_x${n++}`, author: persons.get(attr(head, 'personId') ?? '') ?? 'Unknown', text, at: isFinite(at) ? at : Date.now(), ...(mentions.length ? { mentions } : {}) };
    const parentTh = parent ? byId.get(parent) : undefined;
    if (parentTh) { parentTh.replies.push(reply); continue; }
    const assignee = /<\w+:assign\b[^>]*\bto="([^"]*)"/.exec(body)?.[1];
    const th: CommentThread = { id: `cm_x${n}`, replies: [reply], ...(attr(head, 'done') === '1' ? { resolved: true } : {}), ...(assignee ? { assignee: unxml(assignee) } : {}) };
    byId.set(id, th);
    out[cellKey(a.r, a.c)] = th;
  }
  return out;
}
