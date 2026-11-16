import type { CompatReport } from '../../io/compat';
import type { ToastAction } from '../../store/store';

/**
 * Opening a file used to raise three or four messages at once (what opened, what Excel features
 * changed, the guessed links, the data check, the saved workbook), each long enough to run off a
 * phone screen. This puts them into one short message in plain words with its buttons together.
 */
export interface OpenSummary {
  file: string;
  /** "open" for a file opened by itself, "import" for sheets added to the open workbook */
  how?: 'open' | 'import';
  sheets?: number;
  tables?: number;
  /** links between tables guessed from matching values */
  links?: number;
  /** too many tables to compare, so no links were guessed */
  linksSkipped?: boolean;
  report?: CompatReport;
  /** notes from reading the file (CSV quirks, dates moved), when there is no report */
  notes?: string[];
  /** the workbook that was open before: saved and one click away */
  previous?: string;
  /** macros, code or web content that stays off until the file is trusted */
  needsTrust?: boolean;
  /** found by the quiet data check after opening */
  dataIssues?: number;
}

export interface OpenActions {
  dashboards?: () => void;
  report?: () => void;
  undoLinks?: () => void;
  tidy?: () => void;
  goBack?: () => void;
}

const plural = (n: number, one: string, many = `${one}s`) => `${n.toLocaleString()} ${n === 1 ? one : many}`;

/** A long file name shortened in the middle, keeping its start and its extension. */
export function shortName(name: string, max = 34): string {
  if (name.length <= max) return name;
  const dot = name.lastIndexOf('.');
  const ext = dot > 0 && name.length - dot <= 6 ? name.slice(dot) : '';
  const keep = max - ext.length - 1;
  return `${name.slice(0, keep)}…${ext}`;
}

/** What the import report says, in a short sentence or nothing when everything came in as it was. */
function reportNote(report: CompatReport | undefined): { text: string; worry: boolean } {
  if (!report) return { text: '', worry: false };
  const changed = report.items.filter(i => i.status === 'changed').length;
  const lost = report.items.filter(i => i.status === 'unsupported' || i.status === 'skipped').length;
  const fc = report.formulaCheck;
  const off = fc && fc.checked ? fc.checked - fc.matched : 0;
  const parts: string[] = [];
  if (changed) parts.push(`${plural(changed, 'thing')} ${changed === 1 ? 'looks' : 'look'} a little different from Excel`);
  if (lost) parts.push(`${plural(lost, 'thing')} couldn't be kept`);
  if (off) parts.push(`${plural(off, 'formula')} ${off === 1 ? 'gives' : 'give'} a different answer`);
  if (!parts.length) return { text: '', worry: false };
  const text = parts.length === 1 ? parts[0] : `${parts.slice(0, -1).join(', ')} and ${parts[parts.length - 1]}`;
  return { text: `${text[0].toUpperCase()}${text.slice(1)}.`, worry: !!(lost || off) };
}

/** One message and its buttons for a file that was just opened or imported. */
export function openMessage(o: OpenSummary, act: OpenActions = {}): { msg: string; kind: 'success' | 'info'; actions: ToastAction[] } {
  const name = shortName(o.file);
  const bits: string[] = [];
  const what = [o.sheets ? plural(o.sheets, 'sheet') : '', o.tables ? plural(o.tables, 'table') : ''].filter(Boolean).join(' and ');
  bits.push(o.how === 'import' ? `Added ${what || 'the data'} from ${name}.` : `${name} is open${what ? `: ${what}` : ''}.`);
  if (o.links) bits.push(`Tables that share values are linked (${plural(o.links, 'link')}).`);
  else if (o.linksSkipped) bits.push('There are too many tables to link automatically.');
  const rep = reportNote(o.report);
  if (rep.text) bits.push(rep.text);
  const notes = (o.notes ?? []).filter(Boolean);
  // the first two notes in full; the rest are counted so the message stays short
  if (notes.length) bits.push(...notes.slice(0, 2), ...(notes.length > 2 ? [`(${plural(notes.length - 2, 'more note')}.)`] : []));
  if (o.dataIssues) bits.push(`${plural(o.dataIssues, 'thing')} in the data could be tidied.`);
  if (o.needsTrust) bits.push('Macros and web content stay off until you trust it.');
  if (o.previous) bits.push(`${shortName(o.previous, 28)} is saved in Recents.`);

  const actions: ToastAction[] = [];
  if (act.dashboards && o.tables) actions.push({ label: 'Build dashboards', run: act.dashboards });
  if (act.report && o.report) actions.push({ label: rep.text ? 'See what changed' : 'See what was kept', run: act.report });
  if (act.tidy && o.dataIssues) actions.push({ label: 'Tidy data', run: act.tidy });
  if (act.undoLinks && o.links) actions.push({ label: 'Undo links', run: act.undoLinks });
  if (act.goBack && o.previous) actions.push({ label: 'Go back', run: act.goBack });
  return { msg: bits.join(' '), kind: rep.worry || o.needsTrust ? 'info' : 'success', actions };
}
