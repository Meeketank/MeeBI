// Before Ask answers: tables that share a key but were never linked (pasted, fetched or added after
// the file was opened) are linked the way opening a file links them, so a question across them works.
// Each pair is tried once per workbook, so a link the person removed is not put back.

import { relationshipsToAdd, autoRelateSkipped } from '../engine/autoRelate';
import { newId } from '../engine/address';
import { useStore } from './store';

const tried = new Set<string>();

/** Link tables that share a key; returns a sentence saying what was linked, or null. */
export function linkTablesForAsk(): string | null {
  const s = useStore.getState();
  if (s.wb.tables.filter(t => !t.dateTable).length < 2 || autoRelateSkipped(s.model)) return null;
  let links: ReturnType<typeof relationshipsToAdd>;
  try { links = relationshipsToAdd(s.model); } catch { return null; }
  const fresh = links.filter(l => { const k = `${s.wb.id}|${l.fromTable}.${l.fromColumn}|${l.toTable}.${l.toColumn}`; if (tried.has(k)) return false; tried.add(k); return true; });
  if (!fresh.length) return null;
  s.commit('Link tables', w => ({ ...w, relationships: [...w.relationships, ...fresh.map(r => ({ ...r, id: newId('rel') }))] }));
  const name = (id: string) => s.wb.tables.find(t => t.id === id)?.name ?? id;
  return `I linked ${fresh.map(l => `${name(l.fromTable)} to ${name(l.toTable)} on ${l.fromColumn}`).join(', ')}, guessed from matching values, so the question can use both. Undo removes it; see Data > Relationships.`;
}
