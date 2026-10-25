// wb.model and wb.app for macros and plain-English commands: data model extras (hierarchies,
// roles and View as, field parameters, perspectives, calculated tables, display folders) and the
// app's own helpers (help, the tour, shortcuts, sample workbooks, undo history, high contrast).
// Names of tables, columns and measures are matched loosely, like column names in English macros.

import { useStore } from '../store/store';
import { useUi } from '../store/ui';
import type { FieldRef, Table, Workbook } from '../engine/types';
import { newId } from '../engine/address';
import { matchHeaders } from './block';
import { calcTableGrid, suggestHierarchies } from '../engine/modelExtras';
import { setViewAs } from '../store/viewAs';

const st = () => useStore.getState();
const quote = (t: Table) => (/^[A-Za-z_][\w]*$/.test(t.name) ? t.name : `'${t.name.replace(/'/g, "''")}'`);
const daxText = (v: string) => (/^-?\d+(\.\d+)?$/.test(v.trim()) ? v.trim() : `"${v.replace(/"/g, '""')}"`);

function tableOf(name: string): Table {
  const ts = st().wb.tables;
  const hit = ts.find(t => t.name.toLowerCase() === name.trim().toLowerCase()) ?? ts.find(t => t.name === matchHeaders(name, ts.map(x => x.name))[0]);
  if (!hit) throw new Error(`No table called "${name}". Tables are: ${ts.map(t => t.name).join(', ') || '(none yet)'}`);
  return hit;
}

/** A column given loosely ("region", "Sales region"), in a named table or in any table. */
function columnOf(name: string, table?: string): { table: Table; column: string } {
  const s = st();
  const tables = table ? [tableOf(table)] : s.wb.tables;
  // "Customers Region" or "Customers[Region]" name the table too
  const m = /^'?(.+?)'?\s*\[(.+)\]$/.exec(name.trim());
  if (m && !table) return columnOf(m[2], m[1]);
  for (const t of tables) {
    const heads = s.model.dataset(t.id)?.headers ?? [];
    const exact = heads.find(h => h.toLowerCase() === name.trim().toLowerCase());
    if (exact) return { table: t, column: exact };
  }
  for (const t of tables) {
    const heads = s.model.dataset(t.id)?.headers ?? [];
    const hit = matchHeaders(name, heads)[0];
    if (hit) return { table: t, column: hit };
  }
  if (!table) {
    // "customer region": a table name and then a column
    for (const t of s.wb.tables) if (name.toLowerCase().startsWith(t.name.toLowerCase() + ' ')) { try { return columnOf(name.slice(t.name.length + 1), t.name); } catch { /* keep looking */ } }
  }
  throw new Error(`No column called "${name}"${table ? ` in ${table}` : ''}`);
}

/** A column or a measure as a field for a visual. */
function fieldOf(name: string): FieldRef {
  const s = st();
  const ms = s.wb.measures.find(m => m.name.toLowerCase() === name.trim().toLowerCase()) ?? s.wb.measures.find(m => m.name === matchHeaders(name, s.wb.measures.map(x => x.name))[0]);
  if (ms && ms.name.toLowerCase() === name.trim().toLowerCase()) return { measure: ms.id };
  try { const c = columnOf(name); return { table: c.table.id, column: c.column }; } catch (e) { if (ms) return { measure: ms.id }; throw e; }
}

const unique = (wb: Workbook, base: string, taken: (wb: Workbook) => string[]) => {
  let n = base.trim() || 'New', k = 2;
  const have = taken(wb).map(x => x.toLowerCase());
  while (have.includes(n.toLowerCase())) n = `${base.trim()} ${k++}`;
  return n;
};

export function modelApi() {
  return {
    /** A drill path through columns of one table: addHierarchy("Product", "Sales", ["Category", "Product"]). With no levels, the natural one is found. */
    addHierarchy(name: string, table: string | undefined, levels: string[] = []): string {
      const s = st();
      let t: Table, cols: string[];
      if (levels.length) {
        const first = columnOf(levels[0], table);
        t = first.table;
        cols = levels.map(l => columnOf(l, t.name).column);
      } else {
        const found = suggestHierarchies(s.model).filter(h => !table || h.tableId === tableOf(table).id);
        if (!found.length) throw new Error('I found no columns that nest inside each other. Name the levels, e.g. add a hierarchy Category, Subcategory, Product');
        t = s.wb.tables.find(x => x.id === found[0].tableId)!;
        cols = found[0].levels;
      }
      const hname = unique(s.wb, name || `${cols[0]} hierarchy`, wb => (wb.hierarchies ?? []).map(h => h.name));
      s.commit(`Add hierarchy ${hname}`, wb => ({ ...wb, hierarchies: [...(wb.hierarchies ?? []), { id: newId('hi'), name: hname, tableId: t.id, levels: cols }] }));
      s.toast(`Hierarchy ${hname}: ${cols.join(', ')}. Drag it onto a chart's axis, then drill from one level to the next.`, 'success');
      return hname;
    },
    /** Make every natural hierarchy the data has. Returns how many were made. */
    findHierarchies(): number {
      const found = suggestHierarchies(st().model);
      for (const h of found) this.addHierarchy(h.name, st().wb.tables.find(t => t.id === h.tableId)!.name, h.levels);
      if (!found.length) st().toast('No columns nest inside each other, so there is no hierarchy to make.', 'info');
      return found.length;
    },
    /**
     * A row-level security role: addRole("North team", "Region", "North") lets the role see only North rows;
     * addRole("Owners", "Owner", "@user") shows each person the rows where Owner is their name. A DAX
     * condition works too: addRole("Big", "", "", "Sales[Amount] > 1000").
     */
    addRole(name: string, column: string, value: string, dax?: string): string {
      const s = st();
      let tid: string, filter: string;
      if (dax?.trim()) {
        const m = /^\s*'?([^'[]+?)'?\s*\[/.exec(dax);
        const t = m ? tableOf(m[1]) : s.wb.tables[0];
        if (!t) throw new Error('Make a table first');
        tid = t.id; filter = dax.trim();
      } else {
        const c = columnOf(column);
        tid = c.table.id;
        const v = value.trim();
        const op = /^(not|!=|<>)\s+/i.test(v) ? '<>' : '=';
        const val = v.replace(/^(not|!=|<>)\s+/i, '');
        filter = `${quote(c.table)}[${c.column}] ${op} ${/^@?(user|me|the user|the viewer|viewer|the person viewing)$/i.test(val) ? 'USERPRINCIPALNAME()' : daxText(val)}`;
      }
      const rname = unique(s.wb, name || 'Role', wb => (wb.roles ?? []).map(r => r.name));
      s.commit(`Add role ${rname}`, wb => ({ ...wb, roles: [...(wb.roles ?? []), { id: newId('rl'), name: rname, filters: { [tid]: filter } }] }));
      s.toast(`Role ${rname} sees rows where ${filter}. Use View as in Analytics to check it.`, 'success');
      return rname;
    },
    /** See reports as a role sees them (and as a user, for roles that use USERPRINCIPALNAME). */
    viewAs(role: string, user?: string) {
      const roles = st().wb.roles ?? [];
      const r = roles.find(x => x.name.toLowerCase() === role.trim().toLowerCase()) ?? roles.find(x => x.name === matchHeaders(role, roles.map(y => y.name))[0]);
      if (!r) throw new Error(`No role called "${role}". Roles are: ${roles.map(x => x.name).join(', ') || '(none yet)'}`);
      setViewAs(r.id, user);
      st().toast(`Viewing as ${r.name}${user ? ` (${user})` : ''}. Every number now shows only what this role may see.`, 'info', { label: 'Stop', run: () => setViewAs() });
    },
    stopViewAs() { setViewAs(); st().toast('Back to seeing all the data.', 'info'); },
    /** A field parameter: a viewer picks which of these fields a visual shows. */
    addFieldParameter(name: string, fields: string[]): string {
      const s = st();
      if (fields.length < 2) throw new Error('A field parameter needs at least two fields to pick from');
      const refs = fields.map(fieldOf);
      const pname = unique(s.wb, name || 'Parameter', wb => (wb.fieldParams ?? []).map(p => p.name));
      s.commit(`Add field parameter ${pname}`, wb => ({ ...wb, fieldParams: [...(wb.fieldParams ?? []), { id: newId('fp'), name: pname, fields: refs, pick: 0 }] }));
      s.toast(`Field parameter ${pname}: ${refs.map(f => s.model.fieldLabel(f)).join(', ')}. Drag it into a chart; a picker on the chart switches between them.`, 'success');
      return pname;
    },
    /** Pick the field a parameter shows. */
    pick(parameter: string, field: string) {
      const s = st();
      const p = (s.wb.fieldParams ?? []).find(x => x.name.toLowerCase() === parameter.trim().toLowerCase());
      if (!p) throw new Error(`No field parameter called "${parameter}"`);
      const want = fieldOf(field);
      const i = p.fields.findIndex(f => (f.measure ? f.measure === want.measure : f.table === want.table && f.column === want.column));
      if (i < 0) throw new Error(`${field} is not one of the fields in ${p.name}`);
      s.commit(`Show ${field}`, wb => ({ ...wb, fieldParams: (wb.fieldParams ?? []).map(x => (x.id === p.id ? { ...x, pick: i } : x)) }));
    },
    /** A perspective: only these tables (and their measures) in the field list. */
    addPerspective(name: string, tables: string[], measures: string[] = []): string {
      const s = st();
      const ts = tables.map(t => tableOf(t).id);
      const ms = measures.map(m => { const f = fieldOf(m); if (!f.measure) throw new Error(`${m} is not a measure`); return f.measure; });
      const pname = unique(s.wb, name || 'Perspective', wb => (wb.perspectives ?? []).map(p => p.name));
      s.commit(`Add perspective ${pname}`, wb => ({ ...wb, perspectives: [...(wb.perspectives ?? []), { id: newId('ps'), name: pname, tables: ts, measures: ms }] }));
      s.toast(`Perspective ${pname}. Pick it above the field list to see only its fields.`, 'success');
      return pname;
    },
    /** A calculated table: addCalcTable("Top customers", "TOPN(10, VALUES(Sales[Customer]), [Revenue])"). Written to its own sheet. */
    addCalcTable(name: string, dax: string): string {
      const s = st();
      const out = calcTableGrid(s.model, dax);
      if ('error' in out) throw new Error(`That table formula did not work: ${out.error}`);
      const tname = unique(s.wb, (name || 'Calculated table').replace(/[^A-Za-z0-9_ ]/g, '').trim() || 'Calculated table', wb => [...wb.tables.map(t => t.name), ...wb.sheets.map(x => x.name)]);
      const id = newId('ct');
      const t = s.createTableFromGrid(tname, out.grid, out.formats);
      if (!t) throw new Error('The table formula gave no rows');
      st().commit(`Calculated table ${t.name}`, wb => ({ ...wb, calcTables: [...(wb.calcTables ?? []), { id, name: t.name, dax }], tables: wb.tables.map(x => (x.id === t.id ? { ...x, calcTable: id } : x)) }));
      return t.name;
    },
    /** Work out every calculated table again from its formula. */
    refreshCalcTables(): number {
      let n = 0;
      for (const ct of st().wb.calcTables ?? []) {
        const t = st().wb.tables.find(x => x.calcTable === ct.id);
        const out = calcTableGrid(st().model, ct.dax);
        if (!t || 'error' in out) continue;
        st().refreshTable(t.id, out.grid.slice(1), out.grid[0].map(String));
        n++;
      }
      return n;
    },
    /** Put a column or a measure in a display folder ("Money\\Margins" nests folders). */
    setFolder(field: string, folder: string) {
      const s = st();
      const f = fieldOf(field);
      if (f.measure) { s.updateMeasure(f.measure, { folder: folder.trim() || undefined }); return; }
      s.commit('Display folder', wb => ({ ...wb, tables: wb.tables.map(t => (t.id === f.table ? { ...t, columnFolders: { ...(t.columnFolders ?? {}), [f.column!]: folder.trim() } } : t)) }));
    },
  };
}

/** The app's own helpers, so plain English can open them. */
export function appApi() {
  const ui = () => useUi.getState();
  return {
    /** Open the help centre, at a topic or a search. */
    help(search = '') { ui().open('help', { q: search }); },
    tour() { ui().open('tour'); },
    shortcuts() { ui().open('shortcuts'); },
    history() { ui().open('history'); },
    automations() { ui().open('automations'); },
    /** Open a sample workbook: sales, hr, finance or inventory (made on this device). */
    async sample(kind = 'sales') { const { openSampleKind } = await import('../ui/shell/gallery'); openSampleKind(kind); },
    highContrast(on = true) { void import('../ui/shell/a11y').then(m => m.setHighContrast(on)); },
  };
}
