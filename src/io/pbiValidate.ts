// Checks a Power BI project (.pbip) against the structural rules Power BI
// Desktop applies when it opens one: the files it needs, JSON that parses with
// the keys each schema requires, TMDL that is indented and nested the way the
// TMDL parser expects, and every field a visual, filter, sort, relationship or
// DAX expression names pointing at a real column or measure of the model.
// Used by the tests; it returns a list of plain English problems, empty when
// the project is sound.

import type { ZipEntry } from './zip';

export interface ModelFields {
  tables: Map<string, { columns: Map<string, string>; measures: Set<string>; hierarchies: Map<string, Set<string>>; calcGroup: boolean; isDate: boolean; partitions: number }>;
  relationships: { from: [string, string]; to: [string, string] }[];
  roles: string[];
}

export interface PbipCheck { problems: string[]; model: ModelFields; files: Map<string, string> }

// ── TMDL ──────────────────────────────────────────────────────────────────

export interface TmdlNode { kw: string; name: string; value?: string; expr?: string; depth: number; line: number; children: TmdlNode[]; props: Map<string, string | true>; description?: string }

/** Objects each parent may hold, and the properties (and flags) each object may carry. */
const CHILDREN: Record<string, string[]> = {
  '': ['database', 'model', 'table', 'relationship', 'role', 'expression', 'annotation', 'ref', 'culture', 'perspective', 'dataSource'],
  model: ['dataAccessOptions', 'annotation', 'queryGroup'],
  table: ['measure', 'column', 'hierarchy', 'partition', 'calculationGroup', 'annotation'],
  measure: ['annotation', 'formatStringDefinition', 'detailRowsDefinition'],
  column: ['annotation', 'variation'],
  hierarchy: ['level', 'annotation'],
  level: ['annotation'],
  partition: ['source', 'annotation'],
  calculationGroup: ['calculationItem'],
  calculationItem: ['formatStringDefinition'],
  role: ['tablePermission', 'annotation', 'member'],
  expression: ['annotation'],
  relationship: ['annotation'],
  database: [], dataAccessOptions: [], tablePermission: [], annotation: [], source: [], formatStringDefinition: [], ref: [],
};
const PROPS: Record<string, string[]> = {
  database: ['compatibilityLevel', 'compatibilityMode', 'language', 'collation'],
  model: ['culture', 'defaultPowerBIDataSourceVersion', 'discourageImplicitMeasures', 'sourceQueryCulture', 'description', 'defaultMode', 'dataSourceVersion'],
  dataAccessOptions: ['legacyRedirects', 'returnErrorValuesAsNull', 'fastCombine'],
  table: ['lineageTag', 'dataCategory', 'isHidden', 'description', 'isPrivate', 'excludeFromModelRefresh'],
  measure: ['formatString', 'displayFolder', 'lineageTag', 'isHidden', 'description', 'dataCategory', 'isSimpleMeasure'],
  column: ['dataType', 'isHidden', 'isKey', 'formatString', 'dataCategory', 'lineageTag', 'summarizeBy', 'sourceColumn', 'sortByColumn', 'isDataTypeInferred', 'displayFolder', 'description', 'isNameInferred', 'isUnique', 'isNullable', 'isAvailableInMdx', 'type', 'sourceLineageTag'],
  hierarchy: ['lineageTag', 'displayFolder', 'isHidden', 'description'],
  level: ['lineageTag', 'column', 'ordinal'],
  partition: ['mode', 'queryGroup', 'dataView'],
  calculationGroup: ['precedence', 'description'],
  calculationItem: ['ordinal', 'description'],
  relationship: ['isActive', 'crossFilteringBehavior', 'fromCardinality', 'toCardinality', 'joinOnDateBehavior', 'fromColumn', 'toColumn', 'securityFilteringBehavior', 'relyOnReferentialIntegrity'],
  role: ['modelPermission', 'description'],
  expression: ['lineageTag', 'queryGroup', 'description', 'kind'],
};
/** Objects declared without a name. */
const NAMELESS = new Set(['database', 'calculationGroup', 'dataAccessOptions']);
/** Objects whose value is an expression (`source = ...`). */
const EXPR_OBJECTS = new Set(['source', 'formatStringDefinition', 'detailRowsDefinition']);
const DATA_TYPES = new Set(['string', 'int64', 'double', 'decimal', 'dateTime', 'boolean', 'binary', 'variant']);
const SUMMARIZE = new Set(['none', 'sum', 'count', 'min', 'max', 'average', 'distinctCount', 'default']);

/** Reads `'quoted name'` or a bare identifier from the start of `s`. */
export function readTmdlName(s: string): { name: string; rest: string } | null {
  if (s.startsWith("'")) {
    let i = 1, name = '';
    while (i < s.length) {
      if (s[i] === "'") { if (s[i + 1] === "'") { name += "'"; i += 2; continue; } return { name, rest: s.slice(i + 1) }; }
      name += s[i++];
    }
    return null;
  }
  // a bare name may hold anything but spaces, dots, equals signs, colons and quotes
  const m = /^[^\s.=:'"]+/.exec(s);
  return m ? { name: m[0], rest: s.slice(m[0].length) } : null;
}

/** Parses one TMDL file into a tree, reporting every structural problem it finds. */
export function parseTmdl(text: string, file: string, problems: string[]): TmdlNode {
  const root: TmdlNode = { kw: '', name: '', depth: -1, line: 0, children: [], props: new Map() };
  const stack: TmdlNode[] = [root];
  let exprOwner: TmdlNode | null = null;
  let exprLines: string[] = [];
  let pendingDesc: { depth: number; line: number; text: string[] } | null = null;
  const lines = text.split('\n');
  const err = (n: number, msg: string) => problems.push(`${file} line ${n}: ${msg}`);
  const closeExpr = () => {
    if (!exprOwner) return;
    if (!exprLines.length) err(exprOwner.line, `${exprOwner.kw} ${exprOwner.name} has "=" but no expression under it`);
    exprOwner.expr = exprLines.join('\n');
    exprOwner = null; exprLines = [];
  };
  lines.forEach((raw, i) => {
    const n = i + 1;
    if (/\r$/.test(raw)) raw = raw.slice(0, -1);
    if (!raw.trim()) { if (exprOwner) exprLines.push(''); return; }
    const tabs = /^\t*/.exec(raw)![0].length;
    const rest = raw.slice(tabs);
    if (exprOwner && tabs >= exprOwner.depth + 2) { exprLines.push(raw.slice(exprOwner.depth + 2)); return; }
    closeExpr();
    if (/^[ ]/.test(rest)) { err(n, 'indented with spaces; TMDL needs tabs'); return; }
    while (stack.length > 1 && stack[stack.length - 1].depth >= tabs) stack.pop();
    const parent = stack[stack.length - 1];
    if (tabs !== parent.depth + 1) { err(n, `indented ${tabs} levels, expected ${parent.depth + 1} under ${parent.kw || 'the file'}`); return; }

    if (rest.startsWith('///')) {
      if (pendingDesc && pendingDesc.depth === tabs) pendingDesc.text.push(rest.slice(3).trim());
      else pendingDesc = { depth: tabs, line: n, text: [rest.slice(3).trim()] };
      return;
    }
    const desc = pendingDesc;
    pendingDesc = null;
    const takeDesc = (node: TmdlNode) => { if (desc) { if (desc.depth !== tabs) err(desc.line, 'description is not at the level of the object after it'); node.description = desc.text.join('\n'); } };
    const noDesc = () => { if (desc) err(desc.line, 'a /// description must come right before an object'); };

    // property `name: value`
    let m = /^([A-Za-z][A-Za-z0-9]*):\s*(.*)$/.exec(rest);
    if (m) {
      noDesc();
      if (!(PROPS[parent.kw] ?? []).includes(m[1])) err(n, `"${m[1]}" is not a property of ${parent.kw || 'the file'}`);
      if (!m[2].trim()) err(n, `"${m[1]}" has no value`);
      parent.props.set(m[1], m[2].trim());
      return;
    }
    // a flag on its own (isHidden), or a nameless object (calculationGroup)
    m = /^([A-Za-z][A-Za-z0-9]*)$/.exec(rest);
    if (m && !NAMELESS.has(m[1])) {
      noDesc();
      if (!(PROPS[parent.kw] ?? []).includes(m[1])) err(n, `"${m[1]}" is not a property of ${parent.kw || 'the file'}`);
      parent.props.set(m[1], true);
      return;
    }
    const kwm = /^([A-Za-z][A-Za-z0-9]*)\s*(.*)$/.exec(rest)!;
    const kw = kwm[1];
    let after = kwm[2];
    if (!(CHILDREN[parent.kw] ?? []).includes(kw)) { err(n, `"${kw}" cannot sit inside ${parent.kw || 'the file'}`); return; }
    const node: TmdlNode = { kw, name: '', depth: tabs, line: n, children: [], props: new Map() };
    if (kw === 'ref') {
      const rm = /^(table|role|perspective|culture|expression)\s+(.*)$/.exec(after);
      const nm = rm && readTmdlName(rm[2]);
      if (!rm || !nm || nm.rest.trim()) err(n, 'a ref line must be "ref table <name>"');
      else { node.value = rm[1]; node.name = nm.name; }
      noDesc();
      parent.children.push(node);
      return;
    }
    if (!NAMELESS.has(kw) && !EXPR_OBJECTS.has(kw)) {
      const nm = readTmdlName(after);
      if (!nm) { err(n, `${kw} has a name that needs single quotes: ${after}`); return; }
      node.name = nm.name;
      after = nm.rest;
    }
    after = after.trim();
    if (after.startsWith('=')) {
      const v = after.slice(1).trim();
      if (kw === 'partition') { node.value = v; if (!/^(m|calculated|entity|calculationGroup)$/.test(v)) err(n, `partition type "${v}" is not known`); }
      else if (v) node.expr = v;
      else { exprOwner = node; exprLines = []; }
    } else if (after) err(n, `unexpected text after ${kw} ${node.name}: ${after}`);
    if (kw === 'annotation' && node.expr === undefined && exprOwner !== node) err(n, 'an annotation needs "= value"');
    takeDesc(node);
    parent.children.push(node);
    stack.push(node);
  });
  closeExpr();
  const tail = pendingDesc as { line: number } | null;
  if (tail) err(tail.line, 'a /// description at the end of the file describes nothing');
  return root;
}

// ── DAX references ────────────────────────────────────────────────────────

/** Table[Column] and [Name] references in a DAX expression, plus whether its brackets balance. */
export function daxRefs(dax: string): { refs: { table?: string; name: string }[]; balanced: boolean } {
  const refs: { table?: string; name: string }[] = [];
  let depth = 0, ok = true, i = 0;
  const vars = new Set<string>();
  for (const m of dax.matchAll(/\bVAR\s+([A-Za-z_][A-Za-z0-9_]*)/gi)) vars.add(m[1].toLowerCase());
  while (i < dax.length) {
    const ch = dax[i];
    if (ch === '"') { i++; while (i < dax.length && !(dax[i] === '"' && dax[i + 1] !== '"')) i += dax[i] === '"' ? 2 : 1; i++; continue; }
    if (ch === '/' && dax[i + 1] === '/') { while (i < dax.length && dax[i] !== '\n') i++; continue; }
    if (ch === '-' && dax[i + 1] === '-') { while (i < dax.length && dax[i] !== '\n') i++; continue; }
    if (ch === '/' && dax[i + 1] === '*') { const e = dax.indexOf('*/', i + 2); i = e < 0 ? dax.length : e + 2; continue; }
    if (ch === '(') { depth++; i++; continue; }
    if (ch === ')') { depth--; if (depth < 0) ok = false; i++; continue; }
    let table: string | undefined;
    if (ch === "'") {
      const nm = readTmdlName(dax.slice(i));
      if (!nm) { ok = false; break; }
      table = nm.name; i = dax.length - nm.rest.length;
      if (dax[i] !== '[') continue;
    } else if (/[A-Za-z_]/.test(ch) && !/[A-Za-z0-9_.]/.test(dax[i - 1] ?? ' ')) {
      const m = /^[A-Za-z_][A-Za-z0-9_]*/.exec(dax.slice(i))!;
      i += m[0].length;
      if (dax[i] !== '[') continue;
      if (vars.has(m[0].toLowerCase())) { while (i < dax.length && dax[i] !== ']') i++; i++; continue; }
      table = m[0];
    }
    if (dax[i] === '[') {
      let j = i + 1, name = '';
      while (j < dax.length) { if (dax[j] === ']') { if (dax[j + 1] === ']') { name += ']'; j += 2; continue; } break; } name += dax[j++]; }
      if (j >= dax.length) { ok = false; break; }
      refs.push({ table, name });
      i = j + 1;
      continue;
    }
    i++;
  }
  return { refs, balanced: ok && depth === 0 };
}

// ── the project ───────────────────────────────────────────────────────────

const PBIR_BASE = 'https://developer.microsoft.com/json-schemas/fabric/item/report/';

/** Every problem Power BI Desktop would trip over in this project. Paths are as written in the zip. */
export function validatePbip(entries: ZipEntry[]): PbipCheck {
  const problems: string[] = [];
  const files = new Map<string, string>();
  for (const e of entries) files.set(e.path, typeof e.data === 'string' ? e.data : new TextDecoder().decode(e.data));
  const model: ModelFields = { tables: new Map(), relationships: [], roles: [] };

  const pbipPath = [...files.keys()].find(p => p.endsWith('.pbip'));
  if (!pbipPath) return { problems: ['no .pbip file'], model, files };
  const root = pbipPath.slice(0, pbipPath.lastIndexOf('/') + 1);
  const name = pbipPath.slice(root.length, -'.pbip'.length);
  const sm = `${root}${name}.SemanticModel/`, rp = `${root}${name}.Report/`;
  const need = (p: string) => { if (!files.has(p)) problems.push(`missing ${p.slice(root.length)}`); return files.has(p); };

  // JSON files parse, and their $schema points at Microsoft's schemas
  const parsed = new Map<string, Record<string, unknown>>();
  for (const [p, text] of files) {
    if (!/\.(json|pbip|pbir|pbism)$|\/\.platform$/.test(p)) continue;
    try { parsed.set(p, JSON.parse(text.replace(/^﻿/, ''))); } catch (e) { problems.push(`${p.slice(root.length)} is not valid JSON (${(e as Error).message})`); }
  }
  const J = (p: string) => parsed.get(p) as Record<string, any> | undefined;
  for (const [p, o] of parsed) {
    if (p.startsWith(`${rp}StaticResources/`) || p === `${root}MeeBI theme.json`) continue;
    const s = o.$schema;
    if (typeof s !== 'string') { if (!/\.(pbir|pbism)$/.test(p) || p.endsWith('.pbir')) problems.push(`${p.slice(root.length)} has no $schema`); continue; }
    if (!/^https:\/\/developer\.microsoft\.com\/json-schemas\/fabric\/.+\/schema\.json$/.test(s)) problems.push(`${p.slice(root.length)} has an unknown $schema ${s}`);
  }

  // root files
  const pbip = J(pbipPath);
  if (pbip) {
    if (pbip.version !== '1.0') problems.push('.pbip version must be "1.0"');
    const rpath = pbip.artifacts?.[0]?.report?.path;
    if (rpath !== `${name}.Report`) problems.push(`.pbip points at ${rpath}, not ${name}.Report`);
  }
  for (const p of [`${sm}definition.pbism`, `${sm}.platform`, `${sm}definition/database.tmdl`, `${sm}definition/model.tmdl`, `${rp}definition.pbir`, `${rp}.platform`, `${rp}definition/report.json`, `${rp}definition/version.json`, `${rp}definition/pages/pages.json`]) need(p);
  for (const [p, type] of [[`${sm}.platform`, 'SemanticModel'], [`${rp}.platform`, 'Report']] as const) {
    const o = J(p);
    if (o && (o.metadata?.type !== type || !o.metadata?.displayName || !/^[0-9a-f-]{36}$/.test(o.config?.logicalId ?? ''))) problems.push(`${p.slice(root.length)} needs metadata.type ${type}, a displayName and a logicalId`);
  }
  const pbism = J(`${sm}definition.pbism`);
  if (pbism && !(parseFloat(pbism.version) >= 4)) problems.push('definition.pbism must be version 4.0 or higher to hold a TMDL model');
  const pbir = J(`${rp}definition.pbir`);
  if (pbir) {
    if (pbir.version !== '4.0') problems.push('definition.pbir must be version "4.0"');
    const by = pbir.datasetReference?.byPath?.path;
    if (typeof by !== 'string') problems.push('definition.pbir has no datasetReference.byPath');
    else if (![...files.keys()].some(p => p.startsWith(`${rp}${by}/`.replace(/[^/]+\/\.\.\//, '')))) problems.push(`definition.pbir points at ${by}, which is not in the project`);
    if ('byConnection' in (pbir.datasetReference ?? {})) problems.push('definition.pbir must not have byConnection next to byPath');
  }
  if (files.has(`${sm}model.bim`)) problems.push('model.bim and a TMDL definition folder cannot both be present');
  if (files.has(`${rp}report.json`)) problems.push('the legacy report.json cannot sit next to the PBIR definition folder');

  // ── semantic model ──
  const tmdl = [...files.keys()].filter(p => p.startsWith(`${sm}definition/`) && p.endsWith('.tmdl'));
  const trees = new Map<string, TmdlNode>();
  for (const p of tmdl) {
    const rel = p.slice(`${sm}definition/`.length);
    if (!/^(database|model|relationships|expressions|dataSources|functions)\.tmdl$|^(tables|roles|cultures|perspectives)\/[^/]+\.tmdl$/.test(rel)) problems.push(`${rel} is not a file name TMDL uses`);
    trees.set(rel, parseTmdl(files.get(p)!, rel, problems));
  }
  const top = (rel: string, kw: string) => trees.get(rel)?.children.filter(c => c.kw === kw) ?? [];
  if (trees.has('database.tmdl') && top('database.tmdl', 'database').length !== 1) problems.push('database.tmdl must declare one database');
  const db = top('database.tmdl', 'database')[0];
  if (db && !(Number(db.props.get('compatibilityLevel')) >= 1550)) problems.push('compatibilityLevel must be 1550 or higher');
  const modelNode = top('model.tmdl', 'model')[0];
  if (trees.has('model.tmdl') && !modelNode) problems.push('model.tmdl must declare the model');
  const refTables = new Set((trees.get('model.tmdl')?.children ?? []).filter(c => c.kw === 'ref' && c.value === 'table').map(c => c.name));
  const refRoles = new Set((trees.get('model.tmdl')?.children ?? []).filter(c => c.kw === 'ref' && c.value === 'role').map(c => c.name));

  const tableNodes: TmdlNode[] = [];
  for (const [rel, tree] of trees) {
    if (!rel.startsWith('tables/')) continue;
    const ts = tree.children.filter(c => c.kw === 'table');
    if (ts.length !== 1) { problems.push(`${rel} must declare exactly one table`); continue; }
    const t = ts[0];
    tableNodes.push(t);
    if (rel !== `tables/${t.name.replace(/[\\/:*?"<>|]/g, '_')}.tmdl`) problems.push(`${rel} holds table ${t.name}; the file should be named after it`);
    if (!refTables.has(t.name)) problems.push(`model.tmdl has no "ref table" for ${t.name}`);
  }
  for (const r of refTables) if (!tableNodes.some(t => t.name === r)) problems.push(`model.tmdl refers to table ${r}, which has no file`);

  const allMeasures = new Set<string>();
  for (const t of tableNodes) {
    const columns = new Map<string, string>();
    const measures = new Set<string>();
    const hierarchies = new Map<string, Set<string>>();
    const lower = new Set<string>();
    const calcGroup = t.children.some(c => c.kw === 'calculationGroup');
    for (const c of t.children) {
      if (c.kw !== 'column' && c.kw !== 'measure' && c.kw !== 'hierarchy') continue;
      const key = `${c.kw === 'hierarchy' ? 'h' : 'f'}${c.name.toLowerCase()}`;
      if (lower.has(key)) problems.push(`${t.name} has two fields called ${c.name}`);
      lower.add(key);
      if (c.kw === 'column') {
        const dt = c.props.get('dataType');
        if (typeof dt !== 'string' || !DATA_TYPES.has(dt)) problems.push(`column ${t.name}[${c.name}] has dataType ${String(dt)}`);
        const sb = c.props.get('summarizeBy');
        if (typeof sb === 'string' && !SUMMARIZE.has(sb)) problems.push(`column ${t.name}[${c.name}] has summarizeBy ${sb}`);
        if (c.expr === undefined && !c.props.get('sourceColumn')) problems.push(`column ${t.name}[${c.name}] has neither a sourceColumn nor an expression`);
        columns.set(c.name, typeof dt === 'string' ? dt : '');
      } else if (c.kw === 'measure') {
        if (!c.expr) problems.push(`measure ${c.name} has no expression`);
        if (allMeasures.has(c.name.toLowerCase())) problems.push(`two measures are called ${c.name}`);
        allMeasures.add(c.name.toLowerCase());
        measures.add(c.name);
      } else {
        const levels = c.children.filter(l => l.kw === 'level');
        if (!levels.length) problems.push(`hierarchy ${t.name}.${c.name} has no levels`);
        hierarchies.set(c.name, new Set(levels.map(l => l.name)));
      }
    }
    const partitions = t.children.filter(c => c.kw === 'partition');
    if (!calcGroup && !partitions.length) problems.push(`table ${t.name} has no partition, so it would load no data`);
    for (const p of partitions) {
      if (p.value === 'm' && !p.children.some(s => s.kw === 'source' && s.expr)) problems.push(`partition ${p.name} has no M source`);
      if (p.value === 'm' && !['import', 'directQuery', 'dual'].includes(String(p.props.get('mode')))) problems.push(`partition ${p.name} has mode ${String(p.props.get('mode'))}`);
      const src = p.children.find(s => s.kw === 'source')?.expr ?? '';
      if (p.value === 'm' && src && !/^\s*let\b[\s\S]*\bin\b/.test(src)) problems.push(`partition ${p.name} source is not a let ... in expression`);
    }
    model.tables.set(t.name, { columns, measures, hierarchies, calcGroup, isDate: t.props.get('dataCategory') === 'Time', partitions: partitions.length });
  }
  // second pass: references inside each table
  for (const t of tableNodes) {
    const info = model.tables.get(t.name)!;
    for (const c of t.children) {
      if (c.kw === 'column') {
        const sb = c.props.get('sortByColumn');
        if (typeof sb === 'string') { const nm = readTmdlName(sb); if (!nm || !info.columns.has(nm.name)) problems.push(`${t.name}[${c.name}] sorts by ${sb}, which is not a column of ${t.name}`); }
      }
      if (c.kw === 'hierarchy') for (const l of c.children.filter(x => x.kw === 'level')) {
        const col = l.props.get('column');
        const nm = typeof col === 'string' ? readTmdlName(col) : null;
        if (!nm || !info.columns.has(nm.name)) problems.push(`level ${l.name} of ${t.name}.${c.name} uses ${String(col)}, which is not a column`);
      }
      if (c.kw === 'calculationGroup') {
        if (!info.columns.size) problems.push(`calculation group ${t.name} needs a column for its item names`);
        const items = c.children.filter(x => x.kw === 'calculationItem');
        if (!items.length) problems.push(`calculation group ${t.name} has no items`);
        for (const it of items) if (!it.expr) problems.push(`calculation item ${it.name} has no expression`);
      }
    }
    if (info.isDate) {
      const key = t.children.find(c => c.kw === 'column' && c.props.get('isKey') === true);
      if (!key || key.props.get('dataType') !== 'dateTime') problems.push(`date table ${t.name} needs a dateTime key column marked isKey`);
    }
  }
  // relationships
  const colRef = (v: string | true | undefined): [string, string] | null => {
    if (typeof v !== 'string') return null;
    const a = readTmdlName(v);
    if (!a || !a.rest.startsWith('.')) return null;
    const b = readTmdlName(a.rest.slice(1));
    return b && !b.rest.trim() ? [a.name, b.name] : null;
  };
  for (const r of trees.get('relationships.tmdl')?.children ?? []) {
    if (r.kw !== 'relationship') continue;
    const from = colRef(r.props.get('fromColumn')), to = colRef(r.props.get('toColumn'));
    for (const [side, ref] of [['fromColumn', from], ['toColumn', to]] as const) {
      if (!ref) problems.push(`relationship ${r.name} has no valid ${side}`);
      else if (!model.tables.get(ref[0])?.columns.has(ref[1])) problems.push(`relationship ${r.name} uses ${ref[0]}.${ref[1]}, which is not a column`);
    }
    if (from && to) {
      model.relationships.push({ from, to });
      const a = model.tables.get(from[0])?.columns.get(from[1]), b = model.tables.get(to[0])?.columns.get(to[1]);
      if (a && b && a !== b) problems.push(`relationship ${from.join('.')} to ${to.join('.')} joins a ${a} column to a ${b} column`);
    }
  }
  // roles
  for (const [rel, tree] of trees) {
    if (!rel.startsWith('roles/')) continue;
    for (const r of tree.children.filter(c => c.kw === 'role')) {
      model.roles.push(r.name);
      if (!refRoles.has(r.name)) problems.push(`model.tmdl has no "ref role" for ${r.name}`);
      for (const tp of r.children.filter(c => c.kw === 'tablePermission')) if (!model.tables.has(tp.name)) problems.push(`role ${r.name} filters ${tp.name}, which is not a table`);
    }
  }
  // DAX: brackets balance and every reference names a real field
  const anyColumn = (name: string) => [...model.tables.values()].some(t => t.columns.has(name));
  const checkDax = (dax: string, where: string, home: string) => {
    const { refs, balanced } = daxRefs(dax);
    if (!balanced) problems.push(`${where}: brackets do not balance`);
    for (const r of refs) {
      if (r.table) {
        const t = model.tables.get(r.table);
        if (!t) problems.push(`${where}: ${r.table} is not a table`);
        else if (!t.columns.has(r.name) && !t.measures.has(r.name)) problems.push(`${where}: ${r.table}[${r.name}] is not a column of ${r.table}`);
      } else if (!allMeasures.has(r.name.toLowerCase()) && !model.tables.get(home)?.columns.has(r.name) && !anyColumn(r.name)) problems.push(`${where}: [${r.name}] is not a measure or column`);
    }
  };
  for (const t of tableNodes) for (const c of t.children) {
    if ((c.kw === 'measure' || c.kw === 'column') && c.expr) checkDax(c.expr, `${c.kw} ${t.name}[${c.name}]`, t.name);
    if (c.kw === 'calculationGroup') for (const it of c.children) if (it.expr) checkDax(it.expr, `calculation item ${it.name}`, t.name);
  }
  for (const [rel, tree] of trees) if (rel.startsWith('roles/')) for (const r of tree.children) for (const tp of r.children) if (tp.expr) checkDax(tp.expr, `role ${r.name} on ${tp.name}`, tp.name);

  // ── report ──
  const report = J(`${rp}definition/report.json`);
  if (report) {
    if (report.$schema !== `${PBIR_BASE}definition/report/3.0.0/schema.json` && !String(report.$schema).startsWith(`${PBIR_BASE}definition/report/`)) problems.push('report.json has the wrong $schema');
    const ct = report.themeCollection?.customTheme ?? report.themeCollection?.baseTheme;
    if (!ct) problems.push('report.json needs a themeCollection');
    else {
      if (!ct.reportVersionAtImport) problems.push('the report theme needs reportVersionAtImport');
      const folder = ct.type === 'SharedResources' ? 'SharedResources/BaseThemes' : 'RegisteredResources';
      const pkg = (report.resourcePackages ?? []).find((p: { name: string }) => p.name === (ct.type === 'SharedResources' ? 'SharedResources' : 'RegisteredResources'));
      if (!pkg?.items?.some((it: { name: string }) => it.name === ct.name)) problems.push(`theme ${ct.name} is not listed in resourcePackages`);
      if (ct.type === 'RegisteredResources' && !files.has(`${rp}StaticResources/${folder}/${ct.name}`)) problems.push(`theme file ${ct.name} is missing from StaticResources`);
    }
  }
  const version = J(`${rp}definition/version.json`);
  if (version && version.version !== '2.0.0') problems.push('version.json must say version 2.0.0');

  const pagesMeta = J(`${rp}definition/pages/pages.json`);
  const pageFolders = new Set([...files.keys()].map(p => /\/definition\/pages\/([^/]+)\/page\.json$/.exec(p)?.[1]).filter((x): x is string => !!x));
  const order: string[] = pagesMeta?.pageOrder ?? [];
  for (const p of order) if (!pageFolders.has(p)) problems.push(`pages.json lists page ${p}, which has no page.json`);
  for (const p of pageFolders) if (!order.includes(p)) problems.push(`page ${p} is missing from pages.json`);
  if (pagesMeta?.activePageName && !order.includes(pagesMeta.activePageName)) problems.push('pages.json activePageName is not a page');

  const fieldProblem = (f: any, where: string, aliases?: Map<string, string>): string | null => {
    const kind = f?.Column ? 'Column' : f?.Measure ? 'Measure' : f?.HierarchyLevel ? 'HierarchyLevel' : f?.Aggregation ? 'Aggregation' : null;
    if (!kind) return `${where}: a field must be a Column or a Measure`;
    if (kind === 'Aggregation') return fieldProblem(f.Aggregation.Expression, where, aliases);
    if (kind === 'HierarchyLevel') {
      const h = f.HierarchyLevel.Expression?.Hierarchy;
      const ent = h?.Expression?.SourceRef?.Entity ?? aliases?.get(h?.Expression?.SourceRef?.Source);
      return model.tables.get(ent)?.hierarchies.get(h?.Hierarchy)?.has(f.HierarchyLevel.Level) ? null : `${where}: hierarchy level ${f.HierarchyLevel.Level} is not in the model`;
    }
    const x = f[kind];
    const src = x.Expression?.SourceRef ?? {};
    const ent = src.Entity ?? aliases?.get(src.Source);
    if (!ent) return `${where}: ${src.Source ? `alias ${src.Source} is not in From` : 'field has no table'}`;
    const t = model.tables.get(ent);
    if (!t) return `${where}: ${ent} is not a table of the model`;
    if (kind === 'Column' && !t.columns.has(x.Property)) return `${where}: ${ent}[${x.Property}] is not a column`;
    if (kind === 'Measure' && !t.measures.has(x.Property)) return `${where}: [${x.Property}] is not a measure of ${ent}`;
    return null;
  };
  const conditionFields = (o: any, out: any[]) => {
    if (!o || typeof o !== 'object') return;
    if (o.Column || o.Measure) { out.push(o); return; }
    for (const v of Object.values(o)) conditionFields(v, out);
  };
  const checkFilterBody = (filter: any, where: string) => {
    if (filter.Version !== 2) problems.push(`${where}: filter Version must be 2`);
    // a Top N filter reads from a subquery of the top items (Type 2), which is checked as a query of its own
    const from: { Name: string; Entity?: string; Type?: number; Expression?: any }[] = filter.From ?? [];
    const aliases = new Map<string, string>(from.filter(x => x.Type !== 2).map(x => [x.Name, x.Entity ?? '']));
    for (const e of aliases.values()) if (!model.tables.has(e)) problems.push(`${where}: ${e} is not a table`);
    for (const x of from.filter(y => y.Type === 2)) {
      const q = x.Expression?.Subquery?.Query;
      if (!q) { problems.push(`${where}: subquery ${x.Name} has no query`); continue; }
      const subAliases = new Map<string, string>((q.From ?? []).map((y: { Name: string; Entity: string }) => [y.Name, y.Entity]));
      for (const e of subAliases.values()) if (!model.tables.has(e)) problems.push(`${where}: ${e} is not a table`);
      const subRefs: any[] = [];
      conditionFields(q.Select, subRefs);
      conditionFields(q.OrderBy, subRefs);
      for (const r of subRefs) { const p = fieldProblem(r, where, subAliases); if (p) problems.push(p); }
    }
    const refs: any[] = [];
    conditionFields(filter.Where, refs);
    if (!refs.length) problems.push(`${where}: filter has no condition`);
    for (const r of refs) { const p = fieldProblem(r, where, aliases); if (p) problems.push(p); }
  };
  const checkFilter = (f: any, where: string) => {
    if (!f?.name || !f.field) { problems.push(`${where}: a filter needs a name and a field`); return; }
    const fp = fieldProblem(f.field, where);
    if (fp) problems.push(fp);
    if (f.type && !['Categorical', 'Advanced', 'TopN', 'RelativeDate', 'RelativeTime', 'Include', 'Exclude', 'Tuple', 'Passthrough'].includes(f.type)) problems.push(`${where}: filter type ${f.type} is not known`);
    if (f.filter) checkFilterBody(f.filter, where);
  };

  for (const page of pageFolders) {
    const pp = `${rp}definition/pages/${page}/`;
    const pj = J(`${pp}page.json`);
    if (!pj) continue;
    const where = `page ${pj.displayName ?? page}`;
    for (const k of ['$schema', 'name', 'displayName', 'displayOption']) if (pj[k] === undefined) problems.push(`${where}: page.json needs ${k}`);
    if (pj.$schema !== `${PBIR_BASE}definition/page/2.0.0/schema.json`) problems.push(`${where}: wrong $schema`);
    if (pj.name !== page) problems.push(`${where}: name ${pj.name} does not match its folder ${page}`);
    if (String(pj.name).length > 50 || !/^[\w-]+$/.test(String(pj.name))) problems.push(`${where}: name must be up to 50 letters, digits, _ or -`);
    if (!['FitToPage', 'FitToWidth', 'ActualSize', 'ActualSizeTopLeft', 'DeprecatedDynamic'].includes(pj.displayOption)) problems.push(`${where}: displayOption ${pj.displayOption}`);
    if (!(pj.width > 0 && pj.height > 0)) problems.push(`${where}: needs a width and height`);
    for (const f of pj.filterConfig?.filters ?? []) checkFilter(f, where);
    const visualFolders = new Set([...files.keys()].map(p => p.startsWith(`${pp}visuals/`) ? /visuals\/([^/]+)\/visual\.json$/.exec(p)?.[1] : undefined).filter((x): x is string => !!x));
    for (const vi of pj.visualInteractions ?? []) if (!visualFolders.has(vi.source) || !visualFolders.has(vi.target)) problems.push(`${where}: an interaction names a visual that is not on the page`);
    if (pj.pageBinding) {
      const names = new Set((pj.filterConfig?.filters ?? []).map((f: { name: string }) => f.name));
      for (const p of pj.pageBinding.parameters ?? []) if (!names.has(p.boundFilter)) problems.push(`${where}: drillthrough parameter is bound to a missing filter`);
    }
    for (const vname of visualFolders) {
      const vj = J(`${pp}visuals/${vname}/visual.json`);
      if (!vj) continue;
      const vw = `${where}, visual ${vj.visual?.visualContainerObjects?.title?.[0]?.properties?.text?.expr?.Literal?.Value ?? vname}`;
      if (vj.$schema !== `${PBIR_BASE}definition/visualContainer/2.4.0/schema.json` && !String(vj.$schema).startsWith(`${PBIR_BASE}definition/visualContainer/`)) problems.push(`${vw}: wrong $schema`);
      if (vj.name !== vname) problems.push(`${vw}: name does not match its folder`);
      if (String(vj.name).length > 50 || !/^[\w-]+$/.test(String(vj.name))) problems.push(`${vw}: name must be up to 50 letters, digits, _ or -`);
      const pos = vj.position ?? {};
      for (const k of ['x', 'y', 'width', 'height']) if (typeof pos[k] !== 'number') problems.push(`${vw}: position needs ${k}`);
      if (!vj.visual && !vj.visualGroup) { problems.push(`${vw}: needs a visual`); continue; }
      if (!vj.visual) continue;
      if (typeof vj.visual.visualType !== 'string') problems.push(`${vw}: needs a visualType`);
      const qs = vj.visual.query?.queryState ?? {};
      for (const [role, st] of Object.entries(qs) as [string, any][]) {
        for (const p of st.projections ?? []) {
          const fp = fieldProblem(p.field, `${vw} ${role}`);
          if (fp) { problems.push(fp); continue; }
          const x = p.field.Column ?? p.field.Measure;
          const want = `${x.Expression.SourceRef.Entity}.${x.Property}`;
          if (p.queryRef !== want) problems.push(`${vw} ${role}: queryRef ${p.queryRef} should be ${want}`);
        }
      }
      for (const s of vj.visual.query?.sortDefinition?.sort ?? []) {
        const fp = fieldProblem(s.field, `${vw} sort`);
        if (fp) problems.push(fp);
        if (!['Ascending', 'Descending'].includes(s.direction)) problems.push(`${vw}: sort direction ${s.direction}`);
      }
      for (const f of vj.filterConfig?.filters ?? []) checkFilter(f, vw);
      const pick = vj.visual.objects?.general?.[0]?.properties?.filter?.filter;
      if (pick) checkFilterBody(pick, `${vw} selection`);
    }
  }
  return { problems: problems.filter((p, i) => problems.indexOf(p) === i), model, files };
}
