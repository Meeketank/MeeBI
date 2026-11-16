// Read TMDL, the text format Power BI Desktop saves a semantic model in (a .pbip project's
// <name>.SemanticModel/definition folder), into the same shape as model.bim / DataModelSchema
// JSON (TMSL), so one reader handles all three.
//
// TMDL is indented with tabs: an object (`table Sales`, `column Amount`, `measure 'Total' = SUM(...)`)
// has its properties (`dataType: double`) one level deeper and a multi-line expression two levels
// deeper, or between ``` fences.

export interface TmdlNode {
  keyword: string;
  name: string;
  /** the text after `=`, when the object has an expression */
  expression?: string;
  props: Record<string, string | true>;
  children: TmdlNode[];
}

const indentOf = (line: string): number => {
  let n = 0, spaces = 0;
  for (const ch of line) {
    if (ch === '\t') { n++; spaces = 0; } else if (ch === ' ') { spaces++; if (spaces === 4) { n++; spaces = 0; } } else break;
  }
  return n;
};

/** `'Order Items'` → Order Items; `Sales` → Sales. Returns the name and the rest of the text. */
export function readName(s: string): { name: string; rest: string } {
  s = s.trimStart();
  if (s.startsWith("'")) {
    let i = 1, out = '';
    while (i < s.length) {
      if (s[i] === "'") { if (s[i + 1] === "'") { out += "'"; i += 2; continue; } i++; break; }
      out += s[i++];
    }
    return { name: out, rest: s.slice(i) };
  }
  if (s.startsWith('"')) {
    const end = s.indexOf('"', 1);
    return { name: s.slice(1, end < 0 ? undefined : end), rest: end < 0 ? '' : s.slice(end + 1) };
  }
  const m = /^[^\s=.]+/.exec(s);
  const name = m ? m[0] : '';
  return { name, rest: s.slice(name.length) };
}

const unquote = (v: string) => {
  v = v.trim();
  if (v.length >= 2 && v.startsWith('"') && v.endsWith('"')) return v.slice(1, -1).replace(/""/g, '"');
  return v;
};

/** Parse one TMDL file into its top-level objects. */
export function parseTmdl(text: string): TmdlNode[] {
  const lines = text.replace(/^﻿/, '').replace(/\r\n?/g, '\n').split('\n');
  let i = 0;

  /** The lines of an expression that starts after `=` on line i-1, deeper than `depth`. */
  function readExpression(first: string, depth: number): string {
    const out: string[] = [];
    if (first.trim().startsWith('```')) {
      // fenced: everything up to the closing fence
      const after = first.trim().slice(3);
      if (after.trim()) out.push(after);
      while (i < lines.length && !lines[i].trim().startsWith('```')) out.push(lines[i++]);
      i++;
      return dedent(out);
    }
    if (first.trim()) out.push(first.trim());
    // continuation lines sit at least two levels deeper (blank lines inside are kept)
    while (i < lines.length) {
      const l = lines[i];
      if (l.trim() === '') { out.push(''); i++; continue; }
      if (indentOf(l) < depth + 2) break;
      out.push(l);
      i++;
    }
    while (out.length && out[out.length - 1].trim() === '') out.pop();
    return out.length && !first.trim() ? dedent(out) : [out[0] ?? '', dedent(out.slice(1))].filter(Boolean).join('\n');
  }

  function parseLevel(depth: number, parent?: TmdlNode): TmdlNode[] {
    const nodes: TmdlNode[] = [];
    let description: string[] = [];
    while (i < lines.length) {
      const line = lines[i];
      const t = line.trim();
      if (!t) { i++; continue; }
      const d = indentOf(line);
      if (d < depth) break;
      if (d > depth) { i++; continue; } // stray deeper line: skip
      i++;
      if (t.startsWith('///')) { description.push(t.slice(3).trim()); continue; }
      if (t.startsWith('//')) continue;
      // property of the parent (`name: value`) or a flag (`isHidden`)
      const kw = /^([A-Za-z][A-Za-z0-9]*)\b/.exec(t)?.[1] ?? '';
      const propMatch = /^([A-Za-z][A-Za-z0-9]*)\s*:\s?(.*)$/.exec(t);
      if (propMatch && depth > 0) {
        if (parent) parent.props[propMatch[1]] = unquote(propMatch[2]);
        continue;
      }
      let rest = t.slice(kw.length);
      let name = '';
      if (rest.trim() && !rest.trim().startsWith('=')) { const r = readName(rest); name = r.name; rest = r.rest; }
      const node: TmdlNode = { keyword: kw, name, props: {}, children: [] };
      if (description.length) { node.props.description = description.join('\n'); description = []; }
      const eq = rest.indexOf('=');
      if (eq >= 0) node.expression = readExpression(rest.slice(eq + 1), depth);
      else if (!name && depth > 0 && /^[A-Za-z][A-Za-z0-9]*$/.test(t)) {
        // a bare flag such as isHidden, unless deeper lines follow (then it is an object: `calculationGroup`)
        const next = lines.slice(i).find(l => l.trim());
        if (!next || indentOf(next) <= depth) {
          if (parent) { parent.props[kw] = true; continue; }
        }
      }
      node.children = parseLevel(depth + 1, node);
      nodes.push(node);
    }
    return nodes;
  }
  return parseLevel(0);
}

function dedent(lines: string[]): string {
  const real = lines.filter(l => l.trim());
  if (!real.length) return '';
  const cut = Math.min(...real.map(l => /^[ \t]*/.exec(l)![0].replace(/\t/g, '    ').length));
  return lines.map(l => l.replace(/^[ \t]*/, m => ' '.repeat(Math.max(0, m.replace(/\t/g, '    ').length - cut)))).join('\n').replace(/\s+$/, '');
}

const bool = (v: string | true | undefined) => v === true || v === 'true';
const str = (v: string | true | undefined) => (typeof v === 'string' ? v : undefined);

/** `Sales.Amount` or `'Order Items'.'Order ID'` → [table, column]. */
function columnRef(ref: string): [string, string] {
  const a = readName(ref);
  const b = readName(a.rest.replace(/^\./, ''));
  return [a.name, b.name];
}

/** Every TMDL file of a semantic model, read into TMSL (the JSON of model.bim). */
export function tmdlToTmsl(files: string[]): { model: { tables: unknown[]; relationships: unknown[]; expressions: unknown[]; culture?: string } } {
  const tables: Record<string, unknown>[] = [];
  const relationships: Record<string, unknown>[] = [];
  const expressions: Record<string, unknown>[] = [];
  let culture: string | undefined;
  for (const text of files) {
    for (const n of parseTmdl(text)) {
      if (n.keyword === 'model') culture = str(n.props.culture) ?? culture;
      if (n.keyword === 'expression') expressions.push({ name: n.name, expression: n.expression ?? '' });
      if (n.keyword === 'relationship') {
        const [ft, fc] = columnRef(str(n.props.fromColumn) ?? '');
        const [tt, tc] = columnRef(str(n.props.toColumn) ?? '');
        relationships.push({
          name: n.name, fromTable: ft, fromColumn: fc, toTable: tt, toColumn: tc,
          isActive: n.props.isActive === undefined ? true : bool(n.props.isActive),
          crossFilteringBehavior: str(n.props.crossFilteringBehavior) ?? 'oneDirection',
          fromCardinality: str(n.props.fromCardinality) ?? 'many', toCardinality: str(n.props.toCardinality) ?? 'one',
        });
      }
      if (n.keyword === 'table') {
        const t: Record<string, unknown> = { name: n.name, dataCategory: str(n.props.dataCategory), isHidden: bool(n.props.isHidden) || undefined, columns: [], measures: [], partitions: [], hierarchies: [] };
        for (const c of n.children) {
          if (c.keyword === 'column') {
            (t.columns as unknown[]).push({
              name: c.name, dataType: str(c.props.dataType) ?? 'string', sourceColumn: str(c.props.sourceColumn),
              formatString: str(c.props.formatString), summarizeBy: str(c.props.summarizeBy), isHidden: bool(c.props.isHidden) || undefined,
              isKey: bool(c.props.isKey) || undefined, sortByColumn: c.props.sortByColumn ? readName(String(c.props.sortByColumn)).name : undefined,
              displayFolder: str(c.props.displayFolder), dataCategory: str(c.props.dataCategory),
              ...(c.expression !== undefined ? { type: 'calculated', expression: c.expression } : {}),
            });
          } else if (c.keyword === 'measure') {
            (t.measures as unknown[]).push({ name: c.name, expression: c.expression ?? '', formatString: str(c.props.formatString), displayFolder: str(c.props.displayFolder), description: str(c.props.description) });
          } else if (c.keyword === 'partition') {
            const src = c.children.find(x => x.keyword === 'source');
            (t.partitions as unknown[]).push({ name: c.name, mode: str(c.props.mode), source: { type: c.expression?.trim() || 'm', expression: src?.expression ?? '' } });
          } else if (c.keyword === 'hierarchy') {
            (t.hierarchies as unknown[]).push({ name: c.name, levels: c.children.filter(l => l.keyword === 'level').map(l => ({ name: l.name, column: readName(String(l.props.column ?? l.name)).name })) });
          } else if (c.keyword === 'calculationGroup') {
            t.calculationGroup = { calculationItems: c.children.filter(x => x.keyword === 'calculationItem').map(x => ({ name: x.name, expression: x.expression ?? '' })) };
          }
        }
        tables.push(t);
      }
    }
  }
  return { model: { tables, relationships, expressions, culture } };
}
