// A small writer for TMDL, the text format Power BI Desktop saves semantic
// models in (definition/*.tmdl). One tab per level. An object's properties sit
// one level below it, and a multi-line expression (DAX or M) sits two levels
// below the object that declares it, which is how Desktop writes them.

/** An object name: bare when it is a plain identifier, in single quotes otherwise. */
export function tmdlName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

/** Table.Column for relationships and level references. */
export const tmdlColumnRef = (table: string, col: string) => `${tmdlName(table)}.${tmdlName(col)}`;

/** A property value: as written, unless spaces at either end or a leading quote need double quotes. */
export function tmdlValue(v: string): string {
  return /^\s|\s$|^"|[\r\n]/.test(v) ? `"${v.replace(/"/g, '""').replace(/\r?\n/g, ' ')}"` : v;
}

export class TmdlWriter {
  private lines: string[] = [];
  private tabs = (n: number) => '\t'.repeat(n);

  /** `///` description lines go right before the object they describe. */
  description(depth: number, text: string | undefined) {
    if (!text?.trim()) return this;
    for (const line of text.trim().split(/\r?\n/)) this.lines.push(`${this.tabs(depth)}/// ${line.trim()}`);
    return this;
  }

  /** `keyword name` or `keyword name = expression`; a multi-line expression goes two levels deeper. */
  object(depth: number, head: string, expression?: string) {
    if (expression === undefined) { this.lines.push(this.tabs(depth) + head); return this; }
    const body = expression.replace(/\r\n?/g, '\n').split('\n').map(l => l.replace(/\s+$/, '')).filter(l => l.trim() !== '');
    if (body.length === 1) { this.lines.push(`${this.tabs(depth)}${head} = ${body[0].trim()}`); return this; }
    this.lines.push(`${this.tabs(depth)}${head} =`);
    const indent = Math.min(...body.map(l => /^[ \t]*/.exec(l)![0].replace(/\t/g, '    ').length));
    for (const l of body) this.lines.push(this.tabs(depth + 2) + l.replace(/^[ \t]*/, m => ' '.repeat(Math.max(0, m.replace(/\t/g, '    ').length - indent))));
    return this;
  }

  /** `name: value`, or the bare name for a flag (isHidden, isKey). */
  prop(depth: number, name: string, value?: string | number | boolean) {
    if (value === undefined || value === false) return this;
    this.lines.push(value === true ? this.tabs(depth) + name : `${this.tabs(depth)}${name}: ${tmdlValue(String(value))}`);
    return this;
  }

  annotation(depth: number, name: string, value: string) {
    this.lines.push(`${this.tabs(depth)}annotation ${tmdlName(name)} = ${value}`);
    return this;
  }

  blank() { if (this.lines.length && this.lines[this.lines.length - 1] !== '') this.lines.push(''); return this; }
  raw(line: string) { this.lines.push(line); return this; }
  toString() { return this.lines.join('\n').replace(/\n+$/, '') + '\n'; }
}
