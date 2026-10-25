// Code for a written-out set-up request (spec.ts): the thing to set up as a
// small table of data, checks that it is right, and the rule worked on the
// open data so the numbers can be seen. Written the same way in DAX, Power
// Query M, SQL and Python, with the explanation that goes with it.

import type { Model } from '../model';
import { dateToSerial } from '../values';
import type { Spec, SpecRate } from './spec';
import { daxCol, daxTableName, daxText, mField, mName, mText, pyText, rateLiteral, snake, sqlId, sqlText, num, list, type CodeLang } from './common';

/** The table and columns the rule is worked on, when the open data has an amount. */
export interface SpecTarget { table: string; amount: string; date?: string; total: number; inRange?: number; rows: number }

interface Col { name: string; kind: 'text' | 'number' | 'date'; values: (string | number | null)[] }

export interface SpecWritten { code: string; steps: string[] }

/** What the rate makes, in a word: tax, withheld amount, discount, commission… */
export function chargeWord(spec: Spec): { charge: string; after: string } {
  const s = `${spec.subject} ${spec.rates.map(r => r.label).join(' ')}`.toLowerCase();
  if (spec.deduct) {
    if (/withhold|retention|tds|retain/.test(s)) return { charge: 'Withheld', after: 'Net Payable' };
    if (/discount|rebate/.test(s)) return { charge: 'Discount', after: 'Net Amount' };
    return { charge: 'Deduction', after: 'Net Amount' };
  }
  if (/tax|vat|gst|hst|pst|duty|levy|cess/.test(s)) return { charge: 'Tax', after: 'Gross Amount' };
  if (/commission/.test(s)) return { charge: 'Commission', after: 'Amount With Commission' };
  if (/fee|charge|surcharge/.test(s)) return { charge: 'Fee', after: 'Amount With Fee' };
  if (/interest/.test(s)) return { charge: 'Interest', after: 'Amount With Interest' };
  return { charge: 'Charge', after: 'Total Amount' };
}

/** The rows of the set-up table: one per part when the rate is split, else one per rate. */
export function specRows(spec: Spec): SpecRate[] {
  if (spec.components.length) return spec.components;
  const seen = new Set<number>();
  const rows = spec.rates.filter(r => !seen.has(r.pct) && seen.add(r.pct));
  return rows.length ? rows : [{ label: spec.subject, pct: 0 }];
}

/** The columns of the set-up table, each with a value per row. */
export function specColumns(spec: Spec): Col[] {
  const rows = specRows(spec);
  const many = rows.length > 1;
  const start = spec.dates.find(d => d.role === 'start') ?? (spec.dates.length === 1 && spec.dates[0].role === 'date' ? spec.dates[0] : undefined);
  const end = spec.dates.find(d => d.role === 'end');
  const cols: Col[] = [
    { name: 'Code', kind: 'text', values: rows.map(r => (many ? `${spec.code}_${r.label.toUpperCase().replace(/[^A-Z0-9]+/g, '_')}` : spec.code)) },
    { name: 'Name', kind: 'text', values: rows.map(r => (many ? `${r.label} (${spec.subject})` : spec.subject)) },
    { name: 'Rate', kind: 'number', values: rows.map(r => Number(rateLiteral(r.pct))) },
    { name: 'Applies', kind: 'text', values: rows.map(() => (spec.reportOnly && rows.every(r => r.pct === 0) ? 'Report only (0%)' : spec.deduct ? 'Deduct from amount' : 'Add to amount')) },
  ];
  if (start) cols.push({ name: 'Valid From', kind: 'date', values: rows.map(() => start.iso) });
  if (end) cols.push({ name: 'Valid To', kind: 'date', values: rows.map(() => end.iso) });
  if (spec.accounts.length) cols.push({ name: 'Account', kind: 'text', values: rows.map((_, i) => spec.accounts[Math.min(i, spec.accounts.length - 1)].code) });
  if (spec.accounts.some(a => !/^(GL account|Account|Account key)$/.test(a.label))) cols.push({ name: 'Account Name', kind: 'text', values: rows.map((_, i) => spec.accounts[Math.min(i, spec.accounts.length - 1)].label) });
  if (spec.places.length) cols.push({ name: 'Region', kind: 'text', values: rows.map(() => spec.places[0]) });
  if (spec.system) cols.push({ name: 'System', kind: 'text', values: rows.map(() => spec.system!) });
  const taken = new Set(cols.map(c => c.name.toLowerCase()));
  for (const f of spec.facts.slice(0, 10)) {
    const name = f.label.replace(/[^A-Za-z0-9 ]+/g, ' ').replace(/\s+/g, ' ').trim().replace(/\b\w/g, m => m.toUpperCase());
    if (!name || taken.has(name.toLowerCase())) continue;
    taken.add(name.toLowerCase());
    cols.push({ name, kind: 'text', values: rows.map(() => f.value) });
  }
  return cols;
}

/** The amount column (and date column) of the open data to try the rule on. */
export function specTarget(model: Model | null, spec: Spec): SpecTarget | null {
  if (!model) return null;
  const words = /\b(amount|sales|revenue|gross|net|total|price|value|invoice|payment|turnover|cost|spend|subtotal)\b/i;
  let best: { score: number; t: SpecTarget } | null = null;
  for (const t of model.wb.tables) {
    const ds = model.dataset(t.id);
    if (!ds || !ds.rowCount) continue;
    ds.headers.forEach((h, i) => {
      if (ds.types[i] !== 'number' || !words.test(h.replace(/_/g, ' ')) || /%|rate|pct|percent|discount|qty|quantity|units|id$/i.test(h)) return;
      const score = (/sales|revenue|amount|gross|invoice|payment/i.test(h) ? 3 : 1) + (ds.types.includes('date') ? 1 : 0);
      if (best && best.score >= score) return;
      const di = ds.types.indexOf('date');
      let total = 0, inRange = 0;
      const start = spec.dates.find(d => d.role === 'start'), end = spec.dates.find(d => d.role === 'end');
      const lo = start ? dateToSerial(+start.iso.slice(0, 4), +start.iso.slice(5, 7), +start.iso.slice(8, 10)) : -Infinity;
      const hi = end ? dateToSerial(+end.iso.slice(0, 4), +end.iso.slice(5, 7), +end.iso.slice(8, 10)) : Infinity;
      for (let r = 0; r < ds.rowCount; r++) {
        const v = ds.cols[i][r];
        if (typeof v !== 'number') continue;
        total += v;
        const d = di >= 0 ? ds.cols[di][r] : null;
        if (typeof d === 'number' && d >= lo && d <= hi + 0.99999) inRange += v;
      }
      best = { score, t: { table: t.name, amount: h, date: di >= 0 ? ds.headers[di] : undefined, total, inRange: di >= 0 && (start || end) ? inRange : undefined, rows: ds.rowCount } };
    });
  }
  return best ? (best as { t: SpecTarget }).t : null;
}

const ymd = (iso: string) => iso.split('-').map(Number) as [number, number, number];

// ── DAX ───────────────────────────────────────────────────────────────────

function daxSpec(spec: Spec, cols: Col[], target: SpecTarget | null): SpecWritten {
  const { charge, after } = chargeWord(spec);
  const steps: string[] = [];
  const typeOf = (c: Col) => (c.kind === 'number' ? 'DOUBLE' : c.kind === 'date' ? 'DATETIME' : 'STRING');
  const lit = (v: string | number | null) => (v === null ? 'BLANK()' : typeof v === 'number' ? String(v) : daxText(v));
  const nRows = cols[0].values.length;
  const rows = Array.from({ length: nRows }, (_, i) => `    {${cols.map(c => lit(c.values[i])).join(', ')}}`);
  const L: string[] = [`// ${spec.subject}${spec.system ? ` (${spec.system})` : ''}: the set-up as a table, then the rule worked on ${target ? target.table : 'an example amount'}`];
  const total = specRows(spec).reduce((s, r) => s + r.pct, 0);
  const start = spec.dates.find(d => d.role === 'start'), end = spec.dates.find(d => d.role === 'end');
  const rateExpr = (pctLit: string) => {
    if (!target?.date || (!start && !end)) return pctLit;
    const c = daxCol(target.table, target.date);
    const conds = [start && `${c} >= DATE(${ymd(start.iso).join(', ')})`, end && `${c} <= DATE(${ymd(end.iso).join(', ')})`].filter(Boolean);
    return `IF(${conds.join(' && ')}, ${pctLit}, 0)`;
  };
  if (target) {
    const T = daxTableName(target.table), A = daxCol(target.table, target.amount);
    const r = rateExpr(rateLiteral(total));
    L.push('DEFINE');
    L.push(`  MEASURE ${T}[${spec.code} Rate] = ${rateLiteral(total)}`);
    L.push(`  MEASURE ${T}[${charge} Amount] = SUMX(${T}, ${A} * ${r})`);
    L.push(`  MEASURE ${T}[${after}] = SUM(${A}) ${spec.deduct ? '-' : '+'} [${charge} Amount]`);
    steps.push(`DEFINE MEASURE writes three measures you can save to the model: the rate (${num(total, 4)}%), the ${charge.toLowerCase()} on every row of ${target.table} (SUMX goes row by row: ${target.amount} × rate${start || end ? ', and only for dates inside the validity window, so older and later rows get 0' : ''}), and the ${after.toLowerCase()} (${target.amount} ${spec.deduct ? 'minus' : 'plus'} the ${charge.toLowerCase()}).`);
  }
  L.push('EVALUATE', 'DATATABLE(', cols.map(c => `  ${daxText(c.name)}, ${typeOf(c)}`).join(',\n') + ',', '  {', rows.join(',\n'), '  }', ')');
  steps.push(`The first EVALUATE returns the set-up itself with DATATABLE: ${nRows === 1 ? 'one row' : `${nRows} rows, one per part (${specRows(spec).map(r => `${r.label} ${num(r.pct, 4)}%`).join(', ')})`}, and ${cols.length} columns (${cols.map(c => c.name).join(', ')}). Rates are stored as decimals (${num(total, 4)}% is ${rateLiteral(total)}).`);
  if (target) {
    const T = daxTableName(target.table), A = daxCol(target.table, target.amount);
    const parts = specRows(spec);
    const sel = [target.date ? `    ${daxText(target.date)}, ${daxCol(target.table, target.date)}` : '', `    ${daxText(target.amount)}, ${A}`, `    "Rate", ${rateExpr(rateLiteral(total))}`];
    if (parts.length > 1) for (const p of parts) sel.push(`    ${daxText(p.label)}, ROUND(${A} * ${rateExpr(rateLiteral(p.pct))}, 2)`);
    sel.push(`    ${daxText(charge)}, ROUND(${A} * ${rateExpr(rateLiteral(total))}, 2)`, `    ${daxText(after)}, ROUND(${A} * (1 ${spec.deduct ? '-' : '+'} ${rateExpr(rateLiteral(total))}), 2)`);
    L.push('', `// The rule on the first 20 rows of ${target.table}`, 'EVALUATE', 'TOPN(', '  20,', `  SELECTCOLUMNS(${T},`, sel.filter(Boolean).join(',\n'), '  )', ')');
    steps.push(`The second EVALUATE shows the rule on 20 rows of ${target.table}: the rate that applies${start || end ? ' on each row\'s date' : ''}, ${parts.length > 1 ? `each part (${parts.map(p => p.label).join(', ')}), ` : ''}the ${charge.toLowerCase()} and the ${after.toLowerCase()}, rounded to 2 decimals.`);
    L.push('', '// Totals', 'EVALUATE', `ROW("${target.amount}", SUM(${A}), "${charge}", [${charge} Amount], "${after}", [${after}])`);
    steps.push(`The last EVALUATE adds it all up with the measures, so you can check the totals against the system.`);
  } else {
    const r = rateLiteral(total);
    L.push('', '// Worked example on 1,000', 'EVALUATE', `ROW("Amount", 1000, "Rate", ${r}, "${charge}", 1000 * ${r}, "${after}", 1000 * (1 ${spec.deduct ? '-' : '+'} ${r}))`);
    steps.push(`The second EVALUATE works the rule on an amount of 1,000 so the arithmetic can be checked (load a table with an amount column to see it on real rows).`);
  }
  return { code: L.join('\n'), steps };
}

// ── SQL ───────────────────────────────────────────────────────────────────

function sqlSpec(spec: Spec, cols: Col[], target: SpecTarget | null): SpecWritten {
  const { charge, after } = chargeWord(spec);
  const steps: string[] = [];
  const t = snake(spec.code) || 'setup';
  const typ = (c: Col) => (c.kind === 'number' ? 'DECIMAL(9, 6)' : c.kind === 'date' ? 'DATE' : 'VARCHAR');
  const lit = (c: Col, v: string | number | null) => (v === null ? 'NULL' : c.kind === 'number' ? String(v) : c.kind === 'date' ? `DATE ${sqlText(String(v))}` : sqlText(String(v)));
  const n = cols[0].values.length;
  const L: string[] = [`-- ${spec.subject}${spec.system ? ` (${spec.system})` : ''}: the set-up as a table`];
  L.push(`CREATE OR REPLACE TABLE ${t} (`, cols.map(c => `  ${snake(c.name)} ${typ(c)}${c.name === 'Code' ? ' PRIMARY KEY' : c.name === 'Rate' ? ' NOT NULL CHECK (rate >= 0 AND rate <= 1)' : ''}`).join(',\n'), ');', '');
  steps.push(`CREATE TABLE ${t} makes the set-up table with ${cols.length} columns; the rate must be between 0 and 1 (CHECK), and each code can only be there once (PRIMARY KEY).`);
  L.push(`INSERT INTO ${t} VALUES`, Array.from({ length: n }, (_, i) => `  (${cols.map(c => lit(c, c.values[i])).join(', ')})`).join(',\n') + ';', '');
  steps.push(`INSERT adds ${n === 1 ? 'the row' : `the ${n} rows`} read from your request.`);
  const hasFrom = cols.some(c => c.name === 'Valid From'), hasTo = cols.some(c => c.name === 'Valid To');
  L.push(`-- The set-up${hasFrom || hasTo ? ', and whether it is live today' : ''}`, `SELECT *${hasFrom || hasTo ? `,\n  ${[hasFrom && 'valid_from <= CURRENT_DATE', hasTo && 'valid_to >= CURRENT_DATE'].filter(Boolean).join(' AND ')} AS live_today` : ''}\nFROM ${t};`, '');
  steps.push(`The first SELECT shows the set-up${hasFrom || hasTo ? ' and a live_today flag worked out from the validity dates' : ''}.`);
  if (target) {
    const A = sqlId(target.amount), D = target.date ? sqlId(target.date) : null;
    const when = D && (hasFrom || hasTo) ? ` WHERE ${[hasFrom && `CAST(s.${D} AS DATE) >= c.valid_from`, hasTo && `CAST(s.${D} AS DATE) <= c.valid_to`].filter(Boolean).join(' AND ')}` : '';
    L.push(`-- The rule on ${target.table}: the rate that applies to each row, then the ${charge.toLowerCase()}`,
      'WITH rated AS (',
      `  SELECT s.*, COALESCE((SELECT SUM(c.rate) FROM ${t} c${when}), 0) AS applied_rate`,
      `  FROM ${sqlId(target.table)} s`,
      ')',
      `SELECT${D ? `\n  ${D},` : ''}\n  ${A},\n  applied_rate,\n  ROUND(${A} * applied_rate, 2) AS ${sqlId(snake(charge))},\n  ROUND(${A} * (1 ${spec.deduct ? '-' : '+'} applied_rate), 2) AS ${sqlId(snake(after))}`,
      'FROM rated',
      'LIMIT 20;', '',
      '-- Totals',
      'WITH rated AS (',
      `  SELECT s.*, COALESCE((SELECT SUM(c.rate) FROM ${t} c${when}), 0) AS applied_rate`,
      `  FROM ${sqlId(target.table)} s`,
      ')',
      `SELECT\n  ROUND(SUM(${A}), 2) AS ${sqlId(snake(target.amount))},\n  ROUND(SUM(${A} * applied_rate), 2) AS ${sqlId(snake(charge))},\n  ROUND(SUM(${A} * (1 ${spec.deduct ? '-' : '+'} applied_rate)), 2) AS ${sqlId(snake(after))}`,
      'FROM rated;');
    steps.push(`The WITH … rated step looks up, for every row of ${target.table}, the total rate in ${t}${when ? ` that is live on the row's ${target.date}` : ''} (0 when none is), so the rule is read from the set-up table, not typed into the query.`);
    steps.push(`The last two SELECTs show 20 rows with the ${charge.toLowerCase()} and the ${after.toLowerCase()}, then the totals.`);
  } else {
    L.push('-- Worked example on 1,000', `SELECT 1000 AS amount, SUM(rate) AS rate, ROUND(1000 * SUM(rate), 2) AS ${sqlId(snake(charge))}, ROUND(1000 * (1 ${spec.deduct ? '-' : '+'} SUM(rate)), 2) AS ${sqlId(snake(after))}\nFROM ${t};`);
    steps.push('The last SELECT works the rule on 1,000 using the rates in the table.');
  }
  return { code: L.join('\n'), steps };
}

// ── Power Query M ─────────────────────────────────────────────────────────

function mSpec(spec: Spec, cols: Col[], target: SpecTarget | null): SpecWritten {
  const { charge, after } = chargeWord(spec);
  const steps: string[] = [];
  const typ = (c: Col) => (c.kind === 'number' ? 'number' : c.kind === 'date' ? 'date' : 'text');
  const lit = (c: Col, v: string | number | null) => (v === null ? 'null' : c.kind === 'number' ? String(v) : c.kind === 'date' ? `#date(${ymd(String(v)).join(', ')})` : mText(String(v)));
  const n = cols[0].values.length;
  const lines: [string, string][] = [];
  lines.push(['Setup', `#table(\n        type table [${cols.map(c => `${mField(c.name)} = ${typ(c)}`).join(', ')}],\n        {\n${Array.from({ length: n }, (_, i) => `            {${cols.map(c => lit(c, c.values[i])).join(', ')}}`).join(',\n')}\n        }\n    )`]);
  steps.push(`Setup builds the set-up table with #table: typed columns (${cols.map(c => `${c.name} as ${typ(c)}`).join(', ')}) and ${n === 1 ? 'one row' : `${n} rows`}.`);
  lines.push(['Checked', `if List.AllTrue(List.Transform(Setup[Rate], each _ >= 0 and _ <= 1)) then Setup else error "Every rate must be between 0 and 1"`]);
  steps.push('Checked stops the query with a clear error if a rate is not between 0 and 1 (a typed 9.25 instead of 0.0925, say).');
  const hasFrom = cols.some(c => c.name === 'Valid From'), hasTo = cols.some(c => c.name === 'Valid To');
  if (target) {
    const A = `[${mField(target.amount)}]`;
    lines.push(['Source', `Excel.CurrentWorkbook(){[Name = ${mText(target.table)}]}[Content]`]);
    steps.push(`Source reads ${target.table} from this workbook.`);
    const live = target.date && (hasFrom || hasTo)
      ? `List.Sum(Table.SelectRows(Checked, (c) => ${[hasFrom && `Date.From(row[${mField(target.date)}]) >= c[Valid From]`, hasTo && `Date.From(row[${mField(target.date)}]) <= c[Valid To]`].filter(Boolean).join(' and ')})[Rate])`
      : 'List.Sum(Checked[Rate])';
    lines.push(['Added Rate', `Table.AddColumn(Source, "Rate", (row) => ${live.includes('row[') ? `let r = ${live} in if r = null then 0 else r` : live}, type number)`]);
    steps.push(`Added Rate looks up the rate for every row${live.includes('row[') ? ` from the set-up rows that are live on its ${target.date} (0 when none is)` : ''}.`);
    lines.push([`Added ${charge}`, `Table.AddColumn(${mName('Added Rate')}, ${mText(charge)}, each Number.Round(${A} * [Rate], 2), type number)`]);
    lines.push([`Added ${after}`, `Table.AddColumn(${mName(`Added ${charge}`)}, ${mText(after)}, each Number.Round(${A} ${spec.deduct ? '-' : '+'} [${mField(charge)}], 2), type number)`]);
    steps.push(`Added ${charge} and Added ${after} work out ${target.amount} × rate and ${target.amount} ${spec.deduct ? 'minus' : 'plus'} it, rounded to 2 decimals.`);
  }
  const code = `let\n${lines.map(([nm, e]) => `    ${mName(nm)} = ${e}`).join(',\n')}\nin\n    ${mName(lines[lines.length - 1][0])}`;
  if (!target) steps.push('The query returns the checked set-up table; load a table with an amount column to have it worked on real rows.');
  return { code, steps };
}

// ── Python ────────────────────────────────────────────────────────────────

function pySpec(spec: Spec, cols: Col[], target: SpecTarget | null): SpecWritten {
  const { charge, after } = chargeWord(spec);
  const steps: string[] = [];
  const n = cols[0].values.length;
  const lit = (c: Col, v: string | number | null) => (v === null ? 'None' : c.kind === 'number' ? String(v) : pyText(String(v)));
  const L: string[] = ['import pandas as pd'];
  if (spec.wantsJson) L.push('import json');
  L.push('', `# ${spec.subject}${spec.system ? ` (${spec.system})` : ''}: the set-up as a table`, 'setup = pd.DataFrame([');
  for (let i = 0; i < n; i++) L.push(`    {${cols.map(c => `${pyText(snake(c.name))}: ${lit(c, c.values[i])}`).join(', ')}},`);
  L.push('])');
  const dates = cols.filter(c => c.kind === 'date');
  for (const d of dates) L.push(`setup[${pyText(snake(d.name))}] = pd.to_datetime(setup[${pyText(snake(d.name))}])`);
  steps.push(`setup holds the set-up as a DataFrame: ${n === 1 ? 'one row' : `${n} rows`}, columns ${cols.map(c => snake(c.name)).join(', ')}; dates are turned into real dates.`);
  L.push('', '# Checks before it goes live', 'assert setup["rate"].between(0, 1).all(), "Every rate must be between 0 and 1 (9.25% is 0.0925)"', 'assert setup["code"].is_unique, "Each code can only be set up once"');
  if (dates.length === 2) L.push('assert (setup["valid_from"] <= setup["valid_to"]).all(), "Valid from must be on or before valid to"');
  steps.push('The asserts stop the script with a clear message if a rate is out of range, a code is repeated' + (dates.length === 2 ? ', or the dates are the wrong way round.' : '.'));
  const hasFrom = cols.some(c => c.name === 'Valid From'), hasTo = cols.some(c => c.name === 'Valid To');
  L.push('', '', 'def rate_on(day=None):', '    """The total rate live on a day (all parts added up). 0 when none is live."""', '    live = setup');
  if (hasFrom || hasTo) L.push('    if day is not None:', '        day = pd.Timestamp(day)', `        live = setup[${[hasFrom && '(setup["valid_from"] <= day)', hasTo && '(setup["valid_to"] >= day)'].filter(Boolean).join(' & ')}]`);
  L.push('    return float(live["rate"].sum())', '', '', `def apply(amount, day=None):`, `    """The ${charge.toLowerCase()} on an amount, and the ${after.toLowerCase()}."""`, '    rate = rate_on(day)', `    value = round(amount * rate, 2)`, `    return {"amount": amount, "rate": rate, ${pyText(snake(charge))}: value, ${pyText(snake(after))}: round(amount ${spec.deduct ? '-' : '+'} value, 2)}`, '');
  steps.push(`rate_on(day) adds up the rates live on a day${hasFrom || hasTo ? ' (outside the validity window it is 0, so old documents are not touched)' : ''}; apply(amount, day) works out the ${charge.toLowerCase()} and the ${after.toLowerCase()}.`);
  const ex = spec.dates.find(d => d.role === 'start')?.iso;
  L.push('', `print(apply(1000${ex ? `, ${pyText(ex)}` : ''}))`);
  if (spec.wantsJson) {
    const parts = specRows(spec);
    const facts = Object.fromEntries(spec.facts.map(f => [f.label, f.value]));
    const payload = {
      Name: spec.subject, Code: spec.code, RatePercent: Number(parts.reduce((s, r) => s + r.pct, 0).toPrecision(10)), Applies: spec.deduct ? 'Deduct' : 'Add',
      ...(parts.length > 1 ? { Components: parts.map(p => ({ Name: p.label, RatePercent: p.pct })) } : {}),
      ...(spec.dates.find(d => d.role === 'start') ? { EffectiveFrom: spec.dates.find(d => d.role === 'start')!.iso } : {}),
      ...(spec.dates.find(d => d.role === 'end') ? { EffectiveTo: spec.dates.find(d => d.role === 'end')!.iso } : {}),
      ...(spec.accounts.length ? { Accounts: spec.accounts.map(a => ({ Name: a.label, Ref: a.code })) } : {}),
      ...(Object.keys(facts).length ? { Details: facts } : {}),
    };
    L.push('', `# The request as a JSON payload (rename the keys to the ones your ${spec.system ?? 'system'}'s API expects)`, `payload = ${JSON.stringify(payload, null, 4).replace(/\n/g, '\n').replace(/: true/g, ': True').replace(/: false/g, ': False').replace(/: null/g, ': None')}`, 'print(json.dumps(payload, indent=2))');
    steps.push(`payload is the same set-up as JSON, printed with json.dumps, ready to send to an API once the keys match the ones it expects.`);
  }
  if (target) {
    L.push('', `# The rule on ${target.table}`, `df = meebi.table(${pyText(target.table)})`);
    if (target.date && (hasFrom || hasTo)) {
      L.push('df["Rate"] = 0.0', 'for _, part in setup.iterrows():', `    live = ${[hasFrom && `(df[${pyText(target.date)}] >= part["valid_from"])`, hasTo && `(df[${pyText(target.date)}] <= part["valid_to"])`].filter(Boolean).join(' & ')}`, '    df.loc[live, "Rate"] += part["rate"]');
    } else L.push('df["Rate"] = rate_on()');
    L.push(`df[${pyText(charge)}] = (df[${pyText(target.amount)}] * df["Rate"]).round(2)`, `df[${pyText(after)}] = (df[${pyText(target.amount)}] ${spec.deduct ? '-' : '+'} df[${pyText(charge)}]).round(2)`,
      `print("Totals:", df[[${pyText(target.amount)}, ${pyText(charge)}, ${pyText(after)}]].sum().round(2).to_dict())`, '', `result = df[[${[target.date, target.amount, 'Rate', charge, after].filter(Boolean).map(x => pyText(x!)).join(', ')}]].head(20)`, 'result');
    steps.push(`On ${target.table}: every row gets the rate live on its date (each set-up row is applied to all matching rows at once), then the ${charge.toLowerCase()} and ${after.toLowerCase()}; the totals are printed and the first 20 rows shown.`);
  } else L.push('', 'setup');
  return { code: L.join('\n'), steps };
}

export function writeSpec(lang: CodeLang, spec: Spec, target: SpecTarget | null): SpecWritten {
  const cols = specColumns(spec);
  return lang === 'dax' ? daxSpec(spec, cols, target) : lang === 'sql' ? sqlSpec(spec, cols, target) : lang === 'm' ? mSpec(spec, cols, target) : pySpec(spec, cols, target);
}

/** The set-up walked through in words: what to set, in order, from what the request gave. */
export function setupSteps(spec: Spec): string[] {
  const out: string[] = [];
  const rows = specRows(spec);
  const total = rows.reduce((s, r) => s + r.pct, 0);
  const start = spec.dates.find(d => d.role === 'start'), end = spec.dates.find(d => d.role === 'end');
  out.push(`Create the record ${spec.code} for ${spec.subject}${spec.places.length ? ` (${list(spec.places)})` : ''}${spec.system ? ` in ${spec.system}` : ''}.`);
  if (rows.length > 1) out.push(`Set it up in ${rows.length} parts: ${rows.map(r => `${r.label} at ${num(r.pct, 4)}%`).join(', ')}, which add up to ${num(total, 4)}%. Each part needs its own line so it can post and report on its own.`);
  else if (spec.rates.length) out.push(`Set the rate to ${num(total, 4)}% (stored as ${rateLiteral(total)} wherever a system wants a decimal).`);
  if (spec.reportOnly) out.push('Keep the amount charged at 0% but keep the line on the return: the base is still reported, only the amount due is 0. Make sure it is not picked for local purchases by giving it a name and description that say so.');
  else if (spec.deduct) out.push(`Make it come off the amount, not go on top: ${chargeWord(spec).charge.toLowerCase()} = amount × ${num(total, 4)}%, and the amount paid = amount − ${chargeWord(spec).charge.toLowerCase()}.`);
  else if (spec.rates.length) out.push(`Make it go on top of the amount: ${chargeWord(spec).charge.toLowerCase()} = amount × ${num(total, 4)}%, and the total = amount + ${chargeWord(spec).charge.toLowerCase()}.`);
  if (start || end) out.push(`Give it a validity window${start ? ` from ${start.iso}` : ''}${end ? ` to ${end.iso}` : ''}. Use the document date to decide which rate applies, so documents dated before it starts or after it ends keep their own code and history is not changed.`);
  for (const a of spec.accounts) out.push(`Post it to ${a.label.toLowerCase() === 'account' ? 'account' : a.label} ${a.code}.`);
  for (const f of spec.facts) out.push(`Set ${f.label} to ${f.value}.`);
  out.push(`Test it: post ${start || end ? 'one document inside the validity window and one outside it' : 'a test document'}${spec.accounts.length ? ', check the account it hits' : ''}, and compare the amounts with the worked example below.`);
  return out;
}
