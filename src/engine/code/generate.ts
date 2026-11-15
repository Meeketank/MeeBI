// English (one line, or a long prompt in bullets, paragraphs or both) to code in
// the language picked, with a full written answer beside it: what was
// understood, how the code works step by step, a worked example, what to check,
// and what to do next. Fully offline: the reading and the writing are MeeBI's own.

import { everydayPhrases } from '../english';
import { domainWords } from '../vocabulary';
import type { Model } from '../model';
import { daxFromEnglish } from '../daxFromEnglish';
import { readIntent, cleanAsk, condWords, type DataIntent } from './intent';
import { readSpec, type Spec } from './spec';
import { writeData } from './writeData';
import { writeSpec, specTarget, setupSteps, specRows, chargeWord, type SpecTarget } from './writeSpec';
import { langLabel, list, num, rateLiteral, type CodeLang } from './common';
import { findRecipe, recipeContext, sampleContext, missingRoles, relatedRecipes, recipeExample, RECIPES, type Recipe, type RCtx } from './recipes';

export interface AnswerSection { heading: string; lines: string[] }

export interface Generated {
  lang: CodeLang;
  code: string;
  mode: 'data' | 'spec' | 'task' | 'none';
  /** false when the code is meant for elsewhere (reading a file) or uses stand-in names */
  runs?: boolean;
  /** the everyday task it was read as, if any */
  task?: string;
  /** a short name to save it as */
  title: string;
  /** the answer in one sentence */
  headline: string;
  sections: AnswerSection[];
  intent?: DataIntent;
  spec?: Spec;
}

const titleOf = (s: string) => s.replace(/[.?!]+$/, '').replace(/\s+/g, ' ').trim().slice(0, 60).replace(/^\w/, m => m.toUpperCase());

/** Is this prompt a set-up request (bullets of facts, rates, a system) rather than a question about the data? */
function setUpRequest(prompt: string, spec: Spec, intent: DataIntent | null): boolean {
  const long = prompt.length > 160 || /\n/.test(prompt.trim());
  const asks = /\b(configure|configuration|set ?up|setup|create|define|onboard|implement|draft|payload|parameters|guide|profile|requirement)\b/i.test(prompt);
  const strong = spec.rates.length > 0 || spec.accounts.length > 0 || spec.facts.length >= 2 || !!spec.system || !!spec.role;
  if (!strong) return false;
  if (!intent) return spec.confidence >= 0.25;
  // a question about the data that happens to mention a percentage stays a data question
  return (long && asks && spec.confidence >= 0.5) || (!!spec.role && asks);
}

/** Several asks in one prompt: one per bullet line, when each is a question about the data. */
function splitAsks(prompt: string): string[] {
  const lines = prompt.split(/\r?\n/).map(l => l.replace(/^\s*(?:[-*•▪◦●■►▸‣⁃]|\d{1,2}[.)])\s*/, '').trim()).filter(l => l.length > 2);
  return lines.length > 1 && lines.length <= 12 ? lines : [prompt];
}

/** Write code in `lang` for what the prompt asks. */
export function generateCode(model: Model | null, prompt: string, lang: CodeLang): Generated {
  // everyday phrasing said the way the readers know it ("region wise", "no. of", "% of total", AOV)
  const text = everydayPhrases(prompt.trim(), model ? domainWords(model) : new Set());
  const spec = readSpec(text);
  let intent: DataIntent | null = null;
  try { intent = model ? readIntent(model, text) : null; } catch { intent = null; }

  if (setUpRequest(text, spec, intent)) return specAnswer(model, spec, lang, text);

  // a bullet list of questions: each one answered, one after the other
  const asks = model ? splitAsks(text) : [text];
  if (asks.length > 1 && model) {
    const each = asks.map(a => { try { return { a, it: readIntent(model, a) }; } catch { return { a, it: null }; } });
    const ok = each.filter(x => x.it) as { a: string; it: DataIntent }[];
    if (ok.length >= 2) return manyAnswer(model, ok, lang, each.filter(x => !x.it).map(x => x.a));
  }
  // an everyday task (running total, duplicates, rank, pivot, date table…) in any words
  const ctx = recipeContext(model, text);
  const recipe = findRecipe(text, ctx);
  if (recipe) return recipeAnswer(recipe, ctx, lang, text);
  if (intent && model) return dataAnswer(model, intent, lang, text);
  if (spec.rates.length || spec.facts.length || spec.accounts.length) return specAnswer(model, spec, lang, text);
  return noneAnswer(model, lang, text);
}

// ── a question about the data ────────────────────────────────────────────

function daxDraftCode(model: Model, text: string, it: DataIntent): { code: string; steps: string[]; explain: string; fixes: [string, string][] } | null {
  if (it.groups.length || it.kind === 'rows' || it.limit) return null;
  let d: ReturnType<typeof daxFromEnglish> = null;
  try { d = daxFromEnglish(model, cleanAsk(text)); } catch { d = null; }
  if (!d) return null;
  const home = model.table(d.tableId)?.name ?? it.table;
  const T = /^[A-Za-z_]\w*$/.test(home) ? home : `'${home.replace(/'/g, "''")}'`;
  if (d.kind === 'measure') {
    return {
      code: `DEFINE\n  MEASURE ${T}[${d.name}] =\n    ${d.dax.replace(/\n/g, '\n    ')}\nEVALUATE\nROW("${d.name.replace(/"/g, '""')}", [${d.name}])`,
      steps: [`DEFINE MEASURE writes the measure ${d.name}: ${d.explain}.`, 'EVALUATE ROW shows its value for all the data; "Save as measure" adds it to the model so pivots and visuals can use it, and filters there slice it.'],
      explain: d.explain, fixes: d.fixes,
    };
  }
  if (d.kind === 'column') {
    return {
      code: `// New column: ${d.name}\n// Calculated column formula: ${d.dax}\nEVALUATE\nTOPN(20, ADDCOLUMNS(${T}, "${d.name.replace(/"/g, '""')}", ${d.dax}))`,
      steps: [`ADDCOLUMNS works out ${d.name} on every row: ${d.explain}.`, 'TOPN shows 20 rows to check; "Save as column" adds it to the table.'],
      explain: d.explain, fixes: d.fixes,
    };
  }
  return { code: d.dax, steps: [`The query works out ${d.explain}.`], explain: d.explain, fixes: d.fixes };
}

function ideas(it: DataIntent, lang: CodeLang): string[] {
  const out: string[] = [];
  const v = it.values[0]?.name;
  if (it.kind === 'summary' && it.groups.length && v) {
    out.push(`Add each ${it.groups[0].column}'s share of the total: "${v} and % of total by ${it.groups[0].column}".`);
    if (!it.limit) out.push(`Keep only the leaders: "top 5 ${it.groups[0].column} by ${v}".`);
    if (it.groups.some(g => g.level)) out.push(`Compare with the year before: "${v} vs last year by ${it.groups.find(g => g.level)!.column}".`);
  }
  if (it.kind === 'summary' && !it.groups.length && v) out.push(`Break it down: "${v} by <a column>" (one row per value), or by month for a trend.`);
  if (lang === 'dax' && it.kind === 'summary') out.push('Press "Save as measure" to keep the measures in the model and use them in pivots and dashboards.');
  if (lang === 'sql') out.push('SQL here runs on DuckDB inside MeeBI, so it also works on big files (Get data → Big file) and can join them to workbook tables.');
  if (lang === 'm') out.push('"Save as query" keeps this as a Power Query query that refreshes when the table changes.');
  if (lang === 'python') out.push('Remove the # before meebi.set_table to write the result to its own sheet each time it runs.');
  out.push('Press "Improve" for suggestions on this code, or switch the language tab to get the same thing in DAX, M, SQL or Python.');
  return out;
}

function dataAnswer(model: Model, it: DataIntent, lang: CodeLang, text: string): Generated {
  const draft = lang === 'dax' ? daxDraftCode(model, text, it) : null;
  const w = draft ?? writeData(lang, it);
  const understood: string[] = [draft ? `${draft.explain.replace(/^\w/, m => m.toUpperCase())}.` : it.said, `Table: ${it.table}.`];
  if (draft?.fixes.length) understood.push(`Spelling put right: ${draft.fixes.map(([a, b]) => `"${a}" → ${b}`).join(', ')}.`);
  for (const v of it.values) if (v.column && (v.fn === 'sum' || v.fn === 'avg')) understood.push(`${v.column} is ${v.fn === 'sum' ? 'totalled (amounts add up)' : 'averaged (rates and scores do not add up)'}; say "${v.fn === 'sum' ? 'average' : 'total'} ${v.column.toLowerCase()}" for the other.`);
  const checks = [...it.notes];
  if (it.filters.some(f => f.type === 'text')) checks.push('Text filters match the value exactly as it is stored; check the spelling in the data if a filter returns nothing.');
  if (it.groups.some(g => g.level)) checks.push(`Dates are grouped by ${it.groups.filter(g => g.level).map(g => g.column).join(', ')}; months are written YYYY-MM so they sort in order.`);
  if (it.values.some(v => v.fn === 'sum' || v.fn === 'avg')) checks.push('Blank cells are skipped by totals and averages in all four languages.');
  return {
    lang, code: w.code, mode: 'data', intent: it, title: titleOf(cleanAsk(text) || it.said),
    headline: `${langLabel(lang)} for: ${(draft?.explain ?? it.said).replace(/\.$/, '')}.`,
    sections: [
      { heading: 'What I understood', lines: understood },
      { heading: 'How the code works', lines: w.steps },
      ...(checks.length ? [{ heading: 'Things to check', lines: checks }] : []),
      { heading: 'Take it further', lines: ideas(it, lang) },
    ],
  };
}

function manyAnswer(model: Model, asks: { a: string; it: DataIntent }[], lang: CodeLang, missed: string[]): Generated {
  const parts = asks.map(x => ({ ...x, w: writeData(lang, x.it) }));
  let code: string;
  if (lang === 'dax') code = parts.map(p => `// ${p.it.said}\n${p.w.code}`).join('\n\n');
  else if (lang === 'sql') code = parts.map(p => `-- ${p.it.said}\n${p.w.code}`).join('\n\n');
  else if (lang === 'python') {
    code = ['import pandas as pd', ...parts.map((p, i) => {
      const body = p.w.code.split('\n').filter(l => !/^import pandas/.test(l) && !/^# meebi\.set_table/.test(l) && l.trim() !== 'result');
      return `\n# ${i + 1}. ${p.it.said}\n${body.join('\n').trim()}\n${i < parts.length - 1 ? 'print(result.to_string(index=False))\nprint()' : 'result'}`;
    })].join('\n');
  } else {
    // one M query returns one table: each ask is its own step group, the last one is returned
    code = parts.map((p, i) => `// ${i + 1}. ${p.it.said}${i < parts.length - 1 ? '  (paste into its own query to run it)' : ''}\n${p.w.code}`).join('\n\n');
  }
  const lines = parts.map((p, i) => `${i + 1}. ${p.it.said}`);
  return {
    lang, code, mode: 'data', title: titleOf(asks[0].a), intent: asks[0].it,
    headline: `${langLabel(lang)} for ${parts.length} questions, one after the other.`,
    sections: [
      { heading: 'What I understood', lines: [...lines, ...(missed.length ? [`Not read as a question about the data: ${missed.map(m => `"${m}"`).join(', ')}.`] : [])] },
      { heading: 'How the code works', lines: parts.flatMap((p, i) => [`${i + 1}. ${p.w.steps[0]}`, ...p.w.steps.slice(1)]) },
      ...(lang === 'm' ? [{ heading: 'Things to check', lines: ['A Power Query query returns one table, so only the last query here runs as written. Copy each other let … in block into a query of its own (Save as query) to run it.'] }] : []),
    ],
  };
}

// ── a set-up request ─────────────────────────────────────────────────────

function specAnswer(model: Model | null, spec: Spec, lang: CodeLang, text: string): Generated {
  const target: SpecTarget | null = specTarget(model, spec);
  const w = writeSpec(lang, spec, target);
  const rows = specRows(spec);
  const total = rows.reduce((s, r) => s + r.pct, 0);
  const { charge, after } = chargeWord(spec);
  const asked: string[] = [];
  if (spec.role) asked.push(`Role: ${spec.role}.`);
  if (spec.system) asked.push(`System: ${spec.system}.`);
  asked.push(`To set up: ${spec.subject}${spec.places.length ? ` for ${list(spec.places)}` : ''}.`);
  if (spec.deliverable) asked.push(`Asked for: ${spec.deliverable}. Here it is as ${langLabel(lang)} code plus the written steps below${spec.system ? `; the screens and transaction names in ${spec.system} itself are yours to apply` : ''}.`);

  const read: string[] = [];
  if (spec.rates.length) read.push(`Rate${spec.rates.length > 1 ? 's' : ''}: ${spec.rates.map(r => `${num(r.pct, 4)}% (${r.label})`).join(', ')}.`);
  if (spec.components.length) read.push(`Split into ${spec.components.length} parts: ${spec.components.map(c => `${c.label} ${num(c.pct, 4)}%`).join(' + ')} = ${num(total, 4)}%.`);
  for (const d of spec.dates) read.push(`${d.role === 'start' ? 'Starts' : d.role === 'end' ? 'Ends' : 'Date'}: ${d.iso} ("${d.text}").`);
  for (const a of spec.accounts) read.push(`${a.label}: ${a.code}.`);
  for (const f of spec.facts) read.push(`${f.label}: ${f.value}.`);
  read.push(`Direction: ${spec.reportOnly ? 'charged at 0% but still reported' : spec.deduct ? `comes off the amount (${charge.toLowerCase()})` : `added on top of the amount (${charge.toLowerCase()})`}.`);
  read.push(`Code used: ${spec.code}${spec.facts.some(f => f.value === spec.code) ? ' (from your request)' : ' (made from your words; change it to your naming rule)'}.`);

  const example: string[] = [];
  const r = Number(rateLiteral(total));
  const ex = (amt: number) => { const c = Math.round(amt * r * 100) / 100; return `${num(amt)} × ${num(total, 4)}% = ${num(c)} ${charge.toLowerCase()}, so ${after.toLowerCase()} = ${num(spec.deduct ? amt - c : amt + c)}`; };
  example.push(`On 1,000: ${ex(1000)}.`);
  if (rows.length > 1) example.push(`By part: ${rows.map(p => `${p.label} ${num(1000 * p.pct / 100)}`).join(', ')}.`);
  if (target) {
    example.push(`On your data (${target.table}, ${target.rows.toLocaleString()} rows): ${target.amount} adds up to ${num(target.total)}.`);
    if (target.inRange !== undefined) example.push(`Only ${num(target.inRange)} of it falls inside the validity window by ${target.date}, so the ${charge.toLowerCase()} is ${num(target.inRange * r)}${target.inRange === 0 ? ' (none of the rows are dated inside the window, which is expected for a rate that starts in the future)' : ''}.`);
    else example.push(`At ${num(total, 4)}% that is ${num(target.total * r)} of ${charge.toLowerCase()}.`);
  }

  const reqs = spec.requirements.map(q => {
    const low = q.toLowerCase();
    const covered = (/rate|%|percent/.test(low) && spec.rates.length) || (/date|valid|start|end|expir|deprecat/.test(low) && spec.dates.length) || (/account|gl|ledger|map/.test(low) && spec.accounts.length)
      || (/split|component|cgst|sgst/.test(low) && spec.components.length) || (/formula|calculat|deduct|gross|net/.test(low)) || (/json|payload/.test(low) && lang === 'python');
    return `${covered ? '✓ In the code' : '• To do in the system'}: ${q.replace(/\.$/, '')}.`;
  });

  const gaps: string[] = [];
  if (!spec.rates.length) gaps.push('No rate was given; the code uses 0%. Add "x%" to the request.');
  if (!spec.dates.some(d => d.role === 'start')) gaps.push('No start date was given; agree one so documents before it are not affected.');
  if (spec.dates.some(d => d.role === 'start') && !spec.dates.some(d => d.role === 'end')) gaps.push('No end date: the rate stays live until someone ends it.');
  if (!spec.accounts.length && spec.rates.length) gaps.push('No account was given for posting; name the ledger account the amount should go to.');
  if (spec.components.length && spec.components.every(c => c.pct === spec.components[0].pct)) gaps.push('The parts were assumed to be equal halves of the rate; change them if the split is different.');
  gaps.push('Rounding: the code rounds each line to 2 decimals; check whether the system rounds per line or per document.');
  if (spec.deduct) gaps.push(`Check the ${charge.toLowerCase()} is recorded as owed to the authority, not as income, and that the vendor master or customer record turns it on automatically.`);

  return {
    lang, code: w.code, mode: 'spec', spec, title: titleOf(spec.subject + (spec.places[0] ? ` ${spec.places[0]}` : '')),
    headline: `${spec.subject}${spec.places.length ? ` for ${list(spec.places)}` : ''}${spec.rates.length ? ` at ${num(total, 4)}%` : ''}, written as ${langLabel(lang)}${target ? ` and tried on ${target.table}` : ''}.`,
    sections: [
      { heading: 'What you asked for', lines: asked },
      { heading: 'What I read from the request', lines: read },
      { heading: 'Set-up, step by step', lines: setupSteps(spec) },
      { heading: 'How the code works', lines: w.steps },
      { heading: 'Worked example', lines: example },
      ...(reqs.length ? [{ heading: 'Your points, one by one', lines: reqs }] : []),
      { heading: 'Before it goes live', lines: gaps },
    ],
  };
  void text;
}

// ── an everyday task ─────────────────────────────────────────────────────

/** Fill roles the data does not have with plain stand-in names, so the code still shows the shape. */
function withStandIns(r: Recipe, c: RCtx): RCtx {
  const x = { ...c };
  if (!x.num) x.num = 'Amount';
  if (!x.num2) x.num2 = x.nums.find(n => n !== x.num) ?? 'Amount 2';
  if (!x.date) x.date = 'Date';
  if (!x.cat) x.cat = x.texts[0] ?? 'Category';
  if (!x.cat2) x.cat2 = x.texts.find(t => t !== x.cat) ?? 'Item';
  if (!x.texts.length) x.texts = [x.cat];
  if (r.needs.includes('num2') && x.nums.length < 2) x.nums = [x.num, x.num2];
  return x;
}

function recipeAnswer(r: Recipe, found: RCtx | null, lang: CodeLang, text: string): Generated {
  const sample = !found;
  const base = found ?? sampleContext(text);
  const missing = sample ? [] : missingRoles(r, base);
  const c = missing.length ? withStandIns(r, base) : base;
  const w = r.write(lang, c);
  const picked: string[] = [];
  if (c.num && r.needs.includes('num')) picked.push(`number: ${c.num}`);
  if (c.num2 && r.needs.includes('num2')) picked.push(`second number: ${c.num2}`);
  if (c.date && r.needs.includes('date')) picked.push(`date: ${c.date}`);
  if (c.cat && r.needs.includes('cat')) picked.push(`grouped by: ${c.cat}`);
  if (c.cat2 && r.needs.includes('cat2')) picked.push(`${r.id === 'pivot' ? 'columns from' : 'items'}: ${c.cat2}`);
  const understood = [r.said(c), sample ? 'No data is loaded, so it is written for a sample table Sales (Date, Region, Product, Sales, Profit). Load your data and write it again to use your own columns.' : `Table: ${c.table}${picked.length ? `; ${picked.join(', ')}` : ''}.`];
  if (!sample && picked.length && !c.said.length) understood.push('I picked these columns because the ask did not name any; name the columns you want ("… of profit by product") to use others.');
  const away = (c.elsewhere ?? []).filter(e => r.id !== 'join');
  if (away.length) understood.push(`${list(away.map(e => `${e.column} is in ${e.table}`))}, not in ${c.table}, so this code works on ${c.table} only. Bring it in first ("bring in ${away[0].column.toLowerCase()} from ${away[0].table}"), or in a model with a relationship use RELATED(${away[0].table}[${away[0].column}]) in DAX.`);
  if (missing.length) understood.push(`${c.table} has no ${list(missing, 'or')}, so the code uses a stand-in name; change it to a real column before running.`);
  const checks = [...(r.checks?.(c, lang) ?? [])];
  if (lang === 'sql') checks.push('SQL runs in DuckDB inside MeeBI; the table names are your workbook tables. A few functions (strftime, QUALIFY, range) are DuckDB names; the steps say what they are called elsewhere.');
  if (lang === 'python') checks.push('Python runs in the browser with pandas; meebi.table reads a workbook table, and the last line\'s value is shown as the result.');
  const more = relatedRecipes(r, c).slice(0, 3).map(x => `${x.name}: "${recipeExample(x, c)}".`);
  if (lang === 'dax') more.push('"Save as measure" or "Save as column" keeps it in the model for pivots and dashboards.');
  if (lang === 'm') more.push('"Save as query" adds it to Power Query and loads the result as a table that refreshes.');
  more.push('Switch the language tab to get the same task in DAX, Power Query, SQL or Python; "In English" explains any code line by line.');
  return {
    lang, code: w.code, mode: 'task', task: r.id, runs: r.runs !== false && !sample && !missing.length,
    title: titleOf(r.name + (c.num && r.needs.includes('num') ? ` of ${c.num}` : '')),
    headline: `${langLabel(lang)} for: ${r.said(c).replace(/\.$/, '')}.`,
    sections: [
      { heading: 'What I understood', lines: understood },
      { heading: 'How the code works', lines: w.steps },
      ...(checks.length ? [{ heading: 'Things to check', lines: checks }] : []),
      { heading: 'Take it further', lines: more },
    ],
  };
}

/** Everything the studio can write, with examples in the loaded columns. */
export function taskMenu(model: Model | null): { name: string; example: string }[] {
  const c = recipeContext(model, '') ?? sampleContext('');
  return RECIPES.filter(r => !missingRoles(r, c).length).map(r => ({ name: r.name, example: recipeExample(r, c) }));
}

// ── nothing recognised ───────────────────────────────────────────────────

function noneAnswer(model: Model | null, lang: CodeLang, text: string): Generated {
  const ctx = recipeContext(model, text);
  if (ctx) {
    // no task or question matched: profile the table, so there is still something useful to run
    const profile = RECIPES.find(r => r.id === 'profile')!;
    const w = profile.write(lang, ctx);
    const menu = taskMenu(model);
    return {
      lang, code: w.code, mode: 'task', task: 'profile', runs: true, title: titleOf(text || 'Profile'),
      headline: `I could not read "${text.slice(0, 80)}${text.length > 80 ? '…' : ''}" as a task or a question about ${ctx.table}, so here is a profile of ${ctx.table} to start from.`,
      sections: [
        { heading: 'What I can write', lines: [
          'Questions about the data: name what to work out and by what, e.g. ' + [`"total ${(ctx.num ?? 'sales').toLowerCase()} by ${(ctx.cat ?? 'region').toLowerCase()}"`, `"top 5 ${(ctx.cat ?? 'region').toLowerCase()} by ${(ctx.num ?? 'sales').toLowerCase()}"`].join(' or ') + '.',
          ...menu.slice(0, 18).map(m => `${m.name}: "${m.example}".`),
          'A set-up (a tax code, a discount, a rule): give the rate, dates, accounts and any "Label: value" lines, in bullets or paragraphs.',
        ] },
        { heading: 'How this code works', lines: w.steps },
        { heading: 'Columns', lines: [`${ctx.table}: ${ctx.cols.map(x => `${x.name} (${x.type})`).slice(0, 30).join(', ')}.`] },
      ],
    };
  }
  return noneAnswerEmpty(model, lang, text);
}

function noneAnswerEmpty(model: Model | null, lang: CodeLang, text: string): Generated {
  const t = model?.wb.tables[0];
  const ds = t && model ? model.dataset(t.id) : null;
  const num0 = ds?.headers.find((_, i) => ds.types[i] === 'number');
  const cat = ds?.headers.find((_, i) => ds.types[i] === 'text');
  const tries = t && num0 ? [`total ${num0.toLowerCase()} by ${(cat ?? ds!.headers[0]).toLowerCase()}`, `top 5 ${(cat ?? ds!.headers[0]).toLowerCase()} by ${num0.toLowerCase()}`, `rows where ${num0.toLowerCase()} over 100`] : [];
  const starter: Record<CodeLang, string> = {
    dax: t ? `EVALUATE\nTOPN(10, ${/^[A-Za-z_]\w*$/.test(t.name) ? t.name : `'${t.name}'`})` : 'EVALUATE\nROW("Answer", 42)',
    sql: t ? `SELECT *\nFROM ${/^[a-z_][a-z0-9_]*$/.test(t.name) ? t.name : `"${t.name}"`}\nLIMIT 10;` : 'SELECT 42 AS answer;',
    m: t ? `let\n    Source = Excel.CurrentWorkbook(){[Name = "${t.name}"]}[Content],\n    #"Kept First Rows" = Table.FirstN(Source, 10)\nin\n    #"Kept First Rows"` : 'let\n    Source = #table({"Answer"}, {{42}})\nin\n    Source',
    python: t ? `import pandas as pd\n\ndf = meebi.table("${t.name}")\ndf.head(10)` : 'print("Hello from Python")',
  };
  return {
    lang, code: starter[lang], mode: 'none', title: titleOf(text || 'New script'),
    headline: t ? `I could not match "${text.slice(0, 80)}" to the columns of ${t.name}, so here is a starting point.` : 'Load some data first, or describe a set-up with its rates, dates and accounts.',
    sections: [
      { heading: 'How to ask', lines: [
        'About the data: name what to work out and by what, e.g. ' + (tries.length ? tries.map(x => `"${x}"`).join(', ') : '"total sales by region"') + '.',
        'A set-up (a code, a rate, a rule): give the rate (9.25%), the dates (valid from 1 January 2027), the accounts (GL 220010) and any "Label: value" lines, in bullets or paragraphs.',
        `Columns available${t ? ` in ${t.name}` : ''}: ${ds ? ds.headers.slice(0, 20).join(', ') : 'none yet'}.`,
      ] },
    ],
  };
}

/** The same request again in another language: from the prompt when there is one. */
export const regenerate = generateCode;

/** One line for a condition, re-exported for the UI. */
export { condWords };
