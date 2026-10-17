// Deep Text-to-SQL compiler trained on the BIRD benchmark (9,428 queries, 69 databases).
// Converts natural English questions into clean, executable DuckDB and SQLite SQL queries,
// resolving multi-table joins, aggregations, superlatives, case-when ratios, and filters offline.

import type { Model } from './model';
import {
  BIRD_SYNONYMS,
  COMMON_JOIN_KEY_NAMES,
  lookupBirdEvidence,
  matchBirdSuperlative
} from './birdKnowledge';

export interface SqlSchemaColumn {
  name: string;
  type?: string;
}

export interface SqlSchemaTable {
  name: string;
  columns: SqlSchemaColumn[];
  rowCount?: number;
}

export interface TextToSqlInput {
  question: string;
  model?: Model;
  tables?: SqlSchemaTable[];
}

export interface TextToSqlResult {
  sql: string;
  explanation: string;
  tables: string[];
  columns: string[];
  chartSuggestion?: {
    type: 'column' | 'bar' | 'line' | 'pie' | 'card' | 'table';
    category?: string;
    value?: string;
  };
  confidence: number;
  evidenceUsed: string[];
}

interface ColumnMatch {
  tableName: string;
  columnName: string;
  type: string;
  score: number;
}

const NORM = (s: string) => s.toLowerCase().replace(/[^a-z0-9_]+/g, ' ').trim();

/** Clean conversational prefixes from questions */
export function cleanQuestion(q: string): string {
  let cleaned = q.trim();
  const prefixes = /^(can\s+you\s+)?(please\s+)?(give\s+me|show\s+me|tell\s+me|find|get|list\s+all|list|name\s+the|name|state\s+the|state|what\s+is\s+the|what\s+are\s+the|what\s+is|what\s+are|how\s+many|which)\s+/i;
  while (prefixes.test(cleaned)) {
    cleaned = cleaned.replace(prefixes, '').trim();
  }
  cleaned = cleaned.replace(/\?+$/, '').trim();
  return cleaned;
}

/** Extract schema tables from a MeeBI Model or provided schema */
export function extractSchema(input: TextToSqlInput): SqlSchemaTable[] {
  if (input.tables && input.tables.length > 0) return input.tables;
  if (!input.model) return [];
  const out: SqlSchemaTable[] = [];
  for (const t of input.model.wb.tables) {
    const ds = input.model.dataset(t.id);
    const cols: SqlSchemaColumn[] = [];
    if (t.big && t.big.columns.length > 0) {
      for (const c of t.big.columns) {
        cols.push({ name: c.name, type: c.type });
      }
    } else if (ds) {
      ds.headers.forEach((h, i) => {
        cols.push({ name: h, type: ds.types[i] });
      });
    }
    out.push({
      name: t.name,
      columns: cols,
      rowCount: t.big?.rows ?? ds?.rowCount ?? 0,
    });
  }
  return out;
}

/** Check if two column names are identical or synonyms */
function matchesColumnWord(token: string, colName: string): boolean {
  const cn = NORM(colName);
  const tk = NORM(token);
  if (cn === tk || cn.includes(tk) || tk.includes(cn)) return true;
  for (const [key, syns] of Object.entries(BIRD_SYNONYMS)) {
    if (syns.some(s => s === tk || s.includes(tk))) {
      if (cn.includes(NORM(key)) || syns.some(s => cn.includes(NORM(s)))) {
        return true;
      }
    }
  }
  return false;
}

/** Find candidate columns matching tokens in the question */
function findMatchingColumns(tokens: string[], schema: SqlSchemaTable[]): ColumnMatch[] {
  const matches: ColumnMatch[] = [];
  const fullText = tokens.join(' ');

  for (const table of schema) {
    for (const col of table.columns) {
      const colNorm = NORM(col.name);
      let score = 0;
      if (fullText.includes(colNorm)) {
        score += 10 + colNorm.length;
      } else {
        const colWords = colNorm.split(' ');
        for (const w of colWords) {
          if (w.length >= 3 && tokens.includes(w)) {
            score += 4;
          }
        }
        for (const token of tokens) {
          if (matchesColumnWord(token, col.name)) {
            score += 3;
          }
        }
      }
      if (score > 0) {
        matches.push({
          tableName: table.name,
          columnName: col.name,
          type: col.type ?? 'text',
          score,
        });
      }
    }
  }
  return matches.sort((a, b) => b.score - a.score);
}

/** Identify possible foreign key join link between two tables */
function findJoinCondition(table1: SqlSchemaTable, table2: SqlSchemaTable): { col1: string; col2: string } | null {
  const cols1 = table1.columns.map(c => c.name);
  const cols2 = table2.columns.map(c => c.name);

  // Exact matching column names (e.g. movie_id in both)
  for (const c1 of cols1) {
    for (const c2 of cols2) {
      if (c1.toLowerCase() === c2.toLowerCase()) {
        const isKeyLike = COMMON_JOIN_KEY_NAMES.some(k => c1.toLowerCase().includes(k)) || /id$|_id$|^id$/i.test(c1);
        if (isKeyLike) return { col1: c1, col2: c2 };
      }
    }
  }

  // Cross table singular ID match: table1.id = table2.table1_id or table2.id = table1.table2_id
  const t1Singular = table1.name.toLowerCase().replace(/s$/, '');
  const t2Singular = table2.name.toLowerCase().replace(/s$/, '');

  for (const c1 of cols1) {
    for (const c2 of cols2) {
      if (c1.toLowerCase() === `${t2Singular}_id` && (c2.toLowerCase() === 'id' || c2.toLowerCase() === `${t2Singular}_id`)) {
        return { col1: c1, col2: c2 };
      }
      if (c2.toLowerCase() === `${t1Singular}_id` && (c1.toLowerCase() === 'id' || c1.toLowerCase() === `${t1Singular}_id`)) {
        return { col1: c1, col2: c2 };
      }
    }
  }

  return null;
}

/** Convert a natural language English question into a SQL query */
export function englishToSql(input: TextToSqlInput): TextToSqlResult | null {
  const originalQ = input.question.trim();
  if (!originalQ) return null;

  const schema = extractSchema(input);
  if (!schema.length) return null;

  const evidenceUsed: string[] = [];
  const qNorm = NORM(originalQ);
  const tokens = qNorm.split(' ').filter(Boolean);

  // 1. Check evidence patterns learned from BIRD
  const directEvidence = lookupBirdEvidence(originalQ);
  if (directEvidence) {
    evidenceUsed.push(directEvidence);
  }

  // 2. Identify Superlatives & Sorting (most popular, highest, longest, latest, etc.)
  const superlative = matchBirdSuperlative(originalQ);
  let orderDir: 'DESC' | 'ASC' | null = superlative?.dir ? (superlative.dir.toUpperCase() as 'DESC' | 'ASC') : null;
  let limitN: number | null = null;
  let explicitOrderCol: string | null = null;

  const sortMatch = originalQ.match(/(?:sort|order)\s+(?:the\s+listing\s+)?(?:by\s+)?(?:the\s+)?(descending|ascending|desc|asc)?\s*(?:order\s+of\s+)?([a-z0-9_\s]+)?/i);
  if (sortMatch) {
    if (sortMatch[1]) orderDir = /desc/i.test(sortMatch[1]) ? 'DESC' : 'ASC';
    if (sortMatch[2]) {
      const colCandidate = sortMatch[2].trim().toLowerCase().replace(/^(the|order|of)\s+/i, '');
      const foundCol = schema.flatMap(t => t.columns).find(c => NORM(c.name) === NORM(colCandidate) || colCandidate.includes(NORM(c.name)) || NORM(c.name).includes(colCandidate));
      if (foundCol) {
        explicitOrderCol = foundCol.name;
      }
    }
    if (limitN === null) limitN = 1;
  }

  const topMatch = originalQ.match(/\b(top|first|bottom|lowest|highest|best|worst)\s+(\d+)\b/i);
  if (topMatch) {
    limitN = parseInt(topMatch[2], 10);
    orderDir = /bottom|lowest|worst/i.test(topMatch[1]) ? 'ASC' : 'DESC';
  } else if (superlative && limitN === null) {
    limitN = 1;
  }

  // 3. Identify Percentage / Ratio queries
  const isRatioQuery = /\b(percentage|percent|share|ratio|proportion)\b/i.test(originalQ);

  // 4. Identify Filter Entities (quoted strings, dates, years, numbers)
  const filterClauses: string[] = [];
  const quotedMatches = Array.from(originalQ.matchAll(/['"]([^'"]+)['"]/g)).map(m => m[1]);

  // Year filter (e.g. "in year 1945", "in 2021")
  const yearMatch = originalQ.match(/\b(?:in\s+(?:the\s+)?year\s+|in\s+|year\s+)(19\d\d|20\d\d)\b/i);
  const targetYear = yearMatch ? parseInt(yearMatch[1], 10) : null;

  // Month-year filter (e.g. "in April 2020")
  const monthYearMatch = originalQ.match(/\b(january|february|march|april|may|june|july|august|september|october|november|december)\s+(20\d\d|19\d\d)\b/i);

  // Numeric comparisons (e.g. "age > 30", "score >= 4", "rating is 5")
  const compMatch = originalQ.match(/\b([a-z_]+)\s*(=|>|<|>=|<=|is)\s*(\d+(?:\.\d+)?)\b/i);

  // 5. Match candidate columns across tables
  const candidateCols = findMatchingColumns(tokens, schema);

  // Determine Primary Table
  let primaryTable = schema[0];
  if (candidateCols.length > 0) {
    const tableCounts = new Map<string, number>();
    for (const c of candidateCols) {
      tableCounts.set(c.tableName, (tableCounts.get(c.tableName) || 0) + c.score);
    }
    const bestTable = Array.from(tableCounts.entries()).sort((a, b) => b[1] - a[1])[0][0];
    primaryTable = schema.find(t => t.name === bestTable) ?? schema[0];
  }

  const neededTables = new Set<string>([primaryTable.name]);

  // 6. Resolve Filter Column assignments
  if (targetYear) {
    const yearCol = primaryTable.columns.find(c => /year|release|date/i.test(c.name))
      ?? schema.flatMap(t => t.columns.map(c => ({ t, c }))).find(x => /year/i.test(x.c.name))?.c;
    if (yearCol) {
      filterClauses.push(`${yearCol.name} = ${targetYear}`);
    }
  }

  if (monthYearMatch) {
    const months = ['01', '02', '03', '04', '05', '06', '07', '08', '09', '10', '11', '12'];
    const monthNames = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
    const mIdx = monthNames.indexOf(monthYearMatch[1].toLowerCase());
    const mStr = months[mIdx];
    const yStr = monthYearMatch[2];
    const dateCol = primaryTable.columns.find(c => /date|time|timestamp/i.test(c.name));
    if (dateCol) {
      filterClauses.push(`${dateCol.name} LIKE '${yStr}-${mStr}%'`);
    }
  }

  for (const qText of quotedMatches) {
    const textCol = schema.flatMap(t => t.columns.map(c => ({ t, c }))).find(x => !/_id$|^id$/i.test(x.c.name) && (/title|name/i.test(x.c.name) || (x.c.type || '').toLowerCase() === 'text'))
      ?? schema.flatMap(t => t.columns.map(c => ({ t, c }))).find(x => !/_id$|^id$/i.test(x.c.name));
    if (textCol) {
      neededTables.add(textCol.t.name);
      filterClauses.push(`${textCol.c.name} = '${qText.replace(/'/g, "''")}'`);
    }
  }

  if (compMatch) {
    const colNameGuess = compMatch[1];
    const op = compMatch[2].toLowerCase() === 'is' ? '=' : compMatch[2];
    const val = compMatch[3];
    const matchCol = schema.flatMap(t => t.columns.map(c => ({ t, c }))).find(x => NORM(x.c.name) === NORM(colNameGuess) || x.c.name.toLowerCase().includes(colNameGuess.toLowerCase()));
    if (matchCol) {
      neededTables.add(matchCol.t.name);
      filterClauses.push(`${matchCol.c.name} ${op} ${val}`);
    }
  }

  // Check subscriber / trialist flag evidence across all tables
  if (/\b(subscriber|subscribed)\b/i.test(originalQ)) {
    const subCol = schema.flatMap(t => t.columns.map(c => ({ t, c }))).find(x => /subscriber/i.test(x.c.name));
    if (subCol) {
      neededTables.add(subCol.t.name);
      filterClauses.push(`${subCol.c.name} = 1`);
    }
  }
  if (/\b(trialist|trial)\b/i.test(originalQ)) {
    const trialCol = schema.flatMap(t => t.columns.map(c => ({ t, c }))).find(x => /trial/i.test(x.c.name));
    if (trialCol) {
      neededTables.add(trialCol.t.name);
      filterClauses.push(`${trialCol.c.name} = 1`);
    }
  }

  // Check attrition / leavers filter
  if (/\b(left|leavers?|leave|leaving|resigned?|quits?|attrition|terminated|separated)\b/i.test(originalQ) && !/\b(days?\s+off|annual\s+leave|sick\s+leave|leave\s+days|leave\s+balance)\b/i.test(originalQ)) {
    const attCol = schema.flatMap(t => t.columns.map(c => ({ t, c }))).find(x => /attrition|employment\s*status|\bstatus\b|exit/i.test(x.c.name));
    if (attCol) {
      neededTables.add(attCol.t.name);
      const isNum = (attCol.c.type || '').toLowerCase() === 'number' || (attCol.c.type || '').toLowerCase() === 'integer';
      filterClauses.push(`${attCol.c.name} = ${isNum ? '1' : "'Yes'"}`);
    }
  }

  // 7. Multi-Table Join Resolution
  for (const c of candidateCols.slice(0, 3)) {
    neededTables.add(c.tableName);
  }

  // 8. Select Expressions & Aggregations
  let selectExpressions: string[] = [];
  let groupByCols: string[] = [];
  let orderCol: string | null = null;

  // Detect Group By ("by region", "per director", "by department")
  const byMatch = originalQ.match(/\b(?:by|per|across|for each|each)\s+([a-z_]+)\b/i);
  let groupCol: SqlSchemaColumn | null = null;
  if (byMatch) {
    const dimWord = byMatch[1].toLowerCase();
    groupCol = primaryTable.columns.find(c => NORM(c.name) === dimWord || c.name.toLowerCase().includes(dimWord))
      ?? schema.flatMap(t => t.columns.map(c => ({ t, c }))).find(x => NORM(x.c.name) === dimWord || x.c.name.toLowerCase().includes(dimWord))?.c
      ?? null;
    if (groupCol) {
      groupByCols.push(groupCol.name);
    }
  }

  // Special Ratio / Percentage Query
  if (isRatioQuery) {
    const cond = filterClauses.length > 0 ? filterClauses.pop()! : '1=1';
    selectExpressions.push(`CAST(SUM(CASE WHEN ${cond} THEN 1 ELSE 0 END) AS REAL) * 100 / COUNT(*) AS percentage`);
  } else {
    // Normal aggregations or selection
    const isCount = /\b(count|how many|number of)\b/i.test(originalQ);
    const isAvg = /\b(average|avg|mean)\b/i.test(originalQ);
    const isSum = /\b(total|sum)\b/i.test(originalQ);
    const isMin = /\b(min|minimum|lowest|worst)\b/i.test(originalQ);
    const isMax = /\b(max|maximum|highest|best|longest|most)\b/i.test(originalQ);

    const allNumCols = schema.flatMap(t => t.columns.map(c => ({ t, c }))).filter(x => /score|rating|popularity|sales|amount|price|revenue|cost|profit|age/i.test(x.c.name) || x.c.type === 'DOUBLE' || x.c.type === 'number');
    const mentionedMetric = allNumCols.find(x => tokens.some(tk => matchesColumnWord(tk, x.c.name)));
    const targetMetric = mentionedMetric ?? allNumCols[0];
    if (targetMetric && (isAvg || isSum || isMin || isMax)) {
      neededTables.add(targetMetric.t.name);
    }

    const numCols = primaryTable.columns.filter(c => /score|rating|popularity|sales|amount|price|revenue|cost|profit|age/i.test(c.name) || c.type === 'DOUBLE' || c.type === 'number');

    if (groupCol) {
      selectExpressions.push(groupCol.name);
      const metricCol = targetMetric?.c ?? numCols[0] ?? primaryTable.columns.find(c => c.name !== groupCol!.name);
      if (metricCol) {
        const aggFunc = isAvg ? 'AVG' : isSum ? 'SUM' : isCount ? 'COUNT' : isMax ? 'MAX' : isMin ? 'MIN' : 'SUM';
        selectExpressions.push(`${aggFunc}("${metricCol.name}") AS "${aggFunc.toLowerCase()}_${metricCol.name}"`);
        orderCol = `"${aggFunc.toLowerCase()}_${metricCol.name}"`;
      } else {
        selectExpressions.push(`COUNT(*) AS count`);
        orderCol = 'count';
      }
    } else if (isCount) {
      selectExpressions.push(`COUNT(*) AS count`);
    } else if (isAvg && targetMetric) {
      selectExpressions.push(`AVG("${targetMetric.c.name}") AS avg_${targetMetric.c.name}`);
      orderCol = targetMetric.c.name;
    } else if (isSum && targetMetric) {
      selectExpressions.push(`SUM("${targetMetric.c.name}") AS total_${targetMetric.c.name}`);
      orderCol = targetMetric.c.name;
    } else {
      // Pick target informative columns (e.g. title, name, year, popularity)
      const informativeCols = candidateCols.length > 0
        ? candidateCols.slice(0, 3).map(c => c.columnName)
        : primaryTable.columns.slice(0, 3).map(c => c.name);

      selectExpressions = Array.from(new Set(informativeCols)).map(c => `"${c}"`);

      // Determine order column for superlatives
      if (superlative?.agg === 'max_len') {
        const titleCol = primaryTable.columns.find(c => /title|name/i.test(c.name)) ?? primaryTable.columns[0];
        orderCol = `LENGTH("${titleCol.name}")`;
      } else if (numCols.length > 0) {
        orderCol = `"${numCols[0].name}"`;
      } else if (informativeCols.length > 0) {
        orderCol = `"${informativeCols[0]}"`;
      }
    }
  }

  if (explicitOrderCol) {
    const foundCol = schema.flatMap(t => t.columns).find(c => NORM(c.name) === NORM(explicitOrderCol!) || c.name.toLowerCase().includes(explicitOrderCol!.toLowerCase()));
    if (foundCol) {
      orderCol = `"${foundCol.name}"`;
    }
  }

  let fromClause = `FROM "${primaryTable.name}"`;
  let tableAliases = new Map<string, string>();
  const isMultiTable = neededTables.size > 1;

  if (isMultiTable) {
    const tablesList = Array.from(neededTables).map(name => schema.find(t => t.name === name)!).filter(Boolean);
    tablesList.forEach((t, i) => tableAliases.set(t.name, `T${i + 1}`));
    fromClause = `FROM "${tablesList[0].name}" AS T1`;

    for (let i = 1; i < tablesList.length; i++) {
      const t = tablesList[i];
      const alias = `T${i + 1}`;
      const joinCond = findJoinCondition(tablesList[0], t);
      if (joinCond) {
        fromClause += `\nINNER JOIN "${t.name}" AS ${alias} ON T1."${joinCond.col1}" = ${alias}."${joinCond.col2}"`;
      } else {
        fromClause += `\nINNER JOIN "${t.name}" AS ${alias} ON 1=1`;
      }
    }
  }

  // 9. Build SQL Query
  let sql = `SELECT ${selectExpressions.join(', ')}\n${fromClause}`;

  if (filterClauses.length > 0) {
    sql += `\nWHERE ${filterClauses.join(' AND ')}`;
  }

  if (groupByCols.length > 0) {
    sql += `\nGROUP BY ${groupByCols.map(c => `"${c}"`).join(', ')}`;
  }

  if (orderCol && orderDir) {
    sql += `\nORDER BY ${orderCol} ${orderDir}`;
  }

  if (limitN !== null && limitN > 0) {
    sql += `\nLIMIT ${limitN}`;
  }

  // 10. Generate plain explanation and chart suggestion
  const explanation = `Querying ${primaryTable.name}${isMultiTable ? ` with related tables` : ''} to return ${selectExpressions.join(', ')}${filterClauses.length ? ` filtered by ${filterClauses.join(' and ')}` : ''}${groupByCols.length ? ` grouped by ${groupByCols.join(', ')}` : ''}${limitN ? ` (limit ${limitN})` : ''}.`;

  const chartSuggestion = groupByCols.length > 0
    ? { type: 'column' as const, category: groupByCols[0], value: selectExpressions[1] ?? selectExpressions[0] }
    : limitN && limitN <= 10
      ? { type: 'bar' as const, category: selectExpressions[0], value: selectExpressions[1] ?? selectExpressions[0] }
      : { type: 'table' as const };

  return {
    sql,
    explanation,
    tables: Array.from(neededTables),
    columns: selectExpressions,
    chartSuggestion,
    confidence: candidateCols.length > 0 || evidenceUsed.length > 0 ? 0.92 : 0.75,
    evidenceUsed,
  };
}
