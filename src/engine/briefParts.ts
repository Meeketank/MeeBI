// A whole brief pasted into Ask, split into the parts that are done in different ways:
//   - data preparation (Power Query and Data view steps, DAX measures, calculated columns and tables),
//   - report pages described visual by visual ("Page 1 - Overview", "KPI Cards: Total Sales, ..."),
//   - derived fields written in plain English ("Engagement Index = average of A + B + C"),
//   - business questions in numbered sections ("1. Employee Attrition Risk Modeling" and its bullets),
//   - deliverables (what the dashboard and the report must hold).
// Nothing here knows any one brief: the parts are told apart by how the lines are written.

import { kindOf } from './assistant/pageSpec';

export interface BriefSection { title: string; bullets: string[] }
export interface DerivedField { name: string; text: string }
export interface BriefParts {
  /** text for the data preparation reader (steps and DAX definitions) */
  prep: string;
  /** the page spec, one visual a line, under its "Page N" headings */
  spec: string;
  derived: DerivedField[];
  questions: BriefSection[];
  deliverables: BriefSection[];
}

const BULLET = /^\s*(?:[-*•·▪◦‣•◦‣]|\d+[.)](?=\s)|[a-z][.)](?=\s))\s*/;
const PAGE_HEAD = /^\s*(?:[-*•]\s*)?page\s*\d+\b/i;
const SPEC_LINE = /^\s*(?:[-*•·•]|\d+[.)])?\s*([A-Za-z][A-Za-z0-9 &/%+()-]{1,48}?)\s*:\s*(.+)$/;
const DRILL = /^\s*(?:[-*•·•]\s*)?(?:drill ?through|(?:add\s+)?(?:a\s+)?tooltip(?: report)?) page\b/i;
/** First words of a prep step, not a section title. */
const STEP_VERB = /^(?:load|import|rename|check|set|change|convert|remove|delete|drop|trim|clean|create|build|make|add|relate|link|connect|join|mark|sort|hide|count|format|split|merge|replace|filter|keep|fix|apply|calculate|define|write|use|always|never|complete|order|product|region|orders?)\b/i;
const PREP_TITLE = /data\s+prep|preparation|cleaning|clean[\s-]?up|data\s+model|power\s+query/i;
/** A definition in DAX: a function call or a column reference after the "=". */
const DAX_DEF = /=\s*(?:[A-Za-z_][\w.]*\s*\(|'[^'\n]+'\[|\[|[A-Za-z_]\w*\[)/;
/** "Engagement Index = average of A + B": a field defined in words. */
const WORD_DEF = /^\s*(?:[-*•·•]\s*)?([A-Z][\w %/&'-]{1,40}?)\s*=\s*(.{3,})$/;

const strip = (l: string) => l.replace(BULLET, '').trim();
const isTitle = (l: string) => {
  // a bullet is a point under a heading, never the heading itself
  if (/^\s*[-*•·▪◦‣\u2022\u25E6\u2023]/.test(l)) return false;
  const t = strip(l).replace(/[:.]\s*$/, '');
  return t.length > 2 && t.split(/\s+/).length <= 9 && !/[.;?:=]/.test(t) && !STEP_VERB.test(t) && /^[A-Z0-9]/.test(t);
};

export function splitBrief(input: string): BriefParts {
  const lines = input.replace(/\r/g, '').replace(/ /g, ' ').split('\n');
  const prep: string[] = [], spec: string[] = [];
  const derived: DerivedField[] = [];
  const questions: BriefSection[] = [], deliverables: BriefSection[] = [];
  let mode: 'prep' | 'spec' | 'section' = 'prep';
  let section: BriefSection | null = null;
  let sectionKind: 'question' | 'deliverable' = 'question';
  let inDeliverables = false;

  const nextNonBlank = (i: number) => { for (let j = i + 1; j < lines.length; j++) if (lines[j].trim()) return lines[j]; return ''; };
  const closeSection = () => {
    if (section && section.bullets.length) (sectionKind === 'deliverable' ? deliverables : questions).push(section);
    section = null;
  };

  for (let i = 0; i < lines.length; i++) {
    const raw = lines[i];
    const ln = raw.trim();
    if (!ln) { if (mode !== 'section') (mode === 'spec' ? spec : prep).push(raw); continue; }

    // report pages: "Page 1 - Executive Performance Overview" and the visual lines under it
    if (PAGE_HEAD.test(ln)) { closeSection(); mode = 'spec'; spec.push(ln); continue; }
    if (mode === 'spec') {
      const m = SPEC_LINE.exec(ln);
      if ((m && kindOf(m[1])) || DRILL.test(ln)) { spec.push(ln); continue; }
      // a line wrapped by the editor it came from carries on the visual before it
      if (/^\s/.test(raw) && !BULLET.test(raw) && !DAX_DEF.test(ln) && spec.length) { spec[spec.length - 1] += ` ${ln}`; continue; }
      mode = 'prep';
    }

    // a heading followed by bullets: a business question section, a deliverable, or a prep step list
    const next = nextNonBlank(i);
    const headed = isTitle(ln) && /^\s*[-*•·▪◦‣\u2022\u25E6\u2023]/.test(next);
    if (headed) {
      const title = strip(ln).replace(/[:.]\s*$/, '').replace(/^step\s*\d+\s*:\s*/i, '');
      if (PREP_TITLE.test(title) && !/dashboard|report/i.test(title)) { closeSection(); inDeliverables = false; mode = 'prep'; prep.push(raw); continue; }
      if (/^deliverables?$/i.test(title)) { closeSection(); inDeliverables = true; mode = 'section'; continue; }
      closeSection();
      sectionKind = inDeliverables ? 'deliverable' : 'question';
      section = { title, bullets: [] };
      mode = 'section';
      continue;
    }
    if (/^deliverables?\s*:?$/i.test(ln)) { closeSection(); inDeliverables = true; mode = 'section'; continue; }
    if (/^\s*(?:step\s*\d+\s*:\s*)?data\s+prep/i.test(ln)) { closeSection(); inDeliverables = false; mode = 'prep'; prep.push(raw); continue; }

    if (mode === 'section') {
      if (section && /^\s*[-*•·▪◦‣•◦‣]/.test(raw)) { section.bullets.push(strip(ln)); continue; }
      // a bullet that runs on to the next line
      if (section && section.bullets.length && /^\s/.test(raw) && !isTitle(ln)) { section.bullets[section.bullets.length - 1] += ` ${ln}`; continue; }
      closeSection();
      mode = 'prep';
    }

    // a field defined in words, not DAX: "Tenure = Dateofliving - Dateofjoining (for leavers) / ..."
    const w = WORD_DEF.exec(ln);
    if (w && !DAX_DEF.test(ln) && !/^\s*(?:the|a|an)\s/i.test(w[1]) && /[A-Za-z]{3,}/.test(w[2]) && !/^(?:date|decimal|whole|text|true|number|currency|percent)\b/i.test(w[2].trim())) {
      derived.push({ name: w[1].trim(), text: w[2].trim().replace(/[.]+$/, '') });
      continue;
    }
    // a standalone visual line ("Bar: Sales by Region") outside any page heading is part of a spec
    const m = SPEC_LINE.exec(ln);
    if (m && kindOf(m[1]) && !/^\s*(?:the\s+)?(?:table|matrix)\s*:\s*(?:the\s+)?[A-Z][\w ]*\s(?:is|are|has|holds)\b/i.test(ln) && /\b(?:by|vs\.?|versus|of|showing|for|,)\b/i.test(m[2])) { spec.push(ln); continue; }
    prep.push(raw);
  }
  closeSection();
  return { prep: prep.join('\n').replace(/\n{3,}/g, '\n\n').trim(), spec: spec.join('\n').trim(), derived, questions, deliverables };
}

/** Does the pasted text hold more than one kind of work (or a part only the brief runner does)? */
export function isWholeBrief(p: BriefParts, prepIsBrief: boolean): boolean {
  const kinds = [prepIsBrief, !!p.spec, p.derived.length > 0, p.questions.length > 0].filter(Boolean).length;
  return kinds >= 2 || p.questions.length >= 2 || p.derived.length >= 2 || (prepIsBrief && !p.spec);
}
