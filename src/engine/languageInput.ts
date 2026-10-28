/** Shared conservative normalization. Quoted literals and bracketed references are never rewritten. */
export function normalizeLanguage(input: string): string {
  const protectedParts: string[] = [];
  let text = input.replace(/"(?:[^"]|"")*"|“[^”]*”|'(?:[^']|'')*'|‘[^’]*’|\[[^\]]*\]/g, value => {
    protectedParts.push(value); return `\u0000${protectedParts.length - 1}\u0000`;
  });
  text = text.replace(/\r\n?/g, '\n').replace(/\u00a0/g, ' ')
    .replace(/[“”]/g, '"').replace(/[’]/g, "'")
    .replace(/(^|\n)(\s*(?:[•*-]|\d+[.)])?\s*)(?:pls|plz|please|could you|can you|would you|kindly)\s+/gi, '$1$2')
    .replace(/(^|\n)(\s*)dashboard\s+requirements\s*[-\u2013\u2014:]\s*(?=page\s+\d)/gi, '$1$2')
    .replace(/(^|\n)(\s*(?:[•*-]|\d+[.)])?\s*)don[’']?t\b/gi, '$1$2do not');
  return text.replace(/\u0000(\d+)\u0000/g, (_, i) => protectedParts[Number(i)]);
}

/** Report constraints whose semantics the current visual builder does not implement. */
export function unresolvedReportRequirements(text: string): string[] {
  const out: string[] = [];
  for (const raw of text.split(/\r?\n/)) {
    const line = raw.trim();
    if (/\bcohort\b/i.test(line) && /retention|heat\s*map/i.test(line)) out.push(`Cohort calculation needs a signup date, observation period and distinct entity key before building: ${line}`);
    if (/\bminimum\s+sample\s+size\b/i.test(line)) out.push(`Sample-size filtering needs an explicit threshold and denominator; it is not applied by this builder: ${line}`);
    if (/\bexclude\b.*\b(?:ticketless|zero[- ]ticket|no tickets)\b/i.test(line)) out.push(`Create an explicitly filtered resolution-time measure first; the builder does not apply this exclusion: ${line}`);
    if (/\b(?:event rate|starting[- ]cohort)\b/i.test(line) && /\bdefine\b|\bdistinguish\b/i.test(line)) out.push(`Define and validate the rate's numerator, denominator and period first: ${line}`);
  }
  return out;
}
