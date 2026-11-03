// Regular expressions typed into formulas (REGEXTEST, REGEXEXTRACT, REGEXREPLACE …) run in the page.
// A pattern with a repeat inside a repeat, such as ^(a+)+$, can take minutes on a 30-character text
// that almost matches (catastrophic backtracking) and freeze the tab, so such patterns are refused
// with a plain reason before they run. Patterns of any other shape run as written.

/** Why a pattern could take very long to run, or null when its shape is safe. */
export function slowPatternReason(pattern: string): string | null {
  // for each open group: does it hold a repeat (directly or in a group inside it)?
  const stack: boolean[] = [];
  let lastGroupHadRepeat = false, prevWasGroupEnd = false;
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i];
    if (ch === '\\') { i++; prevWasGroupEnd = false; continue; }
    if (ch === '[') {
      // a character class is one item: skip to its end
      let j = i + 1;
      if (pattern[j] === '^') j++;
      if (pattern[j] === ']') j++;
      for (; j < pattern.length && pattern[j] !== ']'; j++) if (pattern[j] === '\\') j++;
      i = j; prevWasGroupEnd = false;
      continue;
    }
    if (ch === '(') { stack.push(false); prevWasGroupEnd = false; continue; }
    if (ch === ')') { lastGroupHadRepeat = stack.pop() ?? false; if (lastGroupHadRepeat && stack.length) stack[stack.length - 1] = true; prevWasGroupEnd = true; continue; }
    const repeat = ch === '*' || ch === '+' || (ch === '{' && /^\{\d*,\d*\}/.test(pattern.slice(i)) && !/^\{\d+\}/.test(pattern.slice(i)));
    const bigRepeat = ch === '*' || ch === '+' || (ch === '{' && /^\{\d*,\}|^\{\d*,\d{2,}\}/.test(pattern.slice(i)));
    if (repeat) {
      if (prevWasGroupEnd && lastGroupHadRepeat && bigRepeat) return 'This pattern repeats a group that itself repeats (like (a+)+), which can take minutes on some text and freeze MeeBI. Write it without the outer repeat, for example a+ instead of (a+)+.';
      if (stack.length) stack[stack.length - 1] = true;
    }
    prevWasGroupEnd = false;
  }
  return null;
}
