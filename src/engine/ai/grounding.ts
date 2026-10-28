/** Ground a model-written analytical answer in actual tool evidence.
 * This checker is intentionally conservative: it rejects unsupported numbers, percentages
 * and claims of mutation. It cannot prove qualitative causal claims, so callers must
 * keep raw evidence visible and label narrative as model interpretation.
 */
export interface AnswerReview { accepted:boolean; issues:string[]; mentioned:string[] }
const NUM=/[-+]?\d[\d,]*(?:\.\d+)?\s*%?/g;
const normalize=(s:string)=>s.replace(/,/g,'').replace(/\s+/g,'').toLowerCase();
function numericTokens(s:string):string[]{
  return (s.match(NUM)??[]).map(normalize).filter(x=>x.replace(/[+.%\-]/g,'').length>0);
}
const WORDS_TO_IGNORE=new Set(['0','1','2','3','4','5','6','7','8','9','10','100']);
export function reviewGroundedAnswer(answer:string,evidence:string[]):AnswerReview{
  const evidenceText=evidence.join('\n');
  const seen=new Set(numericTokens(evidenceText));
  const mentioned=numericTokens(answer);
  const issues:string[]=[];
  for(const token of mentioned){
    if(seen.has(token))continue;
    if(WORDS_TO_IGNORE.has(token)&&/\b(?:top|bottom|first|second|third|percent|percentage|per|100|year|months?|weeks?|days?)\b/i.test(answer))continue;
    // A differently formatted numeric value should still match, but do not infer rounded figures.
    if(seen.has(normalize(token.replace(/%$/,'')))||seen.has(token+'%'))continue;
    issues.push(`Numeric value ${token} is not present in verified tool observations.`);
  }
  if(/\b(?:i|we|meebi)\s+(?:have\s+)?(?:deleted|removed|changed|updated|saved|renamed|created|uploaded|sent)\b/i.test(answer))
    issues.push('Model asserted a modification while operating in a read-only answer turn.');
  if(!evidenceText.trim()&&/\b(?:the data (?:shows|proves|indicates)|based on the data|according to the file)\b/i.test(answer))
    issues.push('Model claims dataset evidence but no tool observation was recorded.');
  return {accepted:issues.length===0,issues:[...new Set(issues)],mentioned};
}
