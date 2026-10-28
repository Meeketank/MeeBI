/**
 * Session-only credential for the user's MeeBI AI gateway. This is not a model API key;
 * only sent to MeeBI's own /api/ai-* routes. Never persisted or embedded in a build.
 */
let accessKey='';
export function setAIAccessKey(value:string):void{ accessKey=value.trim().slice(0,256); }
export function hasAIAccessKey():boolean{ return accessKey.length>=32; }
export function clearAIAccessKey():void{ accessKey=''; }
export function aiRequestHeaders():Record<string,string>{
 return {'content-type':'application/json',...(accessKey?{'x-meebi-ai-access':accessKey}:{})};
}
