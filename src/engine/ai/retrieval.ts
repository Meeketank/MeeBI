import type { WorkbookContext, SchemaTable } from '../taskPlan/contracts';

/** Indexes schema metadata only. Never embeds cell values or uploads workbook files. */
export interface SchemaMatch { name: string; table?: string; score: number; why: string[] }
export interface SchemaSelection {
  context: WorkbookContext;
  matches: SchemaMatch[];
  omittedTables: number;
  omittedColumns: number;
}
const RELATED: Record<string,string[]> = {
  sales:['revenue','turnover','amount','income','billing'],
  revenue:['sales','income','turnover','billing','mrr','arr'],
  profit:['margin','earnings','net','gross'],
  cost:['expense','spend','charge','outlay'],
  customer:['client','account','buyer','subscriber'],
  date:['period','month','year','time','day','timestamp'],
  quantity:['qty','units','volume','count'],
  discount:['markdown','rebate','promotion'],
  cancel:['churn','terminate','attrition'],
  churn:['cancel','attrition','retention'],
  product:['item','sku','category'],
  country:['nation','geography','location'],
  region:['territory','area','zone'],
};
const STOP = new Set('the a an and or but by of for in to on as with from at per show find what which who where when why how can could would please me my our we this these those its do give make draw chart graph report workbook data dataset file table column field rows records total summary sum calculate create explain compare analyze analyse using use only now then again same'.split(' '));
const tokens = (v: string): string[] => (v.toLowerCase().match(/[a-z0-9%]+/g) ?? [])
  .filter(w => w.length > 1 && !STOP.has(w));
const variants = (w:string) => new Set([w,w.replace(/ies$/,'y').replace(/s$/,''),...(RELATED[w]??[])]);
function distance(a: string,b:string): number {
  if (Math.abs(a.length-b.length)>2) return 3;
  const row=Array.from({length:b.length+1},(_,i)=>i);
  for(let i=1;i<=a.length;i++){
    let old=row[0];row[0]=i;
    for(let j=1;j<=b.length;j++){
      const was=row[j];
      row[j]=Math.min(row[j]+1,row[j-1]+1,old+(a[i-1]===b[j-1]?0:1));
      old=was;
    }
  }
  return row[b.length];
}
function scoreName(name: string, query: string[], hints: string[]): { score:number;why:string[] } {
  const label=tokens(name), normalized=name.toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
  let score=0;const why:string[]=[];
  for(const q of query) {
    const v=variants(q);
    if (label.includes(q)) {score+=9;why.push('exact term');}
    else if(label.some(l=>v.has(l)||variants(l).has(q))) {score+=5;why.push('related term');}
    else if(q.length>=5&&label.some(l=>l.length>=5&&distance(q,l)<=1)) {score+=3;why.push('similar spelling');}
  }
  if (hints.some(h=>h.toLowerCase()===name.toLowerCase())) score+=20;
  if(query.length>1 && query.some(q=>normalized.includes(q))) score+=2;
  return {score,why:[...new Set(why)]};
}

/** Score tables, columns and measures against request + short conversation context. */
export function rankSchema(request:string, context:WorkbookContext, history:string[]=[]): SchemaMatch[] {
  const recent=history.slice(-4).join(' ');
  const query=tokens(request);
  const continuity=/\b(it|that|those|again|same|previous|now|instead|them)\b/i.test(request);
  const words=continuity ? [...query,...tokens(recent)] : query;
  const scores:SchemaMatch[]=[];
  for(const t of context.tables){
    const ts=scoreName(t.name,words,[]);
    let max=0;
    for(const c of t.columns){
      const s=scoreName(c.name,words,[]);max=Math.max(max,s.score);
      scores.push({name:c.name,table:t.name,score:s.score,why:s.why});
    }
    const matchingMeasures=context.measures.filter(m=>m.table.toLowerCase()===t.name.toLowerCase());
    for(const m of matchingMeasures){
      const s=scoreName(m.name,words,[]);max=Math.max(max,s.score);
      scores.push({name:m.name,table:t.name,score:s.score+1,why:['measure',...s.why]});
    }
    const linked=context.relationships?.filter(r=>r.fromTable===t.name||r.toTable===t.name).length??0;
    scores.push({name:t.name,score:ts.score+max/3+(linked?0.2:0),why:ts.why});
  }
  return scores.sort((a,b)=>b.score-a.score||a.name.localeCompare(b.name));
}

/** Retains likely tables and relationship endpoints without hallucinating missing names. */
export function selectSchema(
  request:string, original:WorkbookContext,
  history:string[]=[], options: {maxTables?:number;maxColumns?:number;maxChars?:number}={}
): SchemaSelection {
  const maxTables=Math.max(1,Math.min(options.maxTables??16,32));
  const maxColumns=Math.max(1,Math.min(options.maxColumns??70,120));
  const maxChars=Math.max(3000,Math.min(options.maxChars??44000,48000));
  const ranking=rankSchema(request,original,history);
  const tableScore=new Map(ranking.filter(m=>!m.table).map(x=>[x.name,x.score]));
  const ordered=[...original.tables].sort((a,b)=>(tableScore.get(b.name)??0)-(tableScore.get(a.name)??0));
  const chosen: SchemaTable[]=ordered.slice(0,maxTables).map(t=>{
    const scores=new Map(ranking.filter(r=>r.table===t.name).map(r=>[r.name,r.score]));
    const dates=t.columns.filter(c=>/date|time|period|year|month/i.test(c.type+' '+c.name));
    const best=[...t.columns].sort((a,b)=>(scores.get(b.name)??0)-(scores.get(a.name)??0));
    const priority=[...best.slice(0,Math.max(1,maxColumns-dates.length)),...dates];
    const selected=new Set(priority.slice(0,maxColumns).map(x=>x.name));
    return {...t,columns:t.columns.filter(c=>selected.has(c.name))};
  });
  const selection=new Set(chosen.map(t=>t.name));
  const result:WorkbookContext={
    workbookId:original.workbookId, tables:chosen, sheets:original.sheets.slice(0,40),
    sheetColumns:Object.fromEntries(Object.entries(original.sheetColumns??{}).slice(0,30)
      .map(([k,cols])=>[k,cols.slice(0,maxColumns)])),
    measures:original.measures.filter(m=>selection.has(m.table)).slice(0,100),
    relationships:(original.relationships??[]).filter(r=>selection.has(r.fromTable)&&selection.has(r.toTable)).slice(0,100),
  };
  // Bound context by serialized size, removing the lowest-ranked table as necessary.
  while(result.tables.length>1 && JSON.stringify(result).length>maxChars) {
    const dropped=result.tables.pop()!;
    result.measures=result.measures.filter(m=>m.table!==dropped.name);
    result.relationships=result.relationships?.filter(r=>r.fromTable!==dropped.name&&r.toTable!==dropped.name);
  }
  // Extremely wide sole table: remove least-ranked fields, preserve original order.
  while(JSON.stringify(result).length>maxChars && result.tables[0]?.columns.length>1){
    result.tables[0].columns.pop();
  }
  return {
    context:result,matches:ranking.slice(0,30),
    omittedTables:original.tables.length-result.tables.length,
    omittedColumns:original.tables.reduce((n,t)=>n+t.columns.length,0)-result.tables.reduce((n,t)=>n+t.columns.length,0),
  };
}
