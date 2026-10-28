import { describe, expect, it } from 'vitest';
import { rankSchema, selectSchema } from '../ai/retrieval';
import { explainOutcome } from '../ai/agent';
import type { WorkbookContext } from '../taskPlan/contracts';

const ctx:WorkbookContext={
  workbookId:'test',sheets:['Orders'],
  tables:[
    {name:'Orders',rows:300,preview:false,columns:[
      {name:'Order Date',type:'date'},{name:'Net Revenue',type:'decimal'},
      {name:'Cost',type:'decimal'},{name:'Order ID',type:'text'}]},
    {name:'Customers',rows:80,preview:false,columns:[
      {name:'Customer ID',type:'text'},{name:'Signup Date',type:'date'},
      {name:'Region',type:'text'}]},
    {name:'Inventory',rows:40,preview:false,columns:[
      {name:'SKU',type:'text'},{name:'Product',type:'text'},
      {name:'Quantity',type:'whole'}]},
  ], measures:[{name:'Net Profit',table:'Orders',formula:'SUM(Orders[Net Revenue])-SUM(Orders[Cost])'}],
  relationships:[{fromTable:'Orders',fromColumn:'Order ID',toTable:'Customers',toColumn:'Customer ID',active:false}],
};
describe('MeeBI AI schema retrieval',()=>{
  it('recognizes ordinary business synonyms without fabricating fields',()=>{
    const matches=rankSchema('show sales and income by month',ctx);
    expect(matches.some(m=>m.name==='Net Revenue'&&m.score>0)).toBe(true);
    expect(matches.some(m=>m.name==='Order Date'&&m.score>0)).toBe(true);
  });
  it('retains original column names and limits schema breadth',()=>{
    const sel=selectSchema('profit and revenue per month',ctx,[],{maxTables:1,maxColumns:3});
    expect(sel.context.tables).toHaveLength(1);
    expect(sel.context.tables[0].name).toBe('Orders');
    expect(sel.context.tables[0].columns.length).toBeLessThanOrEqual(3);
    expect(sel.omittedTables).toBe(2);
  });
  it('respects follow-up context when user refers to prior question',()=>{
    const matches=rankSchema('what about that now?',ctx,['show net profit by month']);
    expect(matches.find(m=>m.name==='Net Profit')?.score).toBeGreaterThan(0);
  });
  it('describes outcome statuses and evidence without inventing answers',()=>{
    const result=explainOutcome({changed:false,outcomes:[
      {id:'1',status:'done',detail:'Calculated',evidence:['Totals: 42']},
      {id:'2',status:'blocked',detail:'Needs clarification'},
    ]});
    expect(result).toContain('Totals: 42');
    expect(result).toContain('1 blocked');
    expect(result).not.toContain('revenue increased');
  });
});
