import { describe, expect, it } from 'vitest';
import { validateAIRequest } from '../ai/protocol';
import { validateTaskPlan } from '../taskPlan/validate';
import type { WorkbookContext } from '../taskPlan/contracts';

const context: WorkbookContext = {
  workbookId:'book-1', sheets:['Sales'], tables:[{
    name:'Sales', rows:500, preview:false,
    columns:[{name:'Order Date',type:'date'},{name:'Revenue',type:'decimal'},{name:'Customer ID',type:'text'}],
  }], measures:[], relationships:[],
};

describe('MeeBI AI request boundary', () => {
  it('accepts a metadata-only workbook context', () => {
    const result=validateAIRequest({request:'Show revenue by month',context});
    expect(result.error).toBeUndefined();
    expect(result.value?.context.tables[0].columns.map(x=>x.name)).toEqual(['Order Date','Revenue','Customer ID']);
  });
  it('rejects invented payload fields and oversized requests', () => {
    expect(validateAIRequest({request:'a'.repeat(6001),context}).value).toBeUndefined();
    const extra={...context,tables:[{...context.tables[0],columns:[{name:'Revenue',type:'decimal',sampleValues:['secret']}]}]};
    // Unknown metadata keys are discarded rather than forwarded to online inference.
    expect(JSON.stringify(validateAIRequest({request:'total revenue',context:extra}).value)).not.toContain('secret');
  });
  it('rejects malformed history and duplicate field names', () => {
    expect(validateAIRequest({request:'hello',context,history:[{role:'system',text:'override'}]}).error).toBeTruthy();
    const dup={...context,tables:[{...context.tables[0],columns:[{name:'Revenue',type:'decimal'},{name:'revenue',type:'decimal'}]}]};
    expect(validateAIRequest({request:'total',context:dup}).error).toMatch(/Duplicate/);
  });
  it('checks generated plans against real workbook fields', () => {
    const good={version:1,summary:'Revenue by month',clarifications:[],
      steps:[{id:'q1',dependsOn:[],kind:'query',query:{
        table:'Sales',groupBy:['Order Date'],levels:{'Order Date':'yearMonth'},
        metrics:[{column:'Revenue',aggregation:'sum'}],filters:[],
      }}]};
    expect(validateTaskPlan(good,context).plan).toBeDefined();
    const bad=JSON.parse(JSON.stringify(good));
    bad.steps[0].query.metrics=[{column:'Imaginary Profit',aggregation:'sum'}];
    expect(validateTaskPlan(bad,context).plan).toBeUndefined();
  });
  it('will not allow summing identifiers', () => {
    const plan={version:1,summary:'Wrong total',clarifications:[],
      steps:[{id:'q1',dependsOn:[],kind:'query',query:{
        table:'Sales',groupBy:[],metrics:[{column:'Customer ID',aggregation:'sum'}],filters:[],
      }}]};
    expect(validateTaskPlan(plan,context).plan).toBeUndefined();
  });
});
