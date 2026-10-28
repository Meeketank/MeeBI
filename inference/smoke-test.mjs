// Run from an operator machine after the HTTPS reverse proxy and Vercel env are configured.
// AI_SMOKE_ENDPOINT=https://model.example.com/v1/chat/completions
// AI_SMOKE_TOKEN=... AI_SMOKE_MODEL=Qwen/Qwen3-8B node inference/smoke-test.mjs
const endpoint=process.env.AI_SMOKE_ENDPOINT;
const token=process.env.AI_SMOKE_TOKEN;
const model=process.env.AI_SMOKE_MODEL||'Qwen/Qwen3-8B';
if(!endpoint||!token||!endpoint.startsWith('https://'))throw Error('HTTPS endpoint and token required');
const response=await fetch(endpoint,{method:'POST',redirect:'error',headers:{
  'content-type':'application/json',authorization:`Bearer ${token}`},
  body:JSON.stringify({model,stream:false,max_tokens:200,temperature:0.1,
    messages:[{role:'system',content:'Return strictly JSON {"kind":"clarify","question":"Which date column?"}'},
      {role:'user',content:'I need a question about which date to use.'}]})});
if(!response.ok)throw Error(`Inference failed with HTTP ${response.status}`);
const body=await response.json();
const content=body.choices?.[0]?.message?.content;
if(!content||typeof content!=='string')throw Error('Missing model message content');
let json;try{json=JSON.parse(content)}catch{throw Error('Model did not return machine-readable JSON. Configure non-thinking JSON mode or choose another model.')}
if(json.kind!=='clarify'||typeof json.question!=='string')throw Error('Unexpected structured response');
console.log('Inference smoke test passed: returned a structured response.');
