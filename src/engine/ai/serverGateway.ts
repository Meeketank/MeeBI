/**
 * Shared server-only guard for Vercel Edge inference endpoints.
 * A private deployment can use a high-entropy shared access code. For a public
 * multi-tenant product, REPLACE this with real user sessions and distributed quotas.
 */
export const aiEnv=():Record<string,string|undefined>=>
  (globalThis as {process?:{env?:Record<string,string|undefined>}}).process?.env??{};

export const serverJson=(body:unknown,status=200)=>new Response(JSON.stringify(body),{
 status,headers:{'content-type':'application/json','cache-control':'no-store','x-content-type-options':'nosniff',
 'referrer-policy':'no-referrer'},
});

const digest=async(x:string)=>new Uint8Array(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(x)));
function equalDigest(a:Uint8Array,b:Uint8Array):boolean{
 if(a.length!==b.length)return false;
 let diff=0;for(let i=0;i<a.length;i++)diff|=a[i]^b[i];
 return diff===0;
}
/**
 * Return a failure response, or null for an authorized request.
 * Origin is a CSRF defense, NOT authentication. The separately configured
 * access code is a basic private-preview gate, NOT per-user authentication.
 */
export async function authorizeAIRequest(req:Request,maxBytes=100000):Promise<Response|null>{
 if(req.method!=='POST')return serverJson({status:'error',reason:'POST only'},405);
 const origin=req.headers.get('origin');
 try{if(origin&&new URL(origin).origin!==new URL(req.url).origin)
   return serverJson({status:'error',reason:'Forbidden origin'},403);
 }catch{return serverJson({status:'error',reason:'Malformed origin'},403);}
 const ct=req.headers.get('content-type')||'';
 if(!/^application\/json(?:\s*;|$)/i.test(ct))return serverJson({status:'error',reason:'JSON required'},415);
 const len=Number(req.headers.get('content-length')??0);
 if(!Number.isFinite(len)||len<0||len>maxBytes)return serverJson({status:'error',reason:'Request body too large'},413);
 const cfg=aiEnv(),expected=cfg.MEEBI_AI_ACCESS_KEY;
 if(!expected||expected.length<32)return serverJson({status:'unavailable',reason:'Private AI access is not configured.'},503);
 const supplied=req.headers.get('x-meebi-ai-access')??'';
 if(supplied.length<32||supplied.length>256)return serverJson({status:'error',reason:'AI access code required'},401);
 const [a,b]=await Promise.all([digest(expected),digest(supplied)]);
 if(!equalDigest(a,b))return serverJson({status:'error',reason:'Invalid AI access code'},401);
 return null;
}

/**
 * Reject plain HTTP, local/private IP literals, URLs with userinfo or query,
 * and endpoints other than a chat completions route.
 * Still require a trusted DNS name and controlled reverse proxy to avoid DNS rebinding.
 */
export function inferenceEndpoint(input:string):URL{
 const url=new URL(input);
 if(url.protocol!=='https:'||url.username||url.password||url.search||url.hash)
   throw Error('AI endpoint must use HTTPS and have no URL credentials or query');
 if(!url.pathname.endsWith('/v1/chat/completions'))
   throw Error('Endpoint must target /v1/chat/completions');
 const host=url.hostname.toLowerCase();
 if(!/^[a-z0-9][a-z0-9.-]*\.[a-z]{2,}$/.test(host)||
    host.endsWith('.localhost')||host.endsWith('.local')||host.endsWith('.internal'))
   throw Error('AI endpoint must use a public DNS hostname, not a local address or IP literal');
 return url;
}

export function requireInferenceConfig():{url:URL;model:string;token:string}{
 const cfg=aiEnv();
 if(!cfg.MEEBI_AI_ENDPOINT||!cfg.MEEBI_AI_MODEL||!cfg.MEEBI_AI_TOKEN)
   throw Error('AI model host, model name and host token must all be configured');
 return {url:inferenceEndpoint(cfg.MEEBI_AI_ENDPOINT),model:cfg.MEEBI_AI_MODEL,token:cfg.MEEBI_AI_TOKEN};
}
