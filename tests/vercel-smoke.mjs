// Explicit opt-in: creates a synthetic account on the target server.
// Only run against an authorized test deployment; the empty account remains afterward.
const base=process.env.QA_BASE_URL?.replace(/\/$/,'');
if(!base||process.env.QA_CONFIRM!=='yes')throw Error('Set QA_BASE_URL and QA_CONFIRM=yes');
let cookie='';
const employee='99'+Array.from(crypto.getRandomValues(new Uint8Array(18)),n=>n%10).join(''),password=crypto.randomUUID();
async function req(path,method='GET',body,expected=200){
 const r=await fetch(base+path,{method,headers:{Origin:base,...(cookie?{Cookie:cookie}:{}),...(body?{'Content-Type':'application/json'}:{})},...(body?{body:JSON.stringify(body)}:{}),redirect:'manual',signal:AbortSignal.timeout(45000)});
 const t=await r.text();console.log(method,path,r.status,r.status===expected?'PASS':'FAIL');
 if(r.status!==expected)throw Error('HTTP '+r.status);
 if(r.headers.get('set-cookie'))cookie=r.headers.get('set-cookie').split(';')[0];
 return t?JSON.parse(t):null;
}
await req('/api/bootstrap','GET',undefined,401);
await req('/api/register','POST',{employee,password,confirmPassword:password});
let {state,revision}=await req('/api/bootstrap');
state.works.push({id:'qa-work',keyword:'QA test only',note:'',docs:[{id:'qa-doc',type:'execute',title:'QA test only',line:1,approvals:[],post:[],note:'',registeredAt:'2026-12-02'}]});
for(let i=0;i<5;i++){
 state.works[0].note='QA '+i;
 revision=(await req('/api/state','PUT',{state,revision})).revision;
 const check=await req('/api/bootstrap');
 if(check.revision!==revision||check.state.works[0].note!=='QA '+i)throw Error('readback mismatch');
}
await req('/api/state','PUT',{state,revision:revision-1},409);
await req('/api/logout','POST',{});
await req('/api/bootstrap','GET',undefined,401);
await req('/api/login','POST',{employee,password});
const check=await req('/api/bootstrap');
if(check.state.works[0].note!=='QA 4')throw Error('relogin data mismatch');
check.state.works=[];
await req('/api/state','PUT',{state:check.state,revision:check.revision});
await req('/api/logout','POST',{});
console.log('ALL PASS (synthetic documents cleared)');
