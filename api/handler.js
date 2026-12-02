import worker from '../dist/server/index.js';
import {get,put,head,BlobPreconditionFailedError} from '@vercel/blob';
const path='internal/database-v1.json';
const empty=()=>({accounts:{},sessions:{},states:{},limits:{}});
const delay=ms=>new Promise(r=>setTimeout(r,ms));
const cleanTag=t=>String(t||'').replace(/^W\//,'').replace(/^"|"$/g,'');
class Retry extends Error{}
async function load(){const r=await get(path,{access:'private',useCache:false});if(!r){return {data:empty(),etag:null};}if(r.statusCode!==200||!r.stream)throw new Retry('read not ready');const data=await new Response(r.stream).json();const m=await head(path);if(!m.etag||!r.blob?.etag||cleanTag(m.etag)!==cleanTag(r.blob.etag))throw new Retry('read revision changed');return {data,etag:m.etag};}
async function save(data,etag){await put(path,JSON.stringify(data),{access:'private',addRandomSuffix:false,allowOverwrite:!!etag,...(etag?{ifMatch:etag}:{}),contentType:'application/json',cacheControlMaxAge:60});}
function execute(d,q){const a=q.args,s=q.sql;let row=null,dirty=false;
if(s.startsWith('SELECT a.employee')){const x=d.sessions[a[0]];if(x&&x.expires_at>a[1]&&d.accounts[x.employee])row={employee:x.employee};}
else if(s.startsWith('SELECT employee,salt'))row=d.accounts[a[0]]||null;
else if(s.startsWith('SELECT payload,revision'))row=d.states[a[0]]||null;
else if(s.startsWith('INSERT INTO member_limits')){let x=d.limits[a[0]];if(!x||x.reset_at<=a[2])x={count:1,reset_at:a[1]};else x.count++;d.limits[a[0]]=x;row={count:x.count};dirty=true;}
else if(s.startsWith('INSERT INTO member_accounts')){if(d.accounts[a[0]])throw Error('UNIQUE constraint');d.accounts[a[0]]={employee:a[0],salt:a[1],password_hash:a[2],created_at:a[3]};dirty=true;}
else if(s.startsWith('INSERT INTO member_state')){if(d.states[a[0]])throw Error('UNIQUE constraint');d.states[a[0]]={payload:a[1],revision:0,updated_at:a[2]};dirty=true;}
else if(s.startsWith('INSERT INTO member_sessions')){d.sessions[a[0]]={employee:a[1],expires_at:a[2]};dirty=true;}
else if(s.startsWith('DELETE FROM member_sessions WHERE expires_at')){for(const k of Object.keys(d.sessions))if(d.sessions[k].expires_at<=a[0])delete d.sessions[k];dirty=true;}
else if(s.startsWith('DELETE FROM member_sessions WHERE token_hash')){delete d.sessions[a[0]];dirty=true;}
else if(s.startsWith('UPDATE member_state')){const x=d.states[a[2]];if(x&&x.revision===a[3]){x.payload=a[0];x.updated_at=a[1];x.revision++;row={revision:x.revision};dirty=true;}}
else throw Error('Unsupported query');return {row,dirty};}
async function transaction(qs){for(let i=0;i<8;i++){let phase='read';try{const {data,etag}=await load();phase='execute';const results=qs.map(q=>execute(data,q));if(!results.some(r=>r.dirty))return results.map(r=>r.row);phase='write';await save(data,etag);return results.map(r=>r.row);}catch(e){const retry=e instanceof Retry||e instanceof BlobPreconditionFailedError||/precondition|already exists|overwrite|412|429|temporarily|timeout|ECONNRESET/i.test(String(e));if(phase==='execute'&&!retry)throw e;console.warn('Storage',phase,'attempt',i+1,'category',retry?'retryable':e.name,'status',e.statusCode||e.status||'unknown');if(!retry)throw {status:503,message:'저장소 연결 오류입니다. 입력 내용을 유지하고 다시 저장해 주세요.'};await delay(150*Math.pow(1.6,i)+Math.floor(Math.random()*100));}}throw {status:503,message:'저장소 동기화가 지연되고 있습니다. 입력 내용을 유지하고 잠시 후 다시 저장해 주세요.'};}
const DB={prepare(sql){return {bind(...args){const q={sql,args};return {...q,async first(){return (await transaction([q]))[0]},async run(){return (await transaction([q]))[0]}}}}},batch:transaction};
export default {async fetch(req){const h=new Headers(req.headers);h.set('CF-Connecting-IP',h.get('x-vercel-forwarded-for')?.split(',')[0]||'unknown');const res=await worker.fetch(new Request(req,{headers:h}),{DB});console.log(req.method,new URL(req.url).pathname,res.status);return res;}};
