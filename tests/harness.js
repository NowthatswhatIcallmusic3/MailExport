import {collect,makeZip,bytes,safeName,APP_VERSION,sha256,graphClient} from './core.js';
const $=id=>document.getElementById(id);
const folder={id:'test',name:'Task 8 synthetic',totalItemCount:0};
const messages=n=>Array.from({length:n},(_,i)=>({id:'m'+i,subject:i===0?'界'.repeat(100):'Duplicate subject',sentDateTime:'2026-01-01T00:00:00Z',internetMessageId:'<m'+i+'@example.invalid>'}));
const api=(list,payload=bytes('Synthetic MIME bytes'))=>async (p,o)=>{
 o?.signal?.throwIfAborted();
 if(p.includes('/mailFolders/'))return {value:list};
 if(p.endsWith('/$value'))return payload;
 if(p.includes('/attachments?'))return {value:[]};
 return {body:{contentType:'text',content:'Synthetic'}};
};
const opts={attachments:false,transcript:false};
const assert=(v,m)=>{if(!v)throw Error(m)};
const rejects=async(fn,pattern)=>{try{await fn()}catch(e){assert(pattern.test(e.message),e.message);return}throw Error('Expected rejection')};
let downloadUrl;
$('run').onclick=async()=>{
 $('run').disabled=true;$('results').textContent='App '+APP_VERSION+'\n';$('download').replaceChildren();if(downloadUrl)URL.revokeObjectURL(downloadUrl);
 let passed=0,failed=0;
 const check=async(name,fn)=>{
  $('status').textContent='Running '+name;await new Promise(r=>setTimeout(r,30));const start=performance.now();
  try{await fn();$('results').textContent+='PASS '+name+' ('+Math.round(performance.now()-start)+' ms)\n';passed++}
  catch(e){$('results').textContent+='FAIL '+name+': '+e.message+'\n';failed++}
 };
 await check('Empty folder',async()=>{const {manifest,entries}=await collect(api([]),folder,opts);assert(manifest.messages===0&&entries.length===3,'wrong count')});
 await check('Long Unicode filename and ZIP',async()=>{const {entries}=await collect(api(messages(2)),folder,opts);assert(entries.every(e=>e.path.split('/').every(x=>bytes(x).length<=255)),'filename too long');for(const e of entries)assert(await sha256(e.data)===e.sha256,'bad hash');downloadUrl=URL.createObjectURL(makeZip(entries));const a=document.createElement('a');a.textContent='Download long-Unicode test ZIP';a.href=downloadUrl;a.download='MailExport_Task8_Unicode_Test.zip';a.className='download';$('download').append(a)});
 await check('1,000 messages',async()=>{const {manifest,entries}=await collect(api(messages(1000)),folder,opts);assert(manifest.messages===1000&&entries.length===1003,'wrong count');assert(makeZip(entries).size>0,'empty ZIP')});
 await check('1,001 messages rejected',()=>rejects(()=>collect(api(messages(1001)),folder,opts),/Collection limit exceeded/));
 await check('50 MiB payload ZIP',async()=>{const {entries}=await collect(api(messages(2),new Uint8Array(25*1024*1024)),folder,opts);assert(makeZip(entries).size>50*1024*1024,'wrong ZIP size')});
 await check('80 MiB rejected by 75 MiB cap',()=>rejects(()=>collect(api(messages(4),new Uint8Array(20*1024*1024)),folder,opts),/Export size limit exceeded/));
 await check('ASS-003 escaped transcript budget',async()=>{let calls=0;const mock=api(messages(4));await rejects(()=>collect(async(p,o)=>{if(p.includes('$select=body')){calls++;return {body:{contentType:'text',content:'&'.repeat(4*1024*1024)}}}return mock(p,o)},folder,{attachments:false,transcript:true}),/Transcript size limit exceeded/);assert(calls===1,'should stop after first body')});
 await check('Metadata page budget',()=>rejects(()=>collect(api([{...messages(1)[0],subject:'x'.repeat(3*1024*1024)}]),folder,opts),/Metadata page size limit exceeded/));
 await check('Cancellation between messages',async()=>{const c=new AbortController();await rejects(()=>collect(api(messages(2)),folder,{...opts,signal:c.signal,onProgress(){c.abort()}}),/aborted|cancel/i)});
 await check('429 retry and recovery (mock)',async()=>{let n=0;const mock=graphClient('synthetic',async()=>++n===1?new Response('',{status:429,headers:{'Retry-After':'0'}}):new Response('{"value":[]}'));assert((await mock('me/mailFolders')).value.length===0&&n===2,'retry failure')});
 $('status').textContent=passed+' passed / '+failed+' failed — '+(failed?'review failures':'all tests passed')+'.';$('run').disabled=false;
};
