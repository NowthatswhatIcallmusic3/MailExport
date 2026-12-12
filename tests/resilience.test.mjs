import test from 'node:test';
import assert from 'node:assert/strict';
import {writeFile} from 'node:fs/promises';
import {collect,folders,pages,graphClient,makeZip,bytes,LIMITS,sha256,safeName} from '../app/core.js';
import {verifyCallback} from '../app/auth.js';

const folder={id:'test',name:'Extended synthetic fixture',totalItemCount:3};
const message=(id,subject='Duplicate subject',date='2026-01-01T00:00:00Z')=>({id,subject,sentDateTime:date,receivedDateTime:date,internetMessageId:'<'+id+'@example.invalid>',conversationId:'thread',from:{emailAddress:{address:'sender@example.invalid'}},toRecipients:[],ccRecipients:[]});
const mail=(m)=>bytes('From: sender@example.invalid\r\nTo: recipient@example.invalid\r\nSubject: Test '+m.id+'\r\nMessage-ID: '+m.internetMessageId+'\r\nMIME-Version: 1.0\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nFictional fixture\r\n');
const fixture=(list,{atts=[],body='Fictional text',paginate=false}={})=>{
 let requests=[];
 const api=async(path,{signal}={})=>{
  signal?.throwIfAborted();requests.push(path);
  const u=new URL(path,'https://graph.microsoft.com/v1.0/'),p=u.pathname;
  if(p.endsWith('/messages')){
   if(paginate&&!u.searchParams.has('page'))return {value:list.slice(0,2),'@odata.nextLink':'https://graph.microsoft.com/v1.0/me/mailFolders/test/messages?page=2'};
   return {value:paginate?list.slice(2):list};
  }
  const m=list.find(m=>p.includes('/messages/'+encodeURIComponent(m.id)));
  if(!m)throw Error('unexpected path '+path);
  if(p.endsWith('/attachments'))return {value:m.id==='m1'?atts:[]};
  if(p.includes('/attachments/')&&p.endsWith('/$value'))return bytes('attachment bytes');
  if(p.endsWith('/$value'))return mail(m);
  return {body:{contentType:'text',content:body}};
 };
 return {api,requests};
};

test('empty folder: valid archive with zero message records',async()=>{
 const {api}=fixture([]);const {manifest,entries}=await collect(api,folder);
 assert.equal(manifest.messages,0);assert.equal(manifest.records.length,0);assert.equal(entries.length,4);
 assert.equal(new TextDecoder().decode(entries.find(x=>x.path==='index.csv').data).split('\r\n').filter(Boolean).length,1);
 assert.ok(makeZip(entries).size>0);
});
test('multipage message enumeration; duplicate subject, same timestamp, same thread stay individual',async()=>{
 const {api,requests}=fixture([message('m3'),message('m1'),message('m2')],{paginate:true});
 const {manifest,entries}=await collect(api,folder);
 assert.equal(manifest.messages,3);assert.deepEqual(manifest.records.map(r=>r.graphMessageId),['m1','m2','m3']);
 assert.equal(new Set(entries.map(e=>e.path)).size,entries.length);assert.ok(requests.some(p=>p.includes('page=2')));
});
test('nested folder discovery, duplicate folder IDs, and child-path selection',async()=>{
 const root={id:'parent',displayName:'Parent',childFolderCount:1,totalItemCount:2},child={id:'child',displayName:'Child',childFolderCount:0,totalItemCount:1};
 const list=await folders(async p=>({value:p.includes('/childFolders')?[child,child]:[root]}));
 assert.deepEqual(list.map(f=>f.name),['Parent','Parent / Child']);
});
test('duplicate message IDs fail closed',async()=>{
 const {api}=fixture([message('m1'),message('m1')]);
 await assert.rejects(collect(api,folder),/Duplicate message IDs/);
});
test('folder count is advisory: actual enumerated count is used',async()=>{
 const {api}=fixture([message('m1')]);const {manifest}=await collect(api,{...folder,totalItemCount:99});
 assert.equal(manifest.messages,1);
});
test('all four export option combinations retain required records',async()=>{
 for(const attachments of [true,false])for(const transcript of [true,false]){
  const {api,requests}=fixture([message('m1')],{atts:[{id:'a',name:'x.txt',size:16,'@odata.type':'#microsoft.graph.fileAttachment'}]});
  const {entries,manifest}=await collect(api,folder,{attachments,transcript});
  assert.equal(entries.length,4+Number(attachments)+Number(transcript));
  assert.equal(requests.some(p=>p.includes('/attachments')),attachments);
  assert.equal(requests.some(p=>p.includes('$select=body')),transcript);
  assert.deepEqual(manifest.options,{attachments,transcript});
 }
});
test('inline, attached-message and linked attachments; Unicode and duplicate name handling',async()=>{
 const atts=[{id:'a',name:'../東京🗺️.txt',isInline:true,size:99,'@odata.type':'#microsoft.graph.fileAttachment'},{id:'b',name:'../東京🗺️.txt',size:16,'@odata.type':'#microsoft.graph.fileAttachment'},{id:'c',name:'nested.eml',size:16,'@odata.type':'#microsoft.graph.itemAttachment'},{id:'d',name:'cloud-link',size:0,'@odata.type':'#microsoft.graph.referenceAttachment'}];
 const {api,requests}=fixture([message('m1','=HYPERLINK("evil")')],{atts,body:'<img src=x onerror=alert(1)>'});
 const {entries,manifest}=await collect(api,folder);
 const records=manifest.records[0].attachments;
 assert.equal(records.length,4);assert.equal(records[0].isInline,true);
 assert.notEqual(records[0].path,records[1].path);assert.match(records[0].path,/東京/);assert.ok(records[2].path.endsWith('.mime'));
 assert.equal(records[3].exportedBytes,null);assert.equal(records[3].status,'linked-not-downloaded');assert.equal(manifest.warnings.length,1);assert.ok(!requests.some(p=>p.includes('/attachments/d/')));
 const text=key=>new TextDecoder().decode(entries.find(x=>x.path===key).data);
 assert.ok(text('transcript.html').includes('&lt;img'));assert.ok(!text('transcript.html').includes('<img'));
 assert.ok(text('index.csv').includes("'=HYPERLINK"));
 await writeFile(new URL('./extended-export.zip',import.meta.url),new Uint8Array(await makeZip(entries).arrayBuffer()));
});
test('malformed collection and pagination loops fail closed',async()=>{
 await assert.rejects(pages(async()=>({unexpected:[]}), 'me/mailFolders'),/Unexpected Graph collection/);
 const next='https://graph.microsoft.com/v1.0/me/mailFolders?page=2';
 await assert.rejects(pages(async()=>({value:[],'@odata.nextLink':next}),next),/loop detected/);
 let count=0;await assert.rejects(pages(async()=>({value:[],'@odata.nextLink':'https://graph.microsoft.com/v1.0/me/mailFolders?page='+(++count)}),'me/mailFolders'),/limit or loop/);assert.equal(count,LIMITS.pages);
});
test('1000-message maximum accepted; 1001 rejected before retrieval',async()=>{
 const list=Array.from({length:1000},(_,i)=>message('m'+String(i).padStart(4,'0')));
 const {api}=fixture(list);
 const {manifest,entries}=await collect(api,folder,{attachments:false,transcript:false});
 assert.equal(manifest.messages,1000);assert.equal(entries.length,1003);
 const over=fixture([...list,message('extra')]);await assert.rejects(collect(over.api,folder),/Collection limit exceeded/);assert.equal(over.requests.length,1);
});
test('75 MiB aggregate cap rejects oversized exports without partial result',async()=>{
 const list=[message('m1'),message('m2'),message('m3'),message('m4')];const {api}=fixture(list);
 const payload=new Uint8Array(20*1024*1024);
 await assert.rejects(collect((p,o)=>p.endsWith('/$value')?payload:api(p,o),folder,{attachments:false,transcript:false}),/Export size limit exceeded/);
});
test('empty MIME, nontext body, missing attachment and broken API fail closed',async()=>{
 const {api}=fixture([message('m1')],{atts:[{id:'a',name:'x',size:2,'@odata.type':'#microsoft.graph.fileAttachment'}]});
 await assert.rejects(collect((p,o)=>p.endsWith('/$value')?bytes(''):api(p,o),folder),/Empty MIME/);
 await assert.rejects(collect((p,o)=>p.includes('$select=body')?{body:{contentType:'html',content:'<b>x</b>'}}:api(p,o),folder),/Unexpected transcript/);
 await assert.rejects(collect((p,o)=>p.includes('/attachments/a/')?Promise.reject(Error('missing attachment')):api(p,o),folder),/missing attachment/);
});
test('cancellation after first message stops further retrieval',async()=>{
 const c=new AbortController(),{api,requests}=fixture([message('m1'),message('m2')]);
 await assert.rejects(collect(api,folder,{signal:c.signal,onProgress:n=>{if(n===1)c.abort()}}),e=>e.name==='AbortError');
 assert.ok(!requests.some(p=>p.includes('/messages/m2/')));
});
test('429/503/504 recover with bounded retries; fourth failure stops',async()=>{
 const statuses=[429,503,504,200];let calls=0;
 const api=graphClient('dummy',async()=>{const s=statuses[calls++];return new Response(s===200?'{"value":[]}':'',{status:s,headers:{'Retry-After':'0'}})});
 assert.deepEqual(await api('me/mailFolders'),{value:[]});assert.equal(calls,4);
 calls=0;const bad=graphClient('dummy',async()=>{calls++;return new Response('',{status:503,headers:{'Retry-After':'0'}})});
 await assert.rejects(bad('me/mailFolders'),/HTTP 503/);assert.equal(calls,4);
});
test('long Retry-After fails without another request; cancel interrupts waiting',async()=>{
 let calls=0;const api=graphClient('dummy',async()=>{calls++;return new Response('',{status:429,headers:{'Retry-After':'61'}})});
 await assert.rejects(api('me/mailFolders'),/longer retry delay/);assert.equal(calls,1);
 const c=new AbortController();const waiting=graphClient('dummy',async()=>new Response('',{status:429,headers:{'Retry-After':'10'}}));
 const pending=waiting('me/mailFolders',{signal:c.signal});setTimeout(()=>c.abort(),30);
 await assert.rejects(pending,e=>e.name==='AbortError');
});
test('401/403/404 are not retried; network failures propagate',async()=>{
 for(const status of [401,403,404]){let calls=0;const api=graphClient('dummy',async()=>{calls++;return new Response('',{status})});await assert.rejects(api('me/mailFolders'),new RegExp('HTTP '+status));assert.equal(calls,1);}
 await assert.rejects(graphClient('dummy',async()=>{throw Error('offline')})('me/mailFolders'),/offline/);
});
test('streaming response limit without Content-Length',async()=>{
 let cancelled=false;
 const stream=new ReadableStream({start(c){c.enqueue(new Uint8Array(8));c.enqueue(new Uint8Array(8))},cancel(){cancelled=true}});
 await assert.rejects(graphClient('dummy',async()=>new Response(stream))('me/messages/m1/$value',{raw:true,limit:10}),/size limit/);assert.equal(cancelled,true);
});
test('expired or mismatched OAuth records, malformed code, denial',()=>{
 const r={clientId:'12345678-1234-1234-1234-123456789abc',state:'correct',verifier:'a'.repeat(43),created:1000,redirect:'http://localhost:8765/'};
 const q=new URLSearchParams('state=correct&code=synthetic');
 assert.throws(()=>verifyCallback(q,r,r.redirect,601001),/expired/);assert.throws(()=>verifyCallback(q,r,'https://wrong.invalid/',1001),/expired/);
 assert.throws(()=>verifyCallback(q,null,r.redirect,1001),/expired/);assert.throws(()=>verifyCallback(new URLSearchParams('state=correct&error=access_denied'),r,r.redirect,1001),/declined/);
});

test('long UTF-8 names remain extractable and distinct; no split surrogate',async()=>{
 const subject='界'.repeat(100)+'🗺️';
 const atts=[{id:'a',name:'🗺️'.repeat(100)+'.txt',size:16,'@odata.type':'#microsoft.graph.fileAttachment'}];
 const {api}=fixture([message('m1',subject),message('m2',subject)],{atts});
 const {entries}=await collect(api,folder);
 for(const e of entries)for(const component of e.path.split('/'))assert.ok(bytes(component).length<=255);
 assert.equal(new Set(entries.map(e=>e.path)).size,entries.length);
 assert.ok(!safeName('😀'.repeat(100)).includes('�'));assert.ok(bytes(safeName('😀'.repeat(100))).length<=100);
 await writeFile(new URL('./long-names-export.zip',import.meta.url),new Uint8Array(await makeZip(entries).arrayBuffer()));
});
