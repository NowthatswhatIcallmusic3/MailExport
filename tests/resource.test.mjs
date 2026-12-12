import test from 'node:test';
import assert from 'node:assert/strict';
import {collect,folders,pages,graphClient,makeZip,bytes,escapeHtml,LIMITS} from '../app/core.js';
const MiB=1024*1024,folder={id:'fixture',name:'Synthetic resource fixture'};
const message=i=>({id:'m'+i,subject:'Fixture',sentDateTime:'2026-01-01'});
const fixture=(count,body,raw=bytes('MIME fixture'))=>{
 const calls=[];
 const api=async(p,opts={})=>{
  calls.push({p,limit:opts.limit});
  if(p.includes('/mailFolders/'))return {value:Array.from({length:count},(_,i)=>message(i))};
  if(p.endsWith('/$value'))return raw;
  if(p.includes('/attachments?'))return {value:[]};
  if(p.includes('$select=body'))return {body:{contentType:'text',content:body}};
  throw Error('Unexpected fixture path');
 };
 return {api,calls};
};
test('ASS-003 original expansion fixture rejects on first body; retry without transcript succeeds',async()=>{
 const {api,calls}=fixture(4,'&'.repeat(4*MiB));
 await assert.rejects(collect(api,folder,{attachments:false}),/Transcript size limit exceeded/);
 assert.equal(calls.filter(x=>x.p.includes('$select=body')).length,1);
 assert.equal(calls.filter(x=>x.p.endsWith('/$value')).length,1);
 const {entries,manifest}=await collect(api,folder,{attachments:false,transcript:false});
 assert.equal(manifest.messages,4);assert.ok(!entries.some(e=>e.path==='transcript.html'));
});
test('cumulative transcript cap applies across individually valid bodies',async()=>{
 const {api,calls}=fixture(5,'a'.repeat(6*MiB));
 await assert.rejects(collect(api,folder,{attachments:false}),/Transcript size limit exceeded/);
 assert.equal(calls.filter(x=>x.p.includes('$select=body')).length,3);
});
test('transcript per-body guard and explicit transport cap',async()=>{
 const {api,calls}=fixture(2,'x'.repeat(9*MiB));
 await assert.rejects(collect(api,folder,{attachments:false}),/Transcript body size limit exceeded/);
 assert.equal(calls.find(x=>x.p.includes('$select=body')).limit,LIMITS.bodyResponse);
});
test('chunk boundary preserves Unicode, markup escaping, transcript and hashes',async()=>{
 const body='a'.repeat(16383)+'😀<&\uD800X'.repeat(5000);
 const {api}=fixture(1,body);
 const {entries,manifest}=await collect(api,folder,{attachments:false});
 const data=entries.find(e=>e.path==='transcript.html').data;
 const decoded=new TextDecoder().decode(data);
 assert.ok(decoded.includes('<pre>'+new TextDecoder().decode(bytes(escapeHtml(body)))+'</pre>'));
 assert.equal(manifest.files.find(e=>e.path==='transcript.html').bytes,data.length);
});
test('metadata per-page and cumulative budgets reject before MIME retrieval',async()=>{
 let n=0;
 await assert.rejects(collect(async(p,o)=>{
  assert.ok(o.limit<=LIMITS.metadataPage);n++;
  return {value:[{...message(n),subject:'x'.repeat(3*MiB)}]};
 },folder),/Metadata page size limit/);
 assert.equal(n,1);
 n=0;const limits=[];
 await assert.rejects(collect(async(p,o)=>{
  limits.push(o.limit);n++;
  return {value:[{...message(n),subject:'x'.repeat(1500000)}],'@odata.nextLink':'https://graph.microsoft.com/v1.0/me/mailFolders/fixture/messages?page='+n};
 },folder),/Metadata size limit/);
 assert.equal(n,3);assert.ok(limits[2]<LIMITS.metadataPage);
});
test('metadata budget shared across folder traversal and attachment collections',async()=>{
 let n=0;
 await assert.rejects(folders(async()=>({value:[{id:'f'+(++n),displayName:'x'.repeat(1500000),childFolderCount:1}]})),/Metadata size limit/);
 n=0;let mimes=0;
 await assert.rejects(collect(async(p)=>{
  if(p.includes('/mailFolders/'))return {value:[message(0),message(1),message(2)]};
  if(p.endsWith('/$value')){mimes++;return bytes('MIME')}
  if(p.includes('/attachments?'))return {value:[{id:'a'+(++n),name:'x'.repeat(1500000),'@odata.type':'#microsoft.graph.referenceAttachment'}]};
  throw Error('Unexpected request');
 },folder,{transcript:false}),/Metadata size limit/);
 assert.equal(n,3);assert.equal(mimes,3);
});
test('50 MiB payload still succeeds; transcript reserves aggregate budget before next MIME',async()=>{
 const ok=fixture(2,'text',new Uint8Array(25*MiB));
 const {entries}=await collect(ok.api,folder,{attachments:false,transcript:false});
 assert.ok(makeZip(entries).size>50*MiB);
 const over=fixture(4,'x'.repeat(5*MiB),new Uint8Array(24*MiB));
 await assert.rejects(collect(over.api,folder,{attachments:false}),/Export size limit exceeded/);
 const raw=over.calls.filter(x=>x.p.endsWith('/$value'));
 assert.equal(raw.length,3);assert.ok(raw[2].limit<24*MiB);
});
test('transport enforces declared oversized metadata before parsing and cancels body',async()=>{
 let cancelled=false;
 const stream=new ReadableStream({start(c){c.enqueue(bytes('x'))},cancel(){cancelled=true}});
 const api=graphClient('fictional',async()=>new Response(stream,{headers:{'content-length':String(LIMITS.metadataPage+1)}}));
 await assert.rejects(pages(api,'me/mailFolders'),/Response exceeds size limit/);
 assert.equal(cancelled,true);
});
