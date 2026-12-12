import assert from 'node:assert/strict';
import {collect, LIMITS, APP_VERSION} from '../app/core.js';
const MiB=1024*1024,body='&'.repeat(4*MiB),N=4;
let calls=0,peak=0;
const mem=()=>{peak=Math.max(peak,process.memoryUsage().rss)};
mem();const initial=peak;
const api=async p=>{
 mem();
 if(p.includes('/messages?'))return {value:Array.from({length:N},(_,i)=>({id:String(i),subject:'fixture',sentDateTime:'2026-01-01'}))};
 if(p.endsWith('/$value'))return new Uint8Array([65]);
 if(p.endsWith('?$select=body')){calls++;return {body:{contentType:'text',content:body}};}
 throw Error('Unexpected mock path');
};
let err;
try{await collect(api,{id:'fixture',name:'fixture'},{attachments:false,transcript:true,onProgress:mem});}catch(e){err=e;}
mem();assert.match(err?.message??'',/Transcript size limit exceeded/);assert.equal(calls,1);
console.log(JSON.stringify({version:APP_VERSION,fixture:'4 messages, 4 MiB text each, ampersand escaping expands 5x',bodyCalls:calls,possibleEscapedBodyBytes:N*body.length*5,cap:LIMITS.bytes,transcriptCap:LIMITS.transcript,initialRSS:initial,sampledPeakRSS:peak,outcome:'rejected on first body, no archive returned'},null,2));
