const enc = new TextEncoder();
export const APP_VERSION = '0.1.6';
export const MANIFEST_SCHEMA_VERSION = '1.0';
export const LIMITS = Object.freeze({files:12000, bytes:75*1024*1024, messages:1000, response:25*1024*1024, pages:200, metadata:4*1024*1024, metadataPage:2*1024*1024, bodyResponse:8*1024*1024, transcript:16*1024*1024});
export const GRAPH = 'https://graph.microsoft.com/v1.0/';
export const bytes = x => typeof x === 'string' ? enc.encode(x) : new Uint8Array(x);
// Bound each generated name by UTF-8 bytes, not JavaScript UTF-16 code units.
export const safeName = (s,max=100) => {
  const cleaned=String(s??'').normalize('NFKC').replace(/[\x00-\x1f\x7f-\x9f\u202a-\u202e\u2066-\u2069<>:"/\\|?*]/g,'_').trim().replace(/^\.+|[. ]+$/g,'');
  const reserved=/^(con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/i;
  const source=reserved.test(cleaned)?'_'+cleaned:cleaned;
  let result='',size=0;
  for(const c of source){const n=enc.encode(c).length;if(size+n>max)break;result+=c;size+=n;}
  return result.replace(/[. ]+$/g,'')||'untitled';
};
export const escapeHtml = s => String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
export const csvCell = s => {let v=String(s??'');if(/^[\s\uFEFF]*[=+@＝＋＠－-]|^[\t\r\n\x00]/.test(v))v="'"+v;return '"'+v.replace(/"/g,'""')+'"';};
export const csv = rows => rows.map(r=>r.map(csvCell).join(',')).join('\r\n')+'\r\n';
const viewBytes = x => x instanceof Uint8Array ? x : bytes(x);
export const sha256 = async data => Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',viewBytes(data))),b=>b.toString(16).padStart(2,'0')).join('');
export function graphURL(path){
  const u=new URL(path,GRAPH);
  if(u.origin!=='https://graph.microsoft.com'||!u.pathname.startsWith('/v1.0/me/')||u.username||u.password||u.hash)throw Error('Unexpected Graph endpoint; request refused.');
  return u.href;
}
const delay=(ms,signal)=>new Promise((resolve,reject)=>{
  if(signal?.aborted)return reject(new DOMException('Cancelled','AbortError'));
  const done=()=>{signal?.removeEventListener('abort',abort);resolve();};
  const timer=setTimeout(done,ms);
  function abort(){clearTimeout(timer);reject(new DOMException('Cancelled','AbortError'));}
  signal?.addEventListener('abort',abort,{once:true});
});
async function boundedBody(r,limit){
  if(Number(r.headers.get('content-length'))>limit){await r.body?.cancel().catch(()=>{});throw Error('Response exceeds size limit.');}
  const reader=r.body?.getReader();if(!reader)throw Error('Missing response body.');
  let chunks=[],n=0;
  try{while(true){const {value,done}=await reader.read();if(done)break;n+=value.length;if(n>limit)throw Error('Response exceeds size limit.');chunks.push(value);}}
  catch(e){await reader.cancel().catch(()=>{});throw e;}
  const out=new Uint8Array(n);let off=0;for(const b of chunks){out.set(b,off);off+=b.length;}return out;
}
export function graphClient(token,fetcher=fetch){
  return async (path,{raw=false,signal,limit=LIMITS.response}={})=>{
    const url=graphURL(path);
    for(let i=0;i<4;i++){
      const r=await fetcher(url,{method:'GET',headers:{Authorization:'Bearer '+token,Prefer:'outlook.body-content-type="text"'},credentials:'omit',redirect:'error',cache:'no-store',referrerPolicy:'no-referrer',signal:signal?AbortSignal.any([signal,AbortSignal.timeout(90000)]):AbortSignal.timeout(90000)});
      if([429,503,504].includes(r.status)&&i<3){const h=r.headers.get('Retry-After');const wait=h===null||!Number.isFinite(Number(h))?2**i:Math.max(0,Number(h));await r.body?.cancel().catch(()=>{});if(wait>60)throw Error('Microsoft requested a longer retry delay. Retry later.');await delay(wait*1000,signal);continue;}
      if(!r.ok){await r.body?.cancel().catch(()=>{});throw Error('Microsoft Graph request failed (HTTP '+r.status+').');}
      const body=await boundedBody(r,limit);return raw?body:JSON.parse(new TextDecoder().decode(body));
    }
    throw Error('Retry limit reached.');
  };
}

// Budget bytes, not claimed Graph sizes. Each temporary text transformation is bounded
// to 16K UTF-16 units, preserving surrogate pairs at chunk boundaries.
function* textChunks(value){
  const s=String(value??'');
  for(let start=0;start<s.length;){
    let end=Math.min(start+16384,s.length);
    if(end<s.length&&s.charCodeAt(end-1)>=0xd800&&s.charCodeAt(end-1)<=0xdbff)end--;
    yield s.slice(start,end);start=end;
  }
}
function utf8Size(value){let n=0;for(const part of textChunks(value))n+=enc.encode(part).length;return n;}
function metadataBudget(){
  let used=0;
  return {
    remaining:()=>LIMITS.metadata-used,
    charge(value){
      const n=utf8Size(value);
      if(n>LIMITS.metadata-used)throw Error('Metadata size limit exceeded; choose a smaller folder.');
      used+=n;
    }
  };
}
export async function pages(api,path,signal,max=LIMITS.messages,budget=metadataBudget()){
  let next=path, list=[],seen=new Set();
  for(let i=0;next;i++){
    if(i>=LIMITS.pages||seen.has(next))throw Error('Pagination limit or loop detected.');
    signal?.throwIfAborted();budget.charge(next);seen.add(next);
    const data=await api(next,{signal,limit:Math.min(LIMITS.metadataPage,budget.remaining())});
    if(!Array.isArray(data.value))throw Error('Unexpected Graph collection.');
    if(data.value.length>max-list.length)throw Error('Collection limit exceeded; choose a smaller folder.');
    // Per-page transport is capped before JSON parsing; charge retained metadata before appending.
    const serialized=JSON.stringify(data);
    if(utf8Size(serialized)>LIMITS.metadataPage)throw Error('Metadata page size limit exceeded; choose a smaller folder.');
    budget.charge(serialized);
    list.push(...data.value);
    next=data['@odata.nextLink'];if(next)graphURL(next);
  }return list;
}
const id=s=>encodeURIComponent(String(s));
export async function folders(api,signal){
  const budget=metadataBudget(),results=[],queue=[{prefix:'',path:'me/mailFolders?$top=100&$select=id,displayName,childFolderCount,totalItemCount'}],visited=new Set();
  while(queue.length){const {prefix,path}=queue.shift();for(const f of await pages(api,path,signal,1000,budget)){
    if(visited.has(f.id))continue;visited.add(f.id);if(visited.size>1000)throw Error('Too many folders.');
    const name=prefix+f.displayName;budget.charge(name);results.push({...f,name});if(f.childFolderCount>0)queue.push({prefix:name+' / ',path:'me/mailFolders/'+id(f.id)+'/childFolders?$top=100&$select=id,displayName,childFolderCount,totalItemCount'});
  }}return results.sort((a,b)=>a.name.localeCompare(b.name));
}
const TRANSCRIPT_HEADER='<!doctype html><html lang="en"><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\'"><title>Correspondence transcript</title><style>body{font:16px system-ui;margin:2rem;color:#111}pre{white-space:pre-wrap;overflow-wrap:anywhere;font:inherit}article{border-top:1px solid #aaa;padding:1rem 0;break-inside:auto}h2{font-size:1.1rem}@media print{body{margin:0}}</style><h1>Correspondence transcript</h1><p>Derived text view. Refer to exported EML records for full message and attachments.</p>';
const address=a=>a?.emailAddress?.address||'';
const addresses=a=>(a||[]).map(address).join('; ');
export async function collect(api,folder,{attachments=true,transcript=true,signal,onProgress=()=>{}}={}){
  const budget=metadataBudget();budget.charge(JSON.stringify(folder));
  const list=await pages(api,'me/mailFolders/'+id(folder.id)+'/messages?$top=100&$select=id,subject,sentDateTime,receivedDateTime,from,toRecipients,ccRecipients,internetMessageId,hasAttachments,conversationId',signal,LIMITS.messages,budget);
  if(new Set(list.map(m=>m.id)).size!==list.length)throw Error('Duplicate message IDs; folder may have changed. Retry.');
  list.sort((a,b)=>String(a.sentDateTime||a.receivedDateTime||'').localeCompare(String(b.sentDateTime||b.receivedDateTime||''))||String(a.id).localeCompare(String(b.id)));
  const entries=[],warnings=[],records=[],rows=[['ID','Sent (UTC)','Received (UTC)','From','To','Cc','Subject','Internet message ID','EML file','SHA-256']];
  let size=0,transcriptBytes=0,attachmentRecords=0;
  const transcriptParts=[];
  const sizeError=()=>Error('Export size limit exceeded; choose a smaller folder or omit separate attachment copies.');
  const remaining=()=>LIMITS.bytes-size-transcriptBytes;
  const add=async(path,data)=>{
    signal?.throwIfAborted();
    const n=typeof data==='string'?utf8Size(data):data.byteLength;
    if(n>remaining()||entries.length>=LIMITS.files)throw sizeError();
    const b=viewBytes(data);size+=b.length;
    entries.push({path,data:b,sha256:await sha256(b)});return entries.at(-1).sha256;
  };
  const rawOptions=()=>({raw:true,signal,limit:Math.min(LIMITS.response,remaining())});
  // Avoid whole-body regex replacement and concatenation: account for escaped UTF-8
  // chunks before retaining them. The transcript has its own cap within total payload.
  const appendTranscript=(value,escaped=false)=>{
    for(const part of textChunks(value)){
      signal?.throwIfAborted();
      const b=enc.encode(escaped?escapeHtml(part):part);
      if(b.length>LIMITS.transcript-transcriptBytes)throw Error('Transcript size limit exceeded; choose a smaller folder or disable transcript.');
      if(b.length>remaining())throw sizeError();
      transcriptParts.push(b);transcriptBytes+=b.length;
    }
  };
  if(transcript)appendTranscript(TRANSCRIPT_HEADER);
  for(let i=0;i<list.length;i++){
    signal?.throwIfAborted();const m=list[i], no='M'+String(i+1).padStart(4,'0'),date=(m.sentDateTime||m.receivedDateTime||'undated').slice(0,10),path='emails/'+no+'_'+safeName(date)+'_'+safeName(m.subject)+'.eml';
    const base='me/messages/'+id(m.id);const mime=await api(base+'/$value',rawOptions());if(!mime.length)throw Error('Empty MIME export; retry.');
    const hash=await add(path,mime);
    rows.push([no,m.sentDateTime,m.receivedDateTime,address(m.from),addresses(m.toRecipients),addresses(m.ccRecipients),m.subject,m.internetMessageId,path,hash]);
    const record={id:no,graphMessageId:m.id,internetMessageId:m.internetMessageId,conversationId:m.conversationId,eml:path,attachments:[]};
    records.push(record);
    if(attachments){
      const atts=await pages(api,base+'/attachments?$top=100&$select=id,name,size,isInline,contentType',signal,1000,budget);
      if(atts.length>LIMITS.files-attachmentRecords)throw Error('Attachment record limit exceeded; choose a smaller folder.');
      attachmentRecords+=atts.length;
      for(let j=0;j<atts.length;j++){
        const a=atts[j],type=a['@odata.type'],ap='attachments/'+no+'/'+String(j+1).padStart(3,'0')+'_'+safeName(a.name);
        const rec={name:a.name,type,isInline:a.isInline,graphReportedSizeBytes:a.size??null,exportedBytes:null};
        record.attachments.push(rec);
        if(type==='#microsoft.graph.referenceAttachment'){rec.status='linked-not-downloaded';warnings.push(no+': linked attachment not downloaded: '+a.name);continue;}
        const ext=type==='#microsoft.graph.itemAttachment'?'.mime':'';
        const content=await api(base+'/attachments/'+id(a.id)+'/$value',rawOptions());
        rec.path=ap+ext;rec.sha256=await add(rec.path,content);rec.exportedBytes=content.byteLength;rec.status='exported';
      }
    }
    if(transcript){
      const detail=await api(base+'?$select=body',{signal,limit:LIMITS.bodyResponse});
      if(detail.body?.contentType?.toLowerCase()!=='text'||typeof detail.body.content!=='string')throw Error('Unexpected transcript format; retry with transcript disabled.');
      // Mock APIs may bypass the transport guard; retain the same body bound.
      if(utf8Size(detail.body.content)>LIMITS.bodyResponse)throw Error('Transcript body size limit exceeded; disable transcript or choose a smaller folder.');
      for(const [value,escaped] of [
        ['<article><h2>'+no+' — ',false],[m.subject,true],['</h2><p>Sent: ',false],[m.sentDateTime,true],
        ['<br>Received: ',false],[m.receivedDateTime,true],['<br>From: ',false],[address(m.from),true],
        ['<br>To: ',false],[addresses(m.toRecipients),true],['<br>Cc: ',false],[addresses(m.ccRecipients),true],
        ['</p><pre>',false],[detail.body.content,true],['</pre></article>',false]
      ])appendTranscript(value,escaped);
    }
    onProgress(i+1,list.length);
  }
  await add('index.csv',csv(rows));
  if(transcript){
    appendTranscript('</html>');
    const data=new Uint8Array(transcriptBytes);let offset=0;
    for(const part of transcriptParts){data.set(part,offset);offset+=part.length;}
    transcriptParts.length=0;transcriptBytes=0;
    await add('transcript.html',data);
  }
  const manifest={appVersion:APP_VERSION,schemaVersion:MANIFEST_SCHEMA_VERSION,exportedAt:new Date().toISOString(),folder:folder.name,folderId:folder.id,messages:list.length,options:{attachments,transcript},warnings,records,files:entries.map(({path,sha256,data})=>({path,sha256,bytes:data.length}))};
  await add('manifest.json',JSON.stringify(manifest,null,2));
  await add('SHA256SUMS.txt',entries.map(x=>x.sha256+'  '+x.path).join('\n')+'\n');
  return {entries,manifest};
}
const table=Uint32Array.from({length:256},(_,n)=>{for(let k=0;k<8;k++)n=n&1?0xedb88320^(n>>>1):n>>>1;return n>>>0;});
export function crc32(b){let n=0xffffffff;for(const x of b)n=table[(n^x)&255]^(n>>>8);return (n^0xffffffff)>>>0;}
// ZIP32, UTF-8 filenames, STORE method. No external libraries or compression.
export function makeZip(entries){
  const local=[],central=[];let offset=0,total=0;
  for(const {path,data} of entries){
    if(path.split('/').some(p=>!p||p==='..'||p==='.')||path.includes('\\')||path.startsWith('/'))throw Error('Unsafe ZIP path.');
    const name=bytes(path),b=viewBytes(data),crc=crc32(b),l=new Uint8Array(30+name.length),c=new Uint8Array(46+name.length),lv=new DataView(l.buffer),cv=new DataView(c.buffer);
    const u16=(v,p,x)=>v.setUint16(p,x,true),u32=(v,p,x)=>v.setUint32(p,x,true);
    u32(lv,0,0x04034b50);u16(lv,4,20);u16(lv,6,0x800);u16(lv,12,33);u32(lv,14,crc);u32(lv,18,b.length);u32(lv,22,b.length);u16(lv,26,name.length);l.set(name,30);
    u32(cv,0,0x02014b50);u16(cv,4,20);u16(cv,6,20);u16(cv,8,0x800);u16(cv,14,33);u32(cv,16,crc);u32(cv,20,b.length);u32(cv,24,b.length);u16(cv,28,name.length);u32(cv,42,offset);c.set(name,46);
    local.push(l,b);central.push(c);offset+=l.length+b.length;total+=c.length;
    if(offset+total>0xffffffff||entries.length>65535)throw Error('ZIP32 limit exceeded.');
  }
  const end=new Uint8Array(22),v=new DataView(end.buffer);v.setUint32(0,0x06054b50,true);v.setUint16(8,entries.length,true);v.setUint16(10,entries.length,true);v.setUint32(12,total,true);v.setUint32(16,offset,true);
  return new Blob([...local,...central,end],{type:'application/zip'});
}
