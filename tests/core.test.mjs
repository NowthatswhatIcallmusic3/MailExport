import test from 'node:test';
import assert from 'node:assert/strict';
import {writeFile} from 'node:fs/promises';
import {safeName,csvCell,escapeHtml,graphURL,graphClient,pages,folders,collect,makeZip,sha256,crc32,bytes} from '../app/core.js';
import {demoAPI} from '../app/demo.js';
import {verifyCallback} from '../app/auth.js';
test('unsafe filenames neutralized',()=>{assert.equal(safeName('../foo\\bar?.pdf'),'_foo_bar_.pdf');assert.equal(safeName('CON'),'_CON');assert.equal(safeName('...'),'untitled');assert.ok(!safeName('abc\u202e.pdf').includes('\u202e'));});
test('CSV formula injection and HTML escaping',()=>{assert.equal(csvCell('=HYPERLINK("bad")'),'"\'=HYPERLINK(""bad"")"');assert.equal(csvCell('  +cmd'),'"\'  +cmd"');assert.equal(escapeHtml('<script>&"'), '&lt;script&gt;&amp;&quot;');});
test('Graph URL allowlist',()=>{assert.equal(graphURL('me/mailFolders'),'https://graph.microsoft.com/v1.0/me/mailFolders');for(const u of ['https://evil.invalid/v1.0/me/mailFolders','https://graph.microsoft.com.evil.invalid/v1.0/me/mailFolders','https://graph.microsoft.com/v1.0/users/x','https://user@graph.microsoft.com/v1.0/me/x'])assert.throws(()=>graphURL(u));});
test('Graph retry and read-only transport',async()=>{let calls=0;const api=graphClient('dummy',async (url,o)=>{assert.equal(o.method,'GET');assert.equal(o.redirect,'error');assert.equal(o.credentials,'omit');assert.equal(o.headers.Authorization,'Bearer dummy');calls++;return calls===1?new Response('',{status:429,headers:{'Retry-After':'0'}}):new Response('{"value":[]}');});assert.deepEqual(await api('me/mailFolders'),{value:[]});assert.equal(calls,2);});
test('Graph size guard',async()=>{const api=graphClient('dummy',async()=>new Response('12345'));await assert.rejects(api('me/messages/x/$value',{raw:true,limit:4}),/size limit/);});
test('paging and malicious next link rejection',async()=>{assert.deepEqual(await pages(async p=>p==='me/mailFolders'?{value:[1],'@odata.nextLink':'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=1'}:{value:[2]},'me/mailFolders'),[1,2]);await assert.rejects(pages(async()=>({value:[],'@odata.nextLink':'https://evil.invalid/'}),'me/mailFolders'),/refused/);await assert.rejects(pages(async()=>({value:[1,2]}),'me/mailFolders',undefined,1),/limit/);});
test('PKCE callback validation',()=>{const rec={clientId:'12345678-1234-1234-1234-123456789abc',state:'correct',verifier:'a'.repeat(43),created:1000,redirect:'https://example.invalid/'};const q=new URLSearchParams('state=correct&code=abc');assert.equal(verifyCallback(q,rec,rec.redirect,1001).code,'abc');for(const bad of ['state=wrong&code=x','state=correct&state=correct&code=x','state=correct&code=x&code=y','state=correct&error=access_denied'])assert.throws(()=>verifyCallback(new URLSearchParams(bad),rec,rec.redirect,1001));assert.throws(()=>verifyCallback(q,rec,rec.redirect,601001));});
test('demo export preserves EML, attachment, transcript, index and hashes',async()=>{const [folder]=await folders(demoAPI);const {entries,manifest}=await collect(demoAPI,folder);assert.equal(manifest.messages,2);assert.equal(manifest.appVersion,'0.1.7');assert.equal(manifest.schemaVersion,'1.0');assert.equal(manifest.records[0].attachments[0].graphReportedSizeBytes,12);assert.equal(manifest.records[0].attachments[0].exportedBytes,12);assert.equal(manifest.warnings.length,0);assert.equal(entries.length,7);for(const e of entries)assert.equal(e.sha256,await sha256(e.data));assert.ok(entries.some(e=>e.path==='attachments/M0001/001_sample.txt'));await writeFile(new URL('./demo-export.zip',import.meta.url),new Uint8Array(await makeZip(entries).arrayBuffer()));});
test('attachment link warning is explicit; malformed HTML cannot execute',async()=>{const folder={id:'demo',name:'test'};const api=async (p,o)=>p.endsWith('/attachments')||p.includes('/attachments?')?{value:[{id:'a',name:'link', '@odata.type':'#microsoft.graph.referenceAttachment'}]}:p.endsWith('?$select=body')?{body:{contentType:'text',content:'<img src=x onerror=alert(1)>'}}:demoAPI(p,o);const {entries,manifest}=await collect(api,folder);assert.equal(manifest.warnings.length,2);for(const r of manifest.records)assert.equal(r.attachments[0].exportedBytes,null);const html=new TextDecoder().decode(entries.find(e=>e.path==='transcript.html').data);assert.ok(html.includes('&lt;img'));assert.ok(!html.includes('<img'));});
test('cancellation and failure do not produce archive',async()=>{const c=new AbortController();c.abort();await assert.rejects(collect(demoAPI,{id:'demo',name:'test'},{signal:c.signal}));await assert.rejects(collect(async(p,o)=>{if(p.endsWith('/$value'))throw Error('failure');return demoAPI(p,o);},{id:'demo',name:'test'}),/failure/);});
test('ZIP path guard and CRC32 standard vector',()=>{assert.throws(()=>makeZip([{path:'../bad',data:bytes('x')}]));assert.equal(crc32(bytes('123456789')),0xcbf43926);});

test('reported size differs from actual payload; missing size stays explicit',async()=>{
 const [folder]=await folders(demoAPI);
 for(const size of [545,undefined,0]){
 const api=async (p,o)=>{
 const result=await demoAPI(p,o);
 if(p.includes('/attachments?'))return {value:result.value.map(a=>({...a,size}))};
 return result;
 };
 const {manifest,entries}=await collect(api,folder);
 const a=manifest.records[0].attachments[0];
 assert.equal(a.graphReportedSizeBytes,size??null);
 assert.equal(a.exportedBytes,12);
 assert.equal(a.exportedBytes,entries.find(e=>e.path===a.path).data.byteLength);
 assert.equal(a.exportedBytes,manifest.files.find(e=>e.path===a.path).bytes);
 assert.equal(a.sha256,manifest.files.find(e=>e.path===a.path).sha256);
 assert.equal('size' in a,false);
 }
});

test('ASS-005 fullwidth CSV formula starters neutralized without replacing field text',()=>{
  for(const c of ['＝','＋','－','＠','=','+','-','@']){
    for(const prefix of ['', '  ', '\uFEFF', '\u3000']) {
      const value=prefix+c+'1+2';
      assert.equal(csvCell(value),'"'+"'"+value+'"');
    }
  }
  for(const c of ['\x00','\t','\r','\n'])assert.equal(csvCell(c+'abc'),'"'+"'"+c+'abc"');
  assert.equal(csvCell('界＝subject'),'"界＝subject"');
  const quoted='＝foo,"bar"';
  assert.equal(csvCell(quoted),'"'+"'"+quoted.replace(/"/g,'""')+'"');
});
