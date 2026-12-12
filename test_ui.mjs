import test from 'node:test';
import assert from 'node:assert/strict';
class Element{
 constructor(){this.disabled=false;this.value='';this.textContent='';this.attrs={};this.classes=new Set();this.classList={toggle:(n,v)=>v?this.classes.add(n):this.classes.delete(n)};this.handlers={};this.children=[];this.checked=true;}
 setAttribute(k,v){this.attrs[k]=v;}
 getAttribute(k){return this.attrs[k];}
 focus(){this.focused=true;}
 addEventListener(k,f){this.handlers[k]=f;}
 replaceChildren(...c){this.children=c;this.value=c[0]?.value??'';}
 append(c){this.children.push(c);}
}
const ids=['signin','demo','client','disconnect','folder','export','cancel','download','progress','connection','status','redirect','folder-info','attachments','transcript','client-error','app-version'];
const elements=Object.fromEntries(ids.map(id=>[id,new Element()]));
globalThis.document={getElementById:id=>elements[id],createElement:()=>new Element()};
globalThis.Option=class{constructor(text,value){this.text=text;this.value=value;}};
globalThis.location={origin:'http://localhost:8765',pathname:'/',search:''};
globalThis.window={addEventListener(){}};
let network=0;
globalThis.fetch=async()=>{network++;throw Error('unexpected network');};
await import('./app/app.js');
await new Promise(r=>setTimeout(r,0));
test('disconnected -> sample -> export -> disconnected; explicit mode change',async()=>{
 const e=elements;
 assert.equal(e.signin.disabled,false);assert.equal(e.demo.disabled,false);
 assert.equal(e.signin.attrs['aria-pressed'],'false');
 assert.match(e['app-version'].textContent,/v0.1.6/);
 const originalStatus=e.status.textContent;
 for(const value of ['', 'not-a-uuid']){e.client.value=value;await e.signin.handlers.click();assert.match(e['client-error'].textContent,/valid application client ID/);assert.equal(e.client.attrs['aria-invalid'],'true');assert.equal(e.client.focused,true);assert.equal(e.status.textContent,originalStatus);assert.equal(e.signin.disabled,false);assert.equal(network,0);}
 e.client.value='12345678-1234-1234-1234-123456789abc';e.client.handlers.input();assert.equal(e['client-error'].textContent,'');assert.equal(e.client.attrs['aria-invalid'],'false');
 await e.demo.handlers.click();
 assert.equal(e.connection.textContent,'Sample data mode — no mailbox access.');
 assert.equal(e.demo.attrs['aria-pressed'],'true');assert.equal(e.signin.attrs['aria-pressed'],'false');
 assert.ok(e.demo.classes.has('is-active'));assert.ok(e.signin.classes.has('secondary'));
 assert.equal(e.signin.disabled,true);assert.equal(e.demo.disabled,true);assert.equal(e.client.disabled,true);assert.equal(e.disconnect.disabled,false);
 await e.signin.handlers.click();assert.equal(network,0);
 e.folder.value='1';e.folder.handlers.change();assert.equal(e.export.disabled,false);assert.match(e['folder-info'].textContent,/Folder reports 2 items/);
 await e.export.handlers.click();assert.match(e.status.textContent,/Ready: 2 messages, 7 files/);assert.equal(e.download.children.length,1);assert.equal(network,0);
 e.disconnect.handlers.click();assert.equal(e.connection.textContent,'Not connected.');
 assert.equal(e.demo.attrs['aria-pressed'],'false');assert.equal(e.signin.disabled,false);assert.equal(e.client.disabled,false);assert.equal(e.export.disabled,true);assert.equal(e.download.children.length,0);assert.match(e['folder-info'].textContent,/Individual messages/);assert.doesNotMatch(e['folder-info'].textContent,/Folder reports/);
});

const callbackRecord={clientId:'12345678-1234-1234-1234-123456789abc',state:'test-state',verifier:'a'.repeat(43),created:Date.now(),redirect:'http://localhost:8765/'};
async function callback(query, suffix, fetcher){
 for(const id of ids)elements[id]=new Element();
 elements.status.textContent='Ready when you are.';
 globalThis.location.search=query;
 globalThis.history={replaceState(){globalThis.location.search='';}};
 globalThis.sessionStorage={getItem:()=>JSON.stringify(callbackRecord),removeItem(){}};
 globalThis.fetch=fetcher;
 await import('./app/app.js?'+suffix);
 for(let i=0;i<100&&!/^(Connected to Microsoft|Sign-in not completed|Could not load folders)/.test(elements.connection.textContent);i++)await new Promise(r=>setTimeout(r,5));
}
test('denied callback shows sign-in feedback without token exchange',async()=>{
 await callback('?state=test-state&error=access_denied','denied',async()=>{throw Error('Unexpected fetch');});
 assert.match(elements.connection.textContent,/Sign-in not completed.*authorization declined/);
 assert.equal(elements.status.textContent,'Ready when you are.');
 assert.equal(elements.export.disabled,true);
 assert.equal(elements.folder.disabled,true);
});
test('mock Microsoft mode resets folder helper and controls on disconnect',async()=>{
 let calls=0;
 await callback('?state=test-state&code=synthetic','success',async(url,options)=>{
 calls++;
 if(url.includes('/token'))return Response.json({access_token:'synthetic-not-a-real-token',token_type:'Bearer',expires_in:3600,scope:'Mail.Read'});
 assert.equal(options.method,'GET');
 assert.match(url,/graph.microsoft.com/);
 return Response.json({value:[{id:'inbox',displayName:'Synthetic inbox',totalItemCount:5,childFolderCount:0}]});
 });
 const e=elements;
 assert.equal(calls,2);
 assert.equal(e.connection.textContent,'Connected to Microsoft (read only).');
 assert.equal(e.signin.attrs['aria-pressed'],'true');
 e.folder.value='1';e.folder.handlers.change();
 assert.match(e['folder-info'].textContent,/Folder reports 5 items/);
 e.disconnect.handlers.click();
 assert.match(e.connection.textContent,/Disconnected locally/);
 assert.match(e['folder-info'].textContent,/Individual messages/);
 assert.equal(e.folder.disabled,true);
 assert.equal(e.export.disabled,true);
 assert.equal(e.signin.disabled,false);
});

test('changed export choices revoke old download and require new archive',async()=>{
 const e=elements;
 await e.demo.handlers.click();
 e.folder.value='1';e.folder.handlers.change();
 const pending=e.export.handlers.click();
 assert.equal(e.attachments.disabled,true);assert.equal(e.transcript.disabled,true);
 await pending;
 assert.equal(e.attachments.disabled,false);
 assert.equal(e.download.children.length,1);
 e.attachments.checked=false;e.attachments.handlers.change();
 assert.equal(e.download.children.length,0);assert.equal(e.progress.value,0);
 assert.match(e.status.textContent,/Export options changed/);
 await e.export.handlers.click();
 assert.match(e.status.textContent,/Ready: 2 messages, 6 files/);
 assert.equal(e.download.children.length,1);
 e.disconnect.handlers.click();
});

test('ASS-006 cancellation available only during actual cancellable work',async()=>{
 let resolveToken, resolveFolders, tokenStarted=false, foldersStarted=false;
 const pending=callback('?state=test-state&code=synthetic','cancel-state',async(url)=>{
  if(url.includes('/token')){tokenStarted=true;return new Promise(r=>resolveToken=r);}
  foldersStarted=true;return new Promise(r=>resolveFolders=r);
 });
 for(let i=0;i<100&&!tokenStarted;i++)await new Promise(r=>setTimeout(r,5));
 assert.equal(tokenStarted,true);
 assert.equal(elements.cancel.disabled,true);
 resolveToken(Response.json({access_token:'synthetic',token_type:'Bearer',expires_in:3600,scope:'Mail.Read'}));
 for(let i=0;i<100&&!foldersStarted;i++)await new Promise(r=>setTimeout(r,5));
 assert.equal(foldersStarted,true);
 assert.equal(elements.cancel.disabled,false);
 resolveFolders(Response.json({value:[]}));
 await pending;
 assert.equal(elements.cancel.disabled,true);
 assert.match(elements.connection.textContent,/Connected to Microsoft/);
 elements.disconnect.handlers.click();
});
