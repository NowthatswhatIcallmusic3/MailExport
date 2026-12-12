const {chromium}=require('playwright');
const assert=require('node:assert/strict');
const {spawn}=require('node:child_process');
const {mkdtemp,readFile,rm}=require('node:fs/promises');
const {tmpdir}=require('node:os');
const {join}=require('node:path');
const origin='http://localhost:8877/';
const clientId='12345678-1234-1234-1234-123456789abc';
const message={id:'m1',subject:'Fictional browser test',sentDateTime:'2026-01-01T00:00:00Z',internetMessageId:'<m1@example.invalid>',from:{emailAddress:{address:'sender@example.invalid'}}};
const testFolder={id:'fixture',displayName:'Synthetic test',childFolderCount:0,totalItemCount:1};
const delay=ms=>new Promise(r=>setTimeout(r,ms));
let browser,server,tmp;
async function check(name,fn){await fn();console.log('PASS:',name)}
async function waitText(p,selector,regex){await p.waitForFunction(({selector,source})=>new RegExp(source).test(document.querySelector(selector)?.textContent||''),{selector,source:regex.source});}
async function assertDisconnected(p){assert.equal(await p.locator('#export').isDisabled(),true);assert.equal(await p.locator('#folder').isDisabled(),true);assert.equal(await p.locator('#download a').count(),0);assert.equal(await p.locator('#signin').isEnabled(),true);assert.equal(await p.locator('#demo').isEnabled(),true)}
async function startMock(page,{expires=3600, graphFailure=null, delayMime=false,bodyText='Synthetic text'}={}){
 let calls=[], failures=0;
 await page.route('https://login.microsoftonline.com/**',async route=>{
  calls.push('token');assert.equal(route.request().method(),'POST');
  const params=new URLSearchParams(route.request().postData());assert.equal(params.get('code'),'synthetic');assert.equal(params.get('code_verifier'),'a'.repeat(43));
  await route.fulfill({json:{access_token:'never-real-test-token',token_type:'Bearer',expires_in:expires,scope:'Mail.Read'},headers:{'Access-Control-Allow-Origin':origin.slice(0,-1)}});
 });
 await page.route('https://graph.microsoft.com/**',async route=>{
  const url=new URL(route.request().url());
  if(route.request().method()==='OPTIONS'){return route.fulfill({status:204,headers:{'Access-Control-Allow-Origin':origin.slice(0,-1),'Access-Control-Allow-Headers':'authorization,prefer','Access-Control-Allow-Methods':'GET'}})}
  assert.equal(route.request().method(),'GET');assert.equal(route.request().headers().authorization,'Bearer never-real-test-token');calls.push(url.pathname);
  const headers={'Access-Control-Allow-Origin':origin.slice(0,-1)};
  if(url.pathname.endsWith('/mailFolders'))return route.fulfill({json:{value:[testFolder]},headers});
  if(url.pathname.endsWith('/messages'))return route.fulfill({json:{value:[message]},headers});
  if(url.pathname.endsWith('/$value')){
   if(graphFailure&&failures++===0)return route.fulfill({status:graphFailure,body:'',headers});
   if(delayMime)await delay(1200);
   return route.fulfill({status:200,body:'From: sender@example.invalid\r\nSubject: Fictional browser test\r\n\r\nText\r\n',headers}).catch(()=>{});
  }
  if(url.pathname.endsWith('/attachments'))return route.fulfill({json:{value:[]},headers});
  if(url.searchParams.get('$select')==='body')return route.fulfill({json:{body:{contentType:'text',content:bodyText}},headers});
  return route.abort();
 });
 await page.goto(origin);
 await page.evaluate(({clientId,origin})=>sessionStorage.setItem('mailexport.pkce.v1',JSON.stringify({clientId,redirect:origin,state:'test-state',verifier:'a'.repeat(43),created:Date.now()})),{clientId,origin});
 await page.goto(origin+'?code=synthetic&state=test-state');
 await waitText(page,'#connection',/Connected to Microsoft/);
 assert.equal(page.url(),origin);
 assert.deepEqual(await page.evaluate(()=>[Object.keys(sessionStorage),Object.keys(localStorage)]),[[],[]]);
 return calls;
}
(async()=>{
 tmp=await mkdtemp(join(tmpdir(),'mailexport-browser-'));
 // Exact local candidate assets served by Playwright interception; no network.
 browser=await chromium.launch({...(process.env.CHROMIUM_PATH?{executablePath:process.env.CHROMIUM_PATH}:{}),headless:true,chromiumSandbox:!process.env.CHROMIUM_PATH, args: process.env.CHROMIUM_PATH ? ["--no-sandbox","--disable-setuid-sandbox"] : []});
 const context=await browser.newContext({acceptDownloads:true,viewport:{width:1280,height:850}});
 // Every non-loopback request is blocked except explicitly intercepted mock endpoints.
 const security = Object.fromEntries((await readFile('app/_headers','utf8')).split('\n').slice(1).filter(l=>l.trim()).map(l=>{const c=l.indexOf(':');return [l.slice(0,c).trim(),l.slice(c+1).trim()]}));
 await context.route('**/*',async r=>{
  const u=new URL(r.request().url());if(!u.href.startsWith(origin))return r.abort();
  let file=u.pathname==='/'?'index.html':u.pathname.slice(1);
  if(!/^(?:index\.html|(?:app|auth|core|demo)\.js|style\.css|assets\/fonts\/[a-z0-9-]+\.woff2)$/.test(file))return r.fulfill({status:404,body:''});
  const mime=file.endsWith('.html')?'text/html; charset=utf-8':file.endsWith('.js')?'text/javascript; charset=utf-8':file.endsWith('.css')?'text/css; charset=utf-8':'font/woff2';
  return r.fulfill({status:200,body:await readFile('app/'+file),headers:{...security,'Content-Type':mime}});
 });
 const p=await context.newPage();
 await check('desktop sample, blank/invalid client, two-message ZIP download, disconnect',async()=>{
  await p.goto(origin);assert.match(await p.locator('#app-version').textContent(),/v0\.1\.7/);
  await p.locator('#signin').click();assert.match(await p.locator('#client-error').textContent(),/valid application/);
  await p.locator('#client').fill('invalid');await p.locator('#signin').click();assert.match(await p.locator('#client-error').textContent(),/valid application/);
  await p.locator('#client').fill(clientId);assert.equal(await p.locator('#client-error').textContent(),'');
  await p.locator('#demo').click();await p.locator('#folder').selectOption('1');await p.locator('#export').click();
  await waitText(p,'#status',/Ready: 2 messages, 7 files/);
  const d= p.waitForEvent('download');await p.locator('#download a').click();const down=await d;await down.saveAs('tests/browser-sample.zip');
  assert.ok((await readFile('tests/browser-sample.zip')).length>0);await p.locator('#attachments').uncheck();assert.equal(await p.locator('#download a').count(),0);await waitText(p,'#status',/Export options changed/);await p.locator('#disconnect').click();await assertDisconnected(p);
 });
 await check('mocked callback, local storage cleared, successful export, reload resets connection',async()=>{
  const q=await context.newPage();await startMock(q);await q.locator('#folder').selectOption('1');await q.locator('#export').click();await waitText(q,'#status',/Ready: 1 messages/);
  await q.reload();await assertDisconnected(q);await q.close();
 });
 await check('known expired token prevents export and requires reconnect',async()=>{
  const q=await context.newPage();const calls=await startMock(q,{expires:1});await q.locator('#folder').selectOption('1');await q.locator('#export').click();await waitText(q,'#status',/Session expired/);await assertDisconnected(q);assert.ok(!calls.some(x=>x.endsWith('/messages')));await q.close();
 });
 await check('HTTP 404 mid-export creates no partial archive; successful retry',async()=>{
  const q=await context.newPage();await startMock(q,{graphFailure:404});await q.locator('#folder').selectOption('1');await q.locator('#export').click();await waitText(q,'#status',/Export stopped; no archive created/);assert.equal(await q.locator('#download a').count(),0);await q.locator('#export').click();await waitText(q,'#status',/Ready: 1 messages/);await q.close();
 });
 await check('cancel during delayed MIME request produces no ZIP and leaves retry available',async()=>{
  const q=await context.newPage();const calls=await startMock(q,{delayMime:true});await q.locator('#folder').selectOption('1');await q.locator('#export').click();for(let i=0;i<100&&!calls.some(x=>x.endsWith('/$value'));i++)await delay(10);assert.ok(calls.some(x=>x.endsWith('/$value')));await q.locator('#cancel').click();await waitText(q,'#status',/Cancelled; no archive/);assert.equal(await q.locator('#download a').count(),0);assert.equal(await q.locator('#export').isEnabled(),true);await q.close();
 });
 await check('oversized escaped transcript rejected; retry without transcript succeeds',async()=>{
  const q=await context.newPage();const calls=await startMock(q,{bodyText:'&'.repeat(4*1024*1024)});
  await q.locator('#folder').selectOption('1');await q.locator('#export').click();
  await waitText(q,'#status',/Transcript size limit exceeded/);assert.equal(await q.locator('#download a').count(),0);
  assert.equal(calls.filter(x=>x.endsWith('/messages/m1')).length,1);
  await q.locator('#transcript').uncheck();await q.locator('#export').click();await waitText(q,'#status',/Ready: 1 messages/);await q.close();
 });
 await check('missing PKCE record rejects callback without external token request',async()=>{
  const q=await context.newPage();await q.goto(origin+'?code=synthetic&state=unexpected');await waitText(q,'#connection',/Invalid or expired authorization/);await assertDisconnected(q);assert.equal(q.url(),origin);await q.close();
 });
 await context.close();
})().catch(e=>{console.error(e);process.exitCode=1}).finally(async()=>{await browser?.close();server?.kill();if(tmp)await rm(tmp,{recursive:true,force:true})});
