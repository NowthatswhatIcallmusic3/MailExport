import {folders,graphClient,collect,makeZip,safeName,APP_VERSION} from './core.js';
import {beginAuth,completeAuth,redirectUri,validClientId} from './auth.js';
import {demoAPI} from './demo.js';
const $=id=>document.getElementById(id);
let api=null,available=[],auth=null,active=null,downloadUrl=null,busy=false;
const status=s=>{$('status').textContent=s;};
const connection=s=>{$('connection').textContent=s;};
const folderHint='Individual messages, not just conversation summaries. Subfolders are not included; choose them separately.';
function clientError(message=''){
 $('client-error').textContent=message;
 $('client').setAttribute('aria-invalid',String(!!message));
}
function resetFolder(){available=[];$('folder').replaceChildren(new Option('Connect or try sample data',''));$('folder-info').textContent=folderHint;$('progress').value=0;}
function cleanDownload(){if(downloadUrl)URL.revokeObjectURL(downloadUrl);downloadUrl=null;$('download').replaceChildren();}
function setBusy(v){
 busy=v;const connected=!!api,sample=connected&&!auth,microsoft=connected&&!!auth;
 for(const name of ['signin','demo','client'])$(name).disabled=v||connected;
 for(const [name,selected,primary] of [['signin',microsoft,!connected],['demo',sample,false]]){
  const button=$(name);button.setAttribute('aria-pressed',String(selected));
  button.classList.toggle('is-active',selected);
  button.classList.toggle('secondary',!primary&&!selected);
 }
 for(const name of ['attachments','transcript'])$(name).disabled=v;
 $('disconnect').disabled=v||!connected;$('folder').disabled=v||!connected;$('export').disabled=v||!connected||!$('folder').value;$('cancel').disabled=!v||!active;
}
function disconnect(){if(busy)return;const wasMicrosoft=!!auth;api=null;auth=null;cleanDownload();resetFolder();clientError();connection(wasMicrosoft?'Disconnected locally. Microsoft consent remains until revoked in your account.':'Not connected.');status('Ready when you are.');setBusy(false);}
function connectLabel(){connection(auth?'Connected to Microsoft (read only).':'Sample data mode — no mailbox access.');}
async function load(newApi){api=newApi;active=new AbortController();setBusy(true);try{available=await folders(api,active.signal);$('folder').replaceChildren(new Option('Choose a folder',''),...available.map((f,i)=>new Option(f.name+' ('+f.totalItemCount+' items)',String(i+1))));connectLabel();status('Select a folder to export.');}catch(e){api=null;auth=null;resetFolder();connection('Could not load folders.');status(e.name==='AbortError'?'Cancelled.':e.message);}finally{active=null;setBusy(false);}}
$('redirect').textContent=redirectUri();
$('app-version').textContent='v'+APP_VERSION+' · visual release candidate';
$('client').addEventListener('input',()=>{if($('client').getAttribute('aria-invalid')==='true')clientError();});
$('signin').addEventListener('click',async()=>{if(busy||api)return;const clientId=$('client').value.trim();
 if(!validClientId(clientId)){clientError('Enter a valid application client ID (UUID).');$('client').focus();return;}
 clientError();connection('Redirecting to Microsoft for sign-in…');
 try{setBusy(true);await beginAuth(clientId);}catch(e){connection('Sign-in not completed. '+e.message);setBusy(false);}});
$('demo').addEventListener('click',()=>{if(busy||api)return;clientError();return load(demoAPI);});
$('disconnect').addEventListener('click',disconnect);
$('folder').addEventListener('change',()=>{cleanDownload();const f=available[Number($('folder').value)-1];$('folder-info').textContent=f?'Folder reports '+f.totalItemCount+' items; actual message count will be verified during export. Subfolders are separate.':'Select a folder.';setBusy(false);});
for(const name of ['attachments','transcript'])$(name).addEventListener('change',()=>{
 if(busy)return;
 if(downloadUrl){cleanDownload();$('progress').value=0;status('Export options changed. Build a new ZIP archive.');}
});
$('cancel').addEventListener('click',()=>active?.abort());
$('export').addEventListener('click',async()=>{
 if(busy||!api)return;let selected=available[Number($('folder').value)-1];if(!selected)return;
 if(auth&&Date.now()+30000>=auth.expires){disconnect();status('Session expired. Sign in again.');return;}
 cleanDownload();active=new AbortController();setBusy(true);$('progress').value=0;status('Enumerating messages…');
 try{
  const {entries,manifest}=await collect(api,selected,{attachments:$('attachments').checked,transcript:$('transcript').checked,signal:active.signal,onProgress:(n,total)=>{$('progress').max=Math.max(1,total);$('progress').value=n;status('Retrieved '+n+' of '+total+' messages.');}});
  active.signal.throwIfAborted();status('Preparing ZIP…');const blob=makeZip(entries);downloadUrl=URL.createObjectURL(blob);
  const a=document.createElement('a');a.className='download';a.href=downloadUrl;a.download='MailExport_'+safeName(selected.name)+'_'+new Date().toISOString().slice(0,10)+'.zip';a.textContent='Download ZIP ('+(blob.size/1048576).toFixed(2)+' MiB)';$('download').append(a);
  status('Ready: '+manifest.messages+' messages, '+entries.length+' files. '+(manifest.warnings.length?manifest.warnings.length+' linked attachment(s) not downloaded; see manifest.':'No linked attachment omissions reported.')+' Save the archive securely.');
 }catch(e){cleanDownload();status(e.name==='AbortError'?'Cancelled; no archive created.':'Export stopped; no archive created. '+e.message);}finally{active=null;setBusy(false);}
});
window.addEventListener('pageshow',e=>{if(e.persisted){busy=false;disconnect();}});
window.addEventListener('pagehide',()=>{active?.abort();auth=null;api=null;cleanDownload();});
(async()=>{try{setBusy(true);auth=await completeAuth();if(auth){$('client').value=auth.clientId;await load(graphClient(auth.token));}else setBusy(false);}catch(e){auth=null;api=null;resetFolder();connection('Sign-in not completed. '+e.message);setBusy(false);}})();
