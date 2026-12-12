const AUTH='https://login.microsoftonline.com/consumers/oauth2/v2.0/';
const key='mailexport.pkce.v1';
const scope='https://graph.microsoft.com/Mail.Read';
const b64url=b=>btoa(String.fromCharCode(...b)).replace(/=/g,'').replace(/\+/g,'-').replace(/\//g,'_');
const random=()=>b64url(crypto.getRandomValues(new Uint8Array(32)));
export const validClientId=s=>/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(s);
export const redirectUri=()=>location.origin+location.pathname;
export async function beginAuth(clientId){
  if(!validClientId(clientId))throw Error('Enter a valid application client ID.');
  if(!isSecureContext||!['https:','http:'].includes(location.protocol))throw Error('Use HTTPS or localhost.');
  const verifier=random(),state=random(),redirect=redirectUri();
  const challenge=b64url(new Uint8Array(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(verifier))));
  sessionStorage.setItem(key,JSON.stringify({verifier,state,clientId,redirect,created:Date.now()}));
  const query=new URLSearchParams({client_id:clientId,response_type:'code',response_mode:'query',redirect_uri:redirect,scope,state,code_challenge:challenge,code_challenge_method:'S256',prompt:'select_account'});
  location.assign(AUTH+'authorize?'+query);
}
export function verifyCallback(query,record,redirect,now=Date.now()){
  if(query.getAll('state').length!==1||!record||query.get('state')!==record.state||record.redirect!==redirect||!validClientId(record.clientId)||!/^[A-Za-z0-9_-]{43}$/.test(record.verifier)||!Number.isFinite(record.created)||now-record.created>600000||now<record.created)throw Error('Invalid or expired authorization session. Start again.');
  if(query.has('error'))throw Error('Microsoft authorization declined or failed.');
  if(query.getAll('code').length!==1||!query.get('code'))throw Error('Authorization code missing.');
  return {client_id:record.clientId,code:query.get('code'),grant_type:'authorization_code',redirect_uri:record.redirect,code_verifier:record.verifier,scope};
}
export async function completeAuth(){
  const query=new URLSearchParams(location.search);
  if(!query.has('code')&&!query.has('error')&&!query.has('state'))return null;
  history.replaceState(null,'',redirectUri());
  const raw=sessionStorage.getItem(key);sessionStorage.removeItem(key);
  const record=raw?JSON.parse(raw):null;
  const body=new URLSearchParams(verifyCallback(query,record,redirectUri()));
  const r=await fetch(AUTH+'token',{method:'POST',body,credentials:'omit',cache:'no-store',redirect:'error',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(30000)});
  if(!r.ok)throw Error('Microsoft token exchange failed (HTTP '+r.status+'). Verify your SPA redirect URI and consent.');
  const t=await r.json();
  if(typeof t.access_token!=='string'||!t.access_token.trim()||typeof t.token_type!=='string'||t.token_type.toLowerCase()!=='bearer'||t.access_token.length>40000||!Number.isFinite(Number(t.expires_in))||Number(t.expires_in)<=0)throw Error('Unexpected token response.');
  const granted=typeof t.scope==='string'?t.scope.toLowerCase().trim().split(/\s+/):[];
  if(!granted.length||!granted.every(s=>s==='mail.read'||s===scope.toLowerCase()))throw Error('Unexpected permission scope; only Mail.Read is allowed.');
  return {token:t.access_token,expires:Date.now()+Number(t.expires_in)*1000,clientId:record.clientId};
}
