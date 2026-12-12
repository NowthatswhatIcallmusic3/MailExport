import test from 'node:test';
import assert from 'node:assert/strict';
import {completeAuth} from '../app/auth.js';
test('token callback rejects empty token, absent scope and additional grants',async()=>{
 const record={clientId:'12345678-1234-1234-1234-123456789abc',state:'s',verifier:'a'.repeat(43),created:Date.now(),redirect:'http://localhost:8765/'};
 async function exchange(access_token,scope){
  globalThis.location={origin:'http://localhost:8765',pathname:'/',search:'?code=synthetic&state=s'};
  globalThis.history={replaceState(){}};globalThis.sessionStorage={getItem:()=>JSON.stringify(record),removeItem(){}};
  globalThis.fetch=async()=>Response.json({access_token,token_type:'Bearer',expires_in:3600,scope});
  return completeAuth();
 }
 for(const token of ['', '   '])await assert.rejects(exchange(token,'Mail.Read'),/Unexpected token/);
 for(const scope of [undefined,'','Mail.Read Mail.ReadWrite','Mail.Read offline_access','Mail.ReadWrite'])await assert.rejects(exchange('synthetic',scope),/Unexpected permission scope/);
 for(const scope of ['Mail.Read','https://graph.microsoft.com/Mail.Read'])assert.equal((await exchange('synthetic',scope)).token,'synthetic');
});
