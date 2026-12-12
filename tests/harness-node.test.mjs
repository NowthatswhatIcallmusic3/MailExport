import {readFile,writeFile,unlink} from 'node:fs/promises';
import assert from 'node:assert/strict';
import {pathToFileURL} from 'node:url';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {randomUUID} from 'node:crypto';
// The HTTP harness resolves ./core.js from its allowlisted URL; use an equivalent
// file URL in a disposable copy to exercise the same script under a mock DOM.
const p=join(tmpdir(),'mailexport-harness-'+randomUUID()+'.mjs');
const src=(await readFile(new URL('./harness.js',import.meta.url),'utf8')).replace("'./core.js'",JSON.stringify(new URL('../app/core.js',import.meta.url).href));
const elements=new Map();
const element=()=>({textContent:'',disabled:false,replaceChildren(){},append(){}});
globalThis.document={getElementById(id){if(!elements.has(id))elements.set(id,element());return elements.get(id)},createElement:element};
const create=URL.createObjectURL,revoke=URL.revokeObjectURL;let urls=[];
URL.createObjectURL=b=>{const u=create(b);urls.push(u);return u};
try {
 await writeFile(p,src);await import(pathToFileURL(p).href);await elements.get('run').onclick();
 console.log(elements.get('results').textContent);console.log(elements.get('status').textContent);
 assert.match(elements.get('status').textContent,/10 passed \/ 0 failed/);
}finally{for(const u of urls)revoke(u);URL.createObjectURL=create;await unlink(p).catch(()=>{});}
