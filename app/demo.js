import {bytes} from './core.js';
const from={emailAddress:{address:'example@example.invalid'}};
const messages=[
 {id:'sample-1',subject:'Sample delivery confirmation',sentDateTime:'2026-06-01T08:00:00Z',receivedDateTime:'2026-06-01T08:01:00Z',from,toRecipients:[{emailAddress:{address:'recipient@example.invalid'}}],internetMessageId:'<sample1@example.invalid>',conversationId:'demo',hasAttachments:true},
 {id:'sample-2',subject:'Sample follow-up',sentDateTime:'2026-06-02T08:00:00Z',receivedDateTime:'2026-06-02T08:01:00Z',from,internetMessageId:'<sample2@example.invalid>',conversationId:'demo',hasAttachments:false}
];
const sampleText='This is fictional demonstration correspondence. No live account has been accessed.';
export async function demoAPI(path,{raw=false,signal}={}){
  signal?.throwIfAborted();
  const p=new URL(path,'https://graph.microsoft.com/v1.0/').pathname;
  if(p.endsWith('/mailFolders'))return {value:[{id:'demo',displayName:'Sample correspondence',childFolderCount:0,totalItemCount:2}]};
  if(p.endsWith('/mailFolders/demo/messages'))return {value:messages};
  const m=messages.find(m=>p.includes('/messages/'+m.id));
  if(!m)throw Error('Unknown sample path.');
  if(p.endsWith('/attachments'))return {value:m.hasAttachments?[{id:'file1',name:'sample.txt',size:12,isInline:false,'@odata.type':'#microsoft.graph.fileAttachment'}]:[]};
  if(p.endsWith('/attachments/file1/$value'))return bytes('Sample file\n');
  if(p.endsWith('/$value'))return bytes('From: example@example.invalid\r\nTo: recipient@example.invalid\r\nSubject: '+m.subject+'\r\nDate: '+new Date(m.sentDateTime).toUTCString()+'\r\nMessage-ID: '+m.internetMessageId+'\r\nMIME-Version: 1.0\r\n'+(m.hasAttachments?'Content-Type: multipart/mixed; boundary="demo-boundary"\r\n\r\n--demo-boundary\r\nContent-Type: text/plain; charset=utf-8\r\n\r\n'+sampleText+'\r\n--demo-boundary\r\nContent-Type: text/plain\r\nContent-Disposition: attachment; filename="sample.txt"\r\nContent-Transfer-Encoding: base64\r\n\r\nU2FtcGxlIGZpbGUK\r\n--demo-boundary--\r\n':'Content-Type: text/plain; charset=utf-8\r\n\r\n'+sampleText+'\r\n'));
  return {body:{contentType:'text',content:sampleText}};
}
