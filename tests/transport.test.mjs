import fs from 'node:fs';
import vm from 'node:vm';
import crypto from 'node:crypto';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {makeHandler} from '../api/rpc.js';

const read = p=>fs.readFileSync(new URL('../'+p,import.meta.url),'utf8');
const spec=JSON.parse(read('RPC-MANIFEST.json'));
const gas=read('apps-script/Code.gs'), adapter=read('public/posmify-rpc.js');
const origin='https://posmify.example.invalid';
const env={GAS_URL:'https://script.google.com/macros/s/test_DEPLOYMENT/exec',POSM_VERCEL_RPC_SECRET:'s'.repeat(64),POSM_ALLOWED_ORIGINS:origin};
const token='a'.repeat(72),other='b'.repeat(72),sameActorToken='c'.repeat(72);
const json=x=>new Response(JSON.stringify(x),{headers:{'Content-Type':'application/json'}});
const iterator=a=>{let i=0;return {hasNext:()=>i<a.length,next:()=>a[i++]};};
function makeGas() {
 const props=new Map([[ 'POSM_VERCEL_RPC_SECRET',env.POSM_VERCEL_RPC_SECRET]]);
 const propApi={getProperty:k=>props.get(k)??null,setProperty:(k,v)=>{props.set(k,String(v));return propApi;},getProperties:()=>Object.fromEntries(props),deleteProperty:k=>{props.delete(k);return propApi;}};
 const nodes=new Map(),createdText=[];let locked=false,triggerCount=0;
 const owner={getEmail:()=> 'owner@example.invalid'};
 function node(name,parent,text){
  const id=crypto.randomUUID(),n={name,parent,text,trashed:false,privacy:'PRIVATE',created:new Date(),children:[],
   getName:()=>name,getId:()=>id,isTrashed:()=>n.trashed,setTrashed:v=>{n.trashed=v;},getOwner:()=>owner,getSharingAccess:()=>n.privacy,
   getEditors:()=>[],getViewers:()=>[],getParents:()=>iterator(parent?[parent]:[]),getFolders:()=>iterator(n.children.filter(f=>f.text===undefined&&!f.trashed)),
   getDateCreated:()=>n.created,getBlob:()=>({getDataAsString:()=>text}),
   createFolder:name=>node(name,n),createFile:(name,text)=>{createdText.push(text);return node(name,n,text);}
  };nodes.set(id,n);if(parent)parent.children.push(n);return n;
 }
 const lookup=id=>{const n=nodes.get(id);if(!n)throw Error('Unknown Drive node');return n;};
 const ctx=vm.createContext({
  console:{log(){},warn(){},error(){}},PropertiesService:{getScriptProperties:()=>propApi},
  ContentService:{MimeType:{JSON:'application/json'},createTextOutput:text=>({text,setMimeType(){return this;}})},
  Utilities:{getUuid:()=>crypto.randomUUID(),DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},computeDigest:(alg,t)=>[...crypto.createHash('sha256').update(t).digest()]},
  Session:{getEffectiveUser:()=>owner},DriveApp:{Access:{PRIVATE:'PRIVATE'},createFolder:n=>node(n),getFolderById:lookup,getFileById:lookup},
  LockService:{getScriptLock:()=>({waitLock(){assert.equal(locked,false,'nested lock');locked=true;},releaseLock(){assert.equal(locked,true);locked=false;}})},
  ScriptApp:{getProjectTriggers:()=>Array.from({length:triggerCount},()=>({getHandlerFunction:()=> 'posmVercelCleanup_'})),newTrigger:()=>({timeBased(){return this;},everyMinutes(n){assert.equal(n,15);return this;},create(){triggerCount++;}})}
 });
 new vm.Script(gas).runInContext(ctx);
 // Test the original session check before replacing its Sheet dependency with simulated actors.
 assert.throws(()=>ctx.posmSession_('x'),/POSM_SESSION_INVALID/);
 assert.throws(()=>ctx.posmSession_(token),/POSM_SESSION_INVALID/);
 ctx.posmSession_=v=>{if(v===token||v===sameActorToken)return 'sales-a';if(v===other)return 'sales-b';throw Error('POSM_SESSION_INVALID: Sesi berakhir.');};
 ctx.setupVercelTransport_();ctx.setupVercelTransport_();assert.equal(triggerCount,1);
 function post(x,secret=env.POSM_VERCEL_RPC_SECRET){return JSON.parse(ctx.doPost({postData:{contents:JSON.stringify({...x,transport:'posmify.vercel.v1',secret})}}).text);}
 const metas=()=>[...props].filter(([k])=>k.startsWith('POSM_VERCEL_TRANSFER:'));
 return {ctx,props,nodes,post,metas,createdText,isLocked:()=>locked};
}
function req(x,headers={},url=origin+'/api/rpc',method='POST'){return new Request(url,{method,headers:{Origin:origin,'Content-Type':'application/json',...headers},...(method==='POST'?{body:JSON.stringify(x)}:{})});}
function makeIntegrated(g){
 const calls=[];
 const handler=makeHandler(env,async(url,opt)=>{
  assert.equal(url,env.GAS_URL);assert.equal(opt.redirect,'manual');calls.push(JSON.parse(opt.body));
  const result=g.ctx.doPost({postData:{contents:opt.body}});return new Response(result.text,{headers:{'Content-Type':'application/json'}});
 });
 const b=vm.createContext({
  location:{hostname:'posmify.example.invalid',protocol:'https:',search:''},URLSearchParams,TextEncoder,AbortController,setTimeout,clearTimeout,
  console,document:{body:null},fetch:async(path,opt)=>{assert.equal(path,'/api/rpc');assert.ok(!opt.body.includes(env.POSM_VERCEL_RPC_SECRET));return handler(new Request(origin+path,{method:opt.method,headers:{Origin:origin,...opt.headers},body:opt.body}));}
 });
 new vm.Script(adapter).runInContext(b);
 return {rpc:vm.runInContext('posmVercel',b),b,calls};
}

test('56 existing RPC contract mappings, protected methods, owner-only secret and allowlist',()=>{
 const g=makeGas();let count=0;
 for(const [name,s] of Object.entries(spec)){
  if(name==='vercelHealth')continue;
  const args=Array.from({length:s.argc},(_,i)=>'arg-'+i);
  if(s.sessionIndex!==null)args[s.sessionIndex]=token;
  g.ctx[name]=(...a)=>{count++;assert.deepEqual(a,args);return {name};};
  assert.deepEqual(g.post({op:'call',method:name,args}),{ok:true,result:{name}});
  if(s.sessionIndex!==null){const bad=args.slice();bad[s.sessionIndex]='invalid';assert.match(g.post({op:'call',method:name,args:bad}).error,/POSM_SESSION_INVALID/);}
 }
 assert.equal(count,56);
 assert.equal(g.post({op:'call',method:'vercelHealth',args:[]}).result.version,'23.22.10.8.32.3-V1');
 assert.equal(g.post({op:'call',method:'setupVercelTransport_',args:[]}).ok,false);
 assert.equal(g.post({op:'call',method:'constructor',args:[]}).ok,false);
 assert.equal(g.post({op:'call',method:'vercelHealth',args:[]},'wrong').ok,false);
});

test('webhook routes to inherited handler; native signed rejection and QRIS unique allocation',()=>{
 const g=makeGas();
 assert.equal(JSON.parse(g.ctx.doPost({postData:{contents:'{"event":"webhook.test"}'}}).text).ok,false);
 const captured=[];g.ctx.cashNotivGoWebhook_=v=>{captured.push(v);return g.ctx.pvJson_({ok:true});};
 const event={event:'order.paid',order_ref:'KAS-STAGING',amount:10001};
 assert.equal(JSON.parse(g.ctx.doPost({postData:{contents:JSON.stringify(event)}}).text).ok,true);
 assert.deepEqual(JSON.parse(JSON.stringify(captured[0])),event);
 const orders=Array.from({length:998},(_,i)=>({status:'open',amount:10000+i+1}));
 const allocation=g.ctx.cashUniqueAmount_(10000,orders);
 assert.equal(allocation.uniqueCode,999);assert.equal(allocation.amount,10999);assert.equal(allocation.baseAmount,10000);
 assert.throws(()=>g.ctx.cashUniqueAmount_(10000,orders.concat({status:'open',amount:10999})),/Kode unik habis/);
 assert.equal(g.ctx.cashUniqueAmount_(10000,orders.concat({status:'canceled',amount:10999})).amount,10999);
 assert.throws(()=>g.ctx.cashUniqueAmount_(10000,orders.concat({status:'canceled',amount:10999,review:true})),/Kode unik habis/);
 assert.throws(()=>g.ctx.cashUniqueAmount_(0,[]),/Nominal/);
});

test('integrated browser → gateway → GAS: direct RPC, callback bridge, 9 MiB Excel and 3 MiB photo, large response',async()=>{
 const g=makeGas(),{rpc,calls,b}=makeIntegrated(g);
 g.ctx.loginOptions=()=>({roles:['Sales','SPV']});
 assert.deepEqual(await rpc.request('loginOptions',[]),{roles:['Sales','SPV']});
 const throughCallback=await new Promise((resolve,reject)=>rpc.withSuccessHandler(resolve).withFailureHandler(reject).loginOptions());
 assert.deepEqual(throughCallback,{roles:['Sales','SPV']});
 const excel=Buffer.alloc(9*1024*1024,0xa5).toString('base64');
 let uploads=0;g.ctx.uploadExcel=(t,file,period,preview)=>{assert.equal(g.isLocked(),false);assert.equal(t,token);assert.equal(file.name,'staging.xlsx');assert.equal(file.data,excel);assert.equal(period,'2026-12');assert.equal(preview,'p1');uploads++;return {len:file.data.length};};
 assert.deepEqual(await rpc.request('uploadExcel',[token,{name:'staging.xlsx',data:excel},'2026-12','p1']),{len:excel.length});
 assert.equal(uploads,1);assert.ok(calls.filter(c=>c.op==='upload.part').length>=12);assert.equal(g.metas().length,0);
 assert.ok(g.createdText.every(t=>!t.includes(token)&&!t.includes(env.POSM_VERCEL_RPC_SECRET)));
 const photo=Buffer.alloc(3*1024*1024,0x3b).toString('base64');
 g.ctx.saveStockMovement=(t,r)=>{assert.equal(t,token);assert.equal(r.proof,photo);assert.equal(r.notes,'Foto 📷 — é');return {saved:true};};
 assert.deepEqual(await rpc.request('saveStockMovement',[token,{proof:photo,notes:'Foto 📷 — é'}]),{saved:true});
 const huge='X'.repeat(999998)+'📦'+'字'.repeat(1700000);
 g.ctx.getAllData=t=>{assert.equal(t,token);return {detail:huge};};
 const result=await rpc.request('getAllData',[token]);
 assert.equal(result.detail,huge);await new Promise(r=>setTimeout(r,30));assert.equal(g.metas().length,0);
 assert.ok(calls.filter(c=>c.op==='download.part').length>=3);
 const malicious='"><img src=x onerror=alert(1)> & \'';
 b.malicious=malicious;
 assert.ok(!vm.runInContext('pvHtml_(malicious)',b).includes('<'));
 const escaped=vm.runInContext('pvJsArg_(malicious)',b);
 assert.ok(!/['"<>&]/.test(escaped));assert.equal(vm.runInNewContext("'"+escaped+"'"),malicious);
});

test('transfer isolation, order, incomplete commit, one-shot commit, tampering and cleanup',()=>{
 const g=makeGas(),args=[null,{a:'x'}],text=JSON.stringify(args);
 const begin=()=>g.post({op:'upload.begin',token,method:'saveStockMovement',chars:text.length,parts:2}).result.id;
 const id=begin(),p={op:'upload.part',token,id,index:0,text:text.slice(0,4)};
 assert.equal(g.post({...p,token:other}).ok,false);
 assert.equal(g.post({...p,token:sameActorToken}).ok,false);
 assert.equal(g.post({...p,index:1}).ok,false);
 assert.equal(g.post({op:'upload.commit',token,id}).ok,false);
 assert.equal(g.post(p).ok,true);assert.equal(g.post(p).ok,false);
 assert.equal(g.post({...p,index:1,text:text.slice(4)}).ok,true);
 let invoked=0;g.ctx.saveStockMovement=(t,x)=>{invoked++;assert.equal(t,token);assert.equal(x.a,'x');assert.equal(g.isLocked(),false);assert.equal(g.post({op:'upload.commit',token,id}).ok,false);assert.equal(g.post({op:'transfer.drop',token,id}).ok,false);return 'done';};
 assert.deepEqual(g.post({op:'upload.commit',token,id}),{ok:true,result:'done'});
 assert.equal(g.post({op:'upload.commit',token,id}).ok,false);assert.equal(invoked,1);
 const expired=begin();let [k,raw]=g.metas()[0],m=JSON.parse(raw);m.expires=1;g.props.set(k,JSON.stringify(m));
 assert.equal(g.post({op:'upload.part',token,id:expired,index:0,text:'abcd'}).ok,false);
 g.ctx.posmVercelCleanup_();assert.equal(g.metas().length,0);assert.equal(g.nodes.get(m.folderId).trashed,true);
 const unsafe=begin();[k,raw]=g.metas()[0];m=JSON.parse(raw);g.nodes.get(m.folderId).privacy='ANYONE';
 assert.equal(g.post({op:'upload.part',token,id:unsafe,index:0,text:'abcd'}).ok,false);
 assert.equal(g.post({op:'upload.begin',token,method:'loginOptions',parts:1,chars:1}).ok,false);
});

test('Vercel fixed target security, redirect, body cap, failure without mutation retries',async()=>{
 let forwarded=[];const handler=makeHandler(env,async(url,opt)=>{
  forwarded.push({url,opt});
  if(forwarded.length===1)return new Response('',{status:302,headers:{Location:'https://script.googleusercontent.com/macros/echo?key=opaque'}});
  return json({ok:true,result:42});
 });
 const x={op:'call',method:'vercelHealth',args:[],secret:'attacker'};
 assert.deepEqual(await (await handler(req(x))).json(),{ok:true,result:42});
 assert.equal(forwarded.length,2);const body=JSON.parse(forwarded[0].opt.body);
 assert.equal(body.secret,env.POSM_VERCEL_RPC_SECRET);assert.equal(forwarded[1].opt.method,'GET');assert.equal(forwarded[1].opt.body,undefined);assert.equal(forwarded[1].opt.headers,undefined);
 for(const [r,code] of [
  [req(x,{Origin:'https://evil.invalid'}),403],[req(x,{},origin+'/api/rpc','GET'),405],
  [req(x,{'Content-Type':'text/plain'}),415],[req({op:'call',method:'constructor',args:[]}),400],
  [req({op:'call',method:'getAllData',args:['bad-token']}),401],
  [req({op:'call',method:'loginOptions',args:['a'.repeat(3900000)]}),413]
 ])assert.equal((await handler(r)).status,code);
 assert.equal(forwarded.length,2);
 let n=0;const wrongRedirect=makeHandler(env,async()=>{n++;return new Response('',{status:302,headers:{Location:'https://evil.invalid'}})});
 assert.equal((await wrongRedirect(req(x))).status,502);assert.equal(n,1);
 const badResponse=makeHandler(env,async()=>{n++;return new Response('<html>login</html>',{headers:{'Content-Type':'text/html'}})});
 assert.equal((await badResponse(req(x))).status,502);assert.equal(n,2);
 const failed=makeHandler(env,async()=>{n++;throw Error('network')});assert.equal((await failed(req(x))).status,502);assert.equal(n,3);
 const misconfigured=makeHandler({...env,GAS_URL:'https://evil.invalid'},async()=>{throw Error('Must not call')});
 assert.equal((await misconfigured(req(x))).status,503);
});

test('original RBAC, scope and operational control checks with simulated settings',()=>{
 const g=makeGas();
 const sales={ID:'S1',Role:'Sales'},finance={ID:'F1',Role:'Finance Area'},admin={ID:'A1',Role:'Admin Utama'};
 g.ctx.auditRow_=()=>({Value:JSON.stringify({INVENTORY_CHECK_VERIFY:['Finance Area'],CASH_MINE:['Sales'],CASH_FINANCE:['Finance Area']})});
 assert.throws(()=>g.ctx.icRequire_(sales,'VERIFY'),/Akses pengecekan ditolak/);
 assert.doesNotThrow(()=>g.ctx.icRequire_(finance,'VERIFY'));
 assert.doesNotThrow(()=>g.ctx.cashRequire_(sales,'MINE'));
 assert.throws(()=>g.ctx.cashRequire_(sales,'FINANCE'),/Akses kas ditolak/);
 assert.doesNotThrow(()=>g.ctx.cashRequire_(admin,'ADMIN'));
 const teams=[{id:'T1',active:true},{id:'T2',active:true}];
 assert.deepEqual([...g.ctx.cashTeamScope_(sales,teams,[{user:'S1',team:'T1',active:true},{user:'S2',team:'T2',active:true}])],['T1']);
 g.props.set('POSM_MODULE_STATUS',JSON.stringify({request:{status:'read'}}));
 assert.throws(()=>g.ctx.moduleGuard_(sales,'request_form',true),/Hanya Lihat/);
 assert.doesNotThrow(()=>g.ctx.moduleGuard_(sales,'request_form',false));
 g.props.set('POSM_MODULE_STATUS',JSON.stringify({request:{status:'off'}}));
 assert.throws(()=>g.ctx.moduleGuard_(sales,'request_form',true),/tidak tersedia/);
});
test('original NotivGo reconciliation gate: mismatch, not paid, duplicate, paid needs review',()=>{
 const g=makeGas();const orders=[{id:'KAS-test',amount:10001,status:'open'}],logs=[];
 g.ctx.cashRows_=n=>n==='PAYMENT_ORDERS'?orders:logs;
 g.ctx.cashAdd_=(n,o)=>{assert.equal(n,'PAYMENT_LOGS');logs.push(o);};
 g.ctx.SpreadsheetApp={flush(){}};
 let paid=false,syncCount=0;g.ctx.cashSyncOrderLocked_=ref=>{assert.equal(ref,'KAS-test');syncCount++;return {status:paid?'paid':'open'};};
 const event={event:'order.paid',event_id:'evt-test',order_ref:'KAS-test',amount:10001,direction:'in'};
 const webhook=v=>JSON.parse(g.ctx.doPost({postData:{contents:JSON.stringify(v)}}).text);
 assert.equal(webhook({...event,amount:10000}).ok,false);assert.equal(syncCount,0);
 assert.equal(webhook({...event,direction:'out'}).ok,false);assert.equal(syncCount,0);
 assert.deepEqual(webhook(event),{ok:false,pending:true});assert.equal(logs.length,0);
 paid=true;assert.deepEqual(webhook(event),{ok:true,review:true});assert.equal(logs.length,1);
 assert.deepEqual(webhook(event),{ok:true,duplicate:true});assert.equal(logs.length,1);assert.equal(syncCount,2);
 assert.doesNotThrow(()=>g.ctx.cashProviderValidate_({id:'KAS-test',amount:10001,qris:'1',outlet:'x'},{order_ref:'KAS-test',status:'paid',amount:'10001',qris_id:1,outlet_id:'x',currency:'IDR'}));
 assert.throws(()=>g.ctx.cashProviderValidate_({id:'KAS-test',amount:10001,qris:'1',outlet:'x'},{order_ref:'KAS-test',status:'paid',amount:10000}),/tidak cocok/);
});
