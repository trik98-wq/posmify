// POSMIFY Vercel Function — same-origin, fixed GAS target, no credentials exposed to browser.
const SPEC = Object.freeze({"addAssetNumbers":{"argc":3,"sessionIndex":2},"adminResetPosmPassword":{"argc":3,"sessionIndex":0},"bulkTargetRpc":{"argc":4,"sessionIndex":0},"cashApprovalConfig":{"argc":3,"sessionIndex":0},"cashApprovalFollowUp":{"argc":2,"sessionIndex":0},"cashApprovalMonitor":{"argc":2,"sessionIndex":0},"cashAutoAdmin":{"argc":3,"sessionIndex":0},"cashDashboard":{"argc":2,"sessionIndex":0},"cashDelegationAdmin":{"argc":3,"sessionIndex":0},"cashEscalationAdmin":{"argc":3,"sessionIndex":0},"cashFinance":{"argc":3,"sessionIndex":0},"cashLedger":{"argc":2,"sessionIndex":0},"cashManualPayment":{"argc":3,"sessionIndex":0},"cashPayment":{"argc":3,"sessionIndex":0},"cashReconcile":{"argc":3,"sessionIndex":0},"cashRpc":{"argc":3,"sessionIndex":0},"cashWaAdmin":{"argc":3,"sessionIndex":0},"changePosmPassword":{"argc":3,"sessionIndex":0},"deleteData":{"argc":3,"sessionIndex":2},"finishPosmReset":{"argc":3,"sessionIndex":null},"followUpStatus":{"argc":2,"sessionIndex":0},"getAllData":{"argc":1,"sessionIndex":0},"getWamifySettings":{"argc":2,"sessionIndex":1},"inventoryCheckRpc":{"argc":3,"sessionIndex":0},"kpiEndSession":{"argc":1,"sessionIndex":0},"kpiRpc":{"argc":2,"sessionIndex":0},"loginOptions":{"argc":0,"sessionIndex":null},"moduleStatusRpc":{"argc":3,"sessionIndex":0},"posmArchiveQueueAdmin":{"argc":2,"sessionIndex":0},"posmBackupAdmin":{"argc":3,"sessionIndex":0},"posmCatalogImage":{"argc":2,"sessionIndex":0},"posmHandoverPhoto":{"argc":3,"sessionIndex":0},"posmInteraction":{"argc":1,"sessionIndex":0},"posmLogin":{"argc":2,"sessionIndex":null},"posmNavigationStatus":{"argc":1,"sessionIndex":0},"posmNotivGoAdmin":{"argc":3,"sessionIndex":0},"posmRequestPreview":{"argc":1,"sessionIndex":0},"posmReturnPreview":{"argc":1,"sessionIndex":0},"posmStorageAdmin":{"argc":3,"sessionIndex":0},"posmWamifyDiagnostic":{"argc":4,"sessionIndex":0},"readSystemLog":{"argc":1,"sessionIndex":0},"registerPosm":{"argc":1,"sessionIndex":null},"resetContact":{"argc":1,"sessionIndex":null},"resumePosm":{"argc":1,"sessionIndex":0},"saveData":{"argc":3,"sessionIndex":2},"saveLogRoles":{"argc":2,"sessionIndex":0},"saveRequestBatch":{"argc":2,"sessionIndex":1},"saveStockMovement":{"argc":2,"sessionIndex":0},"saveWamifySettings":{"argc":5,"sessionIndex":1},"sendFollowUp":{"argc":2,"sessionIndex":0},"sendWhatsAppMessage":{"argc":3,"sessionIndex":2},"setPosmAccountStatus":{"argc":4,"sessionIndex":0},"startPosmReset":{"argc":2,"sessionIndex":null},"stockMovementProof":{"argc":2,"sessionIndex":0},"updateConfigBulk":{"argc":2,"sessionIndex":1},"updateData":{"argc":4,"sessionIndex":3},"uploadExcel":{"argc":4,"sessionIndex":0},"uploadRoster":{"argc":3,"sessionIndex":0},"vercelHealth":{"argc":0,"sessionIndex":null}});
const LIMIT=3800000, MAX_CHARS=32000000, MAX_PARTS=40, PART=1000000;
const TARGET=/^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/;
const tokenOK=t=>typeof t==='string'&&/^[a-f0-9-]{72}$/i.test(t);
const idOK=t=>typeof t==='string'&&/^[a-f0-9]{32}$/i.test(t);
const methodOK=m=>typeof m==='string'&&Object.prototype.hasOwnProperty.call(SPEC,m);
const response=(status,value)=>new Response(JSON.stringify(value),{status,headers:{'Content-Type':'application/json; charset=utf-8','Cache-Control':'no-store, private','X-Content-Type-Options':'nosniff','Referrer-Policy':'no-referrer'}});
const bad=(status,error)=>response(status,{ok:false,error});
function exactOrigin(s){try{const u=new URL(s);return u.origin===s&&(u.protocol==='https:'||(u.protocol==='http:'&&['localhost','127.0.0.1','[::1]'].includes(u.hostname)));}catch{return false;}}
async function readLimited(request){
 if(Number(request.headers.get('Content-Length')||0)>LIMIT)throw new RangeError('Ukuran bagian terlalu besar.');
 if(!request.body)throw new TypeError('Body wajib diisi.');
 const reader=request.body.getReader(),chunks=[];let n=0;
 try{for(;;){const {done,value}=await reader.read();if(done)break;n+=value.byteLength;if(n>LIMIT){await reader.cancel();throw new RangeError('Ukuran bagian terlalu besar.');}chunks.push(value);}}
 finally{reader.releaseLock();}
 return JSON.parse(Buffer.concat(chunks,n).toString('utf8'));
}
function sanitize(v){
 if(!v||typeof v!=='object'||Array.isArray(v))return null;
 if(v.op==='call'){
  if(!methodOK(v.method)||!Array.isArray(v.args)||v.args.length>SPEC[v.method].argc)return null;
  const ix=SPEC[v.method].sessionIndex;if(ix!==null&&!tokenOK(v.args[ix]))return null;
  return {op:v.op,method:v.method,args:v.args};
 }
 if(!tokenOK(v.token))return null;
 if(v.op==='upload.begin'){
  if(!methodOK(v.method)||SPEC[v.method].sessionIndex===null||!Number.isInteger(v.chars)||v.chars<1||v.chars>MAX_CHARS||!Number.isInteger(v.parts)||v.parts<1||v.parts>MAX_PARTS||v.chars<v.parts||v.chars>v.parts*PART)return null;
  return {op:v.op,method:v.method,token:v.token,chars:v.chars,parts:v.parts};
 }
 if(!idOK(v.id))return null;
 if(v.op==='upload.part'){
  if(!Number.isInteger(v.index)||v.index<0||v.index>=MAX_PARTS||typeof v.text!=='string'||v.text.length<1||v.text.length>PART)return null;
  return {op:v.op,id:v.id,token:v.token,index:v.index,text:v.text};
 }
 if(v.op==='download.part'){
  if(!Number.isInteger(v.index)||v.index<0||v.index>=MAX_PARTS)return null;
  return {op:v.op,id:v.id,token:v.token,index:v.index};
 }
 if(['upload.commit','transfer.drop'].includes(v.op))return {op:v.op,id:v.id,token:v.token};
 return null;
}
async function limitedResponse(r){
 if(!r.body)throw Error('Respons kosong.');
 if(Number(r.headers.get('Content-Length')||0)>LIMIT)throw Error('Respons melebihi batas.');
 const reader=r.body.getReader(),chunks=[];let n=0;
 try{for(;;){const {done,value}=await reader.read();if(done)break;n+=value.byteLength;if(n>LIMIT){await reader.cancel();throw Error('Respons melebihi batas.');}chunks.push(value);}}
 finally{reader.releaseLock();}
 return JSON.parse(Buffer.concat(chunks,n).toString('utf8'));
}
export function makeHandler(env=process.env,fetchImpl=globalThis.fetch){
 return async function handler(request){
  if(new URL(request.url).pathname!=='/api/rpc')return bad(404,'Endpoint tidak tersedia.');
  if(request.method!=='POST')return bad(405,'Gunakan POST.');
  const origins=String(env.POSM_ALLOWED_ORIGINS||'').split(',').map(x=>x.trim()).filter(exactOrigin);
  const origin=request.headers.get('Origin');
  // No wildcard or CORS headers. Also require browser same-origin, not merely another allowed domain.
  if(!origin||!origins.includes(origin)||origin!==new URL(request.url).origin)return bad(403,'Origin tidak diizinkan.');
  const target=String(env.GAS_URL||''),secret=env.POSM_VERCEL_RPC_SECRET;
  if(!TARGET.test(target)||typeof secret!=='string'||secret.length<32||secret.length>256)return bad(503,'Konfigurasi GAS_URL atau secret belum lengkap.');
  if(!/^application\/json(?:\s*;|$)/i.test(request.headers.get('Content-Type')||''))return bad(415,'Gunakan application/json.');
  let input;try{const raw=await readLimited(request);if(raw&&raw.op==='call'&&methodOK(raw.method)&&SPEC[raw.method].sessionIndex!==null&&(!Array.isArray(raw.args)||!tokenOK(raw.args[SPEC[raw.method].sessionIndex])))return bad(401,'POSM_SESSION_INVALID: Sesi tidak valid.');input=sanitize(raw);}catch(e){return bad(e instanceof RangeError?413:400,e instanceof RangeError?'Ukuran bagian melebihi 3,8 MB.':'Format JSON tidak valid.');}
  if(!input)return bad(400,'Metode, sesi, atau parameter tidak diizinkan.');
  const body=JSON.stringify({...input,transport:'posmify.vercel.v1',secret});
  if(Buffer.byteLength(body)>LIMIT)return bad(413,'Ukuran bagian melebihi batas transport.');
  const controller=new AbortController(),timer=setTimeout(()=>controller.abort(),270000);
  try{
   const r=await fetchImpl(target,{method:'POST',headers:{'Content-Type':'application/json'},body,redirect:'manual',signal:controller.signal});
   let final=r;
   if([301,302,303].includes(r.status)){
    const loc=r.headers.get('Location');if(!loc)return bad(502,'Redirect Apps Script tidak lengkap.');
    const next=new URL(loc,target);
    if(next.protocol!=='https:'||next.hostname!=='script.googleusercontent.com'||next.port||next.username||next.password)return bad(502,'Deployment Apps Script tidak dapat diakses. Periksa izin.');
    // Never forward secret, POST body, cookies or authorization to the redirect host.
    final=await fetchImpl(next.href,{method:'GET',redirect:'manual',signal:controller.signal});
   }
   if(!final.ok)return bad(502,'Apps Script HTTP '+final.status+'. Status operasi belum pasti; periksa riwayat.');
   if(!/application\/json/i.test(final.headers.get('Content-Type')||''))return bad(502,'Apps Script tidak memberikan JSON. Periksa URL /exec dan deployment V1.');
   let value;try{value=await limitedResponse(final);}catch{return bad(502,'Respons GAS terlalu besar atau tidak valid. Periksa versi transport; status operasi belum pasti.');}
   if(!value||typeof value.ok!=='boolean'||(value.ok&&!Object.prototype.hasOwnProperty.call(value,'result')&&!value.transfer))return bad(502,'Kontrak API tidak sesuai.');
   const cleaned=value.ok?(value.transfer?{ok:true,transfer:value.transfer}:{ok:true,result:value.result}):{ok:false,error:typeof value.error==='string'?value.error.split(secret).join('[rahasia]'):'Permintaan ditolak.'};
   if(Buffer.byteLength(JSON.stringify(cleaned))>LIMIT)return bad(502,'Respons melebihi batas. Periksa riwayat sebelum mencoba ulang.');
   return response(200,cleaned);
  }catch(e){return bad(502,e?.name==='AbortError'?'Waktu tunggu Apps Script habis. Status operasi belum pasti.':'Koneksi ke Apps Script gagal. Status operasi belum pasti; periksa data sebelum mencoba ulang.');}
  finally{clearTimeout(timer);}
 };
}
export default {fetch:makeHandler()};
