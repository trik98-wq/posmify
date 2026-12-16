// POSMIFY Vercel V1 — transport only; no provider key, GAS URL, or shared secret in the browser.
// Local demo requires an explicit localhost query. Production never switches to demo.
const IS_PREVIEW = ['localhost','127.0.0.1','[::1]'].includes(location.hostname) && new URLSearchParams(location.search).get('demo') === '1';
const API_URL = '/api/rpc';
// Context-specific escaping for simple legacy HTML values and quoted inline event arguments.
function pvHtml_(value) { return String(value ?? '').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); }
function pvJsArg_(value) { return String(value ?? '').replace(/[^a-zA-Z0-9_-]/g,c=>'\\u'+c.charCodeAt(0).toString(16).padStart(4,'0')); }
const POSM_VERCEL_RPC_SPEC = Object.freeze({"addAssetNumbers":{"argc":3,"sessionIndex":2},"adminResetPosmPassword":{"argc":3,"sessionIndex":0},"bulkTargetRpc":{"argc":4,"sessionIndex":0},"cashApprovalConfig":{"argc":3,"sessionIndex":0},"cashApprovalFollowUp":{"argc":2,"sessionIndex":0},"cashApprovalMonitor":{"argc":2,"sessionIndex":0},"cashAutoAdmin":{"argc":3,"sessionIndex":0},"cashDashboard":{"argc":2,"sessionIndex":0},"cashDelegationAdmin":{"argc":3,"sessionIndex":0},"cashEscalationAdmin":{"argc":3,"sessionIndex":0},"cashFinance":{"argc":3,"sessionIndex":0},"cashLedger":{"argc":2,"sessionIndex":0},"cashPayment":{"argc":3,"sessionIndex":0},"cashReconcile":{"argc":3,"sessionIndex":0},"cashRpc":{"argc":3,"sessionIndex":0},"cashWaAdmin":{"argc":3,"sessionIndex":0},"changePosmPassword":{"argc":3,"sessionIndex":0},"deleteData":{"argc":3,"sessionIndex":2},"finishPosmReset":{"argc":3,"sessionIndex":null},"followUpStatus":{"argc":2,"sessionIndex":0},"getAllData":{"argc":1,"sessionIndex":0},"getWamifySettings":{"argc":2,"sessionIndex":1},"inventoryCheckRpc":{"argc":3,"sessionIndex":0},"kpiEndSession":{"argc":1,"sessionIndex":0},"kpiRpc":{"argc":2,"sessionIndex":0},"loginOptions":{"argc":0,"sessionIndex":null},"moduleStatusRpc":{"argc":3,"sessionIndex":0},"posmArchiveQueueAdmin":{"argc":2,"sessionIndex":0},"posmBackupAdmin":{"argc":3,"sessionIndex":0},"posmCatalogImage":{"argc":2,"sessionIndex":0},"posmInteraction":{"argc":1,"sessionIndex":0},"posmLogin":{"argc":2,"sessionIndex":null},"posmNavigationStatus":{"argc":1,"sessionIndex":0},"posmNotivGoAdmin":{"argc":3,"sessionIndex":0},"posmRequestPreview":{"argc":1,"sessionIndex":0},"posmReturnPreview":{"argc":1,"sessionIndex":0},"posmStorageAdmin":{"argc":3,"sessionIndex":0},"posmWamifyDiagnostic":{"argc":4,"sessionIndex":0},"readSystemLog":{"argc":1,"sessionIndex":0},"registerPosm":{"argc":1,"sessionIndex":null},"resetContact":{"argc":1,"sessionIndex":null},"resumePosm":{"argc":1,"sessionIndex":0},"saveData":{"argc":3,"sessionIndex":2},"saveLogRoles":{"argc":2,"sessionIndex":0},"saveRequestBatch":{"argc":2,"sessionIndex":1},"saveStockMovement":{"argc":2,"sessionIndex":0},"saveWamifySettings":{"argc":5,"sessionIndex":1},"sendFollowUp":{"argc":2,"sessionIndex":0},"sendWhatsAppMessage":{"argc":3,"sessionIndex":2},"setPosmAccountStatus":{"argc":4,"sessionIndex":0},"startPosmReset":{"argc":2,"sessionIndex":null},"stockMovementProof":{"argc":2,"sessionIndex":0},"updateConfigBulk":{"argc":2,"sessionIndex":1},"updateData":{"argc":4,"sessionIndex":3},"uploadExcel":{"argc":4,"sessionIndex":0},"uploadRoster":{"argc":3,"sessionIndex":0},"vercelHealth":{"argc":0,"sessionIndex":null}});
const posmVercel = (() => {
  'use strict';
  const PART = 1000000, DIRECT_BYTES = 2800000, MAX_CHARS = 32000000, MAX_PARTS = 40;
  const allowed = name => typeof name === 'string' && Object.prototype.hasOwnProperty.call(POSM_VERCEL_RPC_SPEC,name);
  const configured = () => !IS_PREVIEW && (location.protocol==='https:' || ['localhost','127.0.0.1','[::1]'].includes(location.hostname));
  const encoder = new TextEncoder();
  const active = new Map(); let serial=0;
  function progress(id,message) {
    if(message)active.set(id,message);else active.delete(id);
    if(!document.body)return;
    let host=document.getElementById('posm-vercel-transfer-status');
    if(!active.size){host?.remove();return;}
    if(!host){
      host=document.createElement('div');host.id='posm-vercel-transfer-status';host.setAttribute('role','status');host.setAttribute('aria-live','polite');
      host.style.cssText='position:fixed;z-index:100001;right:12px;bottom:12px;max-width:calc(100vw - 24px);background:#0f3153;color:#fff;padding:12px 16px;border-radius:10px;box-shadow:0 4px 18px #0003;font:14px/1.5 system-ui;pointer-events:none';
      document.body.append(host);
    }
    host.textContent=Array.from(active.values()).join(' · ');
  }
  function parts(text) {
    if(typeof text!=='string'||!text.length||text.length>MAX_CHARS)throw Error('Ukuran data melampaui batas transfer 32 juta karakter.');
    const out=[];for(let i=0;i<text.length;){let end=Math.min(i+PART,text.length);const last=text.charCodeAt(end-1);if(end<text.length&&last>=0xD800&&last<=0xDBFF)end--;out.push(text.slice(i,end));i=end;}
    if(out.length>MAX_PARTS)throw Error('Data terlalu besar untuk transfer.');
    return out;
  }
  async function wire(input,timeout=280000) {
    if(!configured())throw Error(IS_PREVIEW?'Mode simulasi tidak terhubung server.':'Buka aplikasi melalui HTTPS.');
    const body=JSON.stringify(input);
    if(encoder.encode(body).length>3800000)throw Error('Bagian transfer terlalu besar.');
    const controller=new AbortController(),timer=setTimeout(()=>controller.abort(),timeout);
    try {
      let r; try {r=await fetch(API_URL,{method:'POST',headers:{'Content-Type':'application/json'},body,credentials:'same-origin',cache:'no-store',redirect:'error',signal:controller.signal});}
      catch(e){throw Error(e?.name==='AbortError'?'Waktu tunggu server habis. Status operasi belum pasti; periksa riwayat sebelum mencoba lagi.':'Koneksi API gagal. Status operasi belum pasti; periksa data sebelum mencoba lagi.');}
      let v;try{v=await r.json();}catch{throw Error('Respons API tidak valid (HTTP '+r.status+'). Periksa deployment Vercel dan Apps Script.');}
      if(!r.ok||!v||v.ok!==true)throw Error(typeof v?.error==='string'?v.error:'API menolak permintaan.');
      if(!Object.prototype.hasOwnProperty.call(v,'result')&&!v.transfer)throw Error('Respons API tidak lengkap.');
      return v;
    } finally {clearTimeout(timer);}
  }
  async function drop(id,token){try{await wire({op:'transfer.drop',id,token},15000);}catch{/* automatic server cleanup also handles abandoned transfers */}}
  async function request(method,args) {
    if(!allowed(method))throw Error('Metode API tidak diizinkan.');
    if(!Array.isArray(args)||args.length>POSM_VERCEL_RPC_SPEC[method].argc)throw Error('Parameter API tidak valid.');
    if(!configured())throw Error('Koneksi API POSMIFY tidak tersedia.');
    const spec=POSM_VERCEL_RPC_SPEC[method],token=spec.sessionIndex===null?null:args[spec.sessionIndex];
    const seq=++serial;let uploadId='',downloadId='',commitStarted=false;
    try{
      const direct={op:'call',method,args};let answer;
      if(encoder.encode(JSON.stringify(direct)).length<=DIRECT_BYTES){
        answer=await wire(direct,method==='posmNavigationStatus'?15000:280000);
      }else{
        if(!token)throw Error('Permintaan publik terlalu besar.');
        const copy=args.slice();copy[spec.sessionIndex]=null; // session token never stored in temporary request files
        const text=JSON.stringify(copy),chunks=parts(text);
        progress(seq,'Menyiapkan transfer file…');
        const begin=(await wire({op:'upload.begin',method,token,chars:text.length,parts:chunks.length})).result;
        if(!begin||!(/^[a-f0-9]{32}$/i.test(begin.id)))throw Error('ID transfer tidak valid.');
        uploadId=begin.id;
        for(let i=0;i<chunks.length;i++){
          progress(seq,'Mengirim file '+(i+1)+'/'+chunks.length);
          const ack=(await wire({op:'upload.part',id:uploadId,token,index:i,text:chunks[i]})).result;
          if(!ack||ack.received!==i+1)throw Error('Konfirmasi bagian file tidak sesuai.');
        }
        progress(seq,'Memproses file di server…');
        commitStarted=true;
        answer=await wire({op:'upload.commit',id:uploadId,token});
        uploadId=''; // commit consumes upload; no automatic retry
      }
      if(answer.transfer){
        const t=answer.transfer;
        if(!token||!t||!(/^[a-f0-9]{32}$/i.test(t.id))||!Number.isInteger(t.parts)||t.parts<1||t.parts>MAX_PARTS||!Number.isInteger(t.chars)||t.chars<1||t.chars>MAX_CHARS)throw Error('Metadata hasil transfer tidak valid.');
        downloadId=t.id;const pieces=[];let chars=0;
        for(let i=0;i<t.parts;i++){
          progress(seq,'Menerima data '+(i+1)+'/'+t.parts);
          const p=(await wire({op:'download.part',id:downloadId,token,index:i})).result;
          if(!p||p.index!==i||typeof p.text!=='string'||!p.text.length||p.text.length>PART)throw Error('Bagian hasil tidak sesuai.');
          pieces.push(p.text);chars+=p.text.length;if(chars>t.chars)throw Error('Ukuran hasil tidak sesuai.');
        }
        if(chars!==t.chars)throw Error('Data yang diterima belum lengkap.');
        let result;try{result=JSON.parse(pieces.join(''));}catch{throw Error('Data hasil tidak dapat dibaca.');}
        return result;
      }
      return answer.result;
    }catch(e){
      if(commitStarted||downloadId){if(!String(e.message).includes('POSM_SESSION_INVALID:'))throw Error(String(e.message)+' Periksa riwayat/status sebelum mengulang perubahan.');}
      throw e;
    }finally{
      progress(seq,'');
      if(uploadId&&!commitStarted)void drop(uploadId,token);
      if(downloadId)void drop(downloadId,token);
    }
  }
  function chain(success,failure){
    const runner=Object.create(null);
    runner.withSuccessHandler=fn=>chain(fn,failure);runner.withFailureHandler=fn=>chain(success,fn);
    for(const name of Object.keys(POSM_VERCEL_RPC_SPEC))runner[name]=(...args)=>{request(name,args).then(v=>{if(typeof success==='function')success(v);},e=>{if(typeof failure==='function')failure(e);else console.error('Permintaan POSMIFY gagal:',e.message);});};
    return runner;
  }
  return Object.freeze({configured,request,withSuccessHandler:fn=>chain(fn,null),withFailureHandler:fn=>chain(null,fn)});
})();
