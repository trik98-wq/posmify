// POSM & Aset v22.6 Branding RPC Fix - database eksplisit untuk Web App.
function getDatabase_() {
  const id = String(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '').trim();
  if (!id) throw new Error('SPREADSHEET_ID belum diatur di Project Settings > Script Properties.');
  try { return SpreadsheetApp.openById(id); }
  catch (e) { throw new Error('Database tidak dapat dibuka. Periksa SPREADSHEET_ID dan izin akses spreadsheet.'); }
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Sistem Gudang POSM & Aset')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

const SHEETS_SCHEMA = {
    'Users': ['ID', 'Username', 'Password', 'Name', 'Role', 'Position', 'Phone', 'Email', 'Status', 'AccountStatusReason', 'AccountStatusAt', 'AccountStatusBy'],
    'Items': ['ID', 'Name', 'Brand', 'Category', 'UOM', 'MinStock', 'InitialStock', 'Photo'],
    'Transactions': ['ID', 'Type', 'Date', 'ItemID', 'Qty', 'UserID', 'Status', 'Notes', 'ApproveAdmin', 'ApproveSPV'],
    'Config': ['Key', 'Value'],
    'Assets': ['ID', 'Type', 'InvNo', 'Name', 'Brand', 'Qty', 'Condition', 'Location', 'Status', 'Photo', 'ParentID'],
    'Asset_Transactions': ['ID', 'Date', 'AssetID', 'UserID', 'Qty', 'Type', 'Status', 'Notes', 'AdminID', 'HandoverPhoto', 'ActualLocation'],
    'Audits': ['ID', 'Date', 'Title', 'TargetType', 'TargetValue', 'FinarID', 'Status'],
    'Audit_Responses': ['ID', 'AuditID', 'AssetID', 'UserID', 'Date', 'Status', 'PhotoFisik', 'PhotoTag']
};

function setupDatabaseLocked_() {
  return auditLock_(setupDatabase_);
}

function setupDatabase_() {
  const ss = getDatabase_();
  for (let name in SHEETS_SCHEMA) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(SHEETS_SCHEMA[name]);
      sheet.getRange(1, 1, 1, SHEETS_SCHEMA[name].length).setFontWeight("bold");
      
      // AUTO-CREATE DEFAULT KONFIGURASI
      if (name === 'Config') {
          sheet.appendRow(['RoleList', 'Admin Utama, Supervisor, Admin Gudang, Sales, Finance Area, Kurir, Manager']);
          sheet.appendRow(['PositionList', 'System Admin, Manager Area, Kepala Gudang, SPV Operasional, Staff Gudang, Sales Executive, Finance Area']);
          sheet.appendRow(['CekInventarisAccess', 'Admin Utama, Supervisor, Admin Gudang']);
      }
    }
    if(name==='Users' && sheet.getLastRow()===1){
          // Bootstrap only with an explicitly configured password; never create a default credential.
          const initial=PropertiesService.getScriptProperties().getProperty('POSM_INITIAL_ADMIN_PASSWORD');
          if(initial && initial.length>=12 && initial.length<=200 && initial===initial.trim()){sheet.appendRow(['USR-000','admin',posmPasswordHash_(initial),'Administrator','Admin Utama','System Admin','','']);PropertiesService.getScriptProperties().deleteProperty('POSM_INITIAL_ADMIN_PASSWORD');}
    }
  }
}

function checkAndCreateSheet_(sheetName) {
  if (!Object.prototype.hasOwnProperty.call(SHEETS_SCHEMA,sheetName)) throw Error('Tabel tidak tersedia.');
  const ss = getDatabase_();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (SHEETS_SCHEMA[sheetName]) {
      sheet.appendRow(SHEETS_SCHEMA[sheetName]);
      sheet.getRange(1, 1, 1, SHEETS_SCHEMA[sheetName].length).setFontWeight("bold");
    }
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(SHEETS_SCHEMA[sheetName]);
    sheet.getRange(1, 1, 1, SHEETS_SCHEMA[sheetName].length).setFontWeight('bold');
  }
  return sheet;
}

function loginOptions() {
  setupDatabaseLocked_();
  const setting=auditRow_('Config','EnableRegistration');
  let branding={};try{branding=getPosmBranding();}catch(e){console.warn("Branding: "+e.message);}
  return {users:[],config:setting?[setting]:[],branding:branding,brandingRpcVersion:1};
}
function resetContact(username) {
  auditLock_(()=>posmRateTake_('RESET_CONTACT_GLOBAL',60,60000));
  const u=posmUsers_().find(u=>u.Username.toLowerCase()===String(username).trim().toLowerCase());
  if(!u)throw Error('Username tidak ditemukan.');
  return {ID:u.ID,Username:u.Username,Phone:u.Phone?u.Phone.replace(/.(?=.{4})/g,'x'):'',Email:u.Email?u.Email.replace(/^([^@]).*?@/,'$1***@'):''};
}
function registerPosm(data) {
  auditLock_(()=>{
    const config=auditRow_('Config','EnableRegistration');
    if(config && String(config.Value).toLowerCase()!=='true')throw Error('Pendaftaran ditutup.');
    const row={ReqID:'REG-'+Utilities.getUuid(),Date:new Date().toISOString()};
    for(const k of ['Name','Username','Email','Phone','Password']){
      row[k]=String(data[k] || '').trim();
      if(!row[k] || row[k].length>200)throw Error('Periksa kolom '+k+'.');
    }
    row.Username=row.Username.toLowerCase();
    const pending=pendingAccounts_();
    if(!/^\S+@\S+\.\S+$/.test(row.Email))throw Error('Periksa email.');
    posmValidateNewPassword_(row.Password);
    if(posmUsers_().concat(pending).some(u=>String(u.Username).toLowerCase()===row.Username))throw Error('Username sudah dipakai atau menunggu persetujuan.');
    row.Password=posmPasswordHash_(row.Password);pending.push(row);updateRow_('Config','PendingUsers',{Value:JSON.stringify(pending)});
    SpreadsheetApp.flush();
    auditAppend_({},'activity',{module:'Akun pengguna',action:'Mengirim pendaftaran',object:row.ReqID},'Berhasil');
  });
  let notified=true;
  for(const [target,message] of [[data.Phone,'Pendaftaran POSM diterima dan menunggu persetujuan.'],...posmUsers_().filter(u=>['Admin Utama','Supervisor'].includes(u.Role)).map(u=>[u.Phone,'Pendaftaran baru untuk '+data.Username+' menunggu persetujuan.'])]){
    try{sendWhatsAppMessage_(target,message);}catch(e){notified=false;}
  }
  return {notified};
}
// Conservative first-stage data minimization. Shared stock rows remain necessary for legacy client calculations.
// Explicit read scopes; no implicit access for unknown tables.
function posmCoreRowVisible_(actor,table,row,approve,scope){
 if(!actor||!actor.ID||!actor.Role)return false;
 if(table==='Config')return ['RoleList','PositionList','MenuPermissions','EnableRegistration','CekInventarisAccess'].includes(row.Key)||(row.Key==='PendingUsers'&&approve===true);
 if(!Object.prototype.hasOwnProperty.call(SHEETS_SCHEMA,table))return false;
 if(actor.Role==='Admin Utama')return true;
 const own=String(row.UserID)===String(actor.ID), can=k=>!!(scope&&scope.menus&&scope.menus[k]);
 switch(table){
 case 'Users':return String(row.ID)===String(actor.ID)||can('users')||!!scope?.directory;
 case 'Items':return !!scope?.posm;
 case 'Transactions':{
 const menus={REQ:['request_form','request_list','request_approval'],RET:['return_form','return_list'],OPNAME:['opname'],IN:['mutasi'],OUT:['mutasi']};
 const keys=menus[row.Type];if(!keys||!keys.some(can))return false;
 if(row.Type==='RET')return own||(can('return_list')&&['Admin Gudang','Supervisor'].includes(actor.Role));
 return own||(row.Type==='REQ'&&can('request_approval')&&['Admin Gudang','Supervisor'].includes(actor.Role))||(['IN','OUT','OPNAME'].includes(row.Type)&&['Admin Gudang','Supervisor'].includes(actor.Role));
 }
 case 'Assets':return can('assets_master')||can('assets_mutasi')||!!scope?.held?.has(String(row.ID));
 case 'Asset_Transactions':return own||can('assets_mutasi');
 case 'Audit_Responses':return own;
 case 'Audits':return String(row.FinarID)===String(actor.ID)||String(row.TargetValue)===String(actor.ID)||String(row.TargetValue)===String(actor.Role);
 default:return false;
 }
}
function posmCoreStock_(items,transactions){
 const stock=Object.create(null);
 items.forEach(i=>{stock[String(i.ID)]=parseInt(i.InitialStock)||0;});
 transactions.forEach(t=>{const id=String(t.ItemID);if(!Object.prototype.hasOwnProperty.call(stock,id)||t.Status!=='APPROVED')return;const q=parseInt(t.Qty)||0;if(['IN','RET','OPNAME'].includes(t.Type))stock[id]+=q;if(['OUT','REQ'].includes(t.Type))stock[id]-=q;});
 return stock;
}
function posmCoreScope_(actor,configSnapshot,assetTransactions){
 const config=arguments.length>=2?configSnapshot:auditRow_('Config','MenuPermissions');
 const menus={};for(const k of ['users','items','stock','mutasi','opname','request_form','request_list','request_approval','return','return_form','return_list','assets_master','assets_mutasi','cek_inventaris']){try{requireMenu_(actor,k,config,false);menus[k]=true;}catch(e){menus[k]=false;}}
 const posm=actor.Role==='Admin Utama'||['items','stock','mutasi','opname','request_form','request_list','request_approval','return','return_form','return_list'].some(k=>menus[k]);
 const held=new Set();(assetTransactions || icSource_('Asset_Transactions')).forEach(t=>{if(String(t.UserID)===String(actor.ID))held.add(String(t.AssetID));});
 return {menus,posm,held,directory:menus.request_approval||(menus.return_list&&['Supervisor','Admin Gudang'].includes(actor.Role))||menus.assets_mutasi||menus.cek_inventaris};
}
function posmCoreFieldVisible_(actor,table,field,id,approve){
 if(!actor||!actor.ID||!field||/password|secret|token|api.?key|otp/i.test(field)||['ProofPhoto','MovementLog'].includes(field))return false;
 if(table==='Users'&&actor.Role!=='Admin Utama'&&/^AccountStatus/.test(field))return false;
 if(table==='Users'&&actor.Role!=='Admin Utama'&&String(id)!==String(actor.ID))return ['ID','Name','Role','Position'].includes(field);
 return true;
}
function getAllData(token) {
  const actor=resumePosm(token);
  let ss=getDatabase_();
  // Run schema initialization only when a required sheet is missing or empty.
  let sheets=ss.getSheets();
  let byName=new Map(sheets.map(sheet=>[sheet.getName(),sheet]));
  if(Object.keys(SHEETS_SCHEMA).some(name=>!byName.has(name)||byName.get(name).getLastRow()===0)){
    setupDatabaseLocked_(); ss=getDatabase_(); sheets=ss.getSheets();
  }
  const snapshots=new Map();
  sheets.forEach(sheet=>{const name=sheet.getName();if(Object.prototype.hasOwnProperty.call(SHEETS_SCHEMA,name))snapshots.set(name,sheet.getDataRange().getValues());});
  const objects=name=>{const [headers,...rows]=snapshots.get(name)||[[]];return rows.map(row=>Object.fromEntries(headers.map((k,i)=>[k,row[i] instanceof Date?row[i].toISOString():row[i]])));};
  const config=objects('Config').find(row=>String(row.Key)==='MenuPermissions')||null;
  let approve=false;try{requireMenu_(actor,'approve_users',config);approve=true;}catch(e){}
  const scope=posmCoreScope_(actor,config,objects('Asset_Transactions'));
  let db={};
  db.stockTotals=scope.posm?posmCoreStock_(objects('Items'),objects('Transactions')):{};
  const imageMemo=new Map();
  snapshots.forEach((data,name)=>{
    if (data.length > 1) {
      const headers = data[0].map(h => String(h).trim());
      const imageColumns = new Set(storageColumns_(name));
      const idIndex=headers.indexOf('ID'), keyIndex=headers.indexOf('Key');
      const rows = data.slice(1).filter(row=>posmCoreRowVisible_(actor,name,Object.fromEntries(headers.map((h,i)=>[h,row[i]])),approve,scope));
      db[name.toLowerCase()] = rows.map(row => {
        let obj = {};
        headers.forEach((h, i) => { 
          if(posmCoreFieldVisible_(actor,name,h,row[idIndex],approve)) {
            let val = row[i];
            // Fix format nomor telepon jika otomatis dihilangkan angka 0 oleh Spreadsheet
            if (h === 'Phone' && String(val).trim().startsWith('8')) {
                val = '0' + String(val).trim();
            }
            if (name === 'Config' && h === 'Value' && row[keyIndex] === 'PendingUsers') {
              val = JSON.stringify(JSON.parse(val || '[]').map(entry=>Object.fromEntries(['ReqID','Date','Name','Username','Email','Phone','Role','Position'].filter(k=>Object.prototype.hasOwnProperty.call(entry,k)).map(k=>[k,entry[k]]))));
            }
            if (imageColumns.has(h) && !['Items','Assets'].includes(name)) val=storageReadMemo_(val,imageMemo);
            obj[h] = val instanceof Date ? val.toISOString() : val; 
          }
        });
        return obj;
      });
    } else {
      db[name.toLowerCase()] = [];
    }
  });
  db.branding=getPosmBranding();
  return db;
}

function saveData_(sheetName, dataObj, token) {
  if (String(sheetName).toLowerCase() === 'users') guardUserWrite_(token,null,dataObj,'save');
  if(sheetName==='Config' && dataObj.Key==='PendingUsers')throw Error('Gunakan pendaftaran resmi.');
  if (sheetName === 'Users') {
    if (posmUsers_().some(u=>u.ID===String(dataObj.ID) || u.Username.toLowerCase()===String(dataObj.Username).toLowerCase())) throw Error('Akun sudah ada.');
    if (dataObj.ReqID) {
      const saved=pendingAccounts_().find(u=>u.ReqID===dataObj.ReqID && u.Username===dataObj.Username);
      if (!saved || !saved.Password) throw Error('Pendaftaran tidak ditemukan.');
      dataObj.Password=posmPasswordUpgrade_(String(saved.Password).trim());
    } else {
      posmValidateNewPassword_(dataObj.Password);dataObj.Password=posmPasswordHash_(dataObj.Password);
    }
  }
  const sheet = checkAndCreateSheet_(sheetName);
  {
    if (sheetName === 'Items') {
      if (!dataObj.Photo) throw new Error('Foto contoh barang wajib untuk barang baru.');
      ensureAssetPhotoColumn_(sheet, dataObj.Photo);
    }
    if (sheetName === 'Asset_Transactions' && dataObj.ActualLocation) ensureColumn_(sheet,'ActualLocation');
    if (sheetName === 'Asset_Transactions') ensureAssetPhotoColumn_(sheet, dataObj.HandoverPhoto, 'HandoverPhoto');
    const headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0].map(h => String(h).trim());
    const rowData = headers.map(h => dataObj[h] !== undefined ? storageValue_(sheetName,h,dataObj[h]) : "");
    sheet.appendRow(rowData);
  }
  return;
}

function updateData_(sheetName, id, dataObj, token) {
  if (String(sheetName).toLowerCase() === 'users') guardUserWrite_(token,id,dataObj,'update');
  if (sheetName==='Users' && Object.prototype.hasOwnProperty.call(dataObj,'Password')) {posmValidateNewPassword_(dataObj.Password);dataObj.Password=posmPasswordHash_(dataObj.Password);posmRevokeSessions_(id,token);}
  if (sheetName === 'Items' && dataObj.Photo) {
    {
      ensureAssetPhotoColumn_(checkAndCreateSheet_('Items'), dataObj.Photo);
      const result = updateRow_(sheetName, id, dataObj);
      SpreadsheetApp.flush();
      return result;
    }
  }
  if (sheetName === 'Assets' && dataObj.InvNo !== undefined) {
    {
      const sheet = checkAndCreateSheet_('Assets');
      ensureAssetPhotoColumn_(sheet, dataObj.Photo);
      const rows = sheet.getDataRange().getValues();
      const code = String(dataObj.InvNo).trim();
      const col = rows[0].indexOf('InvNo');
      const idCol = rows[0].indexOf('ID');
      const own = rows.find(row => row[idCol] === id);
      if (!own || !code || /[\r\n]/.test(code)) throw new Error('Data atau nomor aset tidak valid.');
      if (String(own[col]).trim().toUpperCase() !== code.toUpperCase() &&
          rows.slice(1).some(row => String(row[col]).trim().toUpperCase() === code.toUpperCase())) {
        throw new Error('Nomor sudah digunakan: ' + code);
      }
      sheet.getRange(rows.indexOf(own) + 1, col + 1).setNumberFormat('@');
      const prior=Object.fromEntries(rows[0].map((h,i)=>[h,own[i]]));
      const merged=Object.assign({},prior,dataObj);
      const parentID=prior.ParentID && assetIdentity_(prior)===assetIdentity_(merged) ? prior.ParentID : resolveParent_(sheet,merged);
      const result = updateRow_(sheetName, id, Object.assign({}, dataObj, {InvNo: code,ParentID:parentID}));
      SpreadsheetApp.flush();
      return result;
    }
  }
  if (sheetName==='Config' && id==='PendingUsers') {
    const old=pendingAccounts_();
    const requested=JSON.parse(dataObj.Value);if(!Array.isArray(requested)||requested.some(u=>!old.some(p=>p.ReqID===u.ReqID)))throw Error("Pendaftaran tidak valid.");
    const keep=new Set(requested.map(u=>u.ReqID));dataObj.Value=JSON.stringify(old.filter(p=>keep.has(p.ReqID)));
  }
  return updateRow_(sheetName, id, dataObj);
}

function pendingAccounts_() {
  const rows=checkAndCreateSheet_('Config').getDataRange().getValues();
  return JSON.parse(rows.find(r=>r[0]==='PendingUsers')?.[1] || '[]');
}

function updateRow_(sheetName, id, dataObj) {
  const sheet = checkAndCreateSheet_(sheetName);
  const data = sheet.getDataRange().getValues();
  if (data.length < 2 && sheetName !== 'Config') return;
  
  const headers = data[0].map(h => String(h).trim());
  const idIndex = headers.indexOf(sheetName === 'Config' ? 'Key' : 'ID');
  let found = false;
  
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIndex]) === String(id)) {
      let rowData = data[i];
      headers.forEach((h, colIdx) => {
        if (dataObj[h] !== undefined) {
          rowData[colIdx] = storageValue_(sheetName,h,dataObj[h]);
        }
      });
      // OPTIMASI: Menulis seluruh baris sekaligus dalam 1 panggilan (Jauh lebih cepat)
      sheet.getRange(i + 1, 1, 1, headers.length).setValues([rowData]);
      found = true;
      break;
    }
  }
  
  if (!found && sheetName === 'Config') {
    const rowData = headers.map(h => {
      if (h === 'Key') return id;
      return dataObj[h] !== undefined ? dataObj[h] : "";
    });
    sheet.appendRow(rowData);
  }
  
  return;
}

function updateConfigBulk_(configs) {
  const sheet = checkAndCreateSheet_('Config');
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  const keyIndex = headers.indexOf('Key');
  const valIndex = headers.indexOf('Value');

  let dataUpdated = false;

  configs.forEach(cfg => {
    let found = false;
    if (data.length > 1) {
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][keyIndex]).trim() === String(cfg.Key).trim()) {
          data[i][keyIndex] = cfg.Key;
          data[i][valIndex] = cfg.Value;
          found = true;
          dataUpdated = true;
        }
      }
    }
    if (!found) {
      data.push([cfg.Key, cfg.Value]); 
      dataUpdated = true;
    }
  });

  if (dataUpdated && data.length > 0) {
      // OPTIMASI: Timpa sheet dengan array baru 1 kali tulis
      sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
  }

  return;
}

function deleteData_(sheetName, id, token) {
  if (String(sheetName).toLowerCase() === 'users') guardUserWrite_(token,id,{},'delete');
  const sheet = checkAndCreateSheet_(sheetName);
  const data = sheet.getDataRange().getValues();
  
  if (data.length < 2 && sheetName !== 'Config') return;

  const idIndex = data[0].map(h => String(h).trim()).indexOf(sheetName === 'Config' ? 'Key' : 'ID');
  
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIndex]) === String(id)) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
  return;
}

function wamifyNumber_(input) {
  let number = String(input || '').trim().replace(/[\s()-]/g, '');
  if (number.startsWith('+')) number = number.slice(1);
  if (number.startsWith('0062')) number = number.slice(2);
  if (number.startsWith('6208')) number = '62' + number.slice(3);
  if (number.startsWith('08')) number = '62' + number.slice(1);
  else if (number.startsWith('8')) number = '62' + number;
  if (!/^[1-9]\d{6,14}$/.test(number)) throw new Error('Format nomor WhatsApp tidak valid.');
  return number;
}

function sendWhatsAppMessage(target,message,token){
  const actor=resumePosm(token), phone=wamifyNumber_(target);
  if(typeof message!=='string'||!message.trim()||message.length>2000)throw Error('Pesan tidak valid.');
  const known=posmUsers_().some(u=>{try{return icActive_(u)&&wamifyNumber_(u.Phone)===phone;}catch(e){return false;}});
  if(!known)throw Error('Penerima WhatsApp tidak terdaftar aktif.');
  auditLock_(()=>{posmRateTake_('WA_RPC_GLOBAL',120,60000);posmRateTake_('WA_RPC:'+actor.ID,30,60000);});
  return sendWhatsAppMessage_(phone,message);
}
function waProvider_(p){return p.getProperty('POSM_WA_PROVIDER')==='fonnte'?'fonnte':'wamify';}
function waReady_(p){if(waProvider_(p)==='fonnte')return !!(p.getProperty('FONNTE_TOKEN')||'').trim();try{return !!(p.getProperty('WAMIFY_API_KEY')||'').trim()&&!!wamifyNumber_(p.getProperty('WAMIFY_SENDER'));}catch(e){return false;}}
function sendFonnte_(p,target,message,method,result){
 const token=(p.getProperty('FONNTE_TOKEN')||'').trim();if(!token)throw Error('Token Fonnte belum diatur.');if(method==='GET')throw Error('Fonnte hanya menggunakan POST.');if(typeof message!=='string'||!message.trim())throw Error('Pesan WhatsApp kosong.');
 let r;try{r=UrlFetchApp.fetch('https://api.fonnte.com/send',{method:'post',headers:{Authorization:token},payload:{target:wamifyNumber_(target),message:message,countryCode:'0'},muteHttpExceptions:true,followRedirects:false});}catch(e){throw Error('Fonnte: koneksi gagal; status pengiriman belum pasti.');}
 const http=r.getResponseCode();let b=null;try{b=JSON.parse(r.getContentText());}catch(e){}if(result){result.http=http;result.providerStatus=b&&typeof b.status==='boolean'?b.status:null;}if(http>=200&&http<300&&b&&b.status===true)return true;throw Error('Fonnte HTTP '+http+': Permintaan ditolak atau belum pasti. Periksa token, perangkat dan kuota di dashboard Fonnte.');
}
function sendWhatsAppMessage_(target, message, diagnosticMethod, diagnosticResult) {
  const props = PropertiesService.getScriptProperties();
  if(waProvider_(props)==='fonnte')return sendFonnte_(props,target,message,diagnosticMethod,diagnosticResult);
  const key = (props.getProperty('WAMIFY_API_KEY') || '').trim();
  const sender = props.getProperty('WAMIFY_SENDER');
  if (!key || !sender) throw new Error('Lengkapi konfigurasi Wamify di Script Properties.');
  if (typeof message !== 'string' || !message.trim()) throw new Error('Pesan WhatsApp kosong.');

  // Wamify official Send Message contract: POST JSON, fixed field names.
  const fields = {api_key:key, sender:wamifyNumber_(sender), number:wamifyNumber_(target), message:message};
  const options = {method:'post', contentType:'application/json', payload:JSON.stringify(fields), muteHttpExceptions:true, followRedirects:false};
  let response;
  try {
    const url='https://api.wamify.my.id/send-message';
    response = diagnosticMethod==='GET' ? UrlFetchApp.fetch(url+'?'+Object.keys(fields).map(k=>encodeURIComponent(k)+'='+encodeURIComponent(fields[k])).join('&'),{method:'get',muteHttpExceptions:true,followRedirects:false}) : UrlFetchApp.fetch(url, options);
  }
  catch(e) { throw new Error('Wamify: koneksi gagal; status pengiriman belum pasti. Jangan langsung mengirim ulang.'); }
  const http = response.getResponseCode();
  if(diagnosticResult) diagnosticResult.http=http;
  let body = null;
  try { body = JSON.parse(response.getContentText()); } catch(e) {}
  if(diagnosticResult) diagnosticResult.providerStatus=body && typeof body.status==='boolean' ? body.status : null;
  if (http >= 200 && http < 300 && body && body.status === true) return true;
  // Inspect provider text internally; only fixed diagnostic labels may leave this function.
  const raw = response.getContentText().slice(0,16000).toLowerCase();
  let detail = 'Alasan penolakan belum dikenali. Periksa log provider dan nomor perangkat.';
  if (http===401 || http===403 || /api.?key|unauthori[sz]ed|invalid token|authentication/.test(raw)) detail='API Key atau izin akses ditolak.';
  else if (/disconnect|not connected|offline|session|device|sender|perangkat/.test(raw)) detail='Periksa nomor perangkat pengirim dan status Connected.';
  else if (/quota|limit|balance|saldo/.test(raw) || http===429) detail='Periksa kuota atau batas pengiriman.';
  else if (/recipient|number|phone|nomor|jid/.test(raw)) detail='Periksa nomor penerima dan apakah terdaftar di WhatsApp.';
  else if (/payload|content.type|validation|required|missing|parameter/.test(raw) || http===415) detail='Provider menolak parameter POST JSON.';
  else if (http>=500) detail='Gangguan server provider; status pengiriman belum pasti.';
  const shape = body && typeof body==='object' ? 'JSON' : 'non-JSON';
  const status = body && body.status===false ? 'false' : body && body.status===true ? 'true' : 'tidak tersedia';
  // Extract only provider error fields, never the complete response or request.
  let provider = '';
  if (body && typeof body === 'object') {
    const candidates = [body.msg, body.message, body.error && body.error.message, body.error];
    provider = candidates.find(v => typeof v === 'string' && v.trim()) || '';
  }
  // Redact known request secrets and any digit sequences, URLs and token-like strings.
  [key, fields.sender, fields.number, message].filter(Boolean).sort((a,b)=>b.length-a.length).forEach(v=>{provider=provider.split(v).join('[redacted]');});
  provider=provider.replace(/https?:[^\s]+/gi,'[URL]').replace(/\b[\w.+-]+@[\w.-]+\.[a-z]{2,}\b/gi,'[email]').replace(/\d[\d +().-]*\d|\d/g,'[angka]').replace(/[A-Za-z0-9_+/=-]{16,}/g,'[redacted]').replace(/[<>\x00-\x1f]/g,' ').trim().slice(0,240);
  const diagnostic = 'Wamify HTTP '+http+': '+detail+' Respons '+shape+'; status='+status+'.'+(provider?' Detail provider: '+provider:' Provider tidak memberikan pesan error teks.');
  console.warn('Wamify HTTP '+http+'; status='+status+'; '+detail);
  throw new Error(diagnostic);
}

function requireWamifyAdmin_(id, password) {
  const actor=resumePosm(password);
  const allowed=actor.ID===id && actor.Role==='Admin Utama';
  if (!allowed) throw new Error('Gunakan akun Admin Utama yang terdaftar untuk mengatur Wamify.');
}

function getWamifySettings(id, password) {
  requireWamifyAdmin_(id, password);
  const props = PropertiesService.getScriptProperties();
  return {provider:waProvider_(props),sender:props.getProperty('WAMIFY_SENDER')||'',hasKey:!!props.getProperty('WAMIFY_API_KEY'),hasFonnte:!!props.getProperty('FONNTE_TOKEN')};
}

function saveWamifySettings_(id, password, sender, key, provider) {
  requireWamifyAdmin_(id, password);
  const props = PropertiesService.getScriptProperties();
  provider=provider||'wamify';if(!['wamify','fonnte'].includes(provider))throw Error('Provider tidak valid.');
  if(provider==='fonnte'){const t=String(key||'').trim();if(!t&&!props.getProperty('FONNTE_TOKEN'))throw Error('Masukkan token Fonnte.');if(t)props.setProperty('FONNTE_TOKEN',t);props.setProperty('POSM_WA_PROVIDER',provider);return getWamifySettings(id,password);}
  const values = { WAMIFY_SENDER: wamifyNumber_(sender), POSM_WA_PROVIDER:provider };
  const newKey = String(key || '').trim();
  if (newKey) values.WAMIFY_API_KEY = newKey;
  else if (!props.getProperty('WAMIFY_API_KEY')) throw new Error('Masukkan API key Wamify untuk pengaturan pertama.');
  props.setProperties(values);
  return getWamifySettings(id,password);
}

function ensureAssetPhotoColumn_(sheet, photo, column = 'Photo') {
  if (!photo) return;
  if (typeof photo !== 'string' || photo.length > 47000 || !/^data:image\/jpeg;base64,[A-Za-z0-9+/]+=*$/.test(photo)) {
    throw new Error('Format foto barang tidak valid.');
  }
  ensureColumn_(sheet,column);
}

function ensureColumn_(sheet,column) {
  const last = sheet.getLastColumn();
  if (!sheet.getRange(1, 1, 1, last).getValues()[0].includes(column)) {
    if (last === sheet.getMaxColumns()) sheet.insertColumnAfter(last);
    sheet.getRange(1, last + 1).setValue(column);
  }
}

function assetIdentity_(a) {
  return JSON.stringify([a.Name,a.Brand,a.Type,a.Model].map(v=>String(v || '').trim().replace(/\s+/g,' ').toLowerCase()));
}
function resolveParent_(sheet,data) {
  ensureColumn_(sheet,'ParentID');
  const [headers,...rows]=sheet.getDataRange().getValues();
  const key=assetIdentity_(data);
  for(const row of rows) {
    const obj=Object.fromEntries(headers.map((h,i)=>[h,row[i]]));
    if(obj.ParentID && assetIdentity_(obj)===key) return obj.ParentID;
  }
  return 'BRG-'+Utilities.getUuid();
}

function addAssetNumbers_(data, numbers) {
  if (!Array.isArray(numbers) || !numbers.length) throw new Error('Masukkan nomor inventaris.');
  const qty = numbers.length > 1 ? 1 : Number(data.Qty);
  if (!Number.isInteger(qty) || qty < 0) throw new Error('Jumlah unit tidak valid.');
  {
    const sheet = checkAndCreateSheet_('Assets');
    ensureAssetPhotoColumn_(sheet, data.Photo);
    const parentID=resolveParent_(sheet,data);
    const existing = sheet.getDataRange().getValues();
    const headers = existing[0];
    const invCol = headers.indexOf('InvNo');
    const used = new Set(existing.slice(1).map(row => String(row[invCol]).trim().toUpperCase()));
    const rows = numbers.map(input => {
      const code = String(input).trim();
      if (!code || /[\r\n]/.test(code) || code.startsWith('=')) throw new Error('Nomor inventaris tidak valid.');
      if (used.has(code.toUpperCase())) throw new Error('Nomor sudah digunakan: ' + code);
      used.add(code.toUpperCase());
      const asset = Object.assign({}, data, {ID: 'AST-' + Utilities.getUuid(), ParentID:parentID, InvNo: code, Qty: qty, Status: 'PENDING_SPV'});
      return headers.map(h => asset[h] === undefined ? '' : asset[h]);
    });
    const photoIndex=headers.indexOf('Photo');
    if(photoIndex>=0 && data.Photo){const ref=storageValue_('Assets','Photo',data.Photo);rows.forEach(row=>row[photoIndex]=ref);}
    const start = sheet.getLastRow() + 1;
    const extra = start + rows.length - 1 - sheet.getMaxRows();
    if (extra > 0) sheet.insertRowsAfter(sheet.getMaxRows(), extra);
    sheet.getRange(start, invCol + 1, rows.length, 1).setNumberFormat('@');
    sheet.getRange(start, 1, rows.length, headers.length).setValues(rows);
    SpreadsheetApp.flush();
  }

}

// Shared calculation and authorization rules used by the server and offline demo.
function kpiAssignment_(actor,directory,id,team){
 if(actor.role!=='Admin Utama')throw Error('Akses penugasan ditolak.');
 const supervisor=directory.find(u=>u.id===id&&u.role==='Supervisor');
 if(!supervisor||!Array.isArray(team)||team.length>300||!team.every(x=>typeof x==='string'&&directory.some(u=>u.id===x&&u.role==='Sales')))throw Error('Supervisor atau anggota Sales tidak valid.');
 return [...new Set(team)];
}
function kpiRbac_(role, config) {
 const keys=["sales_kpi", "kpi_dashboard", "kpi_personal", "kpi_list", "kpi_target_input", "kpi_target_edit", "kpi_actual_input", "kpi_actual_edit", "kpi_products", "kpi_report", "kpi_export"];
 let m={}; if(config){try{m=JSON.parse(config.Value);if(!m||typeof m!=='object'||Array.isArray(m))throw Error('invalid');}catch(e){return Object.fromEntries(keys.map(k=>[k,false]));}}
 return Object.fromEntries(keys.map(k=>[k,Object.prototype.hasOwnProperty.call(m,k)?Array.isArray(m[k])&&m[k].includes(role):['Admin Utama','Supervisor',...(k==='kpi_personal'?['Sales']:[])].includes(role)]));
}
function kpiAuthorize_(who,actor,req,config){
 const a=kpiRbac_(who.Role,config);
 if(!["access","setRole","setAccount","setTeam"].includes(req.op)){moduleGuard_(who,"sales_kpi",req.op!=="read"); if(req.op==="products")moduleGuard_(who,"kpi_products",true); for(const k of ["kpi_target_input","kpi_target_edit","kpi_actual_input","kpi_actual_edit"])if(moduleBlocked_(who,k,true))a[k]=false;} if(actor.role==='Nonaktif'||who.Role==='Nonaktif')throw Error('Akun tidak aktif.');
 if(req.op==='access'||req.op==='setRole'||req.op==='setAccount'||req.op==='setTeam'){if(who.Role!=='Admin Utama')throw Error('Akses pengaturan ditolak.');return a;}
 if(req.view==='personal'){if(req.op!=='read'||!a.kpi_personal||(req.sales&&req.sales!==who.ID))throw Error('Akses pencapaian pribadi ditolak.');return a;}
 if(!a.sales_kpi||!a.kpi_list)throw Error('Akses daftar KPI ditolak.');
 if(req.op==='products'&&!a.kpi_products)throw Error('Akses produk ditolak.');
 if(req.op==='read'&&req.view==='dashboard'&&!a.kpi_dashboard)throw Error('Akses dashboard ditolak.');
 if(req.op==='read'&&req.view==='report'&&!a.kpi_report)throw Error('Akses laporan ditolak.');
 if(req.op==='read'&&req.view==='export'&&(!a.kpi_report||!a.kpi_export))throw Error('Akses export ditolak.');
 return a;
}
function kpiChangeAllowed_(a,field,before){return field==='product'?a.kpi_products:!!a['kpi_'+(field==='target'?'target':'actual')+'_'+(before==null?'input':'edit')];}

function kpiEngine_(actor, directory, policies, request, store) {
  const admin = actor.role === 'Admin Utama';
  const personal = request.view==='personal' || actor.role === 'Sales';
  const policy = Object.prototype.hasOwnProperty.call(policies, actor.role) ? policies[actor.role] : {};
  const target = actor.rbac ? !personal&&(actor.rbac.kpi_target_input||actor.rbac.kpi_target_edit) : admin || (!personal && (policy.target ?? (actor.role === 'Supervisor')));
  const actual = actor.rbac ? !personal&&(actor.rbac.kpi_actual_input||actor.rbac.kpi_actual_edit) : admin || (!personal && (policy.actual ?? (actor.role === 'Supervisor')));
  const products = actor.rbac ? !personal&&actor.rbac.kpi_products : admin || (!personal && (policy.products ?? (actor.role === 'Supervisor')) === true);
  const team = directory.filter(u => (personal ? u.id===actor.id : u.role==='Sales' && (admin || actor.team.includes(u.id))));
  const rights = {admin, personal, target, actual, products, rbac:actor.rbac};
  const period = request.period || store.month;
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(period)) throw Error('Periode tidak valid.');
  const op = request.op;
  if (actor.role === 'Nonaktif' || (!actor.rbac && !personal && actor.role !== 'Supervisor' && !target && !actual && !products)) throw Error('Akses modul belum diberikan.');
  if (op === 'access') {
    if (!admin) throw Error('Hanya Admin Utama dapat mengatur akses.');
    return {directory, policies};
  }
  if (!['read','write','products'].includes(op)) throw Error('Operasi KPI tidak dikenal.');
  if (request.sales==='__TEAM__') {
    if (personal || actor.role!=='Supervisor' || (actor.rbac && !actor.rbac.kpi_dashboard) || !['read','products'].includes(op)) throw Error('Akses ringkasan tim ditolak.');
    const base=kpiEngine_(actor,directory,policies,{...request,sales:'',op},store);
    const rows=team.map(u=>kpiEngine_(actor,directory,policies,{...request,op:'read',sales:u.id},store));
    for(const code of ['PF1','PF2','VALUE']) {
      const c=base.cards[code];
      for(const field of ['target','actual']) {const vals=rows.map(r=>r.cards[code][field]).filter(v=>v!=null);c[field]=vals.length?vals.reduce((a,b)=>a+b,0):null;}
      c.percent=c.target>0&&c.actual!=null?c.actual*100/c.target:null;
      c.gap=c.target!=null&&c.actual!=null?Math.max(c.target-c.actual,0):null;
      c.met=c.target>0&&c.actual!=null&&c.actual>=c.target;
      c.updated=rows.map(r=>r.cards[code].updated).filter(Boolean).sort((a,b)=>String(b.at).localeCompare(String(a.at)))[0]||null;
    }
    return {...base,sid:'__TEAM__',aggregate:true,history:[],achievementDate:null,latest:rows.map(r=>r.latest).filter(Boolean).sort((a,b)=>String(b.at).localeCompare(String(a.at)))[0]||null};
  }
  const sid = request.sales || (personal ? actor.id : team[0]?.id || '');
  if (sid && !team.some(u => u.id === sid)) throw Error('Sales berada di luar kewenangan akun ini.');
  const codes = ['PF1','PF2','VALUE'];
  const defs = {PF1:{name:'',unit:'Rp'}, PF2:{name:'',unit:'Rp'}, VALUE:{name:'Total Value',unit:'Rp'}};
  const cards = Object.fromEntries(codes.map(k => [k,{target:null,actual:null,updated:null}]));
  const history = [];
  const previousUnits = {PF1:'', PF2:'', VALUE:'Rp'};
  let latest = null;
  let achievementDate = null;
  function apply(e) {
    if (e.period !== period) return;
    if (e.sales === '' && e.field === 'product') {
      previousUnits[e.code] = e.after.unit;
      defs[e.code] = {name:e.after.name,unit:'Rp'};
      return;
    }
    if (!sid || e.sales !== sid) return;
    if(e.field === "achievementDate") { achievementDate=e.after; latest={at:e.at,by:e.by,role:e.role}; history.push(e); return; }
    const card = cards[e.code];
    const unit = e.definition?.unit ?? previousUnits[e.code];
    const monetary = e.code === 'VALUE' || e.basis === 'IDR' || /^(rp\.?|idr|rupiah)$/i.test(String(unit || '').trim());
    if (!monetary) {
      history.push({...e,definition:{name:e.definition?.name ?? defs[e.code].name,unit:unit || 'satuan lama'}});
      card[e.field] = null;
      return;
    }
    card[e.field] = e.after ?? null;
    latest = card.updated = {at:e.at, by:e.by, role:e.role};
    history.push({...e,definition:{name:e.definition?.name ?? defs[e.code].name,unit:'Rp'}});
  }
  store.events(period,sid).forEach(apply);
  const changes = [];
  if (op !== 'read') {
    if (!Array.isArray(request.changes) || request.changes.length > 7 || !request.changes.length) throw Error('Pilih nilai yang akan disimpan.');
    const seen = new Set();
    for (const c of request.changes) {
      if (!codes.includes(c.code) || seen.has(c.code + ':' + c.field)) throw Error('Perubahan KPI tidak valid.');
      seen.add(c.code + ':' + c.field);
      let before, after;
      if (op === 'products') {
        if (!products || c.code === 'VALUE' || c.field !== 'product') throw Error('Izin mengatur produk diperlukan.');
        before = defs[c.code];
        after = {name:String(c.value?.name || '').trim(), unit:'Rp'};
        if (!after.name || after.name.length > 100) throw Error('Isi nama produk yang valid.');
      } else {
        if(c.field === 'achievementDate') {
          if(!sid || !actual || c.code !== 'VALUE') throw Error('Izin pengisian tanggal tidak tersedia.');
          before=achievementDate; after=c.value;
          if(after !== null && (typeof after !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(after) || after.slice(0,7)!==period || !Number.isFinite(Date.parse(after)) || new Date(after).toISOString().slice(0,10)!==after)) throw Error('Tanggal pencapaian harus valid dan sesuai periode.');
        } else {
        if (c.code !== 'VALUE' && c.basis !== 'IDR') throw Error('Muat ulang aplikasi untuk mengisi nilai dalam rupiah.');
        if (c.definition && (c.definition.name !== defs[c.code].name || c.definition.unit !== defs[c.code].unit)) throw Error('Produk periode ini berubah. Muat ulang sebelum menyimpan.');
        if (!sid || !(c.field === 'target' ? target : c.field === 'actual' && actual)) throw Error('Izin pengisian tidak tersedia.');
        before = cards[c.code][c.field];
        after = c.value;
        if (after !== null && (typeof after !== 'number' || !Number.isFinite(after) || after < 0 || after > Number.MAX_SAFE_INTEGER)) throw Error('Nilai KPI tidak valid.');
        }
      }
      if(actor.rbac&&!kpiChangeAllowed_(actor.rbac,c.field,before))throw Error('Izin perubahan KPI ditolak.');
      const same = (x,y) => c.field === 'product' ? x?.name === y?.name && x?.unit === y?.unit : x === y;
      if (same(after,before)) continue;
      if (!same(before,c.before)) throw Error('Data telah berubah. Muat ulang sebelum menyimpan.');
      changes.push({period,sales:op === 'products' ? '' : sid,code:c.code,field:c.field,before,after,at:store.now,by:actor.name,role:actor.role,actorId:actor.id,basis:'IDR',definition:defs[c.code]});
    }
    if (changes.length) { store.append(changes); changes.forEach(apply); }
  }
  codes.forEach(code => {
    const c = cards[code];
    const complete = c.actual !== null && c.target !== null;
    c.percent = complete && c.target > 0 ? c.actual * 100 / c.target : null;
    c.gap = complete ? Math.max(c.target - c.actual,0) : null;
    c.met = complete && c.target > 0 && c.actual >= c.target;
  });
  return {rights,team:team.map(u=>({id:u.id,name:u.name})),period,sid,defs,cards,latest,achievementDate,zone:store.zone,history:history.reverse()};
}

function posmUsers_() {
  const [headers,...rows] = checkAndCreateSheet_('Users').getDataRange().getValues();
  const keys=headers.map(h=>String(h).trim());
  for(const key of ['ID','Username','Password','Name','Role']) if(!keys.includes(key)) throw Error('Kolom Users tidak ditemukan: '+key);
  return rows.map(row => Object.fromEntries(keys.map((h,i) => [h,String(row[i]).trim()]))).filter(u=>u.ID && u.Username);
}

function posmLogin(username,password) {
  return auditLock_(()=>{
  posmRateTake_('LOGIN_GLOBAL',60,60000);
  const entered=String(username || '').trim().slice(0,180);
  const user=posmUsers_().find(u=>u.Username.toLowerCase()===entered.toLowerCase());
  if(user) posmRateTake_('LOGIN:'+user.ID,5,900000);
  if (!user || !user.Password || !posmPasswordVerify_(user.Password,password)) {
    auditAppend_(user || {Username:entered},'login',{module:'Autentikasi',action:'Login'},'Gagal');
    throw Error('Username atau password salah.');
  }
  if (!icActive_(user)) {
    auditAppend_(user,'login',{module:'Autentikasi',action:'Login akun nonaktif'},'Gagal');
    throw Error('POSM_ACCOUNT_DISABLED: Akun Anda sedang dinonaktifkan oleh Administrator. Silakan hubungi Administrator untuk mengaktifkan kembali akun Anda.');
  }
  if(!posmPasswordEncoded_(user.Password)){updateRow_('Users',user.ID,{Password:posmPasswordHash_(password)});SpreadsheetApp.flush();}
  const token = Utilities.getUuid() + Utilities.getUuid();
  const now=Date.now();
  PropertiesService.getScriptProperties().setProperty('POSM_SESSION:'+token,JSON.stringify({id:user.ID,created:now,last:now}));
  posmRateClear_('LOGIN:'+user.ID);
  delete user.Password;
  {
    auditAppend_(user,'login',{module:'Autentikasi',action:'Login'},'Berhasil');
    auditTouch_(user,true);
  }
  user.canSeeLog=auditAllowed_(user);
  return {user,token};
  });
}

function posmSession_(token, returnUser) {
  if(typeof token!=='string'||! /^[a-f0-9-]{72}$/i.test(token)) throw Error('POSM_SESSION_INVALID: Sesi tidak valid.');
  const props=PropertiesService.getScriptProperties(), key='POSM_SESSION:'+token;
  const raw=props.getProperty(key), now=Date.now();
  let session; try {session=JSON.parse(raw||'null');} catch(e) {}
  const idle=21600000, maximum=21600000;
  if(!session || typeof session.id!=='string' || !Number.isFinite(session.last) || !Number.isFinite(session.created) || session.created>now || session.last>now || now-session.last>=idle || now-session.created>=maximum){props.deleteProperty(key);throw Error('POSM_SESSION_INVALID: Sesi berakhir.');}
  const user=posmUsers_().find(u=>u.ID===session.id);
  if(!user||!icActive_(user)){props.deleteProperty(key);throw Error('POSM_SESSION_INVALID: Akun tidak aktif.');}
  // Avoid rewriting the property on every read. Never recreate a revoked token.
  return returnUser === true ? user : session.id;
}

function resumePosm(token) {
  const user=posmSession_(token,true);
  if (!user) throw Error('Akun tidak ditemukan.');
  delete user.Password;
  user.canSeeLog=auditAllowed_(user);
  return user;
}

function changePosmPassword(token,oldPassword,newPassword) {
  return auditLock_(()=>{
    const id=posmSession_(token), user=posmUsers_().find(u=>u.ID===id);
    return auditOperation_(user,{module:'Akun pengguna',action:'Mengubah kata sandi',object:id},()=>{
      posmRateTake_('CHANGE:'+id,5,900000);
      if(!posmPasswordVerify_(user.Password,oldPassword)) throw Error('Periksa password lama.');
      posmValidateNewPassword_(newPassword);
      updateRow_('Users',id,{Password:posmPasswordHash_(newPassword)});
      posmRevokeSessions_(id,token);
      posmRateClear_('CHANGE:'+id);
      return true;
    });
  });
}

function kpiEndSession(token) {
  if (!token) return;
  auditLock_(()=>{
    const actor=resumePosm(token);
    PropertiesService.getScriptProperties().deleteProperty('POSM_SESSION:'+token);
    CacheService.getScriptCache().remove('POSM_SESSION:'+token);
    auditAppend_(actor,'login',{module:'Autentikasi',action:'Logout'},'Berhasil');
    auditTouch_(actor,false);
  });
}

function guardUserWrite_(token,id,data,action) {
  const actorId=posmSession_(token);
  const user = posmUsers_().find(u => u.ID === actorId);
  if (user && (user.Role === 'Admin Utama' ||
      (action === 'save' && user.Role === 'Supervisor' && data.Role !== 'Admin Utama' && data.ReqID))) return;
  throw Error('Akses pengelolaan akun ditolak.');
}

function startPosmReset(username,method) {
  const job=auditLock_(()=>{
    posmRateTake_('OTP_SEND_GLOBAL',20,60000);
    if(!['WA','EMAIL'].includes(method))throw Error('Metode OTP tidak valid.');
    const user=posmUsers_().find(u=>u.Username.toLowerCase()===String(username||'').trim().toLowerCase());
    if(!user||!icActive_(user))throw Error('Akun tidak ditemukan atau tidak aktif.');
    const cache=CacheService.getScriptCache();
    if(cache.get('RESET_WAIT:'+user.ID))throw Error('Tunggu 60 detik sebelum meminta kode lagi.');
    posmRateTake_('OTP_SEND:'+user.ID,3,900000);
    const code=String(100000+parseInt(Utilities.getUuid().slice(0,8),16)%900000);
    cache.put('RESET_WAIT:'+user.ID,'1',60);
    cache.put('RESET:'+user.ID,code,300);
    return {user,code};
  });
  try {
    if(method==='WA'){if(sendWhatsAppMessage_(job.user.Phone,'Kode pemulihan POSM: '+job.code)!==true)throw Error('Pengiriman OTP belum terkonfirmasi.');}
    else MailApp.sendEmail(job.user.Email,'Pemulihan akun POSM','Kode pemulihan: '+job.code);
  }catch(e){auditLock_(()=>{const c=CacheService.getScriptCache(),k='RESET:'+job.user.ID;if(c.get(k)===job.code)c.remove(k);});throw Error('Pengiriman OTP gagal. Coba lagi setelah jeda.');}
}

function finishPosmReset(id,code,password) {
  const lock=LockService.getScriptLock(); lock.waitLock(10000);
  try {
    posmRateTake_('OTP_VERIFY_GLOBAL',60,60000);
    const user=posmUsers_().find(u=>u.ID===id);if(!user||!icActive_(user))throw Error('Kode tidak valid.');
    posmRateTake_('OTP_VERIFY:'+id,5,900000);
    const cache=CacheService.getScriptCache(), key='RESET:'+id, expected=cache.get(key);
    cache.remove(key);
    if (!expected || expected !== code) throw Error('Kode tidak valid. Minta kode baru.');
    posmValidateNewPassword_(password);
    updateRow_('Users',id,{Password:posmPasswordHash_(password)});
    posmRevokeSessions_(id);
  } finally {lock.releaseLock();}
}

function kpiAccounts_() {
  const props = PropertiesService.getScriptProperties().getProperties();
  const directory = posmUsers_().map(user => {
    let map={};try{map=JSON.parse(props['KPI_USER:'+user.ID] || '{}')||{};}catch(e){}
    const role = !icActive_(user) || map.role === 'Nonaktif' || user.Role === 'Nonaktif' ? 'Nonaktif' : user.Role;
    return {id:user.ID,username:user.Username,name:user.Name,email:user.Email,role,team:Array.isArray(map.team)?map.team:[]};
  });
  const rootId=props.KPI_ADMIN_ID || directory.find(u=>u.role==='Admin Utama')?.id;
  directory.sort((a,b)=>Number(b.id===rootId)-Number(a.id===rootId));
  const policies = Object.create(null);
  Object.keys(props).filter(k=>k.startsWith('KPI_ROLE:')).forEach(k=>policies[k.slice(9)]=JSON.parse(props[k]));
  return {directory,policies,root:{id:rootId}};
}

// Called under the KPI script lock. Publish the copied ledger only after the copy completes.
function kpiSheet_() {
  const book=getDatabase_(), name='Sales_KPI';
  const existing=book.getSheetByName(name);
  if (existing) return existing;
  const oldId=PropertiesService.getScriptProperties().getProperty('KPI_BOOK_ID');
  if (oldId) {
    const source=SpreadsheetApp.openById(oldId).getSheetByName('Perubahan');
    if (!source) throw Error('Sheet Perubahan pada file KPI lama tidak ditemukan.');
    return source.copyTo(book).setName(name);
  }
  const sheet=book.insertSheet(name);
  sheet.appendRow(['Periode','Sales ID','Perubahan JSON']);
  return sheet;
}

function kpiRpc(token,req) {
  if(req && req.op==='templateCenter') return tcRpc_(token,req);
  // Branding uses the existing public RPC; do not acquire the KPI lock first.
  if (req && req.op === "brandingSave") return savePosmBranding(token,req.data);
  if (req && req.op === "brandingGet") { resumePosm(token); return getPosmBranding(); }
  const lock=LockService.getScriptLock();
  lock.waitLock(30000);
  let who;
  try {
    who=resumePosm(token);
    const state=kpiAccounts_();
    const id=posmSession_(token);
    const actor=state.directory.find(u=>u.id===id);
    if (!actor) throw Error('Akun tidak aktif.');
    actor.rbac=kpiAuthorize_(who,actor,req,auditRow_('Config','MenuPermissions'));
    if(req.op==='setTeam'){
      const team=kpiAssignment_(actor,state.directory,req.id,req.team);
      const props=PropertiesService.getScriptProperties(), key='KPI_USER:'+req.id;
      const old=state.directory.find(u=>u.id===req.id);
      const value=JSON.stringify({...old,team});if(Utilities.newBlob(value).getBytes().length>8500)throw Error('Penugasan terlalu besar.');
      props.setProperty(key,value);
      auditAppend_(who,'activity',{module:'Hak akses KPI',action:'Mengubah penugasan Sales',object:req.id,before:old.team,after:team},'Berhasil');
      return {directory:kpiAccounts_().directory,policies:state.policies};
    }
    if (req.op==='setRole' || req.op==='setAccount') {
      if (actor.role!=='Admin Utama') throw Error('Akses pengaturan ditolak.');
      const props=PropertiesService.getScriptProperties();
      let prior,updated,roleLabel;
      if (req.op==='setRole') {
        const role=String(req.role || '').trim();
        if (!role || role.length>80 || ['Admin Utama','Sales','Nonaktif','__proto__','constructor','prototype'].includes(role)) throw Error('Role tidak valid.');
        roleLabel=role; prior=state.policies[role] || {};updated={target:req.target===true,actual:req.actual===true,products:req.products===true};
        props.setProperty('KPI_ROLE:'+role,JSON.stringify({target:req.target===true,actual:req.actual===true,products:req.products===true}));
      } else {
        const u=req.account;
        if (!u || !/^[\w.-]{1,120}$/.test(u.id) || u.id===state.root.id || !u.role || !u.name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(u.email)) throw Error('Periksa ID, nama, role dan email akun.');
        const email=u.email.trim().toLowerCase();
        if (state.directory.some(x=>x.id!==u.id && x.email===email)) throw Error('Email tersebut sudah digunakan.');
        if (!Array.isArray(u.team) || !u.team.every(s=>state.directory.some(x=>x.id===s && x.role==='Sales'))) throw Error('Daftarkan akun sales sebelum menetapkan tim.');
        const old=state.directory.find(x=>x.id===u.id); prior={role:old?.role,team:old?.team}; updated={role:u.role,team:u.role==='Sales'?[]:[...new Set(u.team)]};
        props.setProperty('KPI_USER:'+u.id,JSON.stringify({id:u.id,name:u.name,email,role:u.role,team:u.role==='Sales'?[]:[...new Set(u.team)]}));
      }
      auditAppend_(who,'activity',{module:'Hak akses KPI',action:req.op==='setRole'?'Mengubah izin role':'Mengubah penugasan',object:req.op==='setRole'?roleLabel:req.account.id,before:prior,after:updated},'Berhasil');
      auditTouch_(who,false);
      const fresh=kpiAccounts_();
      return {directory:fresh.directory,policies:fresh.policies};
    }
    if(req.op==='access')return {directory:state.directory,policies:state.policies};
    const zone=Session.getScriptTimeZone(), now=new Date();
    const sheet=kpiSheet_();
    const store={month:Utilities.formatDate(now,zone,'yyyy-MM'),zone,now:now.toISOString(),
      events(period,sid) {
        if (sheet.getLastRow()<2) return [];
        return sheet.getRange(2,1,sheet.getLastRow()-1,3).getValues()
          .filter(r=>String(r[0]).startsWith('M') && (r[1]==='P' || r[1]==='S'+sid)).map(r=>JSON.parse(r[2]));
      },
      append(events) {
        const start=sheet.getLastRow()+1, end=start+events.length-1;
        if (end>sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(),end-sheet.getMaxRows());
        sheet.getRange(start,1,events.length,3).setValues(events.map(e=>['M'+e.period,e.sales?'S'+e.sales:'P',JSON.stringify(e)]));
        SpreadsheetApp.flush();
        for (const e of events) auditAppend_(who,'activity',auditKpiChange(e,state.directory.find(u=>u.id===e.sales)?.name || ''),'Berhasil');
        auditTouch_(who,false);
      }};
    return kpiEngine_(actor,state.directory,state.policies,req,store);
  } catch(e){
    if(who) auditAppend_(who,'activity',{module:'Pencapaian Sales',action:({read:'Melihat KPI',write:'Mengubah KPI',products:'Mengubah produk',access:'Melihat izin',setAccount:'Mengubah penugasan',setRole:'Mengubah izin role'})[req?.op] || 'Mengakses KPI',object:String(req?.sales || '').slice(0,120)},auditOutcome(e));
    throw e;
  } finally {lock.releaseLock();}
}

const auditFields = ['ID','InvNo','Name','Username','Role','Brand','Category','UOM','MinStock','InitialStock','Qty','Condition','Location','ActualLocation','Type','Status','UserID','ItemID','AssetID','AuditID','ParentID','Title'];
const auditModules = {Users:'Akun pengguna',Items:'Master barang',Assets:'Inventaris',Asset_Transactions:'Serah terima aset',Transactions:'Transaksi POSM',Config:'Pengaturan',Audits:'Audit aset',Audit_Responses:'Audit aset'};
function auditProjection(row) {
  return Object.fromEntries(auditFields.filter(k=>row && ['string','number','boolean'].includes(typeof row[k])).map(k=>[k,typeof row[k]==='string'?row[k].slice(0,180):row[k]]));
}
function auditChange(table,verb,id,old,row) {
  const obj=row || old || {};
  const types={REQ:'Permintaan barang',RET:'Pengembalian barang',OPNAME:'Stok opname'};
  const status=row?.Status;
  let action={save:'Menambah',update:'Mengubah',delete:'Menghapus'}[verb];
  if (verb==='update' && status!==old?.Status) {
    if (['APPROVED','PENDING_SPV'].includes(status)) action='Menyetujui pengajuan';
    if (status==='REJECTED') action='Menolak pengajuan';
  }
  if (verb==='save' && table==='Transactions') action={REQ:'Mengajukan permintaan',RET:'Mengajukan pengembalian',OPNAME:'Mencatat stok opname'}[obj.Type] || action;
  if (verb==='save' && table==='Asset_Transactions') action=obj.Type==='DISTRIBUTE'?'Mengajukan serah terima':'Mengajukan pengembalian aset';
  if (table==='Users' && old && row && row.Role!==old.Role) action='Mengubah role';
  const before=auditProjection(old),after=auditProjection(row);
  if (verb==='update') Object.keys(before).forEach(k=>{if(before[k]===after[k]){delete before[k];delete after[k];}});
  return {module:table==='Transactions' && Object.prototype.hasOwnProperty.call(types,obj.Type)?types[obj.Type]:auditModules[table] || 'Aplikasi',
    action,object:String(id || '').slice(0,180),subject:obj.UserID || (table==='Users'?obj.ID:'') || '',inv:obj.InvNo || '',before,after};
}
function auditKpiChange(e,name) {
  const product=e.field==='product';
  const field={product:'nama produk',actual:'pencapaian',target:'target',achievementDate:'tanggal pencapaian'}[e.field];
  return {module:'Pencapaian Sales',action:'Memperbarui '+field,object:e.code,subject:e.sales,subjectName:name,
    period:e.period,before:{[field]:product?e.before?.name:e.before},after:{[field]:product?e.after.name:e.after}};
}
function auditOutcome(error) {
  return /izin|akses|kewenangan|hanya admin|sesi berakhir|admin utama yang terdaftar/i.test(String(error.message))?'Ditolak':'Gagal';
}
function auditLock_(work) {
  const lock=LockService.getScriptLock();
  lock.waitLock(30000);
  try {return work();} finally {try {SpreadsheetApp.flush();} finally {lock.releaseLock();}}
}
function auditSheet_(name,headers) {
  const book=getDatabase_();
  let sheet=book.getSheetByName(name);
  if (!sheet) {sheet=book.insertSheet(name);sheet.appendRow(headers);}
  return sheet;
}
function auditRoles_() {
  return JSON.parse(PropertiesService.getScriptProperties().getProperty('POSM_LOG_READ_ROLES') || '[]');
}
function auditAllowed_(actor) {
  return actor.Role==='Admin Utama' || auditRoles_().includes(actor.Role);
}
// JSON cells keep text inert, including usernames beginning with spreadsheet formula characters.
function auditAppend_(actor,group,event,result) {
  const entry={...event,group,result,at:new Date().toISOString(),mode:'Operasional',
    actorId:actor.ID || '',name:actor.Name || '',username:actor.Username || '',role:actor.Role || ''};
  auditSheet_('Log_Sistem',['Peristiwa JSON']).appendRow([JSON.stringify(entry)]);
  SpreadsheetApp.flush();
}
function auditTouch_(actor,login) {
  const sheet=auditSheet_('Log_Aktif',['ID JSON','Login terakhir','Aktivitas terakhir']);
  const id=JSON.stringify(actor.ID), rows=sheet.getDataRange().getValues();
  const i=rows.findIndex(r=>r[0]===id), now=new Date().toISOString();
  const row=[id,login?now:(i>0?rows[i][1]:''),now];
  if(i>0) sheet.getRange(i+1,1,1,3).setValues([row]); else sheet.appendRow(row);
}
function posmInteraction(token) {
  return auditLock_(()=>{const actor=resumePosm(token);auditTouch_(actor,false);return true;});
}
function readSystemLog(token) {
  return auditLock_(()=>{
    const actor=resumePosm(token);
    if (!auditAllowed_(actor)) {
      auditAppend_(actor,'activity',{module:'Log Sistem',action:'Melihat log',object:'Log Sistem'},'Ditolak');
      throw Error('Akses Log Sistem ditolak.');
    }
    const book=getDatabase_();
    const records=(book.getSheetByName('Log_Sistem')?.getDataRange().getValues() || []).slice(1).map(r=>JSON.parse(r[0])).reverse();
    const ledger=book.getSheetByName('Sales_KPI');
    if(ledger && ledger.getLastRow()>1){
      for(const row of ledger.getRange(2,2,ledger.getLastRow()-1,2).getValues()){
        if(row[0]==='B:Upload Excel')records.push(JSON.parse(row[1]));
      }
      records.sort((a,b)=>b.at.localeCompare(a.at));
    }
    const trx=book.getSheetByName('Transactions');
    if(trx && trx.getLastRow()>1){
      const idx=trx.getRange(1,1,1,trx.getLastColumn()).getValues()[0].indexOf('MovementLog');
      if(idx>=0)for(const [entry] of trx.getRange(2,idx+1,trx.getLastRow()-1,1).getValues())if(entry)records.push(JSON.parse(entry));
      records.sort((a,b)=>b.at.localeCompare(a.at));
    }
    const presence=new Map((book.getSheetByName('Log_Aktif')?.getDataRange().getValues() || []).slice(1).map(r=>[JSON.parse(r[0]),r]));
    const users=posmUsers_().map(u=>{
      const row=presence.get(u.ID);
      return {name:u.Name,username:u.Username,role:u.Role,login:row?.[1]?new Date(row[1]).toISOString():'',at:row?.[2]?new Date(row[2]).toISOString():''};
    });
    return {records,users,roles:auditRoles_(),now:Date.now(),zone:Session.getScriptTimeZone(),admin:actor.Role==='Admin Utama'};
  });
}
function saveLogRoles(token,roles) {
  return auditLock_(()=>{
    const actor=resumePosm(token), event={module:'Log Sistem',action:'Mengubah izin Lihat Log Sistem',object:'Lihat Log Sistem'};
    if(actor.Role!=='Admin Utama'){auditAppend_(actor,'activity',event,'Ditolak');throw Error('Akses ditolak.');}
    if(!Array.isArray(roles) || roles.some(r=>typeof r!=='string' || !r.trim() || r.length>80)){auditAppend_(actor,'activity',event,'Gagal');throw Error('Role tidak valid.');}
    const before=auditRoles_(),after=[...new Set(roles.filter(r=>r!=='Admin Utama'))];
    PropertiesService.getScriptProperties().setProperty('POSM_LOG_READ_ROLES',JSON.stringify(after));
    auditAppend_(actor,'activity',{...event,before:{role:before},after:{role:after}},'Berhasil');
    return true;
  });
}
function auditRow_(table,id) {
  const [headers,...rows]=checkAndCreateSheet_(table).getDataRange().getValues();
  const idx=headers.indexOf(table==='Config'?'Key':'ID');
  const row=rows.find(r=>String(r[idx])===String(id));
  return row?Object.fromEntries(headers.map((h,i)=>[h,row[i]])):null;
}
// Generic RPC write boundary: transaction identity and approval state are server controlled.
function posmHolding_(rows,user,item,asset){
 let balance=0;
 for(const t of rows){if(t.Status!=='APPROVED'||String(t.UserID)!==String(user)||String(t[asset?'AssetID':'ItemID'])!==String(item))continue;
  const sign=t.Type===(asset?'DISTRIBUTE':'REQ')?1:t.Type===(asset?'RETURN':'RET')?-1:0;if(!sign)continue;
  const q=Number(t.Qty);if(!Number.isSafeInteger(q)||q<=0)throw Error('Riwayat jumlah tidak valid.');balance+=sign*q;if(!Number.isSafeInteger(balance))throw Error('Saldo tidak valid.');
 }return balance;
}
function posmAssetApprovalPlan_(actor,old,data,asset,rows){
 if(!old||old.Status!=='PENDING_SPV'||!['DISTRIBUTE','RETURN'].includes(old.Type)||!['APPROVED','REJECTED'].includes(data.Status)||Object.keys(data).some(k=>!['Status','Notes'].includes(k)))throw Error('Mutasi aset tidak valid.');
 if(!['Admin Utama','Supervisor'].includes(actor.Role)||String(actor.ID)===String(old.AdminID))throw Error('Izin approval aset ditolak.');
 if(data.Status==='REJECTED')return null;
 if(!asset||asset.Status!=='APPROVED')throw Error('Aset tidak aktif.');
 const q=Number(old.Qty),stock=Number(asset.Qty);if(!Number.isSafeInteger(q)||q<=0||!Number.isSafeInteger(stock)||stock<0)throw Error('Jumlah aset tidak valid.');
 if(old.Type==='RETURN'&&posmHolding_(rows,old.UserID,old.AssetID,true)<q)throw Error('Pengembalian melebihi kepemilikan aset.');
 const next=stock+(old.Type==='RETURN'?q:-q);if(!Number.isSafeInteger(next)||next<0)throw Error('Stok aset tidak mencukupi.');return next;
}
function posmEndpointTransaction_(actor,verb,old,data){
 if(!actor||!actor.ID)throw Error('Akses ditolak.');
 if(verb==='delete')throw Error('Riwayat transaksi tidak boleh dihapus.');
 if(!data||typeof data!=='object'||Array.isArray(data))throw Error('Data tidak valid.');
 if(verb==='save'){
  if(!['REQ','RET','OPNAME'].includes(data.Type)||String(data.UserID)!==String(actor.ID)||data.Status!==(data.Type==='OPNAME'?'PENDING_SPV':'PENDING_ADMIN'))throw Error('Identitas atau status tidak valid.');
  if(!Number.isSafeInteger(data.Qty)||data.Qty===0||(data.Type!=='OPNAME'&&data.Qty<0)||!auditRow_('Items',data.ItemID))throw Error('Barang atau jumlah tidak valid.');
  if(data.ApproveAdmin||data.ApproveSPV)throw Error('Persetujuan tidak valid.');
  if(data.Type==='RET'&&posmHolding_(icSource_('Transactions'),actor.ID,data.ItemID,false)<data.Qty)throw Error('Pengembalian melebihi kepemilikan POSM.');
  data.Date=new Date().toISOString();return;
 }
 if(verb!=='update'||!old||!['REQ','RET','OPNAME'].includes(old.Type))throw Error('Transaksi tidak valid.');
 if(Object.keys(data).some(k=>!['Status','Notes','ApproveAdmin','ApproveSPV'].includes(k)))throw Error('Identitas transaksi tidak boleh diubah.');
 const stage=old.Status, next=data.Status;
 if(!((stage==='PENDING_ADMIN'&&['PENDING_SPV','REJECTED'].includes(next))||(stage==='PENDING_SPV'&&['APPROVED','REJECTED'].includes(next))))throw Error('Perubahan status tidak valid.');
 if(actor.Role!=='Admin Utama'&&actor.Role!==(stage==='PENDING_ADMIN'?'Admin Gudang':'Supervisor'))throw Error('Izin persetujuan diperlukan.');
 if(String(old.UserID)===String(actor.ID))throw Error('Tidak dapat menyetujui transaksi sendiri.');
 delete data.ApproveAdmin;delete data.ApproveSPV;
 if(next==='PENDING_SPV')data.ApproveAdmin=actor.Name;
 if(next==='APPROVED')data.ApproveSPV=actor.Name;
 if(next==='APPROVED'){
  const stock=posmCoreStock_(icSource_('Items'),icSource_('Transactions'));
  if(!Object.prototype.hasOwnProperty.call(stock,String(old.ItemID)))throw Error('Barang tidak ditemukan.');
  const q=Number(old.Qty);if(!Number.isSafeInteger(q)||q===0||(old.Type!=='OPNAME'&&q<0))throw Error('Jumlah transaksi tidak valid.');
  if(old.Type==='RET'&&posmHolding_(icSource_('Transactions'),old.UserID,old.ItemID,false)<q)throw Error('Pengembalian melebihi kepemilikan POSM.');
  if(stock[String(old.ItemID)]+(old.Type==='REQ'?-q:q)<0)throw Error('Stok tidak mencukupi.');
 }
}
function posmEndpointConfig_(actor,key){
 if(key==='PendingUsers')return;
 if(actor.Role!=='Admin Utama'||!['RoleList','PositionList','MenuPermissions','EnableRegistration','CekInventarisAccess'].includes(key))throw Error('Akses konfigurasi ditolak.');
}
function posmReturnNumber_(rows,now){
 const prefix='RET-'+Utilities.formatDate(now,'Asia/Jakarta','yyyyMM')+'-';
 let max=0;
 for(const row of rows){const id=String(row.ID||'');if(id.startsWith(prefix)&&/^\d{5}$/.test(id.slice(prefix.length)))max=Math.max(max,Number(id.slice(prefix.length)));}
 if(max>=99999)throw Error('Nomor retur bulan ini habis.');
 return prefix+String(max+1).padStart(5,'0');
}
function posmReturnPreview(token){
 return auditLock_(()=>{const actor=resumePosm(token);requireMenu_(actor,'return_form');return posmReturnNumber_(icSource_('Transactions'),new Date());});
}
function auditWrite_(table,verb,id,data,token,work) {
  return auditLock_(()=>{
    const actor=resumePosm(token);
    let event={module:auditModules[table] || 'Aplikasi',action:'Mengubah data',object:''};
    try {
      if (!Object.prototype.hasOwnProperty.call(auditModules,table)) throw Error('Akses tabel ditolak.');
      if(table==='Transactions'&&verb==='save'&&data?.Type==='RET'){requireMenu_(actor,'return_form');id=posmReturnNumber_(icSource_('Transactions'),new Date());data.ID=id;}
      const old=auditRow_(table,id);
      if(table==='Users'&&data&&['Status','Active','AccountStatusReason','AccountStatusAt','AccountStatusBy'].some(k=>Object.prototype.hasOwnProperty.call(data,k)))throw Error('Gunakan pengaturan status akun resmi.');
      if(table==='Config'){posmEndpointConfig_(actor,id);if(verb!=='update'||!data||Object.keys(data).some(k=>k!=='Value'))throw Error('Gunakan pengaturan resmi.');if(id!=='PendingUsers')throw Error('Gunakan pengaturan sistem.');}
      if(verb==='update'&&data&&Object.prototype.hasOwnProperty.call(data,'ID')&&String(data.ID)!==String(id))throw Error('ID tidak boleh diubah.');
      if(verb==='save' && (!id || old))throw Error('ID kosong atau sudah terdaftar. Muat ulang sebelum mencoba lagi.');
      const menu=({Items:'items',Assets:'assets_master',Asset_Transactions:'assets_mutasi',Audits:'cek_inventaris',Audit_Responses:'cek_inventaris',Config:id==='PendingUsers'?'approve_users':'settings'})[table];
      if(menu) requireMenu_(actor,menu);
      if(table==='Config' && ['MenuPermissions','RoleList'].includes(id) && actor.Role!=='Admin Utama') throw Error('Hanya Admin Utama dapat mengubah hak akses.');
      if(table==='Transactions'){
        const type=old?.Type || data?.Type;
        requireMenu_(actor,({REQ:verb==='save'?'request_form':(verb==='update' && ['PENDING_SPV','APPROVED','REJECTED'].includes(data?.Status)?'request_approval':'request_list'),RET:verb==='save'?'return_form':'return_list',OPNAME:'opname'})[type] || 'mutasi');
        if(type==='REQ' && verb!=='save' && !['Admin Utama','Admin Gudang','Supervisor'].includes(actor.Role)) throw Error('Izin pengelolaan permintaan diperlukan.');
        if(verb==='save' && ['REQ','RET','OPNAME'].includes(type) && (String(data.UserID)!==actor.ID || data.Status!==(type==='OPNAME'?'PENDING_SPV':'PENDING_ADMIN')))throw Error('Identitas atau status pengajuan tidak valid.');
      }
      if(table==='Transactions')posmEndpointTransaction_(actor,verb,old,data);
      let assetPlan=null,assetBefore=null;
      if(table==='Asset_Transactions'){
        if(verb==='delete')throw Error('Riwayat aset tidak boleh dihapus.');
        if(verb==='save'){
          if(!data||!['DISTRIBUTE','RETURN'].includes(data.Type)||data.Status!=='PENDING_SPV'||!Number.isSafeInteger(data.Qty)||data.Qty<=0||!posmUsers_().some(u=>String(u.ID)===String(data.UserID)&&icActive_(u)))throw Error('Pengajuan aset tidak valid.');
          const a=auditRow_('Assets',data.AssetID);if(!a||a.Status!=='APPROVED')throw Error('Aset tidak aktif.');
          if(data.Type==='DISTRIBUTE'&&Number(a.Qty)<data.Qty||data.Type==='RETURN'&&posmHolding_(icSource_('Asset_Transactions'),data.UserID,data.AssetID,true)<data.Qty)throw Error('Jumlah aset tidak mencukupi.');
          data.AdminID=actor.ID;data.Date=new Date().toISOString();
        }else if(verb==='update'){
          assetBefore=old&&auditRow_('Assets',old.AssetID);assetPlan=posmAssetApprovalPlan_(actor,old,data,assetBefore,icSource_('Asset_Transactions'));
        }else throw Error('Aksi aset tidak valid.');
      }

      if(table==='Transactions' && verb==='update' && data.Status && ['APPROVED','REJECTED'].includes(old?.Status))throw Error('Transaksi telah diproses. Muat ulang.');

      if(verb==='update' && !old && table!=='Config' || verb==='delete' && !old) throw Error('Objek tidak ditemukan.');
      if(table==='Transactions' && ([old?.Type,data?.Type].some(t=>t==='IN' || t==='OUT') || data?.MovementLog || data?.ProofPhoto))
        throw Error('Gunakan formulir Mutasi Stok POSM.');
      const next=verb==='delete'?null:{...old,...data};
      event=auditChange(table,verb,id,old,next);

      if (event.subject) event.subjectName=posmUsers_().find(u=>u.ID===event.subject)?.Name || '';
      if (next?.AssetID || old?.AssetID) event.inv=auditRow_('Assets',next?.AssetID || old.AssetID)?.InvNo || '';
      if (table==='Config' && ['RoleList','PositionList','EnableRegistration'].includes(id))
        Object.assign(event,{before:{nilai:old?.Value ?? null},after:{nilai:next?.Value ?? null}});
      if (verb==='update' && ['Transactions','Assets','Asset_Transactions'].includes(table) &&
          ['PENDING_SPV','APPROVED','REJECTED'].includes(data.Status) && data.Status!==old?.Status) {
        const required=old?.Status==='PENDING_ADMIN'?'Admin Gudang':'Supervisor';
        if(actor.Role!=='Admin Utama' && actor.Role!==required) throw Error('Izin persetujuan diperlukan.');
      }
      if(assetPlan!==null){
        updateRow_('Assets',old.AssetID,{Qty:assetPlan});
        try{work();SpreadsheetApp.flush();}catch(e){
          // Do not reverse a committed approval after an ambiguous write failure.
          const latest=auditRow_('Asset_Transactions',id);
          if(latest&&latest.Status==='PENDING_SPV'){updateRow_('Assets',old.AssetID,{Qty:assetBefore.Qty});SpreadsheetApp.flush();}
          throw e;
        }
      }else work();
      SpreadsheetApp.flush();
      if(['Transactions','Asset_Transactions'].includes(table)&&verb!=='delete'&&next?.Status==='APPROVED'&&old?.Status!=='APPROVED')tcAutoArchiveSafe_(table,id,actor);
    } catch(e){auditAppend_(actor,'activity',event,auditOutcome(e));throw e;}
    auditAppend_(actor,'activity',event,'Berhasil');
    if(actor.ID) auditTouch_(actor,false);
  });
}
function saveData(table,data,token) {
  auditWrite_(table,'save',data.ID || data.Key,data,token,()=>saveData_(table,data,token));
  return getAllData(token);
}
function updateData(table,id,data,token) {
  auditWrite_(table,'update',id,data,token,()=>updateData_(table,id,data,token));
  return getAllData(token);
}
function deleteData(table,id,token) {
  auditWrite_(table,'delete',id,null,token,()=>deleteData_(table,id,token));
  return getAllData(token);
}
function auditOperation_(actor,event,work) {
  let value;
  try {value=work();SpreadsheetApp.flush();}
  catch(e){auditAppend_(actor,'activity',event,auditOutcome(e));throw e;}
  auditAppend_(actor,'activity',event,'Berhasil');auditTouch_(actor,false);
  return value;
}
function addAssetNumbers(data,numbers,token) {
  auditLock_(()=>{
    const actor=resumePosm(token), event={module:'Inventaris',action:'Menambah nomor inventaris',object:String(data.Name || '').slice(0,180),after:{nomor:(Array.isArray(numbers)?numbers:[]).map(v=>String(v).slice(0,100)).join(', ').slice(0,5000)}};
    auditOperation_(actor,event,()=>{requireMenu_(actor,'assets_master');return addAssetNumbers_(data,numbers);});
  });
  return getAllData(token);
}
function auditSetting_(key,value) {
  if (value==null) return null;
  if (key!=='MenuPermissions') return String(value).slice(0,1500);
  const safe={};
  try {
    const parsed=JSON.parse(value);
    for(const menu of ['dashboard','request','request_form','request_list','request_approval','stock','return','return_form','return_list','mutasi','opname','items','assets_master','assets_mutasi','cek_inventaris','laporan','approve_users','users','settings',...Object.keys(kpiRbac_('Admin Utama',null)),...IC_PERMS_]){
      if(Array.isArray(parsed[menu])) safe[menu]=parsed[menu].filter(r=>typeof r==='string' && r.length<=80);
    }
  } catch (_) {return null;}
  return JSON.stringify(safe);
}
function updateConfigBulk(configs,token) {
  auditLock_(()=>{
    const actor=resumePosm(token), event={module:'Pengaturan',action:'Mengubah pengaturan aplikasi',object:'Pengaturan aplikasi',before:{},after:{}};
    auditOperation_(actor,event,()=>{
      requireMenu_(actor,'settings');
      if(!Array.isArray(configs)||!configs.length||configs.length>5)throw Error('Konfigurasi tidak valid.');
      for(const item of configs) {
        if(!item||item.Key==='PendingUsers')throw Error('Konfigurasi tidak valid.');
        posmEndpointConfig_(actor,item.Key);
        if(['MenuPermissions','RoleList'].includes(item.Key) && actor.Role!=='Admin Utama') throw Error('Hanya Admin Utama dapat mengubah hak akses.');
        if(['MenuPermissions','RoleList','PositionList','EnableRegistration'].includes(item.Key)){
          event.before[item.Key]=auditSetting_(item.Key,auditRow_('Config',item.Key)?.Value);
          event.after[item.Key]=auditSetting_(item.Key,item.Value);
        }
      }
      const permission = configs.find(item=>item.Key==='MenuPermissions');
      if(permission){
        const parsed=JSON.parse(permission.Value);
        if(!parsed || Array.isArray(parsed) || typeof parsed!=='object' || Object.values(parsed).some(v=>!Array.isArray(v)||v.some(r=>typeof r!=='string'))) throw Error('Format RBAC tidak valid.');
      }
      updateConfigBulk_(configs);
      SpreadsheetApp.flush();
      if(permission){
        const stored=auditRow_('Config','MenuPermissions');
        if(!stored || String(stored.Value)!==String(permission.Value)) throw Error('Verifikasi penyimpanan RBAC gagal. Periksa sheet Config.');
      }
    });
  });
  return getAllData(token);
}
function saveWamifySettings(id,token,sender,key,provider) {
  return auditLock_(()=>auditOperation_(resumePosm(token),{module:'Pengaturan',action:'Mengubah pengaturan Wamify',object:'Wamify'},()=>saveWamifySettings_(id,token,sender,key,provider)));
}

const uploadHeaders=['Username Sales','Tahun','Bulan','Target PF 1','Target PF 2','Target Total Value','Pencapaian PF 1','Pencapaian PF 2','Pencapaian Total Value'];
const uploadCodes=['PF1','PF2','VALUE'];
function uploadPlan_(actor,state,period,rows,history) {
  const errors=[],changes=[],seen=new Set(),scope=new Set(),periods=new Set();
  const read=(p,sales)=>kpiEngine_(actor,state.directory,state.policies,{op:'read',period:p,sales},{month:p,events:(_,id)=>history.filter(e=>e.period===p&&(!e.sales||e.sales===id))});
  const base=read(period,'');
  if(base.rights.personal||!(base.rights.actual||base.rights.target))throw Error('Izin update KPI diperlukan.');
  const team=state.directory.filter(u=>base.team.some(x=>x.id===u.id)),names=new Map();
  team.forEach(u=>{const k=String(u.username||'').trim().toLowerCase();names.set(k,names.has(k)?null:u);});
  const issue=(r,c,reason)=>errors.push({row:r,column:uploadHeaders[c]||'Kolom tambahan',reason});
  const header=rows.find(r=>r.n===1)?.cells||[];
  uploadHeaders.forEach((h,i)=>{if(header[i]?.t!=='s'||header[i].v!==h)issue(1,i,'Judul harus persis '+h);});
  const filled=c=>!!c&&c.t!=='z'&&!(c.t==='s'&&c.v==='');
  const months=['januari','februari','maret','april','mei','juni','juli','agustus','september','oktober','november','desember'];
  if(rows.length>5001)throw Error('Maksimum 5000 baris data.');
  for(const row of rows){
    const c=row.cells;if(c.slice(9).some(filled))issue(row.n,9,'Hanya sembilan kolom.');
    if(row.n===1||!c.slice(3,9).some(filled))continue;
    const key=c[0]?.t==='s'?String(c[0].v).trim().toLowerCase():'',u=names.get(key);
    const y=c[1]?.t==='n'||c[1]?.t==='s'?String(c[1].v).trim():'';
    const m=c[2]?.t==='n'||c[2]?.t==='s'?String(c[2].v).trim().toLowerCase():'';
    const mn=/^0?[1-9]$|^1[0-2]$/.test(m)?Number(m):months.indexOf(m)+1;
    if(!u)issue(row.n,0,'Username tidak valid atau di luar tim.');
    if(!/^\d{4}$/.test(y)||Number(y)<1900||Number(y)>9999)issue(row.n,1,'Tahun tidak valid.');
    if(!mn)issue(row.n,2,'Bulan tidak valid.');
    if(!u||!/^\d{4}$/.test(y)||Number(y)<1900||!mn)continue;
    const p=y+'-'+String(mn).padStart(2,'0'),k=u.id+'|'+p;
    if(seen.has(k)){issue(row.n,0,'Duplikasi Sales dan periode.');continue;}seen.add(k);scope.add(u.id);periods.add(p);
    const current=read(p,u.id);
    for(let j=3;j<9;j++){
      const cell=c[j];if(!filled(cell))continue;
      const field=j<6?'target':'actual',code=uploadCodes[(j-3)%3],before=current.cards[code][field];
      if(cell.t!=='n'||!Number.isSafeInteger(cell.v)||cell.v<0){issue(row.n,j,'Gunakan angka rupiah bulat nonnegatif tanpa rumus.');continue;}
      if(!current.rights[field]||(actor.rbac&&!kpiChangeAllowed_(actor.rbac,field,before))){issue(row.n,j,'Izin input/edit ditolak.');continue;}
      if(before===cell.v)continue;
      changes.push({row:row.n,period:p,field,sales:u.id,name:u.name,code,definition:current.defs[code],before,after:cell.v});
    }
  }
  return {errors,changes,team:team.map(u=>({id:u.id,username:u.username,name:u.name})),scope:[...scope],periods:[...periods],period};
}

// Read SpreadsheetML cell types before coercion so formula caches never become entered amounts.
function uploadRows_(encoded) {
  if(typeof encoded!=='string' || !encoded.length || encoded.length>12*1024*1024) throw Error('File kosong atau terlalu besar (maksimum 9 MB).');
  const bytes=Utilities.base64Decode(encoded);
  const u16=i=>(bytes[i]&255)+(bytes[i+1]&255)*256;
  const u32=i=>u16(i)+u16(i+2)*65536;
  if(u32(0)!==0x04034b50) throw Error('File harus berupa workbook .xlsx.');
  let end=bytes.length-22;
  while(end>=Math.max(0,bytes.length-65557) && u32(end)!==0x06054b50) end--;
  if(end<0 || u32(end)!==0x06054b50) throw Error('Arsip .xlsx tidak lengkap.');
  let pos=u32(end+16), expanded=0;
  for(let i=0;i<u16(end+10);i++){
    if(u32(pos)!==0x02014b50 || pos+46>end) throw Error('Direktori .xlsx tidak valid.');
    expanded+=u32(pos+24);
    if(expanded>64*1024*1024) throw Error('Isi workbook terlalu besar. Gunakan template kosong dari aplikasi.');
    pos+=46+u16(pos+28)+u16(pos+30)+u16(pos+32);
  }
  const parts=new Map(Utilities.unzip(Utilities.newBlob(bytes,'application/zip')).map(b=>[b.getName(),b]));
  const xml=path=>{
    const blob=parts.get(path);if(!blob)throw Error('Komponen workbook tidak ditemukan: '+path);
    const raw=blob.getDataAsString('UTF-8');
    if(/<!DOCTYPE|<!ENTITY/i.test(raw))throw Error('Deklarasi XML tidak didukung.');
    return XmlService.parse(raw).getRootElement();
  };
  const attr=(e,k)=>e.getAttributes().find(a=>a.getName()===k)?.getValue();
  const kids=(e,k)=>e?e.getChildren().filter(x=>x.getName()===k):[];
  const child=(e,k)=>kids(e,k)[0];
  const types=xml('[Content_Types].xml');
  if(!kids(types,'Override').some(e=>attr(e,'ContentType')==='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'))throw Error('Pilih file .xlsx tanpa makro.');
  const workbook=xml('xl/workbook.xml');
  const entry=kids(child(workbook,'sheets'),'sheet').find(e=>attr(e,'name')==='Upload');
  if(!entry)throw Error('Lembar “Upload” tidak ditemukan.');
  const rels=kids(xml('xl/_rels/workbook.xml.rels'),'Relationship');
  function target(rel){
    if(!rel || attr(rel,'TargetMode')==='External')throw Error('Relasi workbook tidak valid.');
    const path=attr(rel,'Target');
    return path.startsWith('/')?path.slice(1):'xl/'+path.replace(/^\.\//,'');
  }
  const rel=rels.find(e=>attr(e,'Id')===attr(entry,'id') && /\/worksheet$/.test(attr(e,'Type')));
  const worksheet=xml(target(rel)), sheetData=child(worksheet,'sheetData');
  if(!sheetData)throw Error('Lembar Upload tidak dapat dibaca.');
  const rich=e=>e?e.getChildren().map(n=>n.getName()==='t'?n.getText():n.getName()==='r'?child(n,'t')?.getText() || '':'').join(''):'';
  const ss=rels.find(e=>/\/sharedStrings$/.test(attr(e,'Type')));
  const strings=ss?kids(xml(target(ss)),'si').map(rich):[];
  const stylesRel=rels.find(e=>/\/styles$/.test(attr(e,'Type')));
  const dateStyles=new Set();
  if(stylesRel){
    const styles=xml(target(stylesRel));
    const formats=new Map(kids(child(styles,'numFmts'),'numFmt').map(f=>[Number(attr(f,'numFmtId')),attr(f,'formatCode') || '']));
    kids(child(styles,'cellXfs'),'xf').forEach((style,index)=>{
      const id=Number(attr(style,'numFmtId')), fmt=(formats.get(id) || '').replace(/"[^"]*"|\\.|\[[^\]]*\]/g,'');
      if(id>=14 && id<=22 || id>=27 && id<=36 || id>=45 && id<=47 || id>=50 && id<=58 || /[ymdhs]/i.test(fmt)) dateStyles.add(index);
    });
  }
  let previous=0;
  return kids(sheetData,'row').map(row=>{
    const n=Number(attr(row,'r') || previous+1), cells=[];
    if(!Number.isInteger(n) || n<=previous || n>1048576)throw Error('Nomor baris lembar Upload tidak valid.');
    previous=n;
    for(const c of kids(row,'c')){
      const ref=attr(c,'r');
      const letters=ref?.match(/^([A-Z]+)\d+$/)?.[1];
      const col=letters?[...letters].reduce((a,v)=>26*a+v.charCodeAt(0)-64,0)-1:cells.length;
      if(ref && (!letters || Number(ref.slice(letters.length))!==n) || col<9 && cells[col])throw Error('Referensi sel tidak valid pada baris '+n+'.');
      const type=attr(c,'t') || 'n',v=child(c,'v')?.getText();
      let cell;
      if(child(c,'f'))cell={t:'f'};
      else if(type==='inlineStr')cell={t:'s',v:rich(child(c,'is'))};
      else if(v===undefined || v==='')continue;
      else if(type==='s')cell={t:'s',v:strings[Number(v)]};
      else if(type==='n')cell=dateStyles.has(Number(attr(c,'s') || 0))?{t:'invalid',v}:{t:'n',v:Number(v)};
      else cell={t:type==='str'?'s':'invalid',v};
      cells[Math.min(col,9)]=cell;
    }
    return {n,cells};
  });
}

function uploadContext_(token,period) {
  const who=resumePosm(token), state=kpiAccounts_(), actor=state.directory.find(u=>u.id===who.ID);
  if(!actor || !/^\d{4}-(0[1-9]|1[0-2])$/.test(period)) throw Error('Akun atau periode tidak valid.');
  actor.rbac=kpiAuthorize_(who,actor,{op:'read'},auditRow_('Config','MenuPermissions'));
  const access=kpiEngine_(actor,state.directory,state.policies,{op:'read',period},{month:period,events:()=>[]});
  if(!(access.rights.actual||access.rights.target) || access.rights.personal) throw Error('Izin mengubah pencapaian diperlukan.');
  return {who,actor,state,access};
}
function uploadRoster(token,period,detailed) {
  const {state,access}=uploadContext_(token,period);
  const ids=new Set(access.team.map(u=>u.id));
  return state.directory.filter(u=>ids.has(u.id)).map(u=>detailed===true?{id:u.id,username:u.username}:u.username);
}
function uploadDigest_(text) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,text,Utilities.Charset.UTF_8));
}
function uploadExcel(token,file,period,previewId) {
  uploadContext_(token,period);
  if(!file || !/\.xlsx$/i.test(String(file.name))) throw Error('Pilih file dengan ekstensi .xlsx.');
  const rows=uploadRows_(file.data);
  return uploadCommit_(token,period,previewId,rows,uploadDigest_(file.data),'Upload Excel');
}
function bulkTargetRpc(token,period,entries,previewId){
  uploadContext_(token,period);
  if(!Array.isArray(entries)||!entries.length||entries.length>5000)throw Error('Jumlah baris target tidak valid.');
  const rows=[{n:1,cells:uploadHeaders.map(v=>({t:'s',v}))}];
  entries.forEach((r,i)=>{
    if(!Array.isArray(r)||r.length!==6||typeof r[0]!=='string'||!Number.isInteger(r[1])||!Number.isInteger(r[2])||r[2]<1||r[2]>12||r.slice(3).every(v=>v===null)||r.slice(3).some(v=>v!==null&&(!Number.isSafeInteger(v)||v<0)))throw Error('Baris target '+(i+2)+' tidak valid.');
    rows.push({n:i+2,cells:r.map(v=>v===null?null:{t:typeof v==='number'?'n':'s',v})});
  });
  return uploadCommit_(token,period,previewId,rows,uploadDigest_(JSON.stringify(entries)),'Target Massal');
}
function uploadCommit_(token,period,previewId,rows,fileHash,method){
  return auditLock_(()=>{
    const {actor,state,who}=uploadContext_(token,period);
    moduleGuard_(who,method==="Target Massal"?"bulk_target":"upload_excel",true);
    const sheet=kpiSheet_();
    const history=sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,3).getValues()
      .filter(r=>String(r[0]).startsWith('M') && (r[1]==='P' || String(r[1]).startsWith('S'))).map(r=>JSON.parse(r[2])):[];
    const plan=uploadPlan_(actor,state,period,rows,history);
    const scope=new Set(plan.scope), cache=CacheService.getScriptCache();
    const revision=uploadDigest_(JSON.stringify([token,period,method,fileHash,plan.team.filter(u=>scope.has(u.id)),history.filter(e=>!e.sales || scope.has(e.sales))]));
    if(!previewId){
      let key='';
      if(!plan.errors.length && plan.changes.length){key=Utilities.getUuid();cache.put('KPI_PREVIEW:'+key,revision,900);}
      const changes=plan.changes.map(c=>({
        row:c.row,period:c.period,field:c.field,name:c.name,code:c.code,definition:c.definition,
        oldAmount:c.before ?? null,newAmount:c.after
      }));
      return {period,errors:plan.errors,changes,previewId:key};
    }
    if(typeof previewId!=='string' || previewId.length>80 || cache.get('KPI_PREVIEW:'+previewId)!==revision || plan.errors.length || !plan.changes.length)
      throw Error('Data, izin, atau pratinjau berubah. Muat ulang pratinjau sebelum menyimpan.');
    const at=new Date().toISOString(),count=new Set(plan.changes.map(c=>c.sales)).size;
    const records=plan.changes.map(c=>{
      const event={period:c.period,sales:c.sales,code:c.code,field:c.field,basis:'IDR',definition:c.definition,before:c.before,after:c.after,by:actor.name,actorId:actor.id,role:actor.role,at,method};
      return ['M'+c.period,'S'+c.sales,JSON.stringify(event)];
    });
    const log={at,group:'activity',result:'Berhasil',mode:'Operasional',module:'Pencapaian Sales',action:method,method,period,
      actorId:who.ID,name:who.Name,username:who.Username,role:who.Role,object:count+' sales · '+records.length+' nilai KPI',after:{periode:plan.periods.join(', '),sales:count,nilaiKPI:records.length}};
    // The batch receipt and all KPI events share one Sheets write; the log viewer reads this receipt directly.
    records.push(['M'+period,'B:Upload Excel',JSON.stringify(log)]);
    const start=sheet.getLastRow()+1, extra=start+records.length-1-sheet.getMaxRows();
    if(extra>0)sheet.insertRowsAfter(sheet.getMaxRows(),extra);
    sheet.getRange(start,1,records.length,3).setValues(records);
    SpreadsheetApp.flush();
    cache.remove('KPI_PREVIEW:'+previewId);
    return {period,periods:plan.periods,sales:count,values:plan.changes.length};
  });
}

function mutationActor_(token) {
  const actor=resumePosm(token);
  const config=auditRow_('Config','MenuPermissions');
  let roles=['Admin Utama','Admin Gudang','Supervisor'];
  if(config?.Value){
    try {roles=JSON.parse(config.Value).mutasi || [];} catch(e) {}
  }
  if(!Array.isArray(roles) || !roles.includes(actor.Role))throw Error('Akses Mutasi Stok POSM ditolak.');
  return actor;
}

function mutationRecord_(request,item,actor,stock,now) {
  const r=request, incoming=r.type==='IN';
  if(!incoming && r.type!=='OUT')throw Error('Jenis mutasi tidak valid.');
  if(!/^MUT-[a-f0-9-]{36}$/i.test(r.id))throw Error('ID transaksi tidak valid.');
  if(!item || !Number.isSafeInteger(r.qty) || r.qty<=0)throw Error('Pilih barang dan masukkan jumlah bulat lebih dari nol.');
  const text=v=>String(v || '').trim();
  if(!text(r.notes) || (incoming && !text(r.source)))throw Error('Lengkapi keterangan dan asal barang untuk penerimaan.');
  const reason=incoming?'Penerimaan Barang Masuk':r.reason;
  if(!incoming && !['Pemusnahan Barang Rusak','Barang Hilang','Lainnya'].includes(reason))throw Error('Pilih alasan barang keluar.');
  const photo=incoming?'':r.photo || '';
  if(reason==='Pemusnahan Barang Rusak' && (!text(r.destruction) || !photo))throw Error('Alasan pemusnahan dan foto bukti wajib diisi.');
  if(photo && (photo.length>47000 || !/^data:image\/jpeg;base64,\/9j\/[A-Za-z0-9+/]+=*$/.test(photo)))throw Error('Foto bukti tidak valid. Pilih kembali foto.');
  if(!incoming && r.qty>stock)throw Error('Jumlah keluar melebihi stok tersedia.');
  const after=stock+(incoming?r.qty:-r.qty);
  return {ID:r.id,Date:now,Type:r.type,ItemID:item.ID,Qty:r.qty,UserID:actor.ID,Status:'APPROVED',Notes:text(r.notes),
    MovementReason:reason,Origin:incoming?text(r.source):'',DeliveryRef:incoming?text(r.ref):'',
    DestructionNote:reason==='Pemusnahan Barang Rusak'?text(r.destruction):'',StockBefore:stock,StockAfter:after,
    ProofPhoto:photo,HasProof:!!photo,OperatorName:actor.Name,MovementItem:item.Name,MovementUnit:item.UOM};
}

function saveStockMovement(token,r) {
  return auditLock_(()=>{
    const actor=mutationActor_(token);moduleGuard_(actor,'mutasi',true);const sheet=checkAndCreateSheet_('Transactions');
    const [headers,...rows]=sheet.getDataRange().getValues();
    const col=k=>headers.indexOf(k);
    const prior=rows.find(row=>String(row[col('ID')])===r.id);
    if(prior){
      if(String(prior[col('UserID')])!==String(actor.ID) || !prior[col('MovementReason')])throw Error('ID transaksi telah digunakan.');
      return {db:getAllData(token),duplicate:true};
    }
    const item=auditRow_('Items',r.item);
    let stock=parseInt(item?.InitialStock)||0;
    for(const row of rows){
      if(String(row[col('ItemID')])!==String(r.item) || row[col('Status')]!=='APPROVED')continue;
      const type=row[col('Type')],qty=parseInt(row[col('Qty')])||0;
      if(['IN','RET','OPNAME'].includes(type))stock+=qty;
      if(['OUT','REQ'].includes(type))stock-=qty;
    }
    let record;
    try {
      record=mutationRecord_(r,item,actor,stock,new Date().toISOString());
      if(stock!==r.before)return {changed:true,db:getAllData(token)};
      const event={at:record.Date,actorId:actor.ID,name:actor.Name,username:actor.Username,role:actor.Role,group:'activity',mode:'Operasional',
        result:'Berhasil',module:'Mutasi Stok POSM',action:record.MovementReason,object:record.ID,before:{stok:stock},after:{barang:item.Name,jumlah:r.qty,stok:record.StockAfter}};
      record.MovementLog=JSON.stringify(event);
      record.ProofPhoto=storageValue_('Transactions','ProofPhoto',record.ProofPhoto);
      const keys=headers.slice();
      for(const key of Object.keys(record)){
        if(!keys.includes(key)){ensureColumn_(sheet,key);keys.push(key);}
      }
      // The stock movement, photo and audit receipt are committed in the same row.
      sheet.appendRow(keys.map(k=>{const v=record[k]??'';return typeof v==='string' && v.startsWith('=')?"'"+v:v;}));
      SpreadsheetApp.flush();
      tcAutoArchiveSafe_('Transactions',record.ID,actor);
    }catch(e){auditAppend_(actor,'activity',{module:'Mutasi Stok POSM',action:'Mencatat mutasi',object:r.id},auditOutcome(e));throw e;}
    return {db:getAllData(token),duplicate:false};
  });
}

function stockMovementProof(token,id) {
  moduleGuard_(mutationActor_(token),"mutasi",false);
  const record=auditRow_('Transactions',id);
  if(!record || !['IN','OUT'].includes(record.Type))throw Error('Mutasi tidak ditemukan.');
  return storageRead_(record.ProofPhoto || '');
}

function requestPermissions_(permissions) {
  const legacy=Array.isArray(permissions.request)?permissions.request:[];
  const form=Object.prototype.hasOwnProperty.call(permissions,'request_form')?permissions.request_form:legacy.filter(r=>r!=='Admin Gudang');
  const list=Object.prototype.hasOwnProperty.call(permissions,'request_list')?permissions.request_list:legacy;
  return {request_form:Array.isArray(form)?form:[],request_list:Array.isArray(list)?list:[]};
}
function requireMenu_(actor,menu,configSnapshot,write=true) {
  moduleGuard_(actor,menu,write);
  const defaultRoles={items:['Admin Gudang','Admin Utama'],mutasi:['Admin Gudang','Supervisor','Admin Utama'],opname:['Admin Gudang','Supervisor','Admin Utama'],assets_master:['Admin Gudang','Supervisor','Admin Utama'],assets_mutasi:['Admin Gudang','Supervisor','Admin Utama'],cek_inventaris:['Admin Utama','Supervisor','Admin Gudang'],request:['Sales','Admin Gudang','Supervisor','Admin Utama'],return:['Sales','Admin Gudang','Supervisor','Admin Utama'],settings:['Admin Utama'],approve_users:['Admin Utama','Supervisor']};
  let permissions=defaultRoles;
  const config=arguments.length>=3?configSnapshot:auditRow_('Config','MenuPermissions');
  if(config){try{permissions=JSON.parse(config.Value);if(!permissions||typeof permissions!=='object'||Array.isArray(permissions))throw Error('invalid');}catch(e){throw Error('Konfigurasi hak akses tidak valid.');}}
  if(menu==='request_approval' && !Object.prototype.hasOwnProperty.call(permissions,'request_approval')) permissions={...permissions,request_approval:requestPermissions_(permissions).request_list.filter(r=>['Admin Utama','Admin Gudang','Supervisor'].includes(r))};
  if(['request_form','request_list'].includes(menu)) permissions=requestPermissions_(permissions || {});
  if(['return_form','return_list'].includes(menu)){const legacy=Array.isArray(permissions.return)?permissions.return:[];if(!Object.prototype.hasOwnProperty.call(permissions,menu))permissions={...permissions,[menu]:menu==='return_form'?legacy.filter(r=>!['Admin Utama','Admin Gudang'].includes(r)):legacy};}
  if(!Array.isArray(permissions?.[menu]) || !permissions[menu].includes(actor.Role))throw Error('Akses modul ditolak.');
}

function posmRequestNumber_(ids,now){
 const prefix='REQ-'+Utilities.formatDate(now,'Asia/Jakarta','yyyyMM')+'-';
 let max=0;
 for(const value of ids){const id=String(value);if(!id.startsWith(prefix))continue;const m=id.slice(prefix.length).match(/^(\d{5})(?:-\d+)?$/);if(m)max=Math.max(max,Number(m[1]));}
 if(max>=99999)throw Error('Nomor permintaan bulan ini habis.');
 return prefix+String(max+1).padStart(5,'0');
}
function posmRequestPreview(token){
 const actor=resumePosm(token);requireMenu_(actor,'request_form');
 return posmRequestNumber_(icSource_('Transactions').map(r=>r.ID),new Date());
}
function saveRequestBatch(requests,token) {
  const number=auditLock_(()=>{
    const actor=resumePosm(token);
    requireMenu_(actor,'request_form');
    if(!Array.isArray(requests) || !requests.length || requests.length>100)throw Error('Permintaan kosong.');
    const sheet=checkAndCreateSheet_('Transactions');
    const [headers,...existing]=sheet.getDataRange().getValues();
    const ids=new Set(existing.map(row=>String(row[headers.indexOf('ID')])));
    const items=checkAndCreateSheet_('Items').getDataRange().getValues();
    const itemIds=new Set(items.slice(1).map(row=>String(row[items[0].indexOf('ID')])));
    const number=posmRequestNumber_(ids,new Date());
    const rows=requests.map((r,i)=>{
      const id=number+'-'+(i+1);
      if(ids.has(id) || !itemIds.has(String(r.ItemID)) ||
        !Number.isSafeInteger(Number(r.Qty)) || Number(r.Qty)<=0)throw Error('Periksa barang, jumlah, dan ID permintaan.');
      ids.add(id);
      const record={ID:id,Date:new Date().toISOString(),Type:'REQ',Status:'PENDING_ADMIN',
        Qty:Number(r.Qty),UserID:actor.ID,ItemID:r.ItemID,Notes:String(r.Notes || '')};
      return headers.map(h=>{const v=record[h]??'';return typeof v==='string'&&v.startsWith('=')?"'"+v:v;});
    });
    sheet.getRange(sheet.getLastRow()+1,1,rows.length,headers.length).setValues(rows);
    SpreadsheetApp.flush();
    for(let i=0;i<requests.length;i++)auditAppend_(actor,'activity',{module:'Permintaan Barang',action:'Mengajukan permintaan',object:number+'-'+(i+1)},'Berhasil');
    return number;
  });
  return {data:getAllData(token),number:number};
}


function getPosmBranding() {
  const p=PropertiesService.getScriptProperties();
  const data=JSON.parse(p.getProperty('POSM_BRANDING_TEXT')||'{}');
  if(!data||typeof data!=='object'||Array.isArray(data))throw Error('Konfigurasi branding tidak valid.');
  const ref=p.getProperty('POSM_BRANDING_LOGO')||'';
  data.logo=storageRead_(ref)||'';
  data.logoUnavailable=!!ref&&!data.logo;
  return data;
}
function savePosmBranding(token,data) {
  return auditLock_(()=>{
    const actor=resumePosm(token);
    if(actor.Role!=='Admin Utama'||!icActive_(actor))throw Error('Hanya Admin Utama aktif dapat mengubah branding.');
    if(!data||typeof data!=='object')throw Error('Data branding tidak valid.');
    const clean={};
    for(const key of ['title','subtitle','short','badge','slogan','feature1','detail1','feature2','detail2','footer1','footer2']){
      const value=String(data[key]||'').trim();if(!value||value.length>250)throw Error('Tulisan wajib diisi (maksimal 250 karakter): '+key);clean[key]=value;
    }
    const p=PropertiesService.getScriptProperties(),old=p.getProperty('POSM_BRANDING_LOGO')||'';
    const logo=String(data.logo||'').trim();let ref=old;
    if(!data.keepLogo){
      if(logo&&!(/^https:\/\/[^\s<>]+$/i.test(logo)&&logo.length<=1500)&&!(/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/.test(logo)&&logo.length<=400000))throw Error('Logo harus URL HTTPS atau gambar maksimal 300 KB.');
      if(logo!==storageRead_(old))ref=storageValue_('Branding','Logo',logo);
      else if(!logo)ref='';
      if(ref&&storageRead_(ref)!==logo)throw Error('Logo gagal diverifikasi di Drive.');
    }
    const text=JSON.stringify(clean);
    p.setProperties({POSM_BRANDING_TEXT:text,POSM_BRANDING_LOGO:ref});
    if(p.getProperty('POSM_BRANDING_TEXT')!==text||(p.getProperty('POSM_BRANDING_LOGO')||'')!==ref)throw Error('Verifikasi penyimpanan branding gagal. Muat ulang pengaturan.');
    return getPosmBranding();
  });
}

// v23.1 Template Center: isolated storage, never included in getAllData.
const TC_TABLES_=['TEMPLATE_WA','TEMPLATE_DOKUMEN','TEMPLATE_VERSIONS','NOTIFICATION_LOG','DOCUMENT_LOG','DOCUMENT_NUMBERING','SYSTEM_SETTINGS','AUDIT_LOG'];
const TC_WA_=['Pendaftaran akun baru','Persetujuan akun','Penolakan akun','Reset password','Permintaan POSM','Persetujuan permintaan POSM','Penolakan permintaan POSM','Barang siap diambil','Pengeluaran barang','Penerimaan barang','Peminjaman aset','Pengembalian aset','Pengingat jatuh tempo pengembalian','Keterlambatan pengembalian aset','Mutasi aset','Stok minimum','Barang rusak atau hilang','Penerbitan tanda terima','Penerbitan BAST','Notifikasi khusus','Follow Up POSM'];
const TC_DOC_={TT:['Barang masuk','Barang keluar','POSM','Peminjaman aset','Pengembalian aset','Mutasi barang','Khusus'],BAST:['POSM','Aset','Peminjaman aset','Pengembalian aset','Mutasi aset','Barang rusak','Penghapusan aset','Khusus']};
function tcSheet_(name){if(!TC_TABLES_.includes(name))throw Error('Tabel tidak valid');const b=getDatabase_();let s=b.getSheetByName(name);if(!s)s=b.insertSheet(name);if(!s.getLastRow())s.appendRow(['TemplateCenterID','JSON']);const h=s.getRange(1,1,1,2).getValues()[0];if(h[0]!=='TemplateCenterID'||h[1]!=='JSON')throw Error('Konflik struktur sheet '+name+'; data lama tidak diubah.');return s;}
function tcRows_(name){return tcSheet_(name).getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>JSON.parse(r[1]));}
function tcPut_(name,obj){const s=tcSheet_(name),rows=s.getDataRange().getValues(),i=rows.findIndex((r,n)=>n>0&&r[0]===obj.id),raw=JSON.stringify(obj);if(raw.length>45000)throw Error('Data terlalu besar.');s.getRange(i<0?s.getLastRow()+1:i+1,1,1,2).setValues([[obj.id,raw]]);}
function tcId_(){return Utilities.getUuid();}
function tcNow_(){return new Date().toISOString();}
function tcDefault_(kind,category,i){return {id:'TC-'+kind+'-'+i,kind,category,name:category,body:kind==='WA'?'*'+category.toUpperCase()+'*\nHalo {{nama_lengkap}},\nStatus: {{status}}\n{{catatan}}\n{{link_aplikasi}}':'Pada tanggal {{tanggal}}, telah dilakukan serah terima barang oleh {{nama_pihak_pertama}} kepada {{nama_pihak_kedua}}.',active:true,isDefault:true,version:1,mode:'manual',recipient:'pemohon',layout:{paper:'A4',orientation:'portrait',margin:15,font:'Arial',size:11,color:'#1e293b',header:'#e6f7f0',company:'POSM & INVENTARIS',address:'',footer:'',watermark:'',blocks:['kop','judul','teks','tabel','catatan','ttd','footer']},numbering:{format:'{{prefix}}/{{tahun}}/{{bulan}}/{{nomor_urut}}',prefix:kind,digits:4,reset:'year',start:1},createdAt:tcNow_(),createdBy:'system'};}
function tcInit_(){TC_TABLES_.forEach(tcSheet_);for(const kind of ['WA','TT','BAST']){const table=kind==='WA'?'TEMPLATE_WA':'TEMPLATE_DOKUMEN',rows=tcRows_(table);(kind==='WA'?TC_WA_:TC_DOC_[kind]).forEach((c,i)=>{const d=tcDefault_(kind,c,i);if(c==='Follow Up POSM')d.body='*REMINDER FOLLOW UP*\nMohon segera merespon permintaan {{nomor_transaksi}} dari {{nama_pemohon}}.\n{{link_aplikasi}}';if(!rows.some(r=>r.id===d.id))tcPut_(table,d);});}}
function tcActor_(token){const a=resumePosm(token);const roles=JSON.parse(PropertiesService.getScriptProperties().getProperty('TC_ROLES')||'[]');if(a.Role!=='Admin Utama'&&!roles.includes(a.Role))throw Error('Akses Template Center ditolak.');return a;}
function tcRender_(body,data){return String(body).replace(/\{\{([a-z_]+)\}\}/g,(_,k)=>Object.prototype.hasOwnProperty.call(data,k)?String(data[k]??''):'');}
function tcData_(id,table){if(!['Transactions','Asset_Transactions'].includes(table))throw Error('Jenis transaksi tidak valid.');const t=auditRow_(table,id);if(!t)throw Error('Transaksi tidak ditemukan.');const item=auditRow_(table==='Transactions'?'Items':'Assets',t.ItemID||t.AssetID)||{},u=auditRow_('Users',t.UserID)||{};return {nomor_transaksi:String(t.ID),tanggal:String(t.Date instanceof Date?t.Date.toISOString():t.Date||'').slice(0,10),nama_lengkap:u.Name||'',username:u.Username||'',jabatan:u.Position||'',nama_pemohon:u.Name||'',nama_penerima:u.Name||'',nama_pihak_kedua:u.Name||'',nama_pihak_pertama:'',nama_barang:item.Name||'',kode_barang:item.InvNo||item.ID||'',jumlah_barang:t.Qty||0,satuan:item.UOM||'',kondisi_barang:item.Condition||'',lokasi:item.Location||t.ActualLocation||'',status:t.Status||'',catatan:t.Notes||'',daftar_barang:(item.Name||'')+' x '+t.Qty,link_aplikasi:ScriptApp.getService().getUrl()||'',nama_perusahaan:'POSM & INVENTARIS'};}
function tcEscape_(s){return String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
function tcHtml_(t,d,num){const e=tcEscape_,l=t.layout||{},blocks=l.blocks||[],parts={kop:'<h2>'+e(l.company)+'</h2><p>'+e(l.address)+'</p><hr>',judul:'<h2>'+e(t.kind==='BAST'?'BERITA ACARA SERAH TERIMA':'TANDA TERIMA')+'</h2><p>'+e(num)+'</p>',teks:'<p>'+e(tcRender_(t.body,d))+'</p>',tabel:'<table><tr><th>Kode</th><th>Barang</th><th>Jumlah</th><th>Satuan</th><th>Kondisi</th></tr><tr>'+['kode_barang','nama_barang','jumlah_barang','satuan','kondisi_barang'].map(k=>'<td>'+e(d[k])+'</td>').join('')+'</tr></table>',catatan:'<p>Catatan: '+e(d.catatan)+'</p>',ttd:'<table><tr><td>Penyerah<br><br><br>'+e(d.nama_pihak_pertama)+'</td><td>Penerima<br><br><br>'+e(d.nama_pihak_kedua)+'</td><td>Mengetahui<br><br><br>____________</td></tr></table>',footer:'<p>'+e(l.footer)+'</p>'};const paper={A4:'210mm 297mm',A5:'148mm 210mm',F4:'210mm 330mm'}[l.paper]||'210mm 297mm';return '<html><head><style>@page{size:'+ (l.orientation==='landscape'?paper.split(' ').reverse().join(' '):paper)+';margin:'+Math.max(5,Math.min(40,Number(l.margin)||15))+'mm}body{font-family:'+(['Arial','Times New Roman','Verdana'].includes(l.font)?l.font:'Arial')+';font-size:'+Math.max(8,Math.min(24,Number(l.size)||11))+'pt;color:#1e293b}h2{text-align:center}p{white-space:pre-wrap}table{border-collapse:collapse;width:100%}td,th{border:1px solid #aaa;padding:8px}th{background:#e6f7f0}</style></head><body>'+blocks.map(b=>parts[b]||'').join('')+'</body></html>';}
function tcRpc_(token,r){const a=tcActor_(token);return auditLock_(()=>{tcInit_();const op=r.action;if(op==='list')return {templates:tcRows_('TEMPLATE_WA').concat(tcRows_('TEMPLATE_DOKUMEN')),versions:tcRows_('TEMPLATE_VERSIONS').slice(-100),notifications:tcRows_('NOTIFICATION_LOG').slice(-100),documents:tcRows_('DOCUMENT_LOG').map(({html,data,...x})=>x).slice(-100)};if(op==='save'){const x=r.template;if(!x||!['WA','TT','BAST'].includes(x.kind)||!String(x.name||'').trim()||String(x.name).length>150||typeof x.body!=='string'||x.body.length>10000)throw Error('Template tidak valid.');const table=x.kind==='WA'?'TEMPLATE_WA':'TEMPLATE_DOKUMEN',rows=tcRows_(table),old=rows.find(t=>t.id===x.id);if(old&&old.version!==x.version)throw Error('Versi berubah; muat ulang.');const t={...x,id:old?old.id:tcId_(),version:old?old.version+1:1,createdAt:old?old.createdAt:tcNow_(),createdBy:old?old.createdBy:a.ID,updatedAt:tcNow_(),updatedBy:a.ID};if(t.isDefault&&t.active)rows.filter(z=>z.id!==t.id&&z.kind===t.kind&&z.category===t.category&&z.isDefault).forEach(z=>tcPut_(table,{...z,isDefault:false}));tcPut_(table,t);tcPut_('TEMPLATE_VERSIONS',{id:tcId_(),templateId:t.id,version:t.version,actor:a.ID,date:tcNow_(),snapshot:t});return t;}if(op==='delete'){const table=r.kind==='WA'?'TEMPLATE_WA':'TEMPLATE_DOKUMEN',t=tcRows_(table).find(x=>x.id===r.id);if(!t)throw Error('Template tidak ditemukan.');t.active=false;t.deleted=true;t.isDefault=false;t.version++;tcPut_(table,t);tcPut_('TEMPLATE_VERSIONS',{id:tcId_(),templateId:t.id,version:t.version,actor:a.ID,date:tcNow_(),snapshot:t});return true;}if(op==='preview'||op==='issue'||op==='send'){const t=tcRows_('TEMPLATE_WA').concat(tcRows_('TEMPLATE_DOKUMEN')).find(x=>x.id===r.id&&!x.deleted&&x.active);if(!t)throw Error('Template aktif tidak ditemukan.');const d=t.kind==='WA'&&r.test===true?tcTestData_():tcData_(r.transaction,r.table);d.nama_pihak_pertama=a.Name;d.nama_admin=a.Name;if(op==='preview')return t.kind==='WA'?{message:tcRender_(t.body,d)}:{html:tcHtml_(t,d,'PREVIEW')};if(op==='send'){if(t.kind!=='WA')throw Error('Template WA diperlukan.');const target=wamifyNumber_(r.target),message=(r.test?'[PESAN PERCOBAAN]\n':'')+tcRender_(t.body,d);if(!message.trim())throw Error('Pesan kosong.');const method=r.manual?'manual':'api',key='N-'+t.id+'-'+d.nomor_transaksi+'-'+target+'-'+method,rows=tcRows_('NOTIFICATION_LOG'),prior=rows.find(x=>x.id===key),legacy=rows.find(x=>x.id==='N-'+t.id+'-'+d.nomor_transaksi+'-'+target);if(!r.manual&&!r.test&&((prior&&prior.status!=='rejected')||(legacy&&legacy.status!=='manual_link')))throw Error('Pengiriman sudah tercatat atau belum pasti; periksa riwayat.');const log={id:r.test?tcId_():key,date:tcNow_(),templateId:t.id,transaction:d.nomor_transaksi,status:'pending',method,actor:a.ID};tcPut_('NOTIFICATION_LOG',log);try{if(r.manual){log.status='manual_link';tcPut_('NOTIFICATION_LOG',log);return {url:'https://wa.me/'+target+'?text='+encodeURIComponent(message)};}sendWhatsAppMessage_(target,message);log.status='accepted';tcPut_('NOTIFICATION_LOG',log);return true;}catch(e){const msg=String(e.message||'');log.status=/^Wamify HTTP (400|401|403|415|429):|^Lengkapi konfigurasi|^Format nomor/.test(msg) || /^Wamify HTTP 2\d\d:.*status=false\.$/.test(msg)?'rejected':'failed_or_unknown';log.error=msg.slice(0,350);tcPut_('NOTIFICATION_LOG',log);throw Error(msg||'Pengiriman gagal; periksa riwayat.');}}if(t.kind==='WA')throw Error('Template dokumen diperlukan.');if(d.status!=='APPROVED')throw Error('Dokumen hanya untuk transaksi disetujui.');return tcIssueSnapshot_(t,d,a);}if(op==='pdf'){const doc=tcRows_('DOCUMENT_LOG').find(x=>x.id===r.id);if(!doc)throw Error('Dokumen tidak ditemukan.');return tcPdf_(doc); }if(op==='document'){const d=tcRows_('DOCUMENT_LOG').find(x=>x.id===r.id);if(!d)throw Error('Dokumen tidak ditemukan.');return {html:d.html,number:d.number};}throw Error('Operasi tidak tersedia.');});}

function tcTestData_(){return {nomor_transaksi:'SIMULASI',nama_lengkap:'Budi (Simulasi)',username:'demo',jabatan:'Staff',nama_pemohon:'Budi (Simulasi)',nama_penerima:'Budi (Simulasi)',tanggal:'2026-12-11',nama_barang:'Banner POSM',kode_barang:'DEMO',jumlah_barang:2,satuan:'pcs',daftar_barang:'Banner POSM x 2 pcs',lokasi:'Gudang',status:'Simulasi',catatan:'Pesan percobaan, bukan transaksi aktual.',link_aplikasi:ScriptApp.getService().getUrl()||'',nama_perusahaan:'POSM & INVENTARIS'};}

// v23.8: persistent per-transaction reminder cooldown.
function followUpContext_(token,id) {
  const a=resumePosm(token), t=auditRow_('Transactions',String(id));
  if(!t || String(t.UserID)!==String(a.ID) || !['REQ','RET'].includes(t.Type)) throw Error('Akses Follow Up ditolak.');
  requireMenu_(a,t.Type==='REQ'?'request_list':'return');
  return {a,t,key:'POSM_FOLLOWUP_'+Utilities.base64EncodeWebSafe(String(t.ID))};
}
function followUpStatus(token,ids) {
  if(!Array.isArray(ids)||ids.length>500)throw Error('Daftar ID tidak valid.');
  const p=PropertiesService.getScriptProperties(), out={};
  ids.forEach(id=>{const c=followUpContext_(token,id); const v=JSON.parse(p.getProperty(c.key)||'null'); if(v&&v.until>Date.now())out[id]=v;});
  return {states:out,now:Date.now()};
}
function sendFollowUp(token,id) {
  const c=auditLock_(()=>{
    const c=followUpContext_(token,id), p=PropertiesService.getScriptProperties();
    if(!['PENDING_ADMIN','PENDING_SPV'].includes(c.t.Status))throw Error('Permintaan tidak lagi menunggu persetujuan.');
    const old=JSON.parse(p.getProperty(c.key)||'null');
    if(old&&old.until>Date.now())return {...c,blocked:old};
    tcInit_();
    const templates=tcRows_('TEMPLATE_WA').filter(x=>x.category==='Follow Up POSM'&&x.active&&!x.deleted);
    const template=templates.find(x=>x.isDefault)||templates[0];
    if(!template)throw Error('Template Follow Up POSM aktif belum tersedia.');
    const role=c.t.Status==='PENDING_ADMIN'?'Admin Gudang':'Supervisor';
    const targets=[...new Set(posmUsers_().filter(u=>[role,'Admin Utama'].includes(u.Role)&&u.Phone&&String(u.ID)!==String(c.a.ID)).map(u=>{try{return wamifyNumber_(u.Phone);}catch(e){return null;}}).filter(Boolean))];
    if(!targets.length)throw Error('Kontak approver belum tersedia.');
    const data=tcData_(id,'Transactions');
    const message=tcRender_(template.body,data);
    if(!message.trim())throw Error('Template pesan kosong.');
    p.setProperty(c.key,JSON.stringify({until:Date.now()+600000,state:'sending'}));
    return {...c,targets,message};
  });
  if(c.blocked)return {...c.blocked,now:Date.now()};
  let sent=0, failed=0, uncertain=0; const errors=[];
  c.targets.forEach(n=>{try{if(sendWhatsAppMessage_(n,c.message)===true)sent++;else {failed++;uncertain++;}}catch(e){failed++;const msg=String(e.message||''); const safe=/^Wamify HTTP \d+:/.test(msg)||msg.startsWith('Wamify: koneksi gagal')||msg==='Lengkapi konfigurasi Wamify di Script Properties.'; errors.push(safe?msg:'Pengiriman gagal; periksa konfigurasi dan log Wamify.'); if(!safe||/belum pasti|HTTP (5\d\d|2\d\d)/.test(msg))uncertain++;}});
  return auditLock_(()=>{
    const now=Date.now(), result={until:now+((sent||uncertain)?180000:0),state:sent?(failed?'partial':'sent'):(uncertain?'uncertain':'failed'),sent,failed,detail:[...new Set(errors)].join(' | ')};
    PropertiesService.getScriptProperties().setProperty(c.key,JSON.stringify(result));
    return {...result,now,sent,failed};
  });
}

// 23.18.0 - Inventory verification, isolated from legacy generic CRUD.
const IC_PERMS_=['CREATE','SEND','VIEW_OWN','VIEW_UNIT','VIEW_ALL','UPLOAD','RESUBMIT','VERIFY','APPROVE','REQUEST_REVISION','FLAG_ISSUE','CANCEL','CLOSE','SCHEDULE','VIEW_HISTORY','DOWNLOAD_PHOTO','EXPORT','REPORT','SETTINGS'].map(x=>'INVENTORY_CHECK_'+x);
const IC_TABLES_=['REQUESTS','TASKS','ITEMS','PHOTOS','REVIEWS','SCHEDULES','LOGS','SETTINGS'];
function icSheet_(name){if(!IC_TABLES_.includes(name))throw Error('Tabel tidak valid');return auditSheet_('INVENTORY_CHECK_'+name,['ID','JSON']);}
function icRows_(name){return icSheet_(name).getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>JSON.parse(r[1]));}
function icAdd_(name,obj){const raw=JSON.stringify(obj);if(raw.length>45000)throw Error('Data terlalu besar');icSheet_(name).appendRow([obj.id,raw]);}
function icHas_(u,p){try{if(!u||!u.Role)return false;const c=auditRow_('Config','MenuPermissions');const m=JSON.parse(c.Value);return !!m&&typeof m==='object'&&!Array.isArray(m)&&Array.isArray(m['INVENTORY_CHECK_'+p])&&m['INVENTORY_CHECK_'+p].includes(u.Role);}catch(e){return false;}}
function icRequire_(u,p,write=!["VIEW_ALL","VIEW_OWN","VIEW_HISTORY","REPORT","EXPORT","DOWNLOAD_PHOTO"].includes(p)){moduleGuard_(u,"INVENTORY_CHECK_"+p,write);if(!icHas_(u,p))throw Error('Akses pengecekan ditolak: '+p);}
function icActive_(u){return !['NONAKTIF','INACTIVE','DISABLED','FALSE','0','NO','TIDAK AKTIF'].includes(String(u.Status||'').trim().toUpperCase())&&!['NONAKTIF','INACTIVE','DISABLED','FALSE','0','NO','TIDAK AKTIF'].includes(String(u.Active||'').trim().toUpperCase());}
function icActor_(token){const u=resumePosm(token);if(!icActive_(u))throw Error('Akun nonaktif');return u;}
function icSource_(name){const [h,...r]=checkAndCreateSheet_(name).getDataRange().getValues();return r.map(row=>Object.fromEntries(h.map((k,i)=>[k,row[i] instanceof Date?row[i].toISOString():row[i]])));}
function icEligible_(){const users=posmUsers_().filter(icActive_),assets=icSource_('Assets'),balances={};icSource_('Asset_Transactions').forEach(t=>{if(t.Status!=='APPROVED'||!['DISTRIBUTE','RETURN'].includes(t.Type))return;const k=JSON.stringify([String(t.UserID),String(t.AssetID)]);balances[k]=(balances[k]||0)+(t.Type==='RETURN'?-1:1)*(Number(t.Qty)||0);});return users.map(u=>({id:u.ID,name:u.Name,role:u.Role,assets:assets.filter(a=>!['DELETED','DISPOSED','WRITTEN_OFF','DIHAPUSKAN','NONAKTIF','INACTIVE'].includes(String(a.Status).toUpperCase())&&balances[JSON.stringify([u.ID,String(a.ID)])]>0).map(a=>({id:String(a.ID),name:String(a.Name),code:String(a.InvNo),brand:String(a.Brand),condition:String(a.Condition),location:String(a.Location),category:String(a.Type),qty:balances[JSON.stringify([u.ID,String(a.ID)])]}))})).filter(u=>u.assets.length);}
function icLog_(u,action,id){icAdd_('LOGS',{id:Utilities.getUuid(),actor:u.ID,action,object:id,at:new Date().toISOString()});}
function inventoryCheckRpc(token,action,data){const u=icActor_(token);data=data||{};return auditLock_(()=>{
 if(['reviewList','reviewPhoto','review'].includes(action))return icReview_(u,action,data);
 if(['photoUpload','photoRead','photoDelete','draft','submit'].includes(action))return icEvidence_(u,action,data);
 if(action==='report'||action==='history')return icReport_(u,action,data);
 if(action==='eligible'){icRequire_(u,'CREATE');return icEligible_();}
 if(action==='init'){icRequire_(u,'SETTINGS');IC_TABLES_.forEach(icSheet_);return true;}
 if(action==='send')return icSend_(u,data);
 if(action.startsWith('schedule'))return icSchedule_(u,action,data);
 if(action==='list'){const own=data.own===true;if(own)icRequire_(u,'VIEW_OWN');else icRequire_(u,'VIEW_ALL');const photoMap=new Map();if(own)icRows_('PHOTOS').filter(p=>!p.deleted&&p.user===u.ID).forEach(p=>{if(!photoMap.has(p.item))photoMap.set(p.item,[]);photoMap.get(p.item).push(p.id);});const tasks=icRows_('TASKS').filter(t=>!own||t.user===u.ID),ids=new Set(tasks.map(t=>t.id)),requests=icRows_('REQUESTS'),valid=new Set(requests.map(r=>r.id)),items=icRows_('ITEMS').filter(t=>ids.has(t.task)&&valid.has(t.request));return {tasks:tasks.filter(t=>valid.has(t.request)),items:items.map(i=>({...i,photoIds:own?(photoMap.get(i.id)||[]):[]})),requests:requests.filter(r=>tasks.some(t=>t.request===r.id))};}
 throw Error('Fungsi belum tersedia pada tahap ini');
});}

function icPut_(name,obj){const sh=icSheet_(name),rows=sh.getDataRange().getValues(),i=rows.findIndex((r,n)=>n>0&&r[0]===obj.id);if(i<0)throw Error('Data tidak ditemukan');sh.getRange(i+1,2).setValue(JSON.stringify(obj));}
function icEvidence_(u,action,d){
 icRequire_(u,'VIEW_OWN');icRequire_(u,'UPLOAD',action!=='photoRead');
 const item=icRows_('ITEMS').find(x=>x.id===d.id&&String(x.user)===String(u.ID));if(!item)throw Error('Akses ditolak');
 const req=icRows_('REQUESTS').find(x=>x.id===item.request);if(!req||req.status==='DIBATALKAN')throw Error('Permintaan tidak aktif');
 const photos=icRows_('PHOTOS').filter(x=>x.item===item.id&&x.user===item.user&&!x.deleted);
 if(action==='photoRead'){const p=photos.find(x=>x.id===d.photo);if(!p)throw Error('Foto tidak ditemukan');return storageEvidenceRead_(p,'05_PENGECEKAN_INVENTARIS');}
 const revising=item.status==='PERLU REVISI';if(revising)icRequire_(u,'RESUBMIT');
 if(!['BELUM DIKERJAKAN','DRAFT','PERLU REVISI'].includes(item.status))throw Error('Bukti sudah dikirim');
 if(action==='photoUpload'){
 const key=String(d.key||'');if(!/^[a-zA-Z0-9-]{16,100}$/.test(key))throw Error('Kunci tidak valid');const prior=icRows_('PHOTOS').find(x=>x.id===key);if(prior){if(prior.item!==item.id||prior.user!==item.user||prior.deleted||(prior.version||1)!==(item.version||1))throw Error('Kunci foto sudah digunakan');return {id:prior.id};}
 if(photos.filter(p=>(p.version||1)===(item.version||1)).length>=8)throw Error('Maksimal 8 foto');const raw=String(d.base64||'');if(raw.length>4200000)throw Error('Maksimal 3 MB');const bytes=Utilities.base64Decode(raw),b=bytes.map(x=>x&255);let mime='';if(b[0]===255&&b[1]===216&&b[2]===255)mime='image/jpeg';else if(b.slice(0,8).join(',')==='137,80,78,71,13,10,26,10')mime='image/png';if(!mime||bytes.length>3145728)throw Error('Format JPEG/PNG maksimal 3 MB');
 let folder=storageFolder_('05_PENGECEKAN_INVENTARIS');const now=new Date();[Utilities.formatDate(now,Session.getScriptTimeZone(),'yyyy'),Utilities.formatDate(now,Session.getScriptTimeZone(),'MM'),item.request,String(item.user),String(item.asset.code||item.asset.id),'V'+(item.version||1)].forEach(n=>{n=n.replace(/[\\/]/g,'_');const it=folder.getFoldersByName(n);folder=it.hasNext()?it.next():folder.createFolder(n);storagePrivate_(folder);});
 const hash=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,bytes));const file=folder.createFile(Utilities.newBlob(bytes,mime,key+(mime==='image/png'?'.png':'.jpg')));const photo={id:key,item:item.id,request:item.request,task:item.task,user:item.user,fileId:file.getId(),mime,size:bytes.length,hash,version:item.version||1,at:now.toISOString()};try{icAdd_('PHOTOS',photo);}catch(e){file.setTrashed(true);throw e;}if(!revising)item.status='DRAFT';icPut_('ITEMS',item);icLog_(u,'UPLOAD',item.id);return {id:key};}
 if(action==='photoDelete'){const p=photos.find(x=>x.id===d.photo);if(!p)throw Error('Foto tidak ditemukan');if((p.version||1)!==(item.version||1))throw Error('Bukti lama tidak dapat dihapus');p.deleted=true;icPut_('PHOTOS',p);icLog_(u,'DELETE_DRAFT_PHOTO',item.id);return true;}
 const condition=String(d.condition||''),location=String(d.location||'').trim().slice(0,300),notes=String(d.notes||'').trim().slice(0,2000);const conditions=['Baik','Rusak ringan','Rusak berat','Dalam perbaikan','Tidak ditemukan','Hilang','Lainnya'];if(action==='submit'){if(!conditions.includes(condition)||!location)throw Error('Kondisi dan lokasi wajib diisi');if(['Hilang','Tidak ditemukan'].includes(condition)){if(!notes)throw Error('Alasan wajib diisi');}else if(!photos.length)throw Error('Minimal satu foto');}
 item.evidence={condition,location,notes,photos:photos.map(p=>p.id),at:new Date().toISOString()};item.status=action==='submit'?(revising?'MENUNGGU VERIFIKASI ULANG':'MENUNGGU VERIFIKASI'):(revising?'PERLU REVISI':'DRAFT');icPut_('ITEMS',item);icRefreshRequestStatus_(item.request);icLog_(u,action.toUpperCase(),item.id);return true;
}

function icReview_(u,action,d){
 icRequire_(u,'VERIFY',action==='review');icRequire_(u,'VIEW_ALL');
 const requests=icRows_('REQUESTS'), items=icRows_('ITEMS').filter(i=>requests.some(r=>r.id===i.request));
 if(action==='reviewList'){const photos=icRows_('PHOTOS'),reviews=icRows_('REVIEWS');return {requests,items:items.map(i=>({...i,photoIds:photos.filter(p=>p.item===i.id&&!p.deleted).map(p=>p.id),reviews:reviews.filter(r=>r.item===i.id)}))};}
 const i=items.find(x=>x.id===d.id);if(!i)throw Error('Inventaris tidak ditemukan');
 if(action==='reviewPhoto'){icRequire_(u,'DOWNLOAD_PHOTO');const p=icRows_('PHOTOS').find(x=>x.item===i.id&&x.id===d.photo&&!x.deleted);if(!p)throw Error('Foto tidak ditemukan');return storageEvidenceRead_(p,'05_PENGECEKAN_INVENTARIS');}
 if(String(i.user)===String(u.ID))throw Error('Tidak boleh memverifikasi bukti sendiri');
 if(!['MENUNGGU VERIFIKASI','MENUNGGU VERIFIKASI ULANG'].includes(i.status))throw Error('Status sudah berubah');
 if(requests.find(r=>r.id===i.request).status==='DIBATALKAN')throw Error('Permintaan dibatalkan');
 const choices={approve:['APPROVE','DISETUJUI'],revision:['REQUEST_REVISION','PERLU REVISI'],issue:['FLAG_ISSUE','BERMASALAH']}, c=choices[d.decision];if(!c)throw Error('Keputusan tidak valid');icRequire_(u,c[0]);
 const notes=String(d.notes||'').trim().slice(0,2000);if(d.decision!=='approve'&&!notes)throw Error('Catatan wajib diisi');
 const review={id:Utilities.getUuid(),item:i.id,actor:u.ID,at:new Date().toISOString(),before:i.status,after:c[1],notes,evidence:i.evidence,version:i.version||1};icAdd_('REVIEWS',review);i.status=c[1];i.review=review;if(d.decision==='revision')i.version=(i.version||1)+1;icPut_('ITEMS',i);icRefreshRequestStatus_(i.request);icLog_(u,'REVIEW_'+d.decision,i.id);return true;
}

function icSend_(u,data){icRequire_(u,'CREATE');icRequire_(u,'SEND');const key=String(data.key||'');if(!/^[a-zA-Z0-9-]{16,100}$/.test(key))throw Error('Kunci transaksi tidak valid');const id='IC-'+key;const old=icRows_('REQUESTS').find(r=>r.id===id);if(old){if(old.actor!==u.ID)throw Error('Akses ditolak');return {id,duplicate:true};}const title=String(data.title||'').trim().slice(0,200),due=new Date(data.due);if(!title||!Number.isFinite(due.getTime())||due<=new Date())throw Error('Judul dan batas waktu wajib valid');const selected=new Set(Array.isArray(data.pairs)?data.pairs:[]),eligible=icEligible_(),targets=eligible.map(p=>({...p,assets:p.assets.filter(a=>selected.has(JSON.stringify([p.id,a.id])))})).filter(p=>p.assets.length);if(!targets.length||targets.reduce((n,p)=>n+p.assets.length,0)!==selected.size)throw Error('Kepemilikan berubah atau pilihan tidak valid. Muat ulang.');if(selected.size>300)throw Error('Maksimal 300 detail per permintaan');const at=new Date().toISOString();const req={id,actor:u.ID,finance:u.Name,title,due:due.toISOString(),at,period:String(data.period||'').slice(0,80),type:String(data.type||'').slice(0,80),instructions:String(data.instructions||'').slice(0,2000),status:'AKTIF',notify:data.notify===true};const tasks=targets.map(p=>({id:id+'-'+p.id,request:id,user:p.id,name:p.name,role:p.role}));const items=targets.flatMap((p,i)=>p.assets.map(a=>({id:Utilities.getUuid(),request:id,task:tasks[i].id,user:p.id,asset:a,status:'BELUM DIKERJAKAN'})));const existingTasks=icRows_('TASKS'),existingItems=icRows_('ITEMS');tasks.forEach(t=>{if(!existingTasks.some(x=>x.id===t.id))icAdd_('TASKS',t);});items.forEach(t=>{if(!existingItems.some(x=>x.task===t.task&&x.asset.id===t.asset.id))icAdd_('ITEMS',t);});icAdd_('REQUESTS',req);icLog_(u,'SEND',id);return {id};}

function icSchedule_(u,action,d){
 icRequire_(u,'SCHEDULE');
 const rows=icRows_('SCHEDULES').filter(x=>x.actor===u.ID);
 if(action==='scheduleList')return rows;
 if(action==='scheduleToggle'){const x=rows.find(x=>x.id===d.id);if(!x)throw Error('Jadwal tidak ditemukan');x.active=d.active===true;icPut_('SCHEDULES',x);return true;}
 if(action==='scheduleSave'){
 icRequire_(u,'CREATE');icRequire_(u,'SEND');const title=String(d.title||'').trim().slice(0,200),days=Number(d.days),deadline=Number(d.deadline),next=new Date(d.next);
 if(!title||!Number.isInteger(days)||days<1||days>366||!Number.isInteger(deadline)||deadline<1||deadline>90||!Number.isFinite(+next)||next<=new Date())throw Error('Data jadwal tidak valid');
 const role=String(d.role||'');if(role&&!posmUsers_().some(x=>x.Role===role))throw Error('Role tidak valid');
 const x={id:Utilities.getUuid(),actor:u.ID,title,days,deadline,next:next.toISOString(),role,instructions:String(d.instructions||'').slice(0,2000),notify:d.notify===true,active:true};icAdd_('SCHEDULES',x);icLog_(u,'SCHEDULE_CREATE',x.id);return x;
 }throw Error('Operasi jadwal tidak valid');
}
// Run once from the Apps Script editor as project owner.
function installInventoryCheckTrigger_(){if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='inventoryCheckTick_'))ScriptApp.newTrigger('inventoryCheckTick_').timeBased().everyMinutes(15).create();}
function inventoryCheckTick_(){
 const now=new Date();auditLock_(()=>{posmPruneSessions_();const users=posmUsers_();icRows_('SCHEDULES').filter(x=>x.active&&new Date(x.next)<=now).slice(0,5).forEach(x=>{try{const u=users.find(u=>u.ID===x.actor);if(!u||!icActive_(u))throw Error('Akun jadwal tidak aktif');icRequire_(u,'SCHEDULE');const pairs=icEligible_().filter(p=>!x.role||p.role===x.role).flatMap(p=>p.assets.map(a=>JSON.stringify([p.id,a.id])));if(pairs.length)icSend_(u,{key:x.id+'-'+new Date(x.next).getTime(),title:x.title,period:Utilities.formatDate(new Date(x.next),Session.getScriptTimeZone(),'yyyy-MM'),type:'Rutin',due:new Date(+now+x.deadline*86400000).toISOString(),pairs,instructions:x.instructions,notify:x.notify});x.lastResult=pairs.length?'OK':'Tidak ada inventaris';let next=new Date(x.next);do{next=new Date(+next+x.days*86400000);}while(next<=now);x.next=next.toISOString();}catch(e){x.lastResult=String(e.message).slice(0,300);}x.lastRun=now.toISOString();icPut_('SCHEDULES',x);});});
 icNotifyTick_();
}
function icNotifyTick_(){
 const props=PropertiesService.getScriptProperties();if(!waReady_(props))return;
 const jobs=auditLock_(()=>{const requests=icRows_('REQUESTS').filter(r=>r.notify&&r.status!=='DIBATALKAN'),items=icRows_('ITEMS'),users=posmUsers_().filter(icActive_),logs=icRows_('LOGS'),templates=tcRows_('TEMPLATE_WA'),jobs=[];
 function queue(key,category,r,u,extra){if(!u||!u.Phone||jobs.length>=10||logs.some(l=>l.id===key)||jobs.some(j=>j.id===key))return;const t=templates.find(t=>t.category===category&&t.active&&!t.deleted&&t.isDefault);if(!t)return;const message=tcRender_(t.body,{nama_pengguna:u.Name,nama_finance:r.finance,nomor_pengecekan:r.id,judul_pengecekan:r.title,periode:r.period,batas_waktu:r.due,link_aplikasi:ScriptApp.getService().getUrl()||'',...extra});if(!message.trim())return;const log={id:key,action:'WA_'+category,object:r.id,actor:u.ID,at:new Date().toISOString(),status:'pending'};icAdd_('LOGS',log);jobs.push({...log,target:u.Phone,message});}
 requests.forEach(r=>{const group=items.filter(i=>i.request===r.id);[...new Set(group.map(i=>i.user))].forEach(id=>{const u=users.find(u=>u.ID===id),own=group.filter(i=>i.user===id),extra={jumlah_inventaris:own.length,daftar_inventaris:own.map(i=>i.asset.name).join('\n')};queue('WA-NEW-'+r.id+'-'+id,'IC_NEW',r,u,extra);const pending=own.some(i=>['BELUM DIKERJAKAN','DRAFT','PERLU REVISI'].includes(i.status)),left=new Date(r.due)-new Date();if(pending&&left<=86400000)queue('WA-DUE-'+r.id+'-'+id+(left<0?'-LATE':''),left<0?'IC_LATE':'IC_REMINDER',r,u,extra);own.forEach(i=>{if(i.review&&['DISETUJUI','PERLU REVISI','BERMASALAH'].includes(i.status))queue('WA-REVIEW-'+i.review.id,i.status==='DISETUJUI'?'IC_APPROVED':i.status==='PERLU REVISI'?'IC_REVISION':'IC_ISSUE',r,u,{kode_inventaris:i.asset.code,nama_inventaris:i.asset.name,status:i.status,catatan_finance:i.review.notes,alasan_revisi:i.review.notes});});});});return jobs;});
 jobs.forEach(j=>{const {target,message,...log}=j;try{sendWhatsAppMessage_(target,message);log.status='accepted';}catch(e){log.status='failed_or_unknown';log.error=String(e.message).slice(0,300);}auditLock_(()=>icPut_('LOGS',log));});
}

// v23.18.4: read-only reporting, no changes to asset accounting.
function icReport_(u,action,d){
 icRequire_(u,action==='history'?'VIEW_HISTORY':'REPORT');
 const all=icHas_(u,'VIEW_ALL');if(!all)icRequire_(u,'VIEW_OWN');
 if(d.export===true)icRequire_(u,'EXPORT');
 const req=new Map(icRows_('REQUESTS').map(r=>[r.id,r])),tasks=new Map(icRows_('TASKS').map(t=>[t.id,t]));
 const reviews=icRows_('REVIEWS'), byItem=new Map();reviews.forEach(r=>{if(!byItem.has(r.item))byItem.set(r.item,[]);byItem.get(r.item).push(r);});
 const rows=icRows_('ITEMS').filter(i=>req.has(i.request)&&(all||String(i.user)===String(u.ID))).map(i=>{const r=req.get(i.request),t=tasks.get(i.task)||{},h=(byItem.get(i.id)||[]).sort((a,b)=>String(a.at).localeCompare(String(b.at))),approved=h.filter(x=>x.after==='DISETUJUI').pop();return {id:i.id,assetId:i.asset.id,code:i.asset.code,name:i.asset.name,category:i.asset.category,holder:t.name||'',role:t.role||'',request:r.id,title:r.title,period:r.period,due:r.due,status:i.status,condition:i.evidence?.condition||'',location:i.evidence?.location||'',submitted:!!i.evidence?.at&&!['DRAFT','BELUM DIKERJAKAN'].includes(i.status),late:Date.parse(r.due)<Date.now()&&!['DISETUJUI','DIBATALKAN'].includes(i.status),revisions:h.filter(x=>x.after==='PERLU REVISI').length,verifiedAt:approved?.at||'',verifiedCondition:approved?.evidence?.condition||'',history:action==='history'?h.map(x=>({at:x.at,after:x.after,notes:x.notes,actor:x.actor})):[]};});
 return {rows,canExport:icHas_(u,'EXPORT'),scope:all?'Semua':'Sendiri'};
}

// v23.18.5: conservative request aggregation and expired session cleanup.
function icRequestStatus_(items){
 const states=items.map(i=>i.status);
 if(!states.length)return 'AKTIF';
 if(states.every(x=>x==='DISETUJUI'))return 'SELESAI';
 if(states.every(x=>x==='BELUM DIKERJAKAN'))return 'AKTIF';
 if(states.some(x=>x==='DISETUJUI'))return 'SELESAI SEBAGIAN';
 return 'DALAM PROSES';
}
function icRefreshRequestStatus_(id){
 const r=icRows_('REQUESTS').find(x=>x.id===id);
 if(!r||['DIBATALKAN','DITUTUP DENGAN TEMUAN'].includes(r.status))return;
 const next=icRequestStatus_(icRows_('ITEMS').filter(i=>i.request===id));
 if(r.status!==next){r.status=next;icPut_('REQUESTS',r);}
}
function posmPruneSessions_(){
 const props=PropertiesService.getScriptProperties(),all=props.getProperties(),now=Date.now();
 Object.keys(all).filter(k=>k.startsWith('POSM_SESSION:')).forEach(k=>{let v;try{v=JSON.parse(all[k]);}catch(e){}if(!v||!Number.isFinite(v.created)||!Number.isFinite(v.last)||now-v.created>=21600000||now-v.last>=21600000)props.deleteProperty(k);});
}

// v23.18.5.7: private Drive storage, legacy read compatibility.
function storageColumns_(table){return ({Items:['Photo'],Assets:['Photo'],Asset_Transactions:['HandoverPhoto'],Audit_Responses:['PhotoFisik','PhotoTag'],Transactions:['ProofPhoto'],Branding:['Logo']})[table]||[];}
function storageFolder_(name){
 const p=PropertiesService.getScriptProperties();let id=p.getProperty('POSM_STORAGE_ROOT');
 let root;if(id){root=DriveApp.getFolderById(id);}else{root=DriveApp.createFolder('POSM & INVENTARIS');p.setProperty('POSM_STORAGE_ROOT',root.getId());}
 storagePrivate_(root);
 const it=root.getFoldersByName(name),folder=it.hasNext()?it.next():root.createFolder(name);
 return storagePrivate_(folder);
}
function storageValue_(table,col,value){
 if(!storageColumns_(table).includes(col)||!value)return value;
 if(typeof value!=='string')throw Error('Format gambar tidak valid.');
 if(table==='Branding' && /^https:\/\//i.test(value))return value;
 const m=/^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+/]+=*)$/.exec(value);
 if(!m||m[2].length>4200000)throw Error('Gambar tidak valid atau terlalu besar.');
 const bytes=Utilities.base64Decode(m[2]),b=bytes.map(x=>x&255);
 const valid=m[1]==='jpeg'?b[0]===255&&b[1]===216&&b[2]===255:m[1]==='png'?b.slice(0,8).join(',')==='137,80,78,71,13,10,26,10':b.slice(0,4).join(',')==='82,73,70,70'&&b.slice(8,12).join(',')==='87,69,66,80';
 if(!valid||bytes.length>3145728)throw Error('Format atau ukuran gambar tidak valid.');
 const folder=storageFolder_(({Items:'03_POSM_MASTER',Assets:'04_INVENTARIS_MASTER',Asset_Transactions:'04_INVENTARIS_MUTASI',Audit_Responses:'05_AUDIT_LEGACY',Transactions:'03_POSM_MUTASI',Branding:'01_BRANDING'})[table]);
 const file=folder.createFile(Utilities.newBlob(bytes,'image/'+m[1],Utilities.getUuid()+'.'+(m[1]==='jpeg'?'jpg':m[1])));
 return 'driveimg:'+file.getId();
}
function storageRead_(value){
 if(typeof value!=='string'||!/^driveimg:[A-Za-z0-9_-]+$/.test(value))return value;
 try{const file=storageSafeFile_(value.slice(9),3145728),blob=file.getBlob();if(!/^image\/(jpeg|png|webp)$/.test(blob.getContentType()))return '';return 'data:'+blob.getContentType()+';base64,'+Utilities.base64Encode(blob.getBytes());}catch(e){console.warn('Foto Drive tidak tersedia');return '';}
}
// Run from Apps Script editor as owner. One bounded batch; rerun until remaining is zero.
function migratePosmImages_(){return auditLock_(()=>{
 let migrated=0,remaining=0;const failures=[];
 for(const table of ['Items','Assets','Asset_Transactions','Audit_Responses','Transactions']){
 const sheet=getDatabase_().getSheetByName(table);if(!sheet)continue;const rows=sheet.getDataRange().getValues();
 for(const col of storageColumns_(table)){const c=rows[0].indexOf(col);if(c<0)continue;
 for(let i=1;i<rows.length;i++){const v=rows[i][c];if(typeof v!=='string'||!v.startsWith('data:image/'))continue;
 if(migrated>=10||failures.length>=5){remaining++;continue;}
 let ref='',cell=sheet.getRange(i+1,c+1);try{if(cell.getValue()!==v)throw Error('Data berubah; ulangi migrasi');ref=storageValue_(table,col,v);if(storageRead_(ref)!==v)throw Error('Verifikasi gambar gagal');cell.setValue(ref);SpreadsheetApp.flush();if(cell.getValue()!==ref)throw Error('Verifikasi referensi gagal');migrated++;}catch(e){if(ref){try{if(cell.getValue()===v)DriveApp.getFileById(ref.slice(9)).setTrashed(true);}catch(cleanup){console.warn('Pembersihan migrasi gagal');}}failures.push(table+' baris '+(i+1)+': '+e.message);remaining++;}
 }} }
 const result={migrated,remaining,failures};console.log(JSON.stringify(result));return result;
});}

// v23.18.5.8: administrator-only storage management.
function posmStorageAdmin(token, action, input) {
 const actor=resumePosm(token); if(actor.Role!=='Admin Utama')throw Error('Akses penyimpanan ditolak.');
 const props=PropertiesService.getScriptProperties();
 function inspect(){const id=props.getProperty('POSM_STORAGE_ROOT')||'';let remaining=0,refs=0;for(const table of ['Items','Assets','Asset_Transactions','Audit_Responses','Transactions']){const sh=getDatabase_().getSheetByName(table);if(!sh)continue;const rows=sh.getDataRange().getValues();for(const col of storageColumns_(table)){const c=rows[0].indexOf(col);if(c<0)continue;for(let i=1;i<rows.length;i++){const v=String(rows[i][c]||'');if(v.startsWith('data:image/'))remaining++;else if(v.startsWith('driveimg:'))refs++;}}}return {id,remaining,refs};}
 function check(id,write){const f=DriveApp.getFolderById(id);storagePrivate_(f);if(write){let probe;try{probe=f.createFile(Utilities.newBlob('POSM storage test','text/plain','POSM_TEST_'+Utilities.getUuid()+'.txt'));if(probe.getBlob().getDataAsString()!=='POSM storage test')throw Error('Verifikasi tulis gagal.');}finally{if(probe)probe.setTrashed(true);}}return f;}
 if(action==='status'){const r=inspect();r.connected=false;if(r.id){try{r.name=check(r.id,false).getName();r.connected=true;}catch(e){r.error=e.message;}}return r;}
 if(action==='test'||action==='save')return auditLock_(()=>{const id=storageNormalizeId_(input);let f;try{f=check(id,true);}catch(e){throw Error('Uji akses baca/tulis gagal: '+e.message);}if(action==='save'){props.setProperty('POSM_STORAGE_ROOT',f.getId());if(props.getProperty('POSM_STORAGE_ROOT')!==f.getId())throw Error('Verifikasi penyimpanan gagal.');}return {id:f.getId(),name:f.getName(),savedId:props.getProperty('POSM_STORAGE_ROOT')||''};});
 if(action==='audit')return storageAudit_(input);
 if(action==='monitor')return storageMonitor_();
 if(action==='migrate'){const id=props.getProperty('POSM_STORAGE_ROOT');if(!id)throw Error('Simpan folder sebelum migrasi.');check(id,true);return migratePosmImages_();}
 throw Error('Aksi tidak dikenal.');
}

// v23.18.5.9: request-local bounded memo; never shared across sessions.
function storageReadMemo_(value,memo){
 if(typeof value!=='string'||!/^driveimg:[A-Za-z0-9_-]+$/.test(value))return value;
 if(memo.has(value))return memo.get(value);
 const result=storageRead_(value);
 if(result && result.length<=150000 && memo.size<100) memo.set(value,result);
 return result;
}

// v23.18.6.0: archive issued Template Center snapshots only.
function tcPdf_(doc,archiveOnly){
 const name=String(doc.number||doc.id).replace(/[^A-Za-z0-9_-]/g,'-').slice(0,100)+'.pdf';
 let file;
 if(doc.pdfId){file=storageSafeFile_(doc.pdfId,5242880,'06_DOKUMEN');}
 else {
  const blob=Utilities.newBlob(doc.html,'text/html','document.html').getAs(MimeType.PDF).setName(name);
  if(blob.getBytes().length>5242880)throw Error('PDF terlalu besar.');
  file=storageFolder_('06_DOKUMEN').createFile(blob);
  try{tcPut_('DOCUMENT_LOG',{...doc,pdfId:file.getId(),pdfDate:tcNow_(),archiveStatus:'ARCHIVED',archiveError:'',archiveNext:0});SpreadsheetApp.flush();}catch(e){const saved=tcRows_('DOCUMENT_LOG').find(x=>x.id===doc.id);if(!saved||saved.pdfId!==file.getId()){file.setTrashed(true);throw e;}}
 }
 if(file.getSharingAccess()!==DriveApp.Access.PRIVATE||file.getMimeType()!==MimeType.PDF||file.getSize()>5242880)throw Error('PDF tidak memenuhi aturan penyimpanan.');
 return archiveOnly?{name}: {name,base64:Utilities.base64Encode(file.getBlob().getBytes())};
}

function storageNormalizeId_(input){
 let id=String(input||'').replace(/[\u200B-\u200F\u202A-\u202E\u2060\uFEFF]/g,'').trim();
 const m=id.match(/^https:\/\/drive\.google\.com\/drive\/(?:u\/\d+\/)?folders\/([A-Za-z0-9_-]+)(?:[/?#].*)?$/i)||id.match(/^https:\/\/drive\.google\.com\/open\?id=([A-Za-z0-9_-]+)(?:&.*)?$/i);
 if(m)id=m[1];if(!/^[A-Za-z0-9_-]{10,200}$/.test(id))throw Error('ID folder tidak valid. Gunakan ID atau URL folder Google Drive.');return id;
}

// v23.18.6.1: validate referenced files without changing historical records.
// v23.21.7.4: private owner-only storage and bounded ancestry checks.
function storagePrivate_(f){
 const owner=f.getOwner(), email=owner&&owner.getEmail(), effective=Session.getEffectiveUser().getEmail();
 if(!email||!effective||email.toLowerCase()!==effective.toLowerCase()||f.isTrashed()||f.getSharingAccess()!==DriveApp.Access.PRIVATE||f.getEditors().length||f.getViewers().length)throw Error('Penyimpanan harus privat dan dimiliki akun eksekusi.');
 return f;
}
function storageUnder_(file,rootId,category){
 if(!rootId)throw Error('Folder penyimpanan belum dikonfigurasi.');
 let node=storagePrivate_(file),child=null;const seen=new Set();
 for(let depth=0;depth<32;depth++){
  const id=node.getId();if(seen.has(id))break;seen.add(id);
  if(id===rootId){if(!child||(category&&child.getName()!==category))throw Error('Kategori penyimpanan tidak sesuai.');return file;}
  const parents=node.getParents();if(!parents.hasNext())break;child=node;node=storagePrivate_(parents.next());if(parents.hasNext())throw Error('Induk file ambigu.');
 }
 throw Error('File di luar folder penyimpanan.');
}
function storageSafeFile_(id,max,category){
 if(!/^[A-Za-z0-9_-]{10,200}$/.test(String(id||'')))throw Error('Referensi file tidak valid.');
 const f=DriveApp.getFileById(id);
 if(f.getSize()>max)throw Error('File tidak memenuhi aturan penyimpanan.');
 storageUnder_(f,PropertiesService.getScriptProperties().getProperty('POSM_STORAGE_ROOT'),category);
 return f;
}
function storageEvidenceRead_(p,category){
 const f=storageSafeFile_(p.fileId,3145728,category),blob=f.getBlob(),bytes=blob.getBytes();
 if(!/^image\/(jpeg|png)$/.test(p.mime)||blob.getContentType()!==p.mime)throw Error('Format bukti tidak sesuai.');
 if(p.hash&&Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,bytes))!==p.hash)throw Error('Integritas bukti tidak sesuai.');
 return {mime:p.mime,base64:Utilities.base64Encode(bytes)};
}
function storageReferences_(){
 const refs=[];for(const table of ['Items','Assets','Asset_Transactions','Audit_Responses','Transactions']){const sh=getDatabase_().getSheetByName(table);if(!sh)continue;const rows=sh.getDataRange().getValues();for(const col of storageColumns_(table)){const c=rows[0].indexOf(col);if(c<0)continue;for(let i=1;i<rows.length;i++){const v=String(rows[i][c]||'');if(v.startsWith('driveimg:'))refs.push({id:v.slice(9),label:table+' / '+col+' / baris '+(i+1),max:3145728,mime:/^image\/(jpeg|png|webp)$/});}}}
 for(const x of cashRows_('EXPENSES'))if(x.receipt&&x.receipt.fileId)refs.push({id:x.receipt.fileId,label:'Bukti kas '+x.id,max:3145728,mime:/^image\/(jpeg|png)$/});
 const logo=PropertiesService.getScriptProperties().getProperty('POSM_BRANDING_LOGO')||'';if(logo.startsWith('driveimg:'))refs.push({id:logo.slice(9),label:'Branding',max:3145728,mime:/^image\/(jpeg|png|webp)$/});
 for(const p of icRows_('PHOTOS'))if(p.fileId)refs.push({id:p.fileId,label:'Bukti '+p.id,max:3145728,mime:/^image\/(jpeg|png)$/});
 for(const d of tcRows_('DOCUMENT_LOG'))if(d.pdfId)refs.push({id:d.pdfId,label:'Dokumen '+d.number,max:5242880,mime:/^application\/pdf$/});
 return refs;
}
function storageAudit_(offset){
 const refs=storageReferences_();offset=Math.max(0,Math.min(refs.length,Math.floor(Number(offset)||0)));
 let ok=0;const issues=[];const batch=refs.slice(offset,offset+50);for(const r of batch){try{const f=storageSafeFile_(r.id,r.max);if(!r.mime.test(f.getMimeType()))throw Error('Format tidak sesuai');ok++;}catch(e){issues.push(r.label+': file hilang, tidak dapat diakses, atau tidak memenuhi aturan.');}}
 return {checked:batch.length,total:refs.length,offset,next:offset+batch.length<refs.length?offset+batch.length:null,ok,issues};
}

// v23.18.6.2: catalog image retrieval by registered reference, never arbitrary Drive ID.
function posmCatalogImage(token,ref){
 const actor=resumePosm(token);
 if(!/^driveimg:[A-Za-z0-9_-]{10,200}$/.test(String(ref)))throw Error('Referensi tidak valid.');
 const scope=posmCoreScope_(actor);
 for(const table of ['Items','Assets']){
 const rows=icSource_(table);
 if(rows.some(r=>r.Photo===ref&&posmCoreRowVisible_(actor,table,r,false,scope))){const data=storageRead_(ref);if(!data)throw Error('Foto tidak tersedia.');return data;}
 }throw Error('Akses foto ditolak.');
}

function tcIssueSnapshot_(t,d,a){const key='D-'+t.id+'-'+d.nomor_transaksi,old=tcRows_('DOCUMENT_LOG').find(x=>x.id===key);if(old)return {html:old.html,number:old.number};const n=t.numbering||{},now=new Date(),year=String(now.getFullYear()),month=String(now.getMonth()+1).padStart(2,'0'),period=n.reset==='month'?year+month:n.reset==='year'?year:'all',counterId='C-'+t.kind+'-'+period,c=tcRows_('DOCUMENT_NUMBERING').find(x=>x.id===counterId)||{id:counterId,next:Math.max(1,Number(n.start)||1)},number=tcRender_(n.format||'{{prefix}}/{{tahun}}/{{nomor_urut}}',{prefix:n.prefix||t.kind,tahun:year,bulan:month,bulan_romawi:['I','II','III','IV','V','VI','VII','VIII','IX','X','XI','XII'][now.getMonth()],nomor_urut:String(c.next).padStart(Math.min(10,Math.max(1,Number(n.digits)||4)),'0')});if(tcRows_('DOCUMENT_LOG').some(x=>x.number===number))throw Error('Nomor duplikat; periksa format.');c.next++;tcPut_('DOCUMENT_NUMBERING',c);const html=tcHtml_(t,d,number);tcPut_('DOCUMENT_LOG',{id:key,number,html,data:d,templateVersion:t.version,templateId:t.id,date:tcNow_(),actor:a.ID});return {html,number};}

// v23.18.6.3: archive committed transactions using existing numbering and snapshots.
function tcAutoArchiveSafe_(table,id,actor){
 try{
  const row=auditRow_(table,id);if(!row||row.Status!=='APPROVED')return;
  const mapping=table==='Transactions'?{REQ:[['TT','POSM'],['BAST','POSM']],RET:[['TT','POSM']],IN:[['TT','Barang masuk']],OUT:[['TT','Barang keluar']]}:{DISTRIBUTE:[['BAST','Aset']],RETURN:[['TT','Pengembalian aset'],['BAST','Pengembalian aset']]};
  const targets=mapping[row.Type];if(!targets)return;
  tcInit_();const templates=tcRows_('TEMPLATE_DOKUMEN');
  const d=tcData_(id,table);d.nama_pihak_pertama=actor.Name;d.nama_admin=actor.Name;
  for(const [kind,category] of targets){
   try{
    const t=templates.find(x=>x.kind===kind&&x.category===category&&x.active&&x.isDefault&&!x.deleted);if(!t)throw Error('Template default aktif tidak tersedia: '+kind+' '+category);
    tcIssueSnapshot_(t,d,actor);
    const doc=tcRows_('DOCUMENT_LOG').find(x=>x.id==='D-'+t.id+'-'+d.nomor_transaksi);
    if(!doc)throw Error('Snapshot tidak ditemukan.');
    if(!doc.pdfId&&!['PENDING','RETRY','FAILED'].includes(doc.archiveStatus)){tcPut_('DOCUMENT_LOG',{...doc,archiveStatus:'PENDING',archiveSource:table,archiveAttempts:0,archiveNext:0});}
   }catch(e){try{auditAppend_(actor,'activity',{module:'Arsip Dokumen',action:'Arsip otomatis '+kind,object:String(id)},'Gagal');}catch(_){} console.error(String(e.message||e));}
  }
 }catch(e){console.error('Arsip otomatis: '+String(e.message||e));}
}

// v23.18.6.4: read-only bounded storage inventory; no automatic deletion.
function storageMonitor_(){
 const rootId=PropertiesService.getScriptProperties().getProperty('POSM_STORAGE_ROOT');
 if(!rootId)throw Error('Simpan folder terlebih dahulu.');
 const root=DriveApp.getFolderById(rootId);
 if(root.isTrashed()||root.getSharingAccess()!==DriveApp.Access.PRIVATE)throw Error('Folder tidak memenuhi aturan penyimpanan.');
 const refs=storageReferences_(), ids=new Set(refs.map(r=>String(r.id))), seen=new Set(), names=new Map(), folders=[root];
 const out={references:refs.length,uniqueReferences:ids.size,files:0,images:0,pdfs:0,other:0,bytes:0,unreferenced:0,duplicateNames:0,samples:[],partial:false};
 const deadline=Date.now()+20000;let folderCount=0;
 while(folders.length){
  if(Date.now()>deadline||folderCount>=100||out.files>=200){out.partial=true;break;}
  const folder=folders.pop();folderCount++;const files=folder.getFiles();
  while(files.hasNext()){
   if(Date.now()>deadline||out.files>=200){out.partial=true;break;}
   const f=files.next(),id=f.getId();if(seen.has(id)||f.isTrashed())continue;seen.add(id);out.files++;out.bytes+=f.getSize();const mime=f.getMimeType();if(mime.indexOf('image/')===0)out.images++;else if(mime==='application/pdf')out.pdfs++;else out.other++;
   const key=folder.getId()+'|'+f.getName();if(names.has(key))out.duplicateNames++;else names.set(key,true);
   if(!ids.has(id)){out.unreferenced++;if(out.samples.length<20)out.samples.push(f.getName());}
  }
  if(out.partial)break;const sub=folder.getFolders();while(sub.hasNext()){if(folders.length>=100||Date.now()>deadline){out.partial=true;break;}folders.push(sub.next());}if(out.partial)break;
 }
 return out;
}

// v23.18.6.5: durable queue in existing document snapshots.
// Install once from Apps Script editor using the deployment owner's account.
function installArchiveQueueTrigger_(){
 return auditLock_(()=>{if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='archiveQueueTick_'))ScriptApp.newTrigger('archiveQueueTick_').timeBased().everyMinutes(5).create();});
}
function archiveQueueTick_(){
 const lock=LockService.getScriptLock();if(!lock.tryLock(1000))return;
 try{
  const now=Date.now(),deadline=now+20000;
  const jobs=tcRows_('DOCUMENT_LOG').filter(d=>!d.pdfId&&['PENDING','RETRY'].includes(d.archiveStatus)&&Number(d.archiveNext||0)<=now).sort((a,b)=>Number(a.archiveNext||0)-Number(b.archiveNext||0)).slice(0,3);
  for(const d of jobs){if(Date.now()>deadline)break;
   const attempts=Number(d.archiveAttempts||0)+1;
   try{tcPdf_({...d,archiveAttempts:attempts},true);}
   catch(e){const current=tcRows_('DOCUMENT_LOG').find(x=>x.id===d.id);if(current&&current.pdfId)continue;tcPut_('DOCUMENT_LOG',{...d,archiveAttempts:attempts,archiveStatus:attempts>=5?'FAILED':'RETRY',archiveNext:Date.now()+Math.min(60,5*Math.pow(2,attempts-1))*60000,archiveError:String(e.message||e).slice(0,250)});}
  }
 }finally{lock.releaseLock();}
}
function posmArchiveQueueAdmin(token,action){
 const actor=resumePosm(token);if(actor.Role!=='Admin Utama')throw Error('Akses ditolak.');
 if(action==='install')installArchiveQueueTrigger_();
 if(action==='retry')auditLock_(()=>{for(const d of tcRows_('DOCUMENT_LOG').filter(x=>!x.pdfId&&x.archiveStatus==='FAILED').slice(0,50))tcPut_('DOCUMENT_LOG',{...d,archiveStatus:'PENDING',archiveAttempts:0,archiveNext:0,archiveError:''});});
 if(!['install','retry','status'].includes(action))throw Error('Aksi tidak valid.');
 const docs=tcRows_('DOCUMENT_LOG');const out={PENDING:0,RETRY:0,FAILED:0,ARCHIVED:0};for(const d of docs){if(d.pdfId)out.ARCHIVED++;else if(Object.prototype.hasOwnProperty.call(out,d.archiveStatus))out[d.archiveStatus]++;}out.triggerCount=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='archiveQueueTick_').length;
 out.jobs=docs.map(d=>({number:String(d.number||d.id||''),status:d.pdfId?'ARCHIVED':d.archiveStatus||'UNQUEUED',attempts:Number(d.archiveAttempts||0),next:Number(d.archiveNext||0),error:String(d.archiveError||'').slice(0,250)})).reverse().slice(0,100);return out;
}

// Admin-only diagnostic. No automatic fallback or retry; no secrets in history.
function posmWamifyDiagnostic(token, action, target, method) {
  const actor=resumePosm(token);
  if(actor.Role!=='Admin Utama') throw Error('Akses diagnostik ditolak.');
  const props=PropertiesService.getScriptProperties();
  const mask=n=>n.slice(0,5)+'****'+n.slice(-4);
  let sender='',number='',error='';
  const provider=waProvider_(props),hasKey=provider==='fonnte'?!!props.getProperty('FONNTE_TOKEN'):!!(props.getProperty('WAMIFY_API_KEY')||'').trim();
  if(provider==='wamify')try {sender=wamifyNumber_(props.getProperty('WAMIFY_SENDER'));} catch(e){error='Nomor sender belum valid.';}
  if(target) try {number=wamifyNumber_(target);} catch(e){error='Nomor penerima tidak valid.';}
  const history=()=>{try{return JSON.parse(props.getProperty('POSM_WA_TEST_HISTORY')||'[]');}catch(e){return [];}};
  const result={provider,hasKey,sender:sender?mask(sender):'',number:number?mask(number):'',ready:waReady_(props)&&!error,error,history:history()};
  if(action==='inspect') return result;
  if(action!=='send'||!['POST','GET'].includes(method)||(provider==='fonnte'&&method!=='POST')) throw Error('Tindakan tidak valid.');
  if(!result.ready||!number) throw Error(error||'Lengkapi konfigurasi dan nomor tujuan.');
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000)) throw Error('Sistem sibuk. Coba lagi nanti.');
  try {
    const now=Date.now(), last=Number(props.getProperty('POSM_WA_TEST_LAST')||0);
    if(now-last<30000) throw Error('Tunggu 30 detik sebelum pengujian berikutnya. Periksa pesan sebelumnya.');
    props.setProperty('POSM_WA_TEST_LAST',String(now));
  } finally {lock.releaseLock();}
  const start=Date.now(), entry={provider,at:new Date(start).toISOString(),method,number:mask(number),http:null,providerStatus:null,ok:false};
  try {entry.ok=sendWhatsAppMessage_(number,'*TEST NOTIFIKASI*\nPesan percobaan Sistem POSM & Inventaris.',method,entry)===true;entry.detail='Provider menerima permintaan; bukan bukti pesan diterima.';}
  catch(e){const m=String(e.message||'');entry.detail=/^(Wamify|Fonnte) HTTP \d+:|^(Wamify|Fonnte): koneksi gagal/.test(m)?m.slice(0,500):'Pengiriman gagal atau belum pasti.';}
  entry.ms=Date.now()-start;
  if(lock.tryLock(1000)){try{const rows=[entry].concat(history()).slice(0,10);props.setProperty('POSM_WA_TEST_HISTORY',JSON.stringify(rows));result.history=rows;}catch(e){result.historyWarning='Riwayat tidak tersimpan.';}finally{lock.releaseLock();}}else result.historyWarning='Riwayat tidak tersimpan karena sistem sibuk.';
  result.test=entry;return result;
}

// v23.20.0: isolated cash foundation; no payment execution.
const CASH_TABLES_=['TEAMS','MEMBERS','SETTINGS','PERIODS','BILLS','BILL_DETAILS','PAYMENT_ORDERS','PAYMENTS','INCOME','EXPENSES','APPROVALS','LEDGER','PAYMENT_LOGS','AUDIT_LOGS'];
function cashSheet_(n){if(!CASH_TABLES_.includes(n))throw Error('Tabel kas tidak valid');const sh=auditSheet_('CASH_'+n,['ID','JSON']);if(sh.getRange(1,1,1,2).getValues()[0].join('|')!=='ID|JSON')throw Error('Struktur tabel CASH_'+n+' tidak sesuai. Hubungi administrator.');return sh;}
function cashRows_(n){return cashSheet_(n).getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>JSON.parse(r[1]));}
function cashAdd_(n,o){cashSheet_(n).appendRow([o.id,JSON.stringify(o)]);}
function cashHas_(u,p){if(!u||!u.Role)return false;let m={};try{const row=auditRow_('Config','MenuPermissions');if(row){if(typeof row.Value!=='string'||!row.Value.trim())return false;m=JSON.parse(row.Value);if(!m||typeof m!=='object'||Array.isArray(m))return false;}}catch(e){return false;}const k='CASH_'+p;return Object.prototype.hasOwnProperty.call(m,k)?Array.isArray(m[k])&&m[k].includes(u.Role):u.Role==='Admin Utama';}
function cashRequire_(u,p,write=true){moduleGuard_(u,"CASH_"+p,write);if(!cashHas_(u,p))throw Error('Akses kas ditolak');}
function cashTeamScope_(u,teams,members){if(!u||!u.ID)return new Set();if(u.Role==='Admin Utama')return new Set(teams.map(t=>t.id));const ids=new Set(members.filter(m=>m.user===u.ID&&m.active!==false).map(m=>m.team));return new Set(teams.filter(t=>t.active!==false&&ids.has(t.id)).map(t=>t.id));}
function cashScope_(u,teams,members){return cashTeamScope_(u,teams||cashRows_('TEAMS'),members||(u&&u.Role==='Admin Utama'?[]:cashRows_('MEMBERS')));}
function cashTeamAllowed_(u,team){return cashScope_(u).has(team);}
function cashRpc(token,action,d){d=d||{};return auditLock_(()=>{const u=icActor_(token);const log=(a,id)=>cashAdd_('AUDIT_LOGS',{id:Utilities.getUuid(),actor:u.ID,action:a,object:id,at:new Date().toISOString()});
if(action==='init'){cashRequire_(u,'SETTINGS');if(u.Role!=='Admin Utama')throw Error('Khusus Admin Utama');CASH_TABLES_.forEach(cashSheet_);return true;}
if(['billList','billCreate','billMine','billNameAdd','billNameEdit','billNameDelete'].includes(action))return cashBilling_(u,action,d,log);
if(action==='mine'){cashRequire_(u,'MINE',false);const ids=new Set(cashRows_('MEMBERS').filter(m=>m.user===u.ID).map(m=>m.team));return {teams:cashRows_('TEAMS').filter(t=>ids.has(t.id))};}
if(action==='dashboard'){cashRequire_(u,'DASHBOARD',false);const scope=cashScope_(u);return {teams:scope.size,members:cashRows_('MEMBERS').filter(m=>scope.has(m.team)).length};}
cashRequire_(u,'SETTINGS');if(u.Role!=='Admin Utama')throw Error('Pengaturan global khusus Admin Utama');
if(['teamEdit','teamStatus','memberStatus'].includes(action)){
 const table=action==='memberStatus'?'MEMBERS':'TEAMS',sh=cashSheet_(table),rows=sh.getDataRange().getValues(),i=rows.findIndex((r,j)=>j>0&&r[0]===String(d.id||''));
 if(i<1)throw Error('Data tidak ditemukan');const x=JSON.parse(rows[i][1]),before=JSON.stringify(x);
 if(action==='teamEdit'){const name=String(d.name||'').trim();if(!name||name.length>100)throw Error('Nama tim tidak valid');if(cashRows_('TEAMS').some(t=>t.id!==x.id&&t.name.toLowerCase()===name.toLowerCase()))throw Error('Nama tim sudah digunakan');x.name=name;}
 else{if(typeof d.active!=='boolean')throw Error('Status tidak valid');if(action==='memberStatus'&&d.active&&(!cashRows_('TEAMS').some(t=>t.id===x.team&&t.active!==false)||!posmUsers_().some(v=>v.ID===x.user&&icActive_(v))))throw Error('Tim atau akun tidak aktif');x.active=d.active;}
 x.updatedAt=new Date().toISOString();x.updatedBy=u.ID;sh.getRange(i+1,2).setValue(JSON.stringify(x));SpreadsheetApp.flush();
 try{cashAdd_('AUDIT_LOGS',{id:Utilities.getUuid(),actor:u.ID,action,object:x.id,before:JSON.parse(before),after:x,at:x.updatedAt});}catch(e){return {warning:'Data tersimpan, audit tambahan gagal.'};}return true;
}
if(action==='list')return {teams:cashRows_('TEAMS'),members:cashRows_('MEMBERS'),users:posmUsers_().filter(icActive_).map(x=>({id:x.ID,name:x.Name})),settings:cashRows_('SETTINGS')};
if(action==='team'){const name=String(d.name||'').trim();if(!name||name.length>100)throw Error('Nama tim wajib, maksimal 100 karakter');if(cashRows_('TEAMS').some(t=>t.name.toLowerCase()===name.toLowerCase()))throw Error('Tim sudah ada');const id=Utilities.getUuid();cashAdd_('TEAMS',{id,name,createdBy:u.ID,at:new Date().toISOString()});try{log(action,id);}catch(e){console.warn('Audit kas gagal setelah penyimpanan');}return true;}
if(action==='member'||action==='settings'){const team=String(d.team||'');if(!cashRows_('TEAMS').some(t=>t.id===team&&t.active!==false))throw Error('Tim tidak aktif atau tidak ditemukan');if(action==='member'){const user=String(d.user||'');if(!posmUsers_().some(x=>x.ID===user&&icActive_(x)))throw Error('Anggota tidak aktif');if(cashRows_('MEMBERS').some(m=>m.team===team&&m.user===user))throw Error('Anggota sudah terdaftar');const id=Utilities.getUuid();cashAdd_('MEMBERS',{id,team,user});try{log(action,id);}catch(e){console.warn('Audit anggota kas gagal');}}else{const amount=Number(d.amount),period=String(d.period);if(!Number.isSafeInteger(amount)||amount<1||amount>100000000||!['HARIAN','MINGGUAN','BULANAN','TAHUNAN','KHUSUS'].includes(period))throw Error('Nominal atau periode tidak valid');const previous=cashRows_('SETTINGS').filter(x=>x.team===team).slice(-1)[0];if(previous&&previous.amount===amount&&previous.period===period)return true;const id=Utilities.getUuid();cashAdd_('SETTINGS',{id,team,amount,period,at:new Date().toISOString()});try{log(action,id);}catch(e){console.warn('Audit aturan kas gagal');}}return true;}
throw Error('Fungsi kas belum tersedia');});}

// v23.20.1: billing only. One committed batch per team and period key.
function cashBilling_(u,action,d,log){
 const mine=action==='billMine';cashRequire_(u,mine?'MINE':'BILLS',!['billList','billMine'].includes(action));
 const allTeams=cashRows_('TEAMS'),members=cashRows_('MEMBERS'),scope=cashScope_(u,allTeams,members),teams=allTeams.filter(t=>mine||scope.has(t.id)),users=posmUsers_().filter(icActive_),bills=cashRows_('BILLS').filter(b=>mine||scope.has(b.team));
 const names=mine?[]:cashBillNames_(cashRows_('SETTINGS'),bills).filter(x=>scope.has(x.team));
 if(['billNameAdd','billNameEdit','billNameDelete'].includes(action)){
 const team=String(d.team||''),old=action==='billNameAdd'?'':cashBillName_(d.oldName),name=action==='billNameDelete'?'':cashBillName_(d.name);
 if(!teams.some(t=>t.id===team&&t.active!==false))throw Error('Tim tidak valid.');
 const exists=n=>names.some(x=>x.team===team&&x.name.toLowerCase()===n.toLowerCase());
 if(old&&!exists(old))throw Error('Nama uang kas tidak ditemukan atau sudah berubah.');
 if(name&&exists(name)&&(!old||old.toLowerCase()!==name.toLowerCase()))throw Error('Nama uang kas sudah tersedia.');
 const id=Utilities.getUuid();cashAdd_('SETTINGS',{id,kind:'BILL_NAME_EVENT',team,old,name,actor:u.ID,at:new Date().toISOString()});
 try{log(action,id);}catch(e){console.warn('Audit nama kas gagal');}return {team,name,names:cashBillNames_(cashRows_('SETTINGS'),bills).filter(x=>scope.has(x.team))};
 }
 const today=Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM-dd');
 const payments=cashRows_('PAYMENTS'),orders=cashRows_('PAYMENT_ORDERS');
 const rows=bills.flatMap(b=>(b.recipients||[]).filter(r=>!mine||r.user===u.ID).map(r=>({id:r.id,team:b.team,title:b.title,period:b.period,due:b.due,amount:b.amount,user:r.user,name:r.name,status:payments.some(p=>p.billId===r.id)?'LUNAS':orders.some(o=>o.billId===r.id&&o.status==='paid')?'PERLU VERIFIKASI':orders.some(o=>o.billId===r.id&&['open','creating'].includes(o.status))?'MENUNGGU PEMBAYARAN':b.due<today?'TERLAMBAT':'BELUM BAYAR'})));
 if(action!=='billCreate')return {rows,names,teams:mine?teams.filter(t=>members.some(m=>m.team===t.id&&m.user===u.ID)):teams,members:mine?[]:members.filter(m=>m.active!==false&&teams.some(t=>t.id===m.team&&t.active!==false)&&users.some(x=>x.ID===m.user)).map(m=>({team:m.team,user:m.user,name:users.find(x=>x.ID===m.user).Name})),settings:mine?[]:cashRows_('SETTINGS').filter(x=>scope.has(x.team)&&!x.kind)};
 const team=String(d.team||''),title=String(d.title||'').trim(),period=String(d.period||'').trim().toUpperCase(),due=String(d.due||''),amount=Number(d.amount);
 if(!teams.some(t=>t.id===team&&t.active!==false)||!title||title.length>100||!period||period.length>60||!Number.isSafeInteger(amount)||amount<1||amount>100000000)throw Error('Data tagihan tidak valid.');
 if(!names.some(x=>x.team===team&&x.name===title))throw Error('Pilih nama uang kas aktif.');
 if(!/^\d{4}-\d{2}-\d{2}$/.test(due)||!Number.isFinite(Date.parse(due))||new Date(due).toISOString().slice(0,10)!==due||due<today)throw Error('Jatuh tempo tidak valid.');
 const eligible=[...new Set(members.filter(m=>m.team===team&&m.active!==false&&users.some(x=>x.ID===m.user)).map(m=>m.user))];
 const selected=d.all===true?eligible:[...new Set(Array.isArray(d.users)?d.users.map(String):[])];
 if(!selected.length||selected.length>100||selected.some(id=>!eligible.includes(id)))throw Error('Pilih 1-100 anggota aktif dalam tim.');
 if(bills.some(b=>b.team===team&&b.period===period&&(b.recipients||[]).some(r=>selected.includes(r.user))))throw Error('Tagihan periode ini sudah ada untuk salah satu anggota.');
 const id=Utilities.getUuid(),recipients=selected.map(user=>({id:Utilities.getUuid(),user,name:String(users.find(x=>x.ID===user).Name||'').slice(0,150)}));
 const bill={id,team,title,period,due,amount,recipients,createdBy:u.ID,at:new Date().toISOString()};
 if(JSON.stringify(bill).length>45000)throw Error('Batch terlalu besar.');
 cashAdd_('BILLS',bill);SpreadsheetApp.flush();let warning='';try{log('billCreate',id);}catch(e){warning='Tagihan tersimpan, audit tambahan gagal.';}return {id,count:recipients.length,warning};
}

// v23.20.2: read-only NotivGo connectivity; no payment creation.
function posmNotivGoAdmin(token,action,input){
 const u=icActor_(token);if(u.Role!=='Admin Utama')throw Error('Akses NotivGo ditolak.');
 const p=PropertiesService.getScriptProperties(), prefix='POSM_NOTIVGO_';
 const get=k=>p.getProperty(prefix+k)||'';
 const status=()=>({hasKey:!!get('KEY'),qrisId:get('QRIS'),outlet:get('OUTLET'),expiry:Number(get('EXPIRY')||900),history:JSON.parse(get('HISTORY')||'[]')});
 if(action==='webhookStatus'||action==='webhookInstall')return auditLock_(()=>{
  if(action==='webhookInstall'&&!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='cashSyncTick_'))ScriptApp.newTrigger('cashSyncTick_').timeBased().everyMinutes(5).create();
  return {url:ScriptApp.getService().getUrl()||'',trigger:ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='cashSyncTick_'),logs:cashRows_('PAYMENT_LOGS').filter(x=>x.type==='NOTIVGO_HINT').slice(-15).reverse()};
 });
 if(action==='status')return status();
 if(action==='save')return auditLock_(()=>{
  const d=input||{},key=String(d.key||'').trim(),qris=String(d.qrisId||'').trim(),outlet=String(d.outlet||'').trim(),expiry=Number(d.expiry);
  if(key&&(!/^ngk_[A-Za-z0-9_-]+$/.test(key)||key.length>512))throw Error('Format API Key tidak valid.');
  if(!key&&!get('KEY'))throw Error('Masukkan API Key pertama kali.');
  if(qris&&!/^[1-9][0-9]{0,14}$/.test(qris))throw Error('QRIS ID harus angka positif.');
  if(outlet.length>64||/[\x00-\x1f]/.test(outlet))throw Error('Outlet ID tidak valid.');
  if(!Number.isInteger(expiry)||expiry<60||expiry>86400)throw Error('Masa berlaku 60 sampai 86400 detik.');
  const v={};v[prefix+'QRIS']=qris;v[prefix+'OUTLET']=outlet;v[prefix+'EXPIRY']=String(expiry);if(key)v[prefix+'KEY']=key;p.setProperties(v);return status();
 });
 if(action!=='test')throw Error('Aksi tidak valid.');
 const key=auditLock_(()=>{const k=get('KEY');if(!k)throw Error('Simpan API Key terlebih dahulu.');const now=Date.now();if(now-Number(get('LAST')||0)<15000)throw Error('Tunggu 15 detik.');p.setProperty(prefix+'LAST',String(now));return k;});
 const start=Date.now(),entry={provider:'NotivGo',at:new Date(start).toISOString(),http:null,ok:false,detail:'Koneksi gagal.'};
 try{const r=UrlFetchApp.fetch('https://portal.notivgo.com/v1/orders?limit=1',{method:'get',headers:{Authorization:'Bearer '+key,Accept:'application/json'},muteHttpExceptions:true,followRedirects:false});entry.http=r.getResponseCode();let body;try{body=JSON.parse(r.getContentText());}catch(e){}entry.ok=entry.http===200&&!!body&&Array.isArray(body.orders);entry.detail=entry.ok?'API daftar pesanan dapat diakses.':({401:'Autentikasi ditolak.',403:'Akses ditolak.',429:'Batas permintaan tercapai.'}[entry.http]||'Respons API tidak sesuai atau layanan gagal.');}catch(e){}entry.ms=Date.now()-start;
 return auditLock_(()=>{const h=[entry].concat(status().history).slice(0,10);p.setProperty(prefix+'HISTORY',JSON.stringify(h));return {...status(),test:entry};});
}

// v23.20.3: payment orders only; never posts to ledger.
function cashUniqueAmount_(base,orders){
 if(!Number.isSafeInteger(base)||base<1||base>100000000)throw Error('Nominal tagihan tidak valid.');
 const used=new Set(orders.filter(o=>!['expired','canceled'].includes(o.status)||o.review).map(o=>Number(o.amount)));
 const start=Math.floor(Math.random()*999);
 for(let i=0;i<999;i++){const code=1+(start+i)%999;if(!used.has(base+code))return {baseAmount:base,uniqueCode:code,amount:base+code};}
 throw Error('Kode unik habis. Tunggu rekonsiliasi atau hubungi admin.');
}
function cashPayment(token,action,billId){
 return auditLock_(()=>{
 const u=icActor_(token);cashRequire_(u,'MINE');
 if(!['inspect','create','check','cancel'].includes(action))throw Error('Aksi tidak valid.');
 const b=cashRows_('BILLS').find(x=>(x.recipients||[]).some(r=>r.id===billId&&r.user===u.ID));if(!b)throw Error('Tagihan tidak ditemukan.');
 const p=PropertiesService.getScriptProperties(),get=k=>p.getProperty('POSM_NOTIVGO_'+k)||'';
 const key=get('KEY'),qris=get('QRIS'),outlet=get('OUTLET');
 const sheet=cashSheet_('PAYMENT_ORDERS'),rows=sheet.getDataRange().getValues();
 let idx=-1,o=null;for(let i=1;i<rows.length;i++){if(!rows[i][0])continue;const v=JSON.parse(rows[i][1]);if(v.billId===billId&&v.user===u.ID){idx=i+1;o=v;}}
 const save=()=>{if(idx<0){sheet.appendRow([o.id,JSON.stringify(o)]);idx=sheet.getLastRow();}else sheet.getRange(idx,2).setValue(JSON.stringify(o));SpreadsheetApp.flush();};
 const result=(png='')=>({amount:b.amount,uniqueCode:o?Number(o.uniqueCode||0):0,totalAmount:o?o.amount:b.amount,title:b.title,order:o?{ref:o.id,status:o.status,expires:o.expires||0,review:!!o.review}:null,png});
 if(action==='inspect')return result();
 if(!key||!qris)throw Error('Admin harus mengatur API Key dan QRIS ID.');
 const api=(path,method,data)=>{let r;try{r=UrlFetchApp.fetch('https://portal.notivgo.com'+path,{method,headers:{Authorization:'Bearer '+key,Accept:'application/json'},contentType:'application/json',...(data?{payload:JSON.stringify(data)}:{}),muteHttpExceptions:true,followRedirects:false});}catch(e){throw Error('Koneksi belum pasti. Cek status sebelum mencoba kembali.');}const code=r.getResponseCode();if(code<200||code>=300)throw Error('NotivGo HTTP '+code+'. Pesanan belum dapat dipastikan.');try{return JSON.parse(r.getContentText());}catch(e){throw Error('Respons NotivGo tidak valid.');}};
 if(action==='create'){
 if(cashRows_('PAYMENTS').some(x=>x.billId===billId))throw Error('Tagihan sudah lunas.');
 if(o&& !['expired','canceled'].includes(o.status)&&o.status!=='creating'&&o.status!=='open')return result();
 if(o&&o.review)return result();
 if(o&&['creating','open'].includes(o.status)){o=cashSyncOrderLocked_(o.id);return result();}
 if(!o||['expired','canceled'].includes(o.status)){const allocation=cashUniqueAmount_(b.amount,cashRows_('PAYMENT_ORDERS'));o={id:'KAS-'+Utilities.getUuid(),billId,user:u.ID,...allocation,status:'creating',qris,outlet,expiry:Number(get('EXPIRY')||900),at:Date.now()};idx=-1;save();}
 if(o.qris!==qris||o.outlet!==outlet)throw Error('Konfigurasi berubah. Hubungi admin.');
 let r;try{r=api('/v1/generate','post',{order_ref:o.id,amount:String(o.amount),qris_id:Number(o.qris),outlet_id:o.outlet,currency:'IDR',format:'png',create_order:true,expires_in:o.expiry});}catch(err){try{o=cashSyncOrderLocked_(o.id);return result();}catch(syncErr){throw Error('Pesanan belum pasti. Gunakan Cek status; jangan buat pesanan baru.');}}
 if(r.order_ref!==o.id||Number(r.qris_id)!==Number(o.qris)||!r.order_created||!Number.isFinite(Number(r.expires_at)))throw Error('Pesanan belum terkonfirmasi. Cek status.');
 o.status='open';o.expires=Number(r.expires_at);o.review=!!r.warning;save();
 const png=String(r.qris_png_base64||'');if(!/^iVBOR[A-Za-z0-9+/=]+$/.test(png)||png.length>1000000)throw Error('Gambar QRIS tidak valid.');return result(o.review?'':png);
 }
 if(!o)throw Error('Belum ada pesanan.');
 if(action==='cancel'&&o.status!=='open')throw Error('Hanya pesanan terbuka dapat dibatalkan.');
 if(action==='cancel')api('/v1/orders/'+encodeURIComponent(o.id)+'/cancel','post',{});
 const r=api('/v1/orders/'+encodeURIComponent(o.id),'get');
 cashProviderValidate_(o,r);
 if(o.status==='paid'&&r.status!=='paid')throw Error('Status pembayaran berubah; periksa mutasi.');
 o.status=r.status;o.expires=Number(r.expires_at)||o.expires;o.review=!!r.needs_review||r.status==='paid';o.paidVia=String(r.paid_via||'');save();return result();
 });
}

// v23.20.4: provider polling and manual reconciliation. PAYMENTS is the canonical receipt register.
function cashSyncOrder_(ref){
 return auditLock_(()=>cashSyncOrderLocked_(ref));
}
function cashSyncOrderLocked_(ref){
 const sh=cashSheet_('PAYMENT_ORDERS'),rows=sh.getDataRange().getValues();
 const i=rows.findIndex((r,j)=>j>0&&r[0]===ref);if(i<1)throw Error('Pesanan tidak ditemukan.');
 const o=JSON.parse(rows[i][1]);if(!['creating','open','paid','expired','canceled'].includes(o.status))throw Error('Status lokal tidak valid.');
 const key=PropertiesService.getScriptProperties().getProperty('POSM_NOTIVGO_KEY');if(!key)throw Error('API Key belum tersedia.');
 const r=UrlFetchApp.fetch('https://portal.notivgo.com/v1/orders/'+encodeURIComponent(ref),{headers:{Authorization:'Bearer '+key,Accept:'application/json'},muteHttpExceptions:true,followRedirects:false});
 if(r.getResponseCode()!==200)throw Error('NotivGo HTTP '+r.getResponseCode());
 const v=JSON.parse(r.getContentText());cashProviderValidate_(o,v);
 if(o.status==='paid'&&v.status!=='paid')throw Error('Status pembayaran berubah; periksa mutasi.');
 o.status=v.status;o.review=!!v.needs_review||v.status==='paid';o.paidVia=String(v.paid_via||'');o.expires=Number(v.expires_at)||o.expires;o.syncedAt=Date.now();sh.getRange(i+1,2).setValue(JSON.stringify(o));SpreadsheetApp.flush();return o;
}
function cashSyncTick_(){
 const start=Date.now(),p=PropertiesService.getScriptProperties();
 const rows=auditLock_(()=>cashRows_('PAYMENT_ORDERS').filter(o=>['creating','open'].includes(o.status)).sort((a,b)=>a.id.localeCompare(b.id)));
 const cursor=p.getProperty('POSM_CASH_SYNC_CURSOR')||'';const ordered=rows.filter(o=>o.id>cursor).concat(rows.filter(o=>o.id<=cursor));
 for(const o of ordered.slice(0,5)){if(Date.now()-start>20000)break;try{cashSyncOrder_(o.id);}catch(e){console.warn('Cash sync failed for '+o.id);}p.setProperty('POSM_CASH_SYNC_CURSOR',o.id);}
}
function cashProviderValidate_(o,v){
 if(!v||v.order_ref!==o.id||!Number.isSafeInteger(o.amount)||o.amount<=0||!['number','string'].includes(typeof v.amount)||!/^\d+(?:\.0+)?$/.test(String(v.amount))||Number(v.amount)!==o.amount||!['open','paid','expired','canceled'].includes(v.status))throw Error('Data provider tidak cocok.');
 if(v.qris_id!=null&&String(v.qris_id)!==String(o.qris)||v.outlet_id!=null&&String(v.outlet_id)!==String(o.outlet)||v.currency!=null&&v.currency!=='IDR')throw Error('Identitas pembayaran provider tidak cocok.');
}
function cashBankEvidence_(d,o){
 const ref=typeof d.bankRef==='string'?cashRef_(d.bankRef):'';
 if(d.checked!==true||!ref||ref.length>120||/[\x00-\x1f\x7f]/.test(ref)||!Number.isSafeInteger(d.bankAmount)||d.bankAmount!==o.amount||d.bankAmount<=0)throw Error('Referensi dan nominal mutasi rekening wajib sesuai.');
 return ref;
}
function cashReconcile(token,action,d){
 return auditLock_(()=>{
 const u=icActor_(token);if(u.Role!=='Admin Utama')throw Error('Akses rekonsiliasi ditolak.');cashRequire_(u,'SETTINGS');d=d||{};
 if(action==='install'){if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='cashSyncTick_'))ScriptApp.newTrigger('cashSyncTick_').timeBased().everyMinutes(5).create();return true;}
 const orders=cashRows_('PAYMENT_ORDERS'),payments=cashRows_('PAYMENTS');
 if(action==='list')return {rows:orders.slice(-100).reverse().map(o=>({ref:o.id,amount:o.amount,baseAmount:o.baseAmount==null?o.amount:o.baseAmount,uniqueCode:Number(o.uniqueCode||0),status:o.status,booked:payments.some(p=>p.id===o.id),billBooked:payments.some(p=>p.billId===o.billId),syncedAt:o.syncedAt||0}))};
 if(!['sync','confirm'].includes(action))throw Error('Aksi tidak valid.');
 const matches=orders.filter(x=>x.id===d.ref);if(matches.length!==1)throw Error('Pesanan tidak ditemukan atau duplikat.');
 if(action==='sync'){cashSyncOrderLocked_(d.ref);return true;}
 const o=matches[0],bankRef=cashBankEvidence_(d,o);
 if(payments.some(p=>p.billId===o.billId||p.id===o.id||cashRef_(p.bankRef)===bankRef)||cashRows_('INCOME').some(x=>cashRef_(x.ref)===bankRef))throw Error('Pembayaran atau referensi bank sudah tercatat.');
 const bills=cashRows_('BILLS').filter(b=>(b.recipients||[]).some(r=>r.id===o.billId));
 if(bills.length!==1||bills[0].recipients.filter(r=>r.id===o.billId).length!==1||!bills[0].recipients.some(r=>r.id===o.billId&&r.user===o.user)||bills[0].amount!==(o.baseAmount==null?o.amount:o.baseAmount)||o.amount!==(o.baseAmount==null?o.amount:o.baseAmount)+Number(o.uniqueCode||0))throw Error('Tagihan tidak cocok.');
 const fresh=cashSyncOrderLocked_(o.id);if(fresh.status!=='paid')throw Error('Provider belum mengonfirmasi pembayaran.');
 cashAdd_('PAYMENTS',{id:o.id,billId:o.billId,user:o.user,team:bills[0].team,amount:o.amount,baseAmount:o.baseAmount==null?o.amount:o.baseAmount,uniqueCode:Number(o.uniqueCode||0),bankRef,bankAmount:d.bankAmount,providerCheckedAt:fresh.syncedAt,verifiedBy:u.ID,at:new Date().toISOString()});SpreadsheetApp.flush();return true;
 });
}

// v23.20.5: canonical cash receipts and approved expenses; no bank transfer execution.
// v23.20.9.8.4: allocate expense references inside the existing script lock.
function cashExpenseNumber_(rows,now){
 const prefix='EXP-'+Utilities.formatDate(now,'Asia/Jakarta','yyyyMM')+'-';
 let max=0;for(const x of rows){const ref=String(x.ref||'').trim().toUpperCase();if(!ref.startsWith(prefix))continue;const tail=ref.slice(prefix.length);if(!/^\d+$/.test(tail))continue;const n=Number(tail);if(!Number.isSafeInteger(n))throw Error('Nomor pengeluaran tidak valid');max=Math.max(max,n);}
 if(max>=99999)throw Error('Nomor pengeluaran bulanan habis');return prefix+String(max+1).padStart(5,'0');
}
function cashIncomeNumber_(rows,payments,now){
 const prefix='INC-'+Utilities.formatDate(now,'Asia/Jakarta','yyyyMM')+'-';
 let max=0;for(const x of rows.concat(payments.map(p=>({ref:p.bankRef})))){const ref=String(x.ref||'').trim().toUpperCase();if(!ref.startsWith(prefix))continue;const tail=ref.slice(prefix.length);if(!/^\d+$/.test(tail))continue;const n=Number(tail);if(!Number.isSafeInteger(n))throw Error('Nomor pemasukan tidak valid');max=Math.max(max,n);}
 if(max>=99999)throw Error('Nomor pemasukan bulanan habis');return prefix+String(max+1).padStart(5,'0');
}
function cashDelegations_(){return cashRows_('SETTINGS').filter(x=>x.kind==='APPROVAL_DELEGATION');}
function cashApprovalPrincipal_(x){return x.approvalLevels&&x.approvalLevels[x.approvalStep||0];}
function cashDelegate_(x,now){const principal=cashApprovalPrincipal_(x);if(!principal)return null;const rows=cashDelegations_();return rows.filter(r=>r.from===principal&&r.team===x.team&&r.start<=now&&now<r.end&&!rows.some(v=>v.revoke===r.id)).reverse()[0]||null;}
function cashEscalationRules_(){return cashRows_('SETTINGS').filter(r=>r.kind==='APPROVAL_ESCALATION');}
function cashEscalation_(x,now){if(!x.approvalLevels||x.status!=='PENDING')return null;const principal=cashApprovalPrincipal_(x),r=cashEscalationRules_().reverse().find(r=>r.team===x.team&&r.from===principal);if(!r||!r.hours)return null;const elapsed=Date.parse(now)-Math.max(Date.parse(x.updatedAt||x.at),Date.parse(r.at));if(!Number.isFinite(elapsed)||elapsed<r.hours*3600000||r.to===x.actor||x.approvalLevels.includes(r.to)||(x.approvalHistory||[]).some(h=>h.actor===r.to))return null;return posmUsers_().some(u=>u.ID===r.to&&icActive_(u)&&cashHas_(u,'APPROVAL'))?r:null;}
function cashApprovalEligible_(u,x){if(!cashTeamAllowed_(u,x.team)||x.status!=='PENDING'||x.actor===u.ID||!icActive_(u)||!cashHas_(u,'APPROVAL'))return false;if(!x.approvalLevels)return true;const now=new Date().toISOString(),d=cashDelegate_(x,now);if(d)return d.to===u.ID&&!x.approvalLevels.includes(u.ID)&&!(x.approvalHistory||[]).some(h=>h.actor===u.ID);const e=cashEscalation_(x,now);return e?e.to===u.ID:cashApprovalPrincipal_(x)===u.ID&&!(x.approvalHistory||[]).some(h=>h.actor===u.ID);}
function cashEscalationAdmin(token,action,d){return auditLock_(()=>{const u=icActor_(token);cashRequire_(u,'SETTINGS');if(u.Role!=='Admin Utama')throw Error('Khusus Admin Utama');const users=posmUsers_().filter(x=>icActive_(x)&&cashHas_(x,'APPROVAL')),teams=cashRows_('TEAMS').filter(t=>t.active!==false),rows=cashEscalationRules_();if(action==='list')return {users:users.map(x=>({id:x.ID,name:x.Name})),teams,rows:rows.filter((r,i)=>!rows.slice(i+1).some(v=>v.team===r.team&&v.from===r.from)).reverse()};if(action!=='save')throw Error('Aksi tidak valid');d=d||{};const hours=Number(d.hours);if(!Number.isInteger(hours)||hours<0||hours>168||!teams.some(t=>t.id===d.team)||!users.some(x=>x.ID===d.from)||hours&&(!users.some(x=>x.ID===d.to)||d.from===d.to))throw Error('Aturan eskalasi tidak valid');cashAdd_('SETTINGS',{id:Utilities.getUuid(),kind:'APPROVAL_ESCALATION',team:d.team,from:d.from,to:hours?d.to:'',hours,actor:u.ID,at:new Date().toISOString()});SpreadsheetApp.flush();return true;});}
function cashDelegationAdmin(token,action,d){return auditLock_(()=>{const u=icActor_(token);cashRequire_(u,'SETTINGS');if(u.Role!=='Admin Utama')throw Error('Khusus Admin Utama');d=d||{};const rows=cashDelegations_(),users=posmUsers_().filter(x=>icActive_(x)&&cashHas_(x,'APPROVAL')),teams=cashRows_('TEAMS');const p=PropertiesService.getScriptProperties();if(action==='list')return {users:users.map(x=>({id:x.ID,name:x.Name})),teams:teams.filter(t=>t.active!==false),rows:rows.filter(x=>!x.revoke).slice(-50).reverse().map(x=>({...x,revoked:rows.some(r=>r.revoke===x.id)})),hours:Number(p.getProperty('POSM_APPROVAL_REMINDER_HOURS')||0)};if(action==='reminder'){const h=Number(d.hours);if(!Number.isInteger(h)||h<0||h>168)throw Error('Interval 0-168 jam');p.setProperty('POSM_APPROVAL_REMINDER_HOURS',String(h));return true;}if(action==='revoke'){if(!rows.some(x=>x.id===d.id&&!x.revoke)||rows.some(x=>x.revoke===d.id))throw Error('Delegasi tidak valid');cashAdd_('SETTINGS',{id:Utilities.getUuid(),kind:'APPROVAL_DELEGATION',revoke:d.id,actor:u.ID,at:new Date().toISOString()});return true;}if(action!=='save')throw Error('Aksi tidak valid');const start=new Date(d.start),end=new Date(d.end),reason=String(d.reason||'').trim();if(!Number.isFinite(+start)||!Number.isFinite(+end)||end<=start||end<=new Date()||end-start>31*86400000||!reason||reason.length>300||d.from===d.to||!users.some(x=>x.ID===d.from)||!users.some(x=>x.ID===d.to)||!teams.some(t=>t.id===d.team&&t.active!==false))throw Error('Delegasi tidak valid');const a=start.toISOString(),b=end.toISOString();if(rows.some(x=>x.from===d.from&&x.team===d.team&&x.start<b&&a<x.end&&!rows.some(v=>v.revoke===x.id)))throw Error('Jadwal delegasi bertabrakan');cashAdd_('SETTINGS',{id:Utilities.getUuid(),kind:'APPROVAL_DELEGATION',from:d.from,to:d.to,team:d.team,start:a,end:b,reason,actor:u.ID,at:new Date().toISOString()});return true;});}
function cashApprovalConfig(token,action,d){return auditLock_(()=>{const u=icActor_(token);cashRequire_(u,'SETTINGS');if(u.Role!=='Admin Utama')throw Error('Khusus Admin Utama');const users=posmUsers_().filter(x=>icActive_(x)&&cashHas_(x,'APPROVAL'));const rules=cashRows_('SETTINGS').filter(x=>x.kind==='APPROVAL_RULE');if(action==='list')return {users:users.map(x=>({id:x.ID,name:x.Name})),rules};if(action!=='save')throw Error('Aksi tidak valid');const team=String(d.team||''),min=Number(d.min),levels=d.levels;if(team&&!cashRows_('TEAMS').some(t=>t.id===team&&t.active!==false))throw Error('Tim tidak valid');if(!Number.isSafeInteger(min)||min<0||min>100000000||!Array.isArray(levels)||levels.length<1||levels.length>5||new Set(levels).size!==levels.length||levels.some(id=>!users.some(x=>x.ID===id)))throw Error('Aturan tidak valid');cashAdd_('SETTINGS',{id:Utilities.getUuid(),kind:'APPROVAL_RULE',approvalTeam:team,min,levels,actor:u.ID,at:new Date().toISOString()});return true;});}
function cashApprovalPlan_(team,amount,actor){const rules=cashRows_('SETTINGS').filter(x=>x.kind==='APPROVAL_RULE'&&(!x.approvalTeam||x.approvalTeam===team)&&x.min<=amount);rules.reverse().sort((a,b)=>Number(!!b.approvalTeam)-Number(!!a.approvalTeam)||b.min-a.min);const rule=rules[0];if(!rule){if(cashRows_('SETTINGS').some(x=>x.kind==='APPROVAL_RULE'))throw Error('Aturan approval belum tersedia untuk tim dan nominal ini');return null;}if(rule.levels.includes(actor)||rule.levels.some(id=>!posmUsers_().some(u=>u.ID===id&&icActive_(u)&&cashHas_(u,'APPROVAL')&&cashTeamAllowed_(u,team))))throw Error('Petugas approval tidak valid atau merupakan pengaju');return rule.levels.slice();}
function cashFinance(token,action,d){return auditLock_(()=>{
 const u=icActor_(token);d=d||{};const perms={income:'INCOME',expense:'EXPENSES',approval:'APPROVAL'};const p=perms[d.page];if(!p)throw Error('Halaman tidak valid');cashRequire_(u,p,!['list','timeline','receipt'].includes(action));
 const allTeams=cashRows_('TEAMS'),scope=cashScope_(u,allTeams),teams=allTeams.filter(t=>scope.has(t.id)),income=cashRows_('INCOME'),expenses=cashRows_('EXPENSES'),payments=cashRows_('PAYMENTS');
 const categories=p==='INCOME'?cashIncomeCategories_(cashRows_('SETTINGS'),teams):[];
 if(['categoryAdd','categoryEdit','categoryDelete'].includes(action)){
 if(p!=='INCOME'||!teams.some(t=>t.id===d.team&&t.active!==false))throw Error('Akses kategori ditolak');
 const old=action==='categoryAdd'?'':cashBillName_(d.oldName),name=action==='categoryDelete'?'':cashBillName_(d.name),same=(a,b)=>a.toLowerCase()===b.toLowerCase();
 const list=categories.filter(x=>x.team===d.team);
 if(old&&!list.some(x=>same(x.name,old)))throw Error('Kategori tidak ditemukan');
 if(name&&list.some(x=>same(x.name,name)&&(!old||!same(x.name,old))))throw Error('Kategori sudah ada');
 cashAdd_('SETTINGS',{id:Utilities.getUuid(),kind:'INCOME_CATEGORY_EVENT',team:d.team,old,name,actor:u.ID,at:new Date().toISOString()});
 return {name,categories:cashIncomeCategories_(cashRows_('SETTINGS'),teams)};
 }
 const balance=t=>payments.filter(x=>x.team===t).reduce((s,x)=>s+x.amount,0)+income.filter(x=>x.team===t&&x.status==='RECORDED').reduce((s,x)=>s+x.amount,0)-expenses.filter(x=>x.team===t&&x.status==='APPROVED').reduce((s,x)=>s+x.amount,0);
 const pending=t=>expenses.filter(x=>x.team===t&&x.status==='PENDING').reduce((s,x)=>s+x.amount,0);
 if(action==='timeline'&&p!=='INCOME'){
 const x=expenses.find(v=>v.id===d.id&&scope.has(v.team));if(!x)throw Error('Pengeluaran tidak ditemukan');
 if(x.actor!==u.ID&&u.Role!=='Admin Utama'&&!(p==='APPROVAL'&&(cashApprovalEligible_(u,x)||(x.approvalLevels||[]).includes(u.ID)||[...(x.approvalHistory||[]),...(x.archivedApprovalHistory||[])].some(h=>h.actor===u.ID))))throw Error('Tidak berwenang melihat timeline');
 const names=new Map(posmUsers_().map(v=>[v.ID,v.Name]));const name=id=>names.get(id)||id||'-';
 const changes=Array.isArray(x.changes)?x.changes:[],first=changes[0]?.before||x;
 const events=[{title:'Pengajuan dibuat',at:x.at,actor:name(x.actor),detail:'Rp '+first.amount+' | '+first.category+' | '+first.note}];
 changes.forEach(h=>events.push({title:h.action==='cancel'?'Pengajuan dibatalkan':'Pengajuan diubah',at:h.at,actor:name(h.actor),reason:h.reason,before:h.before,after:h.after}));
 const decisions=[...(x.archivedApprovalHistory||[]),...(x.approvalHistory||[])];decisions.forEach(h=>events.push({title:'Level '+h.level+' - '+(h.status==='APPROVED'?'Disetujui':'Ditolak'),at:h.at,actor:name(h.actor),principal:name(h.principal),route:h.route||'DIRECT',reason:h.reason,archived:!!h.archived}));
 if(['APPROVED','REJECTED'].includes(x.status))events.push({title:x.status==='APPROVED'?'Persetujuan selesai':'Pengajuan ditolak',at:x.decidedAt,actor:name(x.decidedBy),reason:x.reason});
 events.sort((a,b)=>String(a.at||'').localeCompare(String(b.at||'')));
 return {ref:x.ref,status:x.status,events,levels:(x.approvalLevels||[]).map(name),step:x.approvalStep||0,eligible:x.status==='PENDING'&&x.approvalLevels?name((cashDelegate_(x,new Date().toISOString())||cashEscalation_(x,new Date().toISOString())||{}).to||cashApprovalPrincipal_(x)):''};
 }
 if(action==='receipt'&&p!=='INCOME'){const x=expenses.find(x=>x.id===d.id&&scope.has(x.team));if(!x||!x.receipt)throw Error('Bukti tidak tersedia');return storageEvidenceRead_(x.receipt,'07_KAS_BUKTI');}
 if(action==='list')return {categories,teams:teams.map(t=>({id:t.id,name:t.name,balance:balance(t.id),pending:pending(t.id),available:balance(t.id)-pending(t.id),active:t.active!==false})),rows:(p==='INCOME'?income:expenses).filter(x=>scope.has(x.team)).slice(-200).reverse().map(x=>{const {receipt,...row}=x;return {...row,hasReceipt:!!receipt,canApprove:p==='APPROVAL'&&cashApprovalEligible_(u,x),canEdit:p==='EXPENSES'&&x.actor===u.ID&&x.status==='PENDING'};})};
 if(action==='create'&&p!=='APPROVAL'){
 const team=String(d.team||''),amount=Number(d.amount),note=String(d.note||'').trim(),category=String(d.category||''),ref=p==='EXPENSES'?cashExpenseNumber_(expenses,new Date()):cashIncomeNumber_(income,payments,new Date()),id=String(d.id||'');
 if(!teams.some(t=>t.id===team&&t.active!==false)||!Number.isSafeInteger(amount)||amount<1||amount>100000000||!note||note.length>500||!ref||ref.length>120||!/^[-a-zA-Z0-9]{20,80}$/.test(id)||!(p==='INCOME'?categories.some(x=>x.team===team&&x.name===category):['LAINNYA','DONASI','KEGIATAN','OPERASIONAL','PERLENGKAPAN'].includes(category)))throw Error('Data transaksi tidak valid');
 const table=p==='INCOME'?'INCOME':'EXPENSES',rows=p==='INCOME'?income:expenses;
 if(rows.some(x=>x.id===id))throw Error('Permintaan sudah tercatat; muat ulang');
 if(rows.some(x=>cashRef_(x.ref)===cashRef_(ref))||p==='INCOME'&&payments.some(x=>String(x.bankRef||'').trim().toUpperCase()===ref))throw Error('Referensi sudah tercatat');
 if(p==='EXPENSES'&&amount>balance(team)-pending(team))throw Error('Dana tersedia setelah pengajuan tertunda tidak mencukupi.');
 const approvalLevels=p==='EXPENSES'?cashApprovalPlan_(team,amount,u.ID):null;
 let receipt=null;
 if(p==='EXPENSES'&&d.receipt){const m=/^data:image\/(jpeg|png);base64,([A-Za-z0-9+/]+=*)$/.exec(String(d.receipt));if(!m||m[2].length>4200000)throw Error('Bukti tidak valid atau terlalu besar');const bytes=Utilities.base64Decode(m[2]),b=bytes.map(x=>x&255);if(bytes.length>3145728||!(m[1]==='jpeg'?b.slice(0,3).join(',')==='255,216,255':b.slice(0,8).join(',')==='137,80,78,71,13,10,26,10'))throw Error('Format bukti tidak valid');const mime='image/'+m[1],hash=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,bytes));const f=storageFolder_('07_KAS_BUKTI').createFile(Utilities.newBlob(bytes,mime,id+(m[1]==='jpeg'?'.jpg':'.png')));receipt={fileId:f.getId(),mime,hash};}
 cashAdd_(table,{id,team,amount,note,category,ref,actor:u.ID,at:new Date().toISOString(),status:p==='INCOME'?'RECORDED':'PENDING',...(receipt?{receipt}:{}),...(approvalLevels?{approvalLevels,approvalStep:0,approvalHistory:[]}:{})});SpreadsheetApp.flush();return {ref,id};
 }
 if(['edit','cancel'].includes(action)&&p==='EXPENSES'){
 const sh=cashSheet_('EXPENSES'),rows=sh.getDataRange().getValues(),i=rows.findIndex((r,j)=>j>0&&r[0]===d.id);if(i<1)throw Error('Pengeluaran tidak ditemukan');const x=JSON.parse(rows[i][1]);
 if(!scope.has(x.team)||x.actor!==u.ID||x.status!=='PENDING')throw Error('Hanya pengaju dapat mengubah pengajuan tertunda');
 if(String(d.version||'')!==String(x.updatedAt||x.at))throw Error('Data berubah; muat ulang halaman');
 const reason=String(d.reason||'').trim();if(!reason||reason.length>500)throw Error('Alasan perubahan wajib, maksimal 500 karakter');
 const before={amount:x.amount,category:x.category,note:x.note,status:x.status};
 if(action==='edit'){x.archivedApprovalHistory=(x.archivedApprovalHistory||[]).concat((x.approvalHistory||[]).map(h=>({...h,archived:true})));}
 if(action==='edit'){const amount=Number(d.amount),category=String(d.category||''),note=String(d.note||'').trim();if(!teams.some(t=>t.id===x.team&&t.active!==false)||!Number.isSafeInteger(amount)||amount<1||amount>100000000||!note||note.length>500||!['LAINNYA','DONASI','KEGIATAN','OPERASIONAL','PERLENGKAPAN'].includes(category))throw Error('Data perubahan tidak valid');if(amount>balance(x.team)-pending(x.team)+x.amount)throw Error('Dana tersedia tidak mencukupi');x.amount=amount;x.category=category;x.note=note;const plan=cashApprovalPlan_(x.team,amount,u.ID);if(plan)x.approvalLevels=plan;else delete x.approvalLevels;x.approvalStep=0;x.approvalHistory=[];}else{x.status='CANCELLED';x.reason=reason;}
 x.updatedAt=new Date().toISOString();x.updatedBy=u.ID;const history=Array.isArray(x.changes)?x.changes:[];history.push({action,actor:u.ID,at:x.updatedAt,reason,before,after:{amount:x.amount,category:x.category,note:x.note,status:x.status}});x.changes=history;const raw=JSON.stringify(x);if(raw.length>45000)throw Error('Batas riwayat tercapai; hubungi administrator');sh.getRange(i+1,2).setValue(raw);SpreadsheetApp.flush();return {ref:x.ref,id:x.id};
 }
 if(action==='decide'&&p==='APPROVAL'){
 const sh=cashSheet_('EXPENSES'),rows=sh.getDataRange().getValues(),i=rows.findIndex((r,j)=>j>0&&r[0]===d.id);if(i<1)throw Error('Pengeluaran tidak ditemukan');const x=JSON.parse(rows[i][1]);
 if(!scope.has(x.team)||!cashApprovalEligible_(u,x)||String(d.version||'')!==String(x.updatedAt||x.at))throw Error('Sudah diproses atau tidak boleh menyetujui pengajuan sendiri');
 if(!['APPROVED','REJECTED'].includes(d.status))throw Error('Keputusan tidak valid');const reason=String(d.reason||'').trim();if(!reason||reason.length>500)throw Error('Catatan keputusan wajib');
 if(!Number.isSafeInteger(x.amount)||x.amount<=0)throw Error('Nominal pengeluaran tidak valid');
 if(d.status==='APPROVED'&&balance(x.team)<x.amount)throw Error('Saldo kas tidak mencukupi');
 if(x.approvalLevels){x.approvalHistory=x.approvalHistory||[];x.approvalHistory.push({level:(x.approvalStep||0)+1,actor:u.ID,principal:cashApprovalPrincipal_(x),route:cashDelegate_(x,new Date().toISOString())?'DELEGATION':cashEscalation_(x,new Date().toISOString())?'ESCALATION':'DIRECT',status:d.status,reason,at:new Date().toISOString()});x.updatedAt=new Date().toISOString();if(d.status==='APPROVED'&&(x.approvalStep||0)+1<x.approvalLevels.length){x.approvalStep=(x.approvalStep||0)+1;sh.getRange(i+1,2).setValue(JSON.stringify(x));SpreadsheetApp.flush();return true;}}
 x.status=d.status;x.decidedBy=u.ID;x.decidedAt=new Date().toISOString();x.reason=reason;sh.getRange(i+1,2).setValue(JSON.stringify(x));SpreadsheetApp.flush();return true;
 }throw Error('Aksi tidak valid');
});}

// v23.20.6: read-only ledger derived from canonical financial records.
function cashLedger(token,d){return auditLock_(()=>{
 const u=icActor_(token);d=d||{};if(!['LEDGER','REPORT'].includes(d.page))throw Error('Halaman tidak valid');cashRequire_(u,d.page,false);
 const allTeams=cashRows_('TEAMS'),scope=cashScope_(u,allTeams),teams=allTeams.filter(t=>scope.has(t.id)).map(t=>({id:t.id,name:t.name}));const team=String(d.team||''),from=String(d.from||''),to=String(d.to||'');
 const valid=s=>!s||(/^\d{4}-\d{2}-\d{2}$/.test(s)&&Number.isFinite(Date.parse(s))&&new Date(s).toISOString().slice(0,10)===s);
 if(!valid(from)||!valid(to)||(from&&to&&from>to)||team&&!teams.some(t=>t.id===team))throw Error('Filter tidak valid');
 const rows=[];const add=(x,kind,at,ref,note,sign)=>{if(!scope.has(x.team)||team&&x.team!==team)return;if(!Number.isSafeInteger(x.amount)||x.amount<=0||!Number.isFinite(Date.parse(at)))throw Error('Data transaksi tidak valid: '+x.id);rows.push({id:kind+':'+x.id,team:x.team,kind,at,date:Utilities.formatDate(new Date(at),'Asia/Jakarta','yyyy-MM-dd'),ref:String(ref||''),note:String(note||''),delta:sign*x.amount});};
 cashRows_('PAYMENTS').forEach(x=>add(x,'IURAN',x.at,x.bankRef,'Iuran terverifikasi',1));cashRows_('INCOME').filter(x=>x.status==='RECORDED').forEach(x=>add(x,'PEMASUKAN',x.at,x.ref,x.note,1));cashRows_('EXPENSES').filter(x=>x.status==='APPROVED').forEach(x=>add(x,'PENGELUARAN',x.decidedAt,x.ref,x.note,-1));
 rows.sort((a,b)=>a.at.localeCompare(b.at)||a.id.localeCompare(b.id));let opening=0,credit=0,debit=0;const out=[];const seen=new Set();for(const r of rows){if(seen.has(r.id))throw Error('ID transaksi ganda: '+r.id);seen.add(r.id);if(from&&r.date<from){opening+=r.delta;continue;}if(to&&r.date>to)continue;if(r.delta>0)credit+=r.delta;else debit-=r.delta;out.push({...r,balance:opening+credit-debit});}return {teams,opening,credit,debit,closing:opening+credit-debit,total:out.length,rows:out.slice(-1000)};
});}

// v23.20.7: opt-in cash notifications, separate from financial writes.
function cashWaAdmin(token,action,input){
 const u=icActor_(token);if(u.Role!=='Admin Utama')throw Error('Akses notifikasi kas ditolak.');cashRequire_(u,'WA');
 return auditLock_(()=>{const p=PropertiesService.getScriptProperties();
 if(action==='templatesSave'||action==='templatesReset'){const event=String(input&&input.event||'');const defs=cashWaDefaults_();if(!Object.prototype.hasOwnProperty.call(defs,event))throw Error('Jenis template tidak valid.');const key='POSM_CASH_WA_TEMPLATE_'+event;if(action==='templatesReset')p.deleteProperty(key);else{const text=String(input.text||'').trim();cashWaValidate_(text);p.setProperty(key,text);if(p.getProperty(key)!==text)throw Error('Verifikasi penyimpanan gagal.');}return cashWaTemplates_(p);}
 if(action==='templates')return cashWaTemplates_(p);
 if(action==='schedule')return cashWaSchedule_(p);
 if(action==='scheduleSave'){const cfg=cashWaScheduleValidate_(input);const raw=JSON.stringify(cfg);p.setProperty('POSM_CASH_WA_SCHEDULE',raw);if(p.getProperty('POSM_CASH_WA_SCHEDULE')!==raw)throw Error('Verifikasi jadwal gagal.');return cfg;}
 if(action==='enable'){if(!waReady_(p))throw Error('Konfigurasi WhatsApp Gateway belum lengkap.');if(p.getProperty('POSM_CASH_WA_ENABLED')!=='1'||!p.getProperty('POSM_CASH_WA_SINCE'))p.setProperty('POSM_CASH_WA_SINCE',new Date().toISOString());if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='cashWaTick_'))ScriptApp.newTrigger('cashWaTick_').timeBased().everyMinutes(5).create();p.setProperty('POSM_CASH_WA_ENABLED','1');}
 else if(action==='disable')p.setProperty('POSM_CASH_WA_ENABLED','0');else if(action!=='list')throw Error('Aksi tidak valid.');
 return {configured:waReady_(p),triggerCount:ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='cashWaTick_').length,lastRun:p.getProperty('POSM_CASH_WA_LAST_RUN')||'',enabled:p.getProperty('POSM_CASH_WA_ENABLED')==='1',since:p.getProperty('POSM_CASH_WA_SINCE')||'',rows:cashRows_('PAYMENT_LOGS').filter(x=>x.kind==='CASH_WA').slice(-100).reverse().map(x=>({event:x.event,at:x.at,status:x.status,user:x.user,id:x.id,http:x.http||null}))};});
}
function cashWaTick_(){
 const p=PropertiesService.getScriptProperties(),start=Date.now();
 if(p.getProperty('POSM_CASH_WA_ENABLED')!=='1')return;
 if(!waReady_(p))return;p.setProperty('POSM_CASH_WA_LAST_RUN',new Date().toISOString());
 const jobs=auditLock_(()=>{
 const since=p.getProperty('POSM_CASH_WA_SINCE');if(!since)return [];
 const today=Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM-dd'),users=posmUsers_().filter(icActive_),payments=cashRows_('PAYMENTS'),orders=cashRows_('PAYMENT_ORDERS'),paid=new Set(payments.map(x=>x.billId)),pending=new Set(orders.filter(x=>['paid','open','creating'].includes(x.status)).map(x=>x.billId)),seen=new Set(cashRows_('PAYMENT_LOGS').map(x=>x.id)),out=[];
 const templates=cashWaTemplates_(p),cfg=cashWaSchedule_(p);
 const add=(event,id,user,text,fields={},eventAt,suffix="")=>{if(!cashWaDue_(cfg,event,eventAt||new Date().toISOString(),new Date()))return;const key='WA:'+event+':'+id+':'+user+suffix;if(seen.has(key))return;const u=users.find(x=>x.ID===user);if(!u||!u.Phone)return;let phone;try{phone=wamifyNumber_(u.Phone);}catch(e){return;}seen.add(key);out.push({id:key,event,user,phone,text:cashWaRender_(templates[event].text,{detail:text,nama:u.Name||'',jenis:event, ...fields})});};
 const money=n=>'Rp '+Number(n).toLocaleString('id-ID');
 for(const b of cashRows_('BILLS'))for(const r of b.recipients||[]){if(paid.has(r.id)||pending.has(r.id))continue;const msg=b.title+' - '+money(b.amount)+'\nJatuh tempo: '+b.due;if(b.at>=since)add('TAGIHAN',r.id,r.user,'Tagihan baru: '+msg,{judul:b.title,nominal:money(b.amount),jatuh_tempo:b.due},b.at);const days=(Date.parse(b.due)-Date.parse(today))/86400000;for(const offset of [7,3,1,-1]){const target=new Date(Date.parse(b.due)-offset*86400000).toISOString().slice(0,10);if(target<Utilities.formatDate(new Date(since),'Asia/Jakarta','yyyy-MM-dd')||target>today)continue;if(offset>0&&days<0)continue;if(offset>0&&[7,3,1].some(n=>n<offset&&days<=n))continue;add(offset===-1?'TUNGGAKAN':'H-'+offset,r.id,r.user,'Pengingat: '+msg,{judul:b.title,nominal:money(b.amount),jatuh_tempo:b.due},target+'T00:00:00+07:00');}}
 for(const x of payments)if(x.at>=since)add('LUNAS',x.id,x.user,'Pembayaran '+money(x.amount)+' telah diverifikasi.',{nominal:money(x.amount)},x.at);
 for(const x of cashRows_('EXPENSES')){if(x.status==='PENDING'&&x.at>=since)for(const u of users)if(cashApprovalEligible_(u,x))add('PENGAJUAN',x.id,u.ID,'Pengajuan pengeluaran '+money(x.amount)+' menunggu persetujuan.',{nominal:money(x.amount)},x.at);if(x.status==='PENDING'){const h=Number(p.getProperty('POSM_APPROVAL_REMINDER_HOURS')||0),at=x.updatedAt||x.at,elapsed=Date.now()-Date.parse(at);if(h>0&&elapsed>=h*3600000)for(const u of users)if(cashApprovalEligible_(u,x))add('PENGAJUAN',x.id,u.ID,'Pengingat approval '+x.ref+' - '+money(x.amount),{nominal:money(x.amount)},at,':REM:'+String(x.approvalStep||0)+':'+at.replace(/:/g,'')+':'+Math.floor(elapsed/(h*3600000)));}if(['APPROVED','REJECTED'].includes(x.status)&&x.decidedAt>=since)add(x.status,x.id,x.actor,'Pengajuan pengeluaran '+money(x.amount)+(x.status==='APPROVED'?' disetujui.':' ditolak.'),{nominal:money(x.amount)},x.decidedAt);}
 return out.slice(0,5);});
 for(const j of jobs){if(Date.now()-start>20000||p.getProperty('POSM_CASH_WA_ENABLED')!=='1')break;
 const record={id:j.id,kind:'CASH_WA',event:j.event,user:j.user,at:new Date().toISOString(),status:'RESERVED'};
 const claimed=auditLock_(()=>{if(p.getProperty('POSM_CASH_WA_ENABLED')!=='1'||!cashWaWindow_(cashWaSchedule_(p),new Date())||!cashWaSchedule_(p).events[j.event].enabled||cashRows_('PAYMENT_LOGS').some(x=>x.id===j.id))return false;const user=posmUsers_().find(x=>x.ID===j.user&&icActive_(x));if(!user||!user.Phone||wamifyNumber_(user.Phone)!==j.phone)return false;const source=j.id.split(':')[2];if(['TAGIHAN','H-7','H-3','H-1','TUNGGAKAN'].includes(j.event)&&(cashRows_('PAYMENTS').some(x=>x.billId===source)||cashRows_('PAYMENT_ORDERS').some(x=>x.billId===source&&['paid','open','creating'].includes(x.status))))return false;if(j.event==='PENGAJUAN'&&(!cashHas_(user,'APPROVAL')||!cashRows_('EXPENSES').some(x=>x.id===source&&cashApprovalEligible_(user,x))))return false;cashAdd_('PAYMENT_LOGS',record);SpreadsheetApp.flush();return true;});if(!claimed)continue;
 const diagnostic={};try{record.status=sendWhatsAppMessage_(j.phone,j.text,'POST',diagnostic)===true?'ACCEPTED':'UNKNOWN';}catch(e){record.status='UNKNOWN';}record.http=diagnostic.http||null;
 auditLock_(()=>{const sh=cashSheet_('PAYMENT_LOGS'),rows=sh.getDataRange().getValues(),i=rows.findIndex((r,k)=>k>0&&r[0]===j.id);if(i>0)sh.getRange(i+1,2).setValue(JSON.stringify(record));SpreadsheetApp.flush();});
 }
}

// v23.20.8: read-only dashboard, global dashboard permission.
function cashDashboard(token,filter){return auditLock_(()=>{
 const u=icActor_(token);cashRequire_(u,'DASHBOARD',false);filter=filter||{};
 const allTeams=cashRows_('TEAMS'),scope=cashScope_(u,allTeams),teams=allTeams.filter(t=>scope.has(t.id)).map(t=>({id:t.id,name:t.name})),team=String(filter.team||''),month=String(filter.month||Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM'));
 if(team&&!teams.some(t=>t.id===team)||!/^\d{4}-(0[1-9]|1[0-2])$/.test(month))throw Error('Filter tidak valid');
 const select=x=>scope.has(x.team)&&(!team||x.team===team),date=x=>Utilities.formatDate(new Date(x),'Asia/Jakarta','yyyy-MM-dd'),today=date(new Date()),sum=a=>a.reduce((s,x)=>s+Number(x.amount),0);
 const payments=cashRows_('PAYMENTS').filter(select),income=cashRows_('INCOME').filter(select),expenses=cashRows_('EXPENSES').filter(select),bills=cashRows_('BILLS').filter(select),orders=cashRows_('PAYMENT_ORDERS');
 const paid=new Set(payments.map(p=>p.billId)),ids=new Set(),rows=[];bills.forEach(b=>(b.recipients||[]).forEach(r=>{ids.add(r.id);if(String(b.due).slice(0,7)===month)rows.push({id:r.id,amount:b.amount,due:b.due,paid:paid.has(r.id)});}));
 const credits=payments.concat(income),debits=expenses.filter(x=>x.status==='APPROVED'),inMonth=(x,k)=>date(x[k]).slice(0,7)===month;
 const incoming=sum(credits.filter(x=>inMonth(x,'at'))),outgoing=sum(debits.filter(x=>inMonth(x,'decidedAt'))),pending=expenses.filter(x=>x.status==='PENDING'),unpaid=rows.filter(x=>!x.paid),late=unpaid.filter(x=>x.due<today);
 const trend=[];for(let i=5;i>=0;i--){const d=new Date(Date.UTC(Number(month.slice(0,4)),Number(month.slice(5))-1-i,1)),m=d.toISOString().slice(0,7);trend.push({month:m,income:sum(credits.filter(x=>date(x.at).slice(0,7)===m)),expense:sum(debits.filter(x=>date(x.decidedAt).slice(0,7)===m))});}
 const status={};orders.filter(o=>ids.has(o.billId)).forEach(o=>{const k=String(o.status);status[k]=(status[k]||0)+1;});
 return {teams,team,month,at:new Date().toISOString(),balance:sum(credits)-sum(debits),incoming,outgoing,total:rows.length,paid:rows.length-unpaid.length,unpaid:sum(unpaid),late:sum(late),lateCount:late.length,pending:pending.length,pendingAmount:sum(pending),trend,status};
});}

// v23.20.9: signed gateway hints, never financial confirmation.
function cashGatewayJson_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
function cashWebhookPost_(e){
 try{
 const raw=e&&e.postData&&e.postData.contents;if(!raw||raw.length>8192)return cashGatewayJson_({ok:false});
 const x=JSON.parse(raw);if(x&&x.event==='order.paid')return cashNotivGoWebhook_(x);
 const secret=PropertiesService.getScriptProperties().getProperty('POSM_GATEWAY_SECRET');
 if(!secret||secret.length<32||typeof x.payload!=='string'||!Number.isSafeInteger(x.ts)||Math.abs(Date.now()/1000-x.ts)>300||typeof x.sig!=='string')return cashGatewayJson_({ok:false});
 const want=Utilities.computeHmacSha256Signature(x.ts+'.'+x.payload,secret).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');
 if(x.sig.length!==want.length)return cashGatewayJson_({ok:false});let diff=0;for(let i=0;i<want.length;i++)diff|=want.charCodeAt(i)^x.sig.charCodeAt(i);if(diff)return cashGatewayJson_({ok:false});
 const v=JSON.parse(x.payload);if(!/^[A-Za-z0-9_-]{1,128}$/.test(v.id)||!['webhook.test','notification.forwarded'].includes(v.event))return cashGatewayJson_({ok:false});
 if(v.event!=='webhook.test'&&(!Number.isSafeInteger(v.amount)||v.amount<=0))return cashGatewayJson_({ok:false});
 return auditLock_(()=>{const id='WH_'+v.id;if(cashRows_('PAYMENT_LOGS').some(r=>r.id===id))return cashGatewayJson_({ok:true,duplicate:true});cashAdd_('PAYMENT_LOGS',{id,type:'WEBHOOK_HINT',amount:v.amount||0,event:v.event,at:new Date().toISOString()});SpreadsheetApp.flush();return cashGatewayJson_({ok:true});});
 }catch(err){return cashGatewayJson_({ok:false});}
}
// Run once from the Apps Script editor as the deployment owner.
function installCashGatewayTrigger_(){if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='cashGatewayTick_'))ScriptApp.newTrigger('cashGatewayTick_').timeBased().everyMinutes(1).create();}
function cashGatewayTick_(){
 const p=PropertiesService.getScriptProperties(),start=Date.now();
 const work=auditLock_(()=>{const hints=cashRows_('PAYMENT_LOGS').filter(r=>r.type==='WEBHOOK_HINT'&&r.event==='notification.forwarded'&&Date.now()-Date.parse(r.at)<600000);const amounts=new Set(hints.map(r=>r.amount));return cashRows_('PAYMENT_ORDERS').filter(o=>['creating','open'].includes(o.status)&&amounts.has(o.amount)).sort((a,b)=>a.id.localeCompare(b.id));});
 const cursor=p.getProperty('POSM_GATEWAY_CURSOR')||'';for(const o of work.filter(o=>o.id>cursor).concat(work.filter(o=>o.id<=cursor)).slice(0,5)){if(Date.now()-start>20000)break;try{cashSyncOrder_(o.id);}catch(err){console.warn('Gateway sync failed');}p.setProperty('POSM_GATEWAY_CURSOR',o.id);}
}

// Cash notification templates, independent from other notification modules.
function cashWaDefaults_(){const out={};for(const e of ['TAGIHAN','H-7','H-3','H-1','TUNGGAKAN','LUNAS','PENGAJUAN','APPROVED','REJECTED'])out[e]='*UANG KAS TIM*\n{{detail}}\nSilakan buka aplikasi POSM & Inventaris.';return out;}
function cashWaValidate_(text){if(!text||text.length>800||Utilities.newBlob(text).getBytes().length>3200)throw Error('Template wajib diisi, maksimal 800 karakter.');const rest=text.replace(/\{\{(detail|nama|jenis|judul|nominal|jatuh_tempo)\}\}/g,'');if(/[{}]/.test(rest))throw Error('Variabel template tidak dikenal.');}
function cashWaTemplates_(p){const out={};const defs=cashWaDefaults_();for(const e of Object.keys(defs)){const saved=p.getProperty('POSM_CASH_WA_TEMPLATE_'+e);let text=saved||defs[e];try{cashWaValidate_(text);}catch(err){text=defs[e];}out[e]={text,defaultText:defs[e]};}return out;}
function cashWaRender_(text,fields){return text.replace(/\{\{(detail|nama|jenis|judul|nominal|jatuh_tempo)\}\}/g,(_,k)=>String(fields[k]??''));}

// v23.20.9.5: persisted notification schedule; deferred jobs derived from source records.
function cashWaScheduleValidate_(c){const time=v=>typeof v==='string'&&/^([01]\d|2[0-3]):[0-5]\d$/.test(v);if(!c||!time(c.start)||!time(c.end)||c.start>=c.end||!Array.isArray(c.days)||!c.days.length||c.days.some(d=>!Number.isInteger(d)||d<1||d>7))throw Error('Jam atau hari operasional tidak valid.');const events={};for(const k of Object.keys(cashWaDefaults_())){const e=c.events&&c.events[k];if(!e||typeof e.enabled!=='boolean'||!['instant','scheduled'].includes(e.mode)||!time(e.time)||e.mode==='scheduled'&&(e.time<c.start||e.time>=c.end))throw Error('Jadwal tidak valid: '+k);events[k]={enabled:e.enabled,mode:e.mode,time:e.time};}return {start:c.start,end:c.end,days:[...new Set(c.days)],events};}
function cashWaSchedule_(p){const raw=p.getProperty('POSM_CASH_WA_SCHEDULE');if(raw)return cashWaScheduleValidate_(JSON.parse(raw));const events={};for(const k of Object.keys(cashWaDefaults_()))events[k]={enabled:true,mode:'instant',time:'08:00'};return {start:'00:00',end:'23:59',days:[1,2,3,4,5,6,7],events};}
function cashWaWindow_(c,now){const date=Utilities.formatDate(now,'Asia/Jakarta','yyyy-MM-dd'),time=Utilities.formatDate(now,'Asia/Jakarta','HH:mm'),day=new Date(date+'T00:00:00Z').getUTCDay()||7;return c.days.includes(day)&&time>=c.start&&time<c.end;}
function cashWaDue_(c,event,at,now){const e=c.events[event];if(!e||!e.enabled||!cashWaWindow_(c,now))return false;const d=new Date(at);if(!Number.isFinite(d.getTime())||d>now)return false;if(e.mode==='instant')return true;const day=Utilities.formatDate(now,'Asia/Jakarta','yyyy-MM-dd');const target=new Date(day+'T'+e.time+':00+07:00');return now>=target;}

// Automatic billing: one schedule per team; canonical period keys.
function cashAutoDate_(day,n){return new Date(Date.parse(day+'T00:00:00Z')+n*86400000).toISOString().slice(0,10);}
function cashAutoKey_(r,day){const d=new Date(day+'T00:00:00Z'),y=day.slice(0,4),m=day.slice(0,7),last=new Date(Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+1,0)).getUTCDate();if(r.frequency==='HARIAN')return 'AUTO-D-'+day;if(r.frequency==='MINGGUAN'&&d.getUTCDay()===r.weekday)return 'AUTO-W-'+day;if(r.frequency==='BULANAN'&&d.getUTCDate()===Math.min(r.day,last))return 'AUTO-M-'+m;if(r.frequency==='TAHUNAN'&&d.getUTCMonth()+1===r.month&&d.getUTCDate()===Math.min(r.day,last))return 'AUTO-Y-'+y;return '';}
function cashAutoRules_(){const map=new Map();cashRows_('PERIODS').filter(x=>x.type==='AUTO_BILL').forEach(x=>map.set(x.team,x));return [...map.values()];}
function cashAutoRun_(only){const today=Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM-dd'),teams=cashRows_('TEAMS'),members=cashRows_('MEMBERS'),users=posmUsers_().filter(icActive_),bills=cashRows_('BILLS'),out=[];for(const r of cashAutoRules_()){if(only&&r.team!==only||!r.enabled||!teams.some(t=>t.id===r.team&&t.active!==false))continue;const period=cashAutoKey_(r,today);if(!period)continue;let count=0;const groups=new Map(),seen=new Set(bills.filter(b=>b.team===r.team&&b.period===period).flatMap(b=>(b.recipients||[]).map(x=>x.user)));for(const m of members){if(m.team!==r.team||m.active===false||seen.has(m.user))continue;const u=users.find(x=>x.ID===m.user);if(!u)continue;seen.add(m.user);const amount=Object.prototype.hasOwnProperty.call(r.overrides,m.user)?r.overrides[m.user]:r.amount;if(!amount)continue;if(!groups.has(amount))groups.set(amount,[]);groups.get(amount).push({id:Utilities.getUuid(),user:m.user,name:String(u.Name||'').slice(0,150)});}for(const [amount,recipients] of groups){for(let i=0;i<recipients.length;i+=100){const batch=recipients.slice(i,i+100),b={id:Utilities.getUuid(),team:r.team,title:r.title,period,due:cashAutoDate_(today,r.dueDays),amount,recipients:batch,createdBy:r.actor,at:new Date().toISOString(),automatic:true};if(JSON.stringify(b).length>45000)throw Error('Batch terlalu besar');cashAdd_('BILLS',b);SpreadsheetApp.flush();count+=batch.length;}}out.push({team:r.team,period,count});}return out;}
function cashAutoTick_(){return auditLock_(()=>{try{const result=cashAutoRun_('');PropertiesService.getScriptProperties().setProperty('POSM_CASH_AUTO_LAST',JSON.stringify({at:new Date().toISOString(),ok:true,result}));}catch(e){PropertiesService.getScriptProperties().setProperty('POSM_CASH_AUTO_LAST',JSON.stringify({at:new Date().toISOString(),ok:false}));throw e;}});}
function cashAutoAdmin(token,action,d){return auditLock_(()=>{const u=icActor_(token);cashRequire_(u,'SETTINGS');if(u.Role!=='Admin Utama')throw Error('Akses ditolak');d=d||{};const p=PropertiesService.getScriptProperties();if(action==='list')return {rules:cashAutoRules_(),last:JSON.parse(p.getProperty('POSM_CASH_AUTO_LAST')||'null'),trigger:ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='cashAutoTick_')};if(action==='install'){if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='cashAutoTick_'))ScriptApp.newTrigger('cashAutoTick_').timeBased().everyHours(1).create();return true;}if(action==='run'){if(!d.team)throw Error('Pilih tim');return cashAutoRun_(String(d.team));}if(action!=='save')throw Error('Aksi tidak valid');const team=String(d.team||''),title=String(d.title||'').trim(),frequency=String(d.frequency),amount=Number(d.amount),dueDays=Number(d.dueDays),weekday=Number(d.weekday),day=Number(d.day),month=Number(d.month);if(!cashRows_('TEAMS').some(t=>t.id===team&&t.active!==false)||!title||title.length>100||!['HARIAN','MINGGUAN','BULANAN','TAHUNAN'].includes(frequency)||typeof d.enabled!=='boolean'||!Number.isSafeInteger(amount)||amount<1||amount>100000000||!Number.isInteger(dueDays)||dueDays<0||dueDays>365||!Number.isInteger(weekday)||weekday<0||weekday>6||!Number.isInteger(day)||day<1||day>31||!Number.isInteger(month)||month<1||month>12)throw Error('Konfigurasi tidak valid');const overrides=Object.create(null),eligible=new Set(cashRows_('MEMBERS').filter(m=>m.team===team&&m.active!==false).map(m=>m.user));for(const x of Array.isArray(d.overrides)?d.overrides:[]){const id=String(x.user),n=Number(x.amount);if(!eligible.has(id)||!Number.isSafeInteger(n)||n<0||n>100000000)throw Error('Nominal individual tidak valid');overrides[id]=n;}const r={id:Utilities.getUuid(),type:'AUTO_BILL',team,title,frequency,amount,dueDays,weekday,day,month,enabled:d.enabled,overrides,actor:u.ID,at:new Date().toISOString()};if(JSON.stringify(r).length>45000)throw Error('Konfigurasi terlalu besar');cashAdd_('PERIODS',r);SpreadsheetApp.flush();return true;});}

// Approval SLA monitoring: read-only, global administrator scope.
function cashApprovalMonitor(token,d){return auditLock_(()=>{
 const u=icActor_(token);cashRequire_(u,'APPROVAL_MONITOR',false);if(u.Role!=='Admin Utama')throw Error('Monitoring global khusus Admin Utama');d=d||{};
 const teams=cashRows_('TEAMS'), users=posmUsers_(), settings=cashRows_('SETTINGS'), now=new Date(), iso=now.toISOString();
 const names=new Map(users.map(v=>[v.ID,v.Name||v.ID])), tn=new Map(teams.map(t=>[t.id,t.name]));
 const approvers=users.filter(v=>icActive_(v)&&cashHas_(v,'APPROVAL')), eligible=new Set(approvers.map(v=>v.ID));
 const rules=new Map(), delegates=new Map(), revoked=new Set(settings.filter(r=>r.kind==='APPROVAL_DELEGATION'&&r.revoke).map(r=>r.revoke));
 const key=(t,p)=>JSON.stringify([t,p]);
 settings.forEach(r=>{if(r.kind==='APPROVAL_ESCALATION')rules.set(key(r.team,r.from),r);if(r.kind==='APPROVAL_DELEGATION'&&!r.revoke&&!revoked.has(r.id)&&r.start<=iso&&iso<r.end)delegates.set(key(r.team,r.from),r);});
 const name=id=>names.get(id)||id||'-';const rows=[];let pending=0,late=0,blocked=0,escalated=0,delegated=0,amount=0,unknown=0;
 const counts=new Map();
 if(d.team&&!tn.has(d.team))throw Error('Tim tidak valid');
 cashRows_('EXPENSES').filter(x=>x.status==='PENDING'&&(!d.team||x.team===d.team)).forEach(x=>{
 const levels=x.approvalLevels, principal=cashApprovalPrincipal_(x), k=key(x.team,principal), rule=rules.get(k), del=delegates.get(k), step=x.approvalStep||0;
 const start=Date.parse(x.updatedAt||x.at), age=Number.isFinite(start)?Math.max(0,(+now-start)/3600000):null;
 const limit=rule&&rule.hours>0?rule.hours:24, origin=rule&&rule.hours>0?Math.max(start,Date.parse(rule.at)):start;
 const due=Number.isFinite(origin)?origin+limit*3600000:null, overdue=due!==null&&+now>=due;
 const valid=id=>eligible.has(id)&&id!==x.actor&&!(x.approvalHistory||[]).some(h=>h.actor===id);
 let route='DIRECT', target=principal, ok=false;
 if(!levels){route='LEGACY';target='';ok=approvers.some(v=>v.ID!==x.actor);}
 else if(del){route='DELEGATION';target=del.to;ok=valid(target)&&!levels.includes(target);}
 else if(rule&&rule.hours>0&&overdue&&valid(rule.to)&&!levels.includes(rule.to)){route='ESCALATION';target=rule.to;ok=true;}
 else ok=valid(target);
 pending++;amount+=Number(x.amount)||0;if(overdue)late++;if(!ok)blocked++;if(route==='ESCALATION')escalated++;if(route==='DELEGATION')delegated++;if(due===null)unknown++;
 const label=route==='LEGACY'?'Approval umum':name(target);const group=target||'__legacy';const c=counts.get(group)||{name:label,pending:0,late:0,blocked:0};c.pending++;if(overdue)c.late++;if(!ok)c.blocked++;counts.set(group,c);
 rows.push({id:x.id,ref:x.ref,team:tn.get(x.team)||x.team,amount:x.amount,level:levels?(step+1)+'/'+levels.length:'Umum',principal:name(principal),target:label,route,age,limit,due:due===null?'':new Date(due).toISOString(),overdue,blocked:!ok});
 });
 rows.sort((a,b)=>Number(b.blocked)-Number(a.blocked)||Number(b.overdue)-Number(a.overdue)||(b.age??-1)-(a.age??-1));
 const search=String(d.search||'').trim().toLowerCase().slice(0,120), filter=String(d.filter||'all');const filtered=rows.filter(r=>(filter==='all'||filter==='late'&&r.overdue||filter==='blocked'&&r.blocked||filter==='delegated'&&r.route==='DELEGATION'||filter==='escalated'&&r.route==='ESCALATION')&&(!search||[r.ref,r.team,r.target,r.principal].some(v=>String(v).toLowerCase().includes(search))));
 const page=Math.max(0,Math.min(Math.max(0,Math.ceil(filtered.length/25)-1),Math.floor(Number(d.page)||0)));
 return {teams:teams.map(t=>({id:t.id,name:t.name})),at:iso,pending,late,blocked,escalated,delegated,amount,unknown,counts:Array.from(counts.values()).sort((a,b)=>b.late-a.late||b.pending-a.pending).slice(0,50),rows:filtered.slice(page*25,page*25+25),total:filtered.length,page};
});}

// Manual approval follow-up: reserve before sending, never retry uncertain delivery automatically.
function cashApprovalFollowUp(token,id){
 const p=PropertiesService.getScriptProperties();
 const job=auditLock_(()=>{
 const u=icActor_(token);cashRequire_(u,'APPROVAL_MONITOR',true);if(u.Role!=='Admin Utama')throw Error('Khusus Admin Utama');
 if(p.getProperty('POSM_CASH_WA_ENABLED')!=='1')throw Error('Notifikasi kas belum aktif');
 const cfg=cashWaSchedule_(p);if(!cashWaWindow_(cfg,new Date())||!cfg.events.PENGAJUAN.enabled)throw Error('Di luar jadwal notifikasi atau jenis pengajuan nonaktif');
 if(!waReady_(p))throw Error('Konfigurasi WhatsApp Gateway belum lengkap');
 const x=cashRows_('EXPENSES').find(v=>v.id===String(id));if(!x||x.status!=='PENDING')throw Error('Pengajuan tidak lagi menunggu approval');
 if(!x.approvalLevels)throw Error('Pengajuan lama tanpa petugas tertentu tidak dapat di-follow up');
 const targets=posmUsers_().filter(v=>cashApprovalEligible_(v,x));if(targets.length!==1)throw Error('Petugas approval tidak tersedia atau tidak unik');
 const t=targets[0],phone=wamifyNumber_(t.Phone||'');const now=Date.now();
 const logs=cashRows_('PAYMENT_LOGS');if(logs.some(v=>v.event==='FOLLOW_UP_APPROVAL'&&v.expenseId===x.id&&now-Date.parse(v.at)<180000))throw Error('Tunggu 3 menit sebelum follow up kembali');
 const record={id:'FOLLOWUP-'+Utilities.getUuid(),kind:'CASH_WA',event:'FOLLOW_UP_APPROVAL',expenseId:x.id,user:t.ID,actor:u.ID,at:new Date(now).toISOString(),status:'RESERVED'};
 const text=cashWaRender_(cashWaTemplates_(p).PENGAJUAN.text,{detail:'Follow up approval '+x.ref+' - Rp '+Number(x.amount).toLocaleString('id-ID'),nama:t.Name||'',jenis:'PENGAJUAN',judul:x.ref,nominal:'Rp '+Number(x.amount).toLocaleString('id-ID')});
 cashAdd_('PAYMENT_LOGS',record);SpreadsheetApp.flush();return {record,phone,text};
 });
 const diagnostic={};try{job.record.status=sendWhatsAppMessage_(job.phone,job.text,'POST',diagnostic)===true?'ACCEPTED':'UNKNOWN';}catch(e){job.record.status='UNKNOWN';}job.record.http=diagnostic.http||null;
 auditLock_(()=>{const sh=cashSheet_('PAYMENT_LOGS'),rows=sh.getDataRange().getValues(),i=rows.findIndex((r,k)=>k>0&&r[0]===job.record.id);if(i>0)sh.getRange(i+1,2).setValue(JSON.stringify(job.record));SpreadsheetApp.flush();});
 return {status:job.record.status};
}

// v23.21.1: editor-only, read-only runtime preflight. No secrets in output.
function posmRuntimeCheck_() {
  const checks=[];
  function check(name,work){try{checks.push({name,status:'PASS',detail:work()});}catch(e){checks.push({name,status:'FAIL',detail:'Periksa konfigurasi atau izin layanan terkait.'});}}
  check('V8',()=>{if(Object.fromEntries([['a',1]]).a!==1)throw Error();return 'Modern JavaScript OK';});
  check('Timezone',()=>{if(Session.getScriptTimeZone()!=='Asia/Jakarta')throw Error();return 'Asia/Jakarta';});
  check('Utilities',()=>{if(!Utilities.getUuid()||Utilities.base64Encode('POSM')!=='UE9TTQ==')throw Error();return 'UUID dan Base64 OK';});
  check('HTMLService',()=>{if(!doGet().getContent())throw Error();return 'Index dapat dibaca';});
  check('Script lock',()=>{const lock=LockService.getScriptLock();if(!lock.tryLock(1000))throw Error();try{return 'Lock tersedia';}finally{lock.releaseLock();}});
  let book;
  check('Spreadsheet',()=>{book=getDatabase_();return 'Database dapat dibuka';});
  if(book){
    const schemas=Object.assign({},SHEETS_SCHEMA);
    TC_TABLES_.forEach(n=>schemas[n]=['TemplateCenterID','JSON']);
    IC_TABLES_.forEach(n=>schemas['INVENTORY_CHECK_'+n]=['ID','JSON']);
    CASH_TABLES_.forEach(n=>schemas['CASH_'+n]=['ID','JSON']);
    Object.keys(schemas).forEach(n=>{const sh=book.getSheetByName(n);if(!sh){checks.push({name:'Sheet '+n,status:Object.prototype.hasOwnProperty.call(SHEETS_SCHEMA,n)?'FAIL':'SKIP',detail:'Belum tersedia'});return;}check('Sheet '+n,()=>{const expected=schemas[n];const actual=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getValues()[0].map(String);if(Object.prototype.hasOwnProperty.call(SHEETS_SCHEMA,n)?!expected.every(h=>actual.includes(h)):!expected.every((h,i)=>actual[i]===h))throw Error();return 'Header OK';});});
  }
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('POSM_STORAGE_ROOT'))check('Drive root',()=>{const f=DriveApp.getFolderById(p.getProperty('POSM_STORAGE_ROOT'));if(f.isTrashed()||f.getSharingAccess()!==DriveApp.Access.PRIVATE)throw Error();return 'Folder dapat dibaca dan tidak publik';});else checks.push({name:'Drive root',status:'SKIP',detail:'Belum dikonfigurasi'});
  check('Trigger inventory',()=>{const handlers=ScriptApp.getProjectTriggers().map(t=>t.getHandlerFunction());const names=['inventoryCheckTick_','archiveQueueTick_','cashSyncTick_','cashWaTick_','cashGatewayTick_','cashAutoTick_'];names.forEach(n=>{const count=handlers.filter(h=>h===n).length;checks.push({name:n,status:count>1?'WARN':count===1?'PASS':'SKIP',detail:'Trigger terlihat: '+count});});return 'Trigger akun pelaksana dapat dibaca';});
  [['Wamify',['WAMIFY_API_KEY','WAMIFY_SENDER']],['NotivGo',['POSM_NOTIVGO_KEY','POSM_NOTIVGO_QRIS']]].forEach(([name,keys])=>checks.push({name,status:'SKIP',detail:keys.every(k=>!!p.getProperty(k))?'Konfigurasi ada; koneksi belum diuji':'Konfigurasi belum lengkap'}));
  const result={version:'23.21.1',at:new Date().toISOString(),checks};console.log(JSON.stringify(result));return result;
}

// v23.21.3: targeted credential and session hardening.
function posmValidateNewPassword_(password){if(typeof password!=='string'||password.length<8||password.length>200||password!==password.trim()||/^\s*$/.test(password))throw Error('Password baru minimal 8 dan maksimal 200 karakter, tanpa spasi di awal/akhir.');}
function posmRevokeSessions_(id,keep){const p=PropertiesService.getScriptProperties();const all=p.getProperties();for(const k of Object.keys(all)){if(!k.startsWith('POSM_SESSION:')||k==='POSM_SESSION:'+keep)continue;let v;try{v=JSON.parse(all[k]);}catch(e){continue;}if(v&&v.id===id)p.deleteProperty(k);}}

// PBKDF2-HMAC-SHA256, 600000 iterations, 128-bit UUID-derived salt.
const POSM_PW_PREFIX_='posm-pbkdf2-sha256$';
const POSM_PW_ROUNDS_=600000;
const POSM_SHA_K_=new Uint32Array([0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2]);
function posmShaInit_(){return new Uint32Array([0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19]);}
function posmShaBlock_(h,w){
 const r=(x,n)=>(x>>>n)|(x<<(32-n));
 for(let i=16;i<64;i++){const x=w[i-15],y=w[i-2];w[i]=(w[i-16]+(r(x,7)^r(x,18)^(x>>>3))+w[i-7]+(r(y,17)^r(y,19)^(y>>>10)))>>>0;}
 let [a,b,c,d,e,f,g,j]=h;
 for(let i=0;i<64;i++){const t=(j+(r(e,6)^r(e,11)^r(e,25))+((e&f)^(~e&g))+POSM_SHA_K_[i]+w[i])|0;const u=((r(a,2)^r(a,13)^r(a,22))+((a&b)^(a&c)^(b&c)))|0;j=g;g=f;f=e;e=(d+t)|0;d=c;c=b;b=a;a=(t+u)|0;}
 h[0]+=a;h[1]+=b;h[2]+=c;h[3]+=d;h[4]+=e;h[5]+=f;h[6]+=g;h[7]+=j;
}
function posmPwDerive_(password,salt,rounds){
 let key=Array.from(Utilities.newBlob(password).getBytes(),x=>x&255);
 if(key.length>64)key=Array.from(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,password,Utilities.Charset.UTF_8),x=>x&255);
 const w=new Uint32Array(64),inner=posmShaInit_(),outer=posmShaInit_();
 for(let i=0;i<64;i++)w[i>>>2]|=((key[i]||0)^0x36)<<(24-8*(i%4));posmShaBlock_(inner,w);w.fill(0);
 for(let i=0;i<64;i++)w[i>>>2]|=((key[i]||0)^0x5c)<<(24-8*(i%4));posmShaBlock_(outer,w);
 const h=new Uint32Array(8),u=new Uint32Array(8),out=new Uint32Array(8);
 const block=(state,words,len)=>{w.fill(0,0,16);w.set(words,0);w[len>>>2]|=0x80<<(24-8*(len%4));w[15]=(64+len)*8;h.set(state);posmShaBlock_(h,w);};
 const first=new Uint32Array(5);for(let i=0;i<4;i++)first[i]=parseInt(salt.slice(i*8,i*8+8),16);first[4]=1;
 block(inner,first,20);u.set(h);block(outer,u,32);u.set(h);out.set(u);
 for(let i=1;i<rounds;i++){block(inner,u,32);u.set(h);block(outer,u,32);u.set(h);for(let j=0;j<8;j++)out[j]^=u[j];}
 return Array.from(out,x=>x.toString(16).padStart(8,'0')).join('');
}
function posmPasswordEncoded_(s){return /^posm-pbkdf2-sha256\$600000\$[0-9a-f]{32}\$[0-9a-f]{64}$/.test(s);}
function posmPasswordHash_(p){if(typeof p!=='string'||!p||p.length>2000)throw Error('Password tidak valid.');const salt=Utilities.getUuid().replace(/-/g,'').toLowerCase();if(!/^[0-9a-f]{32}$/.test(salt))throw Error('Salt tidak valid.');return POSM_PW_PREFIX_+POSM_PW_ROUNDS_+'$'+salt+'$'+posmPwDerive_(p,salt,POSM_PW_ROUNDS_);}
function posmPasswordVerify_(stored,p){if(typeof p!=='string'||!p||p.length>2000||typeof stored!=='string'||!stored)return false;if(!stored.startsWith(POSM_PW_PREFIX_))return stored===p;if(!posmPasswordEncoded_(stored))return false;const parts=stored.split('$'),actual=posmPwDerive_(p,parts[2],POSM_PW_ROUNDS_);let diff=0;for(let i=0;i<64;i++)diff|=actual.charCodeAt(i)^parts[3].charCodeAt(i);return diff===0;}
function posmPasswordUpgrade_(p){if(posmPasswordEncoded_(p))return p;if(p.startsWith(POSM_PW_PREFIX_))throw Error('Format hash tidak valid.');return posmPasswordHash_(p);}
// Run manually in editor. One credential per invocation to bound runtime and lock duration.
function posmPasswordMigration_(){return auditLock_(()=>{const users=posmUsers_(),pending=pendingAccounts_();const legacy=x=>{const p=String(x.Password||'').trim();return p&&!p.startsWith(POSM_PW_PREFIX_);};const invalid=x=>{const p=String(x.Password||'').trim();return !p||(p.startsWith(POSM_PW_PREFIX_)&&!posmPasswordEncoded_(p));};const u=users.find(legacy),r=pending.find(legacy);let migrated=0;if(u){updateRow_('Users',u.ID,{Password:posmPasswordUpgrade_(u.Password)});migrated=1;}else if(r){r.Password=posmPasswordUpgrade_(String(r.Password).trim());updateRow_('Config','PendingUsers',{Value:JSON.stringify(pending)});migrated=1;}SpreadsheetApp.flush();const result={migrated,remaining:users.filter(legacy).length+pending.filter(legacy).length-(u?1:0),invalid:users.filter(invalid).length+pending.filter(invalid).length};console.log(JSON.stringify(result));return result;});}

// Rate limits: call only while holding the script lock. Fixed window, persistent storage.
function posmRateTake_(scope,limit,windowMs){
  const p=PropertiesService.getScriptProperties(), key='POSM_RATE:'+scope, now=Date.now();
  const raw=p.getProperty(key);let r=raw?JSON.parse(raw):null;
  if(r&&(!Number.isSafeInteger(r.count)||r.count<0||!Number.isFinite(r.until)))throw Error('Kontrol keamanan tidak tersedia.');
  if(!r||now>=r.until)r={count:0,until:now+windowMs};
  if(r.count>=limit)throw Error('Terlalu banyak percobaan. Coba lagi dalam '+Math.ceil((r.until-now)/1000)+' detik.');
  r.count++;p.setProperty(key,JSON.stringify(r));
}
function posmRateClear_(scope){PropertiesService.getScriptProperties().deleteProperty('POSM_RATE:'+scope);}

// v23.21.4: read-only financial integrity checks.
function cashRef_(v){return String(v||'').trim().toUpperCase();}
function cashIntegrityScan_(teams,bills,orders,payments,income,expenses){
 const issues=[], totals=new Map(), refs=new Set(), billMap=new Map(), orderMap=new Map(), paid=new Set();
 const flag=(code,id)=>issues.push({code,id:String(id||'')});
 for(const t of teams)totals.set(t.id,{team:t.id,balance:0,pending:0});
 for(const b of bills)for(const r of b.recipients||[]){if(billMap.has(r.id))flag('DUPLICATE_BILL',r.id);billMap.set(r.id,{...b,user:r.user});}
 for(const o of orders){if(orderMap.has(o.id))flag('DUPLICATE_ORDER',o.id);orderMap.set(o.id,o);}
 for(const [kind,rows] of [['PAYMENT',payments],['INCOME',income],['EXPENSE',expenses]]){const ids=new Set();for(const x of rows){
 if(!x.id||ids.has(x.id))flag('DUPLICATE_OR_EMPTY_ID',x.id);ids.add(x.id);
 const t=totals.get(x.team),valid=Number.isSafeInteger(x.amount)&&x.amount>0;if(!t)flag('UNKNOWN_TEAM',x.id);if(!valid)flag('INVALID_AMOUNT',x.id);
 if(kind!=='EXPENSE'){const ref=cashRef_(kind==='PAYMENT'?x.bankRef:x.ref);if(!ref||refs.has(ref))flag('DUPLICATE_OR_EMPTY_REFERENCE',x.id);refs.add(ref);}
 if(kind==='PAYMENT'){const b=billMap.get(x.billId),o=orderMap.get(x.id);if(paid.has(x.billId))flag('DUPLICATE_PAYMENT',x.id);paid.add(x.billId);if(!b||b.user!==x.user||b.team!==x.team||b.amount!==x.amount)flag('BILL_MISMATCH',x.id);if(!o||o.billId!==x.billId||o.user!==x.user||o.amount!==x.amount||o.status!=='paid')flag('ORDER_MISMATCH',x.id);}
 if(kind==='EXPENSE'&&x.status==='APPROVED'&&(!x.decidedBy||x.decidedBy===x.actor))flag('INVALID_APPROVER',x.id);
 if(t&&valid){if(kind==='PAYMENT'||kind==='INCOME'&&x.status==='RECORDED')t.balance+=x.amount;else if(kind==='EXPENSE'&&x.status==='APPROVED')t.balance-=x.amount;else if(kind==='EXPENSE'&&x.status==='PENDING')t.pending+=x.amount;}
 }}
 for(const t of totals.values()){if(!Number.isSafeInteger(t.balance)||!Number.isSafeInteger(t.pending))flag('UNSAFE_TOTAL',t.team);if(t.balance<0)flag('NEGATIVE_BALANCE',t.team);if(t.pending>t.balance)flag('INSUFFICIENT_RESERVED_FUNDS',t.team);}
 return {issueCount:issues.length,issues:issues.slice(0,200),teams:Array.from(totals.values()),checked:payments.length+income.length+expenses.length};
}
function posmCashIntegrityAudit_(){return auditLock_(()=>{const r=cashIntegrityScan_(...['TEAMS','BILLS','PAYMENT_ORDERS','PAYMENTS','INCOME','EXPENSES'].map(cashRows_));console.log(JSON.stringify(r));return r;});}

// v23.21.6 - private database snapshot and recovery validation.
function posmBackupShape_(book){
 return book.getSheets().map(s=>({name:s.getName(),rows:s.getLastRow(),cols:s.getLastColumn()})).sort((a,b)=>a.name.localeCompare(b.name));
}
function posmBackupCompare_(a,b){return JSON.stringify(a)===JSON.stringify(b);}
function posmBackupFolder_(){
 const id=PropertiesService.getScriptProperties().getProperty('POSM_BACKUP_FOLDER');
 if(!id)throw Error('Atur POSM_BACKUP_FOLDER ke ID folder Drive khusus backup.');
 const f=DriveApp.getFolderById(id);
 storagePrivate_(f);
 return f;
}
// Read-only diagnostics; preserve owner-only and direct-parent policy.
function posmBackupAccess_(file,folder){
 const checks=[];const add=(code,ok,message)=>checks.push({code,ok:!!ok,message});
 const owner=file.getOwner(),email=owner&&owner.getEmail(),effective=Session.getEffectiveUser().getEmail();
 add('OWNER',email&&effective&&email.toLowerCase()===effective.toLowerCase(),'Pemilik harus akun eksekusi Apps Script.');
 add('ACTIVE',!file.isTrashed(),'File berada di tempat sampah.');
 add('PRIVATE',file.getSharingAccess()===DriveApp.Access.PRIVATE,'File tidak privat.');
 add('EDITORS',file.getEditors().length===0,'File memiliki editor tambahan.');
 add('VIEWERS',file.getViewers().length===0,'File memiliki viewer tambahan.');
 const parents=file.getParents();let inside=false;while(parents.hasNext())if(parents.next().getId()===folder.getId())inside=true;
 add('LOCATION',inside,'File bukan anak langsung folder backup terdaftar. Pilih backup database dari riwayat, bukan ID folder bundel.');
 return {ok:checks.every(c=>c.ok),checks};
}
function posmBackupDiagnostic_(id){
 let folder,file;try{folder=posmBackupFolder_();}catch(e){return {ok:false,checks:[{code:'ROOT',ok:false,message:'Folder backup belum valid atau tidak dapat diakses.'}]};}
 try{file=DriveApp.getFileById(id);}catch(e){return {ok:false,checks:[{code:'FILE',ok:false,message:'File tidak ditemukan atau tidak dapat diakses. Pastikan ID adalah file database, bukan folder.'}]};}
 try{return posmBackupAccess_(file,folder);}catch(e){return {ok:false,checks:[{code:'ACCESS',ok:false,message:'Metadata akses Drive tidak dapat diperiksa.'}]};}
}
function posmBackupValidate_(id){
 const diagnostic=posmBackupDiagnostic_(id);if(!diagnostic.ok)throw Error(diagnostic.checks.filter(c=>!c.ok).map(c=>c.message).join(' | '));
 const file=DriveApp.getFileById(id);storagePrivate_(file);
 const manifest=JSON.parse(file.getDescription()||'{}');
 if(manifest.kind!=='POSM_DB_BACKUP_V1'||manifest.id!==id||!Array.isArray(manifest.shape))throw Error('Manifest backup tidak valid.');
 const shape=posmBackupShape_(SpreadsheetApp.openById(id));
 if(!posmBackupCompare_(manifest.shape,shape))throw Error('Struktur backup berubah.');
 if(manifest.checksum&&manifest.checksum!==posmBackupDigest_(SpreadsheetApp.openById(id)))throw Error('Checksum backup tidak sesuai.');
 return {id,createdAt:manifest.createdAt,sheets:shape.length,structuralValidation:true,checksumVerified:!!manifest.checksum};
}
function posmBackupCreate_(){return auditLock_(()=>posmBackupCreateLocked_());}
function posmBackupCreateLocked_(){
 const p=PropertiesService.getScriptProperties(),folder=posmBackupFolder_(),book=getDatabase_();
 SpreadsheetApp.flush();const shape=posmBackupShape_(book),checksum=posmBackupDigest_(book),createdAt=new Date().toISOString();
 const file=DriveApp.getFileById(book.getId()).makeCopy('POSM-BACKUP-'+createdAt.replace(/[:.]/g,'-'),folder);
 try{file.setDescription(JSON.stringify({kind:'POSM_DB_BACKUP_V1',id:file.getId(),createdAt,shape,checksum}));
 const result=posmBackupValidate_(file.getId());p.setProperty('POSM_BACKUP_LAST_ID',file.getId());p.setProperty('POSM_BACKUP_LAST_SUCCESS',createdAt);return result;
 }catch(e){throw Error('Backup dibuat tetapi belum tervalidasi: '+file.getId()+' | '+String(e.message||e).slice(0,350));}
}
function posmBackupDailyTick_(){
 const p=PropertiesService.getScriptProperties();if(p.getProperty('POSM_BACKUP_ENABLED')!=='1')return;
 try{const c=posmBackupPolicyRead_(),now=new Date();if(!posmBackupDue_(c,now))return;const result=posmBackupCreate_();p.deleteProperty('POSM_BACKUP_LAST_ERROR');console.log(JSON.stringify(result));}
 catch(e){p.setProperty('POSM_BACKUP_LAST_ERROR',new Date().toISOString());throw e;}
}
function posmBackupInstall_(){
 posmBackupFolder_();const p=PropertiesService.getScriptProperties();
 if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='posmBackupDailyTick_'))ScriptApp.newTrigger('posmBackupDailyTick_').timeBased().everyDays(1).atHour(2).inTimezone('Asia/Jakarta').create();
 p.setProperty('POSM_BACKUP_ENABLED','1');
}
function posmBackupValidateLast_(){const id=PropertiesService.getScriptProperties().getProperty('POSM_BACKUP_LAST_ID');if(!id)throw Error('Belum ada backup tervalidasi.');const r=posmBackupValidate_(id);console.log(JSON.stringify(r));return r;}

// v23.21.6.1 - Admin-only backup center.
function posmBackupAdmin(token,action,input){
 const u=icActor_(token);if(u.Role!=='Admin Utama')throw Error('Akses backup ditolak.');
 const p=PropertiesService.getScriptProperties();
 if(action==='scheduleSave')return auditLock_(()=>{const c=posmBackupPolicy_(input);p.setProperty('POSM_BACKUP_POLICY',JSON.stringify(c));return c;});
 if(action==='bundleCreate')return posmBundleCreate_();
 if(['incrementStart','incrementStep','incrementStatus','incrementSchedule','incrementVerify'].includes(action))return auditLock_(()=>posmIncrementAdmin_(action,input));
 if(['persistentAudit','persistentAuditReset','bundleAutomation','bundleCapacity'].includes(action))return auditLock_(()=>posmBackupAdvanced_(action,input));
 if(['bundleHistory','bundleAudit'].includes(action))return auditLock_(()=>posmBundleMonitor_(action,input));
 if(action==='retentionPreview')return auditLock_(()=>posmBackupRetention_());
 if(action==='status'){
  const r={policy:posmBackupPolicyRead_(),folder:p.getProperty('POSM_BACKUP_FOLDER')||'',enabled:p.getProperty('POSM_BACKUP_ENABLED')==='1',last:p.getProperty('POSM_BACKUP_LAST_SUCCESS')||'',error:p.getProperty('POSM_BACKUP_LAST_ERROR')||'',connected:false,triggers:ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='posmBackupDailyTick_').length};
  try{r.name=posmBackupFolder_().getName();r.connected=true;}catch(e){}return r;
 }
 if(action==='save')return auditLock_(()=>{const id=storageNormalizeId_(input),f=DriveApp.getFolderById(id);storagePrivate_(f);p.setProperty('POSM_BACKUP_FOLDER',id);return {saved:true};});
 if(action==='install')return auditLock_(()=>{posmBackupInstall_();return {enabled:true};});
 if(action==='disable')return auditLock_(()=>{p.setProperty('POSM_BACKUP_ENABLED','0');return {enabled:false};});
 if(action==='create'){try{return posmBackupCreate_();}catch(e){p.setProperty('POSM_BACKUP_LAST_ERROR',new Date().toISOString());throw e;}}
 if(['fileRecoveryStart','fileRecoveryStep','fileRecoveryStatus'].includes(action))return auditLock_(()=>{if(icActor_(token).Role!=='Admin Utama')throw Error('Akses ditolak.');return posmFileRecovery_(action,input);});
 if(action==='referenceRemap')return auditLock_(()=>{if(icActor_(token).Role!=='Admin Utama')throw Error('Akses ditolak.');return posmReferenceRemap_(input);});
 if(action==='recoveryPlan')return auditLock_(()=>posmRecoveryPlan_(storageNormalizeId_(input)));
 if(action==='recoveryDrill')return auditLock_(()=>{const actor=icActor_(token);if(actor.Role!=='Admin Utama')throw Error('Akses pemulihan ditolak.');return posmRecoveryDrill_(storageNormalizeId_(input));});
 if(action==='recoveryCheck')return auditLock_(()=>posmRecoveryCheck_(storageNormalizeId_(input)));
 if(action==='accessDiagnostic')return posmBackupDiagnostic_(storageNormalizeId_(input));
 if(action==='validate')return posmBackupValidate_(storageNormalizeId_(input));
 if(action==='history'){
  const it=posmBackupFolder_().getFiles(),rows=[];let scanned=0;const start=Date.now();while(it.hasNext()&&scanned<200&&Date.now()-start<15000){const f=it.next();scanned++;if(f.isTrashed()||f.getSharingAccess()!==DriveApp.Access.PRIVATE||f.getEditors().length||f.getViewers().length)continue;try{const m=JSON.parse(f.getDescription()||'{}');if(m.kind==='POSM_DB_BACKUP_V1'&&m.id===f.getId())rows.push({id:m.id,name:f.getName(),createdAt:m.createdAt});}catch(e){}}
  rows.sort((a,b)=>String(b.createdAt).localeCompare(String(a.createdAt)));return {rows:rows.slice(0,50),partial:it.hasNext()||rows.length>50};
 }
 throw Error('Aksi backup tidak dikenal.');
}

// v23.21.6.2 - schedule and non-destructive retention review.
function posmBackupPolicy_(c){
 if(!c||!['DAILY','WEEKLY','MONTHLY'].includes(c.frequency)||!Number.isInteger(c.weekday)||c.weekday<1||c.weekday>7||!Number.isInteger(c.day)||c.day<1||c.day>28||!Number.isInteger(c.retention)||c.retention<7||c.retention>365)throw Error('Kebijakan backup tidak valid.');
 return {frequency:c.frequency,weekday:c.weekday,day:c.day,retention:c.retention};
}
function posmBackupPolicyRead_(){const raw=PropertiesService.getScriptProperties().getProperty('POSM_BACKUP_POLICY');return posmBackupPolicy_(raw?JSON.parse(raw):{frequency:'DAILY',weekday:1,day:1,retention:30});}
function posmBackupDue_(c,now){const d=Utilities.formatDate(now,'Asia/Jakarta','yyyy-MM-dd'),day=new Date(d+'T00:00:00Z');return c.frequency==='DAILY'||(c.frequency==='WEEKLY'&&(day.getUTCDay()||7)===c.weekday)||(c.frequency==='MONTHLY'&&day.getUTCDate()===c.day);}
function posmBackupRetention_(){
 const c=posmBackupPolicyRead_(),p=PropertiesService.getScriptProperties(),last=p.getProperty('POSM_BACKUP_LAST_ID'),it=posmBackupFolder_().getFiles(),rows=[];let scanned=0;const start=Date.now(),cutoff=start-c.retention*86400000;
 while(it.hasNext()&&scanned<200&&Date.now()-start<15000){const f=it.next();scanned++;if(f.isTrashed()||f.getSharingAccess()!==DriveApp.Access.PRIVATE||f.getEditors().length||f.getViewers().length)continue;try{const m=JSON.parse(f.getDescription()||'{}');if(m.kind==='POSM_DB_BACKUP_V1'&&m.id===f.getId()&&m.id!==last&&Number.isFinite(Date.parse(m.createdAt))&&Date.parse(m.createdAt)<cutoff)rows.push({id:m.id,name:f.getName(),createdAt:m.createdAt});}catch(e){}}
 return {rows,scanned,partial:it.hasNext(),retention:c.retention};
}

// v23.21.6.3 - bounded content validation; no production restore.
function posmBackupHash_(text){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,text,Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');}
function posmBackupDigest_(book){
 const parts=[];let cells=0;const start=Date.now();
 for(const sheet of book.getSheets().sort((a,b)=>a.getName().localeCompare(b.getName()))){
 const rows=sheet.getLastRow(),cols=sheet.getLastColumn();cells+=rows*cols;if(cells>250000||Date.now()-start>90000)throw Error('Backup melebihi batas validasi isi.');
 parts.push([sheet.getName(),rows,cols]);
 if(!cols)continue;
 for(let r=1;r<=rows;r+=200){if(Date.now()-start>90000)throw Error('Batas waktu validasi isi.');const range=sheet.getRange(r,1,Math.min(200,rows-r+1),cols),values=range.getValues(),formulas=range.getFormulas();parts.push(posmBackupHash_(JSON.stringify(values.map((row,i)=>row.map((v,j)=>formulas[i][j]?['F',formulas[i][j]]:['V',v instanceof Date?['DATE',v.toISOString()]:v])))));}
 }return posmBackupHash_(JSON.stringify(parts));
}
function posmRecoveryRows_(book,name){const sheet=book.getSheetByName('CASH_'+name);if(!sheet)throw Error('Sheet kas tidak tersedia: '+name);const rows=sheet.getDataRange().getValues();if(rows[0][0]!=='ID'||rows[0][1]!=='JSON')throw Error('Header kas tidak valid: '+name);return rows.slice(1).filter(r=>r[0]||r[1]).map(r=>{const x=JSON.parse(r[1]);if(!x||typeof x!=='object'||Array.isArray(x)||x.id!==r[0])throw Error('ID transaksi tidak konsisten: '+name);return x;});}
function posmRecoveryCheck_(id){const validation=posmBackupValidate_(id),book=SpreadsheetApp.openById(id);const financial=cashIntegrityScan_(...['TEAMS','BILLS','PAYMENT_ORDERS','PAYMENTS','INCOME','EXPENSES'].map(n=>posmRecoveryRows_(book,n)));return {validation,financial,readyForTest:validation.checksumVerified&&financial.issueCount===0};}

// v23.21.7.6: bounded manual backup bundle; never restores or deletes files.
function posmBundleConfig_(p){
 const out={};const keys=['POSM_BACKUP_POLICY','POSM_BRANDING_TEXT','POSM_BRANDING_LOGO','POSM_CASH_WA_SCHEDULE','POSM_APPROVAL_REMINDER_HOURS'];
 for(const k of keys){const v=p.getProperty(k);if(v!==null&&v!==undefined)out[k]=v;}
 for(const k of Object.keys(cashWaDefaults_())){const key='POSM_CASH_WA_TEMPLATE_'+k,v=p.getProperty(key);if(v!==null&&v!==undefined)out[key]=v;}
 return out;
}
function posmBundleRefs_(refs){
 const map=new Map();for(const r of refs){if(!r.id)throw Error('Referensi kosong.');if(!map.has(r.id))map.set(r.id,r);}
 return Array.from(map.values());
}
function posmBundleHash_(file){return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,file.getBlob().getBytes()));}
function posmBundleCreate_(){return auditLock_(()=>{
 const start=Date.now(),p=PropertiesService.getScriptProperties(),root=posmBackupFolder_(),storage=p.getProperty('POSM_STORAGE_ROOT');
 if(!storage||storage===root.getId())throw Error('Gunakan folder backup terpisah dari penyimpanan aplikasi.');
 const refs=posmBundleRefs_(storageReferences_());if(refs.length>40)throw Error('Lebih dari 40 file unik; backup bundel belum mendukung batch lanjutan.');
 const files=[];let bytes=0;for(const r of refs){if(Date.now()-start>45000)throw Error('Batas waktu pemeriksaan bundel.');const f=storageSafeFile_(r.id,r.max);if(!r.mime.test(f.getMimeType()))throw Error('Format file tidak sesuai.');bytes+=f.getSize();if(bytes>40*1024*1024)throw Error('Batas bundel 40 MiB.');files.push(f);}
 const config=posmBundleConfig_(p),db=posmBackupCreateLocked_(),folder=storagePrivate_(root.createFolder('POSM-BUNDLE-'+Utilities.getUuid()));
 folder.setDescription('POSM_BUNDLE_INCOMPLETE');const manifest={kind:'POSM_BUNDLE_V1',database:db.id,createdAt:new Date().toISOString(),files:[],config:null};
 for(const f of files){if(Date.now()-start>120000)throw Error('Bundel belum lengkap; folder '+folder.getId());const hash=posmBundleHash_(f),copy=storagePrivate_(f.makeCopy(f.getId(),folder));if(posmBundleHash_(copy)!==hash)throw Error('Checksum salinan berbeda; bundel belum lengkap.');manifest.files.push({sourceId:f.getId(),copyId:copy.getId(),name:f.getName(),mime:f.getMimeType(),bytes:f.getSize(),sha256:hash});}
 const cfg=storagePrivate_(folder.createFile('config.json',JSON.stringify(config),'application/json'));manifest.config={id:cfg.getId(),sha256:posmBundleHash_(cfg)};
 const mf=storagePrivate_(folder.createFile('manifest.json',JSON.stringify(manifest),'application/json'));folder.setDescription('POSM_BUNDLE_COMPLETE:'+mf.getId());
 return {folder:folder.getId(),database:db.id,manifest:mf.getId(),files:files.length,bytes};
 });}

// v23.21.7.6.1 - resumable independent backup batches.
function posmIncrementRead_(folder,name){const it=folder.getFilesByName(name);if(!it.hasNext())return null;const f=storagePrivate_(it.next());if(it.hasNext())throw Error('Checkpoint ambigu.');return {file:f,data:JSON.parse(f.getBlob().getDataAsString())};}
function posmIncrementWrite_(folder,name,data){const old=posmIncrementRead_(folder,name);if(old)old.file.setContent(JSON.stringify(data));else storagePrivate_(folder.createFile(name,JSON.stringify(data),'application/json'));}
function posmIncrementProgress_(state,total){return {status:state.status,done:state.cursor,total,bytes:state.bytes,percent:total?Math.floor(state.cursor*100/total):100,error:state.error||''};}
function posmIncrementAdmin_(action,input){
 const p=PropertiesService.getScriptProperties(),root=posmBackupFolder_(),key='POSM_INCREMENT_FOLDER',id=p.getProperty(key),storage=p.getProperty('POSM_STORAGE_ROOT');
 if(action==='incrementSchedule'){if(input===true){if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='posmIncrementTick_'))ScriptApp.newTrigger('posmIncrementTick_').timeBased().everyMinutes(5).create();p.setProperty('POSM_INCREMENT_AUTO','1');}else p.setProperty('POSM_INCREMENT_AUTO','0');return {auto:input===true};}
 let folder=id?storageUnder_(DriveApp.getFolderById(id),root.getId()):null;
 let state=folder?posmIncrementRead_(folder,'checkpoint.json').data:null;
 if(action==='incrementStart'){
  if(state&&state.status!=='COMPLETE')throw Error('Lanjutkan bundel yang masih aktif.');
  if(!storage||storage===root.getId())throw Error('Folder backup harus terpisah.');
  const refs=posmBundleRefs_(storageReferences_()).map(r=>({id:r.id,max:r.max,mime:r.mime.source}));if(refs.length>5000)throw Error('Batas 5000 referensi per bundel.');
  const db=posmBackupCreateLocked_();folder=storagePrivate_(root.createFolder('POSM-INCREMENT-'+Utilities.getUuid()));folder.setDescription('POSM_INCREMENT_INCOMPLETE');
  posmIncrementWrite_(folder,'plan.json',{database:db.id,storage,refs,createdAt:new Date().toISOString()});posmIncrementWrite_(folder,'config.json',posmBundleConfig_(p));
  state={status:'RUNNING',cursor:0,bytes:0};posmIncrementWrite_(folder,'checkpoint.json',state);p.setProperty(key,folder.getId());
 }
 if(!folder)return {status:'NONE',done:0,total:0,bytes:0,percent:0,auto:p.getProperty('POSM_INCREMENT_AUTO')==='1'};
 const plan=posmIncrementRead_(folder,'plan.json').data;
 if(action==='incrementStep'&&state.status!=='COMPLETE'){
  if(plan.storage!==storage)throw Error('Root penyimpanan berubah.');const start=Date.now();state.status='RUNNING';state.error='';
  try{for(let n=0;n<3&&state.cursor<plan.refs.length&&Date.now()-start<20000;n++){
   const r=plan.refs[state.cursor],name='entry-'+state.cursor+'.json',old=posmIncrementRead_(folder,name);let entry;
   if(old){entry=old.data;const copy=storageUnder_(DriveApp.getFileById(entry.copyId),folder.getId());if(entry.sourceId!==r.id||posmBundleHash_(copy)!==entry.sha256)throw Error('Checkpoint file tidak valid.');}
   else{const f=storageSafeFile_(r.id,r.max);if(!new RegExp(r.mime).test(f.getMimeType()))throw Error('Format file tidak sesuai.');const hash=posmBundleHash_(f),copies=folder.getFilesByName('asset-'+r.id);const copy=copies.hasNext()?storagePrivate_(copies.next()):storagePrivate_(f.makeCopy('asset-'+r.id,folder));if(copies.hasNext()||posmBundleHash_(copy)!==hash)throw Error('Salinan tidak konsisten.');entry={sourceId:r.id,copyId:copy.getId(),bytes:copy.getSize(),sha256:hash};posmIncrementWrite_(folder,name,entry);}
   state.cursor++;state.bytes+=entry.bytes;posmIncrementWrite_(folder,'checkpoint.json',state);
  }if(state.cursor===plan.refs.length){folder.setDescription('POSM_INCREMENT_COMPLETE');state.status='COMPLETE';posmIncrementWrite_(folder,'checkpoint.json',state);}}
  catch(e){state.status='PAUSED';state.error='Batch gagal pada indeks '+state.cursor+'. Periksa file dan izin Drive.';posmIncrementWrite_(folder,'checkpoint.json',state);}
 }
 if(action==='incrementVerify'){const i=Number(input);if(!Number.isInteger(i)||i<0||i>=state.cursor)throw Error('Indeks verifikasi tidak valid.');const e=posmIncrementRead_(folder,'entry-'+i+'.json').data;return {verified:posmBundleHash_(storageUnder_(DriveApp.getFileById(e.copyId),folder.getId()))===e.sha256,index:i};}
 return Object.assign(posmIncrementProgress_(state,plan.refs.length),{folder:folder.getId(),database:plan.database,auto:p.getProperty('POSM_INCREMENT_AUTO')==='1'});
}
function posmIncrementTick_(){const p=PropertiesService.getScriptProperties();if(p.getProperty('POSM_INCREMENT_AUTO')!=='1')return;auditLock_(()=>{const s=posmIncrementAdmin_('incrementStatus');if(s.status==='RUNNING')posmIncrementAdmin_('incrementStep');else if((s.status==='NONE'||s.status==='COMPLETE')&&p.getProperty('POSM_BUNDLE_SCHEDULE')==='1'){const now=new Date(),day=Utilities.formatDate(now,'Asia/Jakarta','yyyy-MM-dd');if(posmBackupDue_(posmBackupPolicyRead_(),now)&&p.getProperty('POSM_BUNDLE_LAST_DAY')!==day){p.setProperty('POSM_BUNDLE_LAST_DAY',day);posmIncrementAdmin_('incrementStart');}}});}

// v23.21.7.6.2 - read-only bounded bundle monitoring.
function posmBundleEntryCheck_(entry,ref){
 if(!entry||entry.sourceId!==ref||typeof entry.copyId!=='string'||!entry.copyId||!Number.isSafeInteger(entry.bytes)||entry.bytes<0||! /^[A-Za-z0-9+/]{43}=$/.test(entry.sha256))throw Error('Metadata file tidak valid.');
}
function posmBundleMonitor_(action,input){
 const root=posmBackupFolder_(),start=Date.now();
 if(action==='bundleHistory'){
  const it=root.getFolders(),rows=[];let scanned=0;while(it.hasNext()&&scanned<200&&Date.now()-start<15000){const f=it.next();scanned++;try{storagePrivate_(f);const desc=f.getDescription();if(!/^POSM_(INCREMENT|BUNDLE)_(COMPLETE|INCOMPLETE)(:|$)/.test(desc))continue;rows.push({id:f.getId(),name:f.getName(),status:desc.split(':')[0],createdAt:f.getDateCreated().toISOString()});}catch(e){}}
  rows.sort((a,b)=>b.createdAt.localeCompare(a.createdAt));return {rows:rows.slice(0,50),scanned,partial:it.hasNext()||rows.length>50};
 }
 const d=input||{},folder=storageUnder_(DriveApp.getFolderById(storageNormalizeId_(d.id)),root.getId()),desc=folder.getDescription();
 if(desc!=='POSM_INCREMENT_COMPLETE')throw Error('Audit ini hanya untuk bundel bertahap selesai.');
 const plan=posmIncrementRead_(folder,'plan.json').data,state=posmIncrementRead_(folder,'checkpoint.json').data;
 if(!Array.isArray(plan.refs)||plan.refs.length>5000||state.status!=='COMPLETE'||state.cursor!==plan.refs.length||new Set(plan.refs.map(r=>r.id)).size!==plan.refs.length)throw Error('Plan atau checkpoint tidak valid.');
 const offset=Number(d.offset);if(!Number.isSafeInteger(offset)||offset<0||offset>plan.refs.length)throw Error('Offset tidak valid.');
 const cfg=posmIncrementRead_(folder,'config.json');if(!cfg||!cfg.data||typeof cfg.data!=='object'||Array.isArray(cfg.data))throw Error('Konfigurasi tidak valid.');
 let db=null;if(offset===0){db=posmBackupValidate_(plan.database);if(!db.checksumVerified)throw Error('Database tanpa checksum.');}
 let next=offset,bytes=0;const batchStart=Date.now();for(;next<plan.refs.length&&next<offset+3&&Date.now()-batchStart<20000;next++){
  const ref=plan.refs[next],entry=posmIncrementRead_(folder,'entry-'+next+'.json').data;posmBundleEntryCheck_(entry,ref.id);
  const copy=storageUnder_(DriveApp.getFileById(entry.copyId),folder.getId());if(copy.getName()!=='asset-'+ref.id||copy.getSize()!==entry.bytes||!new RegExp(ref.mime).test(copy.getMimeType())||posmBundleHash_(copy)!==entry.sha256)throw Error('Integritas file gagal pada indeks '+next);bytes+=entry.bytes;
 }
 return {next,total:plan.refs.length,bytes,databaseVerified:!!db,finished:next===plan.refs.length};
}

// v23.21.7.6.3 - persistent audit and opt-in bundle scheduling.
function posmAuditAdvance_(state,batch){
 if(!Number.isSafeInteger(state.next)||state.next<0||!Number.isSafeInteger(state.bytes)||state.bytes<0||!Number.isSafeInteger(batch.next)||!Number.isSafeInteger(batch.total)||batch.next<state.next||batch.next>batch.total||batch.next-state.next>3||!Number.isSafeInteger(batch.bytes)||batch.bytes<0||!Number.isSafeInteger(state.bytes+batch.bytes)||batch.finished!==(batch.next===batch.total)||(!state.databaseVerified&&!batch.databaseVerified))throw Error('Checkpoint audit tidak valid.');
 return {next:batch.next,total:batch.total,bytes:state.bytes+batch.bytes,databaseVerified:true,status:batch.finished?'COMPLETE':'RUNNING',updatedAt:new Date().toISOString()};
}
function posmBackupAdvanced_(action,input){
 const p=PropertiesService.getScriptProperties();
 if(action==='bundleAutomation'){if(typeof input==='boolean'){if(input){posmBackupFolder_();posmIncrementAdmin_('incrementSchedule',true);}p.setProperty('POSM_BUNDLE_SCHEDULE',input?'1':'0');}return {enabled:p.getProperty('POSM_BUNDLE_SCHEDULE')==='1',lastDay:p.getProperty('POSM_BUNDLE_LAST_DAY')||''};}
 if(action==='bundleCapacity'){return {used:DriveApp.getStorageUsed(),limit:DriveApp.getStorageLimit()};}
 const root=posmBackupFolder_(),folder=storageUnder_(DriveApp.getFolderById(storageNormalizeId_(input)),root.getId());
 if(folder.getDescription()!=='POSM_INCREMENT_COMPLETE')throw Error('Bundel belum lengkap.');
 const old=posmIncrementRead_(folder,'audit-state.json'),initial={next:0,bytes:0,databaseVerified:false,status:'RUNNING'};
 if(action==='persistentAuditReset'){posmIncrementWrite_(folder,'audit-state.json',initial);return initial;}
 const state=old?old.data:initial;if(state.status==='COMPLETE')return state;
 try{const batch=posmBundleMonitor_('bundleAudit',{id:folder.getId(),offset:state.next});const result=posmAuditAdvance_(state,batch);posmIncrementWrite_(folder,'audit-state.json',result);return result;}
 catch(e){const failed=Object.assign({},state,{status:'PAUSED',updatedAt:new Date().toISOString(),error:'Audit gagal. Periksa integritas bundel.'});posmIncrementWrite_(folder,'audit-state.json',failed);return failed;}
}

// v23.21.7.7 - isolated database recovery rehearsal; never switches live database.
function posmRecoveryGate_(audit,live,source){
 if(!live||!source||live===source||!audit||audit.readyForTest!==true||!audit.validation||audit.validation.checksumVerified!==true||!audit.financial||audit.financial.issueCount!==0)throw Error('Backup belum memenuhi syarat simulasi pemulihan.');
}
function posmRecoveryDrill_(id){
 const p=PropertiesService.getScriptProperties(),live=p.getProperty('SPREADSHEET_ID'),audit=posmRecoveryCheck_(id);
 posmRecoveryGate_(audit,live,id);
 const root=posmBackupFolder_(),source=storagePrivate_(DriveApp.getFileById(id)),expected=posmBackupDigest_(SpreadsheetApp.openById(id));
 const folder=storagePrivate_(root.createFolder('POSM-RECOVERY-TEST-'+Utilities.getUuid()));
 folder.setDescription('POSM_RECOVERY_TEST_INCOMPLETE');
 const copy=storagePrivate_(source.makeCopy('DATABASE-TEST-ONLY',folder)),copyId=copy.getId();
 if(copyId===live||copyId===id)throw Error('ID salinan tidak terisolasi.');
 const book=SpreadsheetApp.openById(copyId);
 if(!posmBackupCompare_(posmBackupShape_(SpreadsheetApp.openById(id)),posmBackupShape_(book))||posmBackupDigest_(book)!==expected)throw Error('Salinan pemulihan tidak konsisten.');
 const financial=cashIntegrityScan_(...['TEAMS','BILLS','PAYMENT_ORDERS','PAYMENTS','INCOME','EXPENSES'].map(n=>posmRecoveryRows_(book,n)));
 if(financial.issueCount!==0||p.getProperty('SPREADSHEET_ID')!==live)throw Error('Validasi pemulihan gagal.');
 const result={status:'DATABASE_COPY_VERIFIED',copyId,sourceId:id,folderId:folder.getId(),checked:financial.checked,issueCount:financial.issueCount,liveUnchanged:true,createdAt:new Date().toISOString()};
 posmIncrementWrite_(folder,'recovery-report.json',result);folder.setDescription('POSM_RECOVERY_TEST_VERIFIED');return result;
}

// v23.21.7.7.2: read-only recovery preflight; no production writes.
function posmRecoveryRefList_(book,config){
 const refs=[];const add=(id,category,label)=>{if(!/^[A-Za-z0-9_-]{10,200}$/.test(String(id)))throw Error('ID referensi tidak valid: '+label);refs.push({id,category,label});};
 const image=(v,c,l)=>{if(typeof v==='string'&&v.startsWith('driveimg:'))add(v.slice(9),c,l);};
 const cats={Items:'03_POSM_MASTER',Assets:'04_INVENTARIS_MASTER',Asset_Transactions:'04_INVENTARIS_MUTASI',Audit_Responses:'05_AUDIT_LEGACY',Transactions:'03_POSM_MUTASI'};
 for(const t of Object.keys(cats)){const sh=book.getSheetByName(t);if(!sh)throw Error('Sheet tidak tersedia: '+t);const rows=sh.getDataRange().getValues();for(const col of storageColumns_(t)){const c=rows[0].indexOf(col);if(c<0)throw Error('Kolom tidak tersedia: '+t+'/'+col);for(let i=1;i<rows.length;i++)image(rows[i][c],cats[t],t+'/'+col+'/'+(i+1));}}
 for(const [t,h,c,field] of [['CASH_EXPENSES','ID','07_KAS_BUKTI','receipt'],['INVENTORY_CHECK_PHOTOS','ID','05_PENGECEKAN_INVENTARIS','fileId'],['DOCUMENT_LOG','TemplateCenterID','06_DOKUMEN','pdfId']]){const sh=book.getSheetByName(t);if(!sh)throw Error('Sheet tidak tersedia: '+t);const rows=sh.getDataRange().getValues();if(rows[0][0]!==h||rows[0][1]!=='JSON')throw Error('Header tidak valid: '+t);for(let i=1;i<rows.length;i++){if(!rows[i][0])continue;const obj=JSON.parse(rows[i][1]);const id=field==='receipt'?obj.receipt&&obj.receipt.fileId:obj[field];if(id)add(id,c,t+'/'+(i+1));}}
 image(config.POSM_BRANDING_LOGO,'01_BRANDING','POSM_BRANDING_LOGO');return refs;
}
function posmRecoveryCoverage_(refs,entries){
 const ids=new Set();for(const e of entries){if(!e||!/^[A-Za-z0-9_-]{10,200}$/.test(String(e.sourceId))||ids.has(e.sourceId))throw Error('Metadata duplikat atau tidak valid.');ids.add(e.sourceId);}
 const missing=refs.filter(r=>!ids.has(r.id));const used=new Set(refs.map(r=>r.id));const extra=entries.filter(e=>!used.has(e.sourceId));const categories={};for(const r of refs)categories[r.category]=(categories[r.category]||0)+1;
 return {references:refs.length,unique:used.size,missing:missing.length,extra:extra.length,missingDetails:missing.slice(0,50),categories,covered:missing.length===0};
}
function posmRecoveryPlan_(id){
 const root=posmBackupFolder_(),folder=storageUnder_(DriveApp.getFolderById(id),root.getId()),desc=folder.getDescription();let database,config,entries;
 if(desc==='POSM_INCREMENT_COMPLETE'){const plan=posmIncrementRead_(folder,'plan.json').data,state=posmIncrementRead_(folder,'checkpoint.json').data;if(!Array.isArray(plan.refs)||plan.refs.length>5000||state.status!=='COMPLETE'||state.cursor!==plan.refs.length)throw Error('Bundel belum lengkap.');database=plan.database;config=posmIncrementRead_(folder,'config.json').data;entries=plan.refs.map(r=>({sourceId:r.id}));}
 else if(desc.startsWith('POSM_BUNDLE_COMPLETE:')){const mf=storageUnder_(DriveApp.getFileById(desc.slice('POSM_BUNDLE_COMPLETE:'.length)),folder.getId()),m=JSON.parse(mf.getBlob().getDataAsString());if(m.kind!=='POSM_BUNDLE_V1'||!Array.isArray(m.files)||m.files.length>40)throw Error('Manifest tidak valid.');database=m.database;entries=m.files;const cf=storageUnder_(DriveApp.getFileById(m.config.id),folder.getId());if(posmBundleHash_(cf)!==m.config.sha256)throw Error('Checksum konfigurasi gagal.');config=JSON.parse(cf.getBlob().getDataAsString());}
 else throw Error('Bundel belum lengkap atau format tidak dikenal.');
 if(!config||typeof config!=='object'||Array.isArray(config))throw Error('Konfigurasi tidak valid.');const live=PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');if(!live||database===live)throw Error('Database sumber tidak terisolasi.');posmRecoveryGate_(posmRecoveryCheck_(database),live,database);
 return Object.assign({status:'PREFLIGHT_ONLY',database,folder:id,filesVerified:false},posmRecoveryCoverage_(posmRecoveryRefList_(SpreadsheetApp.openById(database),config),entries));
}

// v23.21.7.7.3: isolated file recovery, no reference writes.
function posmRecoveryTargets_(refs){
 const allowed=['01_BRANDING','03_POSM_MASTER','04_INVENTARIS_MASTER','04_INVENTARIS_MUTASI','05_AUDIT_LEGACY','03_POSM_MUTASI','07_KAS_BUKTI','05_PENGECEKAN_INVENTARIS','06_DOKUMEN'];
 const out=[],seen=new Set();for(const r of refs){if(!/^[A-Za-z0-9_-]{10,200}$/.test(r.id)||!allowed.includes(r.category))throw Error('Target recovery tidak valid.');const k=r.category+'/'+r.id;if(!seen.has(k)){seen.add(k);out.push({id:r.id,category:r.category});}}if(out.length>5000)throw Error('Batas 5000 target recovery.');return out;
}
function posmRecoveryFileCheck_(entry,id,file,category){
 posmBundleEntryCheck_(entry,id);const pdf=category==='06_DOKUMEN',mime=file.getMimeType();
 if(entry.bytes>(pdf?5242880:3145728)||file.getSize()!==entry.bytes||!(pdf?mime==='application/pdf':/^image\/(jpeg|png|webp)$/.test(mime))||posmBundleHash_(file)!==entry.sha256)throw Error('Integritas file recovery gagal.');
}
// Isolated file recovery; no production reference or configuration writes.
function posmFileRecoveryCursor_(state,total){
 if(!state||!Number.isSafeInteger(state.cursor)||state.cursor<0||state.cursor>total||!['RUNNING','PAUSED','FILES_COPIED'].includes(state.status)||state.status==='FILES_COPIED'&&state.cursor!==total)throw Error('Checkpoint recovery tidak valid.');
 return state.cursor;
}
function posmFileRecoveryCheck_(file,entry){
 if(file.getSize()!==entry.bytes||posmBundleHash_(file)!==entry.sha256||(entry.mime&&file.getMimeType()!==entry.mime))throw Error('Integritas file recovery gagal.');
}
function posmFileRecovery_(action,input){
 const root=posmBackupFolder_(),p=PropertiesService.getScriptProperties(),live=p.getProperty('SPREADSHEET_ID'),key='POSM_FILE_RECOVERY_FOLDER';
 if(!live)throw Error('Database aktif belum dikonfigurasi.');
 let id=p.getProperty(key),folder=id?storageUnder_(DriveApp.getFolderById(id),root.getId()):null;
 let state=folder?posmIncrementRead_(folder,'file-recovery-state.json').data:null;
 if(action==='fileRecoveryStart'){
  if(state&&state.status!=='FILES_COPIED')throw Error('Lanjutkan recovery aktif.');
  const sourceId=storageNormalizeId_(input),pre=posmRecoveryPlan_(sourceId);if(!pre.covered)throw Error('Referensi tidak lengkap.');
  const source=storageUnder_(DriveApp.getFolderById(sourceId),root.getId()),desc=source.getDescription();
  let refs,config,manual=null;
  if(desc==='POSM_INCREMENT_COMPLETE'){refs=posmIncrementRead_(source,'plan.json').data.refs.map(r=>r.id);config=posmIncrementRead_(source,'config.json').data;}
  else {const m=JSON.parse(storageUnder_(DriveApp.getFileById(desc.slice('POSM_BUNDLE_COMPLETE:'.length)),sourceId).getBlob().getDataAsString());manual=m.files;refs=manual.map(r=>r.sourceId);config=JSON.parse(storageUnder_(DriveApp.getFileById(m.config.id),sourceId).getBlob().getDataAsString());}
  const categories={};for(const r of posmRecoveryRefList_(SpreadsheetApp.openById(pre.database),config)){if(!categories[r.id])categories[r.id]=[];if(!categories[r.id].includes(r.category))categories[r.id].push(r.category);}
  folder=storagePrivate_(root.createFolder('POSM-FILE-RECOVERY-'+Utilities.getUuid()));id=folder.getId();folder.setDescription('POSM_FILE_RECOVERY_INCOMPLETE');
  posmIncrementWrite_(folder,'file-recovery-plan.json',{sourceId,desc,database:pre.database,live,refs,manual,categories});
  state={status:'RUNNING',cursor:0,bytes:0,error:''};posmIncrementWrite_(folder,'file-recovery-state.json',state);p.setProperty(key,id);
 }
 if(!folder)return {status:'NONE',done:0,total:0,percent:0};
 const plan=posmIncrementRead_(folder,'file-recovery-plan.json').data;
 if(plan.live!==live||plan.database===live||!Array.isArray(plan.refs)||plan.refs.length>5000||new Set(plan.refs).size!==plan.refs.length)throw Error('Plan recovery tidak valid.');
 posmFileRecoveryCursor_(state,plan.refs.length);
 if(action==='fileRecoveryStep')posmRecoverySourceMatch_(plan.sourceId,input);
 if(action==='fileRecoveryStep'&&state.status!=='FILES_COPIED'){
  const source=storageUnder_(DriveApp.getFolderById(plan.sourceId),root.getId());if(source.getDescription()!==plan.desc)throw Error('Bundel sumber berubah.');
  const start=Date.now();state.status='RUNNING';state.error='';
  try{for(let n=0;n<3&&state.cursor<plan.refs.length&&Date.now()-start<20000;n++){
   const i=state.cursor,ref=plan.refs[i],entry=plan.manual?plan.manual[i]:posmIncrementRead_(source,'entry-'+i+'.json').data;
   posmBundleEntryCheck_(entry,ref);const original=storageUnder_(DriveApp.getFileById(entry.copyId),source.getId());posmFileRecoveryCheck_(original,entry);
   const cats=plan.categories[ref]||['UNREFERENCED'],mapped=[];
   for(const cat of cats){if(!/^[A-Z0-9_]+$/.test(cat))throw Error('Kategori tidak valid.');const dirs=folder.getFoldersByName(cat),dir=dirs.hasNext()?storagePrivate_(dirs.next()):storagePrivate_(folder.createFolder(cat));if(dirs.hasNext())throw Error('Kategori ambigu.');const name='asset-'+ref,files=dir.getFilesByName(name),copy=files.hasNext()?storagePrivate_(files.next()):storagePrivate_(original.makeCopy(name,dir));if(files.hasNext()||copy.getId()===entry.copyId||copy.getId()===ref)throw Error('Salinan ambigu.');storageUnder_(copy,folder.getId(),cat);posmFileRecoveryCheck_(copy,entry);mapped.push({category:cat,id:copy.getId()});}
   posmIncrementWrite_(folder,'mapping-'+i+'.json',{sourceId:ref,sha256:entry.sha256,bytes:entry.bytes,targets:mapped});state.cursor++;state.bytes+=entry.bytes;posmIncrementWrite_(folder,'file-recovery-state.json',state);
  }if(state.cursor===plan.refs.length){state.status='FILES_COPIED';posmIncrementWrite_(folder,'file-recovery-state.json',state);folder.setDescription('POSM_FILE_RECOVERY_COPIED');}}
  catch(e){state.status='PAUSED';state.error='Recovery berhenti pada indeks '+state.cursor+': '+String(e.message||e).slice(0,200);posmIncrementWrite_(folder,'file-recovery-state.json',state);}
 }
 return {sourceId:plan.sourceId,status:state.status,done:state.cursor,total:plan.refs.length,percent:plan.refs.length?Math.floor(state.cursor*100/plan.refs.length):100,bytes:state.bytes,error:state.error,folder:id,remapped:false};
}

// v23.21.7.7.4: bounded, isolated reference remapping.
function posmRemapValue_(value,category,map,image){
 if(image&&(typeof value!=='string'||!value.startsWith('driveimg:')))return value;
 if(!value)return value;
 const id=image?value.slice(9):value,key=category+'/'+id;
 if(!map.has(key))throw Error('Referensi recovery tidak tersedia: '+category);
 return (image?'driveimg:':'')+map.get(key);
}
function posmRemapEdits_(book,config,map){
 const edits=[],cats={Items:'03_POSM_MASTER',Assets:'04_INVENTARIS_MASTER',Asset_Transactions:'04_INVENTARIS_MUTASI',Audit_Responses:'05_AUDIT_LEGACY',Transactions:'03_POSM_MUTASI'};
 const add=(sh,r,c,old,value)=>{if(old!==value){if(sh.getRange(r,c).getFormula())throw Error('Referensi formula tidak didukung.');edits.push({sheet:sh.getName(),r,c,old,value});}};
 for(const t of Object.keys(cats)){const sh=book.getSheetByName(t),rows=sh.getDataRange().getValues();for(const col of storageColumns_(t)){const c=rows[0].indexOf(col);if(c<0)throw Error('Kolom tidak tersedia.');for(let i=1;i<rows.length;i++)add(sh,i+1,c+1,rows[i][c],posmRemapValue_(rows[i][c],cats[t],map,true));}}
 for(const [t,cat,field] of [['CASH_EXPENSES','07_KAS_BUKTI','receipt'],['INVENTORY_CHECK_PHOTOS','05_PENGECEKAN_INVENTARIS','fileId'],['DOCUMENT_LOG','06_DOKUMEN','pdfId']]){const sh=book.getSheetByName(t),rows=sh.getDataRange().getValues();for(let i=1;i<rows.length;i++){if(!rows[i][0])continue;const obj=JSON.parse(rows[i][1]),target=field==='receipt'?obj.receipt:obj,k=field==='receipt'?'fileId':field;if(!target||!target[k])continue;target[k]=posmRemapValue_(target[k],cat,map,false);add(sh,i+1,2,rows[i][1],JSON.stringify(obj));}}
 const branding=posmRemapValue_(config.POSM_BRANDING_LOGO,'01_BRANDING',map,true);
 return {edits,branding};
}
function posmRecoverySourceMatch_(sourceId,input){if(!sourceId||String(input||'').trim()!==sourceId)throw Error('Bundel pilihan berbeda dari recovery aktif. Periksa status recovery.');return true;}
function posmReferenceRemap_(input){
 const start=Date.now(),p=PropertiesService.getScriptProperties(),live=p.getProperty('SPREADSHEET_ID'),root=posmBackupFolder_(),id=p.getProperty('POSM_FILE_RECOVERY_FOLDER');
 if(!live||!id)throw Error('Recovery belum tersedia.');
 const folder=storageUnder_(DriveApp.getFolderById(id),root.getId()),plan=posmIncrementRead_(folder,'file-recovery-plan.json').data,state=posmIncrementRead_(folder,'file-recovery-state.json').data;
 posmRecoverySourceMatch_(plan.sourceId,input);
 if(plan.live!==live||plan.database===live||state.status!=='FILES_COPIED'||folder.getDescription()!=='POSM_FILE_RECOVERY_COPIED')throw Error('Recovery belum lengkap atau database aktif berubah.');
 posmFileRecoveryCursor_(state,plan.refs.length);
 if(plan.refs.length>40)throw Error('Preview remapping dibatasi 40 file unik.');
 const source=storageUnder_(DriveApp.getFolderById(plan.sourceId),root.getId());if(source.getDescription()!==plan.desc)throw Error('Bundel berubah.');
 const pre=posmRecoveryPlan_(plan.sourceId);if(!pre.covered||pre.database!==plan.database)throw Error('Preflight gagal.');
 const manifest=plan.desc==='POSM_INCREMENT_COMPLETE'?null:JSON.parse(storageUnder_(DriveApp.getFileById(plan.desc.slice('POSM_BUNDLE_COMPLETE:'.length)),source.getId()).getBlob().getDataAsString());
 const config=manifest?JSON.parse(storageUnder_(DriveApp.getFileById(manifest.config.id),source.getId()).getBlob().getDataAsString()):posmIncrementRead_(source,'config.json').data;
 const book=SpreadsheetApp.openById(plan.database),refs=posmRecoveryRefList_(book,config),targets=posmRecoveryTargets_(refs),needed=new Set(targets.map(t=>t.category+'/'+t.id)),map=new Map(),newIds=new Set();
 if(targets.length>60||refs.length>200)throw Error('Preview dibatasi 60 target dan 200 referensi.');
 for(let i=0;i<plan.refs.length;i++){if(Date.now()-start>120000)throw Error('Batas waktu remapping.');const ref=plan.refs[i],entry=manifest?manifest.files[i]:posmIncrementRead_(source,'entry-'+i+'.json').data,m=posmIncrementRead_(folder,'mapping-'+i+'.json').data;posmBundleEntryCheck_(entry,ref);if(m.sourceId!==ref||m.sha256!==entry.sha256||m.bytes!==entry.bytes||!Array.isArray(m.targets))throw Error('Mapping tidak konsisten.');for(const t of m.targets){const k=t.category+'/'+ref;if(!needed.has(k))continue;if(map.has(k)||newIds.has(t.id)||t.id===ref||t.id===entry.copyId||plan.refs.includes(t.id))throw Error('Mapping ambigu.');const f=storageUnder_(DriveApp.getFileById(t.id),folder.getId(),t.category);posmRecoveryFileCheck_(entry,ref,f,t.category);map.set(k,t.id);newIds.add(t.id);}}
 if(map.size!==needed.size)throw Error('Mapping belum lengkap.');
 const result=posmRemapEdits_(book,config,map),expected=posmBackupDigest_(book);
 if(Date.now()-start>150000||p.getProperty('SPREADSHEET_ID')!==live)throw Error('Batas waktu atau database aktif berubah.');
 const out=storagePrivate_(folder.createFolder('REMAP-TEST-'+Utilities.getUuid()));out.setDescription('POSM_REMAP_INCOMPLETE');
 const copy=storagePrivate_(storagePrivate_(DriveApp.getFileById(plan.database)).makeCopy('DATABASE-REMAPPED-TEST',out)),copyId=copy.getId();if(copyId===live||copyId===plan.database)throw Error('Salinan tidak terisolasi.');storageUnder_(copy,out.getId());
 const dest=SpreadsheetApp.openById(copyId);if(posmBackupDigest_(dest)!==expected)throw Error('Checksum salinan berbeda.');
 for(const e of result.edits){if(Date.now()-start>240000||p.getProperty('SPREADSHEET_ID')!==live)throw Error('Remapping dihentikan.');const cell=dest.getSheetByName(e.sheet).getRange(e.r,e.c);if(cell.getFormula()||cell.getValue()!==e.old)throw Error('Sel berubah.');cell.setValue(e.value);}
 SpreadsheetApp.flush();for(const e of result.edits)if(dest.getSheetByName(e.sheet).getRange(e.r,e.c).getValue()!==e.value)throw Error('Verifikasi sel gagal.');
 const recoveredConfig={POSM_STORAGE_ROOT:folder.getId()};if(result.branding!==undefined)recoveredConfig.POSM_BRANDING_LOGO=result.branding;
 const after=posmRecoveryRefList_(dest,recoveredConfig),expectedRefs=refs.map(r=>({id:map.get(r.category+'/'+r.id),category:r.category,label:r.label}));if(JSON.stringify(after)!==JSON.stringify(expectedRefs))throw Error('Audit referensi gagal.');
 const financial=cashIntegrityScan_(...['TEAMS','BILLS','PAYMENT_ORDERS','PAYMENTS','INCOME','EXPENSES'].map(n=>posmRecoveryRows_(dest,n)));if(financial.issueCount||p.getProperty('SPREADSHEET_ID')!==live)throw Error('Audit akhir gagal.');
 posmIncrementWrite_(out,'recovery-config.json',recoveredConfig);const report={status:'REMAPPED_TEST_ONLY',copyId,folder:out.getId(),storageRoot:folder.getId(),references:after.length,cells:result.edits.length,liveUnchanged:true};posmIncrementWrite_(out,'remap-report.json',report);out.setDescription('POSM_REMAP_VERIFIED');return report;
}

function cashBillName_(v){const n=typeof v==='string'?v.trim():'';if(!n||n.length>100||/[\x00-\x1f\x7f]/.test(n))throw Error('Nama uang kas tidak valid.');return n;}

function cashBillNames_(settings,bills){
 const map=new Map(),key=(t,n)=>JSON.stringify([t,n.trim().toLowerCase()]);
 const add=(team,name)=>{if(typeof name==='string'&&name.trim())map.set(key(team,name),{team,name:name.trim()});};
 bills.forEach(b=>add(b.team,b.title));
 settings.forEach(x=>{if(x.kind==='BILL_NAME')add(x.team,x.name);if(x.kind==='BILL_NAME_EVENT'){if(x.old)map.delete(key(x.team,x.old));if(x.name)add(x.team,x.name);}});
 return [...map.values()];
}

function cashIncomeCategories_(settings,teams){
 const defaults=['LAINNYA','DONASI','KEGIATAN','OPERASIONAL','PERLENGKAPAN'];
 return cashBillNames_(settings.filter(x=>x.kind==='INCOME_CATEGORY_EVENT').map(x=>({...x,kind:'BILL_NAME_EVENT'})),teams.flatMap(t=>defaults.map(title=>({team:t.id,title})))).filter(x=>teams.some(t=>t.id===x.team));
}

// Operational control: independent of RBAC.
const MODULE_KEYS_ = ["request", "request_form", "request_list", "return", "return_form", "return_list", "mutasi", "items", "stock", "opname", "request_approval", "assets_master", "assets_mutasi", "cek_inventaris", "sales_kpi", "kpi_target_input", "kpi_target_edit", "kpi_actual_input", "kpi_actual_edit", "kpi_products", "bulk_target", "upload_excel", "reports", "cash_group", "ic_group"];
function moduleRules_(){const raw=PropertiesService.getScriptProperties().getProperty('POSM_MODULE_STATUS');return raw?JSON.parse(raw):{};}
function moduleParents_(key){const p={request_form:'request',request_list:'request',request_approval:'request',return_form:'return',return_list:'return',bulk_target:'sales_kpi',upload_excel:'sales_kpi',kpi_target_input:'sales_kpi',kpi_target_edit:'sales_kpi',kpi_actual_input:'sales_kpi',kpi_actual_edit:'sales_kpi',kpi_products:'sales_kpi',laporan:'reports'};return [key,p[key],key.startsWith('CASH_')?'cash_group':key.startsWith('INVENTORY_CHECK_')?'ic_group':null].filter(Boolean);}
function moduleBlocked_(u,key,write,rules,now=Date.now()){rules=rules||moduleRules_();const norm=v=>String(v||'').trim().toLowerCase();for(const k of moduleParents_(key)){const r=rules[k];if(!r||r.status==='active'||(r.role&&norm(r.role)!==norm(u.Role)))continue;if((r.start&&now<Date.parse(r.start+'+07:00'))||(r.end&&now>=Date.parse(r.end+'+07:00')))continue;if(r.status==='off'||r.status==='hide'||(write&&r.status==='read'))return r;}return null;}
function moduleGuard_(u,key,write){const r=moduleBlocked_(u,key,write);if(r)throw Error((r.status==='read'?'Mode Hanya Lihat: perubahan data tidak diizinkan. ':'Modul sementara tidak tersedia. ')+(r.message||r.reason||''));}
function moduleStatusRpc(token,action,d){const u=resumePosm(token);if(action==='effective'||action==='navigation'){const out={};const rules=moduleRules_();const now=Date.now();for(const k of [...MODULE_KEYS_,"laporan",...Object.keys(rules)]){const r=moduleBlocked_(u,k,false,rules,now)||moduleBlocked_(u,k,true,rules,now);if(r)out[k]=r;}if(action==='navigation'){let ttl=15000;for(const r of Object.values(rules)){for(const key of ['start','end']){const t=Date.parse(r[key]+'+07:00');if(t>now)ttl=Math.min(ttl,t-now);}}return {rules:out,ttl};}return out;}if(u.Role!=='Admin Utama')throw Error('Khusus Admin Utama');if(action==='list')return moduleRules_();if(action==='history'){const sh=getDatabase_().getSheetByName('Module_Status_History');return sh?sh.getDataRange().getDisplayValues().slice(1).slice(-50).reverse():[];}if(action!=='save')throw Error('Aksi tidak valid');return auditLock_(()=>{if(!d||!MODULE_KEYS_.includes(d.key)||!['active','read','off','hide'].includes(d.status))throw Error('Status tidak valid');const r={status:d.status,role:String(d.role||'').slice(0,80),reason:String(d.reason||'').slice(0,150),message:String(d.message||'').slice(0,500),start:String(d.start||''),end:String(d.end||'')};for(const k of ['start','end'])if(r[k]&&(!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(r[k])||!Number.isFinite(Date.parse(r[k]+'+07:00'))||new Date(Date.parse(r[k]+'+07:00')+25200000).toISOString().slice(0,16)!==r[k]))throw Error('Jadwal tidak valid');if(r.start&&r.end&&r.start>=r.end)throw Error('Jadwal selesai harus setelah mulai');if(r.status!=='active'&&!r.reason.trim())throw Error('Alasan wajib diisi');const rules=moduleRules_(),before=rules[d.key]||null; if(r.status==='active')delete rules[d.key];else rules[d.key]=r;const raw=JSON.stringify(rules);if(Utilities.newBlob(raw).getBytes().length>8500)throw Error('Konfigurasi terlalu besar');const sh=auditSheet_('Module_Status_History',['Waktu','Admin','Modul','Sebelum','Sesudah']);sh.appendRow([new Date(),u.ID,d.key,JSON.stringify(before),JSON.stringify(r)]);PropertiesService.getScriptProperties().setProperty('POSM_MODULE_STATUS',raw);return rules;});}

// Account activation control. Existing blank status is active.
function setPosmAccountStatus(token,id,active,reason){
  auditLock_(()=>{
    const actor=resumePosm(token);
    if(actor.Role!=='Admin Utama')throw Error('Khusus Admin Utama.');
    if(typeof active!=='boolean')throw Error('Status tidak valid.');
    id=String(id||''); reason=String(reason||'').trim();
    if(!reason||reason.length>500)throw Error('Alasan wajib diisi (maksimal 500 karakter).');
    const target=posmUsers_().find(u=>u.ID===id);
    if(!target)throw Error('Akun tidak ditemukan.');
    if(id===actor.ID)throw Error('Tidak dapat mengubah status akun sendiri.');
    const sheet=checkAndCreateSheet_('Users');
    ['Status','AccountStatusReason','AccountStatusAt','AccountStatusBy'].forEach(c=>ensureColumn_(sheet,c));
    const old=icActive_(target);
    const patch={Status:active?'AKTIF':'NONAKTIF',AccountStatusReason:reason,AccountStatusAt:new Date().toISOString(),AccountStatusBy:actor.ID};
    if(Object.prototype.hasOwnProperty.call(target,'Active'))patch.Active=active?'TRUE':'FALSE';
    updateRow_('Users',id,patch); SpreadsheetApp.flush();
    posmRevokeSessions_(id,'');
    auditAppend_(actor,'activity',{module:'Akun pengguna',action:active?'Aktifkan akun':'Nonaktifkan akun',object:id,subject:id,before:old?'AKTIF':'NONAKTIF',after:patch.Status,reason},'Berhasil');
  });
  return getAllData(token);
}

// Admin reset: persist first, notify outside the script lock; never log credentials.
function adminResetPosmPassword(token,id,password){
  const job=auditLock_(()=>{
    const actor=resumePosm(token);
    if(actor.Role!=='Admin Utama')throw Error('Khusus Admin Utama.');
    moduleGuard_(actor,'users',true);
    posmValidateNewPassword_(password);
    const target=posmUsers_().find(u=>String(u.ID)===String(id));
    if(!target)throw Error('Akun tidak ditemukan.');
    updateRow_('Users',target.ID,{Password:posmPasswordHash_(password)});
    SpreadsheetApp.flush();
    posmRevokeSessions_(target.ID,token);
    CacheService.getScriptCache().remove('RESET:'+target.ID);
    auditAppend_(actor,'activity',{module:'Akun pengguna',action:'Reset password oleh admin',object:target.ID,subject:target.ID},'Berhasil');
    return {phone:target.Phone,username:target.Username,active:icActive_(target)};
  });
  let sent=false, reason='';
  try{
    if(!job.phone)throw Error('Nomor kosong');
    const message='POSMIFY - Reset Password\nUsername: '+job.username+'\nPassword sementara: '+password+'\nPassword Anda telah direset oleh Administrator. Segera ubah password setelah login. Jangan bagikan pesan ini kepada siapa pun.'+(job.active?'':'\nAkun Anda masih nonaktif. Hubungi Administrator.');
    sent=sendWhatsAppMessage_(job.phone,message)===true;
    if(!sent)reason='Provider belum mengonfirmasi permintaan.';
  }catch(e){reason=job.phone?'Pengiriman WA gagal atau belum terkonfirmasi. Periksa nomor, konfigurasi dan log provider.':'Nomor WhatsApp pengguna belum tersedia.';}
  return {reset:true,waSent:sent,reason:reason};
}

// Dedicated navigation RPC: session validation without audit-role lookup.
function posmNavigationStatus(token){
 const u=posmSession_(token,true), rules=moduleRules_(), now=Date.now(), out={};
 for(const k of [...MODULE_KEYS_,"laporan",...Object.keys(rules)]){const r=moduleBlocked_(u,k,false,rules,now)||moduleBlocked_(u,k,true,rules,now);if(r)out[k]=r;}
 let ttl=15000;for(const r of Object.values(rules))for(const k of ["start","end"]){const t=Date.parse(r[k]+"+07:00");if(t>now)ttl=Math.min(ttl,t-now);}
 return JSON.stringify({rules:out,ttl});
}

// Native NotivGo payload is an untrusted hint, never a receipt.
function cashNotivGoWebhook_(v){
 if(typeof v.event_id!=='string'||! /^[A-Za-z0-9_.:-]{1,128}$/.test(v.event_id)||typeof v.order_ref!=='string'||! /^KAS-[A-Za-z0-9-]{1,100}$/.test(v.order_ref)||!['string','number'].includes(typeof v.amount)||! /^\d+(?:\.0+)?$/.test(String(v.amount))||!Number.isSafeInteger(Number(v.amount))||Number(v.amount)<=0||v.direction==='out')return cashGatewayJson_({ok:false});
 return auditLock_(()=>{
 const matches=cashRows_('PAYMENT_ORDERS').filter(o=>o.id===v.order_ref);
 if(matches.length!==1||matches[0].amount!==Number(v.amount))return cashGatewayJson_({ok:false});
 const id='NG_'+v.event_id, old=cashRows_('PAYMENT_LOGS').find(x=>x.id===id);
 if(old)return cashGatewayJson_({ok:old.ref===v.order_ref,duplicate:true});
 const fresh=cashSyncOrderLocked_(v.order_ref);
 if(fresh.status!=='paid')return cashGatewayJson_({ok:false,pending:true});
 cashAdd_('PAYMENT_LOGS',{id,type:'NOTIVGO_HINT',ref:v.order_ref,amount:Number(v.amount),event:'order.paid',at:new Date().toISOString(),status:'PROVIDER_PAID_REVIEW'});SpreadsheetApp.flush();
 return cashGatewayJson_({ok:true,review:true});
 });
}


// POSMIFY 23.22.10.8.32.3-V1 | Vercel transport, original modules and webhook unchanged.
const PV_RPC_SPEC_ = Object.freeze({"addAssetNumbers":{"argc":3,"sessionIndex":2},"adminResetPosmPassword":{"argc":3,"sessionIndex":0},"bulkTargetRpc":{"argc":4,"sessionIndex":0},"cashApprovalConfig":{"argc":3,"sessionIndex":0},"cashApprovalFollowUp":{"argc":2,"sessionIndex":0},"cashApprovalMonitor":{"argc":2,"sessionIndex":0},"cashAutoAdmin":{"argc":3,"sessionIndex":0},"cashDashboard":{"argc":2,"sessionIndex":0},"cashDelegationAdmin":{"argc":3,"sessionIndex":0},"cashEscalationAdmin":{"argc":3,"sessionIndex":0},"cashFinance":{"argc":3,"sessionIndex":0},"cashLedger":{"argc":2,"sessionIndex":0},"cashPayment":{"argc":3,"sessionIndex":0},"cashReconcile":{"argc":3,"sessionIndex":0},"cashRpc":{"argc":3,"sessionIndex":0},"cashWaAdmin":{"argc":3,"sessionIndex":0},"changePosmPassword":{"argc":3,"sessionIndex":0},"deleteData":{"argc":3,"sessionIndex":2},"finishPosmReset":{"argc":3,"sessionIndex":null},"followUpStatus":{"argc":2,"sessionIndex":0},"getAllData":{"argc":1,"sessionIndex":0},"getWamifySettings":{"argc":2,"sessionIndex":1},"inventoryCheckRpc":{"argc":3,"sessionIndex":0},"kpiEndSession":{"argc":1,"sessionIndex":0},"kpiRpc":{"argc":2,"sessionIndex":0},"loginOptions":{"argc":0,"sessionIndex":null},"moduleStatusRpc":{"argc":3,"sessionIndex":0},"posmArchiveQueueAdmin":{"argc":2,"sessionIndex":0},"posmBackupAdmin":{"argc":3,"sessionIndex":0},"posmCatalogImage":{"argc":2,"sessionIndex":0},"posmInteraction":{"argc":1,"sessionIndex":0},"posmLogin":{"argc":2,"sessionIndex":null},"posmNavigationStatus":{"argc":1,"sessionIndex":0},"posmNotivGoAdmin":{"argc":3,"sessionIndex":0},"posmRequestPreview":{"argc":1,"sessionIndex":0},"posmReturnPreview":{"argc":1,"sessionIndex":0},"posmStorageAdmin":{"argc":3,"sessionIndex":0},"posmWamifyDiagnostic":{"argc":4,"sessionIndex":0},"readSystemLog":{"argc":1,"sessionIndex":0},"registerPosm":{"argc":1,"sessionIndex":null},"resetContact":{"argc":1,"sessionIndex":null},"resumePosm":{"argc":1,"sessionIndex":0},"saveData":{"argc":3,"sessionIndex":2},"saveLogRoles":{"argc":2,"sessionIndex":0},"saveRequestBatch":{"argc":2,"sessionIndex":1},"saveStockMovement":{"argc":2,"sessionIndex":0},"saveWamifySettings":{"argc":5,"sessionIndex":1},"sendFollowUp":{"argc":2,"sessionIndex":0},"sendWhatsAppMessage":{"argc":3,"sessionIndex":2},"setPosmAccountStatus":{"argc":4,"sessionIndex":0},"startPosmReset":{"argc":2,"sessionIndex":null},"stockMovementProof":{"argc":2,"sessionIndex":0},"updateConfigBulk":{"argc":2,"sessionIndex":1},"updateData":{"argc":4,"sessionIndex":3},"uploadExcel":{"argc":4,"sessionIndex":0},"uploadRoster":{"argc":3,"sessionIndex":0},"vercelHealth":{"argc":0,"sessionIndex":null}});
const PV_PART_ = 1000000, PV_MAX_CHARS_ = 32000000, PV_MAX_PARTS_ = 40;
const PV_META_PREFIX_ = 'POSM_VERCEL_TRANSFER:', PV_TTL_ = 30*60*1000;
const PV_ROOT_NAME_ = 'POSMIFY_VERCEL_TRANSFERS';
function pvProps_(){return PropertiesService.getScriptProperties();}
function pvJson_(v){return ContentService.createTextOutput(JSON.stringify(v)).setMimeType(ContentService.MimeType.JSON);}
function pvLock_(fn){const lock=LockService.getScriptLock();lock.waitLock(30000);try{return fn();}finally{lock.releaseLock();}}
function pvEqual_(a,b){if(typeof a!=='string'||typeof b!=='string'||a.length!==b.length)return false;let diff=0;for(let i=0;i<a.length;i++)diff|=a.charCodeAt(i)^b.charCodeAt(i);return diff===0;}
function pvMethod_(method){if(typeof method!=='string'||!Object.prototype.hasOwnProperty.call(PV_RPC_SPEC_,method))throw Error('Metode RPC tidak diizinkan.');return PV_RPC_SPEC_[method];}
function pvSession_(token){return {actor:posmSession_(token),owner:Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,token,Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('')};}
function pvArgs_(method,args){
 const spec=pvMethod_(method);
 if(!Array.isArray(args)||args.length>spec.argc)throw Error('Parameter RPC tidak valid.');
 return spec.sessionIndex===null?null:pvSession_(args[spec.sessionIndex]);
}
function pvDispatch_(method,args){
 const endpoints=Object.freeze({
    addAssetNumbers: addAssetNumbers,
    adminResetPosmPassword: adminResetPosmPassword,
    bulkTargetRpc: bulkTargetRpc,
    cashApprovalConfig: cashApprovalConfig,
    cashApprovalFollowUp: cashApprovalFollowUp,
    cashApprovalMonitor: cashApprovalMonitor,
    cashAutoAdmin: cashAutoAdmin,
    cashDashboard: cashDashboard,
    cashDelegationAdmin: cashDelegationAdmin,
    cashEscalationAdmin: cashEscalationAdmin,
    cashFinance: cashFinance,
    cashLedger: cashLedger,
    cashPayment: cashPayment,
    cashReconcile: cashReconcile,
    cashRpc: cashRpc,
    cashWaAdmin: cashWaAdmin,
    changePosmPassword: changePosmPassword,
    deleteData: deleteData,
    finishPosmReset: finishPosmReset,
    followUpStatus: followUpStatus,
    getAllData: getAllData,
    getWamifySettings: getWamifySettings,
    inventoryCheckRpc: inventoryCheckRpc,
    kpiEndSession: kpiEndSession,
    kpiRpc: kpiRpc,
    loginOptions: loginOptions,
    moduleStatusRpc: moduleStatusRpc,
    posmArchiveQueueAdmin: posmArchiveQueueAdmin,
    posmBackupAdmin: posmBackupAdmin,
    posmCatalogImage: posmCatalogImage,
    posmInteraction: posmInteraction,
    posmLogin: posmLogin,
    posmNavigationStatus: posmNavigationStatus,
    posmNotivGoAdmin: posmNotivGoAdmin,
    posmRequestPreview: posmRequestPreview,
    posmReturnPreview: posmReturnPreview,
    posmStorageAdmin: posmStorageAdmin,
    posmWamifyDiagnostic: posmWamifyDiagnostic,
    readSystemLog: readSystemLog,
    registerPosm: registerPosm,
    resetContact: resetContact,
    resumePosm: resumePosm,
    saveData: saveData,
    saveLogRoles: saveLogRoles,
    saveRequestBatch: saveRequestBatch,
    saveStockMovement: saveStockMovement,
    saveWamifySettings: saveWamifySettings,
    sendFollowUp: sendFollowUp,
    sendWhatsAppMessage: sendWhatsAppMessage,
    setPosmAccountStatus: setPosmAccountStatus,
    startPosmReset: startPosmReset,
    stockMovementProof: stockMovementProof,
    updateConfigBulk: updateConfigBulk,
    updateData: updateData,
    uploadExcel: uploadExcel,
    uploadRoster: uploadRoster,
    vercelHealth:function(){return {service:'POSMIFY',transport:'posmify.vercel.v1',version:'23.22.10.8.32.3-V1',transferConfigured:!!pvProps_().getProperty('POSM_VERCEL_TRANSFER_FOLDER_ID')};}
 });
 pvMethod_(method);return endpoints[method].apply(null,args);
}
function pvRoot_(){
 const id=pvProps_().getProperty('POSM_VERCEL_TRANSFER_FOLDER_ID');
 if(!id)throw Error('Folder transfer Vercel belum disiapkan. Hubungi Admin Utama.');
 const root=storagePrivate_(DriveApp.getFolderById(id));
 if(root.getName()!==PV_ROOT_NAME_)throw Error('Folder transfer Vercel tidak sesuai.');
 return root;
}
function pvId_(id){if(typeof id!=='string'||!(/^[a-f0-9]{32}$/i.test(id)))throw Error('ID transfer tidak valid.');return id;}
function pvMeta_(id){
 const raw=pvProps_().getProperty(PV_META_PREFIX_+pvId_(id));if(!raw)throw Error('Transfer tidak tersedia atau sudah selesai.');
 const m=JSON.parse(raw);if(!m||m.id!==id||!Array.isArray(m.files))throw Error('Metadata transfer tidak valid.');return m;
}
function pvWriteMeta_(m){pvProps_().setProperty(PV_META_PREFIX_+m.id,JSON.stringify(m));}
function pvFolder_(m,root){
 root=root||pvRoot_();const f=storagePrivate_(DriveApp.getFolderById(m.folderId));
 const parents=f.getParents();
 if(f.getName()!=='POSM_VERCEL_'+m.id||!parents.hasNext()||parents.next().getId()!==root.getId()||parents.hasNext())throw Error('Folder transfer tidak sah.');
 return f;
}
function pvFile_(m,index){
 const id=m.files[index];if(!id)throw Error('Bagian transfer tidak tersedia.');
 const folder=pvFolder_(m),file=storagePrivate_(DriveApp.getFileById(id)),parents=file.getParents();
 if(file.getName()!=='part-'+index+'.txt'||!parents.hasNext()||parents.next().getId()!==folder.getId()||parents.hasNext())throw Error('Bagian transfer tidak sah.');
 const text=file.getBlob().getDataAsString('UTF-8');
 if(typeof text!=='string'||text.length<1||text.length>PV_PART_)throw Error('Bagian transfer tidak valid.');return text;
}
function pvAuthorize_(m,session,mode,state){
 if(!pvEqual_(m.owner,session.owner)||m.actor!==session.actor||m.expires<=Date.now()||(mode&&m.mode!==mode)||(state&&m.state!==state))throw Error('Transfer tidak tersedia, kedaluwarsa atau bukan milik sesi Anda.');
 return m;
}
function pvSize_(chars,parts){
 if(!Number.isInteger(chars)||chars<1||chars>PV_MAX_CHARS_||!Number.isInteger(parts)||parts<1||parts>PV_MAX_PARTS_||chars<parts||chars>parts*PV_PART_)throw Error('Ukuran transfer tidak valid atau melebihi batas.');
}
function pvSplit_(text){
 if(typeof text!=='string'||text.length<1||text.length>PV_MAX_CHARS_)throw Error('Data hasil melampaui batas 32 juta karakter.');
 const out=[];for(let i=0;i<text.length;){let end=Math.min(i+PV_PART_,text.length);const last=text.charCodeAt(end-1);if(end<text.length&&last>=0xD800&&last<=0xDBFF)end--;out.push(text.slice(i,end));i=end;}
 pvSize_(text.length,out.length);return out;
}
function pvReserve_(mode,session,method,chars,parts,state){
 pvSize_(chars,parts);
 return pvLock_(()=>{
  const all=pvProps_().getProperties(),records=Object.keys(all).filter(k=>k.startsWith(PV_META_PREFIX_)).map(k=>JSON.parse(all[k]));
  // Bounded temporary storage. Expired records are removed by the cleanup trigger, not ignored.
  if(records.length>=60||records.filter(r=>r.actor===session.actor).length>=8)throw Error('Antrean transfer penuh. Tunggu pembersihan otomatis atau hubungi admin.');
  const root=pvRoot_(),id=Utilities.getUuid().replace(/-/g,'').toLowerCase();pvId_(id);
  const folder=root.createFolder('POSM_VERCEL_'+id);
  try{
   storagePrivate_(folder);
   const m={id,folderId:folder.getId(),mode,state,actor:session.actor,owner:session.owner,method,chars,parts,files:[],received:0,expires:Date.now()+PV_TTL_};
   pvWriteMeta_(m);return m;
  }catch(e){try{folder.setTrashed(true);}catch(_){}throw e;}
 });
}
function pvRemove_(m){
 // Only record-owned subfolders inside the dedicated transfer root may be trashed.
 return pvLock_(()=>{
   let current;try{current=pvMeta_(m.id);}catch(e){return false;}
   if(current.folderId!==m.folderId)throw Error('Referensi transfer berubah.');
   let folder=DriveApp.getFolderById(current.folderId);
   if(!folder.isTrashed()){folder=pvFolder_(current);folder.setTrashed(true);}
   pvProps_().deleteProperty(PV_META_PREFIX_+m.id);return true;
 });
}
function pvDrop_(id,session){
 return pvLock_(()=>{
  const m=pvAuthorize_(pvMeta_(id),session);
  if(!['open','ready'].includes(m.state))throw Error('Transfer sedang diproses.');
  const f=pvFolder_(m);f.setTrashed(true);pvProps_().deleteProperty(PV_META_PREFIX_+m.id);return true;
 });
}
function pvCreateDownload_(value,session,method){
 const normalized=value===undefined?null:value;
 const text=JSON.stringify(normalized);
 if(typeof text!=='string')throw Error('Data respons tidak dapat diserialisasi.');
 if(text.length<=PV_PART_)return {ok:true,result:normalized};
 if(!session)throw Error('Respons publik melebihi batas yang diizinkan.');
 const chunks=pvSplit_(text),m=pvReserve_('download',session,method,text.length,chunks.length,'preparing');
 try{
  const folder=pvFolder_(m),fileIds=[];
  for(let i=0;i<chunks.length;i++){const f=storagePrivate_(folder.createFile('part-'+i+'.txt',chunks[i]));fileIds.push(f.getId());}
  pvLock_(()=>{const live=pvMeta_(m.id);if(live.state!=='preparing')throw Error('Transfer tidak tersedia.');live.files=fileIds;live.received=text.length;live.state='ready';live.expires=Date.now()+PV_TTL_;pvWriteMeta_(live);});
  return {ok:true,transfer:{id:m.id,parts:chunks.length,chars:text.length}};
 }catch(e){try{pvRemove_(m);}catch(_){}throw e;}
}
function pvCall_(method,args){
 const session=pvArgs_(method,args),result=pvDispatch_(method,args);
 try{return pvCreateDownload_(result,session,method);}
 catch(e){throw Error('Server telah menjalankan metode, tetapi hasil tidak dapat dikirim. Periksa status/riwayat sebelum mengulangi operasi. '+String(e.message||e));}
}
function pvUploadBegin_(v,session){
 const spec=pvMethod_(v.method);if(spec.sessionIndex===null)throw Error('Metode publik tidak menerima transfer besar.');
 const m=pvReserve_('upload',session,v.method,v.chars,v.parts,'open');return {id:m.id};
}
function pvUploadPart_(v,session){
 return pvLock_(()=>{
  const m=pvAuthorize_(pvMeta_(v.id),session,'upload','open');
  if(!Number.isInteger(v.index)||v.index!==m.files.length||v.index>=m.parts||typeof v.text!=='string'||v.text.length<1||v.text.length>PV_PART_||m.received+v.text.length>m.chars)throw Error('Urutan atau ukuran bagian tidak valid.');
  const first=v.text.charCodeAt(0),last=v.text.charCodeAt(v.text.length-1);
  if((first>=0xDC00&&first<=0xDFFF)||(last>=0xD800&&last<=0xDBFF))throw Error('Bagian transfer memotong karakter Unicode.');
  if(v.index===m.parts-1&&m.received+v.text.length!==m.chars)throw Error('Total ukuran transfer tidak sesuai.');
  const file=storagePrivate_(pvFolder_(m).createFile('part-'+v.index+'.txt',v.text));
  m.files.push(file.getId());m.received+=v.text.length;pvWriteMeta_(m);return {received:m.files.length};
 });
}
function pvUploadCommit_(v,session){
 const m=pvLock_(()=>{
  const m=pvAuthorize_(pvMeta_(v.id),session,'upload','open');
  if(m.files.length!==m.parts||m.received!==m.chars)throw Error('Transfer belum lengkap.');
  m.state='committing';m.expires=Date.now()+PV_TTL_;pvWriteMeta_(m);return m;
 });
 // Never hold a script lock while invoking the old transaction endpoints (they lock themselves).
 // The committing state prevents a second commit from executing the same operation.
 try{
  const buffers=[];let chars=0;
  for(let i=0;i<m.parts;i++){const x=pvFile_(m,i);chars+=x.length;if(chars>m.chars)throw Error('Ukuran transfer tidak sesuai.');buffers.push(x);}
  if(chars!==m.chars)throw Error('Transfer belum lengkap.');
  const args=JSON.parse(buffers.join('')),spec=pvMethod_(m.method);
  if(spec.sessionIndex===null||!Array.isArray(args)||args.length>spec.argc||args[spec.sessionIndex]!==null)throw Error('Parameter transfer tidak valid.');
  args[spec.sessionIndex]=v.token; // original token, restored only after session-bound reassembly
  return pvCall_(m.method,args);
 }finally{try{pvRemove_(m);}catch(_){/* cleanup trigger handles stale records */}}
}
function pvDownloadPart_(v,session){
 const m=pvAuthorize_(pvMeta_(v.id),session,'download','ready');
 if(!Number.isInteger(v.index)||v.index<0||v.index>=m.parts)throw Error('Nomor bagian hasil tidak valid.');
 return {index:v.index,text:pvFile_(m,v.index)};
}
function pvRoute_(v){
 if(v.op==='call')return pvCall_(v.method,v.args);
 const session=pvSession_(v.token);
 switch(v.op){
  case 'upload.begin':return {ok:true,result:pvUploadBegin_(v,session)};
  case 'upload.part':return {ok:true,result:pvUploadPart_(v,session)};
  case 'upload.commit':return pvUploadCommit_(v,session);
  case 'download.part':return {ok:true,result:pvDownloadPart_(v,session)};
  case 'transfer.drop':return {ok:true,result:pvDrop_(v.id,session)};
  default:throw Error('Operasi transport tidak diizinkan.');
 }
}
function doPost(e){
 const raw=e&&e.postData&&e.postData.contents;
 if(typeof raw!=='string'||raw.length>4000000)return pvJson_({ok:false,error:'Permintaan tidak valid atau terlalu besar.'});
 let v;try{v=JSON.parse(raw);}catch(_){return cashWebhookPost_(e);}
 if(!v||v.transport!=='posmify.vercel.v1')return cashWebhookPost_(e);
 const secret=pvProps_().getProperty('POSM_VERCEL_RPC_SECRET');
 if(typeof secret!=='string'||secret.length<32||secret.length>256||!pvEqual_(v.secret,secret))return pvJson_({ok:false,error:'Akses transport ditolak.'});
 try{return pvJson_(pvRoute_(v));}
 catch(err){return pvJson_({ok:false,error:String(err&&err.message||'Operasi gagal.').split(secret).join('[rahasia]').slice(0,1200)});}
}
// Run manually as Apps Script project owner. Never called by the Vercel RPC.
// A dedicated owner-only folder is created; existing app storage/database is unchanged.
function setupVercelTransport_(){
 const props=pvProps_(),secret=props.getProperty('POSM_VERCEL_RPC_SECRET');
 if(!secret||secret.length<32||secret.length>256)throw Error('Atur POSM_VERCEL_RPC_SECRET terlebih dahulu (32–256 karakter).');
 pvLock_(()=>{
  if(props.getProperty('POSM_VERCEL_TRANSFER_FOLDER_ID'))pvRoot_();
  else {const folder=storagePrivate_(DriveApp.createFolder(PV_ROOT_NAME_));props.setProperty('POSM_VERCEL_TRANSFER_FOLDER_ID',folder.getId());}
 });
 if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='posmVercelCleanup_'))ScriptApp.newTrigger('posmVercelCleanup_').timeBased().everyMinutes(15).create();
 console.log('Transport Vercel siap: folder privat dan trigger pembersihan.');
}
function posmVercelCleanup_(){
 const props=pvProps_(),all=props.getProperties(),now=Date.now();
 let removed=0;
 for(const key of Object.keys(all).filter(k=>k.startsWith(PV_META_PREFIX_))){
  if(removed>=40)break;
  try{
   const m=JSON.parse(all[key]);if(m.expires<=now){
    // Re-check current state under lock to avoid deleting a transfer whose expiry was extended.
    const done=pvLock_(()=>{let live;try{live=pvMeta_(m.id);}catch(_){return false;}if(live.expires>Date.now())return false;
      const f=DriveApp.getFolderById(live.folderId);if(!f.isTrashed())pvFolder_(live).setTrashed(true);
      props.deleteProperty(PV_META_PREFIX_+live.id);return true;});
    if(done)removed++;
   }
  }catch(_){console.warn('Pembersihan satu transfer gagal; akan dicoba pada jadwal berikutnya.');}
 }
 // Reclaim orphan subfolders older than 2 hours, e.g. interrupted before metadata save.
 try{const root=pvRoot_(),it=root.getFolders();let scanned=0;
  while(it.hasNext()&&scanned++<200){const f=it.next(),match=/^POSM_VERCEL_([a-f0-9]{32})$/.exec(f.getName());
   if(match&&now-f.getDateCreated().getTime()>2*60*60*1000&&!props.getProperty(PV_META_PREFIX_+match[1])){pvLock_(()=>{if(!props.getProperty(PV_META_PREFIX_+match[1]))pvFolder_({id:match[1],folderId:f.getId()},root).setTrashed(true);});}
  }
 }catch(_){console.warn('Pembersihan folder sementara perlu pemeriksaan admin.');}
 console.log('Transfer kedaluwarsa dibersihkan: '+removed);
}
