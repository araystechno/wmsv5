/* Import WMS V5 — GAS/Sheets API backend for the GitHub Pages UI.
 * Only the Cloudflare Worker should call doPost. Keep the proxy secret in
 * Apps Script Script Properties and Cloudflare Worker Secrets, never in HTML.
 */
var V5_API_METHODS_ = {
  login:function(args){return login.apply(null,args);},
  logout:function(args){return logout.apply(null,args);},
  getSession:function(args){return getSession.apply(null,args);},
  listData:function(args){return listData.apply(null,args);},
  getInventory:function(args){return getInventory.apply(null,args);},
  getStockCard:function(args){return getStockCard.apply(null,args);},
  saveMaster:function(args){return saveMaster.apply(null,args);},
  saveUser:function(args){return saveUser.apply(null,args);},
  createPurchaseOrder:function(args){return createPurchaseOrder.apply(null,args);},
  updatePurchaseOrder:function(args){return updatePurchaseOrder.apply(null,args);},
  cancelPurchaseOrder:function(args){return cancelPurchaseOrder.apply(null,args);},
  updateShipment:function(args){return updateShipment.apply(null,args);},
  createShipment:function(args){return createShipment.apply(null,args);},
  createReceipt:function(args){return createReceipt.apply(null,args);},
  completeQC:function(args){return completeQC.apply(null,args);},
  createStockOut:function(args){return createStockOut.apply(null,args);},
  cancelStockOut:function(args){return cancelStockOut.apply(null,args);},
  createOpname:function(args){return createOpname.apply(null,args);},
  createAdjustment:function(args){return createAdjustment.apply(null,args);},
  reviewAdjustment:function(args){return reviewAdjustment.apply(null,args);},
  getDashboard:function(args){return getDashboard.apply(null,args);},
  getReport:function(args){return getReport.apply(null,args);}
};

function healthCheck(){
  var users=repoReadForCall_(['users']).users;
  return {ok:true,backend:'GAS + Google Sheets (V5)',table_count:WMS_TABLES.length,user_count:users.length,checked_at:nowIso_()};
}
function rotateBootstrapPasswordsFromEditor(){
  assertManualSetup_();
  var props=PropertiesService.getScriptProperties();
  var specs=[
    {username:'admin',property:'WMS_V5_ROTATE_PASSWORD_ADMIN'},
    {username:'supervisor',property:'WMS_V5_ROTATE_PASSWORD_SUPERVISOR'},
    {username:'gudang',property:'WMS_V5_ROTATE_PASSWORD_GUDANG'},
    {username:'qc',property:'WMS_V5_ROTATE_PASSWORD_QC'}
  ];
  var uniquePasswords={};specs.forEach(function(x){var p=props.getProperty(x.property)||'';if(p.length<12)throw new Error('Script Property '+x.property+' harus berisi password minimal 12 karakter.');if(uniquePasswords[p])throw new Error('Setiap password bootstrap harus unik.');uniquePasswords[p]=true;x.password=p;});
  var lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    var state=repoReadForCall_(['users','audit_logs']),rows=specs.map(function(x){var user=null;for(var i=0;i<state.users.length;i++)if(state.users[i].username===x.username){user=state.users[i];break;}if(!user)throw new Error('Akun bootstrap '+x.username+' tidak ditemukan.');return {spec:x,user:user};}),now=nowIso_();
    rows.forEach(function(x){x.user.password_salt=uuid_();x.user.password_hash=hashPassword_(x.spec.password,x.user.password_salt);x.user.updated_at=now;x.user.updated_by='system:v5-bootstrap-password-rotation';auditWrite_(state,x.user,'V5_BOOTSTRAP_PASSWORD_ROTATION',x.user.id,'Password akun bootstrap diganti sebelum API V5 dibuka.');});
    repoCommitAll_(state,['users','audit_logs']);
    specs.forEach(function(x){props.deleteProperty(x.property);});
    return 'Selesai mengganti 4 password bootstrap. Nilai sementara di Script Properties sudah dihapus.';
  }finally{lock.releaseLock();}
}
function doPost(e){
  var request;
  try{
    var raw=e&&e.postData&&e.postData.contents||'';
    if(!raw)throw new Error('Request body kosong.');
    if(raw.length>1000000)throw new Error('Request terlalu besar.');
    request=JSON.parse(raw);
  }catch(parseError){return v5ApiResponse_({ok:false,status:400,error:parseError.message||'JSON tidak valid.'});}

  var expected=PropertiesService.getScriptProperties().getProperty('WMS_V5_PROXY_SECRET')||'';
  var supplied=String(request.proxy_secret||'');
  if(expected.length<32||!safeEqual_(supplied,expected))return v5ApiResponse_({ok:false,status:401,error:'Unauthorized.'});

  var method=String(request.method||''),handler=Object.prototype.hasOwnProperty.call(V5_API_METHODS_,method)?V5_API_METHODS_[method]:null;
  if(typeof handler!=='function')return v5ApiResponse_({ok:false,status:404,error:'API method tidak diizinkan.'});
  var args=Array.isArray(request.args)?request.args:[];
  try{return v5ApiResponse_({ok:true,result:handler(args)});}
  catch(err){return v5ApiResponse_({ok:false,status:400,error:err&&err.message?String(err.message):'Request gagal.'});}
}
function v5ApiResponse_(payload){
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}
