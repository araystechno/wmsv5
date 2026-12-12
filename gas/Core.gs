/* ============================================================
 * Import WMS — Shared Apps Script Business Core
 * Source of truth: normalized tables via repository adapters. Read endpoints
 * may use repoReadForCall_() to load only their required tables; mutations still
 * use a full snapshot for cross-table validation. Stock mutations are serialized
 * by ScriptLock and written together by
 * the selected repository adapter. Never change stock without a movement.
 * ============================================================ */

var WMS_TABLES = [
  'roles','users','categories','units','suppliers','products','locations',
  'purchase_orders','purchase_order_details','shipments','import_documents',
  'goods_receipts','goods_receipt_details','quality_control','stock_inventory',
  'stock_movements','stock_out','stock_out_details','stock_opname',
  'stock_opname_details','stock_adjustments','audit_logs'
];
var WMS_MASTER_TABLES = ['products','categories','units','suppliers','locations'];
var WMS_ROLES = ['Admin','Supervisor','Staff Gudang','QC'];
var WMS_BUCKETS = ['available','qc','damaged','rejected','allocated'];
var WMS_SESSION_PREFIX = 'wms:session:';
var WMS_FAIL_PREFIX = 'wms:login_fail:';
var WMS_PASSWORD_KDF_ITERATIONS = 10000;
var WMS_BOOTSTRAP_USERS_ = [
  {username:'admin',name:'Administrator',role:'Admin',salt:'d8c2e57dbbfca9b52a64614cc726821f',hash:'pbkdf2-sha256$10000$bb749fb845ce3f169f404de82d02cd06d03179f5a6e1fea584b3bdba8c377823'},
  {username:'supervisor',name:'Supervisor Gudang',role:'Supervisor',salt:'0f5cebe68129f580253bdc5010beafe3',hash:'pbkdf2-sha256$10000$e5dcd5d5fc391d54adf8aed0f795a5647ab5bde9ac33310bff9a70f1c7315fea'},
  {username:'gudang',name:'Staff Gudang',role:'Staff Gudang',salt:'5202f6b5b456ee59fc5450b41df047d9',hash:'pbkdf2-sha256$10000$62151d63aedfb54834c13a22fbec464c5508cbec4c3588f7a02e74ae98a1fcc7'},
  {username:'qc',name:'Petugas QC',role:'QC',salt:'997b630a7c94c76a754339ec1533c93c',hash:'pbkdf2-sha256$10000$a613ec7754a22b3f8ebb8779de0e2e075ff63100ee847f83820659eb4e2fde79'}
];
var WMS_TZ = 'Asia/Jakarta';

function doGet(e) {
  e = e || {parameter:{}};
  var p = e.parameter || {};
  if (p.manifest !== undefined) {
    return ContentService.createTextOutput(JSON.stringify({
      name:'Import WMS',short_name:'Import WMS',description:'ERP Gudang Importir',
      start_url:'./',scope:'./',display:'standalone',background_color:'#f1f5f9',theme_color:'#0b2545',
      icons:[{src:'data:image/svg+xml,%3Csvg xmlns=%22http://www.w3.org/2000/svg%22 viewBox=%220 0 64 64%22%3E%3Crect width=%2264%22 height=%2264%22 rx=%2214%22 fill=%22%230b2545%22/%3E%3Cpath d=%22M16 20h32v7H34v15h14v7H16v-7h14V27H16z%22 fill=%22%2338bdf8%22/%3E%3C/svg%3E',sizes:'any',type:'image/svg+xml'}]
    })).setMimeType(ContentService.MimeType.JSON);
  }
  if (p.sw !== undefined) {
    var js = "self.addEventListener('install',e=>self.skipWaiting());self.addEventListener('activate',e=>e.waitUntil(self.clients.claim()));self.addEventListener('fetch',e=>{});";
    return ContentService.createTextOutput(js).setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  var tpl = HtmlService.createTemplateFromFile('Index');
  return tpl.evaluate().setTitle('Import WMS · ERP Gudang Importir').addMetaTag('viewport','width=device-width, initial-scale=1');
}
function include(name) { return HtmlService.createHtmlOutputFromFile(name).getContent(); }
function onOpen() {
  try { SpreadsheetApp.getUi().createMenu('Import WMS').addItem('Setup / Perbaiki Database','setupWms').addItem('Buka Aplikasi','showWmsSidebar').addToUi(); } catch (e) {}
}
function showWmsSidebar() {
  var html=HtmlService.createTemplateFromFile('Index').evaluate().setTitle('Import WMS');
  SpreadsheetApp.getUi().showSidebar(html);
}
function setupWms() {
  assertManualSetup_();
  ensureWmsSchema_();
  var state=repoReadAll_();
  seedInitialData_(state);
  repoCommitAll_(state,WMS_TABLES);
  return 'Setup selesai. Login demo: admin/admin123, supervisor/supervisor123, gudang/gudang123, qc/qc123. Ganti password sebelum dipakai produksi.';
}
function repairBootstrapPasswordKdf() {
  assertManualSetup_();ensureWmsSchema_();var lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    var state=repoReadAll_(),now=nowIso_(),changed=0;
    state.users.forEach(function(user){
      var seed=null;for(var i=0;i<WMS_BOOTSTRAP_USERS_.length;i++)if(WMS_BOOTSTRAP_USERS_[i].username===user.username){seed=WMS_BOOTSTRAP_USERS_[i];break;}
      var hashParts=String(user.password_hash||'').split('$'),rounds=hashParts[0]==='pbkdf2-sha256'?Number(hashParts[1]):0;
      var untouched=!user.updated_by||user.updated_by==='system:password-kdf-upgrade';
      if(seed&&untouched&&rounds>WMS_PASSWORD_KDF_ITERATIONS){
        user.password_salt=seed.salt;user.password_hash=seed.hash;user.updated_at=now;user.updated_by='system:bootstrap-kdf-repair';
        auditWrite_(state,user,'BOOTSTRAP_KDF_REPAIR',user.id,'Bootstrap password reset to the default hash at the current GAS work factor; change it immediately.');changed++;
      }
    });
    if(changed)repoCommitAll_(state,['users','audit_logs']);
    return changed?'Perbaikan selesai: '+changed+' password bootstrap direset. Login dengan password awal lalu segera ganti password.':'Tidak ada hash bootstrap dengan work factor lama yang perlu diperbaiki.';
  } finally {lock.releaseLock();}
}

/* ------------------------- Auth ------------------------- */
function login(username,password) {
  username=clean_(username,80).toLowerCase();
  password=String(password||'');
  if (!username || !password) throw new Error('Username dan password wajib diisi.');
  var lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    var cache=CacheService.getScriptCache();
    var failKey=WMS_FAIL_PREFIX+username;
    var failures=Number(cache.get(failKey)||0);
    if (failures>=5) throw new Error('Terlalu banyak percobaan. Coba lagi dalam 15 menit.');
    var state=repoReadForCall_(['users','audit_logs']);
    var user=null;
    for(var i=0;i<state.users.length;i++) if(String(state.users[i].username).toLowerCase()===username){user=state.users[i];break;}
    var salt=user&&(user.password_salt||('wms_salt_'+username));
    var valid=user && isActive_(user.active) && verifyPassword_(password,salt,user.password_hash||'');
    if(!valid){cache.put(failKey,String(failures+1),900);throw new Error('Username atau password tidak valid.');}
    var upgraded=String(user.password_hash||'').indexOf('pbkdf2-sha256$')!==0;
    if(upgraded){user.password_salt=uuid_();user.password_hash=hashPassword_(password,user.password_salt);user.updated_at=nowIso_();user.updated_by='system:password-kdf-upgrade';auditWrite_(state,user,'PASSWORD_HASH_UPGRADE',user.id,'Legacy salted SHA-256 migrated to PBKDF2-SHA256.');}
    cache.remove(failKey);
    var token=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');
    var session={user_id:user.id,username:user.username,name:user.name,role:user.role,issued_at:nowIso_()};
    cache.put(WMS_SESSION_PREFIX+token,JSON.stringify(session),21600);
    auditWrite_(state,user,'LOGIN',user.id,'Sesi login dibuat.');
    repoCommitAll_(state,upgraded?['users','audit_logs']:['audit_logs']);
    return {token:token,user:publicUser_(user)};
  } finally { lock.releaseLock(); }
}
function logout(token) {
  var session=getSessionData_(token);
  if(session){
    CacheService.getScriptCache().remove(WMS_SESSION_PREFIX+token);
    var lock=LockService.getScriptLock();lock.waitLock(30000);
    try {var st=repoReadForCall_(['users','audit_logs']);var u=findById_(st.users,session.user_id);if(u){auditWrite_(st,u,'LOGOUT',u.id,'Sesi logout.');repoCommitAll_(st,['audit_logs']);}}
    finally {lock.releaseLock();}
  }
  return {ok:true};
}
function getSession(token) {
  var state=repoReadForCall_(['users']);var user=requireUser_(token,state);
  return publicUser_(user);
}
function getSessionData_(token) {
  if(!token)return null;
  try { return JSON.parse(CacheService.getScriptCache().get(WMS_SESSION_PREFIX+token)||'null'); } catch(e){return null;}
}
function requireUser_(token,state) {
  var session=getSessionData_(token);
  if(!session)throw new Error('Sesi berakhir. Silakan masuk kembali.');
  var user=findById_(state.users,session.user_id);
  if(!user||!isActive_(user.active))throw new Error('Akun tidak aktif atau sesi sudah dicabut.');
  if(user.updated_at&&session.issued_at&&new Date(user.updated_at).getTime()>new Date(session.issued_at).getTime())throw new Error('Sesi dicabut karena perubahan akun. Silakan masuk kembali.');
  return user;
}
function requireRole_(user,roles) {
  if(roles.indexOf('*')>=0)return;
  if(roles.indexOf(user.role)<0)throw new Error('Akses ditolak untuk peran '+user.role+'.');
}
function publicUser_(u) { return {id:u.id,username:u.username,name:u.name,role:u.role,active:isActive_(u.active),created_at:u.created_at}; }
function sha256LegacyHash_(password,salt) {
  var bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(salt)+'::'+String(password),Utilities.Charset.UTF_8);
  return bytes.map(function(b){var n=(b+256)%256;return ('0'+n.toString(16)).slice(-2);}).join('');
}
function pbkdf2Sha256Hex_(password,salt,iterations) {
  var block=Utilities.newBlob(String(salt)).getBytes();block.push(0,0,0,1);
  var key=Utilities.newBlob(String(password)).getBytes();
  var u=Utilities.computeHmacSha256Signature(block,key),out=u.slice();
  for(var i=1;i<iterations;i++){
    u=Utilities.computeHmacSha256Signature(u,key);
    for(var j=0;j<out.length;j++){var v=((out[j]+256)%256)^((u[j]+256)%256);out[j]=v>127?v-256:v;}
  }
  return out.map(function(b){var n=(b+256)%256;return ('0'+n.toString(16)).slice(-2);}).join('');
}
function hashPassword_(password,salt) {
  return 'pbkdf2-sha256$'+WMS_PASSWORD_KDF_ITERATIONS+'$'+pbkdf2Sha256Hex_(password,salt,WMS_PASSWORD_KDF_ITERATIONS);
}
function verifyPassword_(password,salt,stored) {
  stored=String(stored||'');var m=/^pbkdf2-sha256\$(\d+)\$([0-9a-f]{64})$/.exec(stored);
  if(m){var iterations=Number(m[1]);if(iterations<10000||iterations>1000000)return false;return safeEqual_(m[2],pbkdf2Sha256Hex_(password,salt,iterations));}
  return safeEqual_(stored,sha256LegacyHash_(password,salt));
}
function safeEqual_(a,b) {
  a=String(a);b=String(b);if(a.length!==b.length)return false;
  var diff=0;for(var i=0;i<a.length;i++)diff|=a.charCodeAt(i)^b.charCodeAt(i);return diff===0;
}
function saveUser(token,input) {
  input=input||{};
  return withTxn_(token,['Admin'],['users','audit_logs'],function(state,user){
    var id=clean_(input.id,80);var old=id?findById_(state.users,id):null;
    var username=clean_(input.username,80).toLowerCase();var name=clean_(input.name,120);var role=clean_(input.role,40);
    if(!/^[a-z0-9._-]{3,80}$/.test(username)&&!(old&&username===String(old.username||'').toLowerCase()))throw new Error('Username 3–80 karakter; gunakan huruf kecil, angka, titik, garis bawah atau tanda hubung.');
    if(!name)throw new Error('Nama lengkap wajib diisi.');
    if(WMS_ROLES.indexOf(role)<0)throw new Error('Peran pengguna tidak dikenal.');
    for(var i=0;i<state.users.length;i++)if(state.users[i].id!==(old&&old.id)&&String(state.users[i].username).toLowerCase()===username)throw new Error('Username sudah digunakan.');
    var active=input.active===undefined?(old?isActive_(old.active):true):isActive_(input.active);
    if(old&&old.id===user.id&&!active)throw new Error('Anda tidak dapat menonaktifkan akun sendiri.');
    var activeAdmins=state.users.filter(function(x){return x.role==='Admin'&&isActive_(x.active)&&(!old||x.id!==old.id);}).length;
    if(old&&old.role==='Admin'&&isActive_(old.active)&&(!active||role!=='Admin')&&activeAdmins===0)throw new Error('Sistem harus memiliki setidaknya satu Admin aktif.');
    var pass=String(input.password||'');
    if(!old&&!pass)throw new Error('Password wajib diisi untuk pengguna baru.');
    if(pass&&pass.length<8)throw new Error('Password baru minimal 8 karakter.');
    var now=nowIso_();
    var row=old||{id:uuid_(),created_at:now};
    row.username=username;row.name=name;row.role=role;row.active=active;row.updated_at=now;row.updated_by=user.username;
    if(pass){row.password_salt=uuid_();row.password_hash=hashPassword_(pass,row.password_salt);}
    if(!old)state.users.push(row);
    auditWrite_(state,user,old?'UPDATE_USER':'CREATE_USER',row.id,'Pengguna '+username+'; peran '+role+'.');
    return publicUser_(row);
  });
}

/* ------------------------- Generic reads ------------------------- */
function listData(token,table,filters) {
  table=String(table||'');if(WMS_TABLES.indexOf(table)<0)throw new Error('Tabel tidak diizinkan.');
  var state=repoReadForCall_(['users',table]);var user=requireUser_(token,state);
  if(table==='users')requireRole_(user,['Admin']);
  if(table==='audit_logs')requireRole_(user,['Admin','Supervisor']);
  var rows=state[table]||[];
  if(table==='users')rows=rows.map(publicUser_);
  if(table==='audit_logs'&&user.role!=='Admin')rows=rows.filter(function(x){return x.created_by===user.username;});
  filters=filters||{};
  if(filters.active_only)rows=rows.filter(function(x){return x.active===undefined||isActive_(x.active);});
  return clone_(rows);
}
function getInventory(token) {
  var state=repoReadForCall_(['users','stock_inventory','products','locations']);requireUser_(token,state);
  return state.stock_inventory.map(function(r){
    var p=findById_(state.products,r.product_id)||{};var l=findById_(state.locations,r.location_id)||{};
    return Object.assign({},r,{sku:p.sku||'',name:p.name||'',min_stock:n_(p.min_stock),max_stock:n_(p.max_stock),location_code:l.code||''});
  });
}
function getStockCard(token,filters) {
  var state=repoReadForCall_(['users','stock_movements','products','locations']);requireUser_(token,state);filters=filters||{};
  var rows=state.stock_movements.slice();
  if(filters.product_id)rows=rows.filter(function(x){return x.product_id===filters.product_id;});
  if(filters.location_id)rows=rows.filter(function(x){return x.location_id===filters.location_id;});
  rows=filterDates_(rows,filters.date_from,filters.date_to,'created_at');
  return rows.map(function(r){var p=findById_(state.products,r.product_id)||{};var l=findById_(state.locations,r.location_id)||{};return Object.assign({},r,{sku:p.sku||'',product_name:p.name||'',location_code:l.code||''});}).sort(descDate_('created_at'));
}

/* ------------------------- Master data ------------------------- */
function saveMaster(token,table,input) {
  input=input||{};table=String(table||'');
  if(WMS_MASTER_TABLES.indexOf(table)<0)throw new Error('Operasi master data tidak diizinkan.');
  return withTxn_(token,['Admin','Supervisor'],[table,'audit_logs'],function(state,user){
    var id=clean_(input.id,80);var old=id?findById_(state[table],id):null;var now=nowIso_();
    var row=old||{id:uuid_(),created_at:now};
    var fields={
      products:['sku','name','category_id','unit_id','brand','barcode','cost_price','min_stock','max_stock','active'],
      categories:['code','name','description','active'],units:['code','name','description','active'],
      suppliers:['code','name','country','contact','email','phone','address','active'],
      locations:['code','name','zone','rack','bin','active']
    }[table];
    fields.forEach(function(k){if(input[k]!==undefined)row[k]=input[k];});
    ['sku','code','name','country','brand','barcode','contact','email','phone','address','description','zone','rack','bin'].forEach(function(k){if(row[k]!==undefined)row[k]=clean_(row[k],k==='address'?1000:240);});
    row.active=input.active===undefined?(old?isActive_(old.active):true):isActive_(input.active);
    row.updated_at=now;row.updated_by=user.username;
    if(table==='products'){
      if(!row.sku||!row.name||!row.category_id||!row.unit_id)throw new Error('SKU, nama, kategori, dan satuan wajib diisi.');
      if(!findById_(state.categories,row.category_id))throw new Error('Kategori tidak ditemukan.');
      if(!findById_(state.units,row.unit_id))throw new Error('Satuan tidak ditemukan.');
      row.cost_price=n_(row.cost_price);row.min_stock=n_(row.min_stock);row.max_stock=n_(row.max_stock);
      if(row.cost_price<0||row.min_stock<0||row.max_stock<0)throw new Error('Harga dan parameter stok tidak boleh negatif.');
      if(row.max_stock>0&&row.max_stock<row.min_stock)throw new Error('Maksimum stok harus ≥ minimum stok.');
      if(state.products.some(function(x){return x.id!==row.id&&String(x.sku).toLowerCase()===String(row.sku).toLowerCase();}))throw new Error('SKU sudah digunakan.');
    } else {
      if(!row.code||!row.name)throw new Error('Kode dan nama wajib diisi.');
      if(state[table].some(function(x){return x.id!==row.id&&String(x.code).toLowerCase()===String(row.code).toLowerCase();}))throw new Error('Kode sudah digunakan pada master ini.');
      if(table==='suppliers'&&!row.country)throw new Error('Negara supplier wajib diisi.');
    }
    if(table==='suppliers'&&row.email&&row.email.indexOf('@')<1)throw new Error('Format email tidak valid.');
    if(!old)state[table].push(row);
    auditWrite_(state,user,old?'UPDATE_MASTER':'CREATE_MASTER',row.id,table+' · '+(row.sku||row.code)+' · '+row.name);
    return clone_(row);
  });
}

/* ------------------------- Purchase & import ------------------------- */
function createPurchaseOrder(token,input) {
  input=input||{};
  return withTxn_(token,['Admin','Supervisor','Staff Gudang'],['purchase_orders','purchase_order_details','audit_logs'],function(state,user){
    var idempotencyKey=requireIdempotencyKey_(input.idempotency_key);
    if(idemSeen_(state.purchase_orders,idempotencyKey))return {duplicate:true,po_number:findIdem_(state.purchase_orders,idempotencyKey).po_number};
    var supplier=findById_(state.suppliers,input.supplier_id);if(!supplier||!isActive_(supplier.active))throw new Error('Supplier tidak ditemukan atau nonaktif.');
    var orderDate=validDate_(input.order_date,'Tanggal PO');var items=Array.isArray(input.items)?input.items:[];if(!items.length)throw new Error('PO minimal memiliki satu item.');
    var currency=clean_(input.currency||'IDR',3).toUpperCase();if(['IDR','USD','EUR','CNY','JPY','SGD'].indexOf(currency)<0)throw new Error('Mata uang tidak didukung.');
    var poId=uuid_(),now=nowIso_(),total=0,number=nextNumber_(state.purchase_orders,'po_number','PO');
    var seen={};var detailRows=[];
    items.forEach(function(it){
      var product=findById_(state.products,it.product_id);if(!product||!isActive_(product.active))throw new Error('Produk PO tidak ditemukan atau nonaktif.');
      var qty=n_(it.qty_ordered),price=n_(it.unit_price);if(qty<=0||price<0)throw new Error('Qty PO harus > 0 dan harga tidak boleh negatif.');
      if(seen[it.product_id])throw new Error('Produk yang sama tidak boleh diulang pada satu PO; gabungkan qty.');seen[it.product_id]=true;
      var line=qty*price;total+=line;detailRows.push({id:uuid_(),po_id:poId,product_id:product.id,qty_ordered:qty,qty_received:0,unit_price:price,line_total:line,created_at:now});
    });
    var row={id:poId,po_number:number,supplier_id:supplier.id,order_date:orderDate,currency:currency,total_amount:total,status:'Confirmed',notes:clean_(input.notes,1000),created_by:user.username,created_at:now,updated_at:now,idempotency_key:idempotencyKey};
    state.purchase_orders.push(row);Array.prototype.push.apply(state.purchase_order_details,detailRows);
    auditWrite_(state,user,'CREATE_PO',poId,number+' · '+supplier.name+' · '+currency+' '+total);
    return clone_(row);
  });
}
function updatePurchaseOrder(token,poId,input) {
  input=input||{};
  return withTxn_(token,['Admin','Supervisor','Staff Gudang'],['purchase_orders','purchase_order_details','audit_logs'],function(state,user){
    var po=findById_(state.purchase_orders,poId);if(!po)throw new Error('PO tidak ditemukan.');
    if(['Cancelled','Received'].indexOf(po.status)>=0)throw new Error('PO berstatus '+po.status+' tidak dapat diedit.');
    if(state.purchase_order_details.some(function(x){return x.po_id===po.id&&n_(x.qty_received)>0;}))throw new Error('PO yang sudah menerima barang tidak dapat diedit.');
    if(state.shipments.some(function(x){return x.po_id===po.id;}))throw new Error('PO yang sudah memiliki shipment tidak dapat diedit.');
    var supplier=findById_(state.suppliers,input.supplier_id||po.supplier_id);if(!supplier||!isActive_(supplier.active))throw new Error('Supplier tidak ditemukan atau nonaktif.');
    var orderDate=validDate_(input.order_date||po.order_date,'Tanggal PO');
    var currency=clean_(input.currency||po.currency||'IDR',3).toUpperCase();if(['IDR','USD','EUR','CNY','JPY','SGD'].indexOf(currency)<0)throw new Error('Mata uang tidak didukung.');
    var items=Array.isArray(input.items)?input.items:[];if(!items.length)throw new Error('PO minimal memiliki satu item.');
    var seen={},total=0,now=nowIso_(),newDetails=[];
    items.forEach(function(it){var product=findById_(state.products,it.product_id);if(!product||!isActive_(product.active))throw new Error('Produk PO tidak ditemukan atau nonaktif.');var qty=n_(it.qty_ordered),price=n_(it.unit_price);if(qty<=0||price<0)throw new Error('Qty PO harus > 0 dan harga tidak boleh negatif.');if(seen[product.id])throw new Error('Produk yang sama tidak boleh diulang pada satu PO; gabungkan qty.');seen[product.id]=true;var line=qty*price;total+=line;newDetails.push({id:uuid_(),po_id:po.id,product_id:product.id,qty_ordered:qty,qty_received:0,unit_price:price,line_total:line,created_at:now});});
    po.supplier_id=supplier.id;po.order_date=orderDate;po.currency=currency;po.total_amount=total;po.notes=clean_(input.notes,1000);po.updated_at=now;po.updated_by=user.username;
    state.purchase_order_details=state.purchase_order_details.filter(function(x){return x.po_id!==po.id;});Array.prototype.push.apply(state.purchase_order_details,newDetails);
    auditWrite_(state,user,'UPDATE_PO',po.id,po.po_number+' · '+supplier.name+' · '+currency+' '+total);return clone_(po);
  });
}
function cancelPurchaseOrder(token,poId) {
  return withTxn_(token,['Admin','Supervisor'],['purchase_orders','audit_logs'],function(state,user){
    var po=findById_(state.purchase_orders,poId);if(!po)throw new Error('PO tidak ditemukan.');
    if(['Cancelled','Received'].indexOf(po.status)>=0)throw new Error('PO sudah '+po.status+'.');
    var lines=state.purchase_order_details.filter(function(x){return x.po_id===po.id;});
    if(lines.some(function(x){return n_(x.qty_received)>0;}))throw new Error('PO yang sudah menerima barang tidak dapat dibatalkan.');
    po.status='Cancelled';po.updated_at=nowIso_();po.updated_by=user.username;
    auditWrite_(state,user,'CANCEL_PO',po.id,po.po_number);return {ok:true};
  });
}
function updateShipment(token,shipmentId,input) {
  input=input||{};
  return withTxn_(token,['Admin','Supervisor','Staff Gudang'],['shipments','import_documents','audit_logs'],function(state,user){
    var row=findById_(state.shipments,shipmentId);if(!row)throw new Error('Shipment tidak ditemukan.');if(row.status==='Cancelled')throw new Error('Shipment yang sudah dibatalkan tidak dapat diedit.');
    var hasReceipt=state.goods_receipts.some(function(x){return x.shipment_id===row.id;});
    var poId=input.po_id===undefined?row.po_id:clean_(input.po_id,80);var po=findById_(state.purchase_orders,poId);
    if(!po||po.status==='Cancelled')throw new Error('PO shipment tidak ditemukan atau sudah dibatalkan.');
    if(hasReceipt&&poId!==row.po_id)throw new Error('PO shipment tidak dapat diganti setelah penerimaan barang.');
    var status=clean_(input.status===undefined?row.status:input.status,40);
    if(['In Transit','Arrived','Customs','Completed','Cancelled'].indexOf(status)<0)throw new Error('Status shipment tidak valid.');
    if(status==='Cancelled'&&hasReceipt)throw new Error('Shipment yang sudah memiliki Goods Receipt tidak dapat dibatalkan.');
    var invoice=clean_(input.invoice_no===undefined?row.invoice_no:input.invoice_no,120);if(!invoice)throw new Error('Nomor invoice wajib diisi.');
    var originCountry=clean_(input.origin_country===undefined?row.origin_country:input.origin_country,120);if(!originCountry)throw new Error('Negara asal wajib diisi.');
    var etd=input.etd?validDate_(input.etd,'ETD'):null,eta=input.eta?validDate_(input.eta,'ETA'):null;if(etd&&eta&&eta<etd)throw new Error('ETA tidak boleh sebelum ETD.');
    var doc=clean_(input.document_url===undefined?row.document_url:input.document_url,1000);if(doc&&!/^https?:\/\//i.test(doc))throw new Error('Link dokumen harus menggunakan URL http atau https.');
    row.po_id=po.id;row.invoice_no=invoice;row.packing_list_no=clean_(input.packing_list_no===undefined?row.packing_list_no:input.packing_list_no,120);row.bl_awb=clean_(input.bl_awb===undefined?row.bl_awb:input.bl_awb,120);row.container_no=clean_(input.container_no===undefined?row.container_no:input.container_no,120);row.origin_country=originCountry;row.origin_port=clean_(input.origin_port===undefined?row.origin_port:input.origin_port,120);row.destination_port=clean_(input.destination_port===undefined?row.destination_port:input.destination_port,120);row.etd=etd;row.eta=eta;row.document_url=doc;row.status=status;row.updated_at=nowIso_();
    var docs=state.import_documents.filter(function(x){return x.shipment_id===row.id&&x.document_type==='Import Document';});
    if(doc){if(docs.length){docs[0].document_url=doc;docs[0].document_name='Dokumen '+row.shipment_number;}else state.import_documents.push({id:uuid_(),shipment_id:row.id,document_type:'Import Document',document_name:'Dokumen '+row.shipment_number,document_url:doc,created_by:user.username,created_at:row.updated_at});}
    else if(input.document_url!==undefined)state.import_documents=state.import_documents.filter(function(x){return !(x.shipment_id===row.id&&x.document_type==='Import Document');});
    auditWrite_(state,user,'UPDATE_SHIPMENT',row.id,row.shipment_number+' · status '+status+' · PO '+po.po_number);return clone_(row);
  });
}
function createShipment(token,input) {
  input=input||{};
  return withTxn_(token,['Admin','Supervisor','Staff Gudang'],['shipments','import_documents','audit_logs'],function(state,user){
    var idempotencyKey=requireIdempotencyKey_(input.idempotency_key);
    if(idemSeen_(state.shipments,idempotencyKey))return {duplicate:true,shipment_number:findIdem_(state.shipments,idempotencyKey).shipment_number};
    var po=findById_(state.purchase_orders,input.po_id);if(!po||['Cancelled','Received'].indexOf(po.status)>=0)throw new Error('PO tidak valid untuk shipment.');
    var invoice=clean_(input.invoice_no,120);if(!invoice)throw new Error('Nomor invoice wajib diisi.');
    var originCountry=clean_(input.origin_country,120);if(!originCountry)throw new Error('Negara asal wajib diisi.');
    if(input.etd&&input.eta&&String(input.eta)<String(input.etd))throw new Error('ETA tidak boleh sebelum ETD.');
    var number=nextNumber_(state.shipments,'shipment_number','SHP');var now=nowIso_();
    var documentUrl=clean_(input.document_url,1000);if(documentUrl&&!/^https?:\/\//i.test(documentUrl))throw new Error('Link dokumen harus menggunakan URL http atau https.');
    var row={id:uuid_(),shipment_number:number,po_id:po.id,invoice_no:invoice,packing_list_no:clean_(input.packing_list_no,120),bl_awb:clean_(input.bl_awb,120),container_no:clean_(input.container_no,120),origin_country:originCountry,origin_port:clean_(input.origin_port,120),destination_port:clean_(input.destination_port,120),etd:input.etd?validDate_(input.etd,'ETD'):null,eta:input.eta?validDate_(input.eta,'ETA'):null,document_url:documentUrl,status:clean_(input.status||'In Transit',40),created_by:user.username,created_at:now,updated_at:now,idempotency_key:idempotencyKey};
    if(['In Transit','Arrived','Customs','Completed'].indexOf(row.status)<0)throw new Error('Status shipment tidak valid.');
    state.shipments.push(row);
    if(row.document_url)state.import_documents.push({id:uuid_(),shipment_id:row.id,document_type:'Import Document',document_name:'Dokumen '+number,document_url:row.document_url,created_by:user.username,created_at:now});
    auditWrite_(state,user,'CREATE_SHIPMENT',row.id,number+' · '+po.po_number+' · '+invoice);return clone_(row);
  });
}

/* ------------------------- Goods receipt, QC, stock ------------------------- */
function createReceipt(token,input) {
  input=input||{};
  return withTxn_(token,['Admin','Supervisor','Staff Gudang','QC'],['purchase_orders','purchase_order_details','shipments','goods_receipts','goods_receipt_details','quality_control','stock_inventory','stock_movements','audit_logs'],function(state,user){
    var idempotencyKey=requireIdempotencyKey_(input.idempotency_key);
    if(idemSeen_(state.goods_receipts,idempotencyKey))return {duplicate:true,gr_number:findIdem_(state.goods_receipts,idempotencyKey).gr_number};
    var po=findById_(state.purchase_orders,input.po_id);if(!po||['Draft','Cancelled','Received'].indexOf(po.status)>=0)throw new Error('PO tidak valid atau tidak memiliki sisa penerimaan.');
    var shipment=null;if(input.shipment_id){shipment=findById_(state.shipments,input.shipment_id);if(!shipment||shipment.po_id!==po.id||shipment.status==='Cancelled')throw new Error('Shipment tidak cocok dengan PO.');}
    var lines=Array.isArray(input.items)?input.items:[];if(!lines.length)throw new Error('Penerimaan minimal memiliki satu baris.');
    var grId=uuid_(),grNo=nextNumber_(state.goods_receipts,'gr_number','GR'),now=nowIso_(),total=0,passed=0,seen={};
    var defaultLoc=firstActiveLocation_(state);
    lines.forEach(function(it){
      var detail=findById_(state.purchase_order_details,it.po_detail_id);
      if(!detail||detail.po_id!==po.id||detail.product_id!==it.product_id)throw new Error('Baris PO penerimaan tidak valid.');
      if(seen[detail.id])throw new Error('Baris PO yang sama tidak boleh diulang.');seen[detail.id]=true;
      var qty=n_(it.qty_received),pass=n_(it.qty_passed),damaged=n_(it.qty_damaged),rejected=n_(it.qty_rejected),qc=n_(it.qty_qc);
      if(qty<=0)throw new Error('Qty fisik diterima harus > 0.');
      if(Math.abs(qty-pass-damaged-rejected-qc)>0.000001)throw new Error('Qty fisik harus sama dengan Lolos + Rusak + Ditolak + QC.');
      if(pass<0||damaged<0||rejected<0||qc<0)throw new Error('Qty QC tidak boleh negatif.');
      var outstanding=n_(detail.qty_ordered)-n_(detail.qty_received);if(qty>outstanding+0.000001)throw new Error('Penerimaan melebihi sisa qty PO untuk SKU '+(findById_(state.products,detail.product_id)||{}).sku+'.');
      var locationId=it.location_id||defaultLoc;if((pass+damaged+rejected+qc)>0&&!locationId)throw new Error('Buat lokasi gudang terlebih dahulu.');
      var location=findById_(state.locations,locationId);if(locationId&&(!location||!isActive_(location.active)))throw new Error('Lokasi gudang tidak ditemukan atau nonaktif.');
      var product=findById_(state.products,detail.product_id)||{};var dId=uuid_();
      state.goods_receipt_details.push({id:dId,gr_id:grId,po_detail_id:detail.id,product_id:detail.product_id,location_id:locationId,qty_received:qty,qty_passed:pass,qty_damaged:damaged,qty_rejected:rejected,qty_qc:qc,note:clean_(it.note,1000),created_at:now});
      state.quality_control.push({id:uuid_(),gr_detail_id:dId,inspected_by:user.username,inspection_date:now,qty_passed:pass,qty_damaged:damaged,qty_rejected:rejected,qty_pending:qc,note:clean_(it.note,1000),photo_url:'',created_at:now});
      detail.qty_received=n_(detail.qty_received)+qty;
      if(pass)addMovement_(state,user,detail.product_id,locationId,'available',pass,'Goods Receipt',grNo,'QC passed · '+(product.sku||''),null);
      if(damaged)addMovement_(state,user,detail.product_id,locationId,'damaged',damaged,'Goods Receipt',grNo,'Barang rusak · '+(product.sku||''),null);
      if(rejected)addMovement_(state,user,detail.product_id,locationId,'rejected',rejected,'Goods Receipt',grNo,'Barang ditolak · '+(product.sku||''),null);
      if(qc)addMovement_(state,user,detail.product_id,locationId,'qc',qc,'Goods Receipt',grNo,'Menunggu QC · '+(product.sku||''),null);
      total+=qty;passed+=pass;
    });
    var allReceived=state.purchase_order_details.filter(function(x){return x.po_id===po.id;}).every(function(x){return n_(x.qty_received)+0.000001>=n_(x.qty_ordered);});
    po.status=allReceived?'Received':'Partial';po.updated_at=now;po.updated_by=user.username;
    var gr={id:grId,gr_number:grNo,po_id:po.id,po_number:po.po_number,shipment_id:shipment?shipment.id:null,receipt_date:validDate_(input.receipt_date,'Tanggal penerimaan'),invoice_no:clean_(input.invoice_no|| (shipment&&shipment.invoice_no)||'',120),total_received:total,total_passed:passed,status:'Posted',notes:clean_(input.notes,1000),created_by:user.username,created_at:now,idempotency_key:idempotencyKey};
    state.goods_receipts.push(gr);
    auditWrite_(state,user,'POST_GOODS_RECEIPT',gr.id,grNo+' · PO '+po.po_number+' · qty '+total);
    return clone_(gr);
  });
}
function completeQC(token,qcId,input) {
  input=input||{};
  return withTxn_(token,['Admin','Supervisor','Staff Gudang','QC'],['goods_receipts','goods_receipt_details','quality_control','stock_inventory','stock_movements','audit_logs'],function(state,user){
    var qc=findById_(state.quality_control,qcId);if(!qc)throw new Error('Catatan QC tidak ditemukan.');
    var detail=findById_(state.goods_receipt_details,qc.gr_detail_id);if(!detail)throw new Error('Detail penerimaan QC tidak ditemukan.');
    var pass=n_(input.qty_passed),damaged=n_(input.qty_damaged),rejected=n_(input.qty_rejected),processed=pass+damaged+rejected,pending=n_(qc.qty_pending);
    if(pass<0||damaged<0||rejected<0||processed<=0)throw new Error('Masukkan qty QC yang akan diproses (minimal satu hasil > 0).');
    if(processed>pending+0.000001)throw new Error('Total qty QC melebihi qty yang masih menunggu pemeriksaan.');
    var loc=detail.location_id;if(!loc)loc=firstActiveLocation_(state);if(!loc||!findById_(state.locations,loc))throw new Error('Lokasi stok QC tidak ditemukan.');
    var gr=findById_(state.goods_receipts,detail.gr_id)||{};var ref=gr.gr_number||'QC-'+qc.id;
    addMovement_(state,user,detail.product_id,loc,'qc',-processed,'QC Processing',ref,'Pemeriksaan QC lanjutan',null);
    if(pass)addMovement_(state,user,detail.product_id,loc,'available',pass,'QC Processing',ref,'Lolos QC',null);
    if(damaged)addMovement_(state,user,detail.product_id,loc,'damaged',damaged,'QC Processing',ref,'Rusak saat pemeriksaan QC',null);
    if(rejected)addMovement_(state,user,detail.product_id,loc,'rejected',rejected,'QC Processing',ref,'Ditolak saat pemeriksaan QC',null);
    qc.qty_passed=n_(qc.qty_passed)+pass;qc.qty_damaged=n_(qc.qty_damaged)+damaged;qc.qty_rejected=n_(qc.qty_rejected)+rejected;qc.qty_pending=pending-processed;qc.inspected_by=user.username;qc.inspection_date=nowIso_();
    var note=clean_(input.note,1000);if(note)qc.note=clean_((qc.note?qc.note+' | ':'')+note,1500);if(input.photo_url){var photo=clean_(input.photo_url,1000);if(!/^https?:\/\//i.test(photo))throw new Error('Link foto harus menggunakan URL http atau https.');qc.photo_url=photo;}
    detail.qty_passed=n_(detail.qty_passed)+pass;detail.qty_damaged=n_(detail.qty_damaged)+damaged;detail.qty_rejected=n_(detail.qty_rejected)+rejected;detail.qty_qc=Math.max(0,n_(detail.qty_qc)-processed);
    if(gr.id)gr.total_passed=n_(gr.total_passed)+pass;
    auditWrite_(state,user,'COMPLETE_QC',qc.id,ref+' · Lolos '+pass+' · Rusak '+damaged+' · Tolak '+rejected+' · sisa QC '+qc.qty_pending);
    return clone_(qc);
  });
}
function addMovement_(state,user,productId,locationId,bucket,delta,type,ref,notes,reversalOf) {
  if(WMS_BUCKETS.indexOf(bucket)<0)throw new Error('Bucket stok tidak valid.');
  var inventory=null;
  for(var i=0;i<state.stock_inventory.length;i++){var x=state.stock_inventory[i];if(x.product_id===productId&&x.location_id===locationId){inventory=x;break;}}
  if(!inventory){inventory={id:uuid_(),product_id:productId,location_id:locationId,available:0,qc:0,damaged:0,rejected:0,allocated:0,updated_at:nowIso_()};state.stock_inventory.push(inventory);}
  var before=n_(inventory[bucket]),after=before+n_(delta);if(after<-0.000001)throw new Error('Transaksi ditolak: stok '+bucket+' tidak mencukupi.');if(after<0)after=0;
  inventory[bucket]=after;inventory.updated_at=nowIso_();
  state.stock_movements.push({id:uuid_(),product_id:productId,location_id:locationId,movement_type:type,ref_number:ref,bucket:bucket,qty_in:delta>0?n_(delta):0,qty_out:delta<0?Math.abs(n_(delta)):0,balance_after:after,notes:clean_(notes,1000),created_by:user.username,created_at:nowIso_(),reversal_of:reversalOf||''});
}

/* ------------------------- Stock out & reversal ------------------------- */
function createStockOut(token,input) {
  input=input||{};
  return withTxn_(token,['Admin','Supervisor','Staff Gudang'],['stock_out','stock_out_details','stock_inventory','stock_movements','audit_logs'],function(state,user){
    var idempotencyKey=requireIdempotencyKey_(input.idempotency_key);
    if(idemSeen_(state.stock_out,idempotencyKey))return {duplicate:true,out_number:findIdem_(state.stock_out,idempotencyKey).out_number};
    var items=Array.isArray(input.items)?input.items:[];if(!items.length)throw new Error('Pengeluaran minimal memiliki satu baris.');
    var outId=uuid_(),outNo=nextNumber_(state.stock_out,'out_number','OUT'),now=nowIso_(),requested=0,issued=0,seen={};
    items.forEach(function(it){
      var product=findById_(state.products,it.product_id),loc=findById_(state.locations,it.location_id);if(!product||!isActive_(product.active))throw new Error('Produk tidak valid.');if(!loc||!isActive_(loc.active))throw new Error('Lokasi tidak valid atau nonaktif.');
      var req=n_(it.qty_requested),qty=n_(it.qty_issued);if(req<=0||qty<0||qty>req+0.000001)throw new Error('Qty dikeluarkan harus 0 sampai dengan qty diminta.');
      var key=it.product_id+'|'+it.location_id;if(seen[key])throw new Error('SKU dan lokasi yang sama harus digabung dalam satu baris.');seen[key]=true;
      if(qty>0){var inv=findInventory_(state,it.product_id,it.location_id);var available=inv?n_(inv.available):0;if(qty>available+0.000001)throw new Error('Stok tersedia tidak cukup untuk '+product.sku+' di '+loc.code+'. Tersedia '+available+'.');}
      state.stock_out_details.push({id:uuid_(),stock_out_id:outId,product_id:product.id,location_id:loc.id,qty_requested:req,qty_issued:qty,location_code:loc.code,created_at:now});
      if(qty>0){addMovement_(state,user,product.id,loc.id,'available',-qty,'Stock Out',outNo,'SO '+clean_(input.so_reference,120),null);issued+=qty;}
      requested+=req;
    });
    if(issued<=0)throw new Error('Qty yang dikeluarkan harus lebih dari 0.');
    var row={id:outId,out_number:outNo,out_date:validDate_(input.out_date,'Tanggal pengeluaran'),so_reference:clean_(input.so_reference,120),customer:clean_(input.customer,200),total_requested:requested,total_issued:issued,status:issued+0.000001<requested?'Partial':'Posted',notes:clean_(input.notes,1000),created_by:user.username,created_at:now,updated_at:now,idempotency_key:idempotencyKey};
    if(!row.so_reference||!row.customer)throw new Error('Referensi SO dan customer/penerima wajib diisi.');
    state.stock_out.push(row);auditWrite_(state,user,'POST_STOCK_OUT',row.id,outNo+' · qty '+issued+' · '+row.customer);return clone_(row);
  });
}
function cancelStockOut(token,outId) {
  return withTxn_(token,['Admin','Supervisor'],['stock_out','stock_inventory','stock_movements','audit_logs'],function(state,user){
    var row=findById_(state.stock_out,outId);if(!row)throw new Error('Transaksi pengeluaran tidak ditemukan.');if(row.status==='Cancelled')throw new Error('Transaksi ini sudah dibatalkan.');if(['Partial','Posted'].indexOf(row.status)<0)throw new Error('Status tidak dapat dibatalkan.');
    var moves=state.stock_movements.filter(function(m){return m.ref_number===row.out_number&&m.movement_type==='Stock Out'&&m.qty_out>0;});
    if(!moves.length)throw new Error('Histori pengeluaran tidak ditemukan; pembalikan dibatalkan demi keamanan.');
    moves.forEach(function(m){addMovement_(state,user,m.product_id,m.location_id,m.bucket,n_(m.qty_out),'Stock Out Reversal',row.out_number,'Pembatalan '+row.out_number,m.id);});
    row.status='Cancelled';row.updated_at=nowIso_();row.updated_by=user.username;auditWrite_(state,user,'CANCEL_STOCK_OUT',row.id,row.out_number+' · stok dikembalikan');return {ok:true};
  });
}

/* ------------------------- Opname & supervisor adjustment ------------------------- */
function createOpname(token,input) {
  input=input||{};
  return withTxn_(token,['Admin','Supervisor','Staff Gudang'],['stock_opname','stock_opname_details','audit_logs'],function(state,user){
    var idempotencyKey=requireIdempotencyKey_(input.idempotency_key);
    if(idemSeen_(state.stock_opname,idempotencyKey))return {duplicate:true,opname_number:findIdem_(state.stock_opname,idempotencyKey).opname_number};
    var items=Array.isArray(input.items)?input.items:[];if(!items.length)throw new Error('Stock opname minimal satu baris.');
    var id=uuid_(),number=nextNumber_(state.stock_opname,'opname_number','OPN'),now=nowIso_(),count=0,diffCount=0,seen={};
    items.forEach(function(it){
      var product=findById_(state.products,it.product_id),loc=findById_(state.locations,it.location_id);if(!product||!loc)throw new Error('SKU atau lokasi opname tidak valid.');
      var key=it.product_id+'|'+it.location_id;if(seen[key])throw new Error('SKU dan lokasi opname ganda.');seen[key]=true;
      var physical=Number(it.physical_qty);if(!isFinite(physical)||physical<0)throw new Error('Qty fisik harus angka ≥ 0.');
      var inv=findInventory_(state,it.product_id,it.location_id),system=inv?n_(inv.available):0,difference=physical-system;
      state.stock_opname_details.push({id:uuid_(),opname_id:id,product_id:product.id,location_id:loc.id,system_qty:system,physical_qty:physical,difference:difference,location_code:loc.code,notes:clean_(it.notes,500),created_at:now});count++;if(Math.abs(difference)>0.000001)diffCount++;
    });
    var row={id:id,opname_number:number,opname_date:validDate_(input.opname_date,'Tanggal opname'),created_by:user.username,notes:clean_(input.notes,1000),status:'Completed',line_count:count,difference_count:diffCount,created_at:now,idempotency_key:idempotencyKey};
    state.stock_opname.push(row);auditWrite_(state,user,'CREATE_STOCK_OPNAME',id,number+' · baris '+count+' · selisih '+diffCount+'; stok tidak diubah');return clone_(row);
  });
}
function createAdjustment(token,opnameDetailId,reason) {
  return withTxn_(token,['Admin','Supervisor','Staff Gudang'],['stock_adjustments','audit_logs'],function(state,user){
    var detail=findById_(state.stock_opname_details,opnameDetailId);if(!detail)throw new Error('Baris stock opname tidak ditemukan.');
    if(Math.abs(n_(detail.difference))<0.000001)throw new Error('Tidak ada selisih untuk disesuaikan.');
    if(state.stock_adjustments.some(function(x){return x.opname_detail_id===detail.id&&x.status!=='Rejected';}))throw new Error('Adjustment untuk baris opname ini sudah diajukan atau diproses.');
    reason=clean_(reason,1000);if(!reason)throw new Error('Alasan adjustment wajib diisi.');
    var id=uuid_(),now=nowIso_(),row={id:id,adjustment_number:nextNumber_(state.stock_adjustments,'adjustment_number','ADJ'),opname_id:detail.opname_id,opname_detail_id:detail.id,product_id:detail.product_id,location_id:detail.location_id,difference:n_(detail.difference),reason:reason,status:'Pending',created_by:user.username,created_at:now,reviewed_by:'',reviewed_at:null,review_note:''};
    state.stock_adjustments.push(row);auditWrite_(state,user,'REQUEST_ADJUSTMENT',id,row.adjustment_number+' · selisih '+row.difference);return clone_(row);
  });
}
function reviewAdjustment(token,adjustmentId,decision,note) {
  decision=String(decision||'');if(['Approved','Rejected'].indexOf(decision)<0)throw new Error('Keputusan tidak valid.');
  return withTxn_(token,['Admin','Supervisor'],['stock_adjustments','stock_inventory','stock_movements','audit_logs'],function(state,user){
    var row=findById_(state.stock_adjustments,adjustmentId);if(!row)throw new Error('Adjustment tidak ditemukan.');if(row.status!=='Pending')throw new Error('Adjustment sudah diproses.');
    if(row.created_by===user.username)throw new Error('Persetujuan harus dilakukan supervisor lain (pemisahan tugas).');
    if(decision==='Approved'){
      var loc=findById_(state.locations,row.location_id);if(!loc)throw new Error('Lokasi opname sudah tidak tersedia.');
      var opnameDetail=findById_(state.stock_opname_details,row.opname_detail_id),opnameHeader=opnameDetail&&findById_(state.stock_opname,opnameDetail.opname_id),currentInv=findInventory_(state,row.product_id,row.location_id),currentQty=currentInv?n_(currentInv.available):0;
      var laterAvailableMovement=!!(opnameHeader&&state.stock_movements.some(function(m){return m.product_id===row.product_id&&m.location_id===row.location_id&&m.bucket==='available'&&new Date(m.created_at).getTime()>new Date(opnameHeader.created_at).getTime();}));
      if(!opnameDetail||!opnameHeader||laterAvailableMovement||Math.abs(currentQty-n_(opnameDetail.system_qty))>0.000001)throw new Error('Stok berubah setelah opname. Buat opname baru sebelum menyetujui adjustment.');
      addMovement_(state,user,row.product_id,row.location_id,'available',n_(row.difference),'Stock Adjustment',row.adjustment_number,clean_(row.reason,1000),null);
    }
    row.status=decision;row.reviewed_by=user.username;row.reviewed_at=nowIso_();row.review_note=clean_(note,1000);auditWrite_(state,user,decision==='Approved'?'APPROVE_ADJUSTMENT':'REJECT_ADJUSTMENT',row.id,row.adjustment_number+' · '+clean_(note||row.reason,1000));return clone_(row);
  });
}

/* ------------------------- Dashboard & Reports ------------------------- */
function getDashboard(token) {
  var state=repoReadForCall_(['users','products','stock_inventory','stock_movements','shipments','purchase_order_details']);requireUser_(token,state);
  var products=state.products.filter(function(p){return isActive_(p.active);});var totalStock=0,value=0,composition={available:0,qc:0,damaged:0,rejected:0,allocated:0};
  state.stock_inventory.forEach(function(inv){var p=findById_(state.products,inv.product_id)||{};WMS_BUCKETS.forEach(function(b){var q=n_(inv[b]);composition[b]+=q;totalStock+=q;value+=q*n_(p.cost_price);});});
  var today=Utilities.formatDate(new Date(),WMS_TZ,'yyyy-MM-dd');var masuk=0,keluar=0;
  state.stock_movements.forEach(function(m){if(localDateKey_(m.created_at)===today){if(m.movement_type==='Goods Receipt')masuk+=n_(m.qty_in);if(m.movement_type==='Stock Out')keluar+=n_(m.qty_out);if(m.movement_type==='Stock Out Reversal')keluar-=n_(m.qty_in);}});keluar=Math.max(0,keluar);
  var transit=0,transitPO={};state.shipments.filter(function(s){return ['In Transit','Arrived','Customs'].indexOf(s.status)>=0;}).forEach(function(s){if(transitPO[s.po_id])return;transitPO[s.po_id]=true;var lines=state.purchase_order_details.filter(function(d){return d.po_id===s.po_id;});lines.forEach(function(d){transit+=Math.max(0,n_(d.qty_ordered)-n_(d.qty_received));});});
  var availableByProduct={};state.stock_inventory.forEach(function(x){availableByProduct[x.product_id]=(availableByProduct[x.product_id]||0)+n_(x.available);});
  var lowStock=products.filter(function(p){var min=n_(p.min_stock);return min>0&&(availableByProduct[p.id]||0)<=min;}).map(function(p){return {product_id:p.id,sku:p.sku,name:p.name,qty_available:availableByProduct[p.id]||0,min_stock:n_(p.min_stock)};}).sort(function(a,b){return a.qty_available-b.qty_available;});
  var chart7d=[];for(var d=6;d>=0;d--){var dt=new Date();dt.setDate(dt.getDate()-d);var key=Utilities.formatDate(dt,WMS_TZ,'yyyy-MM-dd');var inQty=0,outQty=0;state.stock_movements.forEach(function(m){if(localDateKey_(m.created_at)===key){if(m.movement_type==='Goods Receipt')inQty+=n_(m.qty_in);if(m.movement_type==='Stock Out')outQty+=n_(m.qty_out);if(m.movement_type==='Stock Out Reversal')outQty-=n_(m.qty_in);}});chart7d.push({label:Utilities.formatDate(dt,WMS_TZ,'dd MMM'),masuk:inQty,keluar:Math.max(0,outQty)});}
  var skuMap={};products.forEach(function(p){skuMap[p.id]=p.sku;});
  var recent=state.stock_movements.slice().sort(descDate_('created_at')).slice(0,10).map(function(m){return Object.assign({},m,{sku:skuMap[m.product_id]||''});});
  return {kpi:{totalSkuAktif:products.length,totalStok:totalStock,nilaiPersediaan:value,masukHariIni:masuk,keluarHariIni:keluar,dalamPerjalanan:transit,menungguQC:composition.qc,barangRusak:composition.damaged,stokMinimum:lowStock.length},composition:composition,chart7d:chart7d,recentMovements:recent,lowStock:lowStock};
}
function reportTablesForRead_(reportId) {
  var map={
    current_stock:['users','products','categories','locations','stock_inventory'],low_stock:['users','products','categories','locations','stock_inventory'],damaged:['users','products','categories','locations','stock_inventory'],
    goods_in:['users','products','categories','suppliers','goods_receipts','goods_receipt_details','purchase_orders'],
    goods_out:['users','products','locations','stock_out','stock_out_details'],
    stock_card:['users','products','locations','stock_movements'],transactions:['users','products','locations','stock_movements'],
    opname_variance:['users','products','locations','stock_opname','stock_opname_details'],
    purchases:['users','products','suppliers','purchase_orders','purchase_order_details'],
    shipments:['users','suppliers','purchase_orders','shipments']
  };
  return map[reportId]||['users'];
}
function getReport(token,reportId,filters) {
  var state=repoReadForCall_(reportTablesForRead_(reportId));requireUser_(token,state);filters=filters||{};
  var products=state.products,categories=state.categories,suppliers=state.suppliers;
  var pmap=mapById_(products),cmap=mapById_(categories),smap=mapById_(suppliers),lmap=mapById_(state.locations);
  var rows=[],columns=[];
  function col(key,label,type){return {key:key,label:label,type:type||'text'};}
  function productOk(pid){var p=pmap[pid];return (!filters.product_id||filters.product_id===pid)&&(!filters.category_id||(p&&p.category_id===filters.category_id));}
  function dateOk(value){var k=localDateKey_(value);return (!filters.date_from||k>=filters.date_from)&&(!filters.date_to||k<=filters.date_to);}
  if(reportId==='current_stock'||reportId==='low_stock'||reportId==='damaged'){
    columns=[col('sku','SKU'),col('product','Produk'),col('category','Kategori'),col('location','Lokasi'),col('available','Tersedia','number'),col('qc','QC','number'),col('damaged','Rusak','number'),col('rejected','Ditolak','number'),col('allocated','Alokasi','number'),col('total','Total','number'),col('min_stock','Min','number'),col('cost_value','Nilai Persediaan','number')];
    if(reportId==='low_stock'){
      var stockTotals={};state.stock_inventory.forEach(function(x){if(!productOk(x.product_id))return;var a=stockTotals[x.product_id]||(stockTotals[x.product_id]={available:0,qc:0,damaged:0,rejected:0,allocated:0,total:0});WMS_BUCKETS.forEach(function(b){a[b]+=n_(x[b]);a.total+=n_(x[b]);});});
      products.filter(function(p){return productOk(p.id);}).forEach(function(p){var x=stockTotals[p.id]||{available:0,qc:0,damaged:0,rejected:0,allocated:0,total:0};if(n_(p.min_stock)<=0||x.available>n_(p.min_stock))return;rows.push({sku:p.sku||'',product:p.name||'',category:(cmap[p.category_id]||{}).name||'',location:'Semua lokasi',available:x.available,qc:x.qc,damaged:x.damaged,rejected:x.rejected,allocated:x.allocated,total:x.total,min_stock:n_(p.min_stock),cost_value:x.total*n_(p.cost_price)});});
    } else {
      state.stock_inventory.forEach(function(x){var p=pmap[x.product_id]||{};if(!productOk(x.product_id))return;if(reportId==='damaged'&&n_(x.damaged)<=0)return;var total=WMS_BUCKETS.reduce(function(a,b){return a+n_(x[b]);},0);rows.push({sku:p.sku||'',product:p.name||'',category:(cmap[p.category_id]||{}).name||'',location:(lmap[x.location_id]||{}).code||'',available:n_(x.available),qc:n_(x.qc),damaged:n_(x.damaged),rejected:n_(x.rejected),allocated:n_(x.allocated),total:total,min_stock:n_(p.min_stock),cost_value:total*n_(p.cost_price)});});
    }
  } else if(reportId==='goods_in'){
    columns=[col('date','Tanggal'),col('gr_number','No. GR'),col('po_number','No. PO'),col('invoice','Invoice'),col('sku','SKU'),col('product','Produk'),col('supplier','Supplier'),col('qty_received','Fisik','number'),col('qty_passed','Lolos QC','number'),col('qty_damaged','Rusak','number'),col('qty_rejected','Ditolak','number'),col('qty_qc','Menunggu QC','number'),col('user','Petugas')];
    state.goods_receipt_details.forEach(function(d){var gr=findById_(state.goods_receipts,d.gr_id)||{},po=findById_(state.purchase_orders,gr.po_id)||{},p=pmap[d.product_id]||{};if(!productOk(d.product_id)||!dateOk(gr.receipt_date)||(filters.supplier_id&&po.supplier_id!==filters.supplier_id))return;rows.push({date:gr.receipt_date,gr_number:gr.gr_number,po_number:po.po_number||'',invoice:gr.invoice_no||'',sku:p.sku||'',product:p.name||'',supplier:(smap[po.supplier_id]||{}).name||'',qty_received:n_(d.qty_received),qty_passed:n_(d.qty_passed),qty_damaged:n_(d.qty_damaged),qty_rejected:n_(d.qty_rejected),qty_qc:n_(d.qty_qc),user:gr.created_by||''});});
  } else if(reportId==='goods_out'){
    columns=[col('date','Tanggal'),col('out_number','No. Pengeluaran'),col('so_reference','Referensi SO'),col('customer','Customer'),col('sku','SKU'),col('product','Produk'),col('location','Lokasi'),col('qty_requested','Diminta','number'),col('qty_issued','Dikeluarkan','number'),col('status','Status'),col('user','Petugas')];
    state.stock_out_details.forEach(function(d){var h=findById_(state.stock_out,d.stock_out_id)||{},p=pmap[d.product_id]||{};if(!productOk(d.product_id)||!dateOk(h.out_date))return;rows.push({date:h.out_date,out_number:h.out_number,so_reference:h.so_reference,customer:h.customer,sku:p.sku||'',product:p.name||'',location:(lmap[d.location_id]||{}).code||'',qty_requested:n_(d.qty_requested),qty_issued:n_(d.qty_issued),status:h.status,user:h.created_by||''});});
  } else if(reportId==='stock_card'||reportId==='transactions'){
    columns=[col('date','Tanggal'),col('reference','Referensi'),col('type','Tipe'),col('sku','SKU'),col('product','Produk'),col('location','Lokasi'),col('bucket','Bucket'),col('qty_in','Masuk','number'),col('qty_out','Keluar','number'),col('balance','Saldo','number'),col('user','Pengguna'),col('notes','Catatan')];
    state.stock_movements.forEach(function(m){var p=pmap[m.product_id]||{};if(!productOk(m.product_id)||!dateOk(m.created_at))return;rows.push({date:m.created_at,reference:m.ref_number,type:m.movement_type,sku:p.sku||'',product:p.name||'',location:(lmap[m.location_id]||{}).code||'',bucket:m.bucket,qty_in:n_(m.qty_in),qty_out:n_(m.qty_out),balance:n_(m.balance_after),user:m.created_by,notes:m.notes});});
  } else if(reportId==='opname_variance'){
    columns=[col('date','Tanggal'),col('opname_number','No. Opname'),col('sku','SKU'),col('product','Produk'),col('location','Lokasi'),col('system_qty','Stok Sistem','number'),col('physical_qty','Stok Fisik','number'),col('difference','Selisih','number'),col('notes','Catatan'),col('user','Petugas')];
    state.stock_opname_details.forEach(function(d){var h=findById_(state.stock_opname,d.opname_id)||{},p=pmap[d.product_id]||{};if(!productOk(d.product_id)||!dateOk(h.opname_date))return;rows.push({date:h.opname_date,opname_number:h.opname_number,sku:p.sku||'',product:p.name||'',location:(lmap[d.location_id]||{}).code||'',system_qty:n_(d.system_qty),physical_qty:n_(d.physical_qty),difference:n_(d.difference),notes:d.notes||'',user:h.created_by||''});});
  } else if(reportId==='purchases'){
    columns=[col('date','Tanggal'),col('po_number','No. PO'),col('supplier','Supplier'),col('sku','SKU'),col('product','Produk'),col('qty_ordered','Qty Pesan','number'),col('qty_received','Qty Diterima','number'),col('unit_price','Harga / Unit','number'),col('line_total','Subtotal','number'),col('currency','Mata Uang'),col('status','Status')];
    state.purchase_order_details.forEach(function(d){var h=findById_(state.purchase_orders,d.po_id)||{},p=pmap[d.product_id]||{};if(!productOk(d.product_id)||!dateOk(h.order_date)||(filters.supplier_id&&h.supplier_id!==filters.supplier_id))return;rows.push({date:h.order_date,po_number:h.po_number,supplier:(smap[h.supplier_id]||{}).name||'',sku:p.sku||'',product:p.name||'',qty_ordered:n_(d.qty_ordered),qty_received:n_(d.qty_received),unit_price:n_(d.unit_price),line_total:n_(d.line_total),currency:h.currency,status:h.status});});
  } else if(reportId==='shipments'){
    columns=[col('shipment_number','No. Shipment'),col('po_number','No. PO'),col('supplier','Supplier'),col('invoice_no','Invoice'),col('bl_awb','BL/AWB'),col('container_no','Container'),col('origin_country','Negara Asal'),col('origin_port','Pelabuhan Asal'),col('destination_port','Pelabuhan Tujuan'),col('etd','ETD'),col('eta','ETA'),col('status','Status')];
    state.shipments.forEach(function(h){var po=findById_(state.purchase_orders,h.po_id)||{};if(filters.supplier_id&&po.supplier_id!==filters.supplier_id)return;if(filters.date_from&&String(h.etd||'')<filters.date_from)return;if(filters.date_to&&String(h.etd||'')>filters.date_to)return;rows.push({shipment_number:h.shipment_number,po_number:po.po_number||'',supplier:(smap[po.supplier_id]||{}).name||'',invoice_no:h.invoice_no,bl_awb:h.bl_awb,container_no:h.container_no,origin_country:h.origin_country,origin_port:h.origin_port,destination_port:h.destination_port,etd:h.etd,eta:h.eta,status:h.status});});
  } else throw new Error('Jenis laporan tidak dikenal.');
  return {columns:columns,rows:rows};
}

/* ------------------------- Small internal helpers ------------------------- */
function withTxn_(token,roles,tables,callback) {
  var lock=LockService.getScriptLock();lock.waitLock(30000);
  try { var state=repoReadAll_();var user=requireUser_(token,state);requireRole_(user,roles);var result=callback(state,user);repoCommitAll_(state,tables);return clone_(result); }
  finally { lock.releaseLock(); }
}
function repoReadForCall_(tables) { return typeof repoReadTables_==='function'?repoReadTables_(tables):repoReadAll_(); }
function ensureWmsSchema_() { if(typeof repoEnsureSchema_==='function')repoEnsureSchema_(); }
function assertManualSetup_(){var active='',effective='';try{active=Session.getActiveUser().getEmail();effective=Session.getEffectiveUser().getEmail();}catch(e){}if(!active||!effective||active!==effective)throw new Error('Setup hanya dapat dijalankan langsung oleh pemilik/developer dari Apps Script Editor atau menu Google Sheet.');}
function seedInitialData_(s) {
  if(s.roles.length||s.users.length||s.products.length)return;
  var now=nowIso_();
  s.roles=[{id:'role-admin',name:'Admin',permissions:['*'],created_at:now},{id:'role-supervisor',name:'Supervisor',permissions:['read','transactions','approve_adjustments'],created_at:now},{id:'role-warehouse',name:'Staff Gudang',permissions:['read','receiving','stock_out','opname'],created_at:now},{id:'role-qc',name:'QC',permissions:['read','quality_control'],created_at:now}];
  // Precomputed hashes avoid KDF work during first-run setup.
  s.users=WMS_BOOTSTRAP_USERS_.map(function(x){return {id:uuid_(),username:x.username,name:x.name,role:x.role,password_salt:x.salt,password_hash:x.hash,active:true,created_at:now,updated_at:now};});
  var cat1={id:uuid_(),code:'ELEKTRONIK',name:'Elektronik & Aksesori',description:'Perangkat elektronik dan aksesorinya',active:true,created_at:now,updated_at:now};
  var cat2={id:uuid_(),code:'PERLENGKAPAN',name:'Perlengkapan',description:'Perlengkapan kantor dan rumah',active:true,created_at:now,updated_at:now};s.categories=[cat1,cat2];
  var unit1={id:uuid_(),code:'PCS',name:'Pieces',description:'Satuan unit',active:true,created_at:now,updated_at:now};var unit2={id:uuid_(),code:'BOX',name:'Box',description:'Karton / box',active:true,created_at:now,updated_at:now};s.units=[unit1,unit2];
  var sup1={id:uuid_(),code:'SUP-001',name:'Shenzhen Global Trading Co.',country:'China',contact:'Lina Chen',email:'sales@example.cn',phone:'+86-755-555-0199',address:'Nanshan, Shenzhen',active:true,created_at:now,updated_at:now};var sup2={id:uuid_(),code:'SUP-002',name:'Nusantara Import Partners',country:'Indonesia',contact:'Budi Santoso',email:'ops@example.id',phone:'+62-21-555-0123',address:'Jakarta',active:true,created_at:now,updated_at:now};s.suppliers=[sup1,sup2];
  var loc1={id:uuid_(),code:'A-01-01',name:'Rak A · Level 1',zone:'A',rack:'01',bin:'01',active:true,created_at:now,updated_at:now};var loc2={id:uuid_(),code:'A-01-02',name:'Rak A · Level 2',zone:'A',rack:'01',bin:'02',active:true,created_at:now,updated_at:now};var loc3={id:uuid_(),code:'QC-01',name:'Area Quality Control',zone:'QC',rack:'01',bin:'01',active:true,created_at:now,updated_at:now};s.locations=[loc1,loc2,loc3];
  var products=[
    {sku:'WMS-1001',name:'Mouse Wireless 2.4G',category_id:cat1.id,unit_id:unit1.id,brand:'Nexa',barcode:'8991001001001',cost_price:85000,min_stock:12,max_stock:120,qty:36,loc:loc1.id},
    {sku:'WMS-1002',name:'Keyboard Mechanical Compact',category_id:cat1.id,unit_id:unit1.id,brand:'Nexa',barcode:'8991001001002',cost_price:245000,min_stock:10,max_stock:80,qty:8,loc:loc1.id},
    {sku:'WMS-1003',name:'USB-C Hub 7-in-1',category_id:cat1.id,unit_id:unit1.id,brand:'Orbit',barcode:'8991001001003',cost_price:325000,min_stock:6,max_stock:60,qty:14,loc:loc2.id},
    {sku:'WMS-2001',name:'Adjustable Monitor Stand',category_id:cat2.id,unit_id:unit1.id,brand:'Forma',barcode:'8991002001001',cost_price:175000,min_stock:5,max_stock:40,qty:0,loc:loc2.id}
  ];
  s.products=products.map(function(x){var p={id:uuid_(),sku:x.sku,name:x.name,category_id:x.category_id,unit_id:x.unit_id,brand:x.brand,barcode:x.barcode,cost_price:x.cost_price,min_stock:x.min_stock,max_stock:x.max_stock,active:true,created_at:now,updated_at:now};if(x.qty>0){var inv={id:uuid_(),product_id:p.id,location_id:x.loc,available:x.qty,qc:0,damaged:0,rejected:0,allocated:0,updated_at:now};s.stock_inventory.push(inv);s.stock_movements.push({id:uuid_(),product_id:p.id,location_id:x.loc,movement_type:'Opening Balance',ref_number:'OPEN-2026-0001',bucket:'available',qty_in:x.qty,qty_out:0,balance_after:x.qty,notes:'Saldo awal migrasi / seed demo',created_by:'system',created_at:now,reversal_of:''});}return p;});
  var mouse=s.products[0],hub=s.products[2];
  var poId=uuid_();var poNo='PO-'+Utilities.formatDate(new Date(),WMS_TZ,'yyyy')+'-0001';
  s.purchase_orders.push({id:poId,po_number:poNo,supplier_id:sup1.id,order_date:Utilities.formatDate(new Date(),WMS_TZ,'yyyy-MM-dd'),currency:'USD',total_amount:5000,status:'Confirmed',notes:'Contoh PO import dalam perjalanan',created_by:'admin',created_at:now,updated_at:now,idempotency_key:'seed-po'});
  s.purchase_order_details.push({id:uuid_(),po_id:poId,product_id:mouse.id,qty_ordered:40,qty_received:0,unit_price:85,line_total:3400,created_at:now},{id:uuid_(),po_id:poId,product_id:hub.id,qty_ordered:5,qty_received:0,unit_price:320,line_total:1600,created_at:now});
  var shipmentId=uuid_();s.shipments.push({id:shipmentId,shipment_number:'SHP-'+Utilities.formatDate(new Date(),WMS_TZ,'yyyy')+'-0001',po_id:poId,invoice_no:'INV-CN-2026-045',packing_list_no:'PL-CN-2026-045',bl_awb:'COSU1234567890',container_no:'TGHU7654321',origin_country:'China',origin_port:'Yantian',destination_port:'Tanjung Priok',etd:Utilities.formatDate(new Date(),WMS_TZ,'yyyy-MM-dd'),eta:null,document_url:'',status:'In Transit',created_by:'admin',created_at:now,updated_at:now,idempotency_key:'seed-shipment'});
  auditWrite_(s,{username:'system'},'SEED','system','Data awal demo Import WMS dibuat.');
}
function auditWrite_(state,user,action,entityId,details){
  if(!state.audit_logs)state.audit_logs=[];state.audit_logs.push({id:uuid_(),entity_type:action,entity_id:String(entityId||''),action:action,details:clean_(details,1200),created_by:user.username||'system',created_at:nowIso_()});
}
function firstActiveLocation_(state){for(var i=0;i<state.locations.length;i++)if(isActive_(state.locations[i].active))return state.locations[i].id;return '';}
function findInventory_(state,pid,lid){for(var i=0;i<state.stock_inventory.length;i++)if(state.stock_inventory[i].product_id===pid&&state.stock_inventory[i].location_id===lid)return state.stock_inventory[i];return null;}
function findById_(rows,id){if(!id)return null;for(var i=0;i<(rows||[]).length;i++)if(String(rows[i].id)===String(id))return rows[i];return null;}
function mapById_(rows){var o={};(rows||[]).forEach(function(r){o[r.id]=r;});return o;}
function nextNumber_(rows,key,prefix){var year=Utilities.formatDate(new Date(),WMS_TZ,'yyyy'),re=new RegExp('^'+prefix+'-'+year+'-(\\d+)$'),max=0;(rows||[]).forEach(function(r){var m=String(r[key]||'').match(re);if(m)max=Math.max(max,Number(m[1]));});return prefix+'-'+year+'-'+('0000'+(max+1)).slice(-4);}
function idemSeen_(rows,key){return !!(key&&findIdem_(rows,key));}
function requireIdempotencyKey_(key){var value=clean_(key,100);if(!value)throw new Error('Kunci idempotensi wajib diisi untuk mencegah transaksi ganda.');return value;}
function findIdem_(rows,key){if(!key)return null;for(var i=0;i<(rows||[]).length;i++)if(rows[i].idempotency_key===key)return rows[i];return null;}
function validDate_(value,label){var s=String(value||''),d=/^\d{4}-\d{2}-\d{2}$/.test(s)?new Date(s+'T00:00:00Z'):null;if(!d||isNaN(d.getTime())||d.toISOString().slice(0,10)!==s)throw new Error((label||'Tanggal')+' tidak valid.');return s;}
function filterDates_(rows,from,to,key){return rows.filter(function(r){var d=localDateKey_(r[key]);return (!from||d>=from)&&(!to||d<=to);});}
function localDateKey_(value){if(!value)return '';var s=String(value);if(/^\d{4}-\d{2}-\d{2}$/.test(s))return s;var d=value instanceof Date?value:new Date(value);if(isNaN(d.getTime()))return s.slice(0,10);return Utilities.formatDate(d,WMS_TZ,'yyyy-MM-dd');}
function descDate_(key){return function(a,b){return String(b[key]||'').localeCompare(String(a[key]||''));};}
function clean_(v,max){if(v===undefined||v===null)return '';var s=String(v).trim();if(max&&s.length>max)s=s.slice(0,max);return s;}
function n_(v){var n=Number(v);return isFinite(n)?n:0;}
function isActive_(v){return !(v===false||String(v).toLowerCase()==='false'||Number(v)===0);}
function nowIso_(){return new Date().toISOString();}
function uuid_(){return Utilities.getUuid();}
function clone_(x){return JSON.parse(JSON.stringify(x));}
