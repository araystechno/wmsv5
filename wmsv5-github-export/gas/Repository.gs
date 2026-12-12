/* Import WMS · Google Sheets repository adapter */
var WMS_SHEET_FIELDS_ = {
  roles:['id','name','permissions','created_at'],
  users:['id','username','name','role','password_salt','password_hash','active','created_at','updated_at','updated_by'],
  categories:['id','code','name','description','active','created_at','updated_at','updated_by'],
  units:['id','code','name','description','active','created_at','updated_at','updated_by'],
  suppliers:['id','code','name','country','contact','email','phone','address','active','created_at','updated_at','updated_by'],
  products:['id','sku','name','category_id','unit_id','brand','barcode','cost_price','min_stock','max_stock','active','created_at','updated_at','updated_by'],
  locations:['id','code','name','zone','rack','bin','active','created_at','updated_at','updated_by'],
  purchase_orders:['id','po_number','supplier_id','order_date','currency','total_amount','status','notes','created_by','created_at','updated_at','updated_by','idempotency_key'],
  purchase_order_details:['id','po_id','product_id','qty_ordered','qty_received','unit_price','line_total','created_at'],
  shipments:['id','shipment_number','po_id','invoice_no','packing_list_no','bl_awb','container_no','origin_country','origin_port','destination_port','etd','eta','document_url','status','created_by','created_at','updated_at','idempotency_key'],
  import_documents:['id','shipment_id','document_type','document_name','document_url','created_by','created_at'],
  goods_receipts:['id','gr_number','po_id','po_number','shipment_id','receipt_date','invoice_no','total_received','total_passed','status','notes','created_by','created_at','idempotency_key'],
  goods_receipt_details:['id','gr_id','po_detail_id','product_id','location_id','qty_received','qty_passed','qty_damaged','qty_rejected','qty_qc','note','created_at'],
  quality_control:['id','gr_detail_id','inspected_by','inspection_date','qty_passed','qty_damaged','qty_rejected','qty_pending','note','photo_url','created_at'],
  stock_inventory:['id','product_id','location_id','available','qc','damaged','rejected','allocated','updated_at'],
  stock_movements:['id','product_id','location_id','movement_type','ref_number','bucket','qty_in','qty_out','balance_after','notes','created_by','created_at','reversal_of'],
  stock_out:['id','out_number','out_date','so_reference','customer','total_requested','total_issued','status','notes','created_by','created_at','updated_at','updated_by','idempotency_key'],
  stock_out_details:['id','stock_out_id','product_id','location_id','qty_requested','qty_issued','location_code','created_at'],
  stock_opname:['id','opname_number','opname_date','created_by','notes','status','line_count','difference_count','created_at','idempotency_key'],
  stock_opname_details:['id','opname_id','product_id','location_id','system_qty','physical_qty','difference','location_code','notes','created_at'],
  stock_adjustments:['id','adjustment_number','opname_id','opname_detail_id','product_id','location_id','difference','reason','status','created_by','created_at','reviewed_by','reviewed_at','review_note'],
  audit_logs:['id','entity_type','entity_id','action','details','created_by','created_at']
};
var WMS_SHEET_JSON_FIELDS_ = {roles:['permissions']};
var WMS_SHEET_NUM_FIELDS_ = {
  purchase_orders:['total_amount'],purchase_order_details:['qty_ordered','qty_received','unit_price','line_total'],
  goods_receipts:['total_received','total_passed'],goods_receipt_details:['qty_received','qty_passed','qty_damaged','qty_rejected','qty_qc'],
  stock_inventory:['available','qc','damaged','rejected','allocated'],
  stock_movements:['qty_in','qty_out','balance_after'],stock_out:['total_requested','total_issued'],
  stock_out_details:['qty_requested','qty_issued'],stock_opname:['line_count','difference_count'],
  stock_opname_details:['system_qty','physical_qty','difference'],stock_adjustments:['difference'],
  products:['cost_price','min_stock','max_stock']
};
var WMS_SHEET_BOOL_FIELDS_ = {users:['active'],categories:['active'],units:['active'],suppliers:['active'],products:['active'],locations:['active']};
function repoSpreadsheet_(){
  var id=PropertiesService.getScriptProperties().getProperty('WMS_SPREADSHEET_ID');
  if(id)return SpreadsheetApp.openById(id);
  var active=SpreadsheetApp.getActiveSpreadsheet();
  if(active)return active;
  throw new Error('Spreadsheet belum dikonfigurasi. Buat/buka Google Sheet, jalankan setupWms(), atau set Script Property WMS_SPREADSHEET_ID.');
}
function repoEnsureSchema_(){
  var ss=repoSpreadsheet_();
  WMS_TABLES.forEach(function(table){
    var headers=WMS_SHEET_FIELDS_[table];var sh=ss.getSheetByName(table);
    if(!sh)sh=ss.insertSheet(table);
    if(sh.getLastRow()===0){sh.getRange(1,1,1,headers.length).setValues([headers]);sh.setFrozenRows(1);sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#0b2545').setFontColor('#ffffff');return;}
    var existing=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),headers.length)).getValues()[0].map(String);
    var missing=headers.filter(function(h){return existing.indexOf(h)<0;});
    if(missing.length){var start=sh.getLastColumn()+1;sh.getRange(1,start,1,missing.length).setValues([missing]);sh.getRange(1,start,1,missing.length).setFontWeight('bold').setBackground('#0b2545').setFontColor('#ffffff');}
    sh.setFrozenRows(1);
  });
}
// Return the normalized state shape while reading only requested tabs. All readers
// must list every dependency; unselected tables are intentionally empty arrays.
function repoReadAll_(){return repoReadTables_(WMS_TABLES);}
function repoReadTables_(tables){
  var ss=repoSpreadsheet_(),state={},selected=tables&&tables.length?tables:WMS_TABLES,seen={};
  WMS_TABLES.forEach(function(table){state[table]=[];});
  selected.forEach(function(table){
    if(WMS_TABLES.indexOf(table)<0)throw new Error('Tabel tidak diizinkan: '+table);
    if(seen[table])return;seen[table]=true;
    var sh=ss.getSheetByName(table);if(!sh)throw new Error('Sheet '+table+' tidak ditemukan. Jalankan setupWms() dari Apps Script Editor.');
    var fields=WMS_SHEET_FIELDS_[table],last=sh.getLastRow(),width=sh.getLastColumn();
    if(last<1||width<1)throw new Error('Sheet '+table+' belum memiliki header. Jalankan setupWms() dari Apps Script Editor.');
    var header=sh.getRange(1,1,1,width).getValues()[0].map(String);var positions={};header.forEach(function(h,i){positions[h]=i;});
    var missing=fields.filter(function(f){return positions[f]===undefined;});
    if(missing.length)throw new Error('Skema sheet '+table+' belum lengkap ('+missing.join(', ')+'). Jalankan setupWms() dari Apps Script Editor.');
    if(last<2)return;
    var vals=sh.getRange(2,1,last-1,width).getValues();var rows=[];
    vals.forEach(function(line){if(!line.some(function(v){return v!==''&&v!==null;}))return;var row={};fields.forEach(function(f){var idx=positions[f];var v=idx===undefined?'':line[idx];row[f]=repoDecodeCell_(table,f,v);});if(row.id)rows.push(row);});
    state[table]=rows;
  });
  return state;
}
function repoCommitAll_(state,tables){
  var ss=repoSpreadsheet_(),names=tables&&tables.length?tables:WMS_TABLES;var backups={};
  names.forEach(function(table){var sh=ss.getSheetByName(table);if(!sh)throw new Error('Sheet '+table+' tidak ditemukan. Jalankan setupWms().');backups[table]=sh.getDataRange().getValues();});
  try{names.forEach(function(table){repoWriteTable_(ss,table,state[table]||[]);});SpreadsheetApp.flush();}
  catch(err){
    names.forEach(function(table){try{var sh=ss.getSheetByName(table),old=backups[table];sh.clearContents();if(old.length&&old[0].length)sh.getRange(1,1,old.length,old[0].length).setValues(old);}catch(rollbackErr){console.error('Rollback gagal untuk '+table+': '+rollbackErr);}});
    throw new Error('Penyimpanan transaksi gagal; perubahan dibatalkan sejauh memungkinkan. '+err.message);
  }
}
function repoWriteTable_(ss,table,rows){
  var sh=ss.getSheetByName(table),fields=WMS_SHEET_FIELDS_[table];
  if(!sh)throw new Error('Sheet '+table+' tidak ditemukan.');
  var existing=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),fields.length)).getValues()[0].map(String);var pos={};existing.forEach(function(x,i){pos[x]=i;});
  var requiredMissing=fields.filter(function(x){return pos[x]===undefined;});if(requiredMissing.length)throw new Error('Kolom sheet '+table+' hilang: '+requiredMissing.join(', '));
  var width=sh.getLastColumn();if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,width).clearContent();
  if(!rows.length)return;
  var values=rows.map(function(row){var a=new Array(width).fill('');fields.forEach(function(f){a[pos[f]]=repoEncodeCell_(table,f,row[f]);});return a;});
  sh.getRange(2,1,values.length,width).setValues(values);
}
function repoDecodeCell_(table,field,value){
  if(value instanceof Date){if(['order_date','etd','eta','receipt_date','out_date','opname_date'].indexOf(field)>=0)return Utilities.formatDate(value,WMS_TZ,'yyyy-MM-dd');return value.toISOString();}
  if(WMS_SHEET_JSON_FIELDS_[table]&&WMS_SHEET_JSON_FIELDS_[table].indexOf(field)>=0){if(!value)return [];try{return JSON.parse(value);}catch(e){return [];}}
  if(WMS_SHEET_BOOL_FIELDS_[table]&&WMS_SHEET_BOOL_FIELDS_[table].indexOf(field)>=0){if(value==='')return false;return value===true||String(value).toLowerCase()==='true'||Number(value)===1;}
  if(WMS_SHEET_NUM_FIELDS_[table]&&WMS_SHEET_NUM_FIELDS_[table].indexOf(field)>=0)return value===''||value===null?0:Number(value)||0;
  return value===null?'':value;
}
function repoEncodeCell_(table,field,value){
  if(value===undefined||value===null)return '';
  if(WMS_SHEET_JSON_FIELDS_[table]&&WMS_SHEET_JSON_FIELDS_[table].indexOf(field)>=0)return JSON.stringify(value);
  if(WMS_SHEET_NUM_FIELDS_[table]&&WMS_SHEET_NUM_FIELDS_[table].indexOf(field)>=0)return Number(value)||0;
  if(WMS_SHEET_BOOL_FIELDS_[table]&&WMS_SHEET_BOOL_FIELDS_[table].indexOf(field)>=0)return value===true||String(value).toLowerCase()==='true';
  return value;
}
