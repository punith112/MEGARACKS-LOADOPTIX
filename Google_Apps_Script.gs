/* MEGARACKS LoadOptix V1.4 - single-workbook Google Apps Script backend.
 * Standalone setup creates one spreadsheet in your Google Drive.
 * Execute web app as Me; access Anyone.
 * After every code edit: Deploy > Manage deployments > Edit > New version.
 */
var LOADOPTIX_VERSION = '1.4.0';
var WORKBOOK_CACHE = null;
var SESSION_HOURS = 8;
var HEADERS = {
  Vehicles: ['Id','Name','LengthMm','WidthMm','HeightMm','PayloadKg','Source','Custom'],
  Products: ['Id','Name','Sku','RackL','RackW','RackH','RackWeight','CartonL','CartonW','CartonH','CartonTare','RacksPerCarton','Wall','Clearance','Rotation','Stackable','Color','Selected','Target','Min','Max'],
  Plans: ['Id','Name','UpdatedAt','VehicleId','CustomerName','DocumentType','ReferenceType','ReferenceNumber','ProjectReference','Engineer','DocumentAt','PlacedJson','QuantitiesJson','MetricsJson','ConfigJson'],
  Users: ['Username','Salt','PasswordHash','Role','Active'],
  Audit_Log: ['Timestamp','Username','Action','Status','Detail']
};
var INITIAL_ADMIN_HASH = '3377f016ddd504c95232ef233f1f6d4f39891cfceb7607e0ead6743143151d1c';
function ss() {
  if (WORKBOOK_CACHE) return WORKBOOK_CACHE;
  var properties = PropertiesService.getScriptProperties();
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    WORKBOOK_CACHE = active;
    properties.setProperty('LOADOPTIX_SHEET_ID',active.getId());
    return WORKBOOK_CACHE;
  }
  var id = properties.getProperty('LOADOPTIX_SHEET_ID');
  if (id) {
    WORKBOOK_CACHE = SpreadsheetApp.openById(id);
    return WORKBOOK_CACHE;
  }
  WORKBOOK_CACHE = SpreadsheetApp.create('MEGARACKS LoadOptix Data');
  properties.setProperty('LOADOPTIX_SHEET_ID',WORKBOOK_CACHE.getId());
  return WORKBOOK_CACHE;
}
function getSheet(name) {
  var sheet = ss().getSheetByName(name);
  if (!sheet) sheet = ss().insertSheet(name);
  var headers = HEADERS[name];
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else {
    var lastColumn=Math.max(1,sheet.getLastColumn());
    var existing=sheet.getRange(1,1,1,lastColumn).getValues()[0].map(String);
    var missing=headers.filter(function(h){return existing.indexOf(h)<0;});
    if (missing.length) sheet.getRange(1,lastColumn+1,1,missing.length).setValues([missing]).setFontWeight('bold');
  }
  return sheet;
}
function setup() {
  var workbook = ss();
  PropertiesService.getScriptProperties().setProperty('LOADOPTIX_SHEET_ID',workbook.getId());
  Object.keys(HEADERS).forEach(getSheet);
  var users = getSheet('Users');
  if (users.getLastRow() < 2) {
    users.getRange(2,1,1,5).setValues([['admin','loadoptix-admin-v1',INITIAL_ADMIN_HASH,'admin',true]]);
  }
  SpreadsheetApp.flush();
  return 'LoadOptix setup complete. One workbook is ready in Google Drive: '+workbook.getUrl()+' Use the initial admin credentials supplied separately with your package and change the password before shared use.';
}
function getWorkbookInfo() {
  var workbook = ss();
  return {name:workbook.getName(),id:workbook.getId(),url:workbook.getUrl()};
}
/* Edit the placeholder, run once, then remove the plain password from this code. */
function changeAdminPassword() {
  var newPassword = 'PASTE_A_STRONG_NEW_PASSWORD_HERE';
  if (newPassword === 'PASTE_A_STRONG_NEW_PASSWORD_HERE' || newPassword.length < 10) throw new Error('Edit newPassword first; use at least 10 characters.');
  upsertUser('admin',newPassword,'admin');
  return 'Admin password updated. Remove the plain password from the code now.';
}
function upsertUser(username,password,role) {
  var salt = Utilities.getUuid(), hash = passwordHash(salt,password), sheet = getSheet('Users'), values = sheet.getDataRange().getValues();
  for (var i=1;i<values.length;i++) {
    if (String(values[i][0]).toLowerCase() === String(username).toLowerCase()) {
      sheet.getRange(i+1,2,1,4).setValues([[salt,hash,role||values[i][3]||'viewer',true]]);
      return;
    }
  }
  sheet.appendRow([username,salt,hash,role||'viewer',true]);
}
function passwordHash(salt,password) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,salt+':'+password,Utilities.Charset.UTF_8);
  return bytes.map(function(b){ return ('0'+((b+256)%256).toString(16)).slice(-2); }).join('');
}
function output(obj,callback) {
  if (callback) {
    if (!/^[A-Za-z0-9_]+$/.test(callback)) callback = 'callback';
    return ContentService.createTextOutput(callback+'('+JSON.stringify(obj)+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function doGet(e) {
  var action = e && e.parameter ? e.parameter.action || '' : '', callback = e && e.parameter ? e.parameter.callback || '' : '';
  try {
    if (action === 'ping') return output({ok:true,version:LOADOPTIX_VERSION},callback);
    if (action === 'pull') {
      var user = requireSession(e.parameter.token);
      var data = readWorkspace();
      audit(user.username,'pull','ok','Workspace read');
      return output({ok:true,data:data},callback);
    }
    return output({ok:false,error:'Unknown action: '+action},callback);
  } catch (err) { return output({ok:false,error:String(err.message||err)},callback); }
}
function doPost(e) {
  try {
    var body = JSON.parse(e.postData.data || '{}'), action = body.action || '';
    if (action === 'login') return output(login(body.username,body.password));
    if (action === 'logout') {
      if (body.token) CacheService.getScriptCache().remove('session_'+body.token);
      return output({ok:true});
    }
    var user = requireSession(body.token);
    if (action === 'push') {
      if (user.role !== 'admin' && user.role !== 'planner') throw new Error('Viewer role cannot write to the Sheet.');
      var counts = writeWorkspace(body.data||{},user.username);
      return output({ok:true,counts:counts});
    }
    return output({ok:false,error:'Unknown action: '+action});
  } catch (err) { return output({ok:false,error:String(err.message||err)},callback); }
}
function login(username,password) {
  username = String(username||'').trim(); password = String(password||'');
  var cache = CacheService.getScriptCache(), failKey = 'login_fail_'+username.toLowerCase(), locked = cache.get(failKey);
  if (locked && Number(locked) >= 5) throw new Error('Too many failed attempts. Wait five minutes and try again.');
  var rows = getSheet('Users').getDataRange().getValues(), found = null;
  for (var i=1;i<rows.length;i++) {
    if (String(rows[i][0]).toLowerCase() === username.toLowerCase() && (rows[i][4] === true || String(rows[i][4]).toLowerCase() === 'true')) { found=rows[i]; break; }
  }
  var valid = found && passwordHash(String(found[1]),password) === String(found[2]);
  if (!valid) {
    var fails = Number(cache.get(failKey)||0)+1; cache.put(failKey,String(fails),300);
    audit(username,'login','failed','Invalid credentials');
    throw new Error('Invalid username or password.');
  }
  cache.remove(failKey);
  var token = Utilities.getUuid()+Utilities.getUuid()+Utilities.getUuid(), role = String(found[3]||'viewer');
  cache.put('session_'+token,JSON.stringify({username:String(found[0]),role:role}),SESSION_HOURS*3600);
  audit(username,'login','ok','Session created');
  return {ok:true,token:token,user:{username:String(found[0]),role:role},sessionHours:SESSION_HOURS};
}
function requireSession(token) {
  if (!token) throw new Error('Authentication required. Sign in again.');
  var raw = CacheService.getScriptCache().get('session_'+token);
  if (!raw) throw new Error('Session expired or invalid. Sign out and sign in again.');
  return JSON.parse(raw);
}
function audit(username,action,status,detail) {
  try { getSheet('Audit_Log').appendRow([new Date(),username||'',action,status,String(detail||'').slice(0,500)]); } catch (ignore) {}
}
function rowsToObjects(sheet) {
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0], out=[];
  for (var r=1;r<values.length;r++) {
    if (!values[r][0]) continue;
    var obj={}; for (var c=0;c<headers.length;c++) obj[headers[c]]=values[r][c]; out.push(obj);
  }
  return out;
}
function bool(v) { return v===true || String(v).toLowerCase()==='true' || v===1; }
function num(v,fallback) { var n=Number(v); return isFinite(n)?n:fallback; }
function readWorkspace() {
  var vehicles = rowsToObjects(getSheet('Vehicles')).map(function(r){ return {id:String(r.Id),name:String(r.Name),l:num(r.LengthMm,1000),w:num(r.WidthMm,1000),h:num(r.HeightMm,1000),payload:num(r.PayloadKg,1000),source:String(r.Source||'Google Sheet'),custom:bool(r.Custom)}; });
  var products = rowsToObjects(getSheet('Products')).map(function(r){ return {id:String(r.Id),name:String(r.Name),sku:String(r.Sku),rackL:num(r.RackL,1),rackW:num(r.RackW,1),rackH:num(r.RackH,1),rackWeight:num(r.RackWeight,1),cartonL:num(r.CartonL,1),cartonW:num(r.CartonW,1),cartonH:num(r.CartonH,1),cartonTare:num(r.CartonTare,0),racksPerCarton:num(r.RacksPerCarton,1),wall:num(r.Wall,5),clearance:num(r.Clearance,10),rotation:String(r.Rotation||'yaw'),stackable:bool(r.Stackable),color:String(r.Color||'#0064e6'),selected:bool(r.Selected),target:num(r.Target,0),min:num(r.Min,0),max:num(r.Max,50)}; });
  var plans=[], current=null;
  rowsToObjects(getSheet('Plans')).forEach(function(r){
    if (r.Id === '__current__') { try { current=JSON.parse(r.PlacedJson); } catch(e) {} return; }
    try {
      var plan={id:String(r.Id),name:String(r.Name),updatedAt:String(r.UpdatedAt),currentVehicleId:String(r.VehicleId),placed:JSON.parse(r.PlacedJson||'[]'),quantities:JSON.parse(r.QuantitiesJson||'[]'),metrics:JSON.parse(r.MetricsJson||'{}')};
      if (r.ConfigJson) { var config=JSON.parse(r.ConfigJson); for (var key in config) plan[key]=config[key]; }
      plans.push(plan);
    } catch(e) {}
  });
  return {vehicles:vehicles,products:products,plans:plans,current:current};
}
function replaceRows(name,rows) {
  var sheet=getSheet(name), headers=HEADERS[name];
  if (sheet.getLastRow()>1) sheet.getRange(2,1,sheet.getLastRow()-1,headers.length).clearContent();
  if (rows.length) sheet.getRange(2,1,rows.length,headers.length).setValues(rows);
}
function writeWorkspace(data,username) {
  if (!data.vehicles || !data.products || data.vehicles.length>200 || data.products.length>500) throw new Error('Invalid or oversized workspace data.');
  var lock=LockService.getScriptLock(); lock.waitLock(25000);
  try {
    replaceRows('Vehicles',data.vehicles.map(function(v){return [v.id,v.name,v.l,v.w,v.h,v.payload,v.source||'',!!v.custom];}));
    replaceRows('Products',data.products.map(function(p){return [p.id,p.name,p.sku,p.rackL,p.rackW,p.rackH,p.rackWeight,p.cartonL,p.cartonW,p.cartonH,p.cartonTare,p.racksPerCarton,p.wall,p.clearance,p.rotation,!!p.stackable,p.color,!!p.selected,p.target||0,p.min||0,p.max||50];}));
    var planRows=(data.plans||[]).slice(0,500).map(function(p){var customer=p.customer||{},estimate=p.estimate||{},config={vehicles:p.vehicles||[],products:p.products||[],unit:p.unit||'ft',customer:customer,estimate:estimate};return [p.id,p.name,p.updatedAt||new Date().toISOString(),p.currentVehicleId||'',customer.name||'',customer.documentType||'estimation',customer.referenceType||'quotation',customer.referenceNumber||'',customer.reference||'',estimate.engineer||'',estimate.estimatedAt||'',JSON.stringify(p.placed||[]),JSON.stringify(p.quantities||[]),JSON.stringify(p.metrics||{}),JSON.stringify(config)];});
    if (data.current) { var current=data.current,customer=current.customer||{},estimate=current.estimate||{};planRows.push(['__current__','Current workspace',new Date().toISOString(),current.currentVehicleId||'',customer.name||'',customer.documentType||'estimation',customer.referenceType||'quotation',customer.referenceNumber||'',customer.reference||'',estimate.engineer||'',estimate.estimatedAt||'',JSON.stringify(current),'[]','{}','{}']); }
    replaceRows('Plans',planRows); SpreadsheetApp.flush();
    var counts={vehicles:data.vehicles.length,products:data.products.length,plans:(data.plans||[]).length}; audit(username,'push','ok',JSON.stringify(counts)); return counts;
  } finally { lock.releaseLock(); }
}
