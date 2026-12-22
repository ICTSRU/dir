/**
 * Companies Contact Directory — دليل بيانات الاتصال للشركات
 * Version 2.7 · SRU ICTD / ITOC
 * Container-bound Apps Script (attached to the backend Google Sheet).
 * Deploy: Web app · Execute as "Me (owner)" · Access "Anyone within sr.edu.sa" — real access is enforced by the Users tab.
 */
var APP_VERSION   = '2.7';
var ALLOWED_DOMAIN = 'sr.edu.sa';
var ADMINS        = ['m.elmahdy@sr.edu.sa'];          // can delete + manage lists
var SHEET_ID      = '1MNUvpltartNl8A0Iak0V3TbbWBQ38Qs8TAWQTBHD0ks';
var TAB_DATA = 'Companies', TAB_LOG = 'AccessLog', TAB_LISTS = 'Lists';
var HEADERS = ['ID','Company','Company_EN','Category','Contact_Name','Job_Title','Mobile','Phone','Extension','Email','Website','City','Address','Notes','Status','CreatedBy','CreatedAt','UpdatedBy','UpdatedAt','ImportBatch','Key'];
var DEFAULT_CATS = ['مورد / Vendor','مقاول / Contractor','جهة حكومية / Government','شريك أكاديمي / Academic Partner','اتصالات / Telecom','استشارات / Consulting','أخرى / Other'];

function ss_(){ return SpreadsheetApp.openById(SHEET_ID); }
function user_(){ return (Session.getActiveUser().getEmail() || '').toLowerCase(); }
function allowed_(e){ return !!e && e.slice(-('@'+ALLOWED_DOMAIN).length) === '@'+ALLOWED_DOMAIN; }
/* ---------- Roles & permissions ----------
 * Viewer : view, search, export, print
 * Editor : Viewer + add / edit contacts
 * Admin  : Editor + delete, bulk import / undo, manage users
 * Only people listed (and Active) in the Users tab can open the platform. ADMINS below are always Admin (cannot be locked out). */
var TAB_USERS = 'Users';
var USER_HEADERS = ['Email','Name','Role','Sector','Active','AddedBy','AddedAt'];
var ROLES = ['Admin','Editor','Viewer'];
var RANK = { Viewer:1, Editor:2, Admin:3 };
var SEED_USERS = [
  ['nabounar@sr.edu.sa','Dr. Nasser Abounar','Admin','ICTD'],
  ['m.elmahdy@sr.edu.sa','Mohamed ElMahdy','Admin','ITOC'],
  ['m.nawaz@sr.edu.sa','Mohamed Nawaz','Editor','NOC'],
  ['m.omar@sr.edu.sa','Mohamed Omar','Editor','DSSC'],
  ['m.saleh@sr.edu.sa','Mohamed Saleh','Editor','AAU'],
  ['a.alrowedan@sr.edu.sa','Ammar Alrowedan','Viewer','DSSC'],
  ['n.alrashidi@sr.edu.sa','Nayed Alrashidi','Viewer','DSSC'],
  ['a.alawaji@sr.edu.sa','Abd Alazez Alawaji','Viewer','DSSC'],
  ['a.alaqeel@sr.edu.sa','Azzam Alaqeel','Viewer','DSSC'],
  ['a.alolayan@sr.edu.sa','Asma Alolayan','Viewer','DSSC'],
  ['s.albusayli@sr.edu.sa','Shath Albusyli','Viewer','DSSC'],
  ['i.almutairi@sr.edu.sa','Inshrah Almutairi','Viewer','DSSC']
];
function isAdmin_(e){ return ADMINS.some(function(x){ return x.toLowerCase()===e; }); }
function usersRows_(){
  var t = ss_().getSheetByName(TAB_USERS); if(!t || t.getLastRow()<2) return [];
  return t.getRange(2,1,t.getLastRow()-1,USER_HEADERS.length).getValues().map(function(r,i){
    var o={row:i+2}; USER_HEADERS.forEach(function(h,j){ var v=r[j]; o[h]= v instanceof Date ? Utilities.formatDate(v,Session.getScriptTimeZone(),'yyyy-MM-dd HH:mm') : String(v==null?'':v).trim(); });
    o.Email = o.Email.toLowerCase(); return o;
  }).filter(function(o){ return o.Email; });
}
function roleOf_(e){
  var role = null;
  usersRows_().forEach(function(u){ if(u.Email===e && String(u.Active).toLowerCase()!=='no' && ROLES.indexOf(u.Role)>-1) role = u.Role; });
  if(isAdmin_(e)) role = 'Admin';
  return role;
}
function guard_(min){
  var e = user_(); if(!allowed_(e)) throw new Error('غير مصرح — Access restricted to @'+ALLOWED_DOMAIN);
  var r = roleOf_(e);
  if(!r) throw new Error('ليس لديك صلاحية الدخول إلى المنصة — تواصل مع مشرف المنصة · You are not on the access list');
  if(min && RANK[r] < RANK[min]) throw new Error('صلاحيتك ('+r+') لا تسمح بهذا الإجراء — Requires '+min);
  return e;
}
function perms_(r){ return { edit: RANK[r]>=2, del: RANK[r]>=3, imp: RANK[r]>=3, users: RANK[r]>=3 }; }

/** Run once from the editor to create tabs/headers. Safe to re-run. */
function setup(){
  var ss = ss_();
  var d = ss.getSheetByName(TAB_DATA) || ss.getSheets()[0].setName(TAB_DATA);
  // make sure the sheet is wide enough for every column (older sheets were created with fewer columns)
  if(d.getMaxColumns() < HEADERS.length) d.insertColumnsAfter(d.getMaxColumns(), HEADERS.length - d.getMaxColumns());
  d.getRange(1,1,1,HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#4a1f8a').setFontColor('#fff');
  d.setFrozenRows(1);
  var l = ss.getSheetByName(TAB_LOG) || ss.insertSheet(TAB_LOG);
  if(l.getLastRow()===0){ l.appendRow(['Email','Date','Time','Version']); l.getRange(1,1,1,4).setFontWeight('bold'); l.setFrozenRows(1); }
  var u = ss.getSheetByName(TAB_USERS) || ss.insertSheet(TAB_USERS);
  if(u.getLastRow()===0){
    u.appendRow(USER_HEADERS); u.getRange(1,1,1,USER_HEADERS.length).setFontWeight('bold').setBackground('#4a1f8a').setFontColor('#fff'); u.setFrozenRows(1);
    var now0 = new Date();
    u.getRange(2,1,SEED_USERS.length,USER_HEADERS.length).setValues(SEED_USERS.map(function(x){ return [x[0],x[1],x[2],x[3],'Yes','seed',now0]; }));
  }
  var s = ss.getSheetByName(TAB_LISTS) || ss.insertSheet(TAB_LISTS);
  if(s.getLastRow()===0){ s.appendRow(['Categories']); DEFAULT_CATS.forEach(function(c){ s.appendRow([c]); }); s.getRange(1,1).setFontWeight('bold'); }
}

function doGet(){
  var e = user_();
  var t = HtmlService.createTemplateFromFile('Index');
  t.allowed = allowed_(e);
  return t.evaluate().setTitle('دليل بيانات الاتصال للشركات').addMetaTag('viewport','width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function init(){
  if(!allowed_(user_())) throw new Error('غير مصرح — Access restricted to @'+ALLOWED_DOMAIN);
  setup(); var e = guard_();
  var now = new Date(), tz = Session.getScriptTimeZone();
  ss_().getSheetByName(TAB_LOG).appendRow([e, Utilities.formatDate(now,tz,'yyyy-MM-dd'), Utilities.formatDate(now,tz,'HH:mm:ss'), APP_VERSION]);
  var s = ss_().getSheetByName(TAB_LISTS), cats = [];
  if(s.getLastRow()>1) cats = s.getRange(2,1,s.getLastRow()-1,1).getValues().map(function(r){return r[0];}).filter(String);
  var role = roleOf_(e);
  return { user:e, role:role, perms:perms_(role), admin:role==='Admin', version:APP_VERSION, categories:cats, rows:list_() };
}

function list_(){
  var d = ss_().getSheetByName(TAB_DATA); if(d.getLastRow()<2) return [];
  var tz = Session.getScriptTimeZone();
  return d.getRange(2,1,d.getLastRow()-1,HEADERS.length).getValues().map(function(r){
    var o={}; HEADERS.forEach(function(h,i){ var v=r[i]; o[h]= v instanceof Date ? Utilities.formatDate(v,tz,'yyyy-MM-dd HH:mm') : String(v==null?'':v); }); return o;
  }).filter(function(o){return o.ID;});
}

function save(rec){
  var e = guard_('Editor'), lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var d = ss_().getSheetByName(TAB_DATA), now = new Date();
    if(!rec.Company || !String(rec.Company).trim()) throw new Error('اسم الشركة مطلوب');
    var vals = d.getLastRow()>1 ? d.getRange(2,1,d.getLastRow()-1,1).getValues() : [], row=-1;
    if(rec.ID){ for(var i=0;i<vals.length;i++){ if(String(vals[i][0])===String(rec.ID)){ row=i+2; break; } } }
    var out = HEADERS.map(function(h){ return rec[h]==null?'':String(rec[h]).trim(); });
    if(row>0){
      var old = d.getRange(row,1,1,HEADERS.length).getValues()[0];
      out[HEADERS.indexOf('CreatedBy')] = old[HEADERS.indexOf('CreatedBy')];
      out[HEADERS.indexOf('CreatedAt')] = old[HEADERS.indexOf('CreatedAt')];
      out[HEADERS.indexOf('ImportBatch')] = old[HEADERS.indexOf('ImportBatch')];
      if(rec.Key==null) out[HEADERS.indexOf('Key')] = old[HEADERS.indexOf('Key')];
    } else {
      out[0] = 'C' + Utilities.formatDate(now,'UTC','yyMMddHHmmss') + Math.floor(Math.random()*90+10);
      out[HEADERS.indexOf('CreatedBy')] = e; out[HEADERS.indexOf('CreatedAt')] = now;
      row = d.getLastRow()+1;
    }
    out[HEADERS.indexOf('UpdatedBy')] = e; out[HEADERS.indexOf('UpdatedAt')] = now;
    if(!out[HEADERS.indexOf('Status')]) out[HEADERS.indexOf('Status')] = 'نشط';
    // keep phone-like fields as text
    ['Mobile','Phone','Extension'].forEach(function(h){ d.getRange(row,HEADERS.indexOf(h)+1).setNumberFormat('@'); });
    d.getRange(row,1,1,HEADERS.length).setValues([out]);
    return { rows:list_() };
  } finally { lock.releaseLock(); }
}

/** Star / un-star a contact as a Key person (Editor+). Returns the new value. */
function toggleKey(id){
  guard_('Editor'); var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var d = ss_().getSheetByName(TAB_DATA); if(d.getLastRow()<2) throw new Error('غير موجود');
    var vals = d.getRange(2,1,d.getLastRow()-1,1).getValues(), col = HEADERS.indexOf('Key')+1;
    for(var i=0;i<vals.length;i++){ if(String(vals[i][0])===String(id)){
      var cell = d.getRange(i+2,col), nv = String(cell.getValue()).trim()==='Yes' ? '' : 'Yes';
      cell.setValue(nv); return { id:id, key:nv };
    } }
    throw new Error('غير موجود');
  } finally { lock.releaseLock(); }
}

function remove(id){
  var e = guard_('Admin');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var d = ss_().getSheetByName(TAB_DATA); if(d.getLastRow()<2) return { rows:[] };
    var vals = d.getRange(2,1,d.getLastRow()-1,1).getValues();
    for(var i=0;i<vals.length;i++){ if(String(vals[i][0])===String(id)){ d.deleteRow(i+2); break; } }
    return { rows:list_() };
  } finally { lock.releaseLock(); }
}

/* ---------- Bulk import with preview, backup and undo (admins only) ---------- */
function norm_(s){ return String(s==null?'':s).trim().toLowerCase(); }
function keyOf_(o){ return o.Email ? 'e:'+norm_(o.Email) : 'n:'+norm_(o.Company)+'|'+norm_(o.Contact_Name); }

/** Dry run: tells the client which rows are new and which are duplicates. Writes nothing. */
function importPreview(rows){
  guard_('Admin'); var have = {}; list_().forEach(function(o){ have[keyOf_(o)] = 1; });
  var seen = {}, res = [];
  (rows||[]).forEach(function(r,i){
    var k = keyOf_(r), dup = !!have[k] || !!seen[k]; seen[k] = 1;
    res.push({ i:i, duplicate:dup, missingCompany: !String(r.Company||'').trim() });
  });
  return res;
}

/** Writes only the rows the user confirmed. Takes a backup tab first and tags rows with a batch id. */
function importRows(rows){
  var e = guard_('Admin');
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try{
    setup();
    var ss = ss_(), d = ss.getSheetByName(TAB_DATA), tz = Session.getScriptTimeZone(), now = new Date();
    var batch = 'B' + Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss');
    // 1) backup = full copy of the data tab before any change
    var bk = d.copyTo(ss).setName('Backup_' + batch); bk.hideSheet();
    var baks = ss.getSheets().filter(function(s){ return s.getName().indexOf('Backup_')===0; })
      .sort(function(a,b){ return a.getName()<b.getName()?-1:1; });
    while(baks.length > 10){ ss.deleteSheet(baks.shift()); }
    // 2) append new, non-duplicate rows
    var have = {}; list_().forEach(function(o){ have[keyOf_(o)] = 1; });
    var out = [], skipped = 0, n = 0;
    (rows||[]).forEach(function(r){
      if(!String(r.Company||'').trim()){ skipped++; return; }
      var k = keyOf_(r); if(have[k]){ skipped++; return; } have[k] = 1;
      var o = HEADERS.map(function(h){ return r[h]==null?'':String(r[h]).trim(); });
      o[0] = 'C' + Utilities.formatDate(now,'UTC','yyMMddHHmmss') + (100+n++);
      o[HEADERS.indexOf('Status')] = o[HEADERS.indexOf('Status')] || 'نشط';
      o[HEADERS.indexOf('CreatedBy')] = e; o[HEADERS.indexOf('CreatedAt')] = now;
      o[HEADERS.indexOf('UpdatedBy')] = e; o[HEADERS.indexOf('UpdatedAt')] = now;
      o[HEADERS.indexOf('ImportBatch')] = batch;
      out.push(o);
    });
    if(out.length){
      var start = d.getLastRow()+1;
      ['Mobile','Phone','Extension'].forEach(function(h){ d.getRange(start,HEADERS.indexOf(h)+1,out.length,1).setNumberFormat('@'); });
      d.getRange(start,1,out.length,HEADERS.length).setValues(out);
    } else { ss.deleteSheet(bk); batch = ''; }
    return { rows:list_(), added:out.length, skipped:skipped, batch:batch, batches:batches_() };
  } finally { lock.releaseLock(); }
}

function batches_(){
  var c = {}; list_().forEach(function(o){ if(o.ImportBatch){ c[o.ImportBatch] = (c[o.ImportBatch]||0)+1; } });
  return Object.keys(c).sort().reverse().slice(0,10).map(function(b){ return { batch:b, count:c[b] }; });
}
function listBatches(){ guard_('Admin'); return batches_(); }

/** Cancel an import: removes exactly the rows that carry that batch id. The Backup_<batch> tab stays as a safety copy. */
function undoImport(batch){
  var e = guard_('Admin');
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try{
    var d = ss_().getSheetByName(TAB_DATA); if(d.getLastRow()<2) return { rows:[], removed:0, batches:[] };
    var col = HEADERS.indexOf('ImportBatch')+1, vals = d.getRange(2,col,d.getLastRow()-1,1).getValues(), removed = 0;
    for(var i=vals.length-1;i>=0;i--){ if(String(vals[i][0])===String(batch)){ d.deleteRow(i+2); removed++; } }
    return { rows:list_(), removed:removed, batches:batches_() };
  } finally { lock.releaseLock(); }
}


/* ---------- User management (Admin only) ---------- */
function listUsers(){ guard_('Admin'); return usersRows_(); }
function admins_(users){ return users.filter(function(u){ return u.Role==='Admin' && String(u.Active).toLowerCase()!=='no'; }); }

/** Add or update one user (key = email). Cannot remove your own Admin role or deactivate yourself. */
function saveUser(u){
  var me = guard_('Admin'), lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var email = String(u.Email||'').trim().toLowerCase();
    if(!allowed_(email)) throw new Error('يجب أن يكون البريد @'+ALLOWED_DOMAIN);
    if(ROLES.indexOf(u.Role)<0) throw new Error('دور غير صالح');
    var active = String(u.Active).toLowerCase()==='no' ? 'No' : 'Yes';
    if(email===me && (u.Role!=='Admin' || active==='No') && !isAdmin_(me)) throw new Error('لا يمكنك إزالة صلاحياتك بنفسك');
    var t = ss_().getSheetByName(TAB_USERS), now = new Date(), rows = usersRows_(), cur = rows.filter(function(x){return x.Email===email;})[0];
    var vals = [email, String(u.Name||'').trim(), u.Role, String(u.Sector||'').trim(), active, cur?cur.AddedBy:me, cur?cur.AddedAt:now];
    if(cur){ t.getRange(cur.row,1,1,USER_HEADERS.length).setValues([vals]); }
    else { t.appendRow(vals); }
    return usersRows_();
  } finally { lock.releaseLock(); }
}

function removeUser(email){
  var me = guard_('Admin'); email = String(email||'').toLowerCase();
  if(email===me) throw new Error('لا يمكنك حذف نفسك');
  if(isAdmin_(email)) throw new Error('هذا الحساب مشرف أساسي ولا يُحذف');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var t = ss_().getSheetByName(TAB_USERS), cur = usersRows_().filter(function(x){return x.Email===email;})[0];
    if(cur) t.deleteRow(cur.row);
    return usersRows_();
  } finally { lock.releaseLock(); }
}
