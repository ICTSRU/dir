/**
 * Companies Contact Directory — دليل بيانات الاتصال للشركات
 * Version 1.3 · SRU ICTD / ITOC
 * Container-bound Apps Script (attached to the backend Google Sheet).
 * Deploy: Web app · Execute as "User accessing the web app" · Access "Anyone within sr.edu.sa".
 */
var APP_VERSION   = '1.3';
var ALLOWED_DOMAIN = 'sr.edu.sa';
var ADMINS        = ['m.elmahdy@sr.edu.sa'];          // can delete + manage lists
var SHEET_ID      = '1MNUvpltartNl8A0Iak0V3TbbWBQ38Qs8TAWQTBHD0ks';
var TAB_DATA = 'Companies', TAB_LOG = 'AccessLog', TAB_LISTS = 'Lists';
var HEADERS = ['ID','Company','Company_EN','Category','Contact_Name','Job_Title','Mobile','Phone','Extension','Email','Website','City','Address','Notes','Status','CreatedBy','CreatedAt','UpdatedBy','UpdatedAt'];
var DEFAULT_CATS = ['مورد / Vendor','مقاول / Contractor','جهة حكومية / Government','شريك أكاديمي / Academic Partner','اتصالات / Telecom','استشارات / Consulting','أخرى / Other'];

function ss_(){ return SpreadsheetApp.openById(SHEET_ID); }
function user_(){ return (Session.getActiveUser().getEmail() || '').toLowerCase(); }
function allowed_(e){ return !!e && e.slice(-('@'+ALLOWED_DOMAIN).length) === '@'+ALLOWED_DOMAIN; }
function isAdmin_(e){ return ADMINS.some(function(x){ return x.toLowerCase()===e; }); }
function guard_(){ var e = user_(); if(!allowed_(e)) throw new Error('غير مصرح — Access restricted to @'+ALLOWED_DOMAIN); return e; }

/** Run once from the editor to create tabs/headers. Safe to re-run. */
function setup(){
  var ss = ss_();
  var d = ss.getSheetByName(TAB_DATA) || ss.getSheets()[0].setName(TAB_DATA);
  d.getRange(1,1,1,HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#4a1f8a').setFontColor('#fff');
  d.setFrozenRows(1);
  var l = ss.getSheetByName(TAB_LOG) || ss.insertSheet(TAB_LOG);
  if(l.getLastRow()===0){ l.appendRow(['Email','Date','Time','Version']); l.getRange(1,1,1,4).setFontWeight('bold'); l.setFrozenRows(1); }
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
  var e = guard_(); setup();
  var now = new Date(), tz = Session.getScriptTimeZone();
  ss_().getSheetByName(TAB_LOG).appendRow([e, Utilities.formatDate(now,tz,'yyyy-MM-dd'), Utilities.formatDate(now,tz,'HH:mm:ss'), APP_VERSION]);
  var s = ss_().getSheetByName(TAB_LISTS), cats = [];
  if(s.getLastRow()>1) cats = s.getRange(2,1,s.getLastRow()-1,1).getValues().map(function(r){return r[0];}).filter(String);
  return { user:e, admin:isAdmin_(e), version:APP_VERSION, categories:cats, rows:list_() };
}

function list_(){
  var d = ss_().getSheetByName(TAB_DATA); if(d.getLastRow()<2) return [];
  var tz = Session.getScriptTimeZone();
  return d.getRange(2,1,d.getLastRow()-1,HEADERS.length).getValues().map(function(r){
    var o={}; HEADERS.forEach(function(h,i){ var v=r[i]; o[h]= v instanceof Date ? Utilities.formatDate(v,tz,'yyyy-MM-dd HH:mm') : String(v==null?'':v); }); return o;
  }).filter(function(o){return o.ID;});
}

function save(rec){
  var e = guard_(), lock = LockService.getScriptLock(); lock.waitLock(20000);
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

function remove(id){
  var e = guard_(); if(!isAdmin_(e)) throw new Error('الحذف للمشرفين فقط — Admins only');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var d = ss_().getSheetByName(TAB_DATA); if(d.getLastRow()<2) return { rows:[] };
    var vals = d.getRange(2,1,d.getLastRow()-1,1).getValues();
    for(var i=0;i<vals.length;i++){ if(String(vals[i][0])===String(id)){ d.deleteRow(i+2); break; } }
    return { rows:list_() };
  } finally { lock.releaseLock(); }
}
