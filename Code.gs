/* برنامج المواد المضافة - سكربت تسجيل الزيارات والمقترحات
   الصق هذا الكود كما هو في Google Apps Script (ملف Code.gs).
   كلمة سر الأدمن لا تُكتب هنا: تُضاف من Project Settings > Script properties باسم ADMIN_PW */

var VISITS = 'visits', SUGS = 'suggestions';
var VH = ['time', 'uid', 'device', 'os', 'tz', 'lat', 'lon', 'city', 'country', 'src'];

function sheet_(name, headers) {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SSID');
  var ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) {} }
  if (!ss) {
    ss = SpreadsheetApp.create('additives-data');
    props.setProperty('SSID', ss.getId());
  }
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(headers); }
  return sh;
}
function clean_(v, n) { return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, n || 200); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function pwOk_(pw) {
  var p = PropertiesService.getScriptProperties().getProperty('ADMIN_PW');
  return !!p && String(pw || '') === p;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var d = JSON.parse(e.postData.contents);
    var uid = clean_(d.uid, 60);
    if (!uid) return json_({ ok: false });
    if (d.type === 'visit') {
      sheet_(VISITS, VH).appendRow([new Date(), uid, clean_(d.device, 12), clean_(d.os, 30), clean_(d.tz, 60), '', '', '', '', '']);
    } else if (d.type === 'visitpos') {
      var sh = sheet_(VISITS, VH), last = sh.getLastRow(), row = 0;
      var from = Math.max(2, last - 200);
      if (last >= 2) {
        var ids = sh.getRange(from, 2, last - from + 1, 1).getValues();
        for (var i = ids.length - 1; i >= 0; i--) if (ids[i][0] === uid) { row = from + i; break; }
      }
      var lat = isFinite(parseFloat(d.lat)) ? parseFloat(d.lat) : '', lon = isFinite(parseFloat(d.lon)) ? parseFloat(d.lon) : '';
      var src = d.src === 'gps' ? 'gps' : 'ip';
      if (!row) { sh.appendRow([new Date(), uid, '', '', '', lat, lon, clean_(d.city, 60), clean_(d.country, 60), src]); }
      else {
        var cur = sh.getRange(row, 10).getValue();
        if (src === 'ip' && cur === 'gps') return json_({ ok: true });  // لا نستبدل GPS بتقريبي
        sh.getRange(row, 6, 1, 5).setValues([[lat, lon, clean_(d.city, 60), clean_(d.country, 60), src]]);
      }
    } else if (d.type === 'suggestion') {
      var t = clean_(d.text, 2000);
      if (t) sheet_(SUGS, ['time', 'uid', 'text']).appendRow([new Date(), uid, t]);
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function out_(o, a) {
  var cb = a && a.callback;
  if (cb && /^[A-Za-z_][A-Za-z0-9_]*$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + JSON.stringify(o) + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return json_(o);
}

function doGet(e) {
  var a = e && e.parameter ? e.parameter : {};
  if (a.action !== 'admin' || !pwOk_(a.pw)) return out_({ ok: false }, a);
  var out = { ok: true, visits: [], suggestions: [] };
  var v = sheet_(VISITS, VH).getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    out.visits.push({ time: v[i][0], uid: v[i][1], device: v[i][2], os: v[i][3], tz: v[i][4], lat: v[i][5], lon: v[i][6], city: v[i][7], country: v[i][8], src: v[i][9] });
  }
  var s = sheet_(SUGS, ['time', 'uid', 'text']).getDataRange().getValues();
  for (var j = 1; j < s.length; j++) out.suggestions.push({ time: s[j][0], text: s[j][2] });
  return out_(out, a);
}
