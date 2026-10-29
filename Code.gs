// برنامج المواد المضافة – خادم تسجيل الزيارات والمقترحات (Google Apps Script)
// ضع هذا الكود داخل Google Sheet: Extensions > Apps Script

const DEFAULT_PW = 'Mm@10203040';           // كلمة سر الدخول الأساسي (غيّرها هنا)

function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(headers); }
  return s;
}

function doPost(e) {
  let d = {};
  try { d = JSON.parse(e.postData.contents); } catch (x) {}
  const now = new Date();
  if (d.type === 'visit') {
    sheet_('Visits', ['time', 'uid', 'device', 'os', 'tz', 'lat', 'lon'])
      .appendRow([now, d.uid || '', d.device || '', d.os || '', d.tz || '', '', '']);
  } else if (d.type === 'visitpos') {
    const s = sheet_('Visits', ['time', 'uid', 'device', 'os', 'tz', 'lat', 'lon']);
    const rows = s.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (rows[i][1] === d.uid) { s.getRange(i + 1, 6, 1, 2).setValues([[d.lat || '', d.lon || '']]); break; }
    }
  } else if (d.type === 'suggestion' && d.text) {
    const text = String(d.text).slice(0, 3000);
    sheet_('Suggestions', ['time', 'uid', 'text']).appendRow([now, d.uid || '', text]);
  }
  return ContentService.createTextOutput('ok');
}

function doGet(e) {
  const pw = (e && e.parameter && e.parameter.pw) || '';
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PW') || DEFAULT_PW;
  if (e && e.parameter && e.parameter.action === 'admin') {
    if (pw !== real) return json_({ ok: false });
    const vs = sheet_('Visits', ['time', 'uid', 'device', 'os', 'tz', 'lat', 'lon']).getDataRange().getValues().slice(1)
      .map(r => ({ time: r[0], uid: r[1], device: r[2], os: r[3], tz: r[4], lat: r[5], lon: r[6] }));
    const ss = sheet_('Suggestions', ['time', 'uid', 'text']).getDataRange().getValues().slice(1)
      .map(r => ({ time: r[0], uid: r[1], text: r[2] }));
    return json_({ ok: true, visits: vs, suggestions: ss });
  }
  return json_({ ok: true });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
