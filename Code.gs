// Last War Desert Storm Planner - Google Apps Script
// 1) Googleスプレッドシートに紐づくApps Scriptへ貼り付け
// 2) プロジェクトの設定 > スクリプト プロパティに ADMIN_KEY を設定
// 3) ウェブアプリとしてデプロイ（アクセス権は運用に合わせて設定）

const DATA_SHEET = 'planner_data';
const HEADERS = ['updatedAt', 'payload'];

function doGet(e) {
  if (!authorized_(e && e.parameter && e.parameter.key)) return json_({ok:false, message:'unauthorized'});
  const sheet = getSheet_();
  const values = sheet.getDataRange().getValues();
  if (values.length < 2 || !values[1][1]) return json_({ok:true, data:{members:[], plan:null}});
  try { return json_({ok:true, data:JSON.parse(values[1][1])}); }
  catch (err) { return json_({ok:false, message:'stored data is invalid'}); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    if (!authorized_(body.key)) return json_({ok:false, message:'unauthorized'});
    if (!body.data || !Array.isArray(body.data.members)) return json_({ok:false, message:'invalid data'});
    const sheet = getSheet_();
    const payload = JSON.stringify({members:body.data.members, plan:body.data.plan || null});
    if (sheet.getLastRow() < 2) sheet.appendRow([new Date().toISOString(), payload]);
    else sheet.getRange(2,1,1,2).setValues([[new Date().toISOString(), payload]]);
    return json_({ok:true});
  } catch (err) {
    return json_({ok:false, message:String(err)});
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(DATA_SHEET);
  if (!sh) sh = ss.insertSheet(DATA_SHEET);
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  return sh;
}

function authorized_(key) {
  const expected = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  return !!expected && String(key || '') === expected;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
