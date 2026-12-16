/**
 * 中彰投客戶資料庫：Google 試算表同步後端
 * 貼到 Google 試算表的「擴充功能 → Apps Script」，再部署成「網頁應用程式」。
 * 第一列是欄位名稱，每一列是一家客戶，用「id」欄對應。可以直接在試算表裡改資料，網站會同步。
 */
const SHEET_NAME = '客戶名單';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1).setValue('id');
    sh.setFrozenRows(1);
  }
  return sh;
}

function headers_(sh) {
  const n = Math.max(1, sh.getLastColumn());
  return sh.getRange(1, 1, 1, n).getDisplayValues()[0].map(String);
}

function ensureHeaders_(sh, keys) {
  const hd = headers_(sh);
  const add = keys.filter(k => k && hd.indexOf(k) < 0);
  if (add.length) {
    const start = hd.length + (hd.length === 1 && hd[0] === '' ? 0 : 1);
    sh.getRange(1, start, 1, add.length).setValues([add]);
    return headers_(sh);
  }
  return hd;
}

function readAll_(sh) {
  const hd = headers_(sh);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, hd.length).getDisplayValues();
  const idc = hd.indexOf('id');
  const out = [];
  vals.forEach(v => {
    if (idc < 0 || !v[idc]) return;
    const o = {};
    hd.forEach((h, i) => { if (h && v[i] !== '') o[h] = v[i]; });
    out.push(o);
  });
  return out;
}

function rowIndex_(sh, hd, id) {
  const idc = hd.indexOf('id');
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, idc + 1, last - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  return -1;
}

function upsert_(sh, obj) {
  if (!obj || !obj.id) return;
  const hd = ensureHeaders_(sh, Object.keys(obj));
  const line = hd.map(h => (obj[h] == null ? '' : String(obj[h])));
  let r = rowIndex_(sh, hd, String(obj.id));
  if (r < 0) r = sh.getLastRow() + 1;
  const rg = sh.getRange(r, 1, 1, hd.length);
  rg.setNumberFormat('@');           // 全部當文字存，日期與電話不會被改格式
  rg.setValues([line]);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, rows: readAll_(sheet_()) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const sh = sheet_();
    if (body.action === 'put') upsert_(sh, body.row);
    else if (body.action === 'bulk') {
      const list = body.rows || [];
      const keys = {};
      list.forEach(o => Object.keys(o).forEach(k => keys[k] = 1));
      const hd = ensureHeaders_(sh, Object.keys(keys));
      const existing = {};
      readAll_(sh).forEach(o => existing[o.id] = 1);
      const fresh = list.filter(o => o.id && !existing[o.id]).map(o => hd.map(h => (o[h] == null ? '' : String(o[h]))));
      if (fresh.length) {
        const rg = sh.getRange(sh.getLastRow() + 1, 1, fresh.length, hd.length);
        rg.setNumberFormat('@');
        rg.setValues(fresh);
      }
      list.filter(o => existing[o.id]).forEach(o => upsert_(sh, o));
    } else if (body.action === 'del') {
      const hd = headers_(sh);
      const r = rowIndex_(sh, hd, String(body.id));
      if (r > 0) sh.deleteRow(r);
    }
    return json_({ ok: true, rows: readAll_(sh) });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
