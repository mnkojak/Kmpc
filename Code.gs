/**
 * Kojak Market — Price Checker backend (Google Apps Script)
 * فاحص الأسعار — الخادم المجاني على Google Sheets
 *
 * 1) غيّر كلمة السر تحت
 * 2) Deploy > New deployment > Web app
 *    Execute as: Me   |   Who has access: Anyone
 * 3) انسخ رابط الـ Web app وحطه بملف config.js
 */

var ADMIN_PASSWORD = 'kojak2026';   // ← غيّرها

var PRODUCTS_SHEET = 'Products';
var SETTINGS_SHEET = 'Settings';

var DEFAULT_SETTINGS = {
  storeName: 'كوجك ماركت',
  welcomeTitle: 'اعرف السعر بثانية',
  welcomeText: 'قرّب باركود المنتج من القارئ',
  messages: 'أهلاً وسهلاً بكم في كوجك ماركت\nأسعارنا محدّثة يومياً',
  resultSeconds: '8',
  rotation: '0',
  currency: 'ل.س',
  decimals: 'auto',
  showOld: 'false',
  oldFactor: '100',
  oldLabel: 'بالليرة القديمة'
};

/* ---------- Entry points ---------- */

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || 'data';
  try {
    if (action === 'version') return json_({ ok: true, version: getVersion_() });
    if (action === 'data') return json_(readAll_());
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); }
  catch (err) { return json_({ ok: false, error: 'bad json' }); }

  if (!body || body.password !== ADMIN_PASSWORD) {
    return json_({ ok: false, error: 'wrong password' });
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    switch (body.action) {
      case 'login':
        return json_({ ok: true, info: info_() });
      case 'replaceProducts':
        return json_(replaceProducts_(body.rows || []));
      case 'upsertProduct':
        return json_(upsertProduct_(body.product || {}, body.originalBarcode));
      case 'deleteProduct':
        return json_(deleteProduct_(String(body.barcode || '')));
      case 'saveSettings':
        return json_(saveSettings_(body.settings || {}));
      case 'refreshScreens':
        bumpVersion_();
        return json_({ ok: true, info: info_() });
      default:
        return json_({ ok: false, error: 'unknown action' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Read ---------- */

function readAll_() {
  return {
    ok: true,
    version: getVersion_(),
    settings: readSettings_(),
    products: readProducts_()
  };
}

function readProducts_() {
  var sh = sheet_(PRODUCTS_SHEET);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, 4).getDisplayValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    var barcode = clean_(r[0]);
    var name = String(r[1] || '').trim();
    var price = num_(r[2]);
    var code = clean_(r[3]);
    if (!barcode && !code) continue;
    out.push([barcode, name, price, code]);
  }
  return out;
}

function readSettings_() {
  var sh = sheet_(SETTINGS_SHEET);
  var s = {};
  for (var k in DEFAULT_SETTINGS) s[k] = DEFAULT_SETTINGS[k];
  var last = sh.getLastRow();
  if (last >= 2) {
    var v = sh.getRange(2, 1, last - 1, 2).getValues();
    for (var i = 0; i < v.length; i++) {
      if (v[i][0]) s[String(v[i][0])] = String(v[i][1]);
    }
  }
  return s;
}

/* ---------- Write ---------- */

function replaceProducts_(rows) {
  var sh = sheet_(PRODUCTS_SHEET);
  var data = [];
  var seen = {};
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i] || [];
    var barcode = clean_(r[0]);
    var name = String(r[1] || '').trim();
    var price = num_(r[2]);
    var code = clean_(r[3]);
    if (!barcode && !code) continue;
    var key = barcode || ('#' + code);
    if (seen[key]) continue;
    seen[key] = true;
    data.push([barcode, name, price, code]);
  }
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, 4).clearContent();
  if (data.length) {
    sh.getRange(2, 1, data.length, 1).setNumberFormat('@'); // keep leading zeros
    sh.getRange(2, 4, data.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, data.length, 4).setValues(data);
  }
  bumpVersion_();
  return { ok: true, count: data.length, info: info_() };
}

function upsertProduct_(p, originalBarcode) {
  var barcode = clean_(p.barcode);
  if (!barcode) return { ok: false, error: 'barcode required' };
  var sh = sheet_(PRODUCTS_SHEET);
  var find = clean_(originalBarcode || barcode);
  var row = findRow_(sh, find);
  var vals = [[barcode, String(p.name || '').trim(), num_(p.price), clean_(p.code)]];
  if (row) {
    sh.getRange(row, 1, 1, 4).setValues(vals);
  } else {
    var r = sh.getLastRow() + 1;
    sh.getRange(r, 1).setNumberFormat('@');
    sh.getRange(r, 1, 1, 4).setValues(vals);
  }
  bumpVersion_();
  return { ok: true, created: !row, info: info_() };
}

function deleteProduct_(barcode) {
  var sh = sheet_(PRODUCTS_SHEET);
  var row = findRow_(sh, clean_(barcode));
  if (!row) return { ok: false, error: 'not found' };
  sh.deleteRow(row);
  bumpVersion_();
  return { ok: true, info: info_() };
}

function saveSettings_(settings) {
  var sh = sheet_(SETTINGS_SHEET);
  var merged = readSettings_();
  for (var k in settings) merged[k] = String(settings[k]);
  var keys = Object.keys(merged);
  var data = keys.map(function (k) { return [k, merged[k]]; });
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, 2).clearContent();
  sh.getRange(2, 2, data.length, 1).setNumberFormat('@');
  sh.getRange(2, 1, data.length, 2).setValues(data);
  bumpVersion_();
  return { ok: true, settings: merged, info: info_() };
}

/* ---------- Helpers ---------- */

function info_() {
  var sh = sheet_(PRODUCTS_SHEET);
  return {
    version: getVersion_(),
    count: Math.max(0, sh.getLastRow() - 1),
    sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(),
    settings: readSettings_()
  };
}

function findRow_(sh, barcode) {
  if (!barcode) return 0;
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var col = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (var i = 0; i < col.length; i++) {
    if (clean_(col[i][0]) === barcode) return i + 2;
  }
  return 0;
}

function sheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (name === PRODUCTS_SHEET) {
      sh.getRange(1, 1, 1, 4).setValues([['barcode', 'name', 'price', 'code']]);
      sh.getRange('A:A').setNumberFormat('@');
      sh.getRange('D:D').setNumberFormat('@');
      sh.setFrozenRows(1);
    } else {
      sh.getRange(1, 1, 1, 2).setValues([['key', 'value']]);
      sh.setFrozenRows(1);
    }
  }
  return sh;
}

function getVersion_() {
  var p = PropertiesService.getScriptProperties();
  var v = p.getProperty('version');
  if (!v) { v = String(Date.now()); p.setProperty('version', v); }
  return v;
}

function bumpVersion_() {
  PropertiesService.getScriptProperties().setProperty('version', String(Date.now()));
}

function clean_(v) {
  return toLatin_(String(v == null ? '' : v)).replace(/\s+/g, '').replace(/\.0+$/, '');
}

function num_(v) {
  if (typeof v === 'number') return v;
  var s = toLatin_(String(v == null ? '' : v)).replace(/[,\s٬]/g, '').replace('٫', '.');
  var n = parseFloat(s.replace(/[^0-9.\-]/g, ''));
  return isNaN(n) ? 0 : n;
}

function toLatin_(s) {
  return s.replace(/[٠-٩]/g, function (d) { return String(d.charCodeAt(0) - 1632); })
          .replace(/[۰-۹]/g, function (d) { return String(d.charCodeAt(0) - 1776); });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** شغّل هالدالة مرة وحدة من المحرر لتجهيز الأوراق */
function setup() {
  sheet_(PRODUCTS_SHEET);
  saveSettings_({});
  Logger.log('Ready: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl());
}
