/**
 * ซิงก์ทะเบียนบันทึกข้อความ (https://rubber-eng-memo.netlify.app) → Google Sheet
 *
 * ติดตั้งในบัญชี rpa.rubberpsu@gmail.com (Apps Script) แล้ว Deploy เป็น Web app:
 *   Execute as: Me   ·   Who has access: Anyone
 *
 * - เว็บเรียก doPost({yy, n}) ทุกครั้งที่ออกเลข/แก้ไขหนังสือ
 *   สคริปต์จะดึงข้อมูลจริงจาก API ของเว็บเอง แล้วอัปเดตชีต (ไม่เชื่อข้อมูลที่ผู้เรียกส่งมา)
 * - syncAll() ซิงก์ทุกรายการ ใช้ตอนติดตั้งครั้งแรก และให้ทริกเกอร์รันทุกคืนเป็นตัวสำรอง
 * - setup() ติดตั้งทริกเกอร์รายวัน + ซิงก์ทั้งหมดครั้งแรก (รันครั้งเดียวจากตัวแก้ไข)
 */
var SHEET_ID = '1YvWNHNQEu48LOudFPgNUYL-mVsb5yt3PTvq2ImexDdI';
var API = 'https://rubber-eng-memo.netlify.app/api/memos';
var PREFIX = 'มอ 102.31/';
var TH_OFFSET_MS = 7 * 3600 * 1000; // เวลาไทย (UTC+7)
var S_REG = 'ทะเบียนหนังสือ', S_ITEMS = 'รายการสินค้า', S_SUM = 'สรุปรายการ';
var TOTAL_LABEL = 'รวมทั้งหมด';
var F_DATE = 'dd/mm/yyyy', F_DT = 'dd/mm/yyyy hh:mm', F_MONEY = '#,##0.00';

/* ---------------- web app ---------------- */

function doGet() {
  return out_({ ok: true, service: 'rubber-eng-memo → Google Sheet' });
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) {}
  var yy = String(body.yy || ''), n = Number(body.n);
  if (!/^\d{2}$/.test(yy) || !(n > 0) || Math.floor(n) !== n) return out_({ ok: false, error: 'bad request' });

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(45000)) return out_({ ok: false, error: 'busy' });
  try {
    var rec = null, list = fetchJson_(API + '?yy=' + yy);
    for (var i = 0; i < list.length; i++) if (list[i] && Number(list[i].n) === n) { rec = list[i]; break; }
    if (!rec) return out_({ ok: false, error: 'not found ' + yy + '-' + n });
    upsert_(SpreadsheetApp.openById(SHEET_ID), rec);
    return out_({ ok: true, no: noOf_(rec) });
  } catch (err) {
    console.error(err);
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- full sync / setup ---------------- */

/** ซิงก์ทุกรายการจากเว็บ (เขียนเฉพาะรายการที่เปลี่ยนหรือยังไม่มีในชีต) */
function syncAll() {
  var lock = LockService.getScriptLock();
  lock.waitLock(120000);
  try {
    var list = fetchJson_(API + '?yy=all').filter(function (r) { return r && r.n && /^\d{2}$/.test(String(r.yy)); });
    list.sort(function (a, b) { return keyOf_(a.yy, a.n) - keyOf_(b.yy, b.n); });
    var ss = SpreadsheetApp.openById(SHEET_ID), tz = ss.getSpreadsheetTimeZone();
    var reg = readByKey_(ss.getSheetByName(S_REG), 17);
    var cItems = countByKey_(ss.getSheetByName(S_ITEMS)), cSum = countByKey_(ss.getSheetByName(S_SUM));
    var changed = 0;
    list.forEach(function (r) {
      var key = keyOf_(r.yy, r.n), k = itemsOf_(r).length, row = reg[key];
      var fresh = row && Math.abs(cellSerial_(row[16], tz) - dtSerial_(r.updatedAt)) < 2 / 86400 &&
        (cItems[key] || 0) === k && (cSum[key] || 0) === k;
      if (!fresh) { upsert_(ss, r); changed++; }
    });
    console.log('syncAll: ' + list.length + ' รายการ, อัปเดต ' + changed);
    return { total: list.length, changed: changed };
  } finally {
    lock.releaseLock();
  }
}

/** รันครั้งเดียว: ติดตั้งทริกเกอร์ซิงก์ทุกคืน แล้วซิงก์ทั้งหมด */
function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncAll') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncAll').timeBased().everyDays(1).atHour(2).create();
  return syncAll();
}

/* ---------------- write one memo into the 3 sheets ---------------- */

function upsert_(ss, r) {
  var f = r.form || {};
  var no = noOf_(r), key = keyOf_(r.yy, r.n);
  var date = dateSerial_(f.date || r.date);
  var items = itemsOf_(r);
  var sum = 0, anyAmt = false;
  items.forEach(function (it) {
    var q = num_(it.qty), p = num_(it.price);
    if (q !== '' && p !== '') { sum += q * p; anyAmt = true; }
  });
  var total = anyAmt ? Math.round(sum * 100) / 100 : (Number(r.total) || 0);
  var adv = f.advOn ? num_(f.adv) : '';
  var dept = String(f.dept || r.dept || ''), project = String(f.project || r.project || '');
  var proc = String(f.proc || ''), desc = String(f.procDesc || '');

  // 1) ทะเบียนหนังสือ — 1 แถวต่อหนังสือ
  var reg = ss.getSheetByName(S_REG);
  writeBlock_(reg, key, [[
    no, Number(r.n), date, project, dept, proc, desc, items.length, total,
    String(f.c1 || ''), String(f.c2 || ''), String(f.c3 || ''), f.advOn ? 'ใช่' : 'ไม่', adv, String(f.headName || ''),
    dtSerial_(r.createdAt), dtSerial_(r.updatedAt)
  ]], { 3: F_DATE, 9: F_MONEY, 14: F_MONEY, 16: F_DT, 17: F_DT });
  fixTotal_(reg);

  // 2) รายการสินค้า — 1 แถวต่อรายการ
  writeBlock_(ss.getSheetByName(S_ITEMS), key, items.map(function (it, k) {
    return [no, date, dept, proc, k + 1, String(it.name || ''), num_(it.qty), String(it.unit || ''), num_(it.price), '=G{r}*I{r}'];
  }), { 2: F_DATE, 9: F_MONEY, 10: F_MONEY });

  // 3) สรุปรายการ — 1 แถวต่อรายการ พร้อมข้อมูลหนังสือ
  writeBlock_(ss.getSheetByName(S_SUM), key, items.map(function (it) {
    return [no, date, project, dept, proc, desc, String(it.name || ''), num_(it.qty), String(it.unit || ''), num_(it.price), '=H{r}*J{r}', total, adv];
  }), { 2: F_DATE, 10: F_MONEY, 11: F_MONEY, 12: F_MONEY, 13: F_MONEY });
}

/**
 * แทนที่แถวของหนังสือเลข key ด้วย rows (เพิ่ม/ลดจำนวนแถวตามต้องการ)
 * ถ้ายังไม่มี จะแทรกตามลำดับเลขหนังสือ (ก่อนแถว "รวมทั้งหมด")
 */
function writeBlock_(sh, key, rows, fmts) {
  if (!sh) return;
  var last = sh.getLastRow();
  var keys = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (v) { return rowKey_(v[0]); }) : [];
  var idx = [];
  keys.forEach(function (k, i) { if (k === key) idx.push(i); });

  // แถวเดิมไม่ติดกัน → ลบทิ้งทั้งหมดแล้วแทรกใหม่
  if (idx.length && idx[idx.length - 1] - idx[0] + 1 !== idx.length) {
    for (var d = idx.length - 1; d >= 0; d--) { sh.deleteRow(idx[d] + 2); keys.splice(idx[d], 1); }
    idx = [];
  }

  var start, need = rows.length, refRow = 0;
  if (idx.length) {
    start = idx[0] + 2;
    var have = idx.length;
    if (need > have) {
      sh.insertRowsAfter(start + have - 1, need - have);
      refRow = start;
    } else if (need < have) {
      sh.deleteRows(start + need, have - need);
    }
  } else {
    if (!need) return;
    var pos = -1;
    for (var i = 0; i < keys.length; i++) if (keys[i] > key) { pos = i; break; }
    if (pos >= 0) {
      start = pos + 2;
      sh.insertRowsBefore(start, need);
      if (start - 1 >= 2 && isFinite(keys[pos - 1])) refRow = start - 1;
      else if (isFinite(keys[pos])) refRow = start + need;
    } else {
      start = last + 1;
      if (start + need - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), start + need - 1 - sh.getMaxRows());
      if (last >= 2 && isFinite(keys[keys.length - 1])) refRow = last;
    }
  }
  if (!need) return;

  var width = rows[0].length;
  var lastCol = Math.max(sh.getLastColumn(), width);
  if (refRow) {
    sh.getRange(refRow, 1, 1, lastCol).copyTo(sh.getRange(start, 1, need, lastCol), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  }
  var values = rows.map(function (row, j) {
    return row.map(function (v) { return typeof v === 'string' && v.charAt(0) === '=' ? v.replace(/\{r\}/g, String(start + j)) : v; });
  });
  sh.getRange(start, 1, need, width).setValues(values);
  Object.keys(fmts || {}).forEach(function (c) { sh.getRange(start, Number(c), need, 1).setNumberFormat(fmts[c]); });
}

/** แถว "รวมทั้งหมด" ในชีตทะเบียน: ให้สูตรครอบทุกแถวข้อมูลเสมอ */
function fixTotal_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return;
  var a = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = a.length - 1; i >= 0; i--) {
    if (String(a[i][0]).trim() === TOTAL_LABEL) {
      var row = i + 2;
      sh.getRange(row, 9).setFormula('=SUM(I2:I' + (row - 1) + ')');
      return;
    }
  }
}

/* ---------------- helpers ---------------- */

function itemsOf_(r) {
  var items = (r.form && r.form.items) || [];
  return items.filter(function (it) { return it && (String(it.name || '').trim() || it.qty || it.price); });
}
function noOf_(r) { return PREFIX + r.yy + '-' + r.n; }
function keyOf_(yy, n) { return Number(yy) * 100000 + Number(n); }
function rowKey_(v) {
  var m = String(v).match(/(\d{2})-(\d+)\s*$/);
  return m ? Number(m[1]) * 100000 + Number(m[2]) : Infinity;
}
function num_(v) { var x = parseFloat(v); return isNaN(x) ? '' : x; }
/** 'YYYY-MM-DD' → ค่าวันที่ของชีต (ไม่ขึ้นกับโซนเวลาของไฟล์) */
function dateSerial_(s) {
  var m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86400000 + 25569 : '';
}
/** ISO timestamp → วันเวลาไทยในรูปค่าของชีต */
function dtSerial_(iso) {
  var t = Date.parse(iso || '');
  return isNaN(t) ? '' : (t + TH_OFFSET_MS) / 86400000 + 25569;
}
/** ค่าที่อ่านจากชีต (Date ตามโซนของไฟล์ หรือตัวเลข) → serial */
function cellSerial_(v, tz) {
  if (v instanceof Date) return Date.parse(Utilities.formatDate(v, tz, "yyyy-MM-dd'T'HH:mm:ss'Z'")) / 86400000 + 25569;
  return typeof v === 'number' ? v : NaN;
}
function readByKey_(sh, width) {
  var map = {}, last = sh.getLastRow();
  if (last < 2) return map;
  sh.getRange(2, 1, last - 1, width).getValues().forEach(function (row) {
    var k = rowKey_(row[0]);
    if (isFinite(k)) map[k] = row;
  });
  return map;
}
function countByKey_(sh) {
  var map = {}, last = sh.getLastRow();
  if (last < 2) return map;
  sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (row) {
    var k = rowKey_(row[0]);
    if (isFinite(k)) map[k] = (map[k] || 0) + 1;
  });
  return map;
}
function fetchJson_(url) {
  var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'Cache-Control': 'no-cache' } });
  if (res.getResponseCode() !== 200) throw new Error('API ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  return JSON.parse(res.getContentText());
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
