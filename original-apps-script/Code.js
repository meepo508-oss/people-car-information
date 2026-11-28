/**
 * เว็บแอป บันทึกวันทำงาน พขร. / สถานะรถ + แดชบอร์ด + แก้ไขข้อมูลคน/รถ
 * อ่าน-เขียน Google Sheet โดยตรง
 */

// ===================== ตั้งค่า =====================
var CONFIG = {
  SPREADSHEET_ID: '15Jm8Z8MJXNbYW6hSZxIS9UXE6lwywNXbXgaJbucDks0',
  HEADER_ROW: 3,          // แถวหัวตาราง
  DATA_START_ROW: 4,      // แถวแรกของข้อมูล

  PEOPLE: {               // ชีต "ข้อมูลคน" ใช้คอลัมน์ A - T
    GID: 966172745,
    LAST_COL: 20,
    COL: { PLATE: 2, VTYPE: 3, VNO: 4, SEQ: 5, NAME: 6, CODE: 7, PHONE: 8, SAP: 9, IDCARD: 10, START: 20 },
    CARD_FROM: 11, CARD_TO: 19   // K - S  (TOP ... FPT)
  },
  VEHICLES: {             // ชีต "ข้อมูลรถ" ใช้คอลัมน์ A - S (I = กลุ่มรถ)
    GID: 1959790490,
    LAST_COL: 19,
    COL: { SUPERVISOR: 1, VNO: 2, HEAD: 3, TAIL: 4, VTYPE: 5 },
    CARD_FROM: 11, CARD_TO: 19   // K - S  (TOP ... FPT)  * หาตำแหน่งจริงจากหัวตารางอีกครั้งใน masterCfg_
  },

  // ชีตที่เว็บแอปสร้างเอง (ถ้ายังไม่มี)
  ATTENDANCE_SHEET: 'บันทึกวันทำงาน',
  ATTENDANCE_HEADERS: ['วันที่', 'รหัสคน', 'ชื่อ', 'เบอร์รถ', 'สถานะ', 'หมายเหตุ', 'ผู้บันทึก', 'เวลาบันทึก'],
  VEHICLE_LOG_SHEET: 'บันทึกสถานะรถ',
  VEHICLE_LOG_HEADERS: ['วันที่', 'เบอร์รถ', 'ทะเบียนหัว', 'สถานะหัว', 'หมายเหตุหัว', 'ทะเบียนหาง', 'สถานะหาง', 'หมายเหตุหาง', 'ผู้บันทึก', 'เวลาบันทึก'],
  RATIO_SHEET: 'เป้า Driver ratio',
  RATIO_HEADERS: ['ประเภทรถ', 'Driver ratio เป้า', 'แก้ไขโดย', 'เวลาแก้ไข'],
  AUDIT_SHEET: 'ประวัติแก้ไขข้อมูล',
  AUDIT_HEADERS: ['เวลา', 'ผู้แก้ไข', 'ชีต', 'แถว', 'คอลัมน์', 'หัวคอลัมน์', 'ค่าเดิม', 'ค่าใหม่'],

  ATTENDANCE_STATUSES: ['W', 'OFF', 'SL', 'PL', 'AL', 'WH'],
  VEHICLE_STATUSES: ['ใช้งาน', 'จอด', 'ซ่อม']
};

var TZ = 'Asia/Bangkok';

// ===================== Web app =====================
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('บันทึกงาน พขร. / รถ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

// ===================== Helpers =====================
// เปิดไฟล์ครั้งเดียวต่อ 1 คำขอ (openById ช้า - ไฟล์นี้ใหญ่)
var SS_CACHE_ = null, GID_CACHE_ = {};
function ss_() {
  return SS_CACHE_ || (SS_CACHE_ = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID));
}

function sheetByGid_(gid) {
  if (GID_CACHE_[gid]) return GID_CACHE_[gid];
  var sheets = ss_().getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId() === gid) return (GID_CACHE_[gid] = sheets[i]);
  }
  throw new Error('ไม่พบชีต gid=' + gid);
}

function logSheet_(name, headers) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    trimSheet_(sh, headers.length); // เปิดเซลเท่าที่ใช้ (ชีตใหม่มี 1000 แถว x 26 คอลัมน์)
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e7e7e7');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@'); // เก็บวันที่เป็นข้อความ yyyy-MM-dd
  }
  // ชีตที่มีอยู่แล้ว: ไม่ตัดแถวทุกครั้งที่อ่าน (ช้า) - ให้ tidySheets_ ทำเป็นรอบๆ แทน
  return sh;
}

/**
 * ตัดแถว/คอลัมน์ว่างที่เกินออก ให้เหลือเท่าที่ใช้จริง
 * - ไม่ลบแถว/คอลัมน์ที่มีข้อมูล
 * - เหลืออย่างน้อย 2 แถว (หัว + 1 แถว เพราะแถว 1 ถูกตรึง) และ cols คอลัมน์
 */
function trimSheet_(sh, cols) {
  var lastRow = Math.max(sh.getLastRow(), 2);
  var lastCol = Math.max(sh.getLastColumn(), cols);
  var mr = sh.getMaxRows(), mc = sh.getMaxColumns();
  if (mr > lastRow) sh.deleteRows(lastRow + 1, mr - lastRow);
  else if (mr < 2) sh.insertRowsAfter(mr, 2 - mr);
  if (mc > lastCol) sh.deleteColumns(lastCol + 1, mc - lastCol);
  else if (mc < cols) sh.insertColumnsAfter(mc, cols - mc);
}

/** เพิ่มแถวให้พอสำหรับเขียนถึงแถวที่ rows */
function ensureRows_(sh, rows) {
  var mr = sh.getMaxRows();
  if (mr < rows) sh.insertRowsAfter(mr, rows - mr);
}

function userEmail_() {
  try { return Session.getActiveUser().getEmail() || ''; } catch (e) { return ''; }
}

function now_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function dateKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v || '').trim();
}

function str_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
  return String(v == null ? '' : v).trim();
}

function personKey_(code, name) {
  code = str_(code);
  return code ? code : 'ชื่อ:' + str_(name);
}

/**
 * ตั้งค่าคอลัมน์ของชีตหลัก โดยหาตำแหน่งคอลัมน์บัตร (TOP ... FPT) จากหัวตารางจริง
 * -> ถ้ามีคนแทรก/ลบคอลัมน์ในชีต (เช่น เพิ่ม "กลุ่มรถ" ที่ I) ช่วงคอลัมน์บัตรจะเลื่อนตามให้เอง
 * คอลัมน์ที่อยู่หลังคอลัมน์บัตร (เช่น วันเริ่มงาน) เลื่อนตามด้วย
 */
var CFG_CACHE_ = {};
function masterCfg_(kind) {
  if (CFG_CACHE_[kind]) return CFG_CACHE_[kind];
  var base = kind === 'people' ? CONFIG.PEOPLE : kind === 'vehicles' ? CONFIG.VEHICLES : null;
  if (!base) throw new Error('ไม่รู้จักประเภทข้อมูล: ' + kind);
  var cfg = JSON.parse(JSON.stringify(base));
  try {
    var sh = sheetByGid_(base.GID);
    var w = Math.min(Math.max(sh.getLastColumn(), base.LAST_COL), 60);
    var h = sh.getRange(CONFIG.HEADER_ROW, 1, 1, w).getDisplayValues()[0]
      .map(function (x) { return str_(x).toUpperCase(); });
    var from = h.indexOf('TOP') + 1, to = h.indexOf('FPT') + 1;
    if (from > 0 && to >= from) {
      var shift = to - base.CARD_TO;
      cfg.CARD_FROM = from; cfg.CARD_TO = to;
      cfg.LAST_COL = base.LAST_COL + shift;
      Object.keys(cfg.COL).forEach(function (k) { if (base.COL[k] > base.CARD_TO) cfg.COL[k] = base.COL[k] + shift; });
    }
  } catch (e) { /* ใช้ค่าตั้งต้น */ }
  return (CFG_CACHE_[kind] = cfg);
}

function rowKey_(kind, display) {
  var cfg = masterCfg_(kind);
  if (kind === 'people') return personKey_(display[cfg.COL.CODE - 1], display[cfg.COL.NAME - 1]);
  return str_(display[cfg.COL.VNO - 1]);
}

/** อ่านข้อมูลหลัก (คน / รถ) */
function readMaster_(kind) {
  var cfg = masterCfg_(kind);
  var sh = sheetByGid_(cfg.GID);
  var lastRow = sh.getLastRow();
  var headers = sh.getRange(CONFIG.HEADER_ROW, 1, 1, cfg.LAST_COL).getDisplayValues()[0]
    .map(function (h) { return str_(h); });

  var rows = [];
  var formulaCols = {};
  if (lastRow >= CONFIG.DATA_START_ROW) {
    var n = lastRow - CONFIG.DATA_START_ROW + 1;
    var rng = sh.getRange(CONFIG.DATA_START_ROW, 1, n, cfg.LAST_COL);
    var display = rng.getDisplayValues();
    var formulas = rng.getFormulas();
    for (var r = 0; r < n; r++) {
      var d = display[r].map(str_);
      var keyCol = kind === 'people' ? cfg.COL.NAME : cfg.COL.VNO;
      if (!d[keyCol - 1]) continue; // ข้ามแถวว่าง (คน: ไม่มีชื่อ / รถ: ไม่มีเบอร์รถ)
      var fcols = [];
      for (var c = 0; c < cfg.LAST_COL; c++) {
        if (formulas[r][c]) { fcols.push(c); formulaCols[c] = true; }
      }
      rows.push({ row: CONFIG.DATA_START_ROW + r, key: rowKey_(kind, d), cells: d, formulaCols: fcols });
    }
  }
  return {
    sheetName: sh.getName(),
    headers: headers,
    rows: rows,
    formulaCols: Object.keys(formulaCols).map(Number),
    dataStart: CONFIG.DATA_START_ROW,
    cardFrom: cfg.CARD_FROM - 1,
    cardTo: cfg.CARD_TO - 1,
    col: Object.keys(cfg.COL).reduce(function (o, k) { o[k] = cfg.COL[k] - 1; return o; }, {})
  };
}

// ===================== API: เริ่มต้น =====================
/**
 * ตัดเซลว่างของชีตที่เว็บแอปสร้าง (เฉพาะชีตที่มีอยู่แล้ว)
 * ทำอย่างมาก 1 ครั้ง / 6 ชม. (การลบแถวทำให้ทั้งไฟล์คำนวณใหม่ -> ช้า ถ้าทำทุกครั้งที่เปิด)
 */
function tidySheets_() {
  var cache = CacheService.getScriptCache();
  if (cache.get('tidy')) return;
  cache.put('tidy', '1', 21600);
  var ss = ss_();
  [[CONFIG.ATTENDANCE_SHEET, CONFIG.ATTENDANCE_HEADERS], [CONFIG.VEHICLE_LOG_SHEET, CONFIG.VEHICLE_LOG_HEADERS],
   [CONFIG.AUDIT_SHEET, CONFIG.AUDIT_HEADERS], [CONFIG.RATIO_SHEET, CONFIG.RATIO_HEADERS]].forEach(function (x) {
    var sh = ss.getSheetByName(x[0]);
    if (sh) { try { trimSheet_(sh, x[1].length); } catch (e) { /* ผู้ใช้อาจไม่มีสิทธิ์แก้ - ข้าม */ } }
  });
}

/**
 * โหลดทุกอย่างที่หน้าแรกต้องใช้ใน "คำขอเดียว" (เดิมแยก 3 คำขอ)
 * attDate / vehDate: วันที่ที่เปิดอยู่ (ว่าง = วันนี้)
 * perf: เวลาที่ใช้แต่ละขั้น (มิลลิวินาที) ไว้ตรวจความช้า
 */
function getBootstrap(attDate, vehDate) {
  var perf = {}, t = Date.now();
  function mark(k) { var n = Date.now(); perf[k] = n - t; t = n; }
  var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  attDate = attDate || today; vehDate = vehDate || today;
  validateDate_(attDate); validateDate_(vehDate);
  ss_(); mark('openFile');
  tidySheets_(); mark('tidy');
  var people = readMaster_('people'); mark('people');
  var vehicles = readMaster_('vehicles'); mark('vehicles');
  var ratio = getRatioTargets_(); mark('ratio');
  var att = getAttendance(attDate); mark('attLog');
  var veh = getVehicleLog(vehDate); mark('vehLog');
  return {
    user: userEmail_(),
    today: today,
    people: people,
    vehicles: vehicles,
    attendanceStatuses: CONFIG.ATTENDANCE_STATUSES,
    vehicleStatuses: CONFIG.VEHICLE_STATUSES,
    ratio: ratio,
    day: { att: { date: attDate, saved: att }, veh: { date: vehDate, saved: veh } },
    perf: perf
  };
}

// ===================== API: เป้า Driver ratio =====================
/** คืน { targets: {ประเภท: ratio}, order: [ประเภท...] } */
function getRatioTargets_() {
  var sh = ss_().getSheetByName(CONFIG.RATIO_SHEET);
  var out = { targets: {}, order: [] };
  var last = sh ? sh.getLastRow() : 0;
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (v) {
    var t = str_(v[0]);
    if (!t) return;
    var n = Number(v[1]);
    if (v[1] !== '' && !isNaN(n)) out.targets[t] = n;
    out.order.push(t);
  });
  return out;
}

/** targets: { ประเภท: ratio | '' }  ('' = ล้างเป้า) */
function saveRatioTargets(targets) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = logSheet_(CONFIG.RATIO_SHEET, CONFIG.RATIO_HEADERS);
    var by = userEmail_(), at = now_();
    var last = sh.getLastRow();
    var vals = last >= 2 ? sh.getRange(2, 1, last - 1, 4).getValues() : [];
    var index = {};
    vals.forEach(function (v, i) { index[str_(v[0])] = i; });
    Object.keys(targets).forEach(function (type) {
      var raw = str_(targets[type]);
      var n = raw === '' ? '' : Number(raw);
      if (n !== '' && (isNaN(n) || n < 0 || n > 10)) throw new Error('Driver ratio ของ "' + type + '" ต้องเป็นตัวเลข 0 - 10');
      var row = [type, n, by, at];
      if (index[type] !== undefined) vals[index[type]] = row;
      else { index[type] = vals.length; vals.push(row); }
    });
    if (vals.length) {
      ensureRows_(sh, vals.length + 1);
      sh.getRange(2, 1, vals.length, 4).setValues(vals);
    }
    return getRatioTargets_();
  } finally {
    lock.releaseLock();
  }
}

// ===================== API: บันทึกรายวัน =====================
function getAttendance(date) {
  return readDay_(logSheet_(CONFIG.ATTENDANCE_SHEET, CONFIG.ATTENDANCE_HEADERS), date, 8, function (v) {
    return { status: str_(v[4]), note: str_(v[5]), by: str_(v[6]), at: str_(v[7]) };
  });
}

function getVehicleLog(date) {
  return readDay_(vehLogSheet_(), date, 10, function (v) {
    return {
      status: str_(v[3]), note: str_(v[4]),     // หัว
      tstatus: str_(v[6]), tnote: str_(v[7]),   // หาง
      by: str_(v[8]), at: str_(v[9])
    };
  });
}

/** ชีตบันทึกสถานะรถ (แปลงรูปแบบเก่า 7 คอลัมน์ -> แยกหัว/หาง ให้อัตโนมัติ) */
function vehLogSheet_() {
  var sh = logSheet_(CONFIG.VEHICLE_LOG_SHEET, CONFIG.VEHICLE_LOG_HEADERS);
  var h = sh.getRange(1, 1, 1, 4).getDisplayValues()[0];
  if (str_(h[3]) === 'สถานะ') {
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var last = sh.getLastRow();
      var vals = last >= 2 ? sh.getRange(2, 1, last - 1, 7).getValues() : [];
      var nv = vals.map(function (v) { return [v[0], v[1], v[2], v[3], v[4], '', '', '', v[5], v[6]]; });
      var hdr = CONFIG.VEHICLE_LOG_HEADERS;
      sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold').setBackground('#e7e7e7');
      if (nv.length) sh.getRange(2, 1, nv.length, hdr.length).setValues(nv);
    } finally { lock.releaseLock(); }
  }
  return sh;
}

/** คืน { key(คอลัมน์ B): mapFn(แถว) } ของวันที่ระบุ */
function readDay_(sh, date, width, mapFn) {
  var out = {};
  var last = sh.getLastRow();
  if (last < 2) return out;
  var vals = sh.getRange(2, 1, last - 1, width).getValues();
  vals.forEach(function (v) {
    if (dateKey_(v[0]) !== date) return;
    out[str_(v[1])] = mapFn(v);
  });
  return out;
}

/**
 * entries: [{key, name, vno, status, note}]  (status ว่าง = ลบรายการของวันนั้น)
 */
function saveAttendance(date, entries) {
  validateDate_(date);
  entries.forEach(function (e) { e.date = date; });
  return saveAttendanceMulti(entries);
}

/** หลายวันพร้อมกัน (จากปฏิทิน)  entries: [{date, key, name, vno, status, note}] */
function saveAttendanceMulti(entries) {
  entries.forEach(function (e) {
    validateDate_(e.date);
    if (e.status && CONFIG.ATTENDANCE_STATUSES.indexOf(e.status) < 0) throw new Error('สถานะไม่ถูกต้อง: ' + e.status);
  });
  var by = userEmail_(), at = now_();
  return upsertRows_(logSheet_(CONFIG.ATTENDANCE_SHEET, CONFIG.ATTENDANCE_HEADERS), entries, function (e) {
    return [e.date, e.key, e.name || '', e.vno || '', e.status || '', e.note || '', by, at];
  });
}

/** entries: [{key(=เบอร์รถ), head, status, note, tail, tstatus, tnote}]  (status ทั้งหัวและหางว่าง = ลบ) */
function saveVehicleLog(date, entries) {
  validateDate_(date);
  entries.forEach(function (e) { e.date = date; });
  return saveVehicleLogMulti(entries);
}

/** หลายวันพร้อมกัน (จากปฏิทิน)  entries: [{date, key, head, status, note, tail, tstatus, tnote}] */
function saveVehicleLogMulti(entries) {
  entries.forEach(function (e) {
    validateDate_(e.date);
    [e.status, e.tstatus].forEach(function (s) {
      if (s && CONFIG.VEHICLE_STATUSES.indexOf(s) < 0) throw new Error('สถานะไม่ถูกต้อง: ' + s);
    });
  });
  var by = userEmail_(), at = now_();
  return upsertRows_(vehLogSheet_(), entries, function (e) {
    return [e.date, e.key, e.head || '', e.status || '', e.note || '', e.tail || '', e.tstatus || '', e.tnote || '', by, at];
  });
}

/**
 * อ่านบันทึกช่วงวันที่ (พร้อมหมายเหตุ) สำหรับปฏิทิน
 * kind: 'att' | 'veh', key: ถ้าระบุ = เฉพาะคน/รถนั้น
 */
function getLogRange(kind, from, to, key) {
  validateDate_(from); validateDate_(to);
  var att = kind === 'att';
  var sh = att ? logSheet_(CONFIG.ATTENDANCE_SHEET, CONFIG.ATTENDANCE_HEADERS) : vehLogSheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, att ? 8 : 10).getValues();
  key = key ? String(key) : '';
  var out = [];
  vals.forEach(function (v) {
    var d = dateKey_(v[0]);
    if (d < from || d > to) return;
    var k = str_(v[1]);
    if (key && k !== key) return;
    out.push(att
      ? { date: d, key: k, name: str_(v[2]), vno: str_(v[3]), status: str_(v[4]), note: str_(v[5]), by: str_(v[6]), at: str_(v[7]) }
      : { date: d, key: k, status: str_(v[3]), note: str_(v[4]), tstatus: str_(v[6]), tnote: str_(v[7]), by: str_(v[8]), at: str_(v[9]) });
  });
  return out;
}

function validateDate_(date) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date))) throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
}

/** upsert ตาม (วันที่, key)  entries ต้องมี e.date */
function upsertRows_(sh, entries, toRow) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var width = toRow({}).length;
    var last = sh.getLastRow();
    var vals = last >= 2 ? sh.getRange(2, 1, last - 1, width).getValues() : [];

    var dates = {};
    entries.forEach(function (e) { dates[e.date] = true; });
    var index = {};
    vals.forEach(function (v, i) {
      var d = dateKey_(v[0]);
      if (dates[d]) index[d + '|' + str_(v[1])] = i;
    });

    var appended = [], deleted = [], minI = Infinity, maxI = -1;
    entries.forEach(function (e) {
      var key = str_(e.key);
      if (!key) return;
      var i = index[e.date + '|' + key];
      if (!e.status && !e.tstatus) {
        if (i !== undefined) deleted.push(i);
        return;
      }
      var row = toRow(e);
      if (i !== undefined) {
        vals[i] = row; minI = Math.min(minI, i); maxI = Math.max(maxI, i);
      } else {
        appended.push(row);
      }
    });

    if (deleted.length) {
      // มีการลบ -> เขียนทั้งชีตใหม่ (ครั้งเดียว)
      var del = {};
      deleted.forEach(function (i) { del[i] = true; });
      var kept = vals.filter(function (v, i) { return !del[i]; }).concat(appended);
      ensureRows_(sh, kept.length + 1);
      if (last >= 2) sh.getRange(2, 1, last - 1, width).clearContent();
      if (kept.length) sh.getRange(2, 1, kept.length, width).setValues(kept);
      trimSheet_(sh, width); // ลบแถวว่างที่เหลือหลังลบรายการ
    } else {
      if (maxI >= 0) sh.getRange(2 + minI, 1, maxI - minI + 1, width).setValues(vals.slice(minI, maxI + 1));
      if (appended.length) {
        var start = Math.max(last, 1) + 1;
        ensureRows_(sh, start + appended.length - 1);
        sh.getRange(start, 1, appended.length, width).setValues(appended);
      }
    }
    return { saved: entries.length - deleted.length, deleted: deleted.length, at: now_() };
  } finally {
    lock.releaseLock();
  }
}

// ===================== API: แดชบอร์ด =====================
/** คืนข้อมูลดิบช่วงวันที่ [from, to] (yyyy-MM-dd) */
function getDashboard(from, to) {
  validateDate_(from); validateDate_(to);
  function pick(sh, cols) {
    var last = sh.getLastRow();
    if (last < 2) return [];
    var vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
    var out = [];
    vals.forEach(function (v) {
      var d = dateKey_(v[0]);
      if (d < from || d > to) return;
      out.push(cols.map(function (c) { return c === 0 ? d : str_(v[c]); }));
    });
    return out;
  }
  return {
    // [วันที่, key, ชื่อ, เบอร์รถ, สถานะ]
    attendance: pick(logSheet_(CONFIG.ATTENDANCE_SHEET, CONFIG.ATTENDANCE_HEADERS), [0, 1, 2, 3, 4]),
    // [วันที่, เบอร์รถ, สถานะหัว, หมายเหตุหัว, สถานะหาง, หมายเหตุหาง]
    vehicles: pick(vehLogSheet_(), [0, 1, 3, 4, 6, 7])
  };
}

// ===================== API: แก้ไขข้อมูลคน / รถ =====================
/**
 * แก้ข้อมูลในชีตหลักโดยตรง
 * kind: 'people' | 'vehicles'
 * row: เลขแถวในชีต, expectedKey: key ของแถวตอนที่โหลดมา (กันแก้ผิดแถวหากชีตถูกเรียงใหม่)
 * changes: { colIndex(0-based): 'ค่าใหม่' }
 */
function updateMasterRow(kind, row, expectedKey, changes) {
  var cfg = masterCfg_(kind);
  row = Number(row);
  if (!(row >= CONFIG.DATA_START_ROW)) throw new Error('เลขแถวไม่ถูกต้อง');

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = sheetByGid_(cfg.GID);
    var rng = sh.getRange(row, 1, 1, cfg.LAST_COL);
    var values = rng.getValues()[0];
    var display = rng.getDisplayValues()[0].map(str_);
    var formulas = rng.getFormulas()[0];
    var headers = sh.getRange(CONFIG.HEADER_ROW, 1, 1, cfg.LAST_COL).getDisplayValues()[0];

    if (rowKey_(kind, display) !== expectedKey) {
      throw new Error('ข้อมูลแถวนี้ในชีตถูกเปลี่ยน/เรียงใหม่ระหว่างแก้ไข กรุณากด "โหลดใหม่" แล้วลองอีกครั้ง');
    }

    var by = userEmail_(), at = now_(), audit = [];
    Object.keys(changes).forEach(function (k) {
      var c = Number(k);
      if (!(c >= 0 && c < cfg.LAST_COL)) throw new Error('คอลัมน์ไม่ถูกต้อง: ' + k);
      if (formulas[c]) throw new Error('คอลัมน์ "' + headers[c] + '" เป็นสูตร แก้ไม่ได้');
      var input = str_(changes[k]);
      if (input === display[c]) return;
      checkFormat_(kind, cfg, c, input);
      var cell = sh.getRange(row, c + 1);
      var conv = convertInput_(values[c], input);
      cell.setValue(conv.value);
      if (conv.format) cell.setNumberFormat(conv.format);
      audit.push([at, by, sh.getName(), row, columnLetter_(c + 1), str_(headers[c]), display[c], input]);
    });

    if (audit.length) {
      var ash = logSheet_(CONFIG.AUDIT_SHEET, CONFIG.AUDIT_HEADERS);
      var start = ash.getLastRow() + 1;
      ensureRows_(ash, start + audit.length - 1);
      ash.getRange(start, 1, audit.length, audit[0].length).setValues(audit);
    }
    SpreadsheetApp.flush();

    var fresh = rng.getDisplayValues()[0].map(str_);
    return { row: row, key: rowKey_(kind, fresh), cells: fresh, changed: audit.length };
  } finally {
    lock.releaseLock();
  }
}

/** รูปแบบที่บังคับ: เบอร์โทร 081-2345678 / บัตรประชาชน 1-2345-67890-12-3 */
function checkFormat_(kind, cfg, c, v) {
  if (!v || kind !== 'people') return;
  if (c === cfg.COL.PHONE - 1 && !/^\d{3}-\d{7}$/.test(v)) throw new Error('เบอร์โทรต้องเป็นรูปแบบ ***-******* (เช่น 081-2345678)');
  if (c === cfg.COL.IDCARD - 1 && !/^\d-\d{4}-\d{5}-\d{2}-\d$/.test(v)) throw new Error('เลขบัตรประชาชนต้องเป็นรูปแบบ *-****-*****-**-* (13 หลัก)');
}

/** คอลัมน์ที่กรอกได้ตอนเพิ่มคนใหม่ (0-based): ชื่อ-สกุล, รหัส, เบอร์โทร, รหัส SAP, บัตรประชาชน */
function peopleAddCols_(cfg) {
  return [cfg.COL.NAME, cfg.COL.CODE, cfg.COL.PHONE, cfg.COL.SAP, cfg.COL.IDCARD].map(function (x) { return x - 1; });
}

/** สูตรแบบกระจายผล (ARRAYFORMULA ฯลฯ) - คอลัมน์แบบนี้ห้ามคัดลอก/ล้าง ไม่งั้นผลจะชนกัน */
var ARRAY_FN_ = /ARRAYFORMULA|QUERY\(|FILTER\(|SORT\(|UNIQUE\(|BYROW\(|MAP\(|SEQUENCE\(|IMPORTRANGE\(|FLATTEN\(/i;

/**
 * เพิ่มคน / รถใหม่ ที่ "แถวแรกของข้อมูล" (แถว 4) แล้วดันข้อมูลเดิมลงไป 1 แถว
 * วิธีทำ: แทรกแถวว่างใต้แถว 4 -> ย้ายข้อมูลแถว 4 (ค่า+สูตร+รูปแบบ) ลงไปแถว 5 -> แถว 4 กลายเป็นแถวใหม่
 *   (ทำแบบนี้แทนการแทรกเหนือแถว 4 เพราะช่วงอ้างอิงที่เริ่มแถว 4 เช่น A4:T, การจัดรูปแบบตามเงื่อนไข
 *    จะยังครอบคลุมแถวใหม่ ไม่หลุด)
 * - แถวใหม่ได้สูตรและรูปแบบเหมือนแถวที่ถูกดันลง
 * - expectedTopKey: key ของแถว 4 ตอนโหลด (กันทำผิดที่ถ้าชีตถูกแก้ระหว่างนั้น)
 * values: { colIndex(0-based): 'ค่า' }
 */
function addMasterRow(kind, expectedTopKey, values) {
  var cfg = masterCfg_(kind);
  var top = CONFIG.DATA_START_ROW;
  var allowed = kind === 'people' ? peopleAddCols_(cfg) : null;
  var clean = {};
  Object.keys(values || {}).forEach(function (k) {
    var c = Number(k), v = str_(values[k]);
    if (!(c >= 0 && c < cfg.LAST_COL)) throw new Error('คอลัมน์ไม่ถูกต้อง: ' + k);
    if (allowed && allowed.indexOf(c) < 0) throw new Error('คอลัมน์นี้กรอกตอนเพิ่มคนไม่ได้: ' + k);
    checkFormat_(kind, cfg, c, v);
    if (v) clean[c] = v;
  });
  if (kind === 'people') {
    if (!clean[cfg.COL.NAME - 1]) throw new Error('กรุณากรอกชื่อ-สกุล');
  } else {
    if (!clean[cfg.COL.VNO - 1]) throw new Error('กรุณากรอกเบอร์รถ');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = sheetByGid_(cfg.GID);
    var width = Math.max(sh.getLastColumn(), cfg.LAST_COL);
    var topRng = sh.getRange(top, 1, 1, width);
    var topDisplay = topRng.getDisplayValues()[0].map(str_);
    var keyCol = kind === 'people' ? cfg.COL.NAME : cfg.COL.VNO;
    var topKey = topDisplay[keyCol - 1] ? rowKey_(kind, topDisplay) : '';
    if (topKey !== str_(expectedTopKey)) {
      throw new Error('ข้อมูลในชีตถูกเปลี่ยน/เรียงใหม่ระหว่างนี้ กรุณากด "โหลดใหม่" แล้วลองอีกครั้ง');
    }
    var topValues = topRng.getValues()[0];
    var topF = topRng.getFormulasR1C1()[0];
    var headers = sh.getRange(CONFIG.HEADER_ROW, 1, 1, cfg.LAST_COL).getDisplayValues()[0];
    // คอลัมน์ที่มีสูตรกระจายผล ตั้งแต่แถว 1 ถึงแถว 4 -> ข้าม
    var hdrF = sh.getRange(1, 1, top, width).getFormulas();
    var arrCol = [];
    for (var a = 0; a < width; a++) {
      arrCol[a] = hdrF.some(function (r) { return r[a] && ARRAY_FN_.test(r[a]); });
    }

    // กันข้อมูลซ้ำ: รหัสพนักงาน (คน) / เบอร์รถ (รถ)
    var uc = kind === 'people' ? cfg.COL.CODE : cfg.COL.VNO;
    var uv = clean[uc - 1];
    var last = sh.getLastRow();
    if (uv && last >= CONFIG.DATA_START_ROW) {
      var col = sh.getRange(CONFIG.DATA_START_ROW, uc, last - CONFIG.DATA_START_ROW + 1, 1).getDisplayValues();
      for (var i = 0; i < col.length; i++) {
        if (str_(col[i][0]) === uv) throw new Error('"' + str_(headers[uc - 1]) + '" ' + uv + ' มีอยู่แล้วที่แถว ' + (CONFIG.DATA_START_ROW + i));
      }
    }

    var row = top;
    // ช่วงคอลัมน์ต่อเนื่องที่ตรงเงื่อนไข -> [[start(0-based), len], ...]
    function runsOf(pred) {
      var out = [], s = -1;
      for (var x = 0; x <= width; x++) {
        var ok = x < width && pred(x);
        if (ok && s < 0) s = x;
        if (!ok && s >= 0) { out.push([s, x - s]); s = -1; }
      }
      return out;
    }
    // ใช้อ่าน/เขียนค่าตรงๆ แทน copyTo/clear เพราะชีตเปิดตัวกรองไว้
    // (copyTo ใช้ไม่ได้กับช่วงที่มีแถวถูกกรองซ่อน)
    var valRuns = runsOf(function (i) { return !arrCol[i] && !topF[i]; });   // ค่าธรรมดา
    var fRuns = runsOf(function (i) { return !arrCol[i] && !!topF[i]; });    // สูตร
    var topNotes = topRng.getNotes()[0];
    // ข้อความที่หน้าตาเหมือนตัวเลข/วันที่ (เช่น 0812345678, 10-12) ต้องคงเป็นข้อความ ไม่ให้ชีตแปลงเอง
    var moveVals = topValues.map(function (v) {
      return (typeof v === 'string' && v !== '' && (/^[\d\s.,:\/+\-]+$/.test(v) || /^[=+]/.test(v))) ? "'" + v : v;
    });

    // 1) แทรกแถวว่างใต้แถว 4 (รูปแบบสืบทอดจากแถว 4) แล้วเขียนข้อมูลแถว 4 ลงแถว 5
    //    ถ้าแถว 5 ว่างทั้งแถวอยู่แล้ว (เช่น ค้างจากการเพิ่มที่ไม่สำเร็จ) ใช้แถวนั้นเลย ไม่แทรกเพิ่ม
    var below = sh.getRange(top + 1, 1, 1, width);
    var belowEmpty = below.getValues()[0].every(function (v) { return v === ''; }) &&
                     below.getFormulas()[0].every(function (f) { return !f; });
    var inserted = !belowEmpty;
    if (inserted) sh.insertRowAfter(top);
    try {
      valRuns.forEach(function (r) {
        sh.getRange(top + 1, r[0] + 1, 1, r[1]).setValues([moveVals.slice(r[0], r[0] + r[1])]);
      });
      fRuns.forEach(function (r) {
        sh.getRange(top + 1, r[0] + 1, 1, r[1]).setFormulasR1C1([topF.slice(r[0], r[0] + r[1])]);
      });
      if (topNotes.some(function (n) { return n; })) sh.getRange(top + 1, 1, 1, width).setNotes([topNotes]);
      SpreadsheetApp.flush();
    } catch (err) {
      // ย้อนกลับ: ลบแถวที่เพิ่งแทรก (ข้อมูลแถว 4 ยังอยู่ครบ)
      if (inserted) { try { sh.deleteRow(top + 1); } catch (e2) { /* ignore */ } }
      throw err;
    }
    // 2) แถว 4 = แถวใหม่: ล้างค่า (คงสูตร/รูปแบบไว้)
    valRuns.forEach(function (r) {
      sh.getRange(top, r[0] + 1, 1, r[1]).setValues([topValues.slice(r[0], r[0] + r[1]).map(function () { return ''; })]);
    });
    if (topNotes.some(function (n) { return n; })) sh.getRange(top, 1, 1, width).setNotes([topNotes.map(function () { return ''; })]);
    // 3) ค่าที่กรอก (เฉพาะคอลัมน์ที่ไม่ใช่สูตร) - ชนิดข้อมูลยึดตามแถวที่ถูกดันลง
    var by = userEmail_(), at = now_(), audit = [];
    var fcols = [];
    for (var c = 0; c < cfg.LAST_COL; c++) {
      if (topF[c] || arrCol[c]) { fcols.push(c); continue; }
      if (clean[c] === undefined) continue;
      var conv = convertInput_(topValues[c], clean[c]);
      var cell = sh.getRange(row, c + 1);
      cell.setValue(conv.value);
      if (conv.format) cell.setNumberFormat(conv.format);
      audit.push([at, by, sh.getName(), row, columnLetter_(c + 1), str_(headers[c]), '(เพิ่มแถวใหม่)', clean[c]]);
    }
    var rng = sh.getRange(row, 1, 1, cfg.LAST_COL);

    if (audit.length) {
      var ash = logSheet_(CONFIG.AUDIT_SHEET, CONFIG.AUDIT_HEADERS);
      var start = ash.getLastRow() + 1;
      ensureRows_(ash, start + audit.length - 1);
      ash.getRange(start, 1, audit.length, audit[0].length).setValues(audit);
    }
    SpreadsheetApp.flush();

    var fresh = rng.getDisplayValues()[0].map(str_);
    // ส่งข้อมูลทั้งชีตกลับไปด้วย เลขแถวในหน้าเว็บจะตรงกับชีตเสมอ
    return { row: row, key: rowKey_(kind, fresh), cells: fresh, formulaCols: fcols, master: readMaster_(kind) };
  } finally {
    lock.releaseLock();
  }
}

/** แปลงค่าที่กรอกให้ตรงชนิดเดิมของเซลล์ (วันที่ / ตัวเลข / ข้อความ) */
function convertInput_(orig, input) {
  if (input === '') return { value: '' };
  var m = input.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  var isNum = /^-?\d+(\.\d+)?$/.test(input);

  if (orig instanceof Date) {
    if (m) return { value: new Date(+m[3], +m[2] - 1, +m[1]) };
    return { value: input };
  }
  if (typeof orig === 'number') {
    if (isNum) return { value: Number(input) };
    return { value: input };
  }
  if (orig === '' || orig == null) {
    if (m) return { value: new Date(+m[3], +m[2] - 1, +m[1]), format: 'dd/mm/yyyy' };
    if (isNum && !/^0\d/.test(input)) return { value: Number(input) };
    return { value: isNum || m ? "'" + input : input };
  }
  // เดิมเป็นข้อความ -> คงเป็นข้อความ
  return { value: (isNum || m) ? "'" + input : input };
}

function columnLetter_(n) {
  var s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
