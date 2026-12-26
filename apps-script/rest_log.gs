// ==================================================
// บันทึกเวลาจอด / เวลาขับจริงจาก GPS (แยกจากสคริปต์ชีตพิกัดเดิม ไม่แก้อะไรในชีตพิกัด)
//
// ทุก 5 นาที: อ่านชีต "สถานะรถ real-time" แท็บ DATA แล้วเขียนแท็บ "บันทึกจอดรถ" ในชีตของแอป คันละ 1 แถว
//
// ติดตั้ง: รัน installRestLog() ครั้งเดียว    หยุดใช้: รัน removeRestLog()
// ==================================================

const REST = Object.freeze({
  SOURCE_ID: "1Xk7HvKTop7qr7Gnr-7sYYjoZiqfh3dnz351E2C895P0",
  SOURCE_TAB: "DATA",
  TARGET_ID: "15Jm8Z8MJXNbYW6hSZxIS9UXE6lwywNXbXgaJbucDks0",
  TARGET_TAB: "บันทึกจอดรถ",
  HEAD: ["เบอร์รถ", "ตอนนี้", "ตั้งแต่", "สถานที่", "ขับในรอบนี้", "ขับต่อเนื่อง", "พักยาวล่าสุด เริ่ม", "พักยาวล่าสุด ถึง", "พักยาวที่", "GPS ล่าสุด", "ข้อมูลระบบ (ห้ามแก้)"],
  SAME_KM: 0.3,     // ขยับไม่เกิน 300 ม. = ยังจอดอยู่ที่เดิม
  STOP_MIN: 10,     // นิ่งครบ 10 นาที = จอด (น้อยกว่านี้นับเป็นเวลาขับ เช่น ติดไฟแดง)
  SHORT_MIN: 25,    // พักย่อย 30 นาที (เผื่อรอบบันทึก 5 นาที)
  LONG_MIN: 590,    // พักยาว 10 ชม. (เผื่อรอบบันทึก)
  JOIN_MIN: 15,     // ขยับรถในลานไม่เกิน 15 นาที และไม่เกิน 1 กม. = จอดต่อเนื่อง
  JOIN_KM: 1,
  GAP_MIN: 15,      // GPS หายนานกว่านี้ คิดเวลาขับจากระยะทางแทน
  SPEED: 40
});


function installRestLog() {
  removeRestLog();
  recordRest();
  ScriptApp.newTrigger("recordRest").timeBased().everyMinutes(5).create();
}


function removeRestLog() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === "recordRest") ScriptApp.deleteTrigger(t);
  });
}


function recordRest() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;

  try {
    const source = SpreadsheetApp.openById(REST.SOURCE_ID).getSheetByName(REST.SOURCE_TAB);
    const cars = readCars_(source.getDataRange().getValues(), Date.now());
    if (!cars.length) return;               // ชีตพิกัดว่างชั่วคราว: เก็บของเดิมไว้

    const book = SpreadsheetApp.openById(REST.TARGET_ID);
    const sheet = book.getSheetByName(REST.TARGET_TAB) || book.insertSheet(REST.TARGET_TAB, book.getSheets().length);
    const old = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, REST.HEAD.length).getDisplayValues() : [];
    const rows = [REST.HEAD].concat(nextRows_(old, cars, function(ms) {
      return Utilities.formatDate(new Date(ms), "Asia/Bangkok", "dd/MM/yyyy HH:mm");
    }));

    sheet.getRange(1, 1, rows.length, REST.HEAD.length).setNumberFormat("@").setValues(rows);
    sheet.setFrozenRows(1);
  } finally {
    lock.releaseLock();
  }
}


// แถวในชีตพิกัด -> [{v, t, lat, lng, loc}] หาคอลัมน์จากชื่อหัว ข้ามคันที่ไม่มีพิกัดหรือเวลา
function readCars_(values, nowMs) {
  const head = values[0].map(function(x) { return String(x).replace(/\s/g, ""); });
  const at = {};
  ["เบอร์รถ", "GPSDateTime", "Latitude", "Longitude", "LocalLocation"].forEach(function(name) {
    at[name] = head.indexOf(name);
    if (at[name] < 0) throw new Error("ชีตพิกัดไม่มีหัวคอลัมน์ " + name);
  });

  const seen = {};
  return values.slice(1).map(function(r) {
    return {
      v: String(r[at["เบอร์รถ"]]).trim(),
      t: toMs_(r[at["GPSDateTime"]]),
      lat: Number(r[at["Latitude"]]),
      lng: Number(r[at["Longitude"]]),
      loc: String(r[at["LocalLocation"]] || "").trim().slice(0, 80)
    };
  }).filter(function(c) {
    const ok = c.v && c.t && c.t <= nowMs + 5 * 60000 && c.lat && c.lng && !seen[c.v];
    if (ok) seen[c.v] = true;
    return ok;
  });
}


function toMs_(x) {
  if (Object.prototype.toString.call(x) === "[object Date]") return x.getTime() || 0;
  const m = String(x).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4}),?\s+(\d{1,2}):(\d\d)(?::(\d\d))?/);
  return m ? Date.UTC(+m[3], m[2] - 1, +m[1], m[4] - 7, +m[5], +(m[6] || 0)) : 0;
}


// แถวเดิม + พิกัดใหม่ -> แถวใหม่ (คันที่หายไปจากชีตพิกัดเก็บไว้ 7 วัน)
function nextRows_(old, cars, fmt) {
  const state = {};
  const order = [];
  let newest = 0;

  old.forEach(function(r) {
    let s = null;
    try { s = JSON.parse(r[REST.HEAD.length - 1]); } catch (e) { s = null; }
    if (r[0] && s && s.a) { state[r[0]] = s; order.push(r[0]); }
  });

  cars.forEach(function(c) {
    newest = Math.max(newest, c.t);
    if (!state[c.v]) order.push(c.v);
    state[c.v] = step_(state[c.v], c);
  });

  return order.filter(function(v) { return newest - state[v].a.e < 7 * 86400000; })
    .map(function(v) { return toRow_(v, state[v], fmt); });
}


/*
 * สถานะของรถ 1 คัน
 * a  = จุดที่อยู่ตอนนี้ {s: เริ่ม, e: เห็นล่าสุด, lat, lng, loc}
 * p  = ที่จอดก่อนหน้า (ไว้ต่อกันเมื่อแค่ขยับรถในลาน)
 * u  = นาทีที่ขับตั้งแต่พักยาวครั้งล่าสุด   c = นาทีที่ขับตั้งแต่พักย่อยครั้งล่าสุด
 * L  = พักยาวล่าสุด {s, e, loc}  ยังไม่มี = เพิ่งเริ่มบันทึก ยังไม่รู้ว่าก่อนหน้านี้ขับมาเท่าไร
 */
function step_(s, c) {
  if (!s) return { a: { s: c.t, e: c.t, lat: c.lat, lng: c.lng, loc: c.loc }, p: null, u: 0, c: 0, L: null };
  const a = s.a;
  if (c.t <= a.e) return s;                 // GPS ยังไม่ส่งค่าใหม่

  const km = km_(a, c);

  if (km <= REST.SAME_KM) {
    a.e = c.t;
    a.loc = c.loc || a.loc;
    const p = s.p;
    if (p && min_(a.s, a.e) >= REST.STOP_MIN) {
      if (min_(p.e, a.s) <= REST.JOIN_MIN && km_(p, a) <= REST.JOIN_KM) {
        const moved = min_(p.e, a.s);
        s.u = Math.max(0, s.u - moved);
        s.c = Math.max(0, s.c - moved);
        a.s = p.s;
      }
      s.p = null;
    }
    return s;
  }

  const stay = min_(a.s, a.e);
  const gap = min_(a.e, c.t);
  const move = gap <= REST.GAP_MIN ? gap : Math.min(gap, km * 1.3 / REST.SPEED * 60);
  let drive = move;

  if (stay >= REST.STOP_MIN) {
    if (stay >= REST.SHORT_MIN) s.c = 0;
    if (stay >= REST.LONG_MIN) { s.u = 0; s.L = { s: a.s, e: a.e, loc: a.loc }; }
    s.p = { s: a.s, e: a.e, lat: a.lat, lng: a.lng };
  } else {
    drive += stay;
  }

  s.u += drive;
  s.c += drive;
  if (gap - move >= REST.LONG_MIN) { s.L = null; s.u = drive; s.c = drive; s.p = null; }   // GPS หายนาน อาจพักยาวไปแล้ว = ไม่รู้
  s.a = { s: c.t, e: c.t, lat: c.lat, lng: c.lng, loc: c.loc };
  return s;
}


function toRow_(v, s, fmt) {
  const a = s.a;
  const stay = min_(a.s, a.e);
  const stopped = stay >= REST.STOP_MIN;
  const long = stay >= REST.LONG_MIN ? { s: a.s, e: 0, loc: a.loc } : s.L;
  // ยังไม่ครบ 10 นาทีหลังออกจากที่จอด = ยังวิ่งอยู่ นับเวลาที่นิ่งรวมไปก่อน
  const extra = stopped ? 0 : stay;
  const used = stay >= REST.LONG_MIN ? 0 : s.u + extra;
  const cont = stay >= REST.SHORT_MIN ? 0 : s.c + extra;

  return [v, stopped ? "จอด" : "วิ่ง", fmt(stopped || !s.p ? a.s : s.p.e), a.loc, hm_(used), hm_(cont),
    long ? fmt(long.s) : "", long ? (long.e ? fmt(long.e) : "ยังจอดอยู่") : "", long ? long.loc : "", fmt(a.e), JSON.stringify(s)];
}


function min_(from, to) {
  return Math.max(0, (to - from) / 60000);
}


function hm_(minutes) {
  const m = Math.round(minutes);
  return Math.floor(m / 60) + ":" + String(m % 60).padStart(2, "0");
}


function km_(a, b) {
  const r = Math.PI / 180;
  const x = Math.sin((b.lat - a.lat) * r / 2);
  const y = Math.sin((b.lng - a.lng) * r / 2);
  return 12742 * Math.asin(Math.sqrt(x * x + Math.cos(a.lat * r) * Math.cos(b.lat * r) * y * y));
}
