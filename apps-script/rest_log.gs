// ==================================================
// บันทึกเวลาจอด / เวลาขับจริงจาก GPS เฉพาะรถกลุ่ม Fleet SR
// (อ่านชีตพิกัดและชีตข้อมูลรถอย่างเดียว ไม่แก้อะไรใน 2 ชีตนั้น)
//
// ทุก 5 นาที เขียนลงชีต "บันทึกเวลาจอด/ขับ Fleet SR" 2 แท็บ
// - บันทึกจอดรถ   : ตอนนี้แต่ละคันจอดหรือวิ่ง ขับมาแล้วเท่าไร (คันละ 1 แถว)
// - ประวัติการจอด  : ทุกครั้งที่จอดตั้งแต่ 25 นาที จอดที่ไหน กี่โมงถึงกี่โมง
//
// รายชื่อรถอ่านจากคอลัมน์ "กลุ่มรถ" ในชีตข้อมูลรถทุกรอบ เพิ่ม/เอารถออกที่นั่นได้เลย
//
// เริ่มจด: รัน installRestLog() ครั้งเดียว    หยุดจด: รัน removeRestLog()
// ==================================================

const REST = Object.freeze({
  SOURCE_ID: "1Xk7HvKTop7qr7Gnr-7sYYjoZiqfh3dnz351E2C895P0",
  SOURCE_TAB: "DATA",
  FLEET_ID: "15Jm8Z8MJXNbYW6hSZxIS9UXE6lwywNXbXgaJbucDks0",
  FLEET_TAB: "ข้อมูลรถ",
  TARGET_ID: "12VSlwQBKmr4aBRtOxqbJWActgZH0zzgOpYe9FpHv7to",
  TARGET_TAB: "บันทึกจอดรถ",
  LOG_TAB: "ประวัติการจอด",
  APP_ACCOUNT: "people-car@people-car-516104.iam.gserviceaccount.com",   // บัญชีที่แอปใช้อ่านชีต
  HEAD: ["เบอร์รถ", "ตอนนี้", "ตั้งแต่", "สถานที่", "ขับในรอบนี้", "ขับต่อเนื่อง", "พักยาวล่าสุด เริ่ม", "พักยาวล่าสุด ถึง", "พักยาวที่", "GPS ล่าสุด", "ข้อมูลระบบ (ห้ามแก้)"],
  LOG_HEAD: ["เบอร์รถ", "จอดตั้งแต่", "ถึง", "นาน (ชม.:นาที)", "สถานที่", "แบบ"],
  LOG_MAX: 60000,   // เก็บประวัติไม่เกินนี้ เกินแล้วลบ 10,000 แถวเก่าสุด
  SAME_KM: 0.3,     // ขยับไม่เกิน 300 ม. = ยังจอดอยู่ที่เดิม
  STOP_MIN: 10,     // นิ่งครบ 10 นาที = จอด (น้อยกว่านี้นับเป็นเวลาขับ เช่น ติดไฟแดง)
  SHORT_MIN: 25,    // พักย่อย 30 นาที (เผื่อรอบบันทึก 5 นาที)
  LONG_MIN: 590,    // พักยาว 10 ชม. (เผื่อรอบบันทึก)
  JOIN_MIN: 15,     // ขยับรถในลานไม่เกิน 15 นาที และไม่เกิน 1 กม. = จอดต่อเนื่อง
  JOIN_KM: 1,
  GAP_MIN: 15,      // GPS หายนานกว่านี้ คิดเวลาขับจากระยะทางแทน
  LOST_MIN: 60,     // GPS ไม่มีค่าใหม่นานกว่านี้ = แสดงว่า GPS ไม่ส่ง
  SPEED: 40
});


function installRestLog() {
  removeRestLog();
  recordRest();

  // ให้แอปอ่านชีตนี้ได้ (ดูอย่างเดียว)
  SpreadsheetApp.openById(REST.TARGET_ID).addViewer(REST.APP_ACCOUNT);

  ScriptApp.newTrigger("recordRest").timeBased().everyMinutes(5).create();
  console.log("เริ่มจดแล้ว ทุก 5 นาที");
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
    const fleet = readFleet_(SpreadsheetApp.openById(REST.FLEET_ID).getSheetByName(REST.FLEET_TAB).getRange("A1:Z1000").getDisplayValues());
    const source = SpreadsheetApp.openById(REST.SOURCE_ID).getSheetByName(REST.SOURCE_TAB);
    const cars = readCars_(source.getDataRange().getValues(), Date.now(), fleet);
    if (!cars.length) return;               // ชีตพิกัดว่างชั่วคราว: เก็บของเดิมไว้

    const book = SpreadsheetApp.openById(REST.TARGET_ID);
    const sheet = tab_(book, REST.TARGET_TAB, REST.HEAD);
    const log = tab_(book, REST.LOG_TAB, REST.LOG_HEAD);
    const last = sheet.getLastRow();
    const old = last > 1 ? sheet.getRange(2, 1, last - 1, REST.HEAD.length).getDisplayValues() : [];
    const fmt = function(ms) { return Utilities.formatDate(new Date(ms), "Asia/Bangkok", "dd/MM/yyyy HH:mm"); };
    const next = nextRows_(old, cars, fleet, fmt);

    if (next.log.length) {
      log.getRange(log.getLastRow() + 1, 1, next.log.length, REST.LOG_HEAD.length).setNumberFormat("@").setValues(next.log);
      if (log.getLastRow() > REST.LOG_MAX) log.deleteRows(2, 10000);
    }

    // เติมแถวว่างทับแถวที่เกินมา (รถออกจากกลุ่ม)
    const rows = next.rows.slice();
    while (rows.length < old.length) rows.push(REST.HEAD.map(function() { return ""; }));
    sheet.getRange(2, 1, rows.length, REST.HEAD.length).setNumberFormat("@").setValues(rows);
  } finally {
    lock.releaseLock();
  }
}


function tab_(book, name, head) {
  const old = book.getSheetByName(name);
  if (old) return old;

  const sheet = book.insertSheet(name);
  sheet.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold").setBackground("#d9ead3");
  sheet.setFrozenRows(1);
  if (head === REST.HEAD) sheet.hideColumns(head.length);
  return sheet;
}


// ชีตข้อมูลรถ -> {เบอร์รถไม่มี 0 นำหน้า: เบอร์รถ} เฉพาะกลุ่ม Fleet SR (ในชีตสะกด Fleer SR ก็นับ)
function readFleet_(values) {
  const clean = function(x) { return String(x).replace(/\s/g, ""); };
  const h = values.findIndex(function(r) { const c = r.map(clean); return c.includes("เบอร์รถ") && c.includes("กลุ่มรถ"); });
  if (h < 0) throw new Error("ชีตข้อมูลรถไม่มีหัวคอลัมน์ เบอร์รถ / กลุ่มรถ");

  const head = values[h].map(clean);
  const fleet = {};
  values.slice(h + 1).forEach(function(r) {
    const v = clean(r[head.indexOf("เบอร์รถ")]);
    if (v && /^FLEE[RT]SR$/.test(clean(r[head.indexOf("กลุ่มรถ")]).toUpperCase())) fleet[key_(v)] = v;
  });

  if (!Object.keys(fleet).length) throw new Error("ไม่พบรถกลุ่ม Fleet SR ในชีตข้อมูลรถ");
  return fleet;
}


function key_(v) {
  return String(v).trim().replace(/^0+(?=.)/, "");
}


// แถวในชีตพิกัด -> [{v, t, lat, lng, loc}] เฉพาะรถใน fleet หาคอลัมน์จากชื่อหัว ข้ามคันที่ไม่มีพิกัดหรือเวลา
function readCars_(values, nowMs, fleet) {
  const head = values[0].map(function(x) { return String(x).replace(/\s/g, ""); });
  const at = {};
  ["เบอร์รถ", "GPSDateTime", "Latitude", "Longitude", "LocalLocation"].forEach(function(name) {
    at[name] = head.indexOf(name);
    if (at[name] < 0) throw new Error("ชีตพิกัดไม่มีหัวคอลัมน์ " + name);
  });

  const seen = {};
  return values.slice(1).map(function(r) {
    return {
      v: key_(r[at["เบอร์รถ"]]),
      t: toMs_(r[at["GPSDateTime"]]),
      lat: Number(r[at["Latitude"]]),
      lng: Number(r[at["Longitude"]]),
      loc: String(r[at["LocalLocation"]] || "").trim().slice(0, 80)
    };
  }).filter(function(c) {
    const ok = fleet[c.v] && c.t && c.t <= nowMs + 5 * 60000 && c.lat && c.lng && !seen[c.v];
    if (ok) seen[c.v] = true;
    return ok;
  });
}


function toMs_(x) {
  if (Object.prototype.toString.call(x) === "[object Date]") return x.getTime() || 0;
  const m = String(x).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4}),?\s+(\d{1,2}):(\d\d)(?::(\d\d))?/);
  return m ? Date.UTC(+m[3], m[2] - 1, +m[1], m[4] - 7, +m[5], +(m[6] || 0)) : 0;
}


// แถวเดิม + พิกัดใหม่ -> {rows: แถวใหม่เรียงตามเบอร์รถ, log: การจอดที่จบแล้ว}
function nextRows_(old, cars, fleet, fmt) {
  const state = {};
  const log = [];

  old.forEach(function(r) {
    let s = null;
    try { s = JSON.parse(r[REST.HEAD.length - 1]); } catch (e) { s = null; }
    if (s && s.a) state[key_(r[0])] = s;
  });

  let newest = 0;
  cars.forEach(function(c) {
    newest = Math.max(newest, c.t);
    state[c.v] = step_(state[c.v], c, function(p) {
      const n = min_(p.s, p.e);
      if (n >= REST.SHORT_MIN) log.push([fleet[c.v], fmt(p.s), fmt(p.e), hm_(n), p.loc, n >= REST.LONG_MIN ? "พัก 10 ชม." : "พักย่อย"]);
    });
  });

  const keys = Object.keys(fleet).sort(function(a, b) { return Number(a) - Number(b) || (a < b ? -1 : 1); });
  return {
    log: log,
    rows: keys.map(function(k) {
      return state[k] ? toRow_(fleet[k], state[k], fmt, newest) : REST.HEAD.map(function(_, i) { return i === 0 ? fleet[k] : i === 1 ? "ไม่มีพิกัด" : ""; });
    })
  };
}


/*
 * สถานะของรถ 1 คัน
 * a  = จุดที่อยู่ตอนนี้ {s: เริ่ม, e: เห็นล่าสุด, lat, lng, loc}
 * p  = ที่จอดก่อนหน้า ยังไม่ลงประวัติ (ไว้ต่อกันเมื่อแค่ขยับรถในลาน)   m = เวลาที่เริ่มวิ่ง
 * u  = นาทีที่ขับตั้งแต่พักยาวครั้งล่าสุด   c = นาทีที่ขับตั้งแต่พักย่อยครั้งล่าสุด
 * L  = พักยาวล่าสุด {s, e, loc}  ยังไม่มี = เพิ่งเริ่มบันทึก ยังไม่รู้ว่าก่อนหน้านี้ขับมาเท่าไร
 * done(p) = เรียกเมื่อการจอด p จบแน่แล้ว
 */
function step_(s, c, done) {
  if (!s) return { a: { s: c.t, e: c.t, lat: c.lat, lng: c.lng, loc: c.loc }, p: null, m: 0, u: 0, c: 0, L: null };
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
      } else {
        done(p);
      }
      s.p = null;
    }
    return s;
  }

  const stay = min_(a.s, a.e);
  const gap = min_(a.e, c.t);
  const move = gap <= REST.GAP_MIN ? gap : Math.min(gap, km * 1.3 / REST.SPEED * 60);
  let drive = move;

  if (s.p && min_(s.p.e, c.t) > REST.JOIN_MIN) { done(s.p); s.p = null; }

  if (stay >= REST.STOP_MIN) {
    if (stay >= REST.SHORT_MIN) s.c = 0;
    if (stay >= REST.LONG_MIN) { s.u = 0; s.L = { s: a.s, e: a.e, loc: a.loc }; }
    s.p = { s: a.s, e: a.e, lat: a.lat, lng: a.lng, loc: a.loc };
    s.m = a.e;
  } else {
    drive += stay;
  }

  s.u += drive;
  s.c += drive;
  if (gap - move >= REST.LONG_MIN) { s.L = null; s.u = drive; s.c = drive; }   // GPS หายนาน อาจพักยาวไปแล้ว = ไม่รู้
  s.a = { s: c.t, e: c.t, lat: c.lat, lng: c.lng, loc: c.loc };
  return s;
}


function toRow_(v, s, fmt, newest) {
  const a = s.a;
  const stay = min_(a.s, a.e);
  const stopped = stay >= REST.STOP_MIN;
  const long = stay >= REST.LONG_MIN ? { s: a.s, e: 0, loc: a.loc } : s.L;
  // ยังไม่ครบ 10 นาทีหลังออกจากที่จอด = ยังวิ่งอยู่ นับเวลาที่นิ่งรวมไปก่อน
  const extra = stopped ? 0 : stay;
  const used = stay >= REST.LONG_MIN ? 0 : s.u + extra;
  const cont = stay >= REST.SHORT_MIN ? 0 : s.c + extra;

  const now = stopped ? "จอด" : s.m || s.u ? "วิ่ง" : "เพิ่งเริ่มจด";

  return [v, newest - a.e > REST.LOST_MIN * 60000 ? "GPS ไม่ส่ง" : now, fmt(stopped || !s.m ? a.s : s.m), a.loc, hm_(used), hm_(cont),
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
