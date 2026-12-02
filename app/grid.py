"""ดึงประวัติสถานะรถจาก "ตารางรายวัน" ในชีตข้อมูลรถ เข้าระบบ

ในชีตข้อมูลรถ ด้านขวาของข้อมูลรถมีตาราง "สถานะรถซ่อม ประจำเดือน <เดือน> <ปี>" (พิมพ์มือ)
  แถว 1 = ชื่อเดือน (อยู่ที่คอลัมน์แรกของเดือน), แถว 2 = "01 - ก.ย." (วันละ 2 คอลัมน์), แถว 3 = หัว / หาง
  แถว 4 เป็นต้นไป = รถแต่ละคัน (เบอร์รถอยู่คอลัมน์ B)
ข้อความในตารางมีหลายแบบ จึงแปลงเป็นสถานะในเว็บ และเก็บข้อความเดิมไว้ในหมายเหตุ
"""
import re
from datetime import date

from . import config, db
from .service import AppError, enqueue, is_vehicle_row, now_, str_, validate_date
from .sheets import Sheets, col_letter

TH_MONTH = {"มกราคม": 1, "กุมภาพันธ์": 2, "มีนาคม": 3, "เมษายน": 4, "พฤษภาคม": 5, "มิถุนายน": 6,
            "กรกฎาคม": 7, "สิงหาคม": 8, "กันยายน": 9, "ตุลาคม": 10, "พฤศจิกายน": 11, "ธันวาคม": 12}
TITLE_RE = re.compile(r"ประจำเดือน\s*(\S+)\s+(\d{4})")
DAY_RE = re.compile(r"^\s*(\d{1,2})\s*-")
IMPORT_BY = "นำเข้าจากตารางรายวัน"


def map_status(text):
    """ข้อความในตาราง -> (สถานะในเว็บ, หมายเหตุ)  ช่องว่าง -> None"""
    t = re.sub(r"\s+", " ", str_(text)).strip()
    if not t or t == "-":
        return None
    low = t.lower().replace(" ", "")
    v = config.vst(t)
    if v in config.VEHICLE_STATUSES:
        return v, ""
    if t.startswith("กำลังปฏิบัติงาน"):
        s = "ปฏิบัติงาน"
    elif "ช่วยคลัง" in t:
        s = "ช่วยคลัง"
    elif "ยืม" in t or "สังกัดอื่น" in t:
        s = "คลังยืม"
    elif low.startswith("cm"):
        s = "CM"
    elif low.startswith("pm") or "วัดน้ำ" in t:   # วัดน้ำ นับเป็น PM (ตามที่ผู้ใช้กำหนด)
        s = "PM"
    elif "breakdown" in low:
        s = "BreakDown"
    elif "อุบัติเหตุ" in t:
        s = "ซ่อมอุบัติเหตุ"
    elif "gps" in low and "ซ่อม" in t:
        s = "ซ่อม+เช็ค GPS"
    elif "เช็ค" in t or "ตรวจ" in t:
        s = "เช็คสภาพรถ"
    else:   # จอด..., สำรอง, รองาน, ติดราวกันตก, ถูกระงับ..., รอเข้าซ่อม
        s = "จอด"
    return s, ("" if t == "กำลังปฏิบัติงาน" else t)


def grid_dates(hdr):
    """แถว 1-3 ของชีต -> {วันที่ 'YYYY-MM-DD': index คอลัมน์หัว (นับจาก 0)}  หาง = คอลัมน์ถัดไป"""
    r1, r2 = (hdr + [[], []])[:2]
    out, cur = {}, None
    for c in range(max(len(r1), len(r2))):
        m = TITLE_RE.search(str_(r1[c]) if c < len(r1) else "")
        if m and m.group(1) in TH_MONTH:
            y = int(m.group(2))
            cur = (y - 543 if y > 2400 else y, TH_MONTH[m.group(1)])
        d = DAY_RE.match(str_(r2[c]) if c < len(r2) else "")
        if cur and d:
            try:
                out[date(cur[0], cur[1], int(d.group(1))).isoformat()] = c
            except ValueError:
                pass
    return out


def _grid_frame(sh, title):
    """แถวแรกของรถ + วันที่ของตารางรายวัน โดยหาหัวตารางเอง (มีคนลบ/แทรกแถวด้านบนก็ยังเจอ)"""
    from .sync import locate_header
    hrow = locate_header(sh, "vehicles", title, config.MASTER["vehicles"]["LAST_COL"])
    top = sh.get(title, f"1:{max(hrow, 3)}")
    cols = {}
    for i in range(len(top)):   # แถวชื่อเดือน + แถววันที่ อยู่ติดกันเหนือข้อมูล
        c = grid_dates(top[i:i + 2])
        if len(c) > len(cols):
            cols = c
    return hrow + 1, cols


def _cell(line, c):
    return line[c] if 0 <= c < len(line) else ""


def import_grid(user, frm, to, apply=False, sh=None):
    """ดูตัวอย่าง (apply=False) หรือนำเข้าจริง  วันที่ที่มีบันทึกในระบบอยู่แล้วจะไม่ถูกทับ"""
    validate_date(frm)
    validate_date(to)
    if frm > to:
        raise AppError("วันที่เริ่มต้องไม่เกินวันที่สิ้นสุด")
    if not config.sheets_enabled() and sh is None:
        raise AppError("ยังไม่ได้ตั้งค่าการเชื่อมต่อ Google Sheet")
    sh = sh or Sheets()
    p = sh.sheet_by_gid(config.MASTER["vehicles"]["GID"])
    title = p["title"]
    start, cols = _grid_frame(sh, title)
    want = sorted(d for d in cols if frm <= d <= to)
    if not want:
        raise AppError(f"ไม่พบวันที่ {frm} ถึง {to} ในตารางรายวันของชีต {title}")
    c1, c2 = min(cols[d] for d in want), max(cols[d] for d in want) + 1
    last = p["gridProperties"].get("rowCount", 1000)
    vno_col = sh.get(title, f"B{start}:B{last}")
    vals = sh.get(title, f"{col_letter(c1 + 1)}{start}:{col_letter(c2 + 1)}{last}")

    meta = db.one("select col from master_meta where kind='vehicles'")
    vc = (meta or {}).get("col") or config.MASTER["vehicles"]["COL"]
    hi, ti = vc["HEAD"] - 1, vc["TAIL"] - 1
    vehicles = {r["key"]: r["cells"] for r in db.query("select key, cells from master_rows where kind='vehicles'")}
    existing = {(r["date"], r["key"]) for r in
                db.query("select date, key from vehicle_log where date between %s and %s", (frm, to))}

    at = now_()
    by = f"{user} ({IMPORT_BY})" if user else IMPORT_BY
    recs, texts, seen = [], {}, set()
    skipped = matched = 0
    for i, row in enumerate(vno_col):
        key = str_(row[0]) if row else ""
        if key not in vehicles or key in seen:
            continue
        seen.add(key)
        cells = vehicles[key]
        if not is_vehicle_row({"COL": vc}, cells):
            continue   # แถวสรุปใต้ตารางรถ (เช่น CM, สำรอง) ที่เคยติดมาในรายชื่อรถ
        matched += 1
        head = str_(cells[hi]) if hi < len(cells) else ""
        tail = str_(cells[ti]) if ti < len(cells) else ""
        has_tail = bool(tail.strip("-").strip())
        line = vals[i] if i < len(vals) else []
        for d in want:
            c = cols[d] - c1
            raw_h, raw_t = str_(_cell(line, c)).strip(), (str_(_cell(line, c + 1)).strip() if has_tail else "")
            h, t = map_status(raw_h), map_status(raw_t)
            if not h and not t:
                continue
            if (d, key) in existing:
                skipped += 1
                continue
            for raw, m in ((raw_h, h), (raw_t, t)):
                if m:
                    e = texts.setdefault(raw, [m[0], 0])
                    e[1] += 1
            recs.append((d, key, head, h[0] if h else "", h[1] if h else "",
                         tail if has_tail else "", t[0] if t else "", t[1] if t else "", by, at))

    if apply and recs:
        with db.transaction():
            with db.conn().cursor() as cur:
                cur.executemany("""insert into vehicle_log (date, key, head, status, note, tail, tstatus, tnote, by, at)
                                   values (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) on conflict (date, key) do nothing""", recs)
            months = {}
            for r in recs:
                months.setdefault(r[0][:7], []).append([r[0], r[1]])
            for m in sorted(months):          # ส่งไปชีตบันทึกสถานะรถทีละเดือน
                enqueue("log", {"kind": "veh", "keys": months[m]})
    return {
        "sheet": title, "from": want[0], "to": want[-1], "days": len(want), "vehicles": matched,
        "new": len(recs), "skipped": skipped, "applied": bool(apply and recs),
        "map": sorted(([k, v[0], v[1]] for k, v in texts.items()), key=lambda x: (-x[2], x[0])),
    }


# ---------------------------------------------------------------- เว็บ -> ตารางรายวันในชีต
# ข้อความที่ใช้เขียนลงตาราง เมื่อหาคำที่ตรงกว่านี้ไม่ได้ (ต้องเป็นตัวเลือกในดรอปดาวน์ของตาราง ถ้ามีดรอปดาวน์)
GRID_DEFAULT = {"ปฏิบัติงาน": "กำลังปฏิบัติงาน", "ช่วยคลัง": "ช่วยคลัง", "คลังยืม": "สังกัดอื่นใช้งาน",
                "CM": "CM", "PM": "PM ชุดเล็ก", "ซ่อมอุบัติเหตุ": "ซ่อมอุบัติเหตุ", "BreakDown": "BreakDown",
                "ซ่อม+เช็ค GPS": "ซ่อม GPS", "เช็คสภาพรถ": "เช็คสภาพรถ", "จอด": "สำรอง"}
GRID_LOOKBACK_DAYS = 7


def _same(text, status):
    m = map_status(text)
    return bool(m) and m[0] == status


def grid_text(status, note, existing, prev, opts):
    """ข้อความที่จะเขียนลงช่องของตาราง  None = ไม่ต้องเขียน
    ลำดับ: หมายเหตุที่เป็นคำในดรอปดาวน์ (เช่น CM ค้าง) > ของเดิมในช่องที่ตรงกันอยู่แล้ว (ไม่ต้องเขียน)
           > คำของวันก่อนหน้าที่เป็นสถานะเดียวกัน (เช่น รถช่วยคลังSU) > คำมาตรฐาน"""
    def ok(t):
        return bool(t) and (opts is None or t in opts) and _same(t, status)
    if ok(note):
        return None if note == existing else note
    if existing and _same(existing, status):
        return None
    if ok(prev):
        return prev
    d = GRID_DEFAULT.get(status)
    return d if d and (opts is None or d in opts) else None


def apply_grid(sh, keys):
    """เขียนสถานะรถจากเว็บลงตาราง "สถานะรถซ่อม ประจำเดือน ..." ในชีตข้อมูลรถ
    - เขียนเฉพาะรถที่มีหัวหน้างาน (รถอื่นในตารางเว้นว่างไว้ ไม่ให้ยอด Fleet ในชีตเพี้ยน)
    - วันที่ยังไม่มีคอลัมน์ในตาราง (เช่น เดือนใหม่ที่ยังไม่ได้สร้างตาราง) ข้ามไป
    - ไม่ลบข้อความในชีต ถ้าในเว็บไม่มีบันทึก"""
    from datetime import timedelta
    res = {"written": 0, "same": 0, "nocol": [], "noopt": 0}
    pairs = sorted({(str_(d), str_(k)) for d, k in keys})
    if not pairs:
        return res
    p = sh.sheet_by_gid(config.MASTER["vehicles"]["GID"])
    title = p["title"]
    start, cols = _grid_frame(sh, title)
    res["nocol"] = sorted({d for d, _ in pairs if d not in cols})
    pairs = [(d, k) for d, k in pairs if d in cols]
    if not pairs:
        return res

    meta = db.one("select col from master_meta where kind='vehicles'")
    vc = (meta or {}).get("col") or config.MASTER["vehicles"]["COL"]
    si, ti = vc["SUPERVISOR"] - 1, vc["TAIL"] - 1
    vehicles = {r["key"]: r["cells"] for r in db.query("select key, cells from master_rows where kind='vehicles'")}

    def back(d, n):
        return (date.fromisoformat(d) - timedelta(days=n)).isoformat()
    dates = sorted({d for d, _ in pairs})
    look = {b for d in dates for n in range(1, GRID_LOOKBACK_DAYS + 1) for b in [back(d, n)] if b in cols}
    c1 = min(cols[d] for d in set(dates) | look)
    c2 = max(cols[d] for d in dates) + 1
    last = p["gridProperties"].get("rowCount", 1000)
    vno_col, vals = sh.batch_get([sh.a1(title, f"B{start}:B{last}"),
                                  sh.a1(title, f"{col_letter(c1 + 1)}{start}:{col_letter(c2 + 1)}{last}")])
    rows = {}
    for i, r in enumerate(vno_col):
        k = str_(r[0]).strip() if r else ""
        if k and k not in rows:
            rows[k] = i
    grid = {}   # (แถว, คอลัมน์) -> ข้อความปัจจุบัน (อัปเดตตามที่เขียน เพื่อให้วันถัดไปใช้ต่อได้)

    def cell(i, c):
        if (i, c) in grid:
            return grid[(i, c)]
        line = vals[i] if i < len(vals) else []
        return str_(_cell(line, c - c1)).strip()

    probe = next((rows[k] for _, k in pairs if k in rows), 0)
    v = sh.cell_validation(title, f"{col_letter(cols[dates[-1]] + 1)}{start + probe}")
    opts = set(v) if v else None
    recs = {(r["date"], r["key"]): r for r in db.query(
        "select date, key, status, note, tstatus, tnote from vehicle_log where date = any(%s) and key = any(%s)",
        (dates, sorted({k for _, k in pairs})))}
    data = []
    for d, k in sorted(pairs):
        r, cells, i = recs.get((d, k)), vehicles.get(k), rows.get(k)
        if not r or cells is None or i is None:
            continue
        if not str_(cells[si] if si < len(cells) else "").strip("- "):
            continue   # รถที่ไม่มีหัวหน้างาน
        has_tail = bool(str_(cells[ti] if ti < len(cells) else "").strip("- "))
        for off, st, note in ((0, r["status"], r["note"]), (1, r["tstatus"], r["tnote"])):
            st = config.vst(str_(st))
            if not st or (off and not has_tail):
                continue
            c = cols[d] + off
            prev = ""
            for n in range(1, GRID_LOOKBACK_DAYS + 1):
                b = back(d, n)
                if b in cols and cols[b] >= c1:
                    prev = cell(i, cols[b] + off)
                    if prev:
                        break
            existing = cell(i, c)
            t = grid_text(st, str_(note).strip(), existing, prev, opts)
            if t is None:
                if existing and _same(existing, st):
                    res["same"] += 1
                else:
                    res["noopt"] += 1
                continue
            grid[(i, c)] = t
            data.append((sh.a1(title, f"{col_letter(c + 1)}{start + i}"), [[t]]))
    for n in range(0, len(data), 2000):
        sh.update_values(data[n:n + 2000])
    res["written"] = len(data)
    return res


def push_grid(frm, to, sh=None):
    """ผู้ดูแลกดส่งสถานะรถช่วงวันที่ที่เลือกลงตารางรายวัน"""
    validate_date(frm)
    validate_date(to)
    if frm > to:
        raise AppError("วันที่เริ่มต้องไม่เกินวันที่สิ้นสุด")
    if not config.sheets_enabled() and sh is None:
        raise AppError("ยังไม่ได้ตั้งค่าการเชื่อมต่อ Google Sheet")
    keys = [(r["date"], r["key"]) for r in
            db.query("select date, key from vehicle_log where date between %s and %s", (frm, to))]
    return apply_grid(sh or Sheets(), keys)
