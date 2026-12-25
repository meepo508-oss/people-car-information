"""ตรรกะหลักของแอป (แปลงมาจาก Code.js เดิม) - อ่าน/เขียนฐานข้อมูล Supabase

ทุกครั้งที่มีการบันทึก/แก้ไข จะใส่งานไว้ในคิว sync_queue
แล้ว sync.py จะนำไปแก้ใน Google Sheet ให้ (ดู sync.py)
"""
import copy
import json
import re
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo

from psycopg.types.json import Jsonb

from . import config, db

TZ = ZoneInfo(config.TZ)
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


class AppError(Exception):
    """ข้อผิดพลาดที่แสดงให้ผู้ใช้เห็นได้"""


# ===================== Helpers =====================
def now_():
    return datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S")


def today_():
    return datetime.now(TZ).strftime("%Y-%m-%d")


def str_(v):
    return "" if v is None else str(v).strip()


def person_key(code, name):
    code = str_(code)
    return code if code else "ชื่อ:" + str_(name)


def validate_date(d):
    if not DATE_RE.match(str(d or "")):
        raise AppError("รูปแบบวันที่ไม่ถูกต้อง")


def column_letter(n):
    s = ""
    while n > 0:
        m = (n - 1) % 26
        s = chr(65 + m) + s
        n = (n - 1) // 26
    return s


def default_cfg(kind):
    base = config.MASTER.get(kind)
    if not base:
        raise AppError("ไม่รู้จักประเภทข้อมูล: " + str(kind))
    return copy.deepcopy(base)


# ชื่อหัวคอลัมน์ที่ใช้หาตำแหน่งคอลัมน์ (ตัดช่องว่าง/จุด/ขีดก่อนเทียบ) - ทีมลบ/แทรก/ย้ายคอลัมน์ในชีตได้ เว็บหาเองจากชื่อหัวตาราง
HEADER_ALIASES = {
    "people": {"PLATE": ("ทะเบียน", "ทะเบียนรถ"), "VTYPE": ("ประเภทรถ", "ประเภท"), "VNO": ("เบอร์รถ",),
               "SEQ": ("พขร", "ลำดับพขร"), "NAME": ("ชื่อ", "ชื่อสกุล", "ชื่อนามสกุล"),
               "CODE": ("รหัส", "รหัสพนักงาน", "รหัสคน"), "PHONE": ("เบอร์โทร", "โทร", "เบอร์โทรศัพท์", "โทรศัพท์"),
               "SAP": ("รหัสSAP", "SAP"), "IDCARD": ("รหัสบัตรประชาชน", "บัตรประชาชน", "เลขบัตรประชาชน", "บัตร"),
               "START": ("วันเข้างาน", "วันเริ่มงาน", "เริ่มงาน"), "SUP": ("หัวหน้างาน",),
               # Got 2026-12-18: S วันออกงาน / T สถานะพนักงาน (ปฎิบัตงาน, Senior Driver, ช่วยLINDE, ลาออก, ปลดออก ...)
               "LEAVE": ("วันออกงาน", "วันที่ออก", "วันออก", "วันลาออก"), "ESTATUS": ("สถานะพนักงาน", "ประเภทพนักงาน")},
    "vehicles": {"SUPERVISOR": ("หัวหน้างาน",), "VNO": ("เบอร์รถ",), "HEAD": ("หัว", "ทะเบียนหัว"),
                 "TAIL": ("หาง", "ทะเบียนหาง"), "VTYPE": ("ประเภท", "ประเภทรถ"), "GROUP": ("กลุ่มรถ", "กลุ่ม"),
                 "COUNT": ("จำนวนคน",), "COMP": ("ช่อง", "จำนวนช่อง")},
    "assign": {"COUNT": ("จำนวนพขร",), "PLATE": ("ทะเบียนรถ", "ทะเบียน"), "VTYPE": ("ประเภทรถ", "ประเภท"),
               "VNO": ("เบอร์รถ",), "SEQ": ("พขร",), "NAME": ("ชื่อ", "ชื่อสกุล")},
}
# Got 2026-12-18: ชีตข้อมูลคน/ข้อมูลรถไม่ใช้สูตรแล้ว คอลัมน์เหล่านี้เว็บคำนวณให้ (ลอจิกเดียวกับสูตรเดิม) แก้เองไม่ได้
# ข้อมูลคน: ประเภทรถ / เบอร์รถ / พขร. / หัวหน้างาน (จากหน้า พขร.ประจำรถ + ข้อมูลรถ) · ข้อมูลรถ: จำนวนคน (จาก พขร.ประจำรถ)
DERIVED_COLS = {"people": ("VTYPE", "VNO", "SEQ", "SUP"), "vehicles": ("COUNT",)}
# ต้องมีครบ ไม่งั้นไม่ดึงข้อมูลมาทับ (กันชื่อคนเพี้ยน)
REQUIRED_COLS = {"people": ("NAME", "CODE"), "vehicles": ("VNO", "HEAD", "TAIL", "SUPERVISOR"),
                 "assign": ("VNO", "SEQ", "NAME")}
COL_LABEL = {"NAME": "ชื่อ", "CODE": "รหัส", "VNO": "เบอร์รถ", "HEAD": "หัว", "TAIL": "หาง", "SEQ": "พขร.",
             "SUPERVISOR": "หัวหน้างาน"}


def norm_header(h):
    return re.sub(r"[\s.\-]", "", str_(h)).upper()


def cfg_from_headers(kind, headers, title=""):
    """หาตำแหน่งคอลัมน์จากชื่อหัวตารางจริง (คอลัมน์ที่ไม่มีในชีต = ไม่มีใน COL) และช่วงบัตร TOP ... FPT"""
    base = default_cfg(kind)
    h = [norm_header(x) for x in headers]
    col = {}
    for k, names in HEADER_ALIASES[kind].items():
        for i, x in enumerate(h):
            if x and x in names and (i + 1) not in col.values():
                col[k] = i + 1
                break
    miss = [k for k in REQUIRED_COLS[kind] if k not in col]
    if miss:
        raise AppError(f'ไม่พบคอลัมน์ "{COL_LABEL.get(miss[0], miss[0])}" ในหัวตารางชีต "{title or kind}" '
                       "(มีคนลบหรือเปลี่ยนชื่อคอลัมน์) เว็บจึงไม่ดึงข้อมูลมาทับ ข้อมูลเดิมในเว็บยังอยู่ครบ")
    cfg = {"COL": col, "CARD_FROM": base["CARD_FROM"], "CARD_TO": base["CARD_TO"]}
    if kind != "assign":
        if "TOP" in h and "FPT" in h and h.index("FPT") >= h.index("TOP"):
            cfg["CARD_FROM"], cfg["CARD_TO"] = h.index("TOP") + 1, h.index("FPT") + 1
        else:
            cfg["CARD_FROM"], cfg["CARD_TO"] = 1, 0   # ไม่มีคอลัมน์บัตร
    cfg["LAST_COL"] = max(list(col.values()) + [cfg["CARD_TO"]])
    return cfg


def layout_sig(headers):
    """ลายเซ็นหัวตาราง: หน้าเว็บที่เปิดค้างไว้ตั้งแต่ก่อนมีคนย้ายคอลัมน์ จะแก้ข้อมูลไม่ได้จนกว่าจะโหลดใหม่"""
    import hashlib
    return hashlib.md5("|".join(norm_header(x) for x in headers or []).encode()).hexdigest()[:10]


def check_layout_sig(meta, layout):
    if layout and meta and layout != layout_sig(meta["headers"]):
        raise AppError('หัวตารางในชีตเพิ่งถูกเปลี่ยน กรุณากด "โหลดใหม่" แล้วแก้อีกครั้ง')


def col_i(cfg, k):
    """ตำแหน่งคอลัมน์ (เริ่ม 0) หรือ None ถ้าชีตไม่มีคอลัมน์นี้"""
    c = cfg["COL"].get(k)
    return c - 1 if c else None


def data_start(meta):
    """แถวแรกของข้อมูล = ใต้หัวตารางที่หาเจอตอนดึงจากชีตล่าสุด"""
    return ((meta or {}).get("header_row") or config.HEADER_ROW) + 1


def master_cfg(kind):
    meta = db.one("select * from master_meta where kind=%s", (kind,))
    if not meta:
        cfg = default_cfg(kind)
        return cfg, None
    cfg = default_cfg(kind)
    cfg["COL"] = dict(meta["col"])
    cfg["CARD_FROM"], cfg["CARD_TO"], cfg["LAST_COL"] = meta["card_from"], meta["card_to"], meta["last_col"]
    # ชื่อหัวที่เพิ่งเพิ่มในโค้ด (เช่น วันออกงาน / สถานะพนักงาน) ใช้ได้ทันทีโดยไม่ต้องดึงชีตใหม่ (เฉพาะคอลัมน์ที่เก็บไว้แล้ว)
    h = [norm_header(x) for x in (meta.get("headers") or [])]
    for k, names in HEADER_ALIASES.get(kind, {}).items():
        if k in cfg["COL"]:
            continue
        for i, x in enumerate(h[:cfg["LAST_COL"]]):
            if x and x in names and (i + 1) not in cfg["COL"].values():
                cfg["COL"][k] = i + 1
                break
    return cfg, meta


def row_key(kind, cfg, cells):
    if kind == "assign":
        return str_(cells[cfg["COL"]["VNO"] - 1]) + "|" + str_(cells[cfg["COL"]["SEQ"] - 1])
    if kind == "people":
        return person_key(cells[cfg["COL"]["CODE"] - 1], cells[cfg["COL"]["NAME"] - 1])
    return str_(cells[cfg["COL"]["VNO"] - 1])


def is_vehicle_row(cfg, cells):
    """แถวรถจริงต้องมีหัวหน้างาน/ทะเบียนหัว/ทะเบียนหาง/ประเภทรถ อย่างน้อย 1 ช่อง
    (ใต้ตารางรถในชีตมีแถวสรุป เช่น "CM", "สำรอง" อยู่ในคอลัมน์เบอร์รถ แต่ช่องอื่นว่าง - ไม่นับเป็นรถ)"""
    for k in ("SUPERVISOR", "HEAD", "TAIL", "VTYPE"):
        c = cfg["COL"].get(k)
        if c and c - 1 < len(cells) and str_(cells[c - 1]).strip("- "):
            return True
    return False


def key_col(kind, cfg):
    return cfg["COL"]["NAME"] if kind == "people" else cfg["COL"]["VNO"]


def enqueue(op, payload):
    db.execute("insert into sync_queue (op, payload) values (%s, %s)", (op, Jsonb(payload)))


# ===================== ข้อมูลหลัก (คน / รถ) =====================
def derived_cols(kind, cfg):
    """คอลัมน์ (เริ่ม 0) ที่เว็บคำนวณให้ แก้เองไม่ได้"""
    return sorted(cfg["COL"][k] - 1 for k in DERIVED_COLS.get(kind, ()) if cfg["COL"].get(k))


def read_master(kind):
    cfg, meta = master_cfg(kind)
    n = cfg["LAST_COL"]
    headers = (meta["headers"] if meta else []) + [""] * n
    headers = [str_(h) for h in headers[:n]]
    rows, fcols = [], set()
    for r in db.query("select row_no, key, cells, formula_cols from master_rows where kind=%s order by row_no", (kind,)):
        cells = (list(r["cells"]) + [""] * n)[:n]
        rows.append({"row": r["row_no"], "key": r["key"], "cells": cells, "formulaCols": r["formula_cols"]})
        fcols.update(r["formula_cols"])
    return {
        "sheetName": meta["sheet_name"] if meta else {"people": "ข้อมูลคน", "vehicles": "ข้อมูลรถ"}.get(kind, "พขร.ประจำรถ"),
        "headers": headers,
        "rows": rows,
        "formulaCols": sorted(fcols),
        "dataStart": data_start(meta),
        "cardFrom": cfg["CARD_FROM"] - 1,
        "cardTo": cfg["CARD_TO"] - 1,
        "col": {k: v - 1 for k, v in cfg["COL"].items()},
        "derivedCols": derived_cols(kind, cfg),
        "layout": layout_sig(meta["headers"]) if meta else "",
        "loaded": bool(meta),
    }


def get_bootstrap(user, att_date="", veh_date=""):
    import time
    perf, t = {}, [time.time()]

    def mark(k):
        n = time.time()
        perf[k] = round((n - t[0]) * 1000)
        t[0] = n

    now = now_()   # เวลาเริ่มอ่านข้อมูล: ใช้เป็นจุดเริ่มดูว่ามีคนอื่นแก้อะไรหลังจากนี้ (getChanges)
    today = today_()
    att_date = att_date or today
    veh_date = veh_date or today
    validate_date(att_date)
    validate_date(veh_date)
    try:   # ถึงวันที่มีผลของคนที่ลบไว้ล่วงหน้า -> เอาออกจากช่อง พขร.ประจำรถ (ปกติ cron ทำตอนเที่ยงคืนแล้ว)
        apply_due_departures()
    except Exception:  # noqa: BLE001
        pass
    people = read_master("people"); mark("people")
    vehicles = read_master("vehicles"); mark("vehicles")
    assign = read_master("assign")
    if not assign["loaded"] and people["loaded"] and config.sheets_enabled():
        try:   # ครั้งแรกหลังเพิ่มหน้านี้: ดึงชีต พขร.ประจำรถ เข้าระบบให้เอง
            from .sync import import_master
            from .sheets import Sheets
            import_master(Sheets(), "assign")
            assign = read_master("assign")
        except Exception:  # noqa: BLE001
            pass
    mark("assign")
    ratio = get_ratio_targets(); mark("ratio")
    att = get_attendance(att_date); mark("attLog")
    veh = get_vehicle_log(veh_date); mark("vehLog")
    from .sync import sort_prev
    return {
        "user": user,
        "today": today,
        "now": now,
        "people": people,
        "vehicles": vehicles,
        "assign": assign,
        "attendanceStatuses": config.ATTENDANCE_STATUSES,
        "vehicleStatuses": config.VEHICLE_STATUSES,
        "ratio": ratio,
        "day": {"att": {"date": att_date, "saved": att}, "veh": {"date": veh_date, "saved": veh}},
        "needsImport": not (people["loaded"] and vehicles["loaded"]),
        "removed": get_removed_people(),
        "sortPrev": sort_prev(),   # เรียงแถวในชีตครั้งล่าสุด (ปุ่มคืนลำดับเดิม)
        "perf": perf,
    }


# ===================== มีคนอื่นแก้ข้อมูลระหว่างเปิดหน้าค้างไว้ (Got 2026-12-14) =====================
TS_RE = re.compile(r"^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$")
CHANGES_MAX = 300


def get_changes(since, kinds=("veh", "att")):
    """สถานะรถ / วันทำงาน ที่ถูกบันทึกตั้งแต่เวลา since (รวมวินาทีเดียวกัน หน้าเว็บตัดที่ซ้ำเอง)
    -> {"now", "items": [[kind, วันที่, key, คนบันทึก, เวลา, ค่าล่าสุด, ค่าเดิม]], "more"}
    ค่าล่าสุด: รถ = [หัว, หมายเหตุหัว, หาง, หมายเหตุหาง] / คน = [สถานะ, หมายเหตุ] / None = ถูกลบ
    ค่าเดิม (ก่อนการแก้ครั้งนี้ รูปแบบเดียวกัน): ช่องที่ไม่รู้ = None / ไม่รู้ทั้งหมด = None (ดู _changes_old)
    การลบดูจาก edit_history (แถวในตารางหลักหายไปแล้ว) / เวลาที่ไม่ใช่รูปแบบ YYYY-MM-DD HH:MM:SS (ข้อมูลเก่าจากชีต) ไม่นับ"""
    now = now_()
    since = str_(since)
    if not since:
        return {"now": now, "items": [], "more": False}
    if not TS_RE.match(since):
        raise AppError("รูปแบบเวลาไม่ถูกต้อง")
    if since < (datetime.now(TZ) - timedelta(days=2)).strftime("%Y-%m-%d %H:%M:%S"):
        return {"now": now, "items": [], "more": True}   # เปิดหน้าค้างนานเกิน -> ให้โหลดใหม่ทั้งหน้า
    items, more = {}, False
    for kind in kinds:
        if kind not in HIST_TABLE:
            raise AppError("ประเภทไม่ถูกต้อง")
        cols = "status, note, tstatus, tnote" if kind == "veh" else "status, note"
        rows = db.query(f"select date, key, {cols}, by, at, prev from {HIST_TABLE[kind]} where at >= %s and at <= %s "
                        f"order by at limit %s", (since, now, CHANGES_MAX + 1))
        more = more or len(rows) > CHANGES_MAX
        for r in rows[:CHANGES_MAX]:
            vals = [config.vst(r["status"]) or "", r["note"] or "", config.vst(r["tstatus"]) or "", r["tnote"] or ""] \
                if kind == "veh" else [r["status"] or "", r["note"] or ""]
            items[(kind, r["date"], r["key"])] = [kind, r["date"], r["key"], r["by"] or "", r["at"], vals,
                                                  _prev_vals(r.get("prev"), r["at"], len(vals))]
        gone = db.query("select date, key, max(at) as at, (array_agg(by order by id desc))[1] as by from edit_history "
                        "where kind=%s and at >= %s and at <= %s and status='' and note='' group by date, key limit %s",
                        (kind, since, now, CHANGES_MAX + 1))
        more = more or len(gone) > CHANGES_MAX
        miss = [(r["date"], r["key"]) for r in gone if (kind, r["date"], r["key"]) not in items]
        if miss:
            where, params = _cells_where(miss)
            still = {(r["date"], r["key"]) for r in db.query(f"select date, key from {HIST_TABLE[kind]} where {where}", params)}
            for r in gone:
                if (r["date"], r["key"]) in set(miss) - still:
                    items[(kind, r["date"], r["key"])] = [kind, r["date"], r["key"], r["by"] or "", r["at"], None, None]
        _changes_old(kind, [x for x in items.values() if x[0] == kind and x[6] is None])
    return {"now": now, "items": sorted(items.values(), key=lambda x: x[4]), "more": more}


def _prev_json(kind, row, at):
    """ค่าของแถวก่อนบันทึกครั้งนี้ (เก็บในคอลัมน์ prev) -> แถบแจ้งเตือนบอกได้ว่า เดิม -> ใหม่"""
    v = [x for _, sf, nf in HIST_PARTS[kind] for x in _hist_val(kind, row, sf, nf)]
    return json.dumps({"at": at, "v": v}, ensure_ascii=False)


def _prev_vals(raw, at, n):
    """อ่านคอลัมน์ prev: ใช้ได้เฉพาะเมื่อเป็นค่าก่อนการบันทึกครั้งล่าสุดของแถว (at ตรงกัน)
    แถวที่บันทึกก่อนมีคอลัมน์นี้ / ดึงจากชีตทับ -> None"""
    try:
        p = json.loads(raw) if raw else None
    except ValueError:
        return None
    if not isinstance(p, dict) or p.get("at") != at or not isinstance(p.get("v"), list) or len(p["v"]) != n:
        return None
    return [str_(x) for x in p["v"]]


def _changes_old(kind, need):
    """ค่าเดิมจาก edit_history สำหรับการลบ และแถวที่ไม่มี prev (แก้ items[i][6] ในที่)
    ต่อช่อง (หัว/หาง): มีบรรทัดประวัติที่เวลาเท่ากับการแก้ -> ค่าของบรรทัดก่อนหน้า
    ไม่มีบรรทัดที่เวลานั้นแต่มีประวัติ = ช่องนี้ไม่ได้แก้ -> ค่าเดิม = ค่าใหม่
    ไม่มีประวัติเลย: ค่าใหม่ว่าง = เดิมก็ว่าง / มีค่า = ไม่รู้ (เพิ่งกรอกครั้งแรก หรือคนเดิมบันทึกซ้ำ) -> None"""
    if not need:
        return
    where, params = _cells_where([(x[1], x[2]) for x in need])
    lines = {}
    for r in db.query(f"select date, key, part, status, note, at from edit_history where kind=%s and {where} order by id",
                      [kind, *params]):
        lines.setdefault((r["date"], r["key"], r["part"]), []).append(r)
    parts = HIST_PARTS[kind]
    for x in need:
        new = x[5] or [""] * (2 * len(parts))
        old = []
        for i, (p, _, _) in enumerate(parts):
            ls, nv = lines.get((x[1], x[2], p), []), new[2 * i:2 * i + 2]
            at_i = [j for j, ln in enumerate(ls) if ln["at"] == x[4]]
            if at_i:
                j = at_i[-1]
                old += [ls[j - 1]["status"], ls[j - 1]["note"]] if j > 0 else [None, None]
            elif ls:
                old += list(nv)
            else:
                old += ["", ""] if not any(nv) else [None, None]
        x[6] = old if any(v is not None for v in old) else None


# ===================== เป้า Driver ratio =====================
def get_ratio_targets():
    out = {"targets": {}, "order": []}
    for r in db.query("select type, target from ratio_targets order by ord, type"):
        t = str_(r["type"])
        if not t:
            continue
        if r["target"] is not None:
            v = r["target"]
            out["targets"][t] = int(v) if float(v).is_integer() else v
        out["order"].append(t)
    return out


def save_ratio_targets(user, targets):
    at = now_()
    rows = []
    for typ, raw in (targets or {}).items():
        raw = str_(raw)
        n = None
        if raw != "":
            try:
                n = float(raw)
            except ValueError:
                n = -1
            if not (0 <= n <= 10):
                raise AppError(f'Driver ratio ของ "{typ}" ต้องเป็นตัวเลข 0 - 10')
        rows.append((typ, n, user, at))
    with db.transaction():
        for r in rows:
            db.execute("""insert into ratio_targets (type, target, by, at) values (%s,%s,%s,%s)
                          on conflict (type) do update set target=excluded.target, by=excluded.by, at=excluded.at""", r)
        if rows:
            enqueue("ratio", {})
    return get_ratio_targets()


# ===================== บันทึกรายวัน =====================
def get_attendance(date):
    validate_date(date)
    return {r["key"]: {"status": r["status"], "note": r["note"], "by": r["by"], "at": r["at"]}
            for r in db.query("select * from attendance where date=%s", (date,))}


def get_vehicle_log(date):
    validate_date(date)
    vst = config.vst
    return {r["key"]: {"status": vst(r["status"]), "note": r["note"], "tstatus": vst(r["tstatus"]), "tnote": r["tnote"],
                       "by": r["by"], "at": r["at"]}
            for r in db.query("select * from vehicle_log where date=%s", (date,))}


def save_attendance(user, date, entries):
    validate_date(date)
    for e in entries:
        e["date"] = date
    return save_attendance_multi(user, entries)


# ===================== ประวัติการแก้ไข =====================
# แต่ละช่อง: (part, ช่องสถานะ, ช่องหมายเหตุ)
HIST_PARTS = {"att": (("", "status", "note"),), "veh": (("h", "status", "note"), ("t", "tstatus", "tnote"))}
HIST_TABLE = {"att": "attendance", "veh": "vehicle_log"}


def _cells_where(pairs):
    return "date = any(%s) and key = any(%s)", [sorted({d for d, _ in pairs}), sorted({k for _, k in pairs})]


def _hist_before(kind, pairs):
    """ค่าก่อนบันทึก + บรรทัดประวัติล่าสุดของแต่ละช่อง (อ่านก่อนเขียนทับ)"""
    if not pairs:
        return {}, {}
    where, params = _cells_where(pairs)
    want = set(pairs)
    old = {(r["date"], r["key"]): r for r in db.query(f"select * from {HIST_TABLE[kind]} where {where}", params)
           if (r["date"], r["key"]) in want}
    last = {(r["date"], r["key"], r["part"]): r for r in db.query(
        f"select distinct on (date, key, part) id, date, key, part, by from edit_history "
        f"where kind=%s and {where} order by date, key, part, id desc", [kind, *params])
        if (r["date"], r["key"]) in want}
    return old, last


def _hist_val(kind, row, sf, nf):
    if not row:
        return ("", "")
    st = str_(row.get(sf))
    return (config.vst(st) if kind == "veh" else st, str_(row.get(nf)))


def _hist_add(kind, d, k, part, val, by, at, n=1):
    return db.one("insert into edit_history (kind, date, key, part, status, note, by, at, n) "
                  "values (%s,%s,%s,%s,%s,%s,%s,%s,%s) returning id, by",
                  (kind, d, k, part, val[0], val[1], by, at, n))


def _hist_record(kind, user, at, d, k, new_row, old, last):
    """เก็บประวัติของ 1 แถว: บันทึกครั้งแรกไม่ต้องเก็บ (อยู่ในตารางหลักอยู่แล้ว)
    พอมีการแก้ -> เก็บของเดิมเป็นบรรทัดแรก แล้วทุกครั้งที่แก้ (คนเดิมหรือคนละคน) = ต่อท้ายบรรทัดใหม่
    (Got 2026-12-12: แก้อะไร / เพิ่มหมายเหตุ ต้องเห็นทุกครั้ง หน้าเว็บเทียบกับบรรทัดก่อนหน้าว่าแก้อะไร)
    บรรทัดเก่าที่ n > 1 มาจากก่อนเปลี่ยนกฎ (คนเดิมแก้ซ้ำ = อัปเดตบรรทัดเดิม)"""
    o = old.get((d, k))
    changed = [(p, _hist_val(kind, o, sf, nf), _hist_val(kind, new_row, sf, nf)) for p, sf, nf in HIST_PARTS[kind]]
    if all(ov == nv for _, ov, nv in changed):
        return
    for p, ov, nv in changed:
        lk = (d, k, p)
        if ov == nv:
            # ช่องที่ไม่ได้แก้ (เช่น แก้แค่หาง) แต่คนบันทึกของแถวจะเปลี่ยน -> จำคนบันทึกเดิมของช่องนี้ไว้
            if o and lk not in last and any(ov) and str_(o.get("by")) != user:
                last[lk] = _hist_add(kind, d, k, p, ov, str_(o.get("by")), str_(o.get("at")))
            continue
        if lk not in last:
            if not any(ov):
                continue   # ช่องนี้เพิ่งกรอกครั้งแรก
            last[lk] = _hist_add(kind, d, k, p, ov, str_(o.get("by")), str_(o.get("at")))
        last[lk] = _hist_add(kind, d, k, p, nv, user, at)
    old[(d, k)] = new_row


def get_history(kind, frm, to, key=""):
    """ประวัติการแก้ไขในช่วงวันที่ แบบกะทัดรัด: [วันที่, key, part, สถานะ, หมายเหตุ, คนบันทึก, เวลา, จำนวนครั้ง]"""
    if kind not in HIST_PARTS:
        raise AppError("ประเภทไม่ถูกต้อง")
    validate_date(frm)
    validate_date(to)
    sql, params = "select * from edit_history where kind=%s and date between %s and %s", [kind, frm, to]
    if key:
        sql += " and key=%s"
        params.append(str(key))
    return [_hist_out(r) for r in db.query(sql + " order by id", params)]


def _hist_out(r):
    return [r["date"], r["key"], r["part"], r["status"], r["note"], r["by"], (r["at"] or "")[:16], r["n"]]


def _hist_for(kind, pairs):
    """ประวัติของช่องที่เพิ่งบันทึก ส่งกลับให้หน้าเว็บอัปเดตกล่องชี้เมาส์ทันที"""
    if not pairs:
        return {"keys": [], "rows": []}
    where, params = _cells_where(pairs)
    want = {tuple(x) for x in pairs}
    rows = [_hist_out(r) for r in db.query(f"select * from edit_history where kind=%s and {where} order by id",
                                           [kind, *params]) if (r["date"], r["key"]) in want]
    return {"keys": [list(x) for x in dict.fromkeys(tuple(x) for x in pairs)], "rows": rows}


SUNDAY_STATUSES = ("OFF", "WH")


def holiday_name(d):
    """วันอาทิตย์ / วันหยุดประจำปี (config.HOLIDAYS) -> ชื่อวันหยุด · วันทำงาน = "" """
    if d in config.HOLIDAYS:
        return config.HOLIDAYS[d]
    return "วันอาทิตย์" if date.fromisoformat(d).weekday() == 6 else ""


def sunday_status(d, status):
    """วันอาทิตย์ + วันหยุดประจำปี ใส่ได้แค่ OFF / WH (W = ทำงานวันหยุด -> WH)"""
    hol = holiday_name(d) if status else ""
    if not hol:
        return status
    if status == "W":
        return "WH"
    if status not in SUNDAY_STATUSES:
        raise AppError(f"{hol} ({d}) เป็นวันหยุด ใส่ได้แค่ OFF หรือ WH")
    return status


def save_attendance_multi(user, entries):
    for e in entries:
        validate_date(e.get("date"))
        if e.get("status") and e["status"] not in config.ATTENDANCE_STATUSES:
            raise AppError("สถานะไม่ถูกต้อง: " + str(e["status"]))
        e["status"] = sunday_status(e["date"], e.get("status") or "")
    at = now_()
    saved = deleted = 0
    touched = []
    with db.transaction():
        old, last = _hist_before("att", [(e["date"], str_(e.get("key"))) for e in entries if str_(e.get("key"))])
        for e in entries:
            key = str_(e.get("key"))
            if not key:
                continue
            touched.append([e["date"], key])
            prev = _prev_json("att", old.get((e["date"], key)), at)
            _hist_record("att", user, at, e["date"], key,
                         {"status": e["status"], "note": str_(e.get("note")) if e["status"] else "", "by": user, "at": at},
                         old, last)
            if not e.get("status"):
                deleted += db.execute("delete from attendance where date=%s and key=%s", (e["date"], key))
                continue
            db.execute("""insert into attendance (date, key, name, vno, status, note, by, at, prev)
                          values (%s,%s,%s,%s,%s,%s,%s,%s,%s)
                          on conflict (date, key) do update set name=excluded.name, vno=excluded.vno,
                            status=excluded.status, note=excluded.note, by=excluded.by, at=excluded.at,
                            prev=excluded.prev""",
                       (e["date"], key, str_(e.get("name")), str_(e.get("vno")), e["status"],
                        str_(e.get("note")), user, at, prev))
            saved += 1
        if touched:
            enqueue("log", {"kind": "att", "keys": touched})
    return {"saved": saved, "deleted": deleted, "at": at, "hist": _hist_for("att", touched)}


def save_vehicle_log(user, date, entries):
    validate_date(date)
    for e in entries:
        e["date"] = date
    return save_vehicle_log_multi(user, entries)


def save_vehicle_log_multi(user, entries):
    for e in entries:
        validate_date(e.get("date"))
        for f in ("status", "tstatus"):
            if e.get(f):
                e[f] = config.vst(e[f])   # หน้าเว็บเก่าที่ยังเปิดค้างอาจส่ง "ซ่อม" มา
        for s in (e.get("status"), e.get("tstatus")):
            if s and s not in config.VEHICLE_STATUSES:
                raise AppError("สถานะไม่ถูกต้อง: " + str(s))
    at = now_()
    saved = deleted = 0
    touched = []
    with db.transaction():
        old, last = _hist_before("veh", [(e["date"], str_(e.get("key"))) for e in entries if str_(e.get("key"))])
        for e in entries:
            key = str_(e.get("key"))
            if not key:
                continue
            touched.append([e["date"], key])
            gone = not e.get("status") and not e.get("tstatus")
            prev = _prev_json("veh", old.get((e["date"], key)), at)
            _hist_record("veh", user, at, e["date"], key,
                         {} if gone else {"status": str_(e.get("status")), "note": str_(e.get("note")),
                                          "tstatus": str_(e.get("tstatus")), "tnote": str_(e.get("tnote")),
                                          "by": user, "at": at}, old, last)
            if gone:
                deleted += db.execute("delete from vehicle_log where date=%s and key=%s", (e["date"], key))
                continue
            db.execute("""insert into vehicle_log (date, key, head, status, note, tail, tstatus, tnote, by, at, prev)
                          values (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                          on conflict (date, key) do update set head=excluded.head, status=excluded.status,
                            note=excluded.note, tail=excluded.tail, tstatus=excluded.tstatus, tnote=excluded.tnote,
                            by=excluded.by, at=excluded.at, prev=excluded.prev""",
                       (e["date"], key, str_(e.get("head")), str_(e.get("status")), str_(e.get("note")),
                        str_(e.get("tail")), str_(e.get("tstatus")), str_(e.get("tnote")), user, at, prev))
            saved += 1
        if touched:
            enqueue("log", {"kind": "veh", "keys": touched})
            enqueue("grid", {"keys": touched})   # ตารางรายวันในชีตข้อมูลรถ
    return {"saved": saved, "deleted": deleted, "at": at, "hist": _hist_for("veh", touched)}


def get_log_range(kind, frm, to, key=""):
    validate_date(frm)
    validate_date(to)
    key = str(key or "")
    att = kind == "att"
    sql = f"select * from {'attendance' if att else 'vehicle_log'} where date between %s and %s"
    params = [frm, to]
    if key:
        sql += " and key=%s"
        params.append(key)
    out = []
    for r in db.query(sql + " order by date, key", params):
        if att:
            out.append({k: r[k] for k in ("date", "key", "name", "vno", "status", "note", "by", "at")})
        else:
            o = {k: r[k] for k in ("date", "key", "status", "note", "tstatus", "tnote", "by", "at")}
            o["status"], o["tstatus"] = config.vst(o["status"]), config.vst(o["tstatus"])
            out.append(o)
    return out


def get_att_month(frm, to):
    """วันทำงานของทุกคนในช่วงวันที่ (แถบวันที่ใต้ พขร.) แบบกะทัดรัด: [key, date, status, note, คนบันทึก, เวลา]"""
    validate_date(frm)
    validate_date(to)
    return [[r["key"], r["date"], r["status"], r["note"] or "", r["by"] or "", (r["at"] or "")[:16]]
            for r in db.query("select key, date, status, note, by, at from attendance where date between %s and %s "
                              "order by key, date", (frm, to))]


def get_veh_month(frm, to):
    """สถานะรถทุกคันในช่วงวันที่ (แถบวันที่ใต้รถแต่ละคัน) แบบกะทัดรัด:
    [key, date, สถานะหัว, หมายเหตุหัว, สถานะหาง, หมายเหตุหาง, คนบันทึก, เวลา]"""
    validate_date(frm)
    validate_date(to)
    return [[r["key"], r["date"], config.vst(r["status"]) or "", r["note"] or "", config.vst(r["tstatus"]) or "",
             r["tnote"] or "", r["by"] or "", (r["at"] or "")[:16]]
            for r in db.query("select key, date, status, note, tstatus, tnote, by, at from vehicle_log "
                              "where date between %s and %s order by key, date", (frm, to))]


# ===================== แดชบอร์ด =====================
def get_dashboard(frm, to):
    validate_date(frm)
    validate_date(to)
    att = db.query("select date, key, name, vno, status, note from attendance where date between %s and %s order by date",
                   (frm, to))
    veh = db.query("select date, key, status, note, tstatus, tnote, by, at from vehicle_log where date between %s and %s "
                   "order by date", (frm, to))
    return {
        # [วันที่, key, ชื่อ, เบอร์รถ, สถานะ, หมายเหตุ] (หมายเหตุ: ใช้ตอนแก้ในตารางวันทำงานรายคน Got 2026-12-22)
        "attendance": [[r["date"], r["key"], r["name"], r["vno"], r["status"], r["note"] or ""] for r in att],
        # [วันที่, เบอร์รถ, สถานะหัว, หมายเหตุหัว, สถานะหาง, หมายเหตุหาง, คนบันทึก, เวลา (ไว้โชว์ตอนชี้เมาส์)]
        "vehicles": [[r["date"], r["key"], config.vst(r["status"]), r["note"], config.vst(r["tstatus"]), r["tnote"],
                      r["by"] or "", (r["at"] or "")[:16]] for r in veh],
        "streaks": vehicle_streaks(to),
    }


STREAK_LOOKBACK_DAYS = 400


def vehicle_streaks(to):
    """แต่ละคัน: กลุ่มสถานะล่าสุด (ok=พร้อม, bad=ไม่พร้อม รวม จอด/เช็คสภาพรถ, park=สถานะอื่นที่ไม่รู้จัก) ถึงวันที่ to และเป็นแบบนี้ติดต่อกันมาตั้งแต่วันไหน
    (นับเฉพาะวันที่มีบันทึก วันที่ไม่มีบันทึกไม่ตัดช่วง)  -> {key: {"h": [กลุ่ม, ตั้งแต่, วันล่าสุด], "t": [...]}}"""
    lo = (date.fromisoformat(to) - timedelta(days=STREAK_LOOKBACK_DAYS)).isoformat()
    alias = {v: [k for k, a in config.VEHICLE_STATUS_ALIASES.items() if a == v] for v in config.VEHICLE_STATUSES}
    ready = [x for s in config.VEHICLE_READY for x in [s] + alias.get(s, [])]
    bad = [x for s in config.VEHICLE_NOT_READY for x in [s] + alias.get(s, [])]
    out = {}
    for part, col in (("h", "status"), ("t", "tstatus")):
        rows = db.query(f"""
            with g as (
              select key, date, case when {col} = any(%(rd)s) then 'ok' when {col} = any(%(nr)s) then 'bad'
                                     else 'park' end as grp
              from vehicle_log where date between %(lo)s and %(to)s and {col} <> ''),
            l as (select distinct on (key) key, date as ld, grp as lg from g order by key, date desc),
            b as (select g.key, max(g.date) as brk from g join l on l.key = g.key where g.grp <> l.lg group by g.key)
            select l.key, l.lg, l.ld, min(g.date) as since
            from l join g on g.key = l.key left join b on b.key = l.key
            where g.date > coalesce(b.brk, '') group by l.key, l.lg, l.ld""",
                        {"rd": ready, "nr": bad, "lo": lo, "to": to})
        for r in rows:
            out.setdefault(r["key"], {})[part] = [r["lg"], r["since"], r["ld"]]
    return out


# ===================== แก้ไขข้อมูลคน / รถ =====================
PHONE_RE = re.compile(r"^\d{3}-\d{7}$")
IDCARD_RE = re.compile(r"^\d-\d{4}-\d{5}-\d{2}-\d$")


def check_format(kind, cfg, c, v):
    if not v or kind != "people":
        return
    if c == col_i(cfg, "PHONE") and not PHONE_RE.match(v):
        raise AppError("เบอร์โทรต้องเป็นรูปแบบ ***-******* (10 หลัก)")
    if c == col_i(cfg, "IDCARD") and not IDCARD_RE.match(v):
        raise AppError("เลขบัตรประชาชนต้องเป็นรูปแบบ *-****-*****-**-* (13 หลัก)")


def people_add_cols(cfg):
    return [cfg["COL"][k] - 1 for k in ("NAME", "CODE", "PHONE", "SAP", "IDCARD") if k in cfg["COL"]]


def _audit(rows):
    for a in rows:
        db.execute("insert into audit_log (at, by, sheet, row_no, col, header, old, new) values (%s,%s,%s,%s,%s,%s,%s,%s)", a)


def _master_row(kind, cfg, row, key):
    """แถวของ key ในเว็บ: ลองเลขแถวที่หน้าเว็บส่งมาก่อน ถ้าไม่ใช่แล้ว (มีคนเรียงแถวระหว่างเปิดหน้าค้าง) หาจาก key เจอแถวเดียว = ใช้แถวนั้น"""
    r = db.one("select * from master_rows where kind=%s and row_no=%s for update", (kind, row))
    if r and row_key(kind, cfg, (list(r["cells"]) + [""] * cfg["LAST_COL"])[:cfg["LAST_COL"]]) == key:
        return r
    hits = db.query("select * from master_rows where kind=%s and key=%s for update", (kind, str_(key))) if str_(key) else []
    return hits[0] if len(hits) == 1 else r


def update_master_row(user, kind, row, expected_key, changes, layout=None):
    cfg, meta = master_cfg(kind)
    check_layout_sig(meta, layout)
    try:
        row = int(row)
    except (TypeError, ValueError):
        row = 0
    if row < data_start(meta):
        raise AppError("เลขแถวไม่ถูกต้อง")
    n = cfg["LAST_COL"]
    headers = ((meta["headers"] if meta else []) + [""] * n)[:n]
    sheet_name = meta["sheet_name"] if meta else ""
    with db.transaction():
        r = _master_row(kind, cfg, row, expected_key)
        if not r:
            raise AppError("ไม่พบแถวนี้ กรุณากด \"โหลดใหม่\" แล้วลองอีกครั้ง")
        row = r["row_no"]
        cells = (list(r["cells"]) + [""] * n)[:n]
        if row_key(kind, cfg, cells) != expected_key:
            raise AppError('ข้อมูลแถวนี้ถูกเปลี่ยน/เรียงใหม่ระหว่างแก้ไข กรุณากด "โหลดใหม่" แล้วลองอีกครั้ง')
        at, audit, applied = now_(), [], {}
        for k, val in (changes or {}).items():
            c = int(k)
            if not (0 <= c < n):
                raise AppError("คอลัมน์ไม่ถูกต้อง: " + str(k))
            if c in r["formula_cols"]:
                raise AppError(f'คอลัมน์ "{headers[c]}" เป็นสูตร แก้ไม่ได้')
            if c in derived_cols(kind, cfg) and str_(val) != cells[c]:
                raise AppError(f'คอลัมน์ "{headers[c]}" คำนวณให้อัตโนมัติจากหน้า พขร.ประจำรถ / ข้อมูลรถ แก้ตรงนี้ไม่ได้')
            new = str_(val)
            if new == cells[c]:
                continue
            check_format(kind, cfg, c, new)
            audit.append((at, user, sheet_name, row, column_letter(c + 1), str_(headers[c]), cells[c], new))
            cells[c] = new
            applied[str(c)] = new
        if applied:
            new_key = row_key(kind, cfg, cells)
            db.execute("update master_rows set cells=%s, key=%s where kind=%s and row_no=%s",
                       (Jsonb(cells), new_key, kind, row))
            _audit(audit)
            enqueue("master_update", {"kind": kind, "row": row, "key": expected_key, "changes": applied,
                                      "cols": {k: str_(headers[int(k)]) for k in applied}, "by": user, "at": at})
    return {"row": row, "key": row_key(kind, cfg, cells), "cells": cells, "changed": len(audit)}


def add_master_row(user, kind, expected_top_key, values, layout=None):
    cfg, meta = master_cfg(kind)
    check_layout_sig(meta, layout)
    n = cfg["LAST_COL"]
    top = data_start(meta)
    allowed = people_add_cols(cfg) if kind == "people" else (
        [cfg["COL"][k] - 1 for k in ("VNO", "SEQ", "NAME")] if kind == "assign" else None)
    clean = {}
    dcols = derived_cols(kind, cfg)
    for k, v in (values or {}).items():
        c, v = int(k), str_(v)
        if not (0 <= c < n):
            raise AppError("คอลัมน์ไม่ถูกต้อง: " + str(k))
        if allowed is not None and c not in allowed:
            raise AppError("คอลัมน์นี้กรอกตอนเพิ่มคนไม่ได้: " + str(k))
        if c in dcols:
            continue   # คำนวณให้หลังส่งไปชีต
        check_format(kind, cfg, c, v)
        if v:
            clean[c] = v
    if kind == "people" and not clean.get(cfg["COL"]["NAME"] - 1):
        raise AppError("กรุณากรอกชื่อ-สกุล")
    if kind != "people" and not clean.get(cfg["COL"]["VNO"] - 1):
        raise AppError("กรุณากรอกเบอร์รถ")
    if kind == "assign":
        vno, seq, name = (clean.get(cfg["COL"][k] - 1, "") for k in ("VNO", "SEQ", "NAME"))
        if not seq:
            raise AppError("กรุณากรอกลำดับ พขร.")
        vcfg, _ = master_cfg("vehicles")
        if not db.one("select 1 from master_rows where kind='vehicles' and cells->>%s = %s limit 1",
                      (vcfg["COL"]["VNO"] - 1, vno)):
            raise AppError(f'ไม่พบรถเบอร์ {vno} ในข้อมูลรถ (เพิ่มรถก่อน)')
        if db.one("select 1 from master_rows where kind='assign' and key=%s limit 1", (vno + "|" + seq,)):
            raise AppError(f"รถ {vno} มีช่อง พขร.{seq} อยู่แล้ว")
        if name:
            pcfg, _ = master_cfg("people")
            if not db.one("select 1 from master_rows where kind='people' and cells->>%s = %s limit 1",
                          (pcfg["COL"]["NAME"] - 1, name)):
                raise AppError(f'ไม่พบ "{name}" ในข้อมูลคน (เพิ่มพนักงานก่อน)')
            o = db.one("select key from master_rows where kind='assign' and cells->>%s = %s limit 1",
                       (cfg["COL"]["NAME"] - 1, name))
            if o:
                raise AppError(f'"{name}" ประจำรถ {o["key"].replace("|", " พขร.")} อยู่แล้ว (ย้ายได้จากช่องของรถคันนั้น)')

    headers = ((meta["headers"] if meta else []) + [""] * n)[:n]
    sheet_name = meta["sheet_name"] if meta else ""
    with db.transaction():
        db.execute("select pg_advisory_xact_lock(hashtext('master_' || %s))", (kind,))
        top_row = db.one("select * from master_rows where kind=%s and row_no=%s", (kind, top))
        top_key = top_row["key"] if top_row else ""
        if top_key != str_(expected_top_key):
            raise AppError('ข้อมูลถูกเปลี่ยน/เรียงใหม่ระหว่างนี้ กรุณากด "โหลดใหม่" แล้วลองอีกครั้ง')
        # กันข้อมูลซ้ำ: รหัสพนักงาน (คน) / เบอร์รถ (รถ)
        uc = cfg["COL"]["CODE"] if kind == "people" else cfg["COL"]["VNO"]
        uv = clean.get(uc - 1) if kind != "assign" else None
        if uv:
            dup = db.one("select row_no from master_rows where kind=%s and cells->>%s = %s order by row_no limit 1",
                         (kind, uc - 1, uv))
            if dup:
                raise AppError(f'"{str_(headers[uc - 1])}" {uv} มีอยู่แล้วที่แถว {dup["row_no"]}')
        fcols = list(top_row["formula_cols"]) if top_row else []
        # ดันข้อมูลเดิมลง 1 แถว (เหมือนแทรกแถวในชีต)
        db.execute("update master_rows set row_no = -row_no - 1 where kind=%s and row_no>=%s", (kind, top))
        db.execute("update master_rows set row_no = -row_no where kind=%s and row_no<0", (kind,))
        cells = [""] * n
        at, audit = now_(), []
        for c in range(n):
            if c in fcols or c not in clean:
                continue
            cells[c] = clean[c]
            audit.append((at, user, sheet_name, top, column_letter(c + 1), str_(headers[c]), "(เพิ่มแถวใหม่)", clean[c]))
        key = row_key(kind, cfg, cells)
        db.execute("insert into master_rows (kind, row_no, key, cells, formula_cols) values (%s,%s,%s,%s,%s)",
                   (kind, top, key, Jsonb(cells), Jsonb(fcols)))
        _audit(audit)
        pcfg, _ = master_cfg("people")
        if kind == "assign" and cells[cfg["COL"]["NAME"] - 1] and "VNO" in pcfg["COL"] and "SEQ" in pcfg["COL"]:
            db.execute("""update master_rows set cells = jsonb_set(jsonb_set(cells, %s, to_jsonb(%s::text)), %s,
                                                             to_jsonb(%s::text))
                          where kind='people' and cells->>%s = %s""",
                       ([str(pcfg["COL"]["VNO"] - 1)], cells[cfg["COL"]["VNO"] - 1], [str(pcfg["COL"]["SEQ"] - 1)],
                        cells[cfg["COL"]["SEQ"] - 1], pcfg["COL"]["NAME"] - 1, cells[cfg["COL"]["NAME"] - 1]))
        enqueue("master_add", {"kind": kind, "topKey": top_key, "values": {str(c): v for c, v in clean.items()},
                               "cols": {str(c): str_(headers[c]) for c in clean}, "by": user, "at": at})
    out = {"row": top, "key": key, "cells": cells, "formulaCols": fcols, "master": read_master(kind)}
    if kind == "assign":
        out["people"] = read_master("people")
    return out


def _check_remove_info(cfg, cells, info):
    """ลบพนักงาน: ต้องเลือกเหตุผล, ใส่หมายเหตุถ้าเลือก อื่นๆ, และพิมพ์รหัสพนักงานของคนนั้นให้ตรง"""
    info = info if isinstance(info, dict) else {}
    reason, note, typed = str_(info.get("reason")), str_(info.get("note")), str_(info.get("code"))
    if reason not in config.REMOVE_REASONS:
        raise AppError("กรุณาเลือกเหตุผลที่ลบ (" + " / ".join(config.REMOVE_REASONS) + ")")
    if reason == "อื่นๆ" and not note:
        raise AppError('เลือก "อื่นๆ" ต้องใส่หมายเหตุด้วย')
    ci, ni = cfg["COL"].get("CODE"), cfg["COL"]["NAME"]
    code = str_(cells[ci - 1]) if ci else ""
    want = code or str_(cells[ni - 1])
    if not typed:
        raise AppError("กรุณาพิมพ์รหัสพนักงานของคนนี้เพื่อยืนยัน")
    if typed.replace(" ", "") != want.replace(" ", ""):
        raise AppError("รหัสพนักงานไม่ตรงกับคนนี้ จึงยังไม่ลบ")
    return reason, note, code


def _person_vno(cfg, cells):
    vi = cfg["COL"].get("VNO")
    if vi and str_(cells[vi - 1]):
        return str_(cells[vi - 1])
    acfg, _ = master_cfg("assign")
    name = str_(cells[cfg["COL"]["NAME"] - 1])
    for r in db.query("select cells from master_rows where kind='assign'"):
        c = list(r["cells"]) + [""] * acfg["LAST_COL"]
        if name and str_(c[acfg["COL"]["NAME"] - 1]) == name:
            return str_(c[acfg["COL"]["VNO"] - 1])
    return ""


def delete_master_row(user, kind, row, expected_key, info=None):
    """ลบแถวรถ / ช่อง พขร. แล้วเลื่อนแถวด้านล่างขึ้น 1 แถว (เหมือนลบแถวในชีต) จากนั้นส่งไปลบในชีต
    ลบคน (Got 2026-12-18 "เก็บแถวไว้"): ไม่ลบแถว ใส่วันออกงาน/สถานะพนักงานแทน -> remove_person"""
    if kind == "people":
        return remove_person(user, row, expected_key, info)
    cfg, meta = master_cfg(kind)
    try:
        row = int(row)
    except (TypeError, ValueError):
        row = 0
    if row < data_start(meta):
        raise AppError("เลขแถวไม่ถูกต้อง")
    n = cfg["LAST_COL"]
    headers = ((meta["headers"] if meta else []) + [""] * n)[:n]
    sheet_name = meta["sheet_name"] if meta else ""
    with db.transaction():
        db.execute("select pg_advisory_xact_lock(hashtext('master_' || %s))", (kind,))
        r = _master_row(kind, cfg, row, expected_key)
        if not r:
            raise AppError('ไม่พบแถวนี้ กรุณากด "โหลดใหม่" แล้วลองอีกครั้ง')
        row = r["row_no"]
        cells = (list(r["cells"]) + [""] * n)[:n]
        if row_key(kind, cfg, cells) != expected_key:
            raise AppError('ข้อมูลแถวนี้ถูกเปลี่ยน/เรียงใหม่ระหว่างนี้ กรุณากด "โหลดใหม่" แล้วลองอีกครั้ง')
        removed = None
        if kind == "people":
            reason, note, code = _check_remove_info(cfg, cells, info)
            removed = [now_(), user, code, str_(cells[cfg["COL"]["NAME"] - 1]), _person_vno(cfg, cells), reason, note,
                       " | ".join(x for x in cells if x)]
            db.execute("insert into people_removed (at, by, code, name, vno, reason, note, row_data) "
                       "values (%s,%s,%s,%s,%s,%s,%s,%s)", removed)
        db.execute("delete from master_rows where kind=%s and row_no=%s", (kind, row))
        db.execute("update master_rows set row_no = -(row_no - 1) where kind=%s and row_no>%s", (kind, row))
        db.execute("update master_rows set row_no = -row_no where kind=%s and row_no<0", (kind,))
        at = now_()
        kc = (cfg["COL"]["NAME"] if kind == "people" else cfg["COL"]["VNO"]) - 1
        _audit([(at, user, sheet_name, row, "แถว", "(ลบแถว)", " | ".join(x for x in cells if x),
                 "(ลบแล้ว)" + (f" เหตุผล: {removed[5]}" if removed else ""))])
        pl = {"kind": kind, "row": row, "key": expected_key, "label": cells[kc], "by": user, "at": at}
        if removed:
            pl["removed"] = removed
        enqueue("master_delete", pl)
    return {"row": row, "master": read_master(kind)}


GONE_RE = re.compile(r"ออก|เลิกจ้าง|พ้นสภาพ")


def leave_iso(text):
    """ค่าในคอลัมน์ วันออกงาน (dd/mm/ปปปป พ.ศ. หรือ ค.ศ. / yyyy-mm-dd) -> YYYY-MM-DD ('' = อ่านไม่ได้)"""
    t = str_(text)
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", t) or None
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    else:
        m = re.match(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$", t)
        if not m:
            return ""
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if y > 2400:
        y -= 543
    try:
        return date(y, mo, d).isoformat()
    except ValueError:
        return ""


def remove_person(user, row, expected_key, info=None):
    """ลบพนักงาน (Got 2026-12-18): เก็บแถวไว้ในชีตข้อมูลคน แล้วใส่ S วันออกงาน = วันที่มีผล (dd/mm/ปปปป พ.ศ. แบบเดียวกับในชีต)
    + T สถานะพนักงาน = ลาออก / ปลดออก / ออก (หมายเหตุ) · ไม่นับในสรุปตั้งแต่วันที่มีผล
    · ช่อง พขร.ประจำรถ: วันที่มีผล <= วันนี้ เอาชื่อออกทันที ไม่งั้นรอบเที่ยงคืนของวันนั้น (apply_due_departures)
    info = {"reason", "note", "code" (พิมพ์ยืนยัน), "date": YYYY-MM-DD}"""
    cfg, meta = master_cfg("people")
    li, ei = col_i(cfg, "LEAVE"), col_i(cfg, "ESTATUS")
    if li is None or ei is None:
        raise AppError('ชีตข้อมูลคนไม่มีคอลัมน์ "วันออกงาน" และ "สถานะพนักงาน" (ต้องมีทั้ง 2 คอลัมน์) '
                       'เพิ่มหัวคอลัมน์ในชีตแล้วกด "ดึงข้อมูลจากชีต" ในหน้าผู้ดูแลก่อน')
    info = info if isinstance(info, dict) else {}
    try:
        d = date.fromisoformat(str_(info.get("date")))
    except ValueError:
        raise AppError("กรุณาใส่วันที่มีผล (วันที่ออกงาน)") from None
    if not (2000 <= d.year <= 2100):
        raise AppError("วันที่มีผลไม่ถูกต้อง")
    try:
        row = int(row)
    except (TypeError, ValueError):
        row = 0
    if row < data_start(meta):
        raise AppError("เลขแถวไม่ถูกต้อง")
    n = cfg["LAST_COL"]
    r = _master_row("people", cfg, row, expected_key)
    if not r:
        raise AppError('ไม่พบแถวนี้ กรุณากด "โหลดใหม่" แล้วลองอีกครั้ง')
    row = r["row_no"]
    cells = (list(r["cells"]) + [""] * n)[:n]
    if row_key("people", cfg, cells) != expected_key:
        raise AppError('ข้อมูลแถวนี้ถูกเปลี่ยน/เรียงใหม่ระหว่างนี้ กรุณากด "โหลดใหม่" แล้วลองอีกครั้ง')
    name = str_(cells[cfg["COL"]["NAME"] - 1])
    if str_(cells[li]) or GONE_RE.search(str_(cells[ei])):
        raise AppError(f'"{name}" บันทึกว่าออกแล้ว ({str_(cells[ei]) or "-"} วันออกงาน {str_(cells[li]) or "-"})')
    reason, note, code = _check_remove_info(cfg, cells, info)
    status = reason if reason != "อื่นๆ" else f"ออก ({note[:40]})"
    dmy = f"{d.day:02d}/{d.month:02d}/{d.year + 543}"
    eff, today = d.isoformat(), today_()
    with db.transaction():
        vno = _person_vno(cfg, cells)
        res = update_master_row(user, "people", row, expected_key, {str(li): dmy, str(ei): status})
        removed = [now_(), user, code, name, vno, reason, f"วันที่มีผล {dmy}" + (f" · {note}" if note else ""),
                   " | ".join(x for x in cells if x)]
        db.execute("insert into people_removed (at, by, code, name, vno, reason, note, row_data, eff, slot_done, kept) "
                   "values (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,true)", removed + [eff, eff <= today])
        enqueue("removed_log", {"row": removed})
        freed = release_slots(user, name) if eff <= today else []
    return {"row": row, "key": res["key"], "cells": res["cells"], "eff": eff, "freed": freed,
            "master": read_master("people"), "assign": read_master("assign"), "removed": get_removed_people()}


def release_slots(user, name):
    """เอาชื่อนี้ออกจากทุกช่องในหน้า พขร.ประจำรถ (คืน ["รถ 123 พขร.1", ...])"""
    acfg, _ = master_cfg("assign")
    if not name or not acfg["COL"].get("NAME"):
        return []
    out = []
    for a in db.query("select row_no, key from master_rows where kind='assign' and cells->>%s = %s order by row_no",
                      (acfg["COL"]["NAME"] - 1, name)):
        assign_driver(user, a["row_no"], a["key"], "")
        out.append("รถ " + a["key"].replace("|", " พขร."))
    return out


def apply_due_departures(user="ระบบ (ถึงวันออกงาน)"):
    """คนที่ลบไว้ล่วงหน้า (วันที่มีผลในอนาคต): ถึงวันแล้ว -> เอาชื่อออกจากช่อง พขร.ประจำรถ (cron เที่ยงคืน + ตอนเปิดเว็บ)"""
    out = []
    for r in db.query("select id, name from people_removed where kept and not slot_done and eff <> '' and eff <= %s",
                      (today_(),)):
        with db.transaction():
            out += release_slots(user, r["name"])
            db.execute("update people_removed set slot_done = true where id=%s", (r["id"],))
    return out


def get_removed_people():
    """พนักงานที่ออก (หน้า ข้อมูลคน > พนักงานที่ออก): ประวัติการลบทั้งหมด (รวมที่ลบแถวทิ้งก่อน 2026-12-18)"""
    return [[r["at"], r["by"], r["code"], r["name"], r["vno"], r["reason"], r["note"], r["row_data"], r["eff"], r["kept"]]
            for r in db.query("select * from people_removed order by id desc")]


# ===================== พขร. ประจำรถ (ย้ายคนไปประจำรถ) =====================
def assign_driver(user, row, expected_key, name):
    """ใส่ชื่อ พขร. ลงช่อง (เบอร์รถ + ลำดับ) ในชีต พขร.ประจำรถ
    ถ้าคนนี้อยู่รถคันอื่นอยู่แล้ว จะเอาออกจากช่องเดิมให้ (ย้ายรถ)  name = "" คือเอาคนออกจากช่องนี้"""
    cfg, meta = master_cfg("assign")
    pcfg, _ = master_cfg("people")
    name = str_(name)
    try:
        row = int(row)
    except (TypeError, ValueError):
        row = 0
    nc, vc, sc = cfg["COL"]["NAME"] - 1, cfg["COL"]["VNO"] - 1, cfg["COL"]["SEQ"] - 1
    pn, pv, ps = pcfg["COL"]["NAME"] - 1, col_i(pcfg, "VNO"), col_i(pcfg, "SEQ")
    psync = pv is not None and ps is not None   # ชีตข้อมูลคนมีคอลัมน์เบอร์รถ/พขร. -> ปรับในระบบให้ตรงทันที
    n = cfg["LAST_COL"]
    sheet_name = meta["sheet_name"] if meta else "พขร.ประจำรถ"
    header = str_(((meta["headers"] if meta else []) + [""] * n)[nc]) or "ชื่อ"
    with db.transaction():
        db.execute("select pg_advisory_xact_lock(hashtext('master_assign'))")
        r = db.one("select * from master_rows where kind='assign' and row_no=%s for update", (row,))
        if not r:
            raise AppError('ไม่พบช่องนี้ กรุณากด "โหลดใหม่" แล้วลองอีกครั้ง')
        cells = (list(r["cells"]) + [""] * n)[:n]
        if row_key("assign", cfg, cells) != expected_key:
            raise AppError('ข้อมูลช่องนี้ถูกเปลี่ยนระหว่างนี้ กรุณากด "โหลดใหม่" แล้วลองอีกครั้ง')
        if name == cells[nc]:
            return {"changed": 0, "assign": read_master("assign"), "people": read_master("people")}
        if name and not db.one("select 1 from master_rows where kind='people' and cells->>%s = %s limit 1", (pn, name)):
            raise AppError(f'ไม่พบ "{name}" ในข้อมูลคน (เลือกชื่อจากรายการ หรือเพิ่มพนักงานก่อน)')
        at, ops = now_(), []
        # 1) ถ้าคนนี้อยู่ช่องอื่น -> เอาออกจากช่องเดิมก่อน
        if name:
            for o in db.query("select * from master_rows where kind='assign' and row_no<>%s and cells->>%s = %s "
                              "order by row_no", (row, nc, name)):
                oc = (list(o["cells"]) + [""] * n)[:n]
                ops.append((o["row_no"], o["key"], oc, ""))
        ops.append((row, expected_key, cells, name))
        audit = []
        for rno, key, oc, new in ops:
            old = oc[nc]
            oc[nc] = new
            db.execute("update master_rows set cells=%s where kind='assign' and row_no=%s", (Jsonb(oc), rno))
            audit.append((at, user, sheet_name, rno, column_letter(nc + 1), header, old, new))
            enqueue("master_update", {"kind": "assign", "row": rno, "key": key, "changes": {str(nc): new},
                                      "by": user, "at": at})
            # ข้อมูลคนในชีตใช้สูตรดึงเบอร์รถ/ลำดับจากหน้านี้ -> ปรับในระบบให้ตรงทันที (หลังส่งชีตจะดึงค่าจริงกลับมา)
            if psync and old and old != new:
                db.execute("""update master_rows set cells = jsonb_set(jsonb_set(cells, %s, '""'), %s, '""')
                              where kind='people' and cells->>%s = %s""",
                           ([str(pv)], [str(ps)], pn, old))
            if psync and new:
                db.execute("""update master_rows set cells = jsonb_set(jsonb_set(cells, %s, to_jsonb(%s::text)), %s,
                                                                 to_jsonb(%s::text))
                              where kind='people' and cells->>%s = %s""",
                           ([str(pv)], oc[vc], [str(ps)], oc[sc], pn, new))
        _audit(audit)
    return {"changed": len(ops), "moved": len(ops) > 1, "assign": read_master("assign"), "people": read_master("people")}


def delete_assign_vehicle(user, vno, expected_keys):
    """ลบรถ 1 คันออกจากชีต พขร.ประจำรถ (ทุกช่อง พขร. ของคันนั้น) - คนที่อยู่ในช่องจะกลายเป็นไม่มีรถประจำ"""
    cfg, _ = master_cfg("assign")
    pcfg, _ = master_cfg("people")
    vno = str_(vno)
    nc = cfg["COL"]["NAME"] - 1
    with db.transaction():
        db.execute("select pg_advisory_xact_lock(hashtext('master_assign'))")
        rows = db.query("select row_no, key, cells from master_rows where kind='assign' and cells->>%s = %s "
                        "order by row_no desc", (cfg["COL"]["VNO"] - 1, vno))
        if not rows:
            raise AppError(f'ไม่พบรถ {vno} ในหน้า พขร.ประจำรถ กรุณากด "โหลดใหม่"')
        if sorted(r["key"] for r in rows) != sorted(str_(k) for k in (expected_keys or [])):
            raise AppError('ข้อมูลรถคันนี้ถูกเปลี่ยนระหว่างนี้ กรุณากด "โหลดใหม่" แล้วลองอีกครั้ง')
        for r in rows:   # ลบจากแถวล่างขึ้นบน เลขแถวที่เหลือจะได้ไม่เลื่อน
            delete_master_row(user, "assign", r["row_no"], r["key"])
            name = str_((list(r["cells"]) + [""] * (nc + 1))[nc])
            if name and "VNO" in pcfg["COL"] and "SEQ" in pcfg["COL"]:
                db.execute("""update master_rows set cells = jsonb_set(jsonb_set(cells, %s, '""'), %s, '""')
                              where kind='people' and cells->>%s = %s""",
                           ([str(pcfg["COL"]["VNO"] - 1)], [str(pcfg["COL"]["SEQ"] - 1)], pcfg["COL"]["NAME"] - 1, name))
    return {"deleted": len(rows), "assign": read_master("assign"), "people": read_master("people")}


# ===================== สถานะการส่งข้อมูลไป Google Sheet =====================
def sync_status():
    r = db.one("""select count(*) filter (where done_at is null) as pending,
                         count(*) filter (where done_at is null and last_error is not null) as failed,
                         max(last_error) filter (where done_at is null) as error
                  from sync_queue""")
    return {"enabled": config.sheets_enabled(), "pending": r["pending"], "failed": r["failed"],
            "error": r["error"] or ""}


def dumps(o):
    return json.dumps(o, ensure_ascii=False)
