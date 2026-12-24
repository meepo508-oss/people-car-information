"""แท็บ TMS (Got 2026-12-21): วางแผนงานขนส่งในเว็บ แทนชีต "Planning Upload Template" + Apps Script

ทำตามลอจิกเดิมของชีต (อ่านจากสูตร/สคริปต์จริง 2026-12-21 สรุปไว้ใน project-files/planning-upload-template/logic.md)
1. ข้อมูลอ้างอิง = แท็บ List / STD.Time:โอนคลัง / STD.Time:สถานี / STD.Time:B100 ของชีต Planning
   ดึงมาเก็บในตาราง tms_store (เก่าเกิน 12 ชม. ดึงใหม่ให้เอง หรือกด ↻)
2. ZOILE12 / ZOILE30 (ไฟล์จาก SAP) + ตารางจัดส่งงานปั๊ม: อัพไฟล์ในเว็บเท่านั้น = แทนของเดิมทุกครั้ง
   (ชีตเดิมวางต่อท้าย ลืมล้างแล้วยอดเบิ้ล) / Got 2026-12-22: ไม่ดึง ZOILE จากชีต Planning แล้ว
   ทุกครั้งที่อัพ เก็บข้อมูลทั้งไฟล์ลงชีต TMS_STORE_SHEET_ID (แท็บละชนิดไฟล์ + แท็บประวัติอัพไฟล์)
3. สร้างแผน
   - โอนคลัง = ZOILE12 + ZOILE30 (แท็บซ่อน "โอนคลัง" + loadTransferData)
   - ปั๊ม (สถานี) = ตารางงานปั๊ม: แยกปลายทางที่คั่นด้วย + เป็นจุดส่ง แล้วหารหัสสถานีจาก List ให้เอง
     (ในชีตเดิมทีมต้องพิมพ์ ลำดับเที่ยว / ลำดับปลายทาง / รหัสปลายทาง เอง) + loadStationData
   - B100 = ชีต Data_All ตามวันที่โหลด (แท็บซ่อน "B100" + loadB100Data)
4. ไฟล์ Excel 27 คอลัมน์ ชื่อเดิม yyyy-MM-dd_งานขนส่ง..._รอบN.xlsx (ส่งต่อเข้าแท็บอัพงานได้เลย)
   + แผน TMS (waypoint) + ไฟล์ Depot_dd-MM-yyyy_HH-mm.xlsx (TMS.gs)
เห็นได้เฉพาะยูสใน TMS_USERS (ค่าเริ่มต้น Got)
"""
import io
import re
from datetime import date, datetime, time as dtime, timedelta
from urllib.parse import quote

from psycopg.types.json import Jsonb

from . import config, db
from .jobs import _date as any_date
from .ods import is_ods, ods_to_xlsx
from .jobs import _decode, _hnorm, plate_norm
from .service import TZ, AppError, column_letter, now_, str_, validate_date
from .sheets import Sheets, SheetsError

KINDS = ("transfer", "station", "b100")
TYPE = {"transfer": "โอนคลัง", "station": "สถานี", "b100": "B100"}
FILE_LABEL = {"transfer": "งานขนส่งโอนคลัง", "station": "งานขนส่งสถานี", "b100": "งานขนส่งB100"}
# ชื่อผลิตภัณฑ์ใน ZOILE30 (Material Desc) -> 6 คอลัมน์ DIESEL ... ULG ในไฟล์
PRODUCTS = ["PT MAX DIESEL", "PT MAX DIESEL B20", "PT MAX GASOHOL E20", "PT MAX GASOHOL 91", "PT MAX GASOHOL 95", "PT MAX ULG"]
HEADERS = ["ประเภทงาน", "รอบงาน", "Reference No.", "วันที่เวลาโหลด (Planned)", "ต้นทาง", "วันที่เวลาจัดส่ง (Planned)",
           "ลำดับปลายทาง", "รหัสปลายทาง", "ปลายทาง", "คลังรับผิดชอบ", "เบอร์รถ", "ทะเบียนหัว", "ทะเบียนหาง",
           "ชื่อพขร. 1", "ชื่อพขร. 2", "รหัสพขร. 1", "รหัสพขร. 2", "เบอร์โทรพขร. 1", "เบอร์โทรพขร. 2", "จำนวนพขร.",
           "DIESEL", "DIESEL B20", "GASOHOL E20", "GASOHOL 91", "GASOHOL 95", "ULG", "รวมยอดขน"]
DEPOT_HEADERS = ["TripName", "LicenseNo", "DriverName", "Sequence", "WaypointCode", "WaypointName",
                 "PlanArrivalDate", "PlanArrivalTime", "PlanDepartureDate", "PlanDepartureTime"]
NEXT_DROP_MIN = 2 * 60 + 45      # ปลายทางถัดไป = เวลาส่งจุดก่อน + 2:45 (สูตร G5+TIME(2,45,0))
REF_MAX_AGE_MIN = 30             # ดึง List / STD.Time ใหม่เมื่อเก่ากว่า 30 นาที (ให้เห็นคอลัมน์ / เวลามาตรฐานที่เพิ่งแก้)
REF_VER = 2                      # เปลี่ยนรูปแบบข้อมูลอ้างอิง = ดึงใหม่ทันที
# Got 2026-12-23: เช็คเวลาถึงจุดแรกที่ตั้งไว้ (ตารางงานโอน / ตารางปั๊ม) กับ โหลด + STD / ไม่ตรง = เตือน + ให้กดเลือกว่าใช้เวลาไหน
STD_TOL_MIN = 10                 # ต่างไม่เกิน 10 นาที = ถือว่าตรง (STD มีเศษชั่วโมง เช่น 28.48 ชม.)
STD_T_TAB, STD_S_TAB, STD_S_TIME = "STD.Time:โอนคลัง", "STD.Time:สถานี", "AT"
STD_T_NEED = (("nd", "B", "จำนวนคนที่เดินทาง"), ("origin", "C", "ต้นทาง"), ("dest", "D", "ปลายทาง"),
              ("hrs", "Q", "เวลาเดินทางถึงปลายทาง(ชม.)"))
FLEET_SR_DEST = "PTG-ขนส่งศรีราชา"  # สูตร D ของงานสถานี: ปลายทางนี้ใช้ 4 ตัวท้ายของรหัส แบบตรงตัว
DEFAULT_TIME = "08:00"
MAX_UPLOAD = 3 * 1024 * 1024     # ไฟล์รวมต่อครั้ง (ส่งแบบ base64 ต้องไม่เกินที่ Vercel รับ ~4.5 MB)
MAX_ROWS_OUT = 3000
EPOCH = datetime(1899, 12, 30)
# TMS.gs: ระยะห่างระหว่างจุด / จุดจบงาน / เวลาอยู่ที่ปลายทาง (งานสถานี)
GAP_MIN, FINAL_GAP_MIN, FINAL_DUR_MIN, DEST_DUR_MIN, RULE_DUR_MIN = 2, 2, 5, 60, 60
FINAL_NAME = "จุดจบงาน"
TITLE_RE = re.compile(r"^\s*(นางสาว|นาง|นาย|น\.\s*ส\.|ว่าที่\s*ร\.\s*ต\.|mrs\.?|mr\.?|ms\.?|miss)\s*", re.I)


# ===================== สิทธิ์ =====================
def allowed(user):
    u = " ".join(str_(user).split()).casefold()
    return bool(u) and u in config.tms_users()


def _guard(user):
    if not allowed(user):
        raise AppError("แท็บ TMS เปิดได้เฉพาะยูสที่ได้รับสิทธิ์")


# ===================== ตัวช่วย =====================
def _t(v):
    """ค่าในเซลล์ -> ข้อความ (11000367.0 -> "11000367", ช่องว่างซ้อน -> 1 ช่อง)"""
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else str(v)
    if isinstance(v, int):
        return str(v)
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M")
    return re.sub(r"\s+", " ", str(v).replace("\xa0", " ")).strip()


def _k(v):
    """คีย์ค้นหาแบบ XLOOKUP ของชีต (ตรงตัว ไม่สนตัวเล็ก/ใหญ่)"""
    return _t(v).casefold()


def strip_title(s):
    s = _t(s)
    r = TITLE_RE.sub("", s, count=1).strip()
    return r or s


def _nk(v):
    """คีย์ชื่อคนแบบยืดหยุ่น: ตัดคำนำหน้า + ช่องว่างทั้งหมด"""
    return re.sub(r"\s+", "", strip_title(v)).casefold()


def _num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = _t(v).replace(",", "")
    try:
        return float(s) if s else None
    except ValueError:
        return None


def _at(r, i):
    return r[i] if i < len(r) else None


def _col(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1


def _sortkey(v):
    """เรียงแบบ SORT ของชีต: ตัวเลขก่อน แล้วค่อยข้อความ"""
    n = _num(v)
    return (0, n, "") if n is not None and re.fullmatch(r"[\d.,\s]+", _t(v)) else (1, 0, _k(v))


def _fmt(dt):
    return dt.strftime("%Y-%m-%d %H:%M") if dt else ""


def _pdt(s):
    """"YYYY-MM-DD HH:MM" -> datetime หรือ None"""
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})[ T](\d{1,2}):(\d{2})", str_(s))
    if not m:
        return None
    try:
        return datetime(int(m[1]), int(m[2]), int(m[3]), int(m[4]), int(m[5]))
    except ValueError:
        return None


def _hm(s):
    """เวลา "8:00" / "08:00" / "0800" -> "08:00" ("" = อ่านไม่ได้)"""
    m = re.match(r"^\s*(\d{1,2})\s*[:.]?\s*(\d{2})\s*$", str_(s))
    if not m or int(m[1]) > 23 or int(m[2]) > 59:
        return ""
    return f"{int(m[1]):02d}:{m[2]}"


def _combine(d, hm):
    h, m = (hm or DEFAULT_TIME).split(":")
    y, mo, dd = map(int, d.split("-"))
    return datetime(y, mo, dd, int(h), int(m))


def _plus(dt, days):
    """เวลา + จำนวนวัน (เศษของวันจากชีต) ปัดเป็นนาที (0.7916666 วัน = 19:00 ไม่ใช่ 18:59)"""
    return dt + timedelta(minutes=round(days * 1440))


def _serial(dt):
    return (dt - EPOCH).days if isinstance(dt, datetime) else (dt - EPOCH.date()).days


def parse_when(v, d, after=None):
    """เวลาในตารางงานปั๊ม -> datetime
    รับ "21/12/2026 17:00" / "21/12/2569 3:10" / เลขวันที่ของชีต / "17:00" (ใช้วันที่ d ถ้าก่อน after = วันถัดไป)"""
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.replace(second=0, microsecond=0)
    if isinstance(v, dtime):            # เซลล์เวลาอย่างเดียวในไฟล์ Excel
        v = v.strftime("%H:%M")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 30000 <= v < 80000:
            return _plus(EPOCH, float(v))
        return None
    s = _t(v)
    m = re.match(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})(?:\s+|\s*,\s*)(\d{1,2})[:.](\d{2})", s)
    if m:
        y = int(m[3])
        y = y + 2000 if y < 100 else y - 543 if y > 2400 else y
        try:
            return datetime(y, int(m[2]), int(m[1]), int(m[4]), int(m[5]))
        except ValueError:
            return None
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})[ T](\d{1,2}):(\d{2})", s)
    if m:
        try:
            return datetime(int(m[1]), int(m[2]), int(m[3]), int(m[4]), int(m[5]))
        except ValueError:
            return None
    hm = _hm(s[:5]) if re.match(r"^\d{1,2}[:.]\d{2}(?::\d{2})?$", s) else ""
    if hm:
        dt = _combine(d, hm)
        if after and dt < after:
            dt += timedelta(days=1)
        return dt
    return None


def split_names(driver):
    """Driver name ใน ZOILE30 "นายก ข/นายค ง" -> ("ก ข", "ค ง")  ตัดคำนำหน้าให้ (ชีตเดิมตัด 3 ตัวอักษรตายตัว)"""
    parts = [strip_title(x) for x in _t(driver).split("/")]
    parts = [x for x in parts if x]
    return (parts[0] if parts else "", parts[1] if len(parts) > 1 else "")


def vno_from_name(s):
    """เบอร์รถจากชื่อรถใน SAP: "PTGLG-T0640(FLEET)กท700-3210/..." -> "640" (3 ตัวก่อนวงเล็บ เหมือน MID(P,FIND("(")-3,3))"""
    s = _t(s)
    i = s.find("(")
    if i < 3:
        return ""
    x = s[i - 3:i]
    return str(int(x)) if x.isdigit() else ""


def car_key(v):
    """normCarKey_ ใน TMS.gs"""
    return re.sub(r"[\s.]", "", _t(v)).upper()


def _pidx(mat):
    k = _k(mat)
    for i, p in enumerate(PRODUCTS):
        if k == p.casefold():
            return i
    return None


def _iss(row, field, msg, level="bad"):
    old = row["iss"].get(field)
    if old and old[0] == "bad" and level != "bad":
        return
    row["iss"][field] = [level, (old[1] + " · " if old else "") + msg]


# ===================== ข้อมูลอ้างอิง (ชีต Planning) =====================
def parse_ref(list_rows, std_tr, std_st_codes, std_st_vals, std_b, tcol=None):
    """แท็บต่างๆ ของชีต Planning -> ตารางค้นหา (ตำแหน่งคอลัมน์ตายตัวตามสูตรในชีต)
    list_rows = List!A1:AQ (แสดงผล) · std_* = ค่าดิบ (เวลาเป็นเศษของวัน)
    tcol = คอลัมน์ของ STD.Time:โอนคลัง ที่หาจากชื่อหัว (ไม่ส่ง = B / C / D / Q ตามเดิม)"""
    tcol = tcol or {f: _col(x) for f, x, _ in STD_T_NEED}
    c = {x: _col(x) for x in ("C", "D", "E", "F", "G", "H", "I", "J", "K", "N", "O", "P", "X", "Y", "Z", "AA",
                             "AC", "AD", "AE", "AG", "AH", "AK", "AL", "AN", "AO", "AP", "AQ")}
    g = lambda r, x: _t(_at(r, c[x]))  # noqa: E731
    ref = {"v": REF_VER, "vendor": {}, "area": {}, "origin": {}, "zcode": {}, "dest": {}, "byname": {}, "byname2": {}, "depotOf": {},
           "people": {}, "peopleN": {}, "plate": {}, "short": {}, "lic": {}, "rules": {}, "g30": "",
           "stdT": {}, "stdS": {}, "stdB": {}}
    for i, r in enumerate(list_rows[1:], start=2):
        if g(r, "C"):
            ref["vendor"].setdefault(_k(g(r, "C")), g(r, "D"))          # เลข Vendor -> ตั๋ว
        if g(r, "F"):
            ref["area"].setdefault(_k(g(r, "F")), g(r, "E"))            # รหัสต้นทาง (3 ตัวแรกของ Route) -> พื้นที่
            ref["origin"].setdefault(_k(g(r, "F")), g(r, "G"))          # -> ต้นทาง
        if g(r, "H"):
            ref["zcode"].setdefault(_k(g(r, "H")), g(r, "I"))           # Ship to -> รหัส Z
        if g(r, "J"):
            ref["depotOf"].setdefault(_k(g(r, "J")), g(r, "K"))         # คลังปลายทาง -> คลังรับผิดชอบ (B100)
        if g(r, "N"):
            ref["dest"].setdefault(_k(g(r, "N")), [g(r, "O"), g(r, "P")])
            if g(r, "O"):
                ref["byname"].setdefault(_k(g(r, "O")), []).append([g(r, "N"), g(r, "P")])
                ref["byname2"].setdefault(re.sub(r"\s+", "", _k(g(r, "O"))), []).append([g(r, "N"), g(r, "P")])
        if g(r, "X"):
            ref["people"].setdefault(_k(g(r, "X")), [g(r, "Y"), g(r, "Z")])
            ref["peopleN"].setdefault(_nk(g(r, "X")), [g(r, "Y"), g(r, "Z")])
        if g(r, "AC"):
            ref["plate"].setdefault(_k(g(r, "AC")), [g(r, "AD"), g(r, "AE")])
        if g(r, "AG"):
            ref["short"].setdefault(_k(g(r, "AG")), g(r, "AH"))
        if g(r, "AK") and g(r, "AL"):
            ref["lic"][car_key(g(r, "AK"))] = g(r, "AL")                  # TMS.gs ใช้ Map.set = แถวล่างทับแถวบน
        seq = _num(g(r, "AN"))
        if g(r, "AO") and seq is not None and g(r, "AP"):
            dur = _num(g(r, "AQ"))
            ref["rules"][f"{_k(g(r, 'AO'))}|{int(seq)}"] = [g(r, "AP"), int(dur) if dur and dur > 0 else RULE_DUR_MIN]
        if i == 30:
            ref["g30"] = g(r, "G")                                       # ต้นทาง B100 = List!G30 (PPPGreen)
    ref["g30"] = ref["g30"] or "PPPGreen"
    # Got 2026-12-23: งานโอนใช้ STD.Time:โอนคลัง จำนวนคนขับ (B) + ต้นทาง (C) + ปลายทาง (D) -> ชั่วโมงใน Q
    # (เลิกใช้ R "ชม.:นาที" เพราะเกิน 24 ชม. แสดงวนรอบ เช่น ลำปาง 28.48 ชม. = "04:28")
    for r in std_tr[1:]:
        nd, org, dst = _num(_at(r, tcol["nd"])), _t(_at(r, tcol["origin"])), _t(_at(r, tcol["dest"]))
        q = _num(_at(r, tcol["hrs"]))
        if nd is not None and org and dst and q is not None:
            ref["stdT"].setdefault(_std_tkey(int(nd), org, dst), q / 24)
    heads = [_k(x) for x in (std_st_vals[0] if std_st_vals else [])]
    for i, code in enumerate(std_st_codes[1:], start=1):                # B PlantCode / AT:AV TOP NK LLK
        k = _k(_at(code, 0))
        if not k or k in ref["stdS"]:
            continue
        vals = std_st_vals[i] if i < len(std_st_vals) else []
        m = {h: _num(_at(vals, j)) for j, h in enumerate(heads) if h and _num(_at(vals, j)) is not None}
        if m:
            ref["stdS"][k] = m
    for r in std_b[1:]:                                                  # B ปลายทาง / H ชม. / W เวลา (วัน)
        if _t(_at(r, 1)):
            w, h = _num(_at(r, 22)), _num(_at(r, 7))
            days = w if w is not None else (h / 24 if h is not None else None)
            if days is not None:
                ref["stdB"].setdefault(_k(_at(r, 1)), days)
    ref["counts"] = {"dest": len(ref["dest"]), "people": len(ref["people"]), "plates": len(ref["plate"]),
                     "rules": len(ref["rules"]), "stdT": len(ref["stdT"]), "stdS": len(ref["stdS"]), "stdB": len(ref["stdB"])}
    return ref


def _sheet_err(e, what):
    msg = str(e)
    if "(403)" in msg or "(404)" in msg:
        return AppError(f"อ่าน{what}ไม่ได้: บัญชีบริการยังไม่มีสิทธิ์ดูชีตนี้ — เปิดชีต > แชร์ > ใส่อีเมล "
                        f"{config.service_account_email() or 'ของบัญชีบริการ'} แล้วเลือก \"ผู้มีสิทธิ์อ่าน\" (Viewer)")
    return AppError(f"อ่าน{what}ไม่ได้: {msg}")


def _plan_sheet(sh=None):
    try:
        return sh or Sheets(config.PLAN_SHEET_ID)
    except SheetsError as e:
        raise _sheet_err(e, "ชีต Planning")


def reload_ref(user, sh=None):
    """ดึง List / STD.Time ทั้ง 3 แท็บจากชีต Planning มาเก็บใหม่"""
    _guard(user)
    sh = _plan_sheet(sh)
    a1 = Sheets.a1
    try:
        lst, htr, hst = sh.batch_get([a1("List", "A1:AQ"), a1(STD_T_TAB, "1:1"), a1(STD_S_TAB, "1:1")], "FORMATTED_VALUE")
        htr, hst = _head_row(htr), _head_row(hst)
        heads = {STD_T_TAB: htr, STD_S_TAB: hst}
        base, _ = _load("stdhead")
        if not base:            # ครั้งแรก = หัวคอลัมน์ตอนนี้เป็นชุดเทียบ
            _save("stdhead", heads, {}, user)
            base = heads
        msgs = []       # Got 2026-12-23 "ถ้า มีคอลัมอะไรเปลี่ยนไปให้แจ้งเตือนด้วย": หาคอลัมน์จากชื่อหัว ย้าย / หาไม่เจอ = เตือน
        tcol = _locate_cols(htr, STD_T_NEED, STD_T_TAB, msgs, base.get(STD_T_TAB))
        scode = _locate_cols(hst, (("code", "B", "PlantCode"),), STD_S_TAB, msgs, base.get(STD_S_TAB))["code"]
        stime = _locate_triple(hst, msgs, base.get(STD_S_TAB))
        last = column_letter(max(tcol.values()) + 1)
        tr, stc, stv, b1 = sh.batch_get([a1(STD_T_TAB, f"A1:{last}"), a1(STD_S_TAB, f"{column_letter(scode + 1)}1:{column_letter(scode + 1)}"),
                                         a1(STD_S_TAB, f"{column_letter(stime + 1)}1:{column_letter(stime + 3)}"),
                                         a1("STD.Time:B100", "A1:W")], "UNFORMATTED_VALUE")
    except SheetsError as e:
        raise _sheet_err(e, "ชีต Planning (List / STD.Time)")
    ref = parse_ref(lst, tr, stc, stv, b1, tcol)
    if not ref["dest"]:
        raise AppError("แท็บ List ในชีต Planning ไม่มีรหัสปลายทาง (คอลัมน์ N) — ตรวจว่าชีตยังเป็นรูปแบบเดิม")
    ref["stdCols"], ref["stdHead"], ref["stdDiff"] = msgs, heads, _head_diff(base, heads)
    _save("ref", ref, ref["counts"], user)
    return state(user)


def std_ack(user, sh=None):
    """ปุ่ม "รับทราบ" ในกล่องเตือนหัวคอลัมน์ STD เปลี่ยน: ใช้หัวคอลัมน์ชุดปัจจุบันเป็นชุดเทียบใหม่ แล้วดึงข้อมูลอ้างอิงใหม่"""
    _guard(user)
    ref, _ = _load("ref")
    if not ref or not ref.get("stdHead"):
        raise AppError("ยังไม่มีข้อมูลอ้างอิง — กดดึงข้อมูลอ้างอิงใหม่ก่อน")
    _save("stdhead", ref["stdHead"], {}, user)
    return reload_ref(user, sh)


def _head_row(rows):
    r = [re.sub(r"\s+", " ", _t(x)).strip() for x in (rows[0] if rows else [])]
    while r and not r[-1]:
        r.pop()
    return r


def _hn(x):
    return re.sub(r"\s+", "", _t(x)).casefold()


def _locate_cols(head, need, tab, msgs, base=None):
    """หาคอลัมน์จากชื่อหัว: อยู่ที่เดิม = ใช้เลย / ย้ายไป = ใช้ที่ใหม่ + เตือน / ไม่เจอ = ใช้ที่เดิม + เตือน
    ที่เดิม = ตำแหน่งในหัวคอลัมน์ชุดที่รับทราบไว้ (base) ไม่มี = ตำแหน่งตามสูตรเดิมของชีต"""
    hn, bn = [_hn(x) for x in head], [_hn(x) for x in base or []]
    col = {}
    for f, letter, name in need:
        j = bn.index(_hn(name)) if _hn(name) in bn else _col(letter)
        letter = column_letter(j + 1)
        if _at(hn, j) == _hn(name):
            col[f] = j
            continue
        hits = [i for i, x in enumerate(hn) if x == _hn(name)]
        if len(hits) == 1:
            col[f] = hits[0]
            msgs.append(f"แท็บ {tab}: คอลัมน์ \"{name}\" ย้ายจาก {letter} ไป {column_letter(hits[0] + 1)} "
                        "— ระบบอ่านจากคอลัมน์ใหม่ให้แล้ว (เช็คว่าถูกต้อง)")
        else:
            col[f] = j
            now = _at(head, j) or "ว่าง"
            msgs.append(f"แท็บ {tab}: ไม่พบหัวคอลัมน์ \"{name}\" (เดิมอยู่ {letter} ตอนนี้ {letter} คือ \"{now}\") "
                        f"— ยังอ่านคอลัมน์ {letter} ตามเดิม เวลามาตรฐานอาจผิด ให้เช็คแท็บนี้ในชีต Planning")
    return col


def _triples(head):
    hn = [_hn(x) for x in head or []]
    return [i for i in range(len(hn) - 2) if hn[i:i + 3] == ["top", "nk", "llk"]]


def _locate_triple(head, msgs, base=None):
    """STD.Time:สถานี เวลาแบบ ชม.:นาที = หัว TOP / NK / LLK ชุดขวาสุด (ชุดซ้ายเป็นนาที) ปกติอยู่ AT:AV"""
    bt = _triples(base)
    j = bt[-1] if bt else _col(STD_S_TIME)
    at = f"{column_letter(j + 1)}:{column_letter(j + 3)}"
    hits = _triples(head)
    if hits and j == hits[-1]:
        return j
    if hits:
        msgs.append(f"แท็บ {STD_S_TAB}: คอลัมน์เวลา TOP / NK / LLK ย้ายจาก {at} ไป "
                    f"{column_letter(hits[-1] + 1)}:{column_letter(hits[-1] + 3)} — ระบบอ่านจากคอลัมน์ใหม่ให้แล้ว (เช็คว่าถูกต้อง)")
        return hits[-1]
    msgs.append(f"แท็บ {STD_S_TAB}: ไม่พบหัวคอลัมน์ TOP / NK / LLK (เดิมอยู่ {at}) — ยังอ่าน {at} ตามเดิม "
                "เวลามาตรฐานงานปั๊มอาจผิด ให้เช็คแท็บนี้ในชีต Planning")
    return j


def _head_diff(old, new):
    """หัวคอลัมน์แท็บ STD เทียบกับชุดที่รับทราบไว้ -> ข้อความ เพิ่ม / ลบ / เปลี่ยนชื่อ (แท็บละไม่เกิน 8 ข้อ)"""
    import difflib
    out = []
    for tab, b in (new or {}).items():
        a = (old or {}).get(tab) or []
        if a == b:
            continue
        msg = []
        for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
            if op == "insert":
                msg += [f"เพิ่มคอลัมน์ {column_letter(j + 1)} \"{b[j] or 'ว่าง'}\"" for j in range(j1, j2)]
            elif op == "delete":
                msg += [f"ลบคอลัมน์ \"{a[i] or 'ว่าง'}\" (เดิม {column_letter(i + 1)})" for i in range(i1, i2)]
            elif op == "replace":
                for k in range(max(i2 - i1, j2 - j1)):
                    i, j = i1 + k, j1 + k
                    if i < i2 and j < j2:
                        msg.append(f"หัว {column_letter(j + 1)} เปลี่ยนจาก \"{a[i] or 'ว่าง'}\" เป็น \"{b[j] or 'ว่าง'}\"")
                    elif j < j2:
                        msg.append(f"เพิ่มคอลัมน์ {column_letter(j + 1)} \"{b[j] or 'ว่าง'}\"")
                    else:
                        msg.append(f"ลบคอลัมน์ \"{a[i] or 'ว่าง'}\" (เดิม {column_letter(i + 1)})")
        more = f" และอีก {len(msg) - 8} จุด" if len(msg) > 8 else ""
        out.append(f"แท็บ {tab}: " + " · ".join(msg[:8]) + more)
    return out


def _save(k, data, info, user):
    db.execute("insert into tms_store (k, at, by, info, data) values (%s,%s,%s,%s,%s) "
               "on conflict (k) do update set at=excluded.at, by=excluded.by, info=excluded.info, data=excluded.data",
               (k, now_(), user, Jsonb(info), Jsonb(data)))


def _load(k):
    r = db.one("select at, data from tms_store where k=%s", (k,))
    return (r["data"], str_(r["at"])) if r else (None, "")


def _age_min(at):
    try:
        t = datetime.strptime(str_(at)[:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=TZ)
    except ValueError:
        return 10 ** 6
    return max(0, int((datetime.now(TZ) - t).total_seconds() // 60))


def _ref_for_build(user, sh, notes):
    ref, at = _load("ref")
    if ref is None or _age_min(at) > REF_MAX_AGE_MIN or ref.get("v") != REF_VER:
        try:
            reload_ref(user, sh)
            ref, at = _load("ref")
        except AppError as e:
            if ref is None:
                raise
            notes.append(f"ดึงข้อมูลอ้างอิงใหม่ไม่ได้ ใช้ของเดิม ({at[:16]}) — รหัสปั๊ม / เวลามาตรฐานที่เพิ่งเพิ่มในชีต Planning "
                         f"จะยังไม่ถูกใช้: {e}")
    return ref


# ===================== ZOILE12 / ZOILE30 =====================
Z12_COLS = {"ship": "SHIPMENTNO", "vendor": "VENDOR", "vname": "VEHICLENAME"}
Z30_COLS = {"ship": "SHIPMENTNO", "veh": "VEHICLE", "vdesc": "VEHICLEDESCRIPTION", "driver": "DRIVERNAME",
            "route": "ROUTE", "ref": "REFERENCE", "shipto": "SHIPTO", "mat": "MATERIALDESC", "qty": "DELIVERYQTY",
            "deliv": "DELIVERY", "item": "DELIVERYITEM", "pdate": "PLANNEDLOADSTARTDATE"}
Z30_ORDER = list(Z30_COLS)          # แถวที่เก็บ: [ship, veh, vdesc, driver, route, ref, shipto, mat, qty, deliv, item, pdate]
ZI = {k: i for i, k in enumerate(Z30_ORDER)}


def parse_zoile_rows(rows):
    """แถวจากไฟล์ / แท็บ ZOILE -> ("z12" | "z30" | None, แถวย่อ)  หาแถวหัวตารางจากชื่อหัว (15 แถวแรก)"""
    for i, r in enumerate(rows[:15]):
        h = [_hnorm(x) for x in r]
        pos = {}
        for j, x in enumerate(h):
            if x and x not in pos:
                pos[x] = j
        if all(x in pos for x in ("SHIPMENTNO", "REFERENCE", "MATERIALDESC", "DELIVERYQTY")):
            kind, cols, order = "z30", Z30_COLS, Z30_ORDER
        elif all(x in pos for x in ("SHIPMENTNO", "VEHICLENAME", "VENDOR")):
            kind, cols, order = "z12", Z12_COLS, list(Z12_COLS)
        else:
            continue
        out = []
        for r2 in rows[i + 1:]:
            r2 = list(r2)
            vals = []
            for k in order:
                j = pos.get(cols[k])
                v = _at(r2, j) if j is not None else None
                vals.append(_num(v) or 0 if k == "qty" else any_date(v) if k == "pdate" else _t(v))
            if not vals[0] or _hnorm(vals[0]) == "SHIPMENTNO":
                continue    # แถวว่าง / หัวตารางซ้ำ
            out.append(vals)
        return kind, out
    return None, None


def parse_zoile_xlsx(raw):
    """-> (ชนิด, แถวย่อ, แถวทั้งหมดของแผ่นงานนั้นตามไฟล์ ไว้เก็บลงชีต)"""
    from openpyxl import load_workbook
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception:  # noqa: BLE001
        raise AppError("ไม่ใช่ไฟล์ Excel (.xlsx) หรือไฟล์เสีย")
    try:
        for ws in wb.worksheets:
            full = [list(r) for r in ws.iter_rows(values_only=True)]
            kind, rows = parse_zoile_rows(full)
            if kind:
                return kind, rows, full
        return None, None, None
    finally:
        wb.close()


def _dedupe(rows):
    seen, out = set(), []
    for r in rows:
        t = tuple(r)
        if t not in seen:
            seen.add(t)
            out.append(r)
    return out


def _zinfo(kind, rows, names, src):
    info = {"n": len(rows), "files": names[:10], "src": src}
    if kind == "z30":
        ds = sorted({r[ZI["pdate"]] for r in rows if r[ZI["pdate"]]})
        info["dates"] = [ds[0], ds[-1]] if ds else []
        info["refs"] = len({r[ZI["ref"]] for r in rows if r[ZI["ref"]]})
    else:
        info["ships"] = len({r[0] for r in rows})
    return info


def _store_zoile(user, found, names, src):
    for kind in ("z12", "z30"):
        if kind in found:
            rows = _dedupe(found[kind])
            _save(kind, rows, _zinfo(kind, rows, names.get(kind, []), src), user)


def upload_files(user, files, sh=None):
    """อัพไฟล์ ZOILE12 / ZOILE30 / ตารางจัดส่งงานปั๊ม (หลายไฟล์พร้อมกันได้ ระบบดูหัวตารางเองว่าเป็นไฟล์อะไร)
    -> แทนข้อมูลเดิมของชนิดนั้นทั้งหมด (ไม่วางต่อท้ายแบบชีตเดิม) แล้วเก็บข้อมูลทั้งไฟล์ลงชีตเก็บข้อมูล"""
    _guard(user)
    if not isinstance(files, list) or not files:
        raise AppError("ยังไม่ได้เลือกไฟล์")
    found, names, total, pumps, raws, scheds = {}, {}, 0, [], {}, []
    for f in files[:10]:
        name, raw = _decode(f)
        total += len(raw)
        if total > MAX_UPLOAD:
            raise AppError("ไฟล์รวมกันใหญ่เกิน 3 MB — อัพทีละไฟล์")
        if is_ods(raw):                # Got 2026-12-22 "ได้ทั้ง .ods และ .xlsx ด้วย" -> แปลงเป็น .xlsx แล้วอ่านแบบเดิม
            raw = ods_to_xlsx(raw)
        kind, rows, full = parse_zoile_xlsx(raw)
        if kind:
            found.setdefault(kind, []).extend(rows)
            names.setdefault(kind, []).append(name)
            raws.setdefault(kind, []).append((name, full))
            continue
        tinfo, titems, tfull = parse_tsched_xlsx(raw, name)
        if tinfo is not None:
            if not titems:
                raise AppError(f'ไฟล์ "{name}" (ตารางงานโอน) ไม่มีแถวรถ — เช็คว่าคอลัมน์เบอร์รถมีตัวเลข')
            scheds.append((tinfo, titems))
            raws.setdefault("tsched", []).append((name, tfull))
            continue
        info, trips, full = parse_pump_xlsx(raw, name)
        if info is None:
            raise AppError(f'ไฟล์ "{name}" ไม่ใช่ ZOILE12 / ZOILE30 / ตารางจัดส่งงานปั๊ม / ตารางงานโอน '
                           "(ไม่พบหัวตาราง Shipment No. + Reference หรือ ลำดับ + เวลาถึงปั๊ม + ปลายทาง + เบอร์รถ "
                           "หรือ ถึงจุดโหลด + ถึงปลายทาง + เบอร์รถ + ปลายทาง)")
        if not trips:
            raise AppError(f'ไฟล์ "{name}" ไม่มีแถวงานที่มีปลายทาง')
        pumps.append((info, trips))
        raws.setdefault("pump", []).append((name, full))
    pump = _merge_pumps(pumps) if pumps else None
    _store_zoile(user, found, names, "ไฟล์")
    if pump:
        _save("pump", pump[1], pump[0], user)
    tsched = _merge_tsched(scheds) if scheds else None
    if tsched:
        _save("tsched", tsched[1], tsched[0], user)
    st = state(user)
    st["archive"] = archive_uploads(user, raws, found, pump, sh, tsched)
    return st


upload_zoile = upload_files


def _merge_pumps(pumps):
    """ตารางปั๊มหลายไฟล์ (Got 2026-12-22 "เลือกไฟล์ได้หลายไฟล์") -> เก็บรวมเป็นชุดเดียว
    - วันที่ + รอบเดียวกัน (เช่น แยกไฟล์ตามคลัง) = เที่ยวต่อกันตามลำดับไฟล์
    - คนละวัน / คนละรอบ (Got 2026-12-23 "ของงานปั๊มให้มีแบบนี้ด้วย") = เก็บไว้ทุกไฟล์ แล้วเลือกวันที่ + รอบตอนกดสร้าง
    ทุกเที่ยวจำวันที่ (pd) / รอบ (pr) ของไฟล์ตัวเอง · ไฟล์ที่ 2 ขึ้นไปมี f = ลำดับไฟล์ (คีย์ไม่ซ้ำกัน)"""
    info = dict(pumps[0][0])
    trips, sets = [], {}
    for n, (i, ts) in enumerate(pumps):
        tag = {"pd": i["date"], "pr": i["round"], **({"f": n + 1} if n else {})}
        trips.extend({**t, **tag} for t in ts)
        k = (i["date"], i["round"])
        st = sets.setdefault(k, {"date": i["date"], "round": i["round"], "roundFound": False, "trips": 0, "drops": 0,
                                 "vno": set(), "files": [], "nodest": []})
        st["roundFound"] = st["roundFound"] or bool(i["roundFound"])
        st["trips"] += len(ts)
        st["drops"] += sum(len(t["dests"]) for t in ts)
        st["vno"].update(t["vno"] for t in ts if t["vno"])
        st["files"].append(i["name"])
        st["nodest"].extend(i["nodest"])
    sets = sorted(sets.values(), key=lambda x: (x["date"], x["round"]))
    for st in sets:
        st["vehicles"] = len(st.pop("vno"))
        st["nodest"] = st["nodest"][:200]
    info.update(name=" + ".join(i["name"] for i, _ in pumps), files=[i["name"] for i, _ in pumps],
                date=sets[0]["date"], round=sets[0]["round"], roundFound=sets[0]["roundFound"],
                trips=len(trips), drops=sum(len(t["dests"]) for t in trips),
                vehicles=len({t["vno"] for t in trips if t["vno"]}), nodest=[v for st in sets for v in st["nodest"]][:200],
                sheet=", ".join(dict.fromkeys(i["sheet"] for i, _ in pumps)), sets=sets,
                perFile=[{"name": i["name"], "date": i["date"], "round": i["round"], "trips": len(ts)} for i, ts in pumps])
    return info, trips


def _pump_sets(info, n):
    """ชุดวันที่ + รอบ ของตารางปั๊มที่อัพไว้ (ข้อมูลเก่าก่อน 2026-12-23 ไม่มี sets = ชุดเดียวตามไฟล์)"""
    return info.get("sets") or [{"date": info.get("date", ""), "round": info.get("round", "1"),
                                 "roundFound": info.get("roundFound"), "trips": n, "drops": info.get("drops", 0),
                                 "vehicles": info.get("vehicles", 0), "files": info.get("files") or [info.get("name", "")],
                                 "nodest": info.get("nodest") or []}]


# ===================== เก็บไฟล์ที่อัพลงชีต =====================
ARCHIVE_TAB = {"z12": "ZOILE12", "z30": "ZOILE30", "pump": "ตารางปั๊ม", "tsched": "ตารางงานโอน"}
ARCHIVE_LOG = "ประวัติอัพไฟล์"
ARCHIVE_LOG_HEAD = ["เวลาอัพ", "ผู้อัพ", "ชนิดไฟล์", "ชื่อไฟล์", "จำนวนแถว", "วันที่โหลด", "รอบ", "แท็บที่เก็บ"]
ARCHIVE_CHUNK_CELLS = 40_000
ARCHIVE_MAX_CELLS = 500_000          # ชีตหนึ่งไฟล์รับได้ 10 ล้านช่อง / ไฟล์ ZOILE30 ปกติ ~2,500 แถว × 50 คอลัมน์


def _cellv(v):
    """ค่าจาก Excel -> ค่าที่เขียนลงชีต (RAW: ข้อความคงรูปเดิม เช่น 0000001122 ไม่หายเลข 0)"""
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%d/%m/%Y %H:%M:%S") if (v.hour, v.minute, v.second) != (0, 0, 0) else v.strftime("%d/%m/%Y")
    if isinstance(v, date):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, dtime):
        return v.strftime("%H:%M:%S")
    if isinstance(v, timedelta):
        m = int(v.total_seconds() // 60)
        return f"{m // 60:02d}:{m % 60:02d}"
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        return v
    return str(v)


def _table(full):
    """แถวทั้งไฟล์ -> ตารางสี่เหลี่ยม (ตัดแถว/คอลัมน์ว่างท้ายตาราง)"""
    rows = [[_cellv(v) for v in r] for r in full]
    while rows and not any(x != "" for x in rows[-1]):
        rows.pop()
    w = max((max((j + 1 for j, x in enumerate(r) if x != ""), default=0) for r in rows), default=0)
    return [(r + [""] * w)[:w] for r in rows], w


def _write_tab(sh, title, rows, w):
    """แทนข้อมูลทั้งแท็บ (ไม่มีแท็บ = สร้างใหม่) ขนาดตารางพอดีข้อมูล"""
    from .sheets import col_letter
    n, w = max(len(rows), 1), max(w, 1)
    p = sh.sheet_by_name(title)
    grid = {"rowCount": n + 1, "columnCount": w, "frozenRowCount": 0}
    if p is None:
        sh.batch_update([{"addSheet": {"properties": {"title": title, "gridProperties": grid}}}])
    else:
        g = p.get("gridProperties") or {}
        sh.clear(title, f"A1:{col_letter(max(g.get('columnCount') or 26, 1))}{max(g.get('rowCount') or 1000, 1)}")
        sh.batch_update([{"updateSheetProperties": {"properties": {"sheetId": p["sheetId"], "gridProperties": grid},
                                                    "fields": "gridProperties(rowCount,columnCount)"}}])
    sh.meta(refresh=True)
    step = max(1, ARCHIVE_CHUNK_CELLS // w)          # ส่งทีละก้อน (คำขอเดียวใหญ่เกินไป Google ตอบช้า/ปฏิเสธ)
    for i in range(0, len(rows), step):
        part = rows[i:i + step]
        sh.update_values([(Sheets.a1(title, f"A{i + 1}:{col_letter(w)}{i + len(part)}"), part)])


def archive_uploads(user, raws, found, pump, sh=None, tsched=None):
    """เก็บข้อมูลทั้งไฟล์ที่อัพลงชีตเก็บข้อมูล: แท็บ ZOILE12 / ZOILE30 / ตารางปั๊ม (อัพใหม่ = แทนของเดิม เหมือนในเว็บ)
    + ต่อท้ายแท็บ "ประวัติอัพไฟล์" / เขียนไม่ได้ = อัพในเว็บยังใช้ได้ แค่แจ้งเตือน"""
    sid = config.TMS_STORE_SHEET_ID
    if not raws or not sid:
        return None
    url = f"https://docs.google.com/spreadsheets/d/{sid}/edit"
    at = datetime.now(TZ).strftime("%d/%m/%Y %H:%M:%S")
    try:
        sh = sh or Sheets(sid)
        log, tabs = [], []
        for kind in ("z12", "z30", "pump", "tsched"):
            if kind not in raws:
                continue
            title = ARCHIVE_TAB[kind]
            table, w = [], 0
            for name, full in raws[kind]:
                t, tw = _table(full)
                if table:              # ไฟล์ชนิดเดียวกันหลายไฟล์: ต่อกัน ข้ามหัวกระดาษ + หัวตารางของไฟล์ถัดไป
                    hi = next((i for i, r in enumerate(t[:15]) if "SHIPMENTNO" in {_hnorm(x) for x in r}), None)
                    t = t[hi + 1:] if hi is not None else [[]] + t     # ตารางปั๊ม: ทั้งไฟล์ เว้น 1 แถวคั่น
                table.extend(t)
                w = max(w, tw)
            table = [(r + [""] * w)[:w] for r in table]
            if len(table) * max(w, 1) > ARCHIVE_MAX_CELLS:
                raise SheetsError(f"ไฟล์ {title} ใหญ่เกิน {ARCHIVE_MAX_CELLS:,} ช่อง")
            _write_tab(sh, title, table, w)
            tabs.append(title)
            if kind == "pump":
                info = pump[0]
                per = info.get("perFile") or []
                for n, (name, _) in enumerate(raws[kind]):
                    f = per[n] if n < len(per) else info
                    log.append([at, user, "ตารางจัดส่งงานปั๊ม", name, f["trips"], f["date"], f["round"], title])
            elif kind == "tsched":
                info = tsched[0]
                for name, _ in raws[kind]:
                    log.append([at, user, "ตารางงานโอน", name, info["n"], info["date"], "", title])
            else:
                rows = found.get(kind) or []
                ds = sorted({r[ZI["pdate"]] for r in rows if r[ZI["pdate"]]}) if kind == "z30" else []
                d = (ds[0] if ds[0] == ds[-1] else f"{ds[0]} ถึง {ds[-1]}") if ds else ""
                for name, _ in raws[kind]:
                    log.append([at, user, title, name, len(rows), d, "", title])
        sh.ensure_sheet(ARCHIVE_LOG, ARCHIVE_LOG_HEAD)
        sh.append(ARCHIVE_LOG, log)
        return {"ok": True, "tabs": tabs, "url": url}
    except (SheetsError, AppError) as e:
        return {"ok": False, "msg": _archive_msg(e), "url": url}


def _archive_msg(e):
    msg = str(e)
    if "(403)" in msg or "(404)" in msg:
        msg = (f"บัญชีบริการยังไม่มีสิทธิ์แก้ไขชีตเก็บข้อมูล — เปิดชีต > แชร์ > ใส่อีเมล "
               f"{config.service_account_email() or 'ของบัญชีบริการ'} แล้วเลือก \"เอดิเตอร์\" (Editor)")
    return msg


def archive_table(user, title, rows, kind, name, n, d="", rnd="", sh=None):
    """เก็บตาราง 1 แท็บลงชีต TMS (ลบของเก่าทั้งแท็บแล้วเขียนใหม่) + ต่อท้ายประวัติอัพไฟล์ / เขียนไม่ได้ = แค่แจ้งเตือน"""
    sid = config.TMS_STORE_SHEET_ID
    if not sid:
        return None
    url = f"https://docs.google.com/spreadsheets/d/{sid}/edit"
    try:
        sh = sh or Sheets(sid)
        table, w = _table(rows)
        if len(table) * max(w, 1) > ARCHIVE_MAX_CELLS:
            raise SheetsError(f"ไฟล์ {title} ใหญ่เกิน {ARCHIVE_MAX_CELLS:,} ช่อง")
        _write_tab(sh, title, table, w)
        sh.ensure_sheet(ARCHIVE_LOG, ARCHIVE_LOG_HEAD)
        sh.append(ARCHIVE_LOG, [[datetime.now(TZ).strftime("%d/%m/%Y %H:%M:%S"), user, kind, name, n, d, rnd, title]])
        return {"ok": True, "tabs": [title], "url": url}
    except (SheetsError, AppError) as e:
        return {"ok": False, "msg": _archive_msg(e), "url": url}


def pull_zoile(user, sh=None):
    """(ไม่มีปุ่มในหน้าเว็บแล้ว Got 2026-12-22) ดึงแท็บ ZOILE12 / ZOILE30 จากชีต Planning"""
    _guard(user)
    sh = _plan_sheet(sh)
    try:
        z12, z30 = sh.batch_get([Sheets.a1("ZOILE12", "A1:AJ"), Sheets.a1("ZOILE30", "A1:AW")], "FORMATTED_VALUE")
    except SheetsError as e:
        raise _sheet_err(e, "แท็บ ZOILE12 / ZOILE30")
    found, names = {}, {}
    for kind, rows, title in (("z12", z12, "ZOILE12"), ("z30", z30, "ZOILE30")):
        k, out = parse_zoile_rows(rows)
        found[kind] = out if k == kind else []
        names[kind] = ["แท็บ " + title]
    _store_zoile(user, found, names, "ชีต Planning")
    return state(user)


def state(user):
    _guard(user)
    rows = {r["k"]: r for r in db.query("select k, at, by, info from tms_store")}

    def meta(k):
        r = rows.get(k)
        return {"at": str_(r["at"])[:16], "by": r["by"], "ageMin": _age_min(r["at"]), **(r["info"] or {})} if r else None
    return {"ref": meta("ref"), "z12": meta("z12"), "z30": meta("z30"), "pump": meta("pump"), "tsched": meta("tsched"),
            "today": datetime.now(TZ).strftime("%Y-%m-%d"),
            "sheetUrl": f"https://docs.google.com/spreadsheets/d/{config.PLAN_SHEET_ID}/edit",
            "sa": config.service_account_email(), "heads": HEADERS,
            "storeUrl": f"https://docs.google.com/spreadsheets/d/{config.TMS_STORE_SHEET_ID}/edit" if config.TMS_STORE_SHEET_ID else ""}


# ===================== สร้างแผน =====================
def _row(kind, rnd, trip):
    return {"kind": kind, "type": TYPE[kind], "round": rnd, "trip": trip, "tripNo": 0, "ref": "", "load": "",
            "origin": "", "deliver": "", "seq": 1, "code": "", "dest": "", "depot": "", "vno": "", "head": "", "tail": "",
            "n1": "", "n2": "", "c1": "", "c2": "", "p1": "", "p2": "", "nd": "",
            "q": [None] * 6 if kind == "b100" else [0] * 6, "total": 0, "iss": {}}


def _person(ref, name):
    return ref["people"].get(_k(name)) or ref["peopleN"].get(_nk(name))


def _fill_vp(ref, row):
    """ทะเบียน (List AC:AE ตามเบอร์รถ) + รหัส / เบอร์โทร พขร. (List X:Z ตามชื่อ) + จำนวน พขร."""
    if row["vno"]:
        pl = ref["plate"].get(_k(row["vno"]))
        if pl:
            row["head"], row["tail"] = pl
        else:
            _iss(row, "head", f"ไม่พบเบอร์รถ {row['vno']} ในข้อมูลอัพงาน (List AC)", "warn")
    for i in (1, 2):
        nm = row[f"n{i}"]
        if not nm:
            continue
        p = _person(ref, nm)
        if p:
            row[f"c{i}"], row[f"p{i}"] = p
            if not p[0]:
                _iss(row, f"n{i}", "ชื่อนี้ไม่มีรหัสพนักงานในข้อมูลคน", "warn")
        else:
            _iss(row, f"n{i}", "ไม่พบชื่อในข้อมูลคน (ชีตเดิมจะขึ้น Check ที่รหัส)", "warn")
    row["nd"] = (1 if row["n1"] else 0) + (1 if row["n2"] else 0) if row["vno"] else ""
    if row["vno"] and not row["nd"]:
        _iss(row, "n1", "ไม่มีชื่อ พขร.", "warn")


def _zc(row, cat, field, msg, level="warn"):
    """Got 2026-12-23 "ถ้าใน Zoil30 กับ ตาราง ทั้งปั๊มทั้งโอน ไม่ตรงกันให้แจ้งเตือนมาหน่อย":
    เตือนที่แถว + เก็บไว้รวมในกล่องสรุป (cat: vehicle / dest / driver / missing = มีในตารางไม่มีใน ZOILE30 / extra = กลับกัน)"""
    _iss(row, field, msg, level)
    row.setdefault("zc", []).append([cat, msg])


def zc_collect(rows, extra=None):
    out = []
    for r in rows:
        for cat, msg in r.get("zc") or []:
            out.append({"cat": cat, "trip": r["trip"], "tripNo": r.get("tripNo"), "vno": r.get("vno") or "", "msg": msg})
    return out + list(extra or [])


def _sim(a, b):
    import difflib
    return difflib.SequenceMatcher(None, _nk(a), _nk(b)).ratio()


def _first_names(names):
    """ชื่อในตารางงานโอน "บัญญัติ + จักรพันธ์" / "153 โชคชัย 1" -> ["บัญญัติ", "จักรพันธ์"] / ["โชคชัย"]"""
    out = []
    for part in re.split(r"[+/,]", _t(names)):
        w = [x for x in re.sub(r"\d+", " ", part).split() if x not in ("คน", "ขับ")]
        if w:
            out.append(strip_title(w[0]))
    return out


def _std_tkey(nd, origin, dest):
    return f"{nd}|{_k(origin)}|{_k(dest)}"


def _std_days(ref, row):
    """เวลามาตรฐานจากจุดโหลดถึงจุดแรก -> (วัน | None, คำอธิบายที่มา, เหตุผลที่หาไม่เจอ)
    งานโอน: STD.Time:โอนคลัง คนขับ (B) + ต้นทาง (C) + คลังปลายทางชื่อย่อ (D, List AG -> AH) -> Q ชม.
    งานปั๊ม: STD.Time:สถานี รหัสปั๊ม (B) -> คอลัมน์ของต้นทาง TOP / NK / LLK (AT:AV)"""
    if row["kind"] == "transfer":
        short = ref["short"].get(_k(row["dest"]))
        nd = row.get("snd") or row.get("nd")         # ตารางงานโอน ("+" = 2 คน / "ชื่อ 1" = 1 คน) ก่อน แล้วค่อยนับชื่อใน ZOILE30
        if not short:
            return None, "", f"ไม่พบชื่อคลัง {row['dest'] or '-'} ในแท็บ List (คอลัมน์ AG) จึงหาเวลามาตรฐานไม่ได้"
        if not nd or not row.get("origin"):
            return None, "", ("ไม่มีจำนวน พขร." if not nd else "ไม่มีต้นทาง") + " จึงหาเวลามาตรฐานในแท็บ STD.Time:โอนคลัง ไม่ได้"
        days = ref["stdT"].get(_std_tkey(nd, row["origin"], short))
        what = f"ขับ {nd} คน{' (ตามตาราง)' if row.get('snd') else ''} · {row['origin']} → {short}"
        return days, what, "" if days is not None else \
            f"ไม่พบเวลามาตรฐานในแท็บ STD.Time:โอนคลัง (คนขับ {nd} · ต้นทาง {row['origin']} · ปลายทาง {short})"
    code, org = row.get("code"), row.get("origin")
    if not code or not org:
        return None, "", "ไม่มี" + ("รหัสปั๊ม" if not code else "ต้นทาง (มาจาก Reference ใน ZOILE30)") + " จึงหาเวลามาตรฐานไม่ได้"
    days = (ref["stdS"].get(_k(code)) or {}).get(_k(org))
    return days, f"{code} · ต้นทาง {org}", "" if days is not None else \
        f"ไม่พบเวลามาตรฐานในแท็บ STD.Time:สถานี (รหัส {code} คอลัมน์ {org})"


def _hhmm(minutes):
    m = int(round(abs(minutes)))
    return f"{m // 60}:{m % 60:02d}"


def check_std(rows, ref, choice=None):
    """Got 2026-12-23: เวลาถึงจุดแรกที่ตั้งไว้ (ตารางงานโอน / ตารางปั๊ม) เทียบ เวลาโหลด + STD
    ต่างเกิน STD_TOL_MIN = รายการให้เลือก "ใช้เวลาที่ตั้ง" / "ใช้ STD" (choice = {trip: "set" | "std"})
    ยังไม่เลือก = ใช้เวลาที่ตั้ง + เตือนเหลือง / เลือก STD = จุดแรกใช้ STD จุดถัดไป +2:45 ใหม่"""
    choice = choice if isinstance(choice, dict) else {}
    trips = {}
    for r in rows:
        trips.setdefault(r["trip"], []).append(r)
    items, nostd, ok = [], [], 0
    for trip, rs in trips.items():
        first = rs[0]
        if first.get("seq") == 1 and first["kind"] == "station" and not first.get("deliver") and _pdt(first["load"]):
            days, _, _ = _std_days(ref, first)       # ต้นทางเพิ่งได้จาก Reference ที่หาด้วยรหัสปลายทาง -> ใช้ STD ได้แล้ว
            if days is not None:
                prev = None
                for r in rs:
                    r["deliver"] = _fmt(_plus(_pdt(first["load"]), days) if prev is None else prev + timedelta(minutes=NEXT_DROP_MIN))
                    prev = _pdt(r["deliver"])
                    r["iss"].pop("deliver", None)
                first["dsrc"] = "STD"
            continue
        if first.get("seq") != 1 or first.get("dsrc") not in ("ตารางงานโอน", "ตารางงานปั๊ม"):
            continue                    # เวลาถึงมาจาก STD อยู่แล้ว / ไม่มีเวลาที่ตั้ง = ไม่ต้องเทียบ
        load, setv = _pdt(first["load"]), _pdt(first["deliver"])
        if not load or not setv:
            continue
        days, what, why = _std_days(ref, first)
        if days is None:
            nostd.append(f"{first['vno'] or '-'} ({why})")
            _iss(first, "deliver", f"เช็คเวลากับ STD ไม่ได้: {why}", "warn")
            continue
        stdv = _plus(load, days)
        diff = (setv - stdv).total_seconds() / 60
        if abs(diff) <= STD_TOL_MIN:
            ok += 1
            continue
        c = choice.get(trip) if choice.get(trip) in ("set", "std") else ""
        it = {"trip": trip, "tripNo": first.get("tripNo"), "vno": first["vno"], "origin": first["origin"],
              "dest": first.get("pname") or first["dest"], "load": first["load"], "set": _fmt(setv), "std": _fmt(stdv),
              "stdH": _hhmm(days * 1440), "setH": _hhmm((setv - load).total_seconds() / 60),
              "diff": int(round(diff)), "what": what, "src": first["dsrc"], "choice": c}
        items.append(it)
        txt = (f"เวลาถึงที่ตั้ง {setv:%H:%M} ({it['setH']} ชม. หลังโหลด) ไม่ตรง STD {stdv:%H:%M} (โหลด {load:%H:%M} + {it['stdH']} ชม. · "
               f"{what}) {'ช้ากว่า' if diff > 0 else 'เร็วกว่า'} STD {_hhmm(diff)} ชม.")
        if c == "std":
            prev = None
            for r in rs:
                r["deliver"] = _fmt(stdv if prev is None else prev + timedelta(minutes=NEXT_DROP_MIN))
                prev = _pdt(r["deliver"])
            first["dsrc"] = "STD (เลือกแล้ว)"
        elif c == "set":
            first["dsrc"] += " (เลือกแล้ว)"
        else:
            _iss(first, "deliver", txt + " — ยังไม่ได้เลือก ใช้เวลาที่ตั้งไปก่อน กดเลือกในกล่อง ⏱️ ด้านบน", "warn")
    return {"items": items, "ok": ok, "nostd": nostd, "tol": STD_TOL_MIN,
            "pending": sum(1 for x in items if not x["choice"])}


def _number_trips(rows):
    """ลำดับเที่ยว (+1 เมื่อ Reference เปลี่ยน) เหมือนคอลัมน์ C / AC ของชีต"""
    n, prev = 0, None
    for r in rows:
        key = r["ref"] or r["trip"]
        if key != prev:
            n += 1
            prev = key
        r["tripNo"] = n


def build_transfer(ref, z12, z30, d, rnd, hm, sched=None, notes=None, merge=False, extra=None):
    """งานโอนคลัง: แท็บซ่อน "โอนคลัง" (ZOILE12 + ZOILE30) + loadTransferData
    sched = ตารางงานโอนที่อัพไว้: เวลาโหลด / เวลาถึงปลายทาง ตามตาราง (จับคู่ คลังปลายทาง + เบอร์รถ)"""
    load = _combine(d, hm)
    first, drv, sums = {}, {}, {}
    for r in z30:
        s = r[ZI["ship"]]
        first.setdefault(s, r)
        if r[ZI["ref"]]:
            drv.setdefault(_k(r[ZI["ref"]]), r[ZI["driver"]])
        p = _pidx(r[ZI["mat"]])
        if p is not None:
            sums.setdefault(s, [0.0] * 6)[p] += r[ZI["qty"]] or 0
    trip3, seen = [], set()
    for r in z12:                                   # SORT(UNIQUE(Shipment, Vendor, Vehicle Name), Vendor, Shipment)
        t = (r[0], r[1], r[2])
        if t[0] and t not in seen:
            seen.add(t)
            trip3.append(t)
    trip3.sort(key=lambda t: (_sortkey(t[1]), _sortkey(t[0])))
    uniq, grp = [], {}
    for s, v, vn in trip3:
        z = first.get(s)
        if not z or not z[ZI["ref"]]:
            continue                                # FILTER(... Reference <> "")
        shipto = z[ZI["shipto"]]
        zc = "Z" + shipto[-2:]
        key = (v, vn, z[ZI["ref"]], z[ZI["route"]], zc)
        if key not in uniq:
            uniq.append(key)
        g = grp.setdefault((_k(z[ZI["ref"]]), _k(zc)), [0.0] * 6)
        for i, x in enumerate(sums.get(s, [0.0] * 6)):
            g[i] += x
    rows, cnt = [], {}
    for v, vn, rf, route, zc in uniq:
        row = _row("transfer", rnd, "T:" + rf)
        row.update(ref=rf, load=_fmt(load), code=zc)
        dst = ref["dest"].get(_k(zc))
        if dst:
            row["dest"], row["depot"] = dst
        else:
            _iss(row, "dest", f"ไม่พบรหัส {zc} ในแท็บ List (คอลัมน์ N)")
        ticket = ref["vendor"].get(_k(v), "")
        area = ref["area"].get(_k(route[:3]), "")
        row["origin"] = "-".join(x for x in (ticket, area) if x)
        if not ticket:
            _iss(row, "origin", f"ไม่พบเลข Vendor {v or '(ว่าง)'} ในแท็บ List (คอลัมน์ C)", "warn")
        if not area:
            _iss(row, "origin", f"ไม่พบรหัสต้นทาง {route[:3] or '(ว่าง)'} ในแท็บ List (คอลัมน์ F)", "warn")
        row["vno"] = vno_from_name(vn)
        if not row["vno"]:
            _iss(row, "vno", f"อ่านเบอร์รถจาก Vehicle Name ไม่ได้: {vn or '(ว่าง)'}")
        row["n1"], row["n2"] = split_names(drv.get(_k(rf), ""))
        _fill_vp(ref, row)
        q = grp.get((_k(rf), _k(zc)), [0.0] * 6)
        row["q"] = [round(x, 3) for x in q]
        row["total"] = round(sum(q), 3)
        if not row["total"]:
            _iss(row, "total", "ยอดขนเป็น 0 (ชื่อผลิตภัณฑ์ใน ZOILE30 ไม่ตรง 6 ชนิด?)", "warn")
        cnt[rf] = cnt.get(rf, 0) + 1
        row["seq"] = cnt[rf]                        # COUNTIF($D$6:D6, D6)
        rows.append(row)
    notes = notes if notes is not None else []
    zl = extra.setdefault("zl", []) if extra is not None else None
    st = apply_tsched(rows, sched, d, ref, notes, rnd, zl) if sched else None
    if st is not None:      # Got 2026-12-22 "งานโอน มีให้กดเลือกรอบด้วย": สร้างเฉพาะเที่ยวของรอบที่เลือก (รอบตามตาราง / ไม่มีในตาราง = รอบ 1)
        tr_round = {r["trip"]: (st[r["trip"]][2] if r["trip"] in st else "1") for r in rows}
        other = {}
        for t, x in tr_round.items():
            if x != rnd:
                other[x] = other.get(x, 0) + 1
        if extra is not None:
            extra["other"] = dict(sorted(other.items()))
        # Got 2026-12-22 "ทำให้เลือกด้วยจะเอาลงมาลง รอบ1 เลย หรือ ไม่": merge = รวมเที่ยวรอบอื่นไว้ในรอบที่เลือก (นับเป็นรอบนี้)
        if not merge:
            rows = [r for r in rows if tr_round[r["trip"]] == rnd]
    st = st or {}
    for row in rows:
        if st.get(row["trip"]) and st[row["trip"]][0]:
            row["load"] = _fmt(st[row["trip"]][0])
    prev = None
    for row in rows:                                # G: จุดแรก = โหลด + STD / จุดถัดไป = แถวบน + 2:45
        if row["seq"] == 1 and st.get(row["trip"]) and st[row["trip"]][1]:
            dlv = st[row["trip"]][1]                # ตามตารางงานโอน
            row["dsrc"] = "ตารางงานโอน"
        elif row["seq"] == 1:
            days, what, why = _std_days(ref, row)
            dlv = _plus(_pdt(row["load"]) or load, days) if days is not None else None
            row["dsrc"] = "STD" if dlv else ""
            if dlv is None:
                _iss(row, "deliver", why)
        else:
            dlv = prev + timedelta(minutes=NEXT_DROP_MIN) if prev else None
            if dlv is None:
                _iss(row, "deliver", "จุดก่อนหน้าไม่มีเวลาส่ง")
        row["deliver"] = _fmt(dlv)
        prev = dlv
    _number_trips(rows)
    return rows


PUMP_COLS = {"depot": ("คลัง",), "seq": ("ลำดับ",), "tload": ("เวลาถึงจุดโหลด", "เวลาถึงไทยออยล์", "เวลาโหลด"),
             "tpump": ("เวลาถึงปั๊ม",), "dest": ("ปลายทาง",), "vno": ("เบอร์รถ",), "n1": ("ชื่อคนโหลด", "ชื่อพขร1", "ชื่อสกุล1"),
             "n2": ("ชื่อสกุล2", "ชื่อพขร2")}
PUMP_FIXED = {"depot": 0, "seq": 1, "tload": 2, "tpump": 3, "dest": 4, "vno": 5, "n1": 6, "n2": 7}
URGENT_RE = re.compile(r"\s*\(?ด่วน\)?\s*$")
# คำที่ทีมพิมพ์ต่อท้าย / แทรกในช่องปลายทาง ไม่ใช่ชื่อปั๊ม (Got 2026-12-22 "อาจจะมีคำว่า ด่วนมาก รอบ1 รอบ2 อะไรหลายๆอย่างตามมา")
# ตัดออกก่อนหาชื่อใน List ได้ทุกตำแหน่ง ไม่ต้องเตือน (ข้อความเดิมยังแสดงในช่องชื่อปั๊ม)
NOISE_RE = re.compile(r"[(\[]?\s*(?:เร่ง\s*)?ด่วน(?:\s*(?:มาก|พิเศษ|ที่สุด|สุดๆ|!+))*\s*[)\]]?"
                      r"|[(\[]?\s*รอบ\s*(?:ที่\s*)?\d+\s*[)\]]?"
                      r"|(?:(?<=[\s.(\[])|^)(?:เช้า|บ่าย|เย็น|ดึก|กลางคืน)[)\]]?(?=\s|$|[.+])"   # คำเดี่ยวเท่านั้น ("บ้านน้ำเย็น" ไม่โดน)
                      r"|!+")


def _denoise(name):
    return re.sub(r"\s+", " ", NOISE_RE.sub(" ", name)).strip(" .")


def _pump_header(rows):
    """หาแถวหัวตารางงานปั๊ม (15 แถวแรก) -> (index, {field: col}) / ไม่เจอ = (None, None)"""
    for i, r in enumerate(rows[:15]):
        h = [_hnorm(x) for x in r]
        col = {}
        for f, names in PUMP_COLS.items():
            for j, x in enumerate(h):
                if x in names and j not in col.values():
                    col[f] = j
                    break
        if all(f in col for f in ("seq", "dest", "vno", "tpump")):
            return i, col
    return None, None


def parse_pump(rows, d=""):
    """ตารางงานปั๊ม -> เที่ยว (1 แถว = 1 เที่ยว ปลายทางคั่น +)
    หาคอลัมน์จากชื่อหัว (คลัง / ลำดับ / เวลาถึงจุดโหลด / เวลาถึงปั๊ม / ปลายทาง / เบอร์รถ / ชื่อคนโหลด / ชื่อ-สกุล 2)
    ทั้งไฟล์ "ตารางจัดส่ง งานปั๊ม" และแท็บในชีต / ข้ามแถวหัวข้อของแต่ละคลัง (ลำดับไม่ใช่ตัวเลข)
    คลังที่เป็นเซลล์รวม (ว่างในแถวงาน) ใช้คลังของแถวหัวข้อล่าสุด / แถวที่ยังไม่มีปลายทาง (เช่น รถ SR รอสั่ง) นับไว้แต่ไม่สร้างงาน"""
    i, col = _pump_header(rows)
    if i is None:
        i, col = 0, PUMP_FIXED
    g = lambda r, f: _at(r, col[f]) if f in col else None  # noqa: E731
    out, nodest, cur = [], [], ""
    for n, r in enumerate(rows[i + 1:], start=i + 2):
        r = list(r)
        depot, seq = _t(g(r, "depot")), _t(g(r, "seq"))
        if not re.fullmatch(r"\d+(\.0+)?", seq):
            if seq and not re.search(r"\d", seq) and len(seq) <= 20:
                cur = depot or seq           # แถวหัวข้อคลัง เช่น "KK" / "ลูกค้า"
            continue
        depot = depot or cur
        raw = re.sub(r"\s+", " ", _t(g(r, "dest"))).strip()
        dests = [x.strip() for x in raw.split("+") if _denoise(x)]     # ส่วนที่มีแต่ "ด่วนมาก" / "รอบ2" = ไม่ใช่ปลายทาง
        vno = _t(g(r, "vno"))
        if not depot:
            continue
        if not dests:
            if vno:
                nodest.append(vno)
            continue
        tl, tp = g(r, "tload"), g(r, "tpump")
        if d:       # ไฟล์: แปลงเวลาเป็นข้อความเก็บได้ (เวลาอย่างเดียว = วันที่ของไฟล์ / ถึงปั๊มก่อนโหลด = วันถัดไป)
            lt = parse_when(tl, d)
            tl, tp = _fmt(lt), _fmt(parse_when(tp, d, after=lt))
        out.append({"row": n, "depot": depot, "seq": str(int(float(seq))), "tload": tl, "tpump": tp,
                    "dests": dests, "raw": raw, "vno": vno, "n1": _t(g(r, "n1")), "n2": _t(g(r, "n2"))})
    return out, nodest


def parse_pump_xlsx(raw, name):
    """ไฟล์ตารางจัดส่งงานปั๊ม -> (ข้อมูลไฟล์, เที่ยว) / ไม่ใช่ตารางปั๊ม = (None, None)
    วันที่ + รอบงาน จากชื่อไฟล์ก่อน แล้วหัวกระดาษ (เช่น "รายงานการรับน้ำมันที่ TOP_SR วันที่ 22/12/2026 รอบ1")"""
    from openpyxl import load_workbook
    from .jobs import _title_info
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception:  # noqa: BLE001
        raise AppError("ไม่ใช่ไฟล์ Excel (.xlsx) หรือไฟล์เสีย")
    try:
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            i, col = _pump_header(rows)
            if i is None:
                continue
            top = [x for r in rows[:i] for x in r if x not in (None, "")]
            _, rn, dt = _title_info([name])
            _, rt, dtt = _title_info(top)
            d, rnd = dt or dtt, rn or rt
            if not d:       # ไม่มีวันที่ในชื่อ/หัวกระดาษ = วันที่ของเวลาถึงจุดโหลดแถวแรก
                for r in rows[i + 1:]:
                    t = parse_when(_at(r, col["tload"]) if "tload" in col else None, "2000-01-01")
                    if t and t.year > 2000:
                        d = t.strftime("%Y-%m-%d")
                        break
            if not d:
                raise AppError(f'ไฟล์ "{name}" ไม่มีวันที่ (ในชื่อไฟล์ / หัวกระดาษ / เวลาถึงจุดโหลด)')
            trips, nodest = parse_pump(rows, d)
            title = " ".join(_t(x) for x in top)[:200]
            return {"name": name, "sheet": ws.title, "date": d, "round": rnd or "1", "roundFound": bool(rnd),
                    "title": title, "trips": len(trips), "drops": sum(len(t["dests"]) for t in trips),
                    "vehicles": len({t["vno"] for t in trips if t["vno"]}), "nodest": nodest[:200]}, trips, rows
        return None, None, None
    finally:
        wb.close()


# ===================== ตารางงานโอน (ไฟล์ Excel ที่ทีมส่งเป็นรูป) =====================
# Got 2026-12-22: งานโอนใช้ "ถึงจุดโหลด / ถึงปลายทาง / เบอร์รถ" ตามตาราง จับคู่ด้วย คลังปลายทาง + เบอร์รถ / ไม่ตรง = เหลืองให้เช็ค
# หน้าตาตาราง: หลายหัวข้อ "โหลด TOP (ศรีราชา)_(งานโอน) 23/12/2026" แต่ละหัวข้อมีหัวตาราง
# ลำดับ/No | ถึงจุดโหลด | ถึงปลายทาง | เบอร์รถ/เบอร์ | ปลายทาง ("KK ขอนแก่น น้ำมันด่วน รอบ 2") | ชื่อพนักงานขับรถ
TSCHED_COLS = {"nd": ("คนขับ", "จำนวนคนขับ"), "seq": ("ลำดับ", "NO", "ลำดับที่"), "tload": ("ถึงจุดโหลด", "เวลาถึงจุดโหลด"),
               "tdest": ("ถึงปลายทาง", "เวลาถึงปลายทาง", "ถึงคลังปลายทาง"), "vno": ("เบอร์รถ", "เบอร์"),
               "dest": ("ปลายทาง", "คลังปลายทาง"), "names": ("ชื่อพนักงานขับรถ", "ชื่อพขร", "พนักงานขับรถ")}
TSCHED_DATE_RE = re.compile(r"(\d{1,2})\s*[/.-]\s*(\d{1,2})\s*[/.-]\s*(\d{2,4})")


def _tsched_header(r):
    h = [_hnorm(x) for x in r]
    col = {}
    for f, names in TSCHED_COLS.items():
        for j, x in enumerate(h):
            if x in {_hnorm(n) for n in names} and j not in col.values():
                col[f] = j
                break
    return col if all(f in col for f in ("tload", "tdest", "vno", "dest")) else None


def _vn(v):
    """เบอร์รถแบบเทียบกันได้ ("092" = "92" = 92.0)"""
    s = _t(v)
    m = re.fullmatch(r"0*(\d+)(?:\.0+)?", s)
    return m[1] if m else _k(s)


def parse_tsched(rows, d=""):
    """แถวของตารางงานโอน -> (รายการ, วันที่) / รายการ = 1 แถวรถ: หัวข้อโหลด, ลำดับ, เบอร์รถ, เวลาโหลด, เวลาถึง, ตัวย่อ+ชื่อคลังปลายทาง, รอบ"""
    out, col, sec, dates = [], None, "", {}
    for i, r in enumerate(rows):
        r = list(r or [])
        cells = [_t(x) for x in r if _t(x)]
        if not cells:
            continue
        hc = _tsched_header(r)
        if hc:
            col = hc
            continue
        text = " ".join(cells)
        if len(cells) <= 2 and "โหลด" in text[:20] and not _tsched_header(r):   # หัวข้อคลังโหลด (เซลล์รวมทั้งแถว)
            m = TSCHED_DATE_RE.search(text)
            sec = re.sub(r"\s+", " ", (text[:m.start()] if m else text).replace("_(งานโอน)", " ").replace("(งานโอน)", " ")).strip(" _-")
            sec = re.sub(r"^โหลด\s*", "", sec).replace(" โหลด ", " ").strip()      # "(งานปั๊ม) โหลด TOP_SR" -> "(งานปั๊ม) TOP_SR"
            continue
        if not col:
            continue
        vno = _vn(_at(r, col["vno"]))
        if not re.fullmatch(r"\d{1,4}", vno or ""):
            continue
        tl = parse_when(_at(r, col["tload"]), d or "2000-01-01")
        td = parse_when(_at(r, col["tdest"]), d or "2000-01-01", tl)
        dest = re.sub(r"\s+", " ", _t(_at(r, col["dest"]))).strip()
        m = re.match(r"^([A-Za-z]{2,4})\b\s*([^\s(]+)?", dest)
        rm = re.search(r"รอบ\s*(?:ที่\s*)?(\d+)", dest)
        if tl:
            dates[tl.strftime("%Y-%m-%d")] = dates.get(tl.strftime("%Y-%m-%d"), 0) + 1
        out.append({"sec": sec, "seq": _t(_at(r, col["seq"])) if "seq" in col else "", "vno": vno,
                    "tload": _fmt(tl), "tdest": _fmt(td), "code": (m[1].upper() if m else ""),
                    "dname": (m[2] if m and m[2] else re.split(r"\s+", dest)[0] if dest else ""),
                    "round": rm[1] if rm else "", "dest": dest[:200],
                    "names": _t(_at(r, col["names"]))[:100] if "names" in col else "", "row": i + 1,
                    "nd": (re.search(r"(\d)\s*คน", _t(_at(r, col["nd"]))) or [None, ""])[1] if "nd" in col else ""})
    return out, dates


def parse_tsched_xlsx(raw, name):
    """ไฟล์ตารางงานโอน -> (ข้อมูลไฟล์, รายการ, แถวทั้งไฟล์) / ไม่ใช่ = (None, None, None) / อ่านทุกแท็บที่มีหัวตาราง"""
    from openpyxl import load_workbook
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception:  # noqa: BLE001
        raise AppError("ไม่ใช่ไฟล์ Excel (.xlsx) หรือไฟล์เสีย")
    try:
        items, full, sheets, dates = [], [], [], {}
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            if not any(_tsched_header(r) for r in rows[:60]):
                continue
            got, ds = parse_tsched(rows)
            for x in got:
                x["sheet"] = ws.title
            items.extend(got)
            for k, v in ds.items():
                dates[k] = dates.get(k, 0) + v
            full.extend(([[]] if full else []) + rows)
            sheets.append(ws.title)
        if not sheets:
            return None, None, None
        d = max(dates, key=dates.get) if dates else ""
        if not d:
            m = TSCHED_DATE_RE.search(name)
            d = any_date(m[0]) if m else ""
        info = {"name": name, "files": [name], "src": "ไฟล์", "sheet": ", ".join(sheets), "date": d or "",
                "dates": sorted(dates), "n": len(items), "vehicles": len({x["vno"] for x in items}),
                "secs": list(dict.fromkeys(x["sec"] for x in items if x["sec"]))[:30]}
        return info, items, full
    finally:
        wb.close()


def _merge_tsched(parts):
    """ตารางงานโอนหลายไฟล์ = รวมกัน (เช่น แยกไฟล์ตามคนจัดงาน)"""
    if len(parts) == 1:
        return parts[0]
    items = [x for _, it in parts for x in it]
    dates = {}
    for x in items:
        if x["tload"]:
            dates[x["tload"][:10]] = dates.get(x["tload"][:10], 0) + 1
    info = {"name": " + ".join(i["name"] for i, _ in parts), "files": [i["name"] for i, _ in parts], "src": "ไฟล์",
            "sheet": ", ".join(dict.fromkeys(i["sheet"] for i, _ in parts)),
            "date": max(dates, key=dates.get) if dates else parts[0][0]["date"], "dates": sorted(dates),
            "n": len(items), "vehicles": len({x["vno"] for x in items}),
            "secs": list(dict.fromkeys(s for i, _ in parts for s in i["secs"]))[:30]}
    return info, items


def _dest_match(x, row, short):
    """รายการในตารางงานโอน ไปคลังเดียวกับแถวงานโอนไหม: ชื่อคลังย่อใน List (AH เช่น "ขอนแก่น") / ชื่อคลังเต็ม"""
    names = {_nn(n) for n in (short, re.sub(r"^คลัง", "", row.get("dest") or "")) if n}
    dn = _nn(x["dname"])
    return bool(dn) and any(dn == n or (len(dn) >= 3 and (dn in n or n in dn)) for n in names)


def _tround(x):
    return x["round"] or "1"            # "NK หนองแค รอบ 1" / "LP ลำปาง รอบ 2" / ไม่มีคำว่ารอบ = รอบ 1


def apply_tsched(rows, items, d, ref, notes, rnd="1", zl=None):
    """ใช้เวลาโหลด / เวลาถึงปลายทางตามตารางงานโอน กับงานโอนที่สร้างจาก ZOILE (จับคู่ คลังปลายทาง + เบอร์รถ)
    -> คืน {trip: (เวลาโหลด, เวลาถึงจุดแรก, รอบในตาราง)} หรือ None (ตารางไม่มีวันนี้)
    จับคู่กับทุกแถวของวันนั้น (รถคันเดียวมีหลายรอบ = เลือกแถวที่คลังตรง แล้วรอบตรงกับที่เลือกก่อน)
    ไม่เจอ / ไม่ตรง = เตือนสีเหลือง / รถในตาราง (รอบที่เลือก) ที่ไม่มีใน ZOILE = แจ้งด้านบน"""
    day = [x for x in items if (x["tload"] or "")[:10] == d] or \
        [x for x in items if not x["tload"] and (x["tdest"] or "")[:10] in (d, "")]
    if not day:
        notes.append(f"ตารางงานโอนที่อัพไว้ไม่มีงานวันที่โหลด {thai_date(d)} — เวลาโหลดใช้ {DEFAULT_TIME} น. / เวลาถึงใช้เวลามาตรฐาน "
                     "(อัพตารางงานโอนของวันนี้ ถ้าต้องการเวลาตามตาราง)")
        return None
    used, out = set(), {}
    trips = {}
    for row in rows:
        trips.setdefault(row["trip"], []).append(row)
    why_tail = f"เวลาโหลดใช้ {DEFAULT_TIME} น. (ค่าเริ่มต้น) / เวลาถึงใช้เวลามาตรฐาน / นับเป็นรอบ 1"
    for trip, rs in trips.items():
        first = rs[0]
        vno = _vn(first["vno"])
        short = ref["short"].get(_k(first["dest"])) or ""
        cand = [i for i, x in enumerate(day) if i not in used and x["vno"] == vno and vno]
        same = sorted((i for i in cand if _dest_match(day[i], first, short)), key=lambda i: _tround(day[i]) != rnd)
        pick, warn, dwarn = None, "", False
        if len(same) >= 1:
            pick = same[0]
            if len([i for i in same if _tround(day[i]) == _tround(day[pick])]) > 1:
                warn = f"รถ {first['vno']} ไป {short or first['dest']} มีในตารางงานโอน {len(same)} แถว — ใช้แถวแรก ({_tsrc(day[pick])}) เช็คอีกที"
        elif len(cand) == 1:
            pick = cand[0]
            warn = (f"คลังปลายทางในตารางงานโอน \"{day[pick]['dest']}\" ไม่ตรงกับ ZOILE ({first['dest'] or '-'}) "
                    f"— ใช้เวลาตามตาราง ({_tsrc(day[pick])}) เช็คว่ารถ {first['vno']} ไปคลังไหน")
            dwarn = True
        elif cand:
            _zc(first, "dest", "load", f"รถ {first['vno']} มีในตารางงานโอน {len(cand)} แถว แต่ไม่มีแถวไหนไป {short or first['dest']} "
                f"(ใน ZOILE30 ไป {short or first['dest']}) — {why_tail}")
            continue
        else:
            _zc(first, "extra", "load", f"ไม่พบรถ {first['vno'] or '(ไม่มีเบอร์รถ)'} ไป {short or first['dest']} ในตารางงานโอน "
                f"(มีใน ZOILE30 Reference {first['ref']}) — {why_tail}")
            continue
        used.add(pick)
        x = day[pick]
        out[trip] = (_pdt(x["tload"]), _pdt(x["tdest"]), _tround(x))
        snd = sched_nd(x)
        for r in rs:
            r["sched"] = _tsrc(x)
            r["snd"] = snd or ""
        if snd and first["nd"] and snd != first["nd"]:
            _zc(first, "driver", "n2", f"ตารางงานโอนเป็นขับ {snd} คน (\"{x['names']}\") แต่ ZOILE30 มีชื่อ พขร. {first['nd']} คน "
                f"— เวลา STD ใช้ขับ {snd} คนตามตาราง เช็คว่าใครขับจริง")
        if warn:
            (_zc(first, "dest", "load", warn) if dwarn else _iss(first, "load", warn, "warn"))
        zn = [n for n in (first.get("n1"), first.get("n2")) if n]
        zw = [w.casefold() for z in zn for w in strip_title(z).split()]      # ชื่อ / นามสกุลใน ZOILE30
        miss = [n for n in _first_names(x["names"]) if not any(w.startswith(n.casefold()) for w in zw)]
        if zn and miss:
            typo = all(max((_sim(n, w) for w in zw), default=0) >= 0.8 for n in miss)
            _zc(first, "driver", "n1", f"ชื่อ พขร. ในตารางงานโอน \"{x['names']}\" ไม่ตรงกับ ZOILE30 ({' / '.join(zn)}) — "
                + ("สะกดต่างกันนิดหน่อย น่าจะคนเดียวกัน" if typo else
                   f"ไม่พบ {', '.join(miss)} ใน ZOILE30 เช็คว่าใครขับจริง (รหัส / เบอร์โทรในไฟล์มาจากชื่อใน ZOILE30)"))
        if not x["tdest"]:
            _iss(first, "deliver", f"ตารางงานโอนไม่มีเวลาถึงปลายทางของรถ {x['vno']} — ใช้เวลามาตรฐาน", "warn")
        elif x["tload"] and x["tdest"] < x["tload"]:
            _iss(first, "deliver", f"เวลาถึงปลายทางในตาราง ({x['tdest']}) ก่อนเวลาโหลด ({x['tload']}) — เช็คตาราง", "warn")
    left = [x for i, x in enumerate(day) if i not in used and _tround(x) == rnd]
    if left and zl is not None:
        for x in left:
            zl.append({"cat": "missing", "trip": "", "tripNo": "", "vno": x["vno"],
                       "msg": f"รถ {x['vno']} ไป {x['dest'] or x['dname']} ({_tsrc(x)}) มีในตารางงานโอน แต่ไม่มีใน ZOILE12 / ZOILE30 "
                              "— จึงไม่ได้สร้างงาน (เช็คว่าอัพ ZOILE ครบ / ตรงวันไหม หรือ SAP ยังไม่เปิด Shipment)"})
    elif left:
        lst = ", ".join(f"{x['vno']} {x['code'] or x['dname']}" for x in left[:20])
        notes.append(f"ในตารางงานโอนมี {len(left)} คันที่ไม่มีงานใน ZOILE ({lst}{' …' if len(left) > 20 else ''}) "
                     "— รถเหล่านี้ยังไม่มี Shipment ใน ZOILE12 / ZOILE30 จึงไม่ได้สร้างงาน (เช็คว่าอัพ ZOILE ครบ / ตรงวันไหม)")
    return out


def sched_nd(x):
    """จำนวนคนขับจากช่องชื่อในตารางงานโอน (Got 2026-12-23):
    มี "+" = ขับ 2 คน ("บัญญัติ + จักรพันธ์" / "บัญญัติ +" / "ชัยรัตน์ + 193 วิรัตน์")
    ลงท้ายด้วย 1 = ขับ 1 คน ("ประจักร์ 1" / "153 โชคชัย 1") / ไม่มีทั้งสองแบบ = ดูช่อง "คนขับ" (ขับ 2 คน) / ไม่มี = None"""
    names = _t(x.get("names"))
    if "+" in names:
        return 2
    if re.search(r"(?:^|\s)1\s*(?:คน)?\s*$", names):
        return 1
    n = re.sub(r"\D", "", _t(x.get("nd")))
    return int(n) if n in ("1", "2") else None


def _tsrc(x):
    return f"{x['sec'] or 'ตาราง'} ลำดับ {x['seq'] or '-'}"


def station_code(ref, name, depot, strict=False):
    """ชื่อปั๊มในตารางงานปั๊ม -> (รหัส, วิธีที่หาเจอ) จาก List O -> N (มีหลายรหัส = เลือกที่คลังรับผิดชอบตรงกับคลังในตาราง)
    strict = ไม่ลองตัดคำท้ายที่ไม่รู้จัก (ใช้ตอนแบ่งช่องที่มีหลายปั๊ม)"""
    def pick(c):
        for code, dp in c:
            if _k(dp) == _k(depot):
                return code
        return c[0][0]
    name = URGENT_RE.sub("", name).strip() or name     # "บจก.โชคดีออยล์ ด่วน" -> ชื่อปลายทาง
    hit = _station_hit(ref, name)
    if hit:
        return pick(hit[0]), hit[1]
    clean = _denoise(name)                              # "ลำพูน 2 ด่วนมาก รอบ1" -> "ลำพูน 2"
    if clean and clean != name:
        hit = _station_hit(ref, clean)
        if hit:
            return pick(hit[0]), hit[1]
    if strict or not clean:
        return "", ""
    # คำท้ายอื่นที่ไม่รู้จัก ("ศรีราชา4 B20", "ลำพูน2 ลงก่อน") -> ตัดทีละคำจากท้ายจนเจอชื่อใน List แล้วเตือนให้เช็ค
    # ไม่ตัดคำที่เป็นตัวเลขล้วน ("สันป่าตอง 3" ห้ามกลายเป็น "สันป่าตอง") และต้องเหลือชื่ออย่างน้อย 1 คำ
    toks = [t for t in re.split(r"\s+", clean) if t]
    for n in range(len(toks) - 1, 0, -1):
        if re.fullmatch(r"\d+", toks[n]):
            break
        hit = _station_hit(ref, " ".join(toks[:n]))
        if hit:
            return pick(hit[0]), f"ตัดคำท้าย \"{' '.join(toks[n:])}\" ออก (ไม่ใช่ชื่อปั๊ม) — เช็คว่าใช่ปั๊ม {' '.join(toks[:n])}"
    return "", ""


def _station_hit(ref, name):
    """หาชื่อใน List O: ตรงตัว / ไม่สนเว้นวรรค-จุด / ตัดวงเล็บ -> (รายการ [รหัส, คลัง], วิธีที่หาเจอ) หรือ None"""
    c = ref["byname"].get(_k(name))
    if c:
        return c, ""
    c = ref["byname2"].get(re.sub(r"\s+", "", _k(name))) or _bynn(ref).get(_nn(name))
    if c:
        return c, ""                # เว้นวรรค / จุด ต่างกันเป็นเรื่องปกติของตาราง ไม่ต้องเตือน
    base = re.sub(r"\(.*?\)|\?", "", name).strip()
    if base and base != name:
        c = ref["byname"].get(_k(base)) or _bynn(ref).get(_nn(base))
        if c:
            return c, f"ตัดวงเล็บออก ({base})"
    return None


def _nn(name):
    """ชื่อปั๊มแบบไม่สนช่องว่าง / จุด / ตัวเล็กใหญ่ (Got 2026-12-22: "สันป่าตอง 3" = "สันป่าตอง3" = "สันป่าตอง.3")"""
    return re.sub(r"[\s.]+", "", _k(name))


def _bynn(ref):
    """ดัชนีชื่อ List O แบบ _nn (สร้างจาก byname ทุกครั้งที่ใช้ ไม่ต้องดึงข้อมูลอ้างอิงใหม่)"""
    if "_bynn" not in ref:
        idx = {}
        for name, c in ref["byname"].items():
            idx.setdefault(_nn(name), []).extend(c)
        ref["_bynn"] = idx
    return ref["_bynn"]


SPLIT_MAX_TOKENS = 16


def split_dests(ref, dests, depot, src=None):
    """ปลายทางที่ทีมพิมพ์คั่นด้วย + แล้ว แต่บางช่องคั่นด้วยเว้นวรรค / จุด แทน เช่น "สันป่าตอง 3 สันป่าตอง 5"
    -> ช่องที่หาชื่อทั้งก้อนใน List ไม่เจอ: ตัดเป็นคำ (เว้นวรรค / จุด) แล้วหาวิธีแบ่งที่ทุกส่วนเป็นชื่อปั๊มใน List
    (แบ่งน้อยส่วนที่สุด = ชื่อยาวที่สุด) / แบ่งไม่ได้ครบทุกส่วน = คงข้อความเดิม (แจ้งให้พิมพ์รหัสเอง)"""
    out = []
    for name in dests:
        if station_code(ref, name, depot, strict=True)[0]:
            out.append(name)
            continue
        toks = [t for t in re.split(r"[\s.]+", _denoise(name)) if t]
        parts = _split_parts(ref, toks, depot)
        # ยังแบ่งไม่ได้: ลองตัดคำท้ายที่ไม่ใช่ตัวเลขล้วนออกทีละคำ ("สันป่าตอง 3 สันป่าตอง 5 ลงก่อน")
        k = len(toks)
        while not parts and k > 2 and not re.fullmatch(r"\d+", toks[k - 1]):
            k -= 1
            parts = _split_parts(ref, toks[:k], depot)
        if parts:
            out.extend(parts)
            if src is not None:
                src.update({len(out) - len(parts) + i: name for i in range(len(parts))})
        else:
            out.append(name)
    return out


def _split_parts(ref, toks, depot):
    """แบ่งคำเป็นชื่อปั๊มใน List ให้ได้น้อยส่วนที่สุด (อย่างน้อย 2 ส่วน) / แบ่งไม่ได้ = None"""
    n = len(toks)
    if n < 2 or n > SPLIT_MAX_TOKENS:
        return None
    best = [None] * (n + 1)     # best[i] = วิธีแบ่ง toks[:i] ที่มีจำนวนส่วนน้อยสุด
    best[0] = []
    for j in range(1, n + 1):
        for i in range(j):
            if best[i] is None or (best[j] is not None and len(best[i]) + 1 >= len(best[j])):
                continue
            part = " ".join(toks[i:j])
            if station_code(ref, part, depot, strict=True)[0]:
                best[j] = best[i] + [part]
    return best[n] if best[n] and len(best[n]) > 1 else None


def _nz(code):
    """รหัสแบบตัดเลขศูนย์นำหน้า (0000001122 = 1122)"""
    return _k(code).lstrip("0") or _k(code)


def _z30_index(ref, z30):
    """ZOILE30 คอลัมน์ช่วย B รหัสปลายทาง: Ship to อยู่ใน List N / 4 ตัวท้ายอยู่ใน List N / Ship to -> รหัส Z"""
    idx, by_ref = [], {}
    nzmap = {}
    for k in ref["dest"]:
        nzmap.setdefault(_nz(k), k.upper())
    for r in z30:
        st = r[ZI["shipto"]]
        b = (st if _k(st) in ref["dest"] else st[-4:] if _k(st[-4:]) in ref["dest"]
             else nzmap.get(_nz(st)) or ref["zcode"].get(_k(st), ""))     # 1122 = 0000001122 ใน List
        idx.append((b, r))
        if r[ZI["ref"]]:
            by_ref.setdefault(_k(r[ZI["ref"]]), []).append(r)
    return idx, by_ref


def _find_ref(idx, code, dest, plate, vno):
    """Reference ของจุดส่ง: สูตร D = MATCH("*"&รหัส&ทะเบียนหัว&"*", ZOILE30 B&G) / ไม่เจอ = เทียบทะเบียนแบบตัดตัวย่อจังหวัด
    หรือเบอร์รถใน Vehicle Description"""
    if not code or not (plate or vno):
        return None, ""
    if plate:
        cf, pf = code.casefold(), plate.casefold()
        for b, r in idx:
            veh = r[ZI["veh"]].casefold()
            if dest == FLEET_SR_DEST:
                hit = (b + veh).casefold() == (code[-4:] + plate).casefold()
            else:       # "*รหัส&ทะเบียน*" = B ลงท้ายด้วยรหัส และ Vehicle ขึ้นต้นด้วยทะเบียน (0000001122 = 1122)
                hit = (b.casefold().endswith(cf) or _nz(b) == _nz(code)) and veh.startswith(pf)
            if hit:
                return r, ""
    pn = plate_norm(plate)
    for b, r in idx:
        same_code = _nz(b) == _nz(code) or (dest == FLEET_SR_DEST and _k(b) == _k(code[-4:]))
        if same_code and ((pn and plate_norm(r[ZI["veh"]]) == pn) or (vno and vno_from_name(r[ZI["vdesc"]]) == vno)):
            return r, "จับคู่ด้วยทะเบียน/เบอร์รถแบบยืดหยุ่น"
    return None, ""


def _guess_by_vehicle(ref, idx, vno, claimed):
    """ชื่อปั๊มไม่อยู่ใน List: ดู ZOILE30 ของรถคันนี้ ถ้ามีรหัสปลายทางที่ยังไม่มีแถวไหนใช้ เหลือรหัสเดียว = ใช้รหัสนั้น
    (เช่น "น้ำมันเข้าฟลีตศรีราชา" = 0000001122 ขนส่งศรีราชา)"""
    if not vno:
        return ""
    pl = ref["plate"].get(_k(vno))
    head = plate_norm(pl[0]) if pl and pl[0] else ""
    left = {}
    for b, r in idx:
        if not b or _nz(b) in claimed:
            continue
        if (head and plate_norm(r[ZI["veh"]]) == head) or vno_from_name(r[ZI["vdesc"]]) == vno:
            left.setdefault(_nz(b), b)
    if len(left) != 1:
        return ""
    b = next(iter(left.values()))
    for k in ref["dest"]:          # เขียนรหัสแบบใน List (เช่น 0000001122)
        if _nz(k) == _nz(b):
            return k.upper()
    return b.upper()


def _pk(p):
    """คีย์ของ 1 แถวในตารางปั๊ม = คลัง|ลำดับ (อัพหลายไฟล์พร้อมกัน: ไฟล์ที่ 2 ขึ้นไปต่อท้าย #ลำดับไฟล์ กันลำดับซ้ำกัน)"""
    return f"{p['depot']}|{p['seq']}" + (f"#{p['f']}" if p.get("f") else "")


def build_station(ref, pump, z30, d, rnd, hm, overrides=None, zl=None, tships=None, other_vnos=None):
    """งานปั๊ม (สถานี): 1 แถวในตารางงานปั๊ม = 1 เที่ยว, ปลายทางคั่น + = จุดส่งตามลำดับ (loadStationData)"""
    overrides = overrides or {}
    default_load = _combine(d, hm) if hm else None     # ไฟล์ตารางปั๊ม: ไม่มีเวลาโหลด = แจ้ง ไม่เดาเวลา
    idx, by_ref = _z30_index(ref, z30)
    found, claimed = {}, {}         # รหัสที่หาได้ของทุกจุดก่อน -> ใช้เดารหัสของชื่อที่ไม่อยู่ใน List
    splits = {}                     # (คลัง|ลำดับ, ลำดับปลายทาง) -> ข้อความเดิมที่ถูกแยก
    pump2 = []
    for p in pump:
        src = {}
        pump2.append({**p, "dests": split_dests(ref, p["dests"], p["depot"], src)})
        splits.update({f"{_pk(p)}|{i + 1}": t for i, t in src.items()})
    pump = pump2
    for p in pump:
        for h, name in enumerate(p["dests"], 1):
            okey = f"{_pk(p)}|{h}"
            ov = str_(overrides.get(okey)).upper()
            found[okey] = (ov, "พิมพ์เอง") if ov else station_code(ref, name, p["depot"])
            if found[okey][0]:
                claimed.setdefault(_k(p["vno"]), set()).add(_nz(found[okey][0]))
    rows, nomatch = [], []
    for p in pump:
        load = parse_when(p["tload"], d) or default_load
        first_dlv = parse_when(p["tpump"], d, after=load)
        if not p["dests"]:
            row = _row("station", rnd, f"S:{_pk(p)}")
            row.update(load=_fmt(load), vno=p["vno"], n1=p["n1"], n2=p["n2"], pump=f"{p['depot']} {p['seq']}" + (f" (ไฟล์ {p['f']})" if p.get("f") else ""), prow=p["row"])
            _iss(row, "dest", "ไม่มีปลายทางในตารางงานปั๊ม")
            _fill_vp(ref, row)
            rows.append(row)
            continue
        prev = None
        for h, name in enumerate(p["dests"], 1):
            okey = f"{_pk(p)}|{h}"
            row = _row("station", rnd, f"S:{_pk(p)}")
            row.update(seq=h, vno=p["vno"], n1=p["n1"], n2=p["n2"], load=_fmt(load), okey=okey, pname=name,
                       pump=f"{p['depot']} {p['seq']}" + (f" (ไฟล์ {p['f']})" if p.get("f") else ""), prow=p["row"])
            code, how = found[okey]
            if not code:
                code = _guess_by_vehicle(ref, idx, p["vno"], claimed.get(_k(p["vno"]), set()))
                if code:
                    how = f"ไม่พบชื่อ \"{name}\" ใน List — เดารหัสจาก ZOILE30 ของรถคันนี้ (เช็คอีกที)"
                    claimed.setdefault(_k(p["vno"]), set()).add(_nz(code))
            row["code"] = code
            if not load:
                _iss(row, "load", "ไม่มีเวลาถึงจุดโหลดในตารางงานปั๊ม")
            if not code:
                _iss(row, "code", f"ไม่พบชื่อปั๊ม \"{name}\" ในแท็บ List (คอลัมน์ O) — พิมพ์รหัสเอง")
            elif how and how != "พิมพ์เอง":
                _iss(row, "code", how, "warn")
            elif okey in splits and how != "พิมพ์เอง":
                _iss(row, "dest", f"แยกปลายทางจาก \"{splits[okey]}\" (ในตารางคั่นด้วยเว้นวรรค / จุด ไม่ใช่ +) — เช็คอีกที", "warn")
            dst = ref["dest"].get(_k(code)) if code else None
            if dst:
                row["dest"], row["depot"] = dst
            elif code:
                _iss(row, "code", f"ไม่พบรหัส {code} ในแท็บ List (คอลัมน์ N)")
            _fill_vp(ref, row)
            if not row["vno"]:
                _iss(row, "vno", "ไม่มีเบอร์รถในตารางงานปั๊ม")
            z, how = _find_ref(idx, code, row["dest"], row["head"], row["vno"])
            if z:
                _apply_ref(ref, by_ref, row, z, how)
            else:
                row["q"], row["total"] = [0.0] * 6, 0
                if code and (row["head"] or row["vno"]):
                    _iss(row, "ref", "ไม่พบใน ZOILE30 (รหัสปลายทาง + ทะเบียนหัว)")
                    nomatch.append(row)
            if h == 1:
                dlv, src = first_dlv, "ตารางงานปั๊ม"
                if dlv is None:
                    days, _, why = _std_days(ref, row)
                    dlv = _plus(load, days) if days is not None and load else None
                    src = "STD" if dlv else ""
                    if dlv is None:
                        _iss(row, "deliver", "ไม่มีเวลาถึงปั๊มในตาราง และ" + (why or "ไม่มีเวลาโหลด"))
                row["dsrc"] = src
            else:
                dlv = prev + timedelta(minutes=NEXT_DROP_MIN) if prev else None
                row["dsrc"] = "+2:45"
            row["deliver"] = _fmt(dlv)
            prev = dlv
            rows.append(row)
    _ref_by_code(ref, idx, by_ref, rows, nomatch)
    _number_trips(rows)
    _cmp_station(ref, idx, by_ref, rows, d, zl, tships or set(), other_vnos or set())
    return rows


def _cmp_station(ref, idx, by_ref, rows, d, zl, tships, other_vnos):
    """ตารางปั๊มเทียบ ZOILE30 (Got 2026-12-23): พขร. / ปลายทางใน Reference ที่ตารางไม่มี / จุดส่งที่ ZOILE30 ไม่มี
    / Reference วันนี้ใน ZOILE30 ที่ไม่มีในตาราง (ไม่นับ Shipment งานโอนใน ZOILE12)"""
    trips = {}
    for r in rows:
        trips.setdefault(r["trip"], []).append(r)
    used = {}
    for r in rows:
        if r.get("ref") and r.get("code"):
            used.setdefault(_k(r["ref"]), set()).add(_nz(r["code"]))
    for rs in trips.values():
        first = rs[0]
        for r in rs:
            iss = r["iss"].get("ref")
            if iss and iss[0] == "bad" and r.get("code"):
                r.setdefault("zc", []).append(["missing", f"จุดส่ง {r['code']} {r.get('pname') or r['dest']} ของรถ {r['vno'] or '-'} "
                                                          "อยู่ในตารางปั๊ม แต่ไม่มีใน ZOILE30 — ไม่มี Reference / ยอดขน"])
            elif iss and "ทะเบียนไม่ตรง" in iss[1]:
                r.setdefault("zc", []).append(["vehicle", iss[1]])
        zr = next((r for r in rs if r.get("ref")), None)
        if not zr:
            continue
        z = by_ref.get(_k(zr["ref"])) or []
        zn = [n for n in split_names(z[0][ZI["driver"]]) if n] if z else []
        tn = [n for n in (first.get("n1"), first.get("n2")) if n]
        if zn and tn and {_nk(x) for x in zn} != {_nk(x) for x in tn}:
            typo = len(zn) == len(tn) and all(max(_sim(a, b) for b in zn) >= 0.85 for a in tn)
            _zc(first, "driver", "n1", f"ชื่อ พขร. ในตารางปั๊ม ({' / '.join(tn)}) ไม่ตรงกับ ZOILE30 Reference {zr['ref']} "
                f"({' / '.join(zn)}) — " + ("สะกดต่างกันนิดหน่อย น่าจะคนเดียวกัน (ถ้าชื่อในตารางสะกดผิด รหัส / เบอร์โทรในไฟล์อาจหาไม่เจอ)"
                                           if typo else "เช็คว่าใครขับจริง (รหัส / เบอร์โทรในไฟล์มาจากชื่อในตารางปั๊ม)"))
        for rk in {_k(r["ref"]) for r in rs if r.get("ref")}:
            extra = {}
            for b, zz in idx:
                if _k(zz[ZI["ref"]]) == rk and b and _nz(b) not in used.get(rk, set()):
                    extra.setdefault(_nz(b), b)
            if extra:
                names = ", ".join(f"{b} {(ref['dest'].get(_k(b)) or [''])[0]}".strip() for b in extra.values())
                _zc(first, "dest", "ref", f"ZOILE30 Reference {rk.upper()} มีปลายทาง {names} ที่ไม่อยู่ในเที่ยวนี้ของตารางปั๊ม "
                    "— ยอดขนของจุดนั้นจะไม่อยู่ในไฟล์ เช็คว่าตารางตกหล่น หรือ SAP มีจุดเกิน")
    if zl is None:
        return
    mine = {_k(r["vno"]) for r in rows if r.get("vno")}
    allref = {_k(r["ref"]) for r in rows if r.get("ref")}
    left = {}
    for b, z in idx:
        rk = _k(z[ZI["ref"]])
        if not rk or rk in allref or z[ZI["pdate"]] != d or z[ZI["ship"]] in tships:
            continue
        vno = vno_from_name(z[ZI["vdesc"]])
        if _k(vno) not in mine:
            continue    # ZOILE30 มีงานทั้งบริษัท (ทุก Fleet / ลูกค้า) -> เทียบเฉพาะรถที่อยู่ในตารางปั๊มรอบนี้ (ข้อมูลจริง 23 ธ.ค.: ~490 Reference ของรถอื่น)
        e = left.setdefault(rk, {"ref": z[ZI["ref"]], "vno": vno, "veh": z[ZI["vdesc"]] or z[ZI["veh"]], "codes": {}})
        if b:
            e["codes"].setdefault(_nz(b), f"{b} {(ref['dest'].get(_k(b)) or [''])[0]}".strip())
    for e in left.values():
        other = _k(e["vno"]) in other_vnos
        zl.append({"cat": "extra", "trip": "", "tripNo": "", "vno": e["vno"],
                   "msg": f"ZOILE30 มี Reference {e['ref']} รถ {e['vno'] or '-'} ({e['veh']}) ปลายทาง {', '.join(e['codes'].values()) or '-'} "
                          "วันที่โหลดนี้ แต่ไม่มีในตารางปั๊มรอบนี้ — "
                          + ("รถคันนี้มีในตารางปั๊มรอบอื่นด้วย น่าจะเป็นงานรอบนั้น" if other
                             else "ถ้าเป็นงานรอบอื่น (ยังไม่ได้อัพตารางรอบนั้น) ไม่ต้องทำอะไร ถ้าไม่ใช่ ให้เพิ่มในตารางปั๊มแล้วอัพใหม่")})


def _apply_ref(ref, by_ref, row, z, how=""):
    """ใส่ Reference ของแถว ZOILE30 z ให้จุดส่ง: ต้นทางจาก Route + ยอดขน = SUMIFS(Delivery Qty, Reference, Ship to มีรหัสนี้, ผลิตภัณฑ์)"""
    row["ref"] = z[ZI["ref"]]
    if how:
        _iss(row, "ref", how, "warn")
    route = (by_ref.get(_k(row["ref"])) or [z])[0][ZI["route"]]
    row["origin"] = ref["origin"].get(_k(route[:3]), "")
    if not row["origin"]:
        _iss(row, "origin", f"ไม่พบรหัสต้นทาง {route[:3] or '(ว่าง)'} ในแท็บ List (คอลัมน์ F)")
    q = [0.0] * 6
    for r in by_ref.get(_k(row["ref"]), []):
        pi = _pidx(r[ZI["mat"]])
        if pi is not None and _nz(row["code"]) in _k(r[ZI["shipto"]]):
            q[pi] += r[ZI["qty"]] or 0
    row["q"] = [round(x, 3) for x in q]
    row["total"] = round(sum(q), 3)
    if not row["total"]:
        _iss(row, "total", "ยอดขนเป็น 0", "warn")


def _ref_by_code(ref, idx, by_ref, rows, nomatch):
    """Got 2026-12-23 "ใน Zoil30 มีข้อมูล ตัวนี้ด้วย ให้ แมท กับปลายทางในตารางปั๊มด้วย":
    รหัสปลายทาง + ทะเบียนหัว ไม่ตรง (เช่น ตารางปั๊มกับ SAP สลับรถกัน) -> หา Reference ด้วยรหัสปลายทางอย่างเดียว
    ใช้ได้เมื่อรหัสนี้อยู่ใน Reference เดียวที่ยังไม่มีจุดส่งไหนใช้ (หลายอัน = ไม่เดา ให้พิมพ์เอง) แล้วขึ้นเหลืองบอกรถใน ZOILE30"""
    if not nomatch:
        return
    used = {(_k(r["ref"]), _nz(r["code"])) for r in rows if r.get("ref") and r.get("code")}
    for row in nomatch:
        cands = {}
        for b, z in idx:
            k = _k(z[ZI["ref"]])
            if z[ZI["ref"]] and _nz(b) == _nz(row["code"]) and (k, _nz(row["code"])) not in used:
                cands.setdefault(k, z)
        if len(cands) != 1:
            if len(cands) > 1:
                msg = (f"ไม่พบใน ZOILE30 (รหัสปลายทาง + ทะเบียนหัว) · รหัส {row['code']} มีใน ZOILE30 "
                       f"{len(cands)} Reference ({', '.join(z[ZI['ref']] for z in cands.values())}) "
                       "ของรถคันอื่น — เลือกเองไม่ได้ ให้เช็คเบอร์รถในตารางปั๊ม")
                row["iss"]["ref"] = ["bad", msg]
            continue
        k, z = next(iter(cands.items()))
        used.add((k, _nz(row["code"])))
        del row["iss"]["ref"]
        veh = z[ZI["vdesc"]] or z[ZI["veh"]]
        zv = vno_from_name(z[ZI["vdesc"]])
        _apply_ref(ref, by_ref, row, z, f"ทะเบียนไม่ตรง: ใน ZOILE30 ปลายทางนี้อยู่กับรถ {zv or '-'} ({veh}) "
                                        f"แต่ตารางปั๊มเป็นรถ {row['vno'] or '-'} ({row['head'] or '-'}) — จับคู่ด้วยรหัสปลายทาง "
                                        "เช็คว่าตารางปั๊มหรือ SAP สลับรถกันหรือไม่")


def b100_rows_for(rows, d):
    """แถว Data_All (A:W ค่าดิบ) ของวันที่โหลด d ที่มี REF เรียงแบบแท็บซ่อน B100 (วันส่ง, เวลาส่ง, ปลายทาง, เบอร์รถ)"""
    want = _serial(date.fromisoformat(d))
    out = []
    for r in rows:
        n = _num(_at(r, 0))
        if n is None or int(n) != want or not _t(_at(r, 4)):
            continue
        out.append(list(r))
    big = float("inf")
    out.sort(key=lambda r: (_num(_at(r, 2)) if _num(_at(r, 2)) is not None else big,
                            _num(_at(r, 3)) if _num(_at(r, 3)) is not None else big, _k(_at(r, 6)), _sortkey(_at(r, 7))))
    return out


def build_b100(ref, data, d, rnd, hm):
    """งาน B100 (loadB100Data): 1 REF = 1 เที่ยว 1 จุดส่ง, ต้นทาง = List!G30, เวลาส่ง = โหลด + STD.Time:B100"""
    load = _combine(d, hm)
    rows = []
    for n, r in enumerate(data, 1):
        row = _row("b100", rnd, f"B:{n}")
        row.update(ref=_t(_at(r, 4)), load=_fmt(load), origin=ref["g30"], dest=_t(_at(r, 6)), vno=_t(_at(r, 7)),
                   n1=_t(_at(r, 8)), n2=_t(_at(r, 9)))
        c = ref["byname"].get(_k(row["dest"]))
        row["code"] = c[0][0] if c else ""
        if not row["code"]:
            _iss(row, "code", "ไม่พบชื่อปลายทางในแท็บ List (คอลัมน์ O) — ในชีตเดิมแถวนี้จะไม่ถูกส่งออก")
        row["depot"] = ref["depotOf"].get(_k(row["dest"]), "")
        _fill_vp(ref, row)
        qty = _num(_at(r, 22)) or 0
        row["total"] = qty
        days = ref["stdB"].get(_k(row["dest"]))
        if days is None:
            _iss(row, "deliver", f"ไม่พบปลายทาง {row['dest']} ในแท็บ STD.Time:B100")
        row["deliver"] = _fmt(_plus(load, days)) if days is not None else ""
        rows.append(row)
    _number_trips(rows)
    return rows


def build_tms(ref, rows):
    """แผน TMS (TMS.gs): 1 Reference = 1 Trip ตามลำดับแถว / ลานจอด + โรงจ่ายต้นทาง (กฎ Seq1/2 ใน List)
    / ปลายทาง (สถานี = ทุกจุด +60 นาที, B100 = กฎ Seq3/4 ของปลายทาง) / จุดจบงาน
    ต่างจากเดิม: ต้นทาง/ปลายทางที่ไม่มีกฎ = ข้ามเที่ยวนั้นแล้วแจ้ง (เดิมหยุดทั้งรายงาน), เวลาอยู่ในจุด = List AQ (เดิมใช้ 60 เสมอ)"""
    trips, order = {}, []
    for i, r in enumerate(rows):
        if not r.get("ref"):
            continue
        if r["ref"] not in trips:
            trips[r["ref"]] = []
            order.append(r["ref"])
        trips[r["ref"]].append((i, r))
    out, skipped = [], []
    rule = lambda name, seq: ref["rules"].get(f"{_k(name)}|{seq}")  # noqa: E731

    def push(tref, r0, lic, seq, name, arr, dep):
        out.append({"trip": tref, "tkey": r0["trip"], "kind": r0["kind"], "lic": lic, "seq": seq, "name": name,
                    "arr": _fmt(arr), "dep": _fmt(dep), "dip": "", "stay": int((dep - arr).total_seconds() // 60)})
    for tref in order:
        items = sorted(trips[tref], key=lambda x: (x[1]["seq"], x[0]))
        r0 = items[0][1]
        load = _pdt(r0["load"])
        if not r0["origin"] or not load:
            skipped.append([tref, r0["trip"], "ไม่มีต้นทาง / วันที่เวลาโหลด"])
            continue
        r1, r2 = rule(r0["origin"], 1), rule(r0["origin"], 2)
        if not r1 or not r2:
            skipped.append([tref, r0["trip"], f"ไม่พบกฎ Seq 1/2 ของต้นทาง \"{r0['origin']}\" ในแท็บ List (AN:AQ)"])
            continue
        lic = ref["lic"].get(car_key(r0["vno"]), "")
        dests = [r for _, r in items if r["dest"]]
        if r0["kind"] == "b100":
            miss = [r["dest"] for r in dests if not (rule(r["dest"], 3) and rule(r["dest"], 4))]
            if miss:
                skipped.append([tref, r0["trip"], f"ไม่พบกฎ Seq 3/4 ของปลายทาง \"{miss[0]}\" ในแท็บ List (AN:AQ)"])
                continue
        if not dests:
            skipped.append([tref, r0["trip"], "ไม่มีปลายทาง"])
            continue
        notime = [r["dest"] for r in dests if not _pdt(r["deliver"])]
        if notime:      # ส่งครึ่งเที่ยวเข้า TMS ไม่ได้ -> ข้ามทั้งเที่ยวแล้วแจ้ง
            skipped.append([tref, r0["trip"], f"ปลายทาง \"{notime[0]}\" ยังไม่มีเวลาส่ง"])
            continue
        start = len(out)
        seq = 1
        dep1 = load + timedelta(minutes=r1[1])
        push(tref, r0, lic, seq, r1[0], load, dep1)
        arr2 = dep1 + timedelta(minutes=GAP_MIN)
        dep2 = arr2 + timedelta(minutes=r2[1])
        push(tref, r0, lic, seq + 1, r2[0], arr2, dep2)
        seq += 2
        last = None
        for r in dests:
            arr = _pdt(r["deliver"])
            if r0["kind"] == "b100":
                r3, r4 = rule(r["dest"], 3), rule(r["dest"], 4)
                dep3 = arr + timedelta(minutes=r3[1])
                push(tref, r0, lic, seq, r3[0], arr, dep3)
                arr4 = dep3 + timedelta(minutes=GAP_MIN)
                dep4 = arr4 + timedelta(minutes=r4[1])
                push(tref, r0, lic, seq + 1, r4[0], arr4, dep4)
                seq += 2
                last = max(last, dep4) if last else dep4
            else:
                dep = arr + timedelta(minutes=DEST_DUR_MIN)
                push(tref, r0, lic, seq, r["dest"], arr, dep)
                seq += 1
                last = max(last, dep) if last else dep
        if last:
            fa = last + timedelta(minutes=FINAL_GAP_MIN)
            push(tref, r0, lic, seq, FINAL_NAME, fa, fa + timedelta(minutes=FINAL_DUR_MIN))
        for a, b in zip(out[start:], out[start + 1:]):     # DIP_Min = นาทีจากเวลาออกจุดก่อนหน้า (เที่ยวเดียวกัน)
            b["dip"] = int((_pdt(b["arr"]) - _pdt(a["dep"])).total_seconds() // 60)
    return out, skipped


def _summary(rows):
    trips = {r["trip"] for r in rows}      # 1 แถวตารางปั๊ม / 1 Reference = 1 เที่ยว
    bad = sum(1 for r in rows if any(v[0] == "bad" for v in r["iss"].values()))
    warn = sum(1 for r in rows if r["iss"] and not any(v[0] == "bad" for v in r["iss"].values()))
    return {"rows": len(rows), "trips": len(trips), "vehicles": len({r["vno"] for r in rows if r["vno"]}),
            "total": round(sum(r["total"] or 0 for r in rows), 3), "bad": bad, "warn": warn}


def _read_b100(d, notes, plan):
    """งาน B100: อ่านชีต Data_All โดยตรง / อ่านไม่ได้ = ใช้แท็บซ่อน B100 ในชีต Planning (ซึ่งกรองตามวันที่ใน Upload : B100)"""
    try:
        sh = Sheets(config.B100_SHEET_ID)
        rows = sh.get("Data_All", "A3:W", "UNFORMATTED_VALUE")
        return b100_rows_for(rows, d), "ชีต Data_All"
    except SheetsError as e:
        first = str(e)
    try:
        rows = plan.get("B100", "C2:Y", "UNFORMATTED_VALUE")
    except SheetsError as e:
        notes.append(f"อ่านงาน B100 ไม่ได้: {_sheet_err(SheetsError(first), 'ชีต Data_All')} / {e}")
        return [], ""
    out = b100_rows_for(rows, d)
    notes.append("อ่านชีต Data_All ไม่ได้ (ยังไม่ได้แชร์ให้บัญชีบริการ) ใช้แท็บ B100 ในชีต Planning แทน"
                 + ("" if out else " — แต่แท็บนั้นตั้งวันที่ไว้คนละวัน (ช่อง B2 ของ Upload : B100) จึงไม่มีงาน B100"))
    return out, "แท็บ B100 (ชีต Planning)"


def _z30_date_note(z30, d, notes):
    if not z30:
        return
    pds = {r[ZI["pdate"]] for r in z30 if r[ZI["pdate"]]}
    if pds and d not in pds:
        notes.append(f"ZOILE30 ไม่มีงานวันที่โหลด {thai_date(d)} (ในไฟล์มี {thai_date(min(pds))} ถึง {thai_date(max(pds))})"
                     " — งานที่ไม่อยู่ใน ZOILE30 จะไม่มี Reference No. / ยอดขน · เช็คว่าอัพ ZOILE30 ถูกวันไหม")


def thai_date(d):
    try:
        x = date.fromisoformat(d)
    except (TypeError, ValueError):
        return str_(d)
    return f"{x.day}/{x.month}/{x.year + 543}"


def build(user, kind, d="", rnd="", hm="", overrides=None, sh=None, b100=None, merge=False):
    """สร้างแผนทีละประเภท
    - transfer: ZOILE12 + ZOILE30 ตามวันที่ d รอบ rnd เวลาโหลด hm
    - station: ตารางงานปั๊มที่อัพไว้ของวันที่ d รอบ rnd (ว่าง = ตามไฟล์ · เวลาตามไฟล์) + ZOILE30 (Reference / ยอดขน) + แผน TMS
    - b100: Data_All ตามวันที่ d รอบ rnd เวลาโหลด hm + แผน TMS"""
    _guard(user)
    if kind not in KINDS:
        raise AppError("ประเภทงานไม่ถูกต้อง")
    overrides = dict(overrides) if isinstance(overrides, dict) else {}
    std_choice = overrides.pop("_std", None)
    notes, src = [], {}
    sh = _plan_sheet(sh)
    if kind == "station":
        pump, pat = _load("pump")
        if not pump:
            raise AppError("ยังไม่ได้อัพไฟล์ตารางจัดส่งงานปั๊ม")
        info = (db.one("select info from tms_store where k='pump'") or {}).get("info") or {}
        # Got 2026-12-23 "ของงานปั๊มให้มีแบบนี้ด้วย": เลือกวันที่ + รอบ ได้เหมือนงานโอน (ไม่เลือก = ตามไฟล์)
        # สร้างเฉพาะเที่ยวของไฟล์ที่เป็นวันที่ + รอบนั้น · เวลาถึงจุดโหลด / ถึงปั๊ม ยังตามไฟล์
        sets = _pump_sets(info, len(pump))
        d = str_(d) or info.get("date", "")
        rnd = re.sub(r"\D", "", str_(rnd)) or info.get("round", "1")
        validate_date(d)
        cur = next((x for x in sets if x["date"] == d and x["round"] == rnd), None)
        if not cur:
            raise AppError(f"ไม่มีตารางปั๊มของวันที่ {thai_date(d)} รอบ {rnd} — ที่อัพไว้: "
                           + " / ".join(f'{thai_date(x["date"])} รอบ {x["round"]} ({x["trips"]} เที่ยว)' for x in sets)
                           + " · เลือกวันที่ / รอบให้ตรง หรืออัพตารางปั๊มของวันนั้นในขั้นที่ ①")
        idate, iround = info.get("date", ""), info.get("round", "1")
        other_vnos = {_k(p["vno"]) for p in pump if p.get("vno") and (p.get("pd") or idate) == d
                      and (p.get("pr") or iround) != rnd}
        pump = [p for p in pump if (p.get("pd") or idate, p.get("pr") or iround) == (d, rnd)]
        src["pump"] = {**info, "at": pat[:16], "set": cur}
        others = [x for x in sets if x is not cur]
        if others:
            notes.append("ไม่รวมตารางปั๊มของ " + " / ".join(f'{thai_date(x["date"])} รอบ {x["round"]} ({x["trips"]} เที่ยว)' for x in others)
                         + " ที่อัพไว้ด้วย — ถ้าต้องการ ให้เลือกวันที่ / รอบนั้นแล้วกดสร้างอีกครั้ง")
        if not cur.get("roundFound"):
            notes.append("ไม่พบรอบงานในชื่อไฟล์ / หัวกระดาษ ใช้รอบ 1 — รอบนี้จะไปอยู่ในชื่อไฟล์ Excel และหมายเหตุในแท็บอัพงาน "
                         "ถ้าไม่ใช่รอบ 1 ให้ใส่ \"รอบ2\" ในชื่อไฟล์หรือหัวกระดาษแล้วอัพใหม่")
        nod = cur.get("nodest") or []
        if nod:
            notes.append(f"ไม่สร้างงาน {len(nod)} คันที่ยังไม่มีปลายทางในตาราง (เบอร์รถ {', '.join(nod[:15])}"
                         f"{' …' if len(nod) > 15 else ''}) — รถเหล่านี้ไม่อยู่ในไฟล์และแผน TMS "
                         "ถ้ามีงานแล้ว ให้ใส่ปลายทางในตารางแล้วอัพใหม่")
    else:
        validate_date(d)
        rnd = re.sub(r"\D", "", str_(rnd)) or "1"
    # Got 2026-12-22: งานโอน เลือกวันที่ + รอบ (เวลาโหลด / เวลาถึง ตามตารางงานโอน ไม่มีในตาราง = 08:00)
    # / B100 เหมือนเดิม (วันที่ + รอบ + เวลาโหลดที่เลือก)
    hm = (_hm(hm) or DEFAULT_TIME) if kind == "b100" else DEFAULT_TIME
    ref = _ref_for_build(user, sh, notes)
    out = {"kind": kind, "date": d, "round": rnd, "time": hm if kind == "b100" else "", "notes": notes, "src": src}
    if kind in ("transfer", "station"):
        z30, z30at = _load("z30")
        z30 = z30 or []
        src["z30"], src["z30at"] = len(z30), z30at[:16]
        if not z30:
            notes.append("ยังไม่มี ZOILE30 — " + ("งานโอนคลังสร้างไม่ได้" if kind == "transfer"
                                                    else "งานปั๊มจะไม่มี Reference No. / ยอดขน และแผน TMS"))
        _z30_date_note(z30, d, notes)
    if kind == "transfer":
        z12, z12at = _load("z12")
        z12 = z12 or []
        src["z12"], src["z12at"] = len(z12), z12at[:16]
        if not z12:
            notes.append("ยังไม่มี ZOILE12 — หารถของแต่ละ Shipment ไม่ได้ งานโอนจะไม่มีเบอร์รถ / พขร.")
        sched, sat = _load("tsched")
        if sched:
            tin = (db.one("select info from tms_store where k='tsched'") or {}).get("info") or {}
            src["tsched"] = {**tin, "at": sat[:16]}
        if not sched:
            notes.append(f"ยังไม่ได้อัพตารางงานโอน — เวลาโหลดทุกเที่ยวใช้ {DEFAULT_TIME} น. และเวลาถึงใช้เวลามาตรฐาน "
                         "(อัพตารางงานโอนในขั้นที่ ③ ถ้าต้องการเวลา / รอบตามตาราง)")
        extra = {}
        rows = build_transfer(ref, z12, z30, d, rnd, hm, sched or None, notes, bool(merge), extra)
        out["other"], out["merged"] = extra.get("other") or {}, bool(merge and extra.get("other"))
        out["zcmp"] = zc_collect(rows, extra.get("zl")) if sched else None
    elif kind == "station":
        z12, _ = _load("z12")
        zl = []
        rows = build_station(ref, pump, z30, d, rnd, None, overrides, zl, {r[0] for r in z12 or [] if r and r[0]}, other_vnos)
        out["zcmp"] = zc_collect(rows, zl) if z30 else None
    else:
        if b100 is None:
            b100, src["b100"] = _read_b100(d, notes, sh)
        else:
            b100, src["b100"] = b100_rows_for(b100, d), "ทดสอบ"
        rows = build_b100(ref, b100, d, rnd, hm)
    if kind in ("transfer", "station"):
        out["std"] = check_std(rows, ref, std_choice)
        out["std"]["cols"], out["std"]["diff"] = ref.get("stdCols") or [], ref.get("stdDiff") or []
    out["rows"], out["sum"] = rows, _summary(rows)
    if kind != "transfer":
        w, skipped = build_tms(ref, rows)
        out["tms"] = {"rows": w, "skipped": skipped}
    return out


# ===================== ไฟล์ Excel =====================
def _clean_rows(rows):
    if not isinstance(rows, list):
        raise AppError("ไม่มีข้อมูลสำหรับสร้างไฟล์")
    if len(rows) > MAX_ROWS_OUT:
        raise AppError(f"ข้อมูลมากเกินไป (เกิน {MAX_ROWS_OUT} แถว)")
    return [r for r in rows if isinstance(r, dict)]


def _int_or(v, keep_text=True):
    s = str_(v)
    if re.fullmatch(r"\d+(\.0+)?", s):
        return int(float(s))
    return s if keep_text and s else None


def file_name(kind, d, rnd):
    """ไม่มีรอบ (งานหลายรอบในไฟล์เดียว) = ไม่ใส่ "_รอบN" ในชื่อ (แท็บอัพงานอ่านรอบจากคอลัมน์รอบงานแทน)"""
    return f"{d}_{FILE_LABEL[kind]}" + (f"_รอบ{rnd}" if rnd else "") + ".xlsx"


def template_xlsx(kind, d, rnd, rows):
    """ไฟล์ Template 27 คอลัมน์ แบบที่ Download.gs ส่งออก (ชื่อแท็บ "Template  โอนคลัง" ...)"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    if kind not in KINDS:
        raise AppError("ประเภทงานไม่ถูกต้อง")
    validate_date(d)
    rnd = re.sub(r"\D", "", str_(rnd))
    rows = _clean_rows(rows)
    wb = Workbook()
    ws = wb.active
    ws.title = f"Template  {TYPE[kind]}"
    ws.append(HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    widths = [11, 9, 15, 20, 13, 20, 9, 11, 20, 13, 9, 13, 13, 22, 22, 12, 12, 14, 14, 9, 11, 11, 11, 11, 11, 11, 12]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    fmts = ["@", "@", "@", 'dd"/"mm"/"yyyy" "hh":"mm', "General", 'dd"/"mm"/"yyyy" "hh":"mm', "0", "@", "@", "@",
            "General", "@", "@", "@", "@", "@", "@", "@", "@", "0"] + ["#,##0"] * 7
    for r in rows:
        q = (r.get("q") or [None] * 6)[:6]
        q += [None] * (6 - len(q))
        vals = [TYPE[kind], re.sub(r"\D", "", str_(r.get("round"))) or rnd or "1", str_(r.get("ref")), _pdt(r.get("load")), str_(r.get("origin")), _pdt(r.get("deliver")),
                _int_or(r.get("seq")), str_(r.get("code")), str_(r.get("dest")), str_(r.get("depot")),
                _int_or(r.get("vno")), str_(r.get("head")), str_(r.get("tail")), str_(r.get("n1")), str_(r.get("n2")),
                str_(r.get("c1")), str_(r.get("c2")), str_(r.get("p1")), str_(r.get("p2")), _int_or(r.get("nd"), False),
                *[_num(x) for x in q], _num(r.get("total"))]
        ws.append([v if v != "" else None for v in vals])
        for j, c in enumerate(ws[ws.max_row]):
            c.number_format = fmts[j]
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), file_name(kind, d, rnd)


def depot_xlsx(rows):
    """ไฟล์ Depot_dd-MM-yyyy_HH-mm.xlsx (exportDepotToExcel): 10 คอลัมน์แรก เป็นข้อความทั้งหมด
    วันที่ dd/MM/yyyy เวลา HH:mm:ss ตามที่ TMS.gs ตั้งใจ"""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    rows = _clean_rows(rows)
    wb = Workbook()
    ws = wb.active
    ws.title = "Template  TMS สถานี"
    ws.append(DEPOT_HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for i, w in enumerate([15, 18, 12, 9, 13, 34, 14, 14, 16, 16], 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w

    def dt(s, part):
        x = _pdt(s)
        return "" if not x else x.strftime("%d/%m/%Y") if part == "d" else x.strftime("%H:%M:%S")
    for r in rows:
        ws.append([str_(r.get("trip")), str_(r.get("lic")), "", str_(r.get("seq")), "", str_(r.get("name")),
                   dt(r.get("arr"), "d"), dt(r.get("arr"), "t"), dt(r.get("dep"), "d"), dt(r.get("dep"), "t")])
    for row in ws.iter_rows():
        for c in row:
            c.number_format = "@"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), "Depot_" + datetime.now(TZ).strftime("%d-%m-%Y_%H-%M") + ".xlsx"


def disposition(name):
    return f"attachment; filename=\"tms.xlsx\"; filename*=UTF-8''{quote(name)}"
