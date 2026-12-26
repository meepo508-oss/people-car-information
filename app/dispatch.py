"""เมนู "จัดรถ" (Got 2026-12-24): จับคู่เที่ยวในตารางปั๊ม (ปลายทางอยู่ข้างบน) กับรถที่ยังไม่มีงาน (เบอร์รถอยู่ข้างล่าง)

ข้อมูลเข้า
- ตารางปั๊ม .xlsx : เก็บไฟล์จริงไว้ทั้งไฟล์ ตอนโหลดออกแก้เฉพาะช่อง เบอร์รถ / ลำดับคนขับ / เวลา ของแถวที่ย้าย สูตรทุกช่องคงเดิม
- KM.xlsx (ไฟล์ส่งออกจาก SAP) : ไฟล์ใหญ่เกินที่ Vercel รับ เบราว์เซอร์จึงอ่านเองแล้วส่งมาเฉพาะช่องที่ใช้ (1 Reference = 1 เที่ยวของรถ 1 คัน)
- ชีต "สถานะรถ real-time" แท็บ DATA : พิกัดรถ -> ระยะถนนสายหลักกลับฟลีตศรีราชา (เส้นทางรถบรรทุก) ÷ 40 กม./ชม.

กฎ (Got 2026-12-24 เรียงตามความสำคัญ) กม. = ขาเดียว ของปั๊มที่ไกลสุดในเที่ยว
1. ขับ 1 คน ไม่ไปสายไกลเด็ดขาด (จัดไม่ได้ = ปล่อยว่าง ขึ้นแดง) ไปสายกลางได้ เลือกเที่ยวที่กม. น้อยสุดก่อน
2. รถต้องกลับถึงฟลีตทันเวลาโหลด ไม่ทัน = เตือนแดง
3. ไม่ให้สายเดิมซ้ำติดกัน (ใกล้-ใกล้ / ไกล-ไกล) โดยเฉพาะ 3 รอบ
   ขับ 1 คน = สลับ ใกล้ - กลาง
   ยกเว้นรถประเภท "ปั๊มศรีราชา" ไปสายใกล้ได้ตลอด แต่ให้สลับระยะสั้น / ยาวในสายใกล้
   และถ้ากม. น้อยกว่ากลุ่มทั้งที่วิ่งต่อเนื่อง (ไม่ใช่น้อยเพราะจอดหายไป) ขยับไปสายกลางบ้าง
4. เลือกรถที่เวลาตั้งไว้ใกล้เวลาโหลดที่สุด ถ้าต้องเลื่อนเร็วขึ้น เอาคันที่อยู่ใกล้ฟลีตก่อน / รถที่วิ่งน้อยในเดือนนี้ได้สายยาวก่อน

รถถึงจุดโหลดจริง (Got 2026-12-26) = ช่องที่เห็นในแอปเท่านั้น ไม่ลงไฟล์ Excel: ถึงแล้วกี่โมง (จากชีตพิกัด) หรือน่าจะถึงกี่โมง

ไฟล์ที่ใส่รถมาแล้ว (Got 2026-12-25 "ถ้าจัดให้แล้วแก้ให้ดูหน่อย แล้วบอกแก้จากเก่าเป็นใหม่")
= ตรวจตามกฎข้างบน แก้เฉพาะเที่ยวที่ผิดกฎโดยสลับรถให้น้อยที่สุด แล้วบอก เดิม -> ใหม่ เพราะอะไร / เที่ยวที่เลยเวลาโหลดแล้วไม่แก้
"""
import base64
import io
import json
import re
import time
import zipfile
from collections import Counter
from datetime import datetime, timedelta
from math import asin, cos, radians, sin, sqrt
from statistics import median
from urllib.parse import quote
from urllib.request import Request, urlopen

from . import config, db
from .service import TZ, AppError, master_cfg, now_, read_master, str_
from .sheets import Sheets, SheetsError
from .tms import _fmt, _guard, _load, _pdt, _pump_header, _save, _t, archive_table, parse_when

NEAR_MAX, MID_MAX = 200, 400            # กม.: ใกล้ 1-200 / กลาง 201-400 / ไกล 401+
BAND_TH = {"near": "ใกล้", "mid": "กลาง", "far": "ไกล"}
# ไฟล์ KM ที่ส่งออกจาก SAP ตรงๆ ไม่มีช่อง "ต้นทาง" -> ดูจาก Transport Plan Pt (เทียบกับไฟล์ที่ทีมเติมต้นทางเอง 21,945 แถว ธ.ค. 2026)
# 1133 / 1233 (Fleet SR) มีหลายต้นทางปนกัน จึงไม่ใช้เป็นระยะของปั๊ม
ORG_TPP = {"1119": "TOP SR", "1219": "TOP SR", "1113": "คลังNK", "1213": "คลังNK"}
MAX_PUMP = 3 * 1024 * 1024
MAX_KM_ROWS = 60_000
FLEET = (13.117093, 101.015555)         # พิกัดฟลีตศรีราชา (ค่าเดียวกับชีตสถานะรถ)
ROAD_FACTOR = 1.3                       # ระยะตรง -> ระยะถนนโดยประมาณ (ใช้เฉพาะปั๊มที่ไม่มีกม. ในไฟล์ KM)
SPEED = 40                              # กม./ชม. (Got)
VALHALLA = "https://valhalla1.openstreetmap.de/"
OSRM = "https://router.project-osrm.org/table/v1/driving/"
SR_TYPE = "ปั๊มศรีราชา"                    # ประเภทรถในชีตข้อมูลรถ
LOW_KM = 0.95                           # ปั๊มศรีราชา "กม. น้อย" = อยู่ใน 1/4 ล่างของกลุ่ม และต่ำกว่า 95% ของค่ากลาง
RUN_DAYS, RUN_MIN, RUN_GAP = 14, 8, 3   # วิ่งต่อเนื่อง = 14 วันล่าสุดวิ่งอย่างน้อย 8 วัน และไม่หยุดเกิน 3 วันติด

# น้ำหนักของกฎ (มาก = เลี่ยงมาก)
FORBID = 10 ** 9
C_EMPTY, C_LATE, C_FIXED, C_SINGLE_MID, C_ALT_MID, C_TURN_MID = 10 ** 7, 10 ** 6, 3 * 10 ** 6, 10 ** 5, 12000, 4000
C_REPEAT, C_REPEAT3, C_MIDMID, C_EARLY = 2 * 10 ** 4, 5 * 10 ** 4, 4000, 3000
C_LATER_H, C_EARLY_H, C_NOGPS, C_DOUBLE_NEAR, C_UNKNOWN = 400, 800, 3000, 1500, 2000
C_MID_KM, C_SR_VARY, C_AWAY_KM, C_SLOTS = 150, 3000, 15, 1000
# แก้รถที่ใส่มาแล้ว: เปลี่ยน 1 เที่ยว / รถที่มีใบงานใน SAP วันนั้นแล้ว (เปลี่ยนแล้วต้องไปแก้ใน SAP ด้วย)
C_CHANGE, C_HASREF = 5000, 3 * 10 ** 4
# ป้ายเตือนที่แก้ได้ด้วยการเปลี่ยนรถ -> ความหนักของปัญหา (ป้ายอื่น เช่น ไม่มีพิกัด ไม่ใช่เหตุให้เปลี่ยนรถ)
FIXABLE = ((re.compile("^ขับ 1 ไปไกล"), C_EMPTY * 4), (re.compile("^ช่องไม่ตรง"), C_FIXED), (re.compile("^ไม่ทันโหลด"), C_LATE),
           (re.compile(r"ซ้ำ 2 รอบ$"), C_REPEAT), (re.compile(r"ซ้ำ \d+ รอบ$"), C_REPEAT3))
KM_KEEP = 62                            # วัน: จำเที่ยวเก่าจากไฟล์ KM ที่อัพก่อนหน้า (ไฟล์ใหม่บางครั้งมีแค่วันเดียว)
# จุดโหลดของแต่ละต้นทาง: พิกัดกลางของรถที่จอดอยู่จริงในชีตพิกัด 26 ธ.ค. 2026 + ชื่อโรงจ่ายที่ชีตเขียน
LOADS = {"TOP SR": ((13.10993, 100.91335), "ไทยออยล์"), "คลังNK": ((14.36011, 100.87849), "หนองแค"), "คลังLLK": ((13.92421, 100.70233), "ลำลูกกา")}
AT_LOAD_KM, HOME_KM = 2, 3              # กม.: ถือว่าอยู่ที่จุดโหลด / อยู่ที่ฟลีต
ARR_BEFORE, ARR_AFTER = 10, 12          # ชม.: เวลาเข้าคลังที่นับเป็นของเที่ยวนี้ (26 ธ.ค. รถเข้าก่อนเวลาในตารางได้ถึง 9:40 ชม. ช้าสุด 5 ชม.)
PUMP_VER = 3                            # รูปแบบที่ parse_pump_open เก็บ


def _n(v):
    try:
        f = float(str_(v).replace(",", "").strip())
        return f if f == f and abs(f) < 1e7 else None
    except ValueError:
        return None


def _vno(v):
    s = re.sub(r"\.0+$", "", _t(v)).strip()
    return str(int(s)) if s.isdigit() else s       # "097" ในชีตพิกัด = 97 ในตารางปั๊ม


def band(km):
    return "" if not km else "near" if km <= NEAR_MAX else "mid" if km <= MID_MAX else "far"


# ===================== ชื่อปั๊ม -> กม. =====================
JUNK_RE = re.compile(r"(?:น้ำมัน)?ด่วน(?:มาก|พิเศษ|ที่สุด)?|รอ\s*แก้ไข.*$|รอบ\s*(?:ที่\s*)?\d+|\d+\s*ช่อง|!+")
CO_RE = re.compile(r"บริษัท|บมจ\.?|บจก\.?|หจก\.?|\(?มหาชน\)?|จำกัด")
SLOT_RE = re.compile(r"(\d+)\s*ช่อง")
FLEET_NAMES = {"น้ำมันเข้าฟลีตศรีราชา", "ฟลีตศรีราชา", "เข้าฟลีตศรีราชา", "น้ำมันเข้าฟรีตศรีราชา"}


def name_key(s):
    s = re.sub(r"^(PT[CG])-(STA-)?", "", _t(s).strip(), flags=re.I)
    s = CO_RE.sub("", JUNK_RE.sub("", s))
    s = re.sub(r"\(.*?(\)|$)", "", s)
    return re.sub(r"[\s.\-]", "", s)


def split_dest(raw):
    return [x for x in (p.strip() for p in JUNK_RE.sub("", _t(raw)).split("+")) if x]


def _origin(pick):
    p = _t(pick)
    return "คลังLLK" if "ลำลูกกา" in p or "LLK" in p.upper() else "คลังNK" if "หนองแค" in p else "TOP SR"


def _line_km(p, q):
    a, b, c, d = map(radians, (*p, *q))
    h = sin((c - a) / 2) ** 2 + cos(a) * cos(c) * sin((d - b) / 2) ** 2
    return 2 * 6371 * asin(sqrt(h))


def _road_est(lat, lng):
    return round(_line_km(FLEET, (lat, lng)) * ROAD_FACTOR)


class KmBook:
    """กม. ขาเดียวของแต่ละปั๊มจากต้นทางนั้น (จากเที่ยวจริงในไฟล์ KM) / ไม่มี = ประมาณ แล้วบอกว่าประมาณ"""

    def __init__(self, stations, coords):
        self.km = {}
        self.base = {}
        for org, name, km in stations:
            k = name_key(name)
            if "ขนส่งศรีราชา" in k:
                k = "ฟลีตศรีราชา"
            o = self.km.setdefault(org, {})
            o[k] = min(o.get(k, km), km)
            self.base.setdefault(org, {}).setdefault(re.sub(r"\d+$", "", k), []).append(km)
        self.coords = {}
        for name, lat, lng in coords:
            self.coords.setdefault(name_key(name), (lat, lng))

    def find(self, org, name):
        """-> (km, "" | วิธีประมาณ)"""
        k = name_key(name)
        if k in FLEET_NAMES:
            k = "ฟลีตศรีราชา"
        o = self.km.get(org, {})
        for x in (k, k + "1", re.sub(r"(?<=\D)1$", "", k)):
            if x in o:
                return o[x], ""
        for x in (k, k + "1"):
            if x in self.coords and org == "TOP SR":
                return _road_est(*self.coords[x]), "ประมาณจากพิกัดปั๊ม"
        b = self.base.get(org, {}).get(re.sub(r"\d+$", "", k))
        if b:
            return round(sum(b) / len(b)), "ใช้ค่าเฉลี่ยของปั๊มชื่อเดียวกัน"
        return (19, "ประมาณ") if k == "ฟลีตศรีราชา" else (None, "")


# ===================== อัพไฟล์ KM (แถวย่อจากเบราว์เซอร์) =====================
def parse_km(rows):
    """แถวย่อ [ref, เบอร์รถ, วันที่ yyyy-mm-dd, เวลาเริ่มโหลด, Distance, กิโลวิ่ง, Ship to Name, ต้นทาง]
    -> {trips: [[เบอร์รถ, วัน, เวลา, กม.ขาเดียว, ปลายทางสุดท้าย, ref]], stations: [[ต้นทาง, ชื่อ, กม.]]}"""
    refs, st, bad = {}, {}, 0
    for r in rows:
        if not isinstance(r, (list, tuple)) or len(r) < 8:
            bad += 1
            continue
        ref, vno, day, tm, dist, run, ship, org = (str_(x).strip() for x in r[:8])
        vno, km = _vno(vno), _n(dist)
        org = ORG_TPP.get(org, "อื่น " + org) if org.isdigit() or not org else org
        if not ref or not vno or not re.fullmatch(r"\d{4}-\d\d-\d\d", day):
            bad += 1
            continue
        e = refs.setdefault((ref, vno), {"d": day, "t": tm[:5], "km": 0, "run": 0, "to": "", "far": -1})
        if (day, tm[:5]) < (e["d"], e["t"]) and tm:
            e["d"], e["t"] = day, tm[:5]
        e["run"] = max(e["run"], _n(run) or 0)
        if km and km > 0:
            e["km"] = max(e["km"], km)
            if km > e["far"]:
                e["far"], e["to"] = km, re.sub(r"^PT[CG]-(STA-)?", "", ship)[:40]
            if ship:
                k = (org, ship)
                st[k] = min(st.get(k, km), km)
    trips = [[v, e["d"], e["t"], round(e["run"] / 2) if e["run"] else round(e["km"]), e["to"], ref]
             for (ref, v), e in refs.items()]
    trips.sort(key=lambda x: (x[0], x[1], x[2], x[5]))
    return {"trips": trips, "stations": [[o, n, round(k)] for (o, n), k in sorted(st.items())]}, bad


TAB_PUMP, TAB_KM = "จัดรถ : ตารางปั๊ม", "จัดรถ : KM"      # แท็บในชีต TMS (Got 2026-12-24 "เอาข้อมูลไปฝากไว้ ชีต TMS ถ้าอัพใหม่ก็ลบของเก่า")
KM_HEAD = ["Reference", "เบอร์รถ", "วันที่", "เวลา", "กม. ขาเดียว (Distance)", "กิโลวิ่ง", "ปลายทาง", "ต้นทาง / Plan Pt"]


def _km_row(r):
    r = [str_(x) for x in (list(r) + [""] * 8)[:8]]
    d = r[2].split("-")
    num = lambda x: x if _n(x) is None else _n(x)  # noqa: E731
    return [r[0], _vno(r[1]), "/".join(reversed(d)) if len(d) == 3 else r[2], r[3], num(r[4]), num(r[5]), r[6], r[7]]


def merge_km(old, new):
    """ไฟล์ KM ใหม่แทนข้อมูลของวันที่มีในไฟล์นั้น / วันอื่นใช้ของเดิมต่อ (ไม่งั้นไฟล์ที่มีแค่วันเดียวทำให้เช็คสายซ้ำไม่ได้)"""
    if not old:
        return new
    days, refs = {t[1] for t in new["trips"]}, {t[5] for t in new["trips"]}
    top = max(days | {t[1] for t in old["trips"]})
    first = (datetime.strptime(top, "%Y-%m-%d") - timedelta(days=KM_KEEP)).strftime("%Y-%m-%d")
    trips = [t for t in old["trips"] if t[1] >= first and t[1] not in days and t[5] not in refs] + new["trips"]
    trips.sort(key=lambda x: (x[0], x[1], x[2], x[5]))
    st = {}
    for o, n, k in old["stations"] + new["stations"]:
        st[(o, n)] = min(st.get((o, n), k), k)
    return {"trips": trips, "stations": [[o, n, k] for (o, n), k in sorted(st.items())]}


def upload_km(user, name, rows, names=None, sh=None):
    """names = รายชื่อปลายทางไม่ซ้ำ (แถวส่งมาเป็นลำดับในรายชื่อนี้ ให้ข้อมูลเล็กลง)"""
    _guard(user)
    if isinstance(names, list) and isinstance(rows, list):
        rows = [[*r[:6], names[r[6]], r[7]] if isinstance(r, list) and len(r) > 7 and isinstance(r[6], int) and 0 <= r[6] < len(names) else r
                for r in rows]
    if not isinstance(rows, list) or not rows:
        raise AppError('ไม่พบข้อมูลในไฟล์ KM (ต้องมีแท็บที่มีหัว Reference / เบอร์รถ / Distance / Scheduling end)')
    if len(rows) > MAX_KM_ROWS:
        raise AppError("ไฟล์ KM มีแถวมากเกินไป ให้ตัดเหลือ 1-2 เดือนล่าสุด")
    data, bad = parse_km(rows)
    if not data["trips"]:
        raise AppError("อ่านไฟล์ KM แล้วไม่มีเที่ยวที่ใช้ได้เลย (Reference / เบอร์รถ / วันที่ ว่าง)")
    days = [t[1] for t in data["trips"]]
    f0, f1, n = min(days), max(days), len(data["trips"])
    data = merge_km(_load("dsp_km")[0], data)
    days = [t[1] for t in data["trips"]]
    info = {"name": str_(name)[:120], "trips": len(data["trips"]), "vehicles": len({t[0] for t in data["trips"]}),
            "from": min(days), "to": max(days), "bad": bad, "nokm": sum(1 for t in data["trips"] if not t[3]),
            "file": {"from": f0, "to": f1, "trips": n}}
    _save("dsp_km", data, info, user)
    ar = archive_table(user, TAB_KM, [KM_HEAD] + [_km_row(r) for r in rows if isinstance(r, list)], "ไฟล์ KM (จัดรถ)", info["name"],
                       n, f"{f0} ถึง {f1}", "", sh)
    return {**state(user), "archive": ar}


# ===================== อัพตารางปั๊ม =====================
def _ndrivers(*names):
    return sum(1 for x in names if _t(x) not in ("", "0", "0.0"))


def _k12(v):
    """ช่อง พขร.1 / พขร.2 = ลำดับคนขับ (1 หรือ 2) ช่องแรกคือคนโหลด"""
    n = _n(v)
    return int(n) if n in (1, 2) else None


def parse_pump_open(raw, name):
    """-> {date, round, sheet, head, trips:[...], vehicles:[...]}
    เที่ยว = แถวที่มีลำดับเป็นตัวเลข + ปลายทาง / รถรอจัด = แถวที่มีเบอร์รถ แต่ไม่มีลำดับ (อยู่ข้างล่าง)"""
    from openpyxl import load_workbook

    from .jobs import _title_info
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception:  # noqa: BLE001
        raise AppError("ตารางปั๊มต้องเป็นไฟล์ .xlsx (ไฟล์นี้เปิดไม่ได้)")
    try:
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True, max_row=3000)]
            i, col = _pump_header(rows)
            if i is None:
                continue
            title = " ".join(_t(x) for r in rows[:i] for x in r if x not in (None, ""))
            _, rn, dt = _title_info([name])
            _, rt, dtt = _title_info([title])
            d, rnd = dt or dtt, rn or rt or "1"
            head = [re.sub(r"\s", "", _t(x)) for x in rows[i]]
            pick = next((j for j, x in enumerate(head) if x == "จุดรับงาน"), None)
            slots = [j for j, x in enumerate(head) if re.fullmatch(r"[1-9](\.0)?", x)]
            k = {x: next((j for j, h in enumerate(head) if h == x), None) for x in ("พขร.1", "พขร.2", "ทะเบียน")}
            if not d:
                raise AppError(f'ไฟล์ "{name}" ไม่มีวันที่ (ในชื่อไฟล์ / หัวกระดาษ)')
            g = lambda r, j: r[j] if j is not None and j < len(r) else None  # noqa: E731
            trips, veh, cur = [], [], ""
            for n, r in enumerate(rows[i + 1:], start=i + 2):
                seq, dest, vno = _t(g(r, col["seq"])), _t(g(r, col["dest"])), _vno(g(r, col["vno"]))
                depot = _t(g(r, col.get("depot")))
                n1, n2 = _t(g(r, col.get("n1"))), _t(g(r, col.get("n2")))
                n1, n2 = ("" if x in ("0", "0.0") else x for x in (n1, n2))
                tl = _fmt(parse_when(g(r, col.get("tload")), d))
                ns = sum(1 for j in slots if (_n(g(r, j)) or 0) > 0)
                if re.fullmatch(r"\d+(\.0+)?", seq) and split_dest(dest):
                    lt = _pdt(tl) if tl else None
                    m = SLOT_RE.search(dest)
                    trips.append({"row": n, "depot": depot or cur, "seq": str(int(float(seq))), "tload": tl,
                                  "tpump": _fmt(parse_when(g(r, col["tpump"]), d, after=lt)), "raw": re.sub(r"\s+", " ", dest).strip(),
                                  "dests": split_dest(dest), "org": _origin(g(r, pick)), "vno": vno, "n1": n1, "n2": n2,
                                  "k1": _k12(g(r, k["พขร.1"])), "k2": _k12(g(r, k["พขร.2"])), "vslots": ns, "vol": [int(_n(g(r, j)) or 0) for j in slots], "pick": _t(g(r, pick)), "plate": _t(g(r, k["ทะเบียน"])),
                                  "urgent": "ด่วน" in dest, "hold": bool(re.search(r"รอ\s*แก้ไข", dest)),
                                  "slots": int(m[1]) if m else 0})
                elif vno and re.search(r"\d", vno) and not re.search(r"\d", seq):
                    veh.append({"row": n, "vno": vno, "tload": tl, "n1": n1, "n2": n2, "nd": _ndrivers(n1, n2),
                                "k1": _k12(g(r, k["พขร.1"])), "k2": _k12(g(r, k["พขร.2"])), "slots": ns, "vol": [int(_n(g(r, j)) or 0) for j in slots], "plate": _t(g(r, k["ทะเบียน"])), "note": dest[:40]})
                elif seq and not re.search(r"\d", seq) and len(seq) <= 20:
                    cur = depot or seq
            return {"v": PUMP_VER, "date": d, "round": rnd, "sheet": ws.title, "title": title[:200], "trips": trips, "vehicles": veh,
                    "cols": {"tload": col.get("tload"), "dest": col["dest"], "vno": col["vno"], "k1": k["พขร.1"], "k2": k["พขร.2"]}}
    finally:
        wb.close()
    raise AppError("ไม่พบตารางปั๊มในไฟล์นี้ (ต้องมีหัว ลำดับ / เวลาถึงปั๊ม / ปลายทาง / เบอร์รถ)")


def _pump():
    """ตารางปั๊มที่อัพไว้ / ไฟล์ที่อัพก่อนเก็บข้อมูลรถของแถวเที่ยว -> อ่านจากไฟล์จริงซ้ำ"""
    pump, at = _load("dsp_pump")
    if pump and pump.get("v") != PUMP_VER:
        r = db.one("select info from tms_store where k='dsp_pump'")
        pump = {**parse_pump_open(base64.b64decode(pump["b64"]), str_(r["info"].get("name"))), "b64": pump["b64"]}
    return pump, at


def _sheet_rows(raw, title):
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    try:
        return [list(r) for r in wb[title].iter_rows(values_only=True, max_row=3000)]
    finally:
        wb.close()


def upload_pump(user, name, b64, sh=None):
    _guard(user)
    try:
        raw = base64.b64decode(str_(b64), validate=True)
    except ValueError:
        raise AppError("ไฟล์ส่งมาไม่ครบ ลองอัพใหม่")
    if not raw or len(raw) > MAX_PUMP:
        raise AppError("ไฟล์ตารางปั๊มว่าง หรือใหญ่เกิน 3 MB")
    p = parse_pump_open(raw, str_(name))
    if not p["trips"]:
        raise AppError("ไม่พบเที่ยวในตารางปั๊ม (แถวที่มีลำดับ + ปลายทาง)")
    open_ = [t for t in p["trips"] if not t["vno"]]
    info = {"name": str_(name)[:150], "date": p["date"], "round": p["round"], "trips": len(p["trips"]), "open": len(open_),
            "vehicles": len(p["vehicles"]), "nd1": sum(1 for v in p["vehicles"] if v["nd"] == 1),
            "nd2": sum(1 for v in p["vehicles"] if v["nd"] >= 2)}
    _save("dsp_pump", {**p, "b64": base64.b64encode(raw).decode()}, info, user)
    ar = archive_table(user, TAB_PUMP, _sheet_rows(raw, p["sheet"]), "ตารางปั๊ม (จัดรถ)", info["name"], info["trips"], p["date"], p["round"], sh)
    return {**state(user), "archive": ar}


def state(user):
    _guard(user)
    out = {"storeUrl": f"https://docs.google.com/spreadsheets/d/{config.TMS_STORE_SHEET_ID}/edit" if config.TMS_STORE_SHEET_ID else "",
           "posUrl": f"https://docs.google.com/spreadsheets/d/{config.POS_SHEET_ID}/edit", "svc": config.service_account_email()}
    for k in ("dsp_km", "dsp_pump"):
        r = db.one("select at, by, info from tms_store where k=%s", (k,))
        out[k[4:]] = {**(r["info"] or {}), "at": str_(r["at"])[:16], "by": str_(r["by"])} if r else None
    return out


def _now():
    return datetime.now(TZ).replace(tzinfo=None, second=0, microsecond=0)


def vehicle_types():
    """{เบอร์รถ: ประเภท} จากชีตข้อมูลรถ (ที่แอปดึงไว้)"""
    col = master_cfg("vehicles")[0]["COL"]
    a, b = col.get("VNO"), col.get("VTYPE")
    if not a or not b:
        return {}
    return {_vno(r["cells"][a - 1]): re.sub(r"\s", "", str_(r["cells"][b - 1])) for r in read_master("vehicles")["rows"]}


# ===================== พิกัดรถ =====================
POS_COLS = {"vno": ("เบอร์รถ",), "km": ("KMจากปัจจุบันถึงฟลีต", "KMปัจจุบันถึงฟลีตSR"),
            "eta": ("เวลาเดินทางถึงฟลีต", "เวลาเดินทางถึงฟลีตSR"), "loc": ("LocalLocation",),
            "lat": ("Latitude",), "lng": ("Longitude",), "gps": ("GPSDateTime",), "park": ("จอดชม.:นาที", "จอดชม.-นาที"), "depot": ("ถึงจุดรับน้ำมัน", "เวลาถึงจุดโหลด"),
            "plant": ("เข้าโรงจ่ายแล้ว",), "enter": ("เวลาเข้าโรงจ่าย",)}


def _dmy(v):
    m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4}),?\s*(\d{1,2}):(\d\d)", v)
    return datetime(int(m[3]), int(m[2]), int(m[1]), int(m[4]), int(m[5])) if m else None


def parse_positions(rows, now):
    """แท็บ DATA -> {เบอร์รถ: {back: เวลาที่จะถึงฟลีต, km, loc, gps, old, atDepot}}"""
    if not rows:
        return {}
    head = [re.sub(r"\s", "", str_(x)) for x in rows[0]]
    col = {f: next((j for j, h in enumerate(head) if h in names), None) for f, names in POS_COLS.items()}
    if col["vno"] is None or col["eta"] is None:
        raise AppError('ชีตพิกัดรถ แท็บ DATA ไม่มีหัว "เบอร์รถ" / "เวลาเดินทางถึงฟลีต" (หัวคอลัมน์อาจถูกเปลี่ยน)')
    g = lambda r, f: str_(r[col[f]]).strip() if col[f] is not None and col[f] < len(r) else ""  # noqa: E731
    out = {}
    for r in rows[1:]:
        v, m = _vno(g(r, "vno")), re.fullmatch(r"(\d+):(\d\d)(?::\d\d)?", g(r, "eta"))
        if not v or not m:
            continue
        at = _dmy(g(r, "gps"))
        # กม. ในชีตเป็นเส้นตรง -> ใช้ระยะถนนแทน (add_road)
        lat, lng = _n(g(r, "lat")), _n(g(r, "lng"))
        km = _n(g(r, "km"))
        km = km if km is not None else (int(m[1]) + int(m[2]) / 60) * SPEED
        out[v] = {"line": km, "at": (lat, lng) if lat and lng else None, "loc": g(r, "loc")[:120],
                  "gps": _fmt(at) if at else "", "old": bool(at and now - at > timedelta(hours=3)) or not at,
                  "park": g(r, "park"), "atDepot": bool(g(r, "depot")),
                  "in": [_fmt(x) for x in (_dmy(g(r, "depot")), _dmy(g(r, "enter"))) if x], "entered": bool(_dmy(g(r, "enter"))),
                  "plant": g(r, "plant").split("/")[0].strip()}
    return out


_road = {}                              # พิกัด (ปัด 3 ตำแหน่ง ~100 ม.) -> กม. ถนนถึงฟลีต / รถส่วนใหญ่จอดนิ่ง ไม่ต้องถามซ้ำ


def _get_json(url, timeout=8):
    with urlopen(Request(url, headers={"User-Agent": "Mozilla/5.0"}), timeout=timeout) as r:
        return json.load(r)


def _truck(ep, body, get):
    """เส้นทางรถบรรทุกวิ่งถนนสายหลัก (ค่าเดียวกับแท็บเช็คการพ่วง: วัตถุอันตราย + เลี่ยงถนนเล็ก)"""
    body = {**body, "costing": "truck", "costing_options": {"truck": {"hazmat": True, "low_class_penalty": 600}}, "units": "kilometers"}
    return get(f"{VALHALLA}{ep}?json=" + quote(json.dumps(body, separators=(",", ":"))))


def road_km(points, get=_get_json, budget=20, wait=1.0):
    """กม. ถนนจริงจากแต่ละจุดถึงฟลีต -> [กม. หรือ None]
    1. ตารางรถบรรทุกครั้งเดียว (บริการฟรีให้ไม่เกิน 150 กม.) 2. จุดที่ไกลกว่านั้นขอเส้นทางรถบรรทุกทีละจุด
    3. หมดเวลา / บริการไม่ว่าง = ระยะถนนแบบรถยนต์ (OSRM)"""
    key = [(round(a, 3), round(b, 3)) for a, b in points]
    todo = sorted({k for k in key if k not in _road})
    end = time.monotonic() + budget
    loc = lambda k: {"lat": k[0], "lon": k[1]}  # noqa: E731
    near = [k for k in todo if _line_km(k, FLEET) < 145][:50]
    try:
        if near:
            m = _truck("sources_to_targets", {"sources": [loc(k) for k in near], "targets": [loc(FLEET)]}, get)
            for k, x in zip(near, m.get("sources_to_targets") or []):
                if x and x[0].get("distance"):
                    _road[k] = x[0]["distance"]
        for k in todo:
            if k in _road:
                continue
            if time.monotonic() > end:
                break
            time.sleep(wait)                     # บริการฟรี: ไม่เกิน 1 ครั้ง/วินาที
            _road[k] = _truck("route", {"locations": [loc(k), loc(FLEET)], "directions_type": "none"}, get)["trip"]["summary"]["length"]
    except (OSError, ValueError, KeyError, TypeError):
        pass
    car, left = {}, [k for k in todo if k not in _road][:90]
    if left:
        try:
            d = get(OSRM + ";".join(f"{b},{a}" for a, b in [*left, FLEET]) + f"?destinations={len(left)}&annotations=distance").get("distances") or []
            car = {k: x[0] / 1000 for k, x in zip(left, d) if x and x[0] is not None}
        except (OSError, ValueError):
            pass
    return [_road.get(k) or car.get(k) for k in key]


def add_road(pos, vnos, now, notes, road=None):
    """เติม km (ถนน) และ back = เวลาที่น่าจะถึงฟลีต ของรถที่จะจัด"""
    want = [v for v in vnos if v in pos]
    far = [v for v in want if pos[v]["at"] and pos[v]["line"] > 2]     # อยู่ที่ฟลีตแล้วไม่ต้องหาเส้นทาง
    got = dict(zip(far, (road or road_km)([pos[v]["at"] for v in far]))) if far else {}
    if any(x is None for x in got.values()):
        notes.append(f"หาระยะถนนจากแผนที่ไม่ได้ {sum(1 for x in got.values() if x is None)} คัน ใช้ระยะตรง × {ROAD_FACTOR} แทน")
    for v in want:
        p = pos[v]
        km = p["line"] if p["line"] <= 2 else got.get(v) or p["line"] * ROAD_FACTOR
        p["km"] = round(km)
        p["back"] = now + timedelta(minutes=round(km / SPEED * 60))


_load_km = {}                           # (ต้นทาง, พิกัด) -> กม. ถนนถึงจุดโหลด


def load_km(points, org, get=_get_json, wait=1.0):
    """กม. ถนนจากแต่ละจุดถึงจุดโหลด -> [กม. หรือ None] ขอครั้งเดียวทั้งชุด: รถบรรทุกในระยะที่บริการให้ ที่เหลือใช้ถนนแบบรถยนต์"""
    to = LOADS[org][0]
    key = [(org, round(a, 3), round(b, 3)) for a, b in points]
    todo = sorted({k for k in key if k not in _load_km})
    near = [k for k in todo if _line_km(k[1:], to) < 145][:50]
    try:
        if near:
            time.sleep(wait)
            m = _truck("sources_to_targets", {"sources": [{"lat": a, "lon": b} for _, a, b in near], "targets": [{"lat": to[0], "lon": to[1]}]}, get)
            for k, x in zip(near, m.get("sources_to_targets") or []):
                if x and x[0].get("distance") is not None:
                    _load_km[k] = x[0]["distance"]
    except (OSError, ValueError, KeyError, TypeError):
        pass
    left = [k for k in todo if k not in _load_km][:90]
    car = {}
    if left:
        try:
            d = get(OSRM + ";".join(f"{b},{a}" for a, b in [*(k[1:] for k in left), to]) + f"?destinations={len(left)}&annotations=distance").get("distances") or []
            car = {k: x[0] / 1000 for k, x in zip(left, d) if x and x[0] is not None}
        except (OSError, ValueError, AttributeError):
            pass
    return [_load_km.get(k, car.get(k)) for k in key]


def add_load(pos, vnos, orgs, now, road=None):
    """เติม eta {ต้นทาง: เวลาที่ถึงจุดโหลดได้ถ้าตรงมาเลย} / leg {ต้นทาง: นาทีจากฟลีต} / here [ต้นทางที่รถอยู่ตอนนี้]"""
    want = [v for v in vnos if v in pos]
    for v in want:
        pos[v].update(eta={}, leg={}, here=[])
    t0 = time.monotonic()
    for org in orgs:
        to, word = LOADS[org]
        far = [v for v in want if pos[v]["at"] and pos[v]["line"] > HOME_KM]
        pts = [FLEET] + [pos[v]["at"] for v in far]
        ks = (road or load_km)(pts, org) if time.monotonic() - t0 < 10 else [None] * len(pts)      # บริการแผนที่ช้า: ใช้ระยะตรง ดีกว่าหมดเวลา
        ks = [k if k is not None else _line_km(x, to) * ROAD_FACTOR for k, x in zip(ks, pts)]
        got = dict(zip(far, ks[1:]))
        for v in want:
            p = pos[v]
            if (p["at"] and _line_km(p["at"], to) <= AT_LOAD_KM) or (word in p["loc"].split("/")[0] and re.match("โรงจ่าย|ลานจอด", p["loc"])):
                p["here"].append(org)
            p["leg"][org] = round(ks[0] / SPEED * 60)
            p["eta"][org] = _fmt(now + timedelta(minutes=round(got.get(v, p["km"] + ks[0]) / SPEED * 60)))


def arrive(t, v, now, live, since):
    """รถคันนี้ถึงจุดโหลดของเที่ยวนี้จริงกี่โมง -> {s: at ถึงแล้ว / home รออยู่ฟลีต / go กำลังมา / none, t: เวลา, d: นาทีเทียบเวลาโหลด (+ = ช้า), lv, x: คำอธิบาย}
    live = ใช้พิกัดตอนนี้ได้ / since = เวลาอัพตารางปั๊ม (รถที่ระบบเพิ่งจัดให้: เวลาเข้าคลังก่อนหน้านั้นเป็นของเที่ยวอื่น)"""
    none = lambda x: {"s": "none", "t": "", "d": None, "lv": "", "x": x}  # noqa: E731
    p, tl, org = v.get("pos"), _pdt(t["tload"]) if t["tload"] else None, t["org"]
    if not p:
        return none("ไม่มีพิกัด")
    if not tl or "eta" not in p:
        return none("ไม่มีเวลาโหลด" if not tl else "ไม่มีพิกัด")

    def out(s, at, x):
        d = round((at - tl).total_seconds() / 60) if at else None
        lv = "ok" if d is None else "bad" if d > (15 if s == "at" else 0) else "warn" if s != "at" and d > -30 else "ok"
        return {"s": s, "t": _fmt(at) if at else "", "d": d, "lv": lv, "x": x}
    kept, here = v.get("trip") == t["row"], org in p["here"] and not p["old"]
    lo, hi = tl - timedelta(hours=ARR_BEFORE), min(now, tl + timedelta(hours=ARR_AFTER))
    ins = [] if p["plant"] and LOADS[org][1] not in p["plant"] else [x for x in map(_pdt, p["in"]) if lo <= x <= hi and (kept or x >= since)]
    # มีแต่เวลาถึงลานจอด และตอนนี้ไม่อยู่แล้ว ก่อนเวลาโหลด = แวะแล้วกลับออกมา ยังไม่นับว่าถึง
    if ins and (here or tl <= now or p["entered"]):
        return out("at", min(ins), "เวลาที่ชีตพิกัดบันทึกว่าเข้าจุดโหลด")
    if live and here:
        return out("at", None, "ตอนนี้รถอยู่ที่จุดโหลด แต่อาจยังเป็นของเที่ยวก่อนหน้า" if not kept or p["in"] else "ตอนนี้รถอยู่ที่จุดโหลด")
    if not live:
        return none("ไม่มีเวลาเข้าคลัง")
    if p["old"]:
        return none("พิกัดเก่า")
    if kept and tl <= now and p["km"] > 15:
        return none("ไม่พบเวลาเข้าคลัง")
    if p.get("out"):
        return out("go", _pdt(p["back"]) + timedelta(minutes=p["leg"][org]), "ยังไปส่งเที่ยวก่อนอยู่ คิดแบบกลับถึงฟลีตแล้วไปจุดโหลด")
    at = _pdt(p["eta"][org])
    if p["km"] <= HOME_KM:
        return out("home", at, "รถอยู่ที่ฟลีต เวลานี้คือถึงเร็วสุดถ้าออกตอนนี้")
    return out("go", at, "คิดจากพิกัดตอนนี้ ตรงไปจุดโหลด ÷ 40 กม./ชม.")


def outbound(p, trips, now):
    """GPS บอกแค่ระยะห่าง ไม่บอกว่ากำลังไปส่งหรือกลับ -> ดูเที่ยวล่าสุดใน KM: ถ้าเวลายังไม่พอถึงปั๊ม = ยังไปไม่ถึง
    -> เวลากลับอย่างเร็ว = เวลาออก + ไป-กลับ ÷ 40"""
    if not trips or p["line"] <= 15 or not p["back"]:
        return None
    x = trips[-1]
    t = _pdt(f"{x['d']} {x['t']}") if x["t"] and x["t"] != "00:00" else None
    if not t or not x["km"] or t > now or now >= t + timedelta(hours=x["km"] / SPEED):
        return None
    b = (t + timedelta(hours=2 * x["km"] / SPEED)).replace(second=0, microsecond=0)
    return b if b > p["back"] else None


def _pos_snap(pat):
    """พิกัดที่ใช้จัดรอบล่าสุด (ไม่เกิน 30 นาที) ใช้ตอนเปลี่ยนรถเอง จะได้ไม่ต้องอ่านชีตและหาเส้นทางใหม่ทุกครั้ง"""
    x, at = _load("dsp_pos")
    t = _pdt(at) if x else None
    if not t or x.get("pump") != pat or abs(_now() - t) > timedelta(minutes=30):
        return None
    return {v: {**p, "back": _pdt(p["back"])} for v, p in x["pos"].items()}


def read_positions(notes, sh=None, now=None):
    now = now or _now()
    try:
        sh = sh or Sheets(config.POS_SHEET_ID)
        return parse_positions(sh.get(config.POS_TAB, "A1:R3000"), now)
    except SheetsError as e:
        s = str(e)
        notes.append("อ่านชีตพิกัดรถไม่ได้ จึงยังไม่ได้เช็คว่ารถกลับมาทันโหลดไหม — " +
                     (f"แชร์ชีต \"สถานะรถ real-time\" ให้ {config.service_account_email() or 'บัญชีบริการของระบบ'} เป็นผู้มีสิทธิ์อ่าน แล้วกดจัดรถใหม่"
                      if "(403)" in s or "(404)" in s else s[:200]))
    except AppError as e:
        notes.append(f"{e} จึงยังไม่ได้เช็คพิกัด")
    return None


# ===================== จับคู่ =====================
def assign_min(cost):
    """Hungarian: แถว (เที่ยว) <= คอลัมน์ (รถ) -> คอลัมน์ของแต่ละแถว ผลรวม cost น้อยสุด"""
    n = len(cost)
    if not n:
        return []
    m = len(cost[0])
    inf = float("inf")
    u, v, p, way = [0] * (n + 1), [0] * (m + 1), [0] * (m + 1), [0] * (m + 1)
    for i in range(1, n + 1):
        p[0], j0 = i, 0
        minv, used = [inf] * (m + 1), [False] * (m + 1)
        while True:
            used[j0] = True
            i0, delta, j1 = p[j0], inf, 0
            row = cost[i0 - 1]
            for j in range(1, m + 1):
                if not used[j]:
                    c = row[j - 1] - u[i0] - v[j]
                    if c < minv[j]:
                        minv[j], way[j] = c, j0
                    if minv[j] < delta:
                        delta, j1 = minv[j], j
            for j in range(m + 1):
                if used[j]:
                    u[p[j]] += delta
                    v[j] -= delta
                else:
                    minv[j] -= delta
            j0 = j1
            if p[j0] == 0:
                break
        while j0:
            j1 = way[j0]
            p[j0] = p[j1]
            j0 = j1
    out = [None] * n
    for j in range(1, m + 1):
        if p[j]:
            out[p[j] - 1] = j - 1
    return out


def _hours(a, b):
    return (b - a).total_seconds() / 3600


def pair(t, v, haspos):
    """คะแนนของคู่ (เที่ยว, รถ) + เหตุผล -> (cost, [[ระดับ, ข้อความ, ป้ายสั้น]])
    ระดับ: bad แดง / warn เหลือง / info เทา  ป้ายว่าง = ดูได้ในรายละเอียดเท่านั้น"""
    c, w = 0, []
    b, h = t["band"], v["hist"]
    sr, low = v.get("vtype") == SR_TYPE, v.get("low")
    if v["nd"] <= 1:
        if b == "far":
            c += FORBID
            w.append(["bad", "ขับ 1 คน แต่เป็นสายไกล (ให้เปลี่ยนรถ หรือเพิ่มคนขับ)", "ขับ 1 ไปไกล"])
        elif b == "mid":
            # ปั๊มศรีราชาไปใกล้ได้ตลอด จึงให้คันอื่นไปกลางก่อน / ในสายกลางเอาเที่ยวที่กม. น้อยสุด
            # คันที่เพิ่งไปใกล้มา = ถึงคิวไปกลาง
            turn = h and h[-1]["band"] == "near"
            c += (C_SINGLE_MID if sr and not low else C_TURN_MID if turn else C_ALT_MID) + int((t["km"] - NEAR_MAX) * C_MID_KM)
            # สลับใกล้-กลางตามปกติ = ไม่ต้องเตือน
            w.append(["info" if turn or low else "warn", f"ขับ 1 คน ไปสายกลาง {t['km']:.0f} กม." + (" (สลับจากสายใกล้)" if turn else ""),
                      "" if turn or low else "ขับ 1 ไปกลาง"])
            if low:
                w.append(["info", f"ปั๊มศรีราชา ขยับไปสายกลาง เพราะ{low}", ""])
        elif not b:
            c += C_SINGLE_MID // 2
        if not v["nd"]:
            w.append(["bad", "รถคันนี้ไม่มีชื่อ พขร.", "ไม่มี พขร."])
            c += C_LATE
    elif b == "near" and not sr:
        c += C_DOUBLE_NEAR
    if v["nd"] and not v["n1"]:
        w.append(["bad", "ช่องคนโหลดว่าง แต่มีชื่อคนที่ 2 (เช็คช่อง พขร.1 / พขร.2)", "คนโหลดว่าง"])
    if v.get("k1") and v.get("k1") == v.get("k2"):
        w.append(["bad", f"ช่อง พขร.1 และ พขร.2 เป็นเลข {v['k1']} เหมือนกัน", "เลข พขร. ซ้ำ"])
    if t["slots"] and v["slots"] != t["slots"]:
        c += C_FIXED
        w.append(["bad", f"งานระบุ {t['slots']} ช่อง แต่รถมี {v['slots'] or '-'} ช่อง", "ช่องไม่ตรง"])
    elif not t["slots"] and v["slots"] and v["slots"] < 8:
        c += C_SLOTS             # เก็บรถช่องน้อยไว้ให้งานที่ระบุช่องก่อน
    # --- เวลาโหลด ---
    tl, vl = _pdt(t["tload"]) if t["tload"] else None, _pdt(v["tload"]) if v["tload"] else None
    if tl and v.get("back") and v["back"] > tl:
        late = _hours(tl, v["back"])
        c += C_LATE + int(late * 1000)
        w.append(["bad", f"ไม่ทันเวลาโหลด: รถน่าจะกลับถึงฟลีต {_fmt(v['back'])[-5:]} น. ({v['back'].day}/{v['back'].month}) ช้าไป {_hm(late)}", "ไม่ทันโหลด"])
    elif tl and v.get("back") and v["pos"]["km"] > 15 and _hours(v["back"], tl) < 1:
        c += C_NOGPS
        w.append(["warn", f"กลับทันแบบเฉียดเวลา น่าจะถึงฟลีต {_fmt(v['back'])[-5:]} น. ก่อนโหลดแค่ {_hm(_hours(v['back'], tl))}", "เฉียดเวลา"])
    if tl and vl and tl < vl:
        e = _hours(tl, vl)
        # เลื่อนเกิน 8 ชม. คิดสองเท่า = เอาคันที่เวลาใกล้เคียงก่อน แล้วค่อยดูคันที่อยู่ใกล้ฟลีตกว่า
        c += C_EARLY + int((e + max(0, e - 8)) * C_EARLY_H)
        if v.get("back"):
            c += int(min(v["pos"]["km"], 600) * C_AWAY_KM)
        else:
            c += C_NOGPS if not haspos else C_LATE // 2
    elif tl and vl and tl > vl:
        c += int(_hours(vl, tl) * C_LATER_H)
    # --- ไม่ให้สายซ้ำ ---
    last = [x["band"] for x in h[-2:] if x["band"]]
    if b and last and last[-1] == b:
        run = 2 if len(last) > 1 and last[0] == b else 1
        if b == "mid":
            c += C_REPEAT if v["nd"] <= 1 else C_MIDMID * run
            if v["nd"] <= 1 and not low:
                w.append(["warn", f"ขับ 1 คน สายกลางซ้ำติดกัน {run + 1} รอบ", f"กลางซ้ำ {run + 1} รอบ"])
        elif b == "near" and sr and not low:
            a = h[-1]["km"]
            c += int(C_SR_VARY * (1 - min(abs(t["km"] - a), 120) / 120))
            w.append(["info", f"ปั๊มศรีราชา ไปใกล้ต่อได้ · เที่ยวก่อน {a:.0f} กม. → เที่ยวนี้ {t['km']:.0f} กม.", ""])
        else:
            c += C_REPEAT3 if run == 2 else C_REPEAT
            w.append(["warn", f"สาย{BAND_TH[b]}ซ้ำติดกัน {run + 1} รอบ", f"{BAND_TH[b]}ซ้ำ {run + 1} รอบ"])
    # --- กม. สะสมเดือนนี้: คันที่วิ่งน้อยได้สายยาวก่อน ---
    if t["km"]:
        c += int(v["rank"] * min(t["km"], 900))
    else:
        c += C_UNKNOWN
        w.append(["warn", "ไม่รู้ กม. ของเที่ยวนี้ (พิมพ์ กม. ขาเดียวในช่องได้)", "ไม่รู้ กม."])
    return c, w


def _hm(hours):
    m = round(hours * 60)
    return f"{m // 60}:{m % 60:02d} ชม."


def continuous(days, d):
    """วันที่มีเที่ยว -> True ถ้าช่วงก่อนวันที่จัดวิ่งต่อเนื่อง (ไม่ใช่จอดหายไปนานแล้วเพิ่งกลับมา)"""
    end = datetime.strptime(d, "%Y-%m-%d")
    ago = sorted({(end - datetime.strptime(x, "%Y-%m-%d")).days for x in days})
    ago = [x for x in ago if 1 <= x <= RUN_DAYS]
    marks = [0, *ago, RUN_DAYS + 1]
    return len(ago) >= RUN_MIN and max(b - a - 1 for a, b in zip(marks, marks[1:])) <= RUN_GAP


def low_sr(hist, vtype, d):
    """{เบอร์รถปั๊มศรีราชาที่กม. น้อยไปทั้งที่วิ่งต่อเนื่อง: เหตุผล} เทียบค่ากลางของคันที่วิ่งต่อเนื่องในกลุ่ม"""
    km = {}
    for v, h in hist.items():
        if vtype.get(v) == SR_TYPE and continuous([x["d"] for x in h], d):
            km[v] = sum(x["km"] for x in h if x["d"][:7] == d[:7]) * 2
    if len(km) < 3:
        return {}
    med = median(km.values())
    few = sorted(km, key=km.get)[:max(1, len(km) // 4)]
    return {v: f"กม. เดือนนี้ {k:,.0f} น้อยกว่าค่ากลางของกลุ่ม ({med:,.0f}) ทั้งที่วิ่งต่อเนื่อง" for v, k in km.items() if v in few and k < med * LOW_KM}


def move_reason(t, v, todo, pool):
    """เวลาที่ทีมตั้งรถไว้ -> เวลาโหลดของงานที่ได้ + เหตุผล / เวลาโหลดของปลายทางไม่เปลี่ยน มีแต่รถที่ย้าย (Got 2026-12-24 "บอกด้วยว่าเวลาเดิมตั้งเท่าไร ย้ายไปเป็นเวลานี้ เพราะอะไร")"""
    if not t["tload"] or not v["tload"] or t["tload"] == v["tload"]:
        return None
    a, b = _pdt(v["tload"]), _pdt(t["tload"])
    hm = lambda x: _fmt(x)[-5:] + ("" if a.date() == b.date() else f" ({x.day}/{x.month})")  # noqa: E731
    last = v["hist"][-1]["band"] if v["hist"] else ""
    same = [x for x in todo if x["tload"] == v["tload"]]
    set_ = sum(1 for x in pool if x["tload"] == v["tload"])
    sr = v["vtype"] == SR_TYPE and not v["low"]
    far = [x for x in same if x["band"] == "far"]
    again = [x for x in same if last in ("near", "far") and x["band"] == last and not (sr and last == "near")]
    why = []
    if v["back"] and v["back"] > a:
        why.append(f"กลับไม่ทัน {hm(a)} (น่าจะถึงฟลีต {_fmt(v['back'])[-5:]})")
    elif not same:
        why.append(f"ไม่มีงานโหลด {hm(a)}")
    elif v["nd"] <= 1 and len(far) == len(same):
        why.append(f"งาน {hm(a)} เป็นสายไกลทั้ง {len(same)} เที่ยว ขับ 1 คนไปไม่ได้")
    elif again and len(again) == len(same):
        why.append(f"งาน {hm(a)} เป็นสาย{BAND_TH[last]}ทั้ง {len(same)} เที่ยว ซึ่งคันนี้เพิ่งไปมา")
    elif set_ > len(same):
        why.append(f"{hm(a)} ตั้งรถไว้ {set_} คัน แต่มีงาน {len(same)} เที่ยว")
    else:
        why.append(f"งาน {hm(a)} ให้คันที่เหมาะกว่าไปแล้ว")
    n, m = sum(1 for x in todo if x["tload"] == t["tload"]), sum(1 for x in pool if x["tload"] == t["tload"])
    if n > m:
        why.append(f"{hm(b)} มีงาน {n} เที่ยว แต่ตั้งรถไว้ {m} คัน")
    if last and t["band"] and last != t["band"]:
        why.append(f"ได้สลับจากสาย{BAND_TH[last]}เป็นสาย{BAND_TH[t['band']]}")
    early = b < a
    if early:
        p = v["pos"]
        why.append("ยังไม่รู้ว่ารถกลับทันไหม" if not v["back"] else "รถอยู่ที่ฟลีตแล้ว" if p["km"] <= 2 else
                   f"รถห่างฟลีต {p['km']} กม. น่าจะถึง {_fmt(v['back'])[-5:]}" + (" ทันโหลด" if v["back"] <= b else ""))
    return {"vno": v["vno"], "row": t["row"], "from": v["tload"], "to": t["tload"], "early": early, "why": " · ".join(why)}


def problems(t, v, haspos):
    """ปัญหาของคู่นี้ที่แก้ได้ด้วยการเปลี่ยนรถ -> [(ความหนัก, ข้อความ)]"""
    out = []
    for _, text, tag in pair(t, v, haspos)[1]:
        c = next((c for rx, c in FIXABLE if rx.search(tag)), 0)
        if c:
            out.append((c, "ขับ 1 คน ไปสายไกลไม่ได้" if tag.startswith("ขับ 1 ไปไกล") else text))
    return out


def groups(old, cur):
    """เที่ยวที่รถเปลี่ยน จับกลุ่มที่สลับกันเอง -> [[แถว, ...]] คืนของเดิมต้องคืนทั้งกลุ่ม ไม่งั้นรถซ้ำ"""
    rows = [r for r in {**old, **cur} if old.get(r, "") != cur.get(r, "")]
    at, out, seen = {}, [], set()
    for r in rows:
        for v in {old.get(r, ""), cur.get(r, "")} - {""}:
            at.setdefault(v, []).append(r)
    for r in rows:
        if r in seen:
            continue
        g, stack = [], [r]
        while stack:
            x = stack.pop()
            if x in seen:
                continue
            seen.add(x)
            g.append(x)
            stack += [y for v in {old.get(x, ""), cur.get(x, "")} - {""} for y in at[v]]
        out.append(sorted(g))
    return out


def arrange(todo, pool, haspos):
    """จัดเที่ยวที่ว่างด้วยรถข้างล่าง + แก้เที่ยวที่ใส่รถมาแล้วเฉพาะที่ผิดกฎ -> {แถว: เบอร์รถ}
    แก้โดยสลับทีละคู่ (หรือเอารถข้างล่างที่เหลือมาแทน) คนอ่านจึงตามได้ว่าใครสลับกับใคร และคืนของเดิมทีละคู่ได้"""
    by = {v["vno"]: v for v in pool}
    empty, free = [t for t in todo if not t["vno"]], [v for v in pool if not v.get("trip")]
    dummy = [C_EMPTY * 5] * len(empty)           # ไม่มีรถที่เหมาะ = ปล่อยว่าง ดีกว่าจัดผิดกฎเด็ดขาด
    got = {t["row"]: free[j]["vno"] for t, j in zip(empty, assign_min([[pair(t, v, haspos)[0] for v in free] + dummy for t in empty]))
           if j is not None and j < len(free)}
    had = [t for t in todo if t["vno"]]
    got |= {t["row"]: t["vno"] for t in had}
    spare = [v for v in free if v["vno"] not in got.values()]
    bad = {t["row"]: sum(c for c, _ in problems(t, by[t["vno"]], haspos)) for t in had}

    def cost(t, v):
        return pair(t, v, haspos)[0] + C_CHANGE + (C_HASREF if v["today"] and v.get("trip") else 0)
    plans = []
    for i, t in enumerate(had):
        if bad[t["row"]]:
            plans += [(bad[t["row"]] - cost(t, v), t["row"], v["vno"], None) for v in spare]
        for u in had[i + 1:]:
            if bad[t["row"]] or bad[u["row"]]:
                gain = bad[t["row"]] + bad[u["row"]] - cost(t, by[u["vno"]]) - cost(u, by[t["vno"]])
                plans.append((gain, t["row"], u["vno"], u["row"]))
    used, old = set(), {t["row"]: t["vno"] for t in had}
    for gain, r, v, r2 in sorted(plans, key=lambda x: (-x[0], x[1], x[3] or 0)):       # แก้ที่หนักสุดก่อน
        if gain <= 0:
            break
        if used & {r, v, r2} - {None}:
            continue
        used |= {r, v, r2} - {None}
        got[r] = v
        if r2:
            got[r2] = old[r]
    return got


def changes(trips, got, by, haspos):
    """รายการ เดิม -> ใหม่ พร้อมเหตุผล (เดิม = เบอร์รถในไฟล์ หรือที่ระบบจัดให้รอบแรก)"""
    T = {t["row"]: t for t in trips}
    old, cur = {t["row"]: t["old"] for t in trips if not t["fixed"]}, got
    where = {v: r for r, v in got.items()}
    job = lambda r: f"{T[r]['depot']} เที่ยวที่ {T[r]['seq']}".strip()  # noqa: E731
    car = lambda v: {"vno": v, "n": [x for x in (by[v]["n1"], by[v]["n2"]) if x]} if v in by else {"vno": v, "n": []}  # noqa: E731
    out = []
    for i, g in enumerate(groups(old, cur)):
        if not any(old[r] for r in g):           # เที่ยวว่างที่ได้รถจากแถวข้างล่าง = จัดใหม่ ไม่ใช่การแก้
            continue
        bad = {r: problems(T[r], by[old[r]], haspos) for r in g if T[r]["vno"] and old[r] in by}
        bad = {r: x for r, x in bad.items() if x}
        for r in g:
            t, o, n = T[r], old[r], cur.get(r, "")
            if r in bad:
                why = [f"รถ {o} " + " · ".join(x for _, x in bad[r])]
            elif bad:
                why = ["สลับเพื่อแก้ " + ", ".join(f"รถ {old[x]} ({job(x)})" for x in bad)]
            else:
                why = ["แก้เอง" if o else "เดิมยังไม่มีรถ"]
            v = by.get(n)
            if v and v["tload"] and t["tload"] and v["tload"] != t["tload"]:
                h = _hours(_pdt(v["tload"]), _pdt(t["tload"]))
                why.append(f"รถ {n} เดิมโหลด {v['tload'][-5:]} มาโหลด {t['tload'][-5:]} ({'ช้าลง' if h > 0 else 'เร็วขึ้น'} {_hm(abs(h))})")
            out.append({"row": r, "g": i, "job": job(r), "raw": t["raw"], "tload": t["tload"], "km": t["km"], "band": t["band"],
                        "old": car(o), "new": car(n), "oldTo": job(where[o]) if o in where else "", "file": bool(t["vno"]),
                        "sap": [x for x in {o, n} if x in by and by[x]["today"]], "why": why})
    return out


def spares(t, cur, trips, got, pool, haspos, n=3):
    """รถคันอื่นที่ไปแทนได้โดยไม่ผิดกฎ (ถ้าคันนั้นมีงานอยู่ = สลับกัน และอีกเที่ยวต้องไม่ผิดกฎด้วย) -> [{vno, row, tags}]"""
    at, T, out = {v: r for r, v in got.items()}, {x["row"]: x for x in trips}, []
    bad = lambda w: any(x[0] == "bad" for x in w)  # noqa: E731
    for v in pool:
        if cur and v["vno"] == cur["vno"]:
            continue
        c, w = pair(t, v, haspos)
        u = T.get(at.get(v["vno"]))
        if bad(w) or (haspos and not v["back"]) or (u and (u["gone"] or not cur)):
            continue
        if u:
            c2, w2 = pair(u, cur, haspos)
            if bad(w2):
                continue
            c += c2 - pair(u, v, haspos)[0] + C_CHANGE
        out.append((c, v["vno"], u["row"] if u else 0, [x[2] for x in w if x[2]]))
    return [{"vno": v, "row": r, "tags": g} for _, v, r, g in sorted(out)[:n]]


def build(user, kms=None, assign=None, opts=None, sh=None, now=None, road=None):
    """จัดรถ + แก้รถที่ใส่มาแล้ว / assign = {แถวเที่ยว: เบอร์รถ} ที่เลือกเอง -> ไม่จัดใหม่ แค่ตรวจกฎซ้ำ (แถวที่ไม่ส่งมา = รถเดิมในไฟล์)
    opts: past = ตรวจเที่ยวที่เลยเวลาโหลดแล้วด้วย (ไม่ใช้พิกัดปัจจุบัน) / base = {แถว: รถที่ระบบจัดให้รอบแรก}"""
    _guard(user)
    opts = opts if isinstance(opts, dict) else {}
    pump, pat = _pump()
    km, _ = _load("dsp_km")
    if not pump or not km:
        raise AppError("อัพให้ครบ 2 ไฟล์ก่อน: ตารางปั๊ม และไฟล์ KM")
    kms = kms if isinstance(kms, dict) else {}
    notes = []
    coords = [(r["name"], r["lat"], r["lng"]) for r in db.query("select name, lat, lng from stations")]
    book = KmBook(km["stations"], coords)
    now = now or _now()
    pos = _pos_snap(pat) if isinstance(assign, dict) and not opts.get("fresh") else None
    if not pos:
        pos = read_positions(notes, sh, now)
        if pos:
            vnos = list(dict.fromkeys([v["vno"] for v in pump["vehicles"]] + [t["vno"] for t in pump["trips"] if t["vno"]]))
            add_road(pos, vnos, now, notes, road)
            add_load(pos, vnos, sorted({t["org"] for t in pump["trips"]}), now, road and (lambda pts, _org: [None] * len(pts)))
            _save("dsp_pos", {"pump": pat, "at": _fmt(now), "pos": {v: {**pos[v], "back": _fmt(pos[v]["back"])} for v in vnos if v in pos}}, {"n": len(pos)}, user)
    vtype = vehicle_types()
    d = pump["date"]
    # ประวัติรถ (ก่อนวันที่จัด)
    hist, today = {}, {}
    for v, day, tm, k, to, ref in km["trips"]:
        x = {"d": day, "t": tm, "km": k, "band": band(k), "to": to, "ref": ref}
        (hist if day < d else today).setdefault(v, []).append(x)
    lastday = max([t[1] for t in km["trips"] if t[1] < d] or [""])
    if not lastday:
        notes.append(f"ไฟล์ KM ไม่มีเที่ยวก่อนวันที่ {_dth(d)} จึงยังเช็คสายซ้ำไม่ได้ อัพไฟล์ KM ของวันก่อนหน้าเพิ่มได้ ข้อมูลที่อัพไว้แล้วไม่หาย")
    elif (datetime.strptime(d, "%Y-%m-%d") - datetime.strptime(lastday, "%Y-%m-%d")).days > 1:
        notes.append(f"ไฟล์ KM มีข้อมูลถึงวันที่ {_dth(lastday)} แต่กำลังจัดของวันที่ {_dth(d)} เที่ยวล่าสุดอาจไม่ครบ ควรอัพไฟล์ KM ใหม่")
    past, tnow = bool(opts.get("past")), _fmt(now)
    base = opts.get("base") if isinstance(opts.get("base"), dict) and isinstance(assign, dict) else {}
    count = Counter(t["vno"] for t in pump["trips"] if t["vno"])
    twin = {v for v, n in count.items() if n > 1}
    if twin:
        notes.append("รถที่อยู่ 2 เที่ยวในไฟล์ ระบบไม่แก้ให้ ต้องเช็คเอง: " + ", ".join(sorted(twin)))
    dup = [v["vno"] for v in pump["vehicles"] if v["vno"] in count]
    if dup:
        notes.append("รถที่มีงานข้างบนแล้ว ไม่เอามาจัดซ้ำ: " + ", ".join(dict.fromkeys(dup)))
    intrip = [{"row": t["row"], "vno": t["vno"], "tload": t["tload"], "n1": t["n1"], "n2": t["n2"], "nd": _ndrivers(t["n1"], t["n2"]), "k1": t["k1"],
               "k2": t["k2"], "slots": t["vslots"], "vol": t["vol"], "plate": t["plate"], "note": "", "trip": t["row"]} for t in pump["trips"] if count.get(t["vno"]) == 1]
    veh, seen = [], set()
    for v in intrip + [v for v in pump["vehicles"] if v["vno"] not in count]:
        if v["vno"] in seen:
            notes.append(f"รถ {v['vno']} มี 2 แถวข้างล่าง ใช้แถวแรก")
            continue
        seen.add(v["vno"])
        h = hist.get(v["vno"], [])
        mon = [x for x in h if x["d"][:7] == d[:7]]
        p = (pos or {}).get(v["vno"])
        out = outbound(p, h, now) if p and not p["old"] else None
        if out:
            p.update(back=out, out=f"{h[-1]['to']} {h[-1]['km']:.0f} กม.")
        veh.append({**v, "hist": h[-5:], "dayKm": sum(x["km"] for x in mon) / max(1, len({x["d"] for x in mon})), "monKm": sum(x["km"] for x in mon) * 2, "vtype": vtype.get(v["vno"], ""), "mon": {b: sum(1 for x in mon if x["band"] == b) for b in BAND_TH},
                    "pos": p and {**{k: x for k, x in p.items() if k not in ("at", "line")}, "back": _fmt(p["back"])}, "back": p["back"] if p and not p["old"] else None,
                    "today": [x["ref"] for x in today.get(v["vno"], [])]})
    for v in veh:                                 # รถที่ออกไปแล้ว พิกัดตอนนี้คือระหว่างทาง เอามาเช็คว่ากลับทันไม่ได้
        if past or (v.get("trip") and v["tload"] and v["tload"] <= tnow):
            v["back"] = None
    low = low_sr(hist, vtype, d)
    for v in veh:
        v["low"] = low.get(v["vno"], "")
    # วัดจากกม. ต่อวันที่วิ่งจริง คันที่จอดหายไปหลายวันจึงไม่ถูกนับว่าวิ่งน้อย
    order = sorted(veh, key=lambda v: v["dayKm"])
    for i, v in enumerate(order):
        v["rank"] = i / max(1, len(order) - 1)       # 0 = วิ่งน้อยสุด
    trips = []
    for t in pump["trips"]:
        parts = []
        for x in t["dests"]:
            k, how = book.find(t["org"], x)
            parts.append({"name": x, "km": k, "how": how})
        typed = _n(kms.get(str(t["row"])))
        ks = [x["km"] for x in parts if x["km"]]
        k = typed if typed and typed > 0 else max(ks) if ks else None
        far = max((x for x in parts if x["km"]), key=lambda x: x["km"], default=None)
        miss = [x["name"] for x in parts if not x["km"]]
        how = "พิมพ์เอง" if typed and typed > 0 else (far["how"] if far else "") + (f"{' · ' if far and far['how'] else ''}ไม่มีกม.: {', '.join(miss)}" if miss and far else "")
        trips.append({**t, "km": k, "band": band(k), "how": how, "parts": parts, "fixed": t["vno"] in twin,
                      "old": t["vno"] or _vno(base.get(str(t["row"]))), "gone": bool(t["vno"] and t["tload"] and t["tload"] <= tnow)})
    haspos = pos is not None and not past
    who = {}
    for v in veh:
        for n in {v["n1"], v["n2"]} - {""}:
            who.setdefault(re.sub(r"\s", "", n), []).append(v["vno"])
    twice = [f"{', '.join(x)}" for x in who.values() if len(x) > 1]
    if twice:
        notes.append("พขร. ชื่อเดียวกันอยู่ในรถมากกว่า 1 คัน: รถ " + " / ".join(twice))
    pool, todo = veh, [t for t in trips if not t["fixed"]]
    got = {}
    by = {v["vno"]: v for v in pool}
    if isinstance(assign, dict):
        used = set()
        sent = {t["row"]: _vno(assign[str(t["row"])]) for t in todo if str(t["row"]) in assign}
        for r, x in [*sent.items(), *((t["row"], t["vno"]) for t in todo if t["row"] not in sent)]:
            if x and x in by and x not in used:
                used.add(x)
                got[r] = x
    elif todo:
        gone = {t["vno"] for t in todo if t["gone"] and not past}
        got = {t["row"]: t["vno"] for t in todo if t["vno"] in gone}
        got |= arrange([t for t in todo if t["row"] not in got], [v for v in pool if v["vno"] not in gone], haspos)
    dest = {t["row"]: {name_key(x).removesuffix("1") for x in t["dests"]} for t in trips}

    def own(v):
        """เที่ยววันนี้ในไฟล์ KM = ใบงานของเที่ยวที่รถคันนี้อยู่ในตารางปั๊มเอง (SAP เติมเลข 1 ท้ายชื่อปั๊มบางแห่ง)"""
        return any(name_key(x["to"]).removesuffix("1") in dest.get(v.get("trip"), ()) for x in today[v["vno"]])
    rows, rep, moves = [], {"near": 0, "far": 0}, []
    since = _pdt(pat) or now
    for t in trips:
        v = by.get(got.get(t["row"], ""))
        w, arr = [], None
        if t["fixed"]:
            w.append(["warn", f"รถ {t['vno']} อยู่ {count[t['vno']]} เที่ยวในไฟล์", "รถซ้ำในไฟล์"])
        elif not v:
            w.append(["bad", "ยังไม่มีรถ" + (" (เหลือแต่รถขับ 1 คน ไปสายไกลไม่ได้)" if t["band"] == "far" and pool else ""), "ยังไม่มีรถ"])
        else:
            w += pair(t, v, haspos)[1]
            arr = arrive(t, v, now, haspos, since) if pos is not None else None
            if arr and arr["s"] in ("go", "home") and arr["lv"] == "bad" and all(x[2] != "ไม่ทันโหลด" for x in w):
                w.append(["warn", f"รถน่าจะถึงจุดโหลด {arr['t'][-5:]} น. ช้ากว่าเวลาโหลด {_hm(arr['d'] / 60)}", "ถึงจุดโหลดช้า"])
            kept = v.get("trip") == t["row"]
            mv = None if v.get("trip") else move_reason(t, v, todo, pool)
            if v.get("trip") and v["tload"] and t["tload"] and v["tload"] != t["tload"]:
                h = _hours(_pdt(v["tload"]), _pdt(t["tload"]))
                x = f"{'ช้าลง' if h > 0 else 'เร็วขึ้น'} {_hm(abs(h))}"
                w.append(["info" if h > 0 else "warn", f"รถ {v['vno']} เดิมโหลด {v['tload'][-5:]} มาโหลด {t['tload'][-5:]} ({x})" +
                          ("" if h > 0 else " · เช็คเวลาพักคนขับ"), x])
            if mv:
                moves.append(mv)
                w.append(["warn" if mv["early"] else "info", f"รถตั้งไว้ {mv['from'][-5:]} มารับงานโหลด {mv['to'][-5:]} เพราะ {mv['why']}" +
                          (" · เช็คเวลาพักคนขับ" if mv["early"] else ""), f"รถตั้งไว้ {mv['from'][-5:]}"])
            if v["hist"] and t["band"] in rep and v["hist"][-1]["band"] == t["band"] and not (t["band"] == "near" and v["vtype"] == SR_TYPE):
                rep[t["band"]] += 1
            if not v["hist"] and lastday:
                w.append(["warn", "ไม่มีประวัติรถคันนี้ในไฟล์ KM", "ไม่มีประวัติ"])
            if v["today"] and own(v):
                w.append(["info", f"มีใบงานใน SAP แล้ว ({', '.join(v['today'][:3])}) " + ("ถ้าเปลี่ยนรถต้องแก้ใน SAP ด้วย" if kept else "ของเที่ยวเดิม ต้องแก้ใน SAP ด้วย"), ""])
            elif v["today"]:
                w.append(["warn", f"รถคันนี้มีเที่ยววันที่ {_dth(d)} ในไฟล์ KM แล้ว ({', '.join(v['today'][:3])})", "มีเที่ยววันนี้แล้ว"])
            if not haspos or (kept and t["gone"]):
                pass
            elif not v["pos"]:
                w.append(["warn", "ไม่มีพิกัดรถคันนี้ในชีต", "ไม่มีพิกัด"])
            elif v["pos"] and v["pos"]["old"]:
                w.append(["warn", f"พิกัดเก่า (GPS ล่าสุด {v['pos']['gps'] or '-'}) ใช้เช็คเวลาไม่ได้", "พิกัดเก่า"])
            elif v["pos"] and v["pos"].get("out"):
                w.append(["info", f"น่าจะยังไปส่งไม่ถึง ({v['pos']['out']}) คิดเวลากลับแบบไป-กลับ", ""])
            elif v["pos"] and v["pos"]["atDepot"] and t["tload"] and v["back"] and _hours(v["back"], _pdt(t["tload"])) < 8 and not (kept and _hours(now, _pdt(t["tload"])) < 3):
                w.append(["warn", "ตอนนี้รถอยู่ที่จุดโหลด อาจกำลังไปเที่ยวก่อนหน้า ให้เช็คว่ากลับทัน", "รถอยู่จุดโหลด"])
        if t["hold"]:
            w.append(["warn", "งานรอแก้ไขออเดอร์", "รอแก้ออเดอร์"])
        if not t["km"] and not v and not t["fixed"]:
            w.append(["warn", "ไม่รู้ กม. ของเที่ยวนี้", "ไม่รู้ กม."])
        rows.append({k: t[k] for k in ("row", "depot", "seq", "tload", "tpump", "raw", "km", "band", "how", "fixed", "hold", "old", "gone")} |
                    {"file": bool(t["vno"]), "vno": t["vno"] if t["fixed"] else (v["vno"] if v else ""), "w": w, "n1": t["n1"], "n2": t["n2"],
                     "arr": arr, "pick": t["pick"], "parts": t["parts"], "alts": [] if t["fixed"] or (t["gone"] and not past) else spares(t, v, trips, got, pool, haspos)})
    vout = [{k: v[k] for k in ("row", "vno", "tload", "n1", "n2", "nd", "k1", "k2", "vtype", "low", "slots", "vol", "plate", "hist", "monKm", "mon", "pos")} |
            {"used": v["vno"] in got.values(), "fixed": False} for v in veh]
    lv = [("bad" if any(x[0] == "bad" for x in r["w"]) else "warn" if any(x[0] == "warn" for x in r["w"]) else "ok") for r in rows]
    summ = {"trips": len(rows), "done": sum(1 for r in rows if r["vno"]), "empty": sum(1 for r in rows if not r["vno"]),
            "left": sum(1 for v in vout if not v["used"] and not v["fixed"]), "bad": lv.count("bad"), "warn": lv.count("warn"),
            "band": {b: sum(1 for r in rows if r["band"] == b) for b in BAND_TH}, "repeat": rep,
            "arr": {k: sum(1 for r in rows if r["arr"] and r["arr"]["s"] == k) for k in ("at", "go", "home")} |
            {"late": sum(1 for r in rows if r["arr"] and r["arr"]["s"] in ("go", "home") and r["arr"]["lv"] == "bad")},
            "singleMid": sum(1 for r in rows if r["band"] == "mid" and by.get(r["vno"], {}).get("nd") == 1)}
    return {"date": d, "round": pump["round"], "rows": rows, "vehicles": vout, "notes": notes, "sum": summ, "moves": moves,
            "changes": changes(trips, got, by, haspos), "file": sum(1 for t in trips if t["vno"]), "gone": sum(1 for t in trips if t["gone"]), "past": past,
            "pos": pos is not None, "posAt": (_load("dsp_pos")[0] or {}).get("at", "") if pos is not None else "", "at": now_()[:16], "pumpAt": pat}


def _dth(d):
    return f"{int(d[8:])}/{int(d[5:7])}/{d[:4]}"


# ===================== ไฟล์ออก: แก้เฉพาะช่องที่ย้าย สูตรเดิมทุกช่อง =====================
ROW_RE = r'<row\b[^>]*?\br="%d"[^>]*?(?:/>|>.*?</row>)'
CELL_RE = re.compile(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", re.S)


def _cells(rowxml):
    out = []
    for m in CELL_RE.finditer(rowxml):
        ref = re.search(r'\br="([A-Z]+)\d+"', m[1])
        out.append([ref[1] if ref else "", m[1], m[2] or ""])
    return out


def _val(attrs, inner):
    """ค่าของเซลล์ (ไม่รวมสูตร) -> (t, <v>/<is>)"""
    t = re.search(r'\bt="(\w+)"', attrs)
    return (t[1] if t else ""), "".join(re.findall(r"<v\b[^>]*>.*?</v>|<v\b[^>]*/>|<is>.*?</is>", inner, re.S))


def _put(attrs, f, val):
    t, v = val
    a = re.sub(r'\s*\bt="\w+"', "", attrs).rstrip()
    if v and t:
        a += f' t="{t}"'
    return f"<c{a}>{f}{v}</c>" if f or v else f"<c{a}/>"


def _cn(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def _rebuild(rowxml, n, change):
    """change(คอลัมน์, attrs, สูตร, ค่าเดิม) -> ค่าใหม่ / need = คอลัมน์ที่ต้องมีแม้ไฟล์ไม่มีเซลล์"""
    m = re.match(r"(<row\b[^>]*?)\s*/>$", rowxml, re.S)
    if m:
        rowxml = m[1] + "></row>"
    top = re.match(r"<row\b[^>]*>", rowxml)[0]
    cells = _cells(rowxml)
    have = {c[0] for c in cells}
    for c in change["need"]:
        if c not in have:
            cells.append([c, f' r="{c}{n}"', ""])
    cells.sort(key=lambda c: _cn(c[0]))
    out = []
    for c, attrs, inner in cells:
        f = "".join(re.findall(r"<f\b[^>]*/>|<f\b[^>]*>.*?</f>", inner, re.S))
        out.append(_put(attrs, f, change["fn"](c, f, _val(attrs, inner))))
    return top + "".join(out) + "</row>"


def _col(j):
    from .sheets import col_letter
    return col_letter(j + 1)


def fill_xlsx(raw, pump, assign):
    """ย้าย เบอร์รถ + ลำดับคนขับ (พขร.1/2) ไปแถวเที่ยวที่ได้ (จากแถวข้างล่าง หรือสลับจากเที่ยวอื่น) / แถวข้างล่างที่ใช้แล้วว่างลง
    ถ้ารถเดิมของเที่ยวไม่มีงานแล้ว = ลงไปอยู่แถวข้างล่างที่ว่าง  assign ไม่มีแถวนั้น = รถเดิมในไฟล์
    ค่าที่สูตรเคยคิดไว้ (ชื่อ ทะเบียน เบอร์โทร ช่องน้ำมัน...) ขึ้นกับเบอร์รถของแถวตัวเองเท่านั้น จึงย้ายตามไปด้วย
    โปรแกรมที่ไม่คำนวณสูตรเอง (เช่นตอนอัพเข้าแท็บ TMS) จึงเห็นชื่อถูกต้องทันที"""
    c = pump["cols"]
    cv, cd, ct = _col(c["vno"]), _col(c["dest"]), _col(c["tload"]) if c.get("tload") is not None else ""
    kcols = [_col(c[k]) for k in ("k1", "k2") if c.get(k) is not None]
    trow = {t["row"]: t["vno"] for t in pump["trips"]}
    twin = {v for v, n in Counter(trow.values()).items() if v and n > 1}
    home = {v["vno"]: v["row"] for v in reversed(pump["vehicles"])} | {v: r for r, v in trow.items() if v}      # รถ -> แถวเดิมในไฟล์
    want = {int(r): v for r, v in assign.items() if int(r) in trow and trow[int(r)] not in twin and v != trow[int(r)]}
    want = {r: v for r, v in want.items() if not v or (v in home and v not in twin)}
    src = io.BytesIO(raw)
    zin = zipfile.ZipFile(src)
    wbx = zin.read("xl/workbook.xml").decode("utf-8")
    rel = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    path = None
    for m in re.finditer(r"<sheet\b[^>]*>", wbx):
        nm = re.search(r'\bname="([^"]*)"', m[0])
        if nm and _unesc(nm[1]) == pump["sheet"]:
            rid = re.search(r'\br:id="([^"]+)"', m[0])[1]
            r = next(x for x in re.findall(r"<Relationship\b[^>]*>", rel) if f'Id="{rid}"' in x)
            tg = re.search(r'Target="([^"]+)"', r)[1]
            path = tg.lstrip("/") if tg.startswith("/") else "xl/" + tg
    if not path:
        raise AppError("หาแผ่นงานตารางปั๊มในไฟล์เดิมไม่เจอ")
    xml = zin.read(path).decode("utf-8")
    find = lambda n: re.search(ROW_RE % n, xml, re.S)  # noqa: E731
    new, snap = {}, {}

    def cells(n):
        if n not in snap:
            m = find(n)
            if not m:
                raise AppError(f"แถว {n} ในไฟล์เดิมหาไม่เจอ")
            snap[n] = (m, {x[0]: _val(x[1], x[2]) for x in _cells(m[0])})
        return snap[n]

    def put(n, frm, clear=()):
        """แถว n ได้ค่ารถจากแถว frm (None = ไม่มีรถ) / clear = คอลัมน์ที่ลบค่าทิ้ง"""
        m, vals = cells(n)[0], cells(frm)[1] if frm else {}
        kc = [k for k in kcols if vals.get(k, ("", ""))[1]] if clear else kcols

        def fn(col, f, old):
            return ("", "") if col in clear else vals.get(col, ("", "")) if f or col in kcols or col == cv else old
        new[m.start()] = (m.end(), _rebuild(m[0], n, {"need": kc if clear else [cv, *kcols], "fn": fn}))
    final = {**trow, **want}
    freed = [v for r, v in trow.items() if r in want and v and v not in final.values()]       # รถที่ไม่มีงานแล้ว
    empty = next((r for r, v in want.items() if v and not trow[r]), None)                     # แถวเที่ยวที่ยังไม่มีรถ = ค่าว่างของสูตร
    for r, v in want.items():
        put(r, home[v] if v else empty)
    for v in want.values():
        if v and home[v] not in trow:
            if freed:
                put(home[v], home[freed.pop(0)])
            else:
                put(home[v], empty, clear=(cv, ct, cd))
    out, at = [], 0
    for s in sorted(new):
        out += [xml[at:s], new[s][1]]
        at = new[s][0]
    xml = "".join(out) + xml[at:]
    if "<calcPr" in wbx:                          # ให้ Excel คิดสูตรใหม่ทั้งไฟล์ตอนเปิด
        wbx = re.sub(r"<calcPr\b(?![^>]*fullCalcOnLoad)", '<calcPr fullCalcOnLoad="1"', wbx, count=1)
    else:
        for tag in ("<oleSize", "<customWorkbookViews", "<pivotCaches", "<extLst", "</workbook>"):
            if tag in wbx:
                wbx = wbx.replace(tag, '<calcPr fullCalcOnLoad="1"/>' + tag, 1)
                break
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for it in zin.infolist():
            data = xml.encode() if it.filename == path else wbx.encode() if it.filename == "xl/workbook.xml" else zin.read(it.filename)
            z.writestr(it.filename, data)
    return buf.getvalue()


def _unesc(s):
    from html import unescape
    return unescape(s)


def export(user, assign, at=None):
    """at = เวลาอัพตารางปั๊มที่หน้าเว็บใช้จัด ถ้ามีไฟล์ใหม่กว่านั้นแล้ว = ไม่ให้โหลด (เลขแถวไม่ตรงไฟล์)"""
    _guard(user)
    pump, pat = _pump()
    if not pump:
        raise AppError("ยังไม่มีตารางปั๊ม")
    if at and str_(at) != pat:
        raise AppError("มีการอัพตารางปั๊มใหม่หลังจากจัดรถชุดนี้ กดจัดรถใหม่ก่อนโหลดไฟล์")
    if not isinstance(assign, dict) or not any(assign.values()):
        raise AppError("ยังไม่ได้จัดรถเลย")
    assign = {str_(k): _vno(v) for k, v in assign.items()}
    orig = {str(t["row"]): t["vno"] for t in pump["trips"]}
    n = Counter(v for v in {**orig, **assign}.values() if v)
    if any(v and v != orig.get(k) and n[v] > 1 for k, v in assign.items()):
        raise AppError("มีรถคันเดียวกัน 2 เที่ยว แก้ก่อนโหลดไฟล์")
    r = db.one("select info from tms_store where k='dsp_pump'")
    name = re.sub(r"\.xlsx$", "", str_(r["info"].get("name")) or "ตารางปั๊ม", flags=re.I)
    data = fill_xlsx(base64.b64decode(pump["b64"]), pump, assign)
    return data, f"{name} (จัดรถแล้ว).xlsx"
