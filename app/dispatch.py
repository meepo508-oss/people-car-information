"""เมนู "จัดรถ" (Got 2026-12-24): จับคู่เที่ยวในตารางปั๊ม (ปลายทางอยู่ข้างบน) กับรถที่ยังไม่มีงาน (เบอร์รถอยู่ข้างล่าง)

ข้อมูลเข้า
- ตารางปั๊ม .xlsx : เก็บไฟล์จริงไว้ทั้งไฟล์ ตอนโหลดออกแก้เฉพาะช่อง เบอร์รถ / ลำดับคนขับ / เวลา ของแถวที่ย้าย สูตรทุกช่องคงเดิม
- KM.xlsx (ไฟล์ส่งออกจาก SAP) : ไฟล์ใหญ่เกินที่ Vercel รับ เบราว์เซอร์จึงอ่านเองแล้วส่งมาเฉพาะช่องที่ใช้ (1 Reference = 1 เที่ยวของรถ 1 คัน)
- ชีต "สถานะรถ real-time" แท็บ DATA : เวลาที่รถแต่ละคันจะกลับถึงฟลีตศรีราชา

กฎ (เรียงตามความสำคัญ)
1. ขับ 1 คน ไม่ไปสายไกลเด็ดขาด (จัดไม่ได้ = ปล่อยว่าง ขึ้นแดง) ไปสายกลางเมื่องานใกล้ไม่พอ
2. รถต้องกลับถึงฟลีตทันเวลาโหลด
3. ไม่ให้สายเดิมซ้ำติดกัน (ใกล้-ใกล้ / ไกล-ไกล) โดยเฉพาะ 3 รอบ
4. ใช้เวลาโหลดที่ทีมตั้งให้รถ ถ้าทำได้ / รถที่วิ่งน้อยในเดือนนี้ได้สายยาวก่อน
"""
import base64
import io
import re
import zipfile
from datetime import datetime, timedelta
from math import asin, cos, radians, sin, sqrt

from . import config, db
from .service import TZ, AppError, now_, str_
from .sheets import Sheets, SheetsError
from .tms import _fmt, _guard, _load, _pdt, _pump_header, _save, _t, parse_when

NEAR_MAX, MID_MAX = 200, 400            # กม.: ใกล้ 1-200 / กลาง 201-400 / ไกล 401+
BAND_TH = {"near": "ใกล้", "mid": "กลาง", "far": "ไกล"}
# ไฟล์ KM ที่ส่งออกจาก SAP ตรงๆ ไม่มีช่อง "ต้นทาง" -> ดูจาก Transport Plan Pt (เทียบกับไฟล์ที่ทีมเติมต้นทางเอง 21,945 แถว ธ.ค. 2026)
# 1133 / 1233 (Fleet SR) มีหลายต้นทางปนกัน จึงไม่ใช้เป็นระยะของปั๊ม
ORG_TPP = {"1119": "TOP SR", "1219": "TOP SR", "1113": "คลังNK", "1213": "คลังNK"}
MAX_PUMP = 3 * 1024 * 1024
MAX_KM_ROWS = 60_000
FLEET = (13.117093, 101.015555)         # พิกัดฟลีตศรีราชา (ค่าเดียวกับชีตสถานะรถ)
ROAD_FACTOR = 1.3                       # ระยะตรง -> ระยะถนนโดยประมาณ (ใช้เฉพาะปั๊มที่ไม่มีกม. ในไฟล์ KM)
OPTS = {"km": ("oneway", "round"), "early": ("gps", "fixed"), "single": ("near", "alt")}

# น้ำหนักของกฎ (มาก = เลี่ยงมาก)
FORBID = 10 ** 9
C_EMPTY, C_LATE, C_FIXED, C_SINGLE_MID = 10 ** 7, 10 ** 6, 3 * 10 ** 6, 10 ** 5
C_REPEAT, C_REPEAT3, C_MIDMID, C_EARLY = 2 * 10 ** 4, 5 * 10 ** 4, 4000, 9000
C_LATER_H, C_EARLY_H, C_NOGPS, C_DOUBLE_NEAR, C_UNKNOWN = 250, 300, 3000, 1500, 2000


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


def _road_est(lat, lng):
    a, b, c, d = map(radians, (*FLEET, lat, lng))
    h = sin((c - a) / 2) ** 2 + cos(a) * cos(c) * sin((d - b) / 2) ** 2
    return round(2 * 6371 * asin(sqrt(h)) * ROAD_FACTOR)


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


def upload_km(user, name, rows, names=None):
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
    info = {"name": str_(name)[:120], "trips": len(data["trips"]), "vehicles": len({t[0] for t in data["trips"]}),
            "from": min(days), "to": max(days), "bad": bad, "nokm": sum(1 for t in data["trips"] if not t[3])}
    _save("dsp_km", data, info, user)
    return state(user)


# ===================== อัพตารางปั๊ม =====================
def _ndrivers(*names):
    return sum(1 for x in names if _t(x) not in ("", "0", "0.0"))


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
                                  "urgent": "ด่วน" in dest, "hold": bool(re.search(r"รอ\s*แก้ไข", dest)),
                                  "slots": int(m[1]) if m else 0})
                elif vno and re.search(r"\d", vno) and not re.search(r"\d", seq):
                    veh.append({"row": n, "vno": vno, "tload": tl, "n1": n1, "n2": n2, "nd": _ndrivers(n1, n2),
                                "slots": ns, "plate": _t(g(r, k["ทะเบียน"])), "note": dest[:40]})
                elif seq and not re.search(r"\d", seq) and len(seq) <= 20:
                    cur = depot or seq
            return {"date": d, "round": rnd, "sheet": ws.title, "title": title[:200], "trips": trips, "vehicles": veh,
                    "cols": {"tload": col.get("tload"), "dest": col["dest"], "vno": col["vno"], "k1": k["พขร.1"], "k2": k["พขร.2"]}}
    finally:
        wb.close()
    raise AppError("ไม่พบตารางปั๊มในไฟล์นี้ (ต้องมีหัว ลำดับ / เวลาถึงปั๊ม / ปลายทาง / เบอร์รถ)")


def upload_pump(user, name, b64):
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
    return state(user)


def state(user):
    _guard(user)
    out = {"posUrl": f"https://docs.google.com/spreadsheets/d/{config.POS_SHEET_ID}/edit", "svc": config.service_account_email()}
    for k in ("dsp_km", "dsp_pump"):
        r = db.one("select at, by, info from tms_store where k=%s", (k,))
        out[k[4:]] = {**(r["info"] or {}), "at": str_(r["at"])[:16], "by": str_(r["by"])} if r else None
    return out


# ===================== พิกัดรถ =====================
POS_COLS = {"vno": ("เบอร์รถ",), "km": ("KMจากปัจจุบันถึงฟลีต", "KMปัจจุบันถึงฟลีตSR"),
            "eta": ("เวลาเดินทางถึงฟลีต", "เวลาเดินทางถึงฟลีตSR"), "loc": ("LocalLocation",),
            "gps": ("GPSDateTime",), "park": ("จอดชม.:นาที", "จอดชม.-นาที"), "depot": ("ถึงจุดรับน้ำมัน", "เวลาถึงจุดโหลด")}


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
        gt = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4}),?\s*(\d{1,2}):(\d\d)", g(r, "gps"))
        at = datetime(int(gt[3]), int(gt[2]), int(gt[1]), int(gt[4]), int(gt[5])) if gt else None
        out[v] = {"back": now + timedelta(hours=int(m[1]), minutes=int(m[2])), "km": _n(g(r, "km")), "loc": g(r, "loc")[:120],
                  "gps": _fmt(at) if at else "", "old": bool(at and now - at > timedelta(hours=3)) or not at,
                  "park": g(r, "park"), "atDepot": bool(g(r, "depot"))}
    return out


def read_positions(notes, sh=None, now=None):
    now = now or datetime.now(TZ).replace(tzinfo=None, second=0, microsecond=0)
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


def _opts(o):
    o = o if isinstance(o, dict) else {}
    return {k: o.get(k) if o.get(k) in v else v[0] for k, v in OPTS.items()}


def _hours(a, b):
    return (b - a).total_seconds() / 3600


def pair(t, v, opt, haspos):
    """คะแนนของคู่ (เที่ยว, รถ) + เหตุผล -> (cost, [[ระดับ, ข้อความ]])  ระดับ: bad แดง / warn เหลือง"""
    c, w = 0, []
    b, h = t["band"], v["hist"]
    if v["nd"] <= 1:
        if b == "far":
            c += FORBID
            w.append(["bad", "ขับ 1 คน แต่เป็นสายไกล (ให้เปลี่ยนรถ หรือเพิ่มคนขับ)"])
        elif b == "mid":
            c += C_SINGLE_MID if opt["single"] == "near" else C_MIDMID
            w.append(["warn", "ขับ 1 คน ไปสายกลาง (สายใกล้ไม่พอ)" if opt["single"] == "near" else "ขับ 1 คน ไปสายกลาง"])
        elif not b:
            c += C_SINGLE_MID // 2
        if not v["nd"]:
            w.append(["bad", "รถคันนี้ไม่มีชื่อ พขร."])
            c += C_LATE
    elif b == "near":
        c += C_DOUBLE_NEAR
    if t["slots"] and v["slots"] != t["slots"]:
        c += C_FIXED
        w.append(["bad", f"งานระบุ {t['slots']} ช่อง แต่รถมี {v['slots'] or '-'} ช่อง"])
    elif not t["slots"] and v["slots"] and v["slots"] < 8:
        c += C_LATER_H           # เก็บรถช่องน้อยไว้ให้งานที่ระบุช่องก่อน
    # --- เวลาโหลด ---
    tl, vl = _pdt(t["tload"]) if t["tload"] else None, _pdt(v["tload"]) if v["tload"] else None
    if tl and v.get("back") and v["back"] > tl:
        late = _hours(tl, v["back"])
        c += C_LATE + int(late * 1000)
        w.append(["bad", f"รถน่าจะกลับถึงฟลีต {_fmt(v['back'])[-5:]} น. ({v['back'].day}/{v['back'].month}) ช้ากว่าเวลาโหลด {_hm(late)}"])
    if tl and vl and tl < vl:
        e = _hours(tl, vl)
        c += C_EARLY + int(e * C_EARLY_H) + (C_FIXED if opt["early"] == "fixed" else 0)
        ok = v.get("back") and v["back"] <= tl
        if not ok and not v.get("back"):
            c += C_NOGPS if not haspos else C_LATE // 2
        w.append(["warn" if opt["early"] == "gps" else "bad",
                  f"เลื่อนโหลดเร็วขึ้นจาก {_fmt(vl)[-5:]} เป็น {_fmt(tl)[-5:]}" +
                  (" · พิกัดบอกว่ากลับทัน แต่ให้เช็คเวลาพักคนขับ" if ok else " · ยังไม่ได้ยืนยันว่ารถกลับทัน")])
    elif tl and vl and tl > vl:
        c += int(_hours(vl, tl) * C_LATER_H)
    # --- ไม่ให้สายซ้ำ ---
    last = [x["band"] for x in h[-2:] if x["band"]]
    if b and last and last[-1] == b:
        run = 2 if len(last) > 1 and last[0] == b else 1
        if b == "mid":
            c += C_MIDMID * run
        else:
            c += C_REPEAT3 if run == 2 else C_REPEAT
            w.append(["warn", f"สาย{BAND_TH[b]}ซ้ำติดกัน {run + 1} รอบ"])
    # --- กม. สะสมเดือนนี้: คันที่วิ่งน้อยได้สายยาวก่อน ---
    if t["km"]:
        c += int(v["rank"] * min(t["km"], 900))
    else:
        c += C_UNKNOWN
        w.append(["warn", "ไม่รู้ กม. ของเที่ยวนี้ (พิมพ์ กม. ขาเดียวในช่องได้)"])
    return c, w


def _hm(hours):
    m = round(hours * 60)
    return f"{m // 60}:{m % 60:02d} ชม."


def build(user, opt=None, kms=None, assign=None, sh=None, now=None):
    """จัดรถ / assign = {แถวเที่ยว: เบอร์รถ} ที่เลือกเอง -> ไม่จัดใหม่ แค่ตรวจกฎซ้ำ"""
    _guard(user)
    pump, pat = _load("dsp_pump")
    km, _ = _load("dsp_km")
    if not pump or not km:
        raise AppError("อัพให้ครบ 2 ไฟล์ก่อน: ตารางปั๊ม และไฟล์ KM")
    opt = _opts(opt)
    kms = kms if isinstance(kms, dict) else {}
    notes = []
    mul = 2 if opt["km"] == "round" else 1
    coords = [(r["name"], r["lat"], r["lng"]) for r in db.query("select name, lat, lng from stations")]
    book = KmBook(km["stations"], coords)
    pos = read_positions(notes, sh, now)
    d = pump["date"]
    # ประวัติรถ (ก่อนวันที่จัด)
    hist, today = {}, {}
    for v, day, tm, k, to, ref in km["trips"]:
        x = {"d": day, "t": tm, "km": k * mul, "band": band(k * mul), "to": to, "ref": ref}
        (hist if day < d else today).setdefault(v, []).append(x)
    lastday = max([t[1] for t in km["trips"] if t[1] < d] or [""])
    if lastday and (datetime.strptime(d, "%Y-%m-%d") - datetime.strptime(lastday, "%Y-%m-%d")).days > 1:
        notes.append(f"ไฟล์ KM มีข้อมูลถึงวันที่ {_dth(lastday)} แต่กำลังจัดของวันที่ {_dth(d)} เที่ยวล่าสุดอาจไม่ครบ ควรอัพไฟล์ KM ใหม่")
    veh, seen = [], set()
    for v in pump["vehicles"]:
        if v["vno"] in seen:
            notes.append(f"รถ {v['vno']} มี 2 แถวข้างล่าง ใช้แถวแรก")
            continue
        seen.add(v["vno"])
        h = hist.get(v["vno"], [])
        mon = [x for x in h if x["d"][:7] == d[:7]]
        p = (pos or {}).get(v["vno"])
        veh.append({**v, "hist": h[-5:], "monKm": sum(x["km"] for x in mon) * 2 // mul, "mon": {b: sum(1 for x in mon if x["band"] == b) for b in BAND_TH},
                    "pos": p and {**p, "back": _fmt(p["back"])}, "back": p["back"] if p and not p["old"] else None,
                    "today": [x["ref"] for x in today.get(v["vno"], [])]})
    order = sorted(veh, key=lambda v: v["monKm"])
    for i, v in enumerate(order):
        v["rank"] = i / max(1, len(order) - 1)       # 0 = วิ่งน้อยสุด
    trips = []
    for t in pump["trips"]:
        parts = []
        for x in t["dests"]:
            k, how = book.find(t["org"], x)
            parts.append({"name": x, "km": k and k * mul, "how": how})
        typed = _n(kms.get(str(t["row"])))
        ks = [x["km"] for x in parts if x["km"]]
        k = typed if typed and typed > 0 else max(ks) if ks else None
        far = max((x for x in parts if x["km"]), key=lambda x: x["km"], default=None)
        miss = [x["name"] for x in parts if not x["km"]]
        how = "พิมพ์เอง" if typed and typed > 0 else (far["how"] if far else "") + (f"{' · ' if far and far['how'] else ''}ไม่มีกม.: {', '.join(miss)}" if miss and far else "")
        trips.append({**t, "km": k, "band": band(k), "how": how, "parts": parts, "fixed": bool(t["vno"])})
    fixed = {t["vno"] for t in trips if t["fixed"]}
    dup = [v["vno"] for v in veh if v["vno"] in fixed]
    if dup:
        notes.append("รถที่มีงานข้างบนแล้ว ไม่เอามาจัดซ้ำ: " + ", ".join(dup))
    pool = [v for v in veh if v["vno"] not in fixed]
    todo = [t for t in trips if not t["fixed"]]
    got = {}
    by = {v["vno"]: v for v in pool}
    if isinstance(assign, dict):
        used = set()
        for t in todo:
            x = _vno(assign.get(str(t["row"])))
            if x and x in by and x not in used:
                used.add(x)
                got[t["row"]] = x
    elif todo:
        dummy = [C_EMPTY * 5] * len(todo)            # ไม่มีรถที่เหมาะ = ปล่อยว่าง ดีกว่าจัดผิดกฎเด็ดขาด
        cost = [[pair(t, v, opt, pos is not None)[0] for v in pool] + dummy for t in todo]
        for t, j in zip(todo, assign_min(cost)):
            if j is not None and j < len(pool):
                got[t["row"]] = pool[j]["vno"]
    rows, rep = [], {"near": 0, "far": 0}
    for t in trips:
        v = by.get(got.get(t["row"], ""))
        w = []
        if t["fixed"]:
            w.append(["info", "มีเบอร์รถในไฟล์อยู่แล้ว ไม่แก้"])
        elif not v:
            w.append(["bad", "ยังไม่มีรถ" + (" (เหลือแต่รถขับ 1 คน ไปสายไกลไม่ได้)" if t["band"] == "far" and pool else "")])
        else:
            w += pair(t, v, opt, pos is not None)[1]
            if v["hist"] and t["band"] in rep and v["hist"][-1]["band"] == t["band"]:
                rep[t["band"]] += 1
            if not v["hist"]:
                w.append(["warn", "ไม่มีประวัติรถคันนี้ในไฟล์ KM"])
            if v["today"]:
                w.append(["warn", f"รถคันนี้มีเที่ยววันที่ {_dth(d)} ในไฟล์ KM แล้ว ({', '.join(v['today'][:3])})"])
            if pos is not None and not v["pos"]:
                w.append(["warn", "ไม่มีพิกัดรถคันนี้ในชีต"])
            elif v["pos"] and v["pos"]["old"]:
                w.append(["warn", f"พิกัดเก่า (GPS ล่าสุด {v['pos']['gps'] or '-'}) ใช้เช็คเวลาไม่ได้"])
            elif v["pos"] and v["pos"]["atDepot"] and t["tload"] and v["back"] and _hours(v["back"], _pdt(t["tload"])) < 8:
                w.append(["warn", "ตอนนี้รถอยู่ที่จุดโหลด อาจกำลังไปเที่ยวก่อนหน้า ให้เช็คว่ากลับทัน"])
        if t["hold"]:
            w.append(["warn", "งานรอแก้ไขออเดอร์"])
        if not t["km"] and not v and not t["fixed"]:
            w.append(["warn", "ไม่รู้ กม. ของเที่ยวนี้"])
        rows.append({k: t[k] for k in ("row", "depot", "seq", "tload", "tpump", "raw", "km", "band", "how", "fixed", "hold")} |
                    {"vno": t["vno"] if t["fixed"] else (v["vno"] if v else ""), "w": w, "n1": t["n1"], "n2": t["n2"]})
    vout = [{k: v[k] for k in ("row", "vno", "tload", "n1", "n2", "nd", "slots", "plate", "hist", "monKm", "mon", "pos")} |
            {"used": v["vno"] in got.values(), "fixed": v["vno"] in fixed} for v in veh]
    lv = [("bad" if any(x[0] == "bad" for x in r["w"]) else "warn" if any(x[0] == "warn" for x in r["w"]) else "ok") for r in rows]
    summ = {"trips": len(rows), "done": sum(1 for r in rows if r["vno"]), "empty": sum(1 for r in rows if not r["vno"]),
            "left": sum(1 for v in vout if not v["used"] and not v["fixed"]), "bad": lv.count("bad"), "warn": lv.count("warn"),
            "band": {b: sum(1 for r in rows if r["band"] == b) for b in BAND_TH}, "repeat": rep,
            "singleMid": sum(1 for r in rows if r["band"] == "mid" and by.get(r["vno"], {}).get("nd") == 1)}
    return {"date": d, "round": pump["round"], "rows": rows, "vehicles": vout, "notes": notes, "sum": summ, "opt": opt,
            "pos": pos is not None, "at": now_()[:16], "pumpAt": pat}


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
    """ย้าย เบอร์รถ + ลำดับคนขับ (พขร.1/2) จากแถวข้างล่างขึ้นไปแถวเที่ยว / แถวเดิมว่างลง
    ค่าที่สูตรเคยคิดไว้ (ชื่อ ทะเบียน เบอร์โทร ช่องน้ำมัน...) ขึ้นกับเบอร์รถของแถวตัวเองเท่านั้น จึงย้ายตามไปด้วย
    โปรแกรมที่ไม่คำนวณสูตรเอง (เช่นตอนอัพเข้าแท็บ TMS) จึงเห็นชื่อถูกต้องทันที"""
    c = pump["cols"]
    cv, cd, ct = _col(c["vno"]), _col(c["dest"]), _col(c["tload"]) if c.get("tload") is not None else ""
    kcols = [_col(c[k]) for k in ("k1", "k2") if c.get(k) is not None]
    vrow = {v["vno"]: v["row"] for v in reversed(pump["vehicles"])}
    trow = {t["row"]: t for t in pump["trips"]}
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
    new = {}
    used = set()
    for row, vno in assign.items():
        row = int(row)
        if row not in trow or trow[row]["vno"] or vno not in vrow or vno in used:
            continue
        used.add(vno)
        a, b = find(row), find(vrow[vno])
        if not a or not b:
            raise AppError(f"แถว {row} / {vrow[vno]} ในไฟล์เดิมหาไม่เจอ")
        va = {x[0]: _val(x[1], x[2]) for x in _cells(a[0])}
        vb = {x[0]: _val(x[1], x[2]) for x in _cells(b[0])}
        move = [cv, *kcols]

        def up(col, f, old, vb=vb):
            return vb.get(col, ("", "")) if f or col in move else old

        def down(col, f, old, va=va):
            if f or col in kcols:
                return va.get(col, ("", ""))      # แถวเที่ยวเดิมยังไม่มีรถ = ค่าว่างของสูตร
            return ("", "") if col in (cv, ct, cd) else old
        new[a.start()] = (a.end(), _rebuild(a[0], row, {"need": move, "fn": up}))
        new[b.start()] = (b.end(), _rebuild(b[0], vrow[vno], {"need": [k for k in kcols if va.get(k, ("", ""))[1]], "fn": down}))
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
    pump, pat = _load("dsp_pump")
    if not pump:
        raise AppError("ยังไม่มีตารางปั๊ม")
    if at and str_(at) != pat:
        raise AppError("มีการอัพตารางปั๊มใหม่หลังจากจัดรถชุดนี้ กดจัดรถใหม่ก่อนโหลดไฟล์")
    if not isinstance(assign, dict) or not any(assign.values()):
        raise AppError("ยังไม่ได้จัดรถเลย")
    vals = [_vno(x) for x in assign.values() if x]
    if len(vals) != len(set(vals)):
        raise AppError("มีรถคันเดียวกัน 2 เที่ยว แก้ก่อนโหลดไฟล์")
    r = db.one("select info from tms_store where k='dsp_pump'")
    name = re.sub(r"\.xlsx$", "", str_(r["info"].get("name")) or "ตารางปั๊ม", flags=re.I)
    data = fill_xlsx(base64.b64decode(pump["b64"]), pump, {k: _vno(v) for k, v in assign.items() if v})
    return data, f"{name} (จัดรถแล้ว).xlsx"
