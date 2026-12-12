"""แท็บ "เช็คการพ่วง": รายชื่อสถานี + พิกัด จากชีต STD. (Got 2026-12-12)

ชีต STD. (แยกจากชีตหลัก) มีคอลัมน์ Ship to Desc / PlantCode / พิกัด ("lat,lng")
ระบบดึงมาเก็บในตาราง stations (กด "รีเฟรช" เพื่อดึงใหม่) ส่วนการคำนวณเส้นทางทำในเบราว์เซอร์ (OSRM)
"""
import re
from datetime import datetime

from psycopg.types.json import Jsonb

from . import config, db
from .service import TZ, AppError, now_, str_
from .sheets import Sheets, SheetsError

# หัวคอลัมน์ที่รับได้ (เทียบแบบตัดช่องว่าง/จุด ตัวพิมพ์เล็ก)
ST_HEADERS = {
    "NAME": ("shiptodesc", "shipto", "ชื่อสถานี", "สถานี", "ชื่อ", "ปลายทาง", "name"),
    "CODE": ("plantcode", "plant", "รหัส", "รหัสสถานี", "code"),
    "LATLNG": ("พิกัด", "latlng", "latlong", "coordinates", "location"),
    "LAT": ("lat", "latitude", "ละติจูด"),
    "LNG": ("lng", "long", "lon", "longitude", "ลองจิจูด"),
}
# กรอบประเทศไทย (คร่าวๆ) ใช้ตรวจพิกัดที่ผิด เช่น ใส่สลับ lat/lng หรือพิมพ์ผิด
TH_LAT, TH_LNG = (5.5, 20.6), (97.3, 105.7)
MAX_LIST = 30


def _h(x):
    return re.sub(r"[\s._\-()/]", "", str_(x)).lower()


def _num(s):
    try:
        return float(str_(s).strip())
    except ValueError:
        return None


def parse_latlng(s):
    """"13.37, 100.00" / "13.37 100.00" -> (lat, lng) หรือ None"""
    m = re.match(r"^\s*(-?\d+(?:\.\d+)?)\s*[,\s]\s*(-?\d+(?:\.\d+)?)\s*$", str_(s))
    return (float(m[1]), float(m[2])) if m else None


def _in_th(lat, lng):
    return TH_LAT[0] <= lat <= TH_LAT[1] and TH_LNG[0] <= lng <= TH_LNG[1]


def _find_header(rows):
    for i, r in enumerate(rows[:10]):
        h = [_h(x) for x in r]
        col = {}
        for k, names in ST_HEADERS.items():
            for j, x in enumerate(h):
                if x and x in names and j not in col.values():
                    col[k] = j
                    break
        if "NAME" in col and ("LATLNG" in col or ("LAT" in col and "LNG" in col)):
            return i, col
    return None, None


def parse_rows(rows):
    """แถวจากชีต -> (สถานี [[code, name, lat, lng]], แถวที่ใช้ไม่ได้, พิกัดซ้ำแต่ชื่อต่างกัน)"""
    hi, col = _find_header(rows)
    if col is None:
        raise AppError('ไม่พบหัวตาราง "Ship to Desc" + "พิกัด" ในชีต STD. (ต้องมีชื่อสถานี และพิกัด หรือ lat / lng)')
    g = lambda r, k: str_(r[col[k]]).strip() if k in col and col[k] < len(r) else ""  # noqa: E731
    out, bad, seen = [], [], {}
    for n, r in enumerate(rows[hi + 1:], start=hi + 2):
        name, code = g(r, "NAME"), g(r, "CODE")
        if not name and not code:
            continue
        raw = g(r, "LATLNG") if "LATLNG" in col else f'{g(r, "LAT")},{g(r, "LNG")}'
        ll = parse_latlng(raw) if "LATLNG" in col else (
            (_num(g(r, "LAT")), _num(g(r, "LNG"))) if _num(g(r, "LAT")) is not None and _num(g(r, "LNG")) is not None else None)
        why = "" if ll else ("ไม่มีพิกัด" if not raw.strip(", ") else "พิกัดอ่านไม่ได้")
        if ll and not _in_th(*ll):
            why = "พิกัดอยู่นอกประเทศไทย" + (" (น่าจะใส่ lat / lng สลับกัน)" if _in_th(ll[1], ll[0]) else "")
        if why:
            bad.append({"row": n, "name": name, "code": code, "raw": raw.strip(", "), "why": why})
            continue
        lat, lng = round(ll[0], 7), round(ll[1], 7)
        out.append([code, name, lat, lng])
        seen.setdefault((round(lat, 5), round(lng, 5)), []).append([n, name, code])
    dupes = [v for v in seen.values() if len({x[1] for x in v}) > 1]   # คนละชื่อ แต่พิกัดเดียวกัน
    return out, bad, dupes


def reload_stations(user, sh=None):
    """ดึงรายชื่อสถานีจากชีต STD. ใหม่ (แทนของเดิมทั้งหมด)"""
    try:
        sh = sh or Sheets(config.STATION_SHEET_ID)
        meta = sh.meta()["sheets"]
        p = next((s["properties"] for s in meta if s["properties"]["sheetId"] == config.STATION_GID), meta[0]["properties"])
        rows = sh.get(p["title"], f"A1:Z{p['gridProperties'].get('rowCount', 5000)}")
    except SheetsError as e:
        msg = str(e)
        if "(403)" in msg or "(404)" in msg:
            msg = ("อ่านชีต STD. ไม่ได้: บัญชีบริการยังไม่มีสิทธิ์ดูชีตนี้ — เปิดชีต STD. > แชร์ > ใส่อีเมล "
                   f"{config.service_account_email() or 'ของบัญชีบริการ'} แล้วเลือก \"ผู้มีสิทธิ์อ่าน\" (Viewer)")
        raise AppError(msg)
    out, bad, dupes = parse_rows(rows)
    if not out:
        raise AppError("ชีต STD. ไม่มีสถานีที่มีพิกัดใช้ได้เลย")
    at = now_()
    with db.transaction():
        with db.conn().cursor() as cur:
            cur.execute("delete from stations")
            cur.executemany("insert into stations (seq, code, name, lat, lng) values (%s,%s,%s,%s,%s)",
                            [(i, *r) for i, r in enumerate(out)])
            cur.execute("delete from stations_meta")
            cur.execute("insert into stations_meta (id, at, by, sheet, bad, dupes) values (1,%s,%s,%s,%s,%s)",
                        (at, user, p["title"], Jsonb(bad), Jsonb(dupes)))
    return _payload()


def _age_min(at):
    """ดึงจากชีตมาแล้วกี่นาที (อ่านเวลาไม่ได้ = ถือว่าเก่ามาก ให้ดึงใหม่)"""
    try:
        t = datetime.strptime(str_(at)[:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=TZ)
    except ValueError:
        return 10 ** 6
    return max(0, int((datetime.now(TZ) - t).total_seconds() // 60))


def _payload():
    m = db.one("select at, by, sheet, bad, dupes from stations_meta where id=1") or {}
    rows = [[r["code"], r["name"], r["lat"], r["lng"]] for r in
            db.query("select code, name, lat, lng from stations order by seq")]
    bad, dupes = m.get("bad") or [], m.get("dupes") or []
    return {"rows": rows, "at": str_(m.get("at"))[:16], "ageMin": _age_min(m.get("at")), "by": str_(m.get("by")), "sheet": str_(m.get("sheet")),
            "badCount": len(bad), "bad": bad[:MAX_LIST], "dupeCount": len(dupes), "dupes": dupes[:MAX_LIST],
            "sheetUrl": f"https://docs.google.com/spreadsheets/d/{config.STATION_SHEET_ID}/edit#gid={config.STATION_GID}"}


def get_stations(user):
    """รายชื่อสถานีที่เก็บไว้ (ยังไม่เคยดึง = ดึงจากชีตให้ครั้งแรก)"""
    if not db.one("select 1 as x from stations limit 1"):
        return reload_stations(user)
    return _payload()
