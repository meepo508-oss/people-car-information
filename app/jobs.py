"""อัพงานการทำงาน รถ/คน (Got 2026-12-08)

อ่านไฟล์ Excel งานขนส่ง (B100 / สถานี / โอนคลัง ... หัวตารางแบบเดียวกัน) แล้วเตรียมรายการให้ดูก่อนบันทึก:
- รถที่อยู่ในไฟล์ (จับคู่ด้วยเบอร์รถ ถ้าไม่เจอใช้ทะเบียนหัว) = ปฏิบัติงาน + หมายเหตุ = ปลายทาง
- คนที่อยู่ในไฟล์ (จับคู่ด้วยรหัส ถ้าไม่เจอใช้ชื่อ) = W (วันอาทิตย์ = WH) + หมายเหตุ = ปลายทาง
- ที่ไม่มีในไฟล์ ไม่แตะ (ปล่อยว่างให้กรอกเอง)
- ที่บันทึกไว้แล้วเป็นสถานะเดียวกัน = รวมปลายทางในหมายเหตุ / เป็นสถานะอื่น (เช่น CM, SL) = ไม่ทับ เว้นแต่ผู้ใช้ติ๊กเอง
- อัพไฟล์ใหม่ที่ วันที่ + ประเภทงาน + รอบงาน ซ้ำกับที่เคยอัพ = แทนของเดิม (Got 2026-12-08):
  ปลายทางจากไฟล์เก่าถูกเอาออก / รถ-คนที่ไม่มีในไฟล์ใหม่ถูกล้าง (เฉพาะที่ยังเป็น ปฏิบัติงาน / W จากไฟล์)
  จำว่าอะไรมาจากไฟล์ไหนในตาราง job_items / ที่กรอกมือ (สถานะอื่น หรือหมายเหตุที่พิมพ์เอง) ไม่ถูกลบ
บันทึกผ่าน save() -> service.save_vehicle_log_multi / save_attendance_multi เดิม (มีประวัติแก้ไข + ส่งไปชีตเหมือนกรอกมือ)
"""
import base64
import binascii
import io
import re
from datetime import date, datetime

from psycopg.types.json import Jsonb

from . import config, db, service
from .service import AppError, holiday_name, now_, read_master, str_, validate_date

V_OK = "ปฏิบัติงาน"
P_OK = ("W", "WH")
MAX_FILES = 10
MAX_BYTES = 4 * 1024 * 1024          # รวมทุกไฟล์ (Vercel รับคำขอได้ไม่เกิน ~4.5 MB)
SEP = " / "
TYPE_ORDER = {"โอนคลัง": 0, "สถานี": 1, "B100": 2}
NO_TYPE = "ไม่ระบุประเภทงาน"
FILE_BY = "อัพไฟล์"   # ผู้บันทึก = "ชื่อ (อัพไฟล์)" แยกจากที่คนกดเอง (Got 2026-12-08) แบบเดียวกับ grid.IMPORT_BY

# หัวตารางในไฟล์งาน (เทียบแบบตัดช่องว่าง/จุด/วงเล็บ) - ต้องมี เบอร์รถ หรือ ทะเบียนหัว
JOB_HEADERS = {
    "TYPE": ("ประเภทงาน",),
    "REF": ("REFERENCENO", "REFNO", "REFERENCE", "เลขที่อ้างอิง", "SHIPMENTNO", "SHIPMENT"),
    "ROUND": ("รอบงาน",),
    "LOAD": ("วันที่เวลาโหลดPLANNED", "วันที่เวลาโหลด", "วันที่โหลด", "เวลาถึงจุดโหลด", "วันที่"),
    "SEQ": ("ลำดับปลายทาง",),
    "DEST": ("ปลายทาง", "ชื่อปลายทาง"),
    "VNO": ("เบอร์รถ",),
    "HEAD": ("ทะเบียนหัว", "ทะเบียนรถ", "ทะเบียน", "หัว"),
    "TAIL": ("ทะเบียนหาง", "หาง"),
    # ตารางจัดส่ง งานรวมปั๊ม: ชื่อคนโหลด / ชื่อ-สกุล 2 (คอลัมน์ พขร.1 / พขร.2 ในไฟล์นั้นเป็นเลข 1-2 ไม่ใช่ชื่อ)
    "N1": ("ชื่อพขร1", "ชื่อพขร", "ชื่อคนโหลด", "ชื่อสกุล1", "พขร1"),
    "N2": ("ชื่อพขร2", "ชื่อสกุล2", "พขร2"),
    "C1": ("รหัสพขร1", "รหัสพขร"),
    "C2": ("รหัสพขร2",),
}


def _hnorm(h):
    return re.sub(r"[^0-9A-Za-z฀-๿]", "", str_(h)).upper()


def _cell(v):
    """ค่าในเซลล์ -> ข้อความ (639.0 -> "639")"""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, (datetime, date)):
        return v.isoformat()
    return str(v).strip()


def _date(v):
    """วันที่ในไฟล์ -> YYYY-MM-DD หรือ "" (รับ datetime, 2026-12-08 09:00, 08/12/2026, 08/12/2569)"""
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 30000 <= v < 80000:   # เลขวันที่แบบ Excel (เซลล์ไม่ได้ตั้งรูปแบบวันที่) 46000 = 2025-12-09
            return date.fromordinal(date(1899, 12, 30).toordinal() + int(v)).isoformat()
        return ""
    s = str_(v)
    m = re.match(r"^(\d{4})\s*([-/.])\s*(\d{1,2})\s*\2\s*(\d{1,2})(?!\d)", s)
    if m:
        y, mo, d = int(m[1]), int(m[3]), int(m[4])
    else:
        # 01.05.2026 / 01.05.2569 / 01-05-2026 / 01-05-2569 / 01/05/2026 / 01/05/2569 (Got 2026-12-14)
        m = re.match(r"^(\d{1,2})\s*([/.-])\s*(\d{1,2})\s*\2\s*(\d{4})(?!\d)", s)
        if not m:
            return ""
        d, mo, y = int(m[1]), int(m[3]), int(m[4])
    if y > 2400:
        y -= 543   # พ.ศ.
    try:
        return date(y, mo, d).isoformat()
    except ValueError:
        return ""


def plate_norm(s):
    """ทะเบียนเทียบกันได้: "กท700-3209" = "700-3209" (ตัดตัวย่อจังหวัดนำหน้า ขีด จุด ช่องว่าง)"""
    s = re.sub(r"[\s.\-]", "", str_(s))
    return re.sub(r"^[ก-ฮ]+", "", s)   # ตัดตัวย่อจังหวัด เช่น กท / กทม นำหน้า


def code_norm(s):
    return re.sub(r"\.0$", "", str_(s)).lstrip("0")


def name_norm(s):
    s = re.sub(r"\s+", "", str_(s))
    return re.sub(r"^(นาย|นางสาว|นาง|น\.ส\.)", "", s)


def _decode(f):
    if not isinstance(f, dict):
        raise AppError("รูปแบบไฟล์ไม่ถูกต้อง")
    name = str_(f.get("name"))[:120] or "ไฟล์"
    try:
        raw = base64.b64decode(str_(f.get("data")).split(",")[-1], validate=True)
    except (binascii.Error, ValueError):
        raise AppError(f'อ่านไฟล์ "{name}" ไม่ได้')
    return name, raw


DATE_RE = re.compile(r"(?<!\d)(\d{4}) ?([-_.]) ?(\d{1,2}) ?\2 ?(\d{1,2})(?!\d)"
                     r"|(?<!\d)(\d{1,2}) ?([-_./]) ?(\d{1,2}) ?\6 ?(\d{4})(?!\d)")


def _find_date(s):
    """วันที่แรกในข้อความ (ชื่อไฟล์ / หัวกระดาษ) -> YYYY-MM-DD หรือ ""
    รับ 2026-12-08, 2026_12_08, 08.12.2026, 08.12.2569, 08-12-2026, 08-12-2569, 08/12/2026, 08/12/2569, 08_12_2569
    (ตัวคั่นทั้ง 2 ที่ต้องเหมือนกัน กันเลขอื่นในชื่อไฟล์ เช่น รอบ1-2.2026 / พ.ศ. ลบ 543 ให้)"""
    s = str_(s)
    for m in DATE_RE.finditer(s):
        y, mo, d = (m[1], m[3], m[4]) if m[1] else (m[8], m[7], m[5])
        d_ = _date(f"{int(d):02d}/{int(mo):02d}/{y}")
        if d_:
            return d_
    return ""


def _title_info(texts):
    """ประเภทงาน / รอบ / วันที่ จากหัวกระดาษ + ชื่อไฟล์ (ไฟล์ที่ไม่มีคอลัมน์เหล่านี้ เช่น "ตารางจัดส่ง งานรวมปั๊ม ... รอบ1")"""
    s = " ".join(str_(x) for x in texts if x is not None)
    t = "B100" if re.search(r"B100", s, re.I) else "โอนคลัง" if "โอนคลัง" in s else "สถานี" if re.search("ปั๊ม|สถานี", s) else ""
    m = re.search(r"รอบ(?:ที่)?\s*(\d+)", s)
    return t, (str(int(m[1])) if m else ""), _find_date(s)


def _round(v):
    """ค่าในคอลัมน์ รอบงาน -> "1" ("1", 1.0, "รอบ 1", "รอบที่ 01" = "1" / ข้อความอื่นคงเดิม / ว่าง = "")"""
    s = _cell(v)
    m = re.fullmatch(r"(?:รอบ(?:ที่)?)?\s*0*(\d+)", s)
    return (m[1] or "0") if m else s


def _match_headers(h, c, only_empty=None):
    for k, names in JOB_HEADERS.items():
        if k in c:
            continue
        for j, x in enumerate(h):
            if x and x in names and j not in c.values() and not (only_empty and j < len(only_empty) and only_empty[j]):
                c[k] = j
                break
    return c


def parse_file(raw, name=""):
    """อ่านแถวงานจากไฟล์ Excel -> [{type, ref, round, trip, date, vno, head, tail, dest, seq, drivers:[(code, name)]}]
    รองรับ 2 แบบ: ไฟล์งานขนส่ง (1 แถว = 1 จุดส่ง มี Reference No.) / ตารางจัดส่ง งานรวมปั๊ม
    (1 แถว = 1 เที่ยว ปลายทางคั่นด้วย + / หัวตาราง 2 แถว / ประเภทงาน-รอบ-วันที่ อยู่ในหัวกระดาษ)"""
    from openpyxl import load_workbook
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception:  # noqa: BLE001
        raise AppError("ไม่ใช่ไฟล์ Excel (.xlsx) หรือไฟล์เสีย")
    try:
        for ws in wb.worksheets:
            rows = ws.iter_rows(values_only=True)
            col, top, h = None, [], []
            for i, r in enumerate(rows):
                if i >= 15:
                    break
                h = [_hnorm(x) for x in r]
                c = _match_headers(h, {})
                if ("VNO" in c or "HEAD" in c) and ("DEST" in c or "N1" in c or "C1" in c):
                    col = c
                    break
                top.extend(x for x in r if x not in (None, ""))
            if col is None:
                continue
            ttype = _title_info(top + [name])[0]
            # รอบงาน: ชื่อไฟล์ก่อน (Got 2026-12-14 "ชื่อไฟล์จะเขียนรอบงาน") > คอลัมน์ รอบงาน > หัวกระดาษ
            nround, tround = _title_info([name])[1], _title_info(top)[1]
            # วันที่งาน: ชื่อไฟล์ก่อน (เช่น 2026-12-10_งานขนส่ง..., ตารางจัดส่ง ... 10.12.2569) > หัวกระดาษ
            # > ช่อง "ลงวันที่" (เฉพาะไฟล์ที่ไม่มีวันที่) > วันที่โหลดในแต่ละแถว
            # (Got 2026-12-11 / 2026-12-14: ยึดตาม ว/ด/ป ของไฟล์ ไม่ใช่วันที่โหลด ซึ่งบางแถวเป็นคืนก่อน / วันถัดไป)
            fdate, dsrc = _find_date(name), "ชื่อไฟล์"
            if not fdate:
                fdate, dsrc = _title_info(top)[2], "หัวกระดาษ"
            nxt = next(rows, None)
            if nxt is not None:   # หัวตาราง 2 แถว (เช่น ทะเบียน -> หัว / หาง): เติมเฉพาะคอลัมน์ที่แถวบนว่าง
                n0 = len(col)
                _match_headers([_hnorm(x) for x in nxt], col, only_empty=h)
                if len(col) > n0:
                    nxt = None   # แถวนี้เป็นหัวตารางย่อย ไม่ใช่ข้อมูล
            hdr = {x for names in JOB_HEADERS.values() for x in names}
            out = []
            for rn, r in enumerate(([nxt] if nxt is not None else []) + [x for x in rows]):
                r = list(r)
                g = lambda k: r[col[k]] if k in col and col[k] < len(r) else None  # noqa: E731
                vno, hp = _cell(g("VNO")), _cell(g("HEAD"))
                if _hnorm(vno) in hdr or _hnorm(hp) in hdr:
                    continue   # หัวตารางซ้ำ (เช่น พิมพ์หลายหน้า)
                drivers = []
                for ck, nk in (("C1", "N1"), ("C2", "N2")):
                    code, nm = code_norm(_cell(g(ck))), _cell(g(nk))
                    if re.fullmatch(r"[\d.\s]*", nm):
                        nm = ""   # ตัวเลขล้วน ไม่ใช่ชื่อ
                    if not re.fullmatch(r"[0-9A-Za-z][0-9A-Za-z-]*", code or "0"):
                        code = ""   # #N/A, - ฯลฯ (ไม่ใช่รหัส)
                    if code or nm:
                        drivers.append((code, nm))
                if not vno and not hp and not drivers:
                    continue
                seq, dest_raw, ref = _cell(g("SEQ")), _cell(g("DEST")), _cell(g("REF"))
                dest_raw = re.sub(r"\s+", " ", dest_raw).strip()
                dests = [x.strip() for x in dest_raw.split("+")] if "+" in dest_raw else [dest_raw]
                dests = [x for x in dests if x] or [""]
                # เที่ยว: Reference No. / ไม่มี = 1 แถว 1 เที่ยว (รถ + เวลาโหลด + ปลายทาง ซ้ำกัน = เที่ยวเดียวกัน)
                trip = ref or f"{vno or plate_norm(hp)}|{_cell(g('LOAD'))}|{dest_raw}"
                base = {"type": _cell(g("TYPE")) or ttype, "ref": ref, "round": nround or _round(g("ROUND")) or tround,
                        "trip": trip, "date": fdate or _date(g("LOAD")), "fdate": fdate, "load": _date(g("LOAD")),
                        "dsrc": dsrc if fdate else "วันที่โหลด", "vno": vno, "head": hp,
                        "tail": _cell(g("TAIL")), "drivers": drivers}
                for n, d in enumerate(dests):
                    # ไม่มีคอลัมน์ ลำดับปลายทาง = เรียงตามแถวในไฟล์
                    s_ = float(seq) if re.match(r"^\d+(\.\d+)?$", seq) else 1000 + rn
                    out.append({**base, "dest": d, "seq": s_ + n / 100 if len(dests) > 1 else s_})
            return out
        raise AppError('ไม่พบหัวตาราง "เบอร์รถ" / "ทะเบียนหัว" ในไฟล์')
    finally:
        wb.close()


def _is_fleet(group, sup):
    if group is None:
        return bool(str_(sup))
    return bool(re.match(r"^FLEE[RT]SR$", re.sub(r"\s+", "", str_(group)).upper()))


def _merge_note(old, dests):
    """ต่อท้ายหมายเหตุเดิมด้วยคำที่ยังไม่มี (ปลายทางซ้ำในรายการใหม่เอง เช่น คนละรอบ คงไว้)"""
    parts = [x.strip() for x in str_(old).split("/") if x.strip()]
    had = set(parts)
    for d in dests:
        if d and d not in had:
            parts.append(d)
    return SEP.join(parts)


def _has_tail(t):
    return bool(str_(t).strip("- "))


def _tord(t):
    return (TYPE_ORDER.get(t.upper() if t.isascii() else t, 9), t)


def _split(note):
    return [x.strip() for x in str_(note).split("/") if x.strip()]


def _rlabel(rd):
    """รอบงาน -> ป้ายในหมายเหตุ ("1" -> "รอบ1" / ไม่มีรอบ = "")"""
    rd = str_(rd)
    return "" if not rd else rd if rd.startswith("รอบ") else f"รอบ{rd}"


def _dests(items):
    """{(วันที่, ประเภทงาน, รอบ): [(ลำดับ, ปลายทาง)]} -> คำในหมายเหตุ เรียง: ไม่มีรอบก่อน > รอบ > ประเภทงาน > ลำดับ
    มีรอบงาน = ใส่ "รอบN: " หน้าปลายทางแรกของรอบนั้น (Got 2026-12-14) เช่น "รอบ1: ปั๊มA / ปั๊มB / รอบ2: ปั๊มC"
    ไม่มีรอบ = ไม่ใส่ / ปลายทางซ้ำในรอบเดียวกันตัดออก (คนละรอบ = คนละเที่ยว คงไว้)"""
    out, seen, cur = [], set(), ""
    for b in sorted(items, key=lambda b: (bool(_rlabel(b[2])), _num(b[2]), _tord(b[1]))):
        lab = _rlabel(b[2])
        for _, x in sorted(items[b], key=lambda t: t[0]):
            if not x or (lab, x) in seen:
                continue
            seen.add((lab, x))
            out.append(f"{lab}: {x}" if lab and lab != cur else x)
            cur = lab
    return out


def _jobwords(its):
    """คำที่มาจากไฟล์ (ไว้แยกหมายเหตุที่พิมพ์เอง): ปลายทาง + "รอบN: ปลายทาง" (หมายเหตุก่อน/หลังมีป้ายรอบ รู้จักทั้งคู่)"""
    w = set()
    for (_, _, rd), x in its.items():
        lab = _rlabel(rd)
        for _, dd in x:
            for p in _split(dd):
                w.add(p)
                if lab:
                    w.add(f"{lab}: {p}")
    return w


def _part(old_st, old_note, ok, new_st, dl, jobparts):
    """สถานะ/หมายเหตุใหม่ของ 1 ช่อง (หัว / หาง / คน) หรือ None = มีสถานะอื่นอยู่ (ไม่แตะ)
    - หมายเหตุที่พิมพ์เอง (ไม่ใช่ปลายทางจากไฟล์) เก็บไว้
    - ไม่มีงานเหลือ และไม่มีหมายเหตุที่พิมพ์เอง = ล้างช่อง"""
    if old_st and old_st not in ok:
        return None
    man = [x for x in _split(old_note) if x not in jobparts] if old_st else []
    if not dl and not man:
        return ("", "")
    if not jobparts:   # ยังไม่เคยอัพไฟล์ให้ช่องนี้ (กรอกมือ / บันทึกก่อนมีระบบแทน) -> ต่อท้ายของเดิม
        return (old_st or new_st, _merge_note(SEP.join(man), dl))
    return (old_st or new_st, _merge_note(SEP.join(dl), man))   # ปลายทางจากไฟล์ก่อน แล้วต่อด้วยที่พิมพ์เอง


def preview(files, override_date=""):
    res = analyze(files, override_date)
    res.pop("_batches")
    for e in res["vehicles"] + res["people"]:
        e.pop("_new")
        e.pop("_old")
    return res


def analyze(files, override_date=""):
    if not isinstance(files, list) or not files:
        raise AppError("กรุณาเลือกไฟล์ Excel อย่างน้อย 1 ไฟล์")
    if len(files) > MAX_FILES:
        raise AppError(f"เลือกได้ครั้งละไม่เกิน {MAX_FILES} ไฟล์")
    if override_date:
        validate_date(override_date)
    decoded = [_decode(f) for f in files]
    if sum(len(r) for _, r in decoded) > MAX_BYTES:
        raise AppError("ไฟล์ใหญ่เกินไป (รวมกันได้ไม่เกิน 4 MB)")

    # ---------- ข้อมูลหลัก ----------
    vm = read_master("vehicles")
    vc = vm["col"]
    vg = lambda r, k: str_(r["cells"][vc[k]]) if k in vc else ""  # noqa: E731
    vehicles = [{"key": r["key"], "vno": vg(r, "VNO"), "head": vg(r, "HEAD"), "tail": vg(r, "TAIL"),
                 "vtype": vg(r, "VTYPE"), "sup": vg(r, "SUPERVISOR"),
                 "fleet": _is_fleet(r["cells"][vc["GROUP"]] if "GROUP" in vc else None, vg(r, "SUPERVISOR"))}
                for r in vm["rows"] if r["key"]]
    v_by_no = {v["vno"]: v for v in vehicles if v["vno"]}
    v_by_head = {}
    for v in vehicles:
        if plate_norm(v["head"]):
            v_by_head.setdefault(plate_norm(v["head"]), v)

    pm = read_master("people")
    pc = pm["col"]
    pg = lambda r, k: str_(r["cells"][pc[k]]) if k in pc else ""  # noqa: E731
    a_vno = {}
    if "VNO" not in pc:
        am = read_master("assign")
        ac = am["col"]
        for r in am["rows"]:
            n = str_(r["cells"][ac["NAME"]]) if "NAME" in ac else ""
            if n:
                a_vno[n] = str_(r["cells"][ac["VNO"]])
    people = [{"key": r["key"], "name": pg(r, "NAME"), "code": pg(r, "CODE"), "sap": pg(r, "SAP"),
               "vno": pg(r, "VNO") or a_vno.get(pg(r, "NAME"), "")} for r in pm["rows"] if r["key"]]
    p_by_code = {code_norm(p["code"]): p for p in people if code_norm(p["code"])}
    p_by_sap = {code_norm(p["sap"]): p for p in people if code_norm(p["sap"])}   # ตารางจัดส่ง งานรวมปั๊ม ใช้รหัส SAP
    p_by_name = {}
    for p in people:
        if name_norm(p["name"]):
            p_by_name.setdefault(name_norm(p["name"]), p)

    # ---------- อ่านไฟล์ ----------
    file_info, veh, ppl, miss_v, miss_p, nonfleet, summ, batches = [], {}, {}, {}, {}, {}, {}, set()
    for name, raw in decoded:
        info = {"name": name, "rows": 0, "types": [], "rounds": [], "dates": [], "dsrc": "", "loadDiff": [], "vehicles": 0,
                "drivers": 0, "ignored": "", "error": ""}
        file_info.append(info)
        try:
            rows = parse_file(raw, name)
        except AppError as e:
            info["error"] = str(e)
            continue
        # วันที่ในไฟล์ (ชื่อไฟล์ / หัวกระดาษ) ชนะช่อง "ลงวันที่" เสมอ (Got 2026-12-14 "ยึดตามวันที่ในไฟล์")
        # ช่องลงวันที่ใช้กับไฟล์ที่ไม่มีวันที่เท่านั้น (แทนวันที่โหลดในแต่ละแถว)
        rdate = lambda r: r["fdate"] or override_date or r["load"]  # noqa: E731
        info["rows"] = len(rows)
        info["types"] = sorted({r["type"] for r in rows if r["type"]})
        info["rounds"] = sorted({r["round"] for r in rows if r["round"]}, key=_num)
        info["dates"] = sorted({rdate(r) for r in rows if rdate(r)})
        fd = rows[0]["fdate"] if rows else ""
        info["dsrc"] = rows[0]["dsrc"] if fd else "ช่องลงวันที่" if override_date else "วันที่โหลด" if rows else ""
        if override_date and fd and fd != override_date:
            info["ignored"] = override_date   # แจ้งว่าไม่ได้ใช้ช่องลงวันที่กับไฟล์นี้
        diff = {}
        for r in rows:   # วันที่โหลดในไฟล์ ที่ไม่ตรงกับวันที่ที่ใช้ลง (แจ้งให้รู้ ไม่ได้ใช้)
            if r["load"] and r["load"] != rdate(r):
                diff[r["load"]] = diff.get(r["load"], 0) + 1
        info["loadDiff"] = [[k, diff[k]] for k in sorted(diff)]
        vs, ds = set(), set()
        for r in rows:
            d = rdate(r)
            if not d:
                miss_v.setdefault(("", r["vno"] or r["head"]), {"date": "", "vno": r["vno"], "head": r["head"],
                                                               "dest": r["dest"], "file": name,
                                                               "why": "ไม่มีวันที่ในชื่อไฟล์ / ในไฟล์ (ใส่ช่อง \"ลงวันที่\")"})
                continue
            dest = r["dest"]
            batch = (d, r["type"] or NO_TYPE, r["round"])   # อัพซ้ำ batch เดิม = แทนของเดิม
            batches.add(batch)
            # ---- รถ ----
            v = v_by_no.get(r["vno"]) if r["vno"] else None
            how = "เบอร์รถ"
            if not v and r["head"]:
                v, how = v_by_head.get(plate_norm(r["head"])), "ทะเบียนหัว"
            if r["vno"] or r["head"]:
                vs.add(r["vno"] or r["head"])
                if not v:
                    m = miss_v.setdefault((d, r["vno"] or r["head"]), {"date": d, "vno": r["vno"], "head": r["head"],
                                                                       "dest": "", "file": name, "why": "ไม่มีในข้อมูลรถ"})
                    m["dest"] = _merge_note(m["dest"], [dest])
                elif not v["fleet"]:
                    m = nonfleet.setdefault((d, v["key"]), {"date": d, "vno": v["vno"], "head": v["head"], "dest": "",
                                                           "file": name, "why": "ไม่ใช่รถกลุ่ม Fleet SR"})
                    m["dest"] = _merge_note(m["dest"], [dest])
                else:
                    e = veh.setdefault((d, v["key"]), {"date": d, "key": v["key"], "vno": v["vno"], "head": v["head"],
                                                      "tail": v["tail"], "vtype": v["vtype"], "sup": v["sup"],
                                                      "items": {}, "files": [], "by": how, "warn": ""})
                    e["items"].setdefault(batch, []).append((r["seq"], dest))
                    if name not in e["files"]:
                        e["files"].append(name)
                    if how == "เบอร์รถ" and r["head"] and plate_norm(r["head"]) != plate_norm(v["head"]):
                        e["warn"] = f"ทะเบียนหัวในไฟล์ {r['head']} ไม่ตรงข้อมูลรถ ({v['head']})"
            # ---- สรุปงาน: คัน / เที่ยว (1 Reference No. = 1 เที่ยว) / จุดส่ง ----
            sm = summ.setdefault((d, r["type"] or NO_TYPE), {"v": set(), "t": set(), "s": set()})
            vid = v["key"] if v else (r["vno"] or plate_norm(r["head"]) or r["head"])
            trip = r["trip"] if vid or r["ref"] else ""
            if vid:
                sm["v"].add(vid)
            if trip:
                sm["t"].add(trip)
                sm["s"].add((trip, r["seq"], dest))
            # ---- คน ----
            for code, pname in r["drivers"]:
                ds.add(code or pname)
                p = p_by_code.get(code) if code else None
                how = "รหัส"
                if not p and code and p_by_sap.get(code):
                    p, how = p_by_sap[code], "รหัส SAP"
                if not p and pname:
                    p, how = p_by_name.get(name_norm(pname)), "ชื่อ"
                if not p:
                    m = miss_p.setdefault((d, code or pname), {"date": d, "code": code, "name": pname,
                                                              "vno": r["vno"], "dest": "", "file": name,
                                                              "why": "ไม่มีในข้อมูลคน"})
                    m["dest"] = _merge_note(m["dest"], [dest])
                    continue
                e = ppl.setdefault((d, p["key"]), {"date": d, "key": p["key"], "name": p["name"], "code": p["code"],
                                                  "vno": p["vno"], "jobVno": r["vno"], "items": {}, "files": [],
                                                  "by": how, "warn": ""})
                e["items"].setdefault(batch, []).append((r["seq"], dest))
                if name not in e["files"]:
                    e["files"].append(name)
                if how == "รหัส" and pname and name_norm(pname) != name_norm(p["name"]):
                    e["warn"] = f"ชื่อในไฟล์ {pname} ไม่ตรงข้อมูลคน"
        info["vehicles"], info["drivers"] = len(vs), len(ds)

    # ---------- เทียบกับที่บันทึกไว้แล้ว + งานจากไฟล์ที่เคยอัพ ----------
    dates = sorted({b[0] for b in batches})
    old_v, old_p, old_items = {}, {}, {}
    if dates:
        for r in db.query("select * from vehicle_log where date = any(%s)", (dates,)):
            old_v[(r["date"], r["key"])] = r
        for r in db.query("select * from attendance where date = any(%s)", (dates,)):
            old_p[(r["date"], r["key"])] = r
        for r in db.query("select * from job_items where date = any(%s)", (dates,)):
            old_items.setdefault((r["date"], r["kind"], r["key"]), {})[(r["date"], r["jtype"], r["jround"])] = \
                [(float(x[0]), str_(x[1])) for x in r["dests"]]
    # รถ / คน ที่อยู่ในไฟล์เก่า (batch เดียวกัน) แต่ไม่มีในไฟล์ใหม่ -> อาจต้องล้าง
    vmap, pmap = {v["key"]: v for v in vehicles}, {p["key"]: p for p in people}
    for (d, kind, key), its in old_items.items():
        if not any(b in batches for b in its):
            continue
        if kind == "v" and (d, key) not in veh and key in vmap:
            v = vmap[key]
            veh[(d, key)] = {"date": d, "key": key, "vno": v["vno"], "head": v["head"], "tail": v["tail"],
                             "vtype": v["vtype"], "sup": v["sup"], "items": {}, "files": [], "by": "", "warn": ""}
        elif kind == "p" and (d, key) not in ppl and key in pmap:
            p = pmap[key]
            ppl[(d, key)] = {"date": d, "key": key, "name": p["name"], "code": p["code"], "vno": p["vno"],
                             "jobVno": "", "items": {}, "files": [], "by": "", "warn": ""}

    def job_ctx(kind, e):
        """ปลายทางรวม (ไฟล์ใหม่ + ไฟล์อื่นที่ไม่ได้แทน) และคำที่มาจากไฟล์ (ไว้แยกหมายเหตุที่พิมพ์เอง)"""
        its = old_items.get((e["date"], kind, e["key"]), {})
        e["_new"] = e.pop("items")
        e["_old"] = {b: x for b, x in its.items() if b in batches}
        dl = _dests({**{b: x for b, x in its.items() if b not in batches}, **e["_new"]})
        e["dest"] = SEP.join(_dests(e["_new"]))
        return dl, _jobwords(its)

    v_out = []
    for k, e in sorted(veh.items(), key=lambda kv: (kv[0][0], _num(kv[1]["vno"]))):
        dl, jp = job_ctx("v", e)
        tail = _has_tail(e["tail"])
        o = old_v.get(k)
        if not o and not dl:
            continue
        os_, ot = (config.vst(o["status"]), config.vst(o["tstatus"])) if o else ("", "")
        on, otn = (str_(o["note"]), str_(o["tnote"])) if o else ("", "")
        h = _part(os_, on, (V_OK,), V_OK, dl, jp)
        t = _part(ot, otn, (V_OK,), V_OK, dl, jp) if tail else None
        new = {"date": e["date"], "key": e["key"], "head": e["head"], "tail": e["tail"],
               "status": h[0] if h else os_, "note": h[1] if h else on,
               "tstatus": t[0] if t else ot, "tnote": t[1] if t else otn}   # รถไม่มีหาง แต่เคยบันทึกหางไว้ -> คงไว้
        if (h is None or (tail and t is None)) and dl:
            act = "other"   # ติ๊กทับสถานะอื่น -> ปฏิบัติงาน + ปลายทาง
            new = {**new, "status": V_OK, "note": SEP.join(dl),
                   **({"tstatus": V_OK, "tnote": SEP.join(dl)} if tail else {})}
        elif (new["status"], new["note"], new["tstatus"], new["tnote"]) == (os_, on, ot, otn):
            if not e["_new"]:
                e["_drop_same"] = True   # ไม่มีในไฟล์ใหม่ และไม่มีอะไรต้องเปลี่ยน (เช่น เปลี่ยนเป็น CM ไปแล้ว)
            act = "same"
        else:
            act = "new" if not o else "add" if dl else "drop"
        # ไม่ตรงกับที่กรอกไว้ (Got 2026-12-08: ให้แจ้งเตือนพร้อมรายละเอียด)
        # other = ในไฟล์มีงาน แต่กรอกไว้เป็นสถานะอื่น / manual = ไม่มีในไฟล์ใหม่ แต่ยังเป็นปฏิบัติงานเพราะมีหมายเหตุที่พิมพ์เอง
        conflict = "other" if act == "other" else \
            "manual" if act == "drop" and V_OK in (new["status"], new["tstatus"]) else ""
        e.update(action=act, entry=new, track=act == "same" and bool(e["_new"]) and not e["_old"], conflict=conflict,
                 old={"status": os_, "note": on, "tstatus": ot, "tnote": otn, "by": str_(o["by"]), "at": str_(o["at"])}
                 if o else None)
        v_out.append(e)

    p_out = []
    for k, e in sorted(ppl.items(), key=lambda kv: (kv[0][0], _num(kv[1]["vno"] or kv[1]["jobVno"]), kv[1]["name"])):
        dl, jp = job_ctx("p", e)
        o = old_p.get(k)
        if not o and not dl:
            continue
        st = "WH" if holiday_name(e["date"]) else "W"   # วันอาทิตย์ / วันหยุดประจำปี = WH
        os_, on = (str_(o["status"]), str_(o["note"])) if o else ("", "")
        h = _part(os_, on, P_OK, st, dl, jp)
        new = {"date": e["date"], "key": e["key"], "name": e["name"], "vno": e["vno"] or e["jobVno"],
               "status": h[0] if h else os_, "note": h[1] if h else on}
        if h is None:
            if not dl:
                e["_drop_same"] = True
                act = "same"
            else:
                act = "other"   # ติ๊กทับสถานะอื่น (เช่น SL) เป็น W
                new = {**new, "status": st, "note": SEP.join(dl)}
        elif (new["status"], new["note"]) == (os_, on):
            if not e["_new"]:
                e["_drop_same"] = True
            act = "same"
        else:
            act = "new" if not o else "add" if dl else "drop"
        conflict = "other" if act == "other" else "manual" if act == "drop" and new["status"] in P_OK else ""
        e.update(action=act, entry=new, track=act == "same" and bool(e["_new"]) and not e["_old"], conflict=conflict,
                 old={"status": os_, "note": on, "by": str_(o["by"]), "at": str_(o["at"])} if o else None)
        p_out.append(e)
    # ไม่มีในไฟล์ใหม่ และไม่ต้องเปลี่ยนอะไร -> ไม่ต้องแสดง (แต่ save() ยังลบงานเก่าใน job_items ให้)
    hidden_v = [e for e in v_out if e.pop("_drop_same", False)]
    hidden_p = [e for e in p_out if e.pop("_drop_same", False)]
    v_out = [e for e in v_out if e not in hidden_v]
    p_out = [e for e in p_out if e not in hidden_p]

    # รถ Fleet SR / คน ที่ไม่มีในไฟล์ และยังไม่ได้บันทึก (ต้องกรอกเอง) ต่อวัน
    fleet_keys = [v["key"] for v in vehicles if v["fleet"]]
    left = []
    after_v = {(e["date"], e["key"]): bool(e["entry"]["status"] or e["entry"]["tstatus"]) for e in v_out}
    after_p = {(e["date"], e["key"]): bool(e["entry"]["status"]) for e in p_out}
    for d in dates:
        left.append({"date": d,
                     "vehicles": sum(1 for k in fleet_keys if not after_v.get((d, k), (d, k) in old_v)),
                     "people": sum(1 for p in people if not after_p.get((d, p["key"]), (d, p["key"]) in old_p))})

    # สรุปจำนวนรถ / เที่ยว / จุดส่ง ต่อวัน ต่อประเภทงาน (นับทุกคันในไฟล์ รวมรถที่ไม่บันทึก)
    order = {"โอนคลัง": 0, "สถานี": 1, "B100": 2}
    summary = []
    for d in sorted({k[0] for k in summ}):
        ts = sorted((k[1] for k in summ if k[0] == d), key=lambda t: (order.get(t.upper() if t.isascii() else t, 9), t))
        rows = [{"type": t, "vehicles": len(summ[(d, t)]["v"]), "trips": len(summ[(d, t)]["t"]),
                 "stops": len(summ[(d, t)]["s"])} for t in ts]
        summary.append({"date": d, "rows": rows,
                        "total": {"vehicles": len(set().union(*(summ[(d, t)]["v"] for t in ts))),
                                  "trips": sum(x["trips"] for x in rows), "stops": sum(x["stops"] for x in rows)}})

    by_date = lambda m: sorted(m.values(), key=lambda x: (x["date"], _num(x.get("vno", "")), x.get("name", "")))  # noqa: E731
    return {"files": file_info, "dates": dates, "vehicles": v_out, "people": p_out,
            "missVehicles": by_date(miss_v), "missPeople": by_date(miss_p), "nonFleet": by_date(nonfleet),
            "left": left, "fleetTotal": len(fleet_keys), "peopleTotal": len(people), "summary": summary,
            "_batches": sorted(batches)}


def save(user, files, override_date, vkeys, pkeys):
    """บันทึกรายการที่ติ๊ก (คำนวณใหม่จากไฟล์ที่เซิร์ฟเวอร์ ไม่เชื่อค่าจากหน้าเว็บ) + จำงานของ batch นี้ใน job_items
    job_items ของ batch ในไฟล์ (วันที่ + ประเภทงาน + รอบ) ถูกแทนทั้งชุด:
    - ที่บันทึก / ตรงอยู่แล้ว = งานจากไฟล์ใหม่
    - ที่ไม่ติ๊ก (อัปเดต / ลบ) = คงงานเก่าไว้ (หมายเหตุยังเป็นของเดิม) / ที่เหลือ = ไม่มี"""
    if not isinstance(vkeys, list) or not isinstance(pkeys, list):
        raise AppError("รูปแบบข้อมูลไม่ถูกต้อง")
    res = analyze(files, override_date)
    vk, pk = {str_(x) for x in vkeys}, {str_(x) for x in pkeys}
    jk = lambda e: f'{e["date"]}|{e["key"]}'  # noqa: E731
    ve = [e for e in res["vehicles"] if e["action"] != "same" and jk(e) in vk]
    pe = [e for e in res["people"] if e["action"] != "same" and jk(e) in pk]
    at, by = now_(), f"{user} ({FILE_BY})"
    rows = []
    for kind, lst, picked in (("v", res["vehicles"], ve), ("p", res["people"], pe)):
        ids = {id(x) for x in picked}
        for e in lst:
            its = e["_new"] if e["action"] == "same" or id(e) in ids else e["_old"] if e["action"] in ("add", "drop") else {}
            for (d, t, rd), x in its.items():
                rows.append((d, t, rd, kind, e["key"], Jsonb([[a, b] for a, b in x]), by, at))
    out = {"veh": None, "att": None, "by": by,
           "vEntries": [e["entry"] for e in ve], "pEntries": [e["entry"] for e in pe]}
    with db.transaction():
        for d, t, rd in res["_batches"]:
            db.execute("delete from job_items where date=%s and jtype=%s and jround=%s", (d, t, rd))
        if rows:
            with db.conn().cursor() as cur:
                cur.executemany("""insert into job_items (date, jtype, jround, kind, key, dests, by, at)
                                   values (%s,%s,%s,%s,%s,%s,%s,%s)
                                   on conflict (date, jtype, jround, kind, key) do update set dests=excluded.dests""", rows)
        if ve:
            out["veh"] = service.save_vehicle_log_multi(by, [dict(e["entry"]) for e in ve])
        if pe:
            out["att"] = service.save_attendance_multi(by, [dict(e["entry"]) for e in pe])
    return out


MOVE_BY = "ย้ายวันที่งานจากไฟล์"
AT_PREFIX = re.compile(r"^\d{4}-\d{2}-\d{2}( \d{2}(:\d{2}(:\d{2})?)?)?$")


def move_upload_date(user, src, dst, at_prefixes, kinds=("v",), dry=True):
    """ย้ายงานจากไฟล์ที่ลงผิดวัน (Got 2026-12-14: ไฟล์ที่อัพคืน 9 ธ.ค. 21:37 / 21:55 เป็นงานวันที่ 10 แต่ลงไว้วันที่ 11
    เพราะตอนนั้นระบบลงตามวันที่โหลด) - เลือกเฉพาะช่องที่ยังเป็นค่าจากไฟล์นั้น (คนบันทึก "... (อัพไฟล์)" + เวลาบันทึกตรง)
    ช่องที่มีคนแก้ภายหลังไม่แตะ
    - วันต้นทาง: คืนค่าก่อนอัพไฟล์ (จากประวัติการแก้ไข / ไม่มีค่าก่อนหน้า = ว่าง)
    - วันปลายทาง: ว่าง หรือ ปฏิบัติงาน / W = ปฏิบัติงาน / W + ต่อท้ายปลายทางที่ย้ายมา
      เป็นสถานะอื่น (CM, SL ...) = ข้ามรายการนั้นทั้งรายการ (ไม่ย้าย) แล้วแจ้งให้รู้
    - job_items ของไฟล์นั้นย้ายไปวันปลายทาง (รวมกับที่มีอยู่) / dry=True = ดูผลก่อน ไม่บันทึก"""
    validate_date(src)
    validate_date(dst)
    if src == dst:
        raise AppError("วันต้นทางกับวันปลายทางต้องไม่ใช่วันเดียวกัน")
    pre = [str_(x) for x in (at_prefixes or [])]
    if not pre or len(pre) > 10 or not all(AT_PREFIX.match(x) for x in pre):
        raise AppError("เวลาที่อัพไฟล์ไม่ถูกต้อง (เช่น 2026-12-09 21:37)")
    kinds = [k for k in (kinds or []) if k in ("v", "p")]
    if not kinds:
        raise AppError("เลือก รถ (v) และ/หรือ คน (p)")
    picked = lambda r: str_(r["by"]).endswith(f"({FILE_BY})") and any(str_(r["at"]).startswith(x) for x in pre)  # noqa: E731

    def prev(kind, key, part, at):
        """ค่าก่อนอัพไฟล์ของช่องนี้: บรรทัดประวัติก่อนบรรทัดที่อัพไฟล์เขียน (ไม่มีประวัติ = ไฟล์เป็นคนกรอกครั้งแรก = ว่าง)"""
        hs = db.query("select status, note, at from edit_history where kind=%s and date=%s and key=%s and part=%s order by id",
                      (kind, src, key, part))
        i = next((j for j in range(len(hs) - 1, -1, -1) if hs[j]["at"] == at), None)
        if not i:
            return ("", "")
        st = str_(hs[i - 1]["status"])
        return (config.vst(st) if kind == "veh" else st, str_(hs[i - 1]["note"]))

    out = {"vehicles": [], "people": [], "skipped": [], "jobItems": 0, "saved": False}
    ents = {"v": [], "p": []}
    sun = bool(holiday_name(dst))       # วันอาทิตย์ / วันหยุดประจำปี
    for kind in kinds:
        tbl, hk = ("vehicle_log", "veh") if kind == "v" else ("attendance", "att")
        parts = (("h", "status", "note"), ("t", "tstatus", "tnote")) if kind == "v" else (("", "status", "note"),)
        ok_st = (V_OK,) if kind == "v" else P_OK
        new_st = V_OK if kind == "v" else ("WH" if sun else "W")
        drows = {r["key"]: r for r in db.query(f"select * from {tbl} where date=%s", (dst,))}
        for r in db.query(f"select * from {tbl} where date=%s order by key", (src,)):
            if not picked(r):
                continue
            key, d = r["key"], drows.get(r["key"])
            norm = (lambda x: config.vst(x) or "") if kind == "v" else str_
            before_s = {f: norm(r[f]) if f.endswith("status") else str_(r[f]) for _, sf, nf in parts for f in (sf, nf)}
            before_d = {f: (norm(d[f]) if f.endswith("status") else str_(d[f])) if d else "" for _, sf, nf in parts for f in (sf, nf)}
            ns, nd, why, moved = dict(before_s), dict(before_d), "", []
            for p, sf, nf in parts:
                if not before_s[sf] and not before_s[nf]:
                    continue
                pst, pn = prev(hk, key, p, r["at"])
                mv = [x for x in _split(before_s[nf]) if x not in _split(pn)]
                ns[sf], ns[nf] = pst, pn
                if not mv:
                    continue
                if nd[sf] and nd[sf] not in ok_st:
                    why = f"วันที่ {dst} {({'h': 'หัว', 't': 'หาง'}.get(p, ''))}เป็น {nd[sf]} อยู่แล้ว"
                    break
                nd[sf], nd[nf] = nd[sf] or new_st, _merge_note(nd[nf], mv)
                moved += mv
            name = str_(r.get("name")) if kind == "p" else ""
            info = {"key": key, "name": name, "srcBefore": before_s, "srcAfter": ns, "dstBefore": before_d, "dstAfter": nd,
                    "moved": moved, "by": str_(r["by"]), "at": str_(r["at"])}
            if why:
                out["skipped"].append({**info, "kind": kind, "why": why})
                continue
            out["vehicles" if kind == "v" else "people"].append(info)
            if kind == "v":
                base = {"key": key, "head": str_(r["head"]), "tail": str_(r["tail"])}
                ents["v"] += [{**base, "date": src, **ns}, {**base, "date": dst, **nd}]
            else:
                base = {"key": key, "name": name, "vno": str_(r["vno"])}
                ents["p"] += [{**base, "date": src, **ns}, {**base, "date": dst, **nd}]
    keys = {("v", e["key"]) for e in out["vehicles"]} | {("p", e["key"]) for e in out["people"]}
    items = [r for r in db.query("select * from job_items where date=%s", (src,))
             if (r["kind"], r["key"]) in keys and any(str_(r["at"]).startswith(x) for x in pre)]
    out["jobItems"] = len(items)
    if dry or not keys:
        return out
    by = f"{user} ({MOVE_BY})"
    with db.transaction():
        if ents["v"]:
            service.save_vehicle_log_multi(by, ents["v"])
        if ents["p"]:
            service.save_attendance_multi(by, ents["p"])
        for r in items:
            ex = db.one("select dests from job_items where date=%s and jtype=%s and jround=%s and kind=%s and key=%s",
                        (dst, r["jtype"], r["jround"], r["kind"], r["key"]))
            ds = [list(x) for x in (ex["dests"] if ex else [])]
            have = {str_(x[1]) for x in ds}
            ds += [list(x) for x in r["dests"] if str_(x[1]) not in have]
            db.execute("""insert into job_items (date, jtype, jround, kind, key, dests, by, at) values (%s,%s,%s,%s,%s,%s,%s,%s)
                          on conflict (date, jtype, jround, kind, key) do update set dests=excluded.dests""",
                       (dst, r["jtype"], r["jround"], r["kind"], r["key"], Jsonb(ds), r["by"], r["at"]))
            db.execute("delete from job_items where date=%s and jtype=%s and jround=%s and kind=%s and key=%s",
                       (src, r["jtype"], r["jround"], r["kind"], r["key"]))
    out["saved"] = True
    return out


def _num(s):
    s = str_(s)
    return (0, int(s), "") if s.isdigit() else (1, 0, s)
