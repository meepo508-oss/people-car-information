"""อัพงานการทำงาน รถ/คน (Got 2026-12-08)

อ่านไฟล์ Excel งานขนส่ง (B100 / สถานี / โอนคลัง ... หัวตารางแบบเดียวกัน) แล้วเตรียมรายการให้ดูก่อนบันทึก:
- รถที่อยู่ในไฟล์ (จับคู่ด้วยเบอร์รถ ถ้าไม่เจอใช้ทะเบียนหัว) = ปฏิบัติงาน + หมายเหตุ = ปลายทาง
- คนที่อยู่ในไฟล์ (จับคู่ด้วยรหัส ถ้าไม่เจอใช้ชื่อ) = W (วันอาทิตย์ = WH) + หมายเหตุ = ปลายทาง
- ที่ไม่มีในไฟล์ ไม่แตะ (ปล่อยว่างให้กรอกเอง)
- ที่บันทึกไว้แล้วเป็นสถานะเดียวกัน = เพิ่มปลายทางต่อท้ายหมายเหตุ / เป็นสถานะอื่น (เช่น CM, SL) = ไม่ทับ เว้นแต่ผู้ใช้ติ๊กเอง
หน้าเว็บบันทึกผ่าน saveVehicleLogMulti / saveAttendanceMulti เดิม (มีประวัติแก้ไข + ส่งไปชีตเหมือนกรอกมือ)
"""
import base64
import binascii
import io
import re
from datetime import date, datetime

from . import config, db
from .service import AppError, read_master, str_, validate_date

V_OK = "ปฏิบัติงาน"
P_OK = ("W", "WH")
MAX_FILES = 10
MAX_BYTES = 4 * 1024 * 1024          # รวมทุกไฟล์ (Vercel รับคำขอได้ไม่เกิน ~4.5 MB)
SEP = " / "

# หัวตารางในไฟล์งาน (เทียบแบบตัดช่องว่าง/จุด/วงเล็บ) - ต้องมี เบอร์รถ หรือ ทะเบียนหัว
JOB_HEADERS = {
    "TYPE": ("ประเภทงาน",),
    "REF": ("REFERENCENO", "REFNO", "REFERENCE", "เลขที่อ้างอิง"),
    "ROUND": ("รอบงาน",),
    "LOAD": ("วันที่เวลาโหลดPLANNED", "วันที่เวลาโหลด", "วันที่โหลด", "วันที่"),
    "SEQ": ("ลำดับปลายทาง",),
    "DEST": ("ปลายทาง", "ชื่อปลายทาง"),
    "VNO": ("เบอร์รถ",),
    "HEAD": ("ทะเบียนหัว", "ทะเบียนรถ", "ทะเบียน"),
    "TAIL": ("ทะเบียนหาง",),
    "N1": ("ชื่อพขร1", "ชื่อพขร", "พขร1"),
    "N2": ("ชื่อพขร2", "พขร2"),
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
    s = str_(v)
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        y, mo, d = int(m[1]), int(m[2]), int(m[3])
    else:
        m = re.match(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", s)
        if not m:
            return ""
        d, mo, y = int(m[1]), int(m[2]), int(m[3])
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


def parse_file(raw):
    """อ่านแถวงานจากไฟล์ Excel -> [{type, date, vno, head, tail, dest, seq, drivers:[(code, name)]}]"""
    from openpyxl import load_workbook
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception:  # noqa: BLE001
        raise AppError("ไม่ใช่ไฟล์ Excel (.xlsx) หรือไฟล์เสีย")
    try:
        for ws in wb.worksheets:
            rows = ws.iter_rows(values_only=True)
            col = None
            for i, r in enumerate(rows):
                if i >= 15:
                    break
                h = [_hnorm(x) for x in r]
                c = {}
                for k, names in JOB_HEADERS.items():
                    for j, x in enumerate(h):
                        if x and x in names and j not in c.values():
                            c[k] = j
                            break
                if ("VNO" in c or "HEAD" in c) and ("DEST" in c or "N1" in c or "C1" in c):
                    col = c
                    break
            if col is None:
                continue
            out = []
            for r in rows:
                r = list(r)
                g = lambda k: r[col[k]] if k in col and col[k] < len(r) else None  # noqa: E731
                vno, hp = _cell(g("VNO")), _cell(g("HEAD"))
                drivers = [(code_norm(_cell(g(c))), _cell(g(n))) for c, n in (("C1", "N1"), ("C2", "N2"))]
                drivers = [d for d in drivers if d[0] or d[1]]
                if not vno and not hp and not drivers:
                    continue
                seq = _cell(g("SEQ"))
                out.append({"type": _cell(g("TYPE")), "ref": _cell(g("REF")), "round": _cell(g("ROUND")),
                            "date": _date(g("LOAD")), "vno": vno, "head": hp,
                            "tail": _cell(g("TAIL")), "dest": _cell(g("DEST")),
                            "seq": float(seq) if re.match(r"^\d+(\.\d+)?$", seq) else 99, "drivers": drivers})
            return out
        raise AppError('ไม่พบหัวตาราง "เบอร์รถ" / "ทะเบียนหัว" ในไฟล์')
    finally:
        wb.close()


def _is_fleet(group, sup):
    if group is None:
        return bool(str_(sup))
    return bool(re.match(r"^FLEE[RT]SR$", re.sub(r"\s+", "", str_(group)).upper()))


def _merge_note(old, dests):
    parts = [x.strip() for x in str_(old).split("/") if x.strip()]
    for d in dests:
        if d and d not in parts:
            parts.append(d)
    return SEP.join(parts)


def _has_tail(t):
    return bool(str_(t).strip("- "))


def preview(files, override_date=""):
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
    people = [{"key": r["key"], "name": pg(r, "NAME"), "code": pg(r, "CODE"),
               "vno": pg(r, "VNO") or a_vno.get(pg(r, "NAME"), "")} for r in pm["rows"] if r["key"]]
    p_by_code = {code_norm(p["code"]): p for p in people if code_norm(p["code"])}
    p_by_name = {}
    for p in people:
        if name_norm(p["name"]):
            p_by_name.setdefault(name_norm(p["name"]), p)

    # ---------- อ่านไฟล์ ----------
    file_info, veh, ppl, miss_v, miss_p, nonfleet, summ = [], {}, {}, {}, {}, {}, {}
    for name, raw in decoded:
        info = {"name": name, "rows": 0, "types": [], "dates": [], "vehicles": 0, "drivers": 0, "error": ""}
        file_info.append(info)
        try:
            rows = parse_file(raw)
        except AppError as e:
            info["error"] = str(e)
            continue
        info["rows"] = len(rows)
        info["types"] = sorted({r["type"] for r in rows if r["type"]})
        info["dates"] = sorted({r["date"] for r in rows if r["date"]})
        vs, ds = set(), set()
        for r in rows:
            d = override_date or r["date"]
            if not d:
                miss_v.setdefault(("", r["vno"] or r["head"]), {"date": "", "vno": r["vno"], "head": r["head"],
                                                               "dest": r["dest"], "file": name,
                                                               "why": "ไม่มีวันที่โหลดในไฟล์ (ใส่ช่อง \"ลงวันที่\")"})
                continue
            dest = r["dest"]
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
                                                      "dests": [], "files": [], "by": how, "warn": ""})
                    e["dests"].append((r["seq"], dest))
                    if name not in e["files"]:
                        e["files"].append(name)
                    if how == "เบอร์รถ" and r["head"] and plate_norm(r["head"]) != plate_norm(v["head"]):
                        e["warn"] = f"ทะเบียนหัวในไฟล์ {r['head']} ไม่ตรงข้อมูลรถ ({v['head']})"
            # ---- สรุปงาน: คัน / เที่ยว (1 Reference No. = 1 เที่ยว) / จุดส่ง ----
            sm = summ.setdefault((d, r["type"] or "ไม่ระบุประเภทงาน"), {"v": set(), "t": set(), "s": set()})
            vid = v["key"] if v else (r["vno"] or plate_norm(r["head"]) or r["head"])
            trip = r["ref"] or (f"{vid}#{r['round']}" if vid else "")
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
                if not p and pname:
                    p, how = p_by_name.get(name_norm(pname)), "ชื่อ"
                if not p:
                    m = miss_p.setdefault((d, code or pname), {"date": d, "code": code, "name": pname,
                                                              "vno": r["vno"], "dest": "", "file": name,
                                                              "why": "ไม่มีในข้อมูลคน"})
                    m["dest"] = _merge_note(m["dest"], [dest])
                    continue
                e = ppl.setdefault((d, p["key"]), {"date": d, "key": p["key"], "name": p["name"], "code": p["code"],
                                                  "vno": p["vno"], "jobVno": r["vno"], "dests": [], "files": [],
                                                  "by": how, "warn": ""})
                e["dests"].append((r["seq"], dest))
                if name not in e["files"]:
                    e["files"].append(name)
                if how == "รหัส" and pname and name_norm(pname) != name_norm(p["name"]):
                    e["warn"] = f"ชื่อในไฟล์ {pname} ไม่ตรงข้อมูลคน"
        info["vehicles"], info["drivers"] = len(vs), len(ds)

    # ---------- เทียบกับที่บันทึกไว้แล้ว ----------
    dates = sorted({k[0] for k in veh} | {k[0] for k in ppl})
    old_v, old_p = {}, {}
    if dates:
        for r in db.query("select * from vehicle_log where date = any(%s)", (dates,)):
            old_v[(r["date"], r["key"])] = r
        for r in db.query("select * from attendance where date = any(%s)", (dates,)):
            old_p[(r["date"], r["key"])] = r

    def dest_list(e):
        out = []
        for _, x in sorted(e.pop("dests"), key=lambda t: t[0]):
            if x and x not in out:
                out.append(x)
        return out

    v_out = []
    for k, e in sorted(veh.items(), key=lambda kv: (kv[0][0], _num(kv[1]["vno"]))):
        dl = dest_list(e)
        tail = _has_tail(e["tail"])
        o = old_v.get(k)
        os_, ot = (config.vst(o["status"]), config.vst(o["tstatus"])) if o else ("", "")
        on, otn = (str_(o["note"]), str_(o["tnote"])) if o else ("", "")
        others = [s for s in ((os_,) + ((ot,) if tail else ())) if s and s != V_OK]
        new = {"date": e["date"], "key": e["key"], "head": e["head"], "tail": e["tail"],
               "status": V_OK, "note": _merge_note(on if os_ == V_OK else "", dl),
               "tstatus": V_OK if tail else "", "tnote": _merge_note(otn if ot == V_OK else "", dl) if tail else ""}
        if not tail and o:   # รถไม่มีหาง แต่เคยบันทึกหางไว้ -> คงไว้
            new["tstatus"], new["tnote"] = ot, otn
        force = {**new, "note": SEP.join(dl), "tnote": SEP.join(dl) if tail else new["tnote"]}   # ติ๊กทับสถานะอื่น
        if not o:
            act = "new"
        elif others:
            act = "other"
        elif (new["status"], new["note"], new["tstatus"], new["tnote"]) == (os_, on, ot, otn):
            act = "same"
        else:
            act = "add"
        e.update(dest=SEP.join(dl), action=act, entry=force if act == "other" else new,
                 old={"status": os_, "note": on, "tstatus": ot, "tnote": otn, "by": str_(o["by"])} if o else None)
        v_out.append(e)

    p_out = []
    for k, e in sorted(ppl.items(), key=lambda kv: (kv[0][0], _num(kv[1]["vno"] or kv[1]["jobVno"]), kv[1]["name"])):
        dl = dest_list(e)
        st = "WH" if date.fromisoformat(e["date"]).weekday() == 6 else "W"   # วันอาทิตย์ = WH
        o = old_p.get(k)
        os_, on = (str_(o["status"]), str_(o["note"])) if o else ("", "")
        new = {"date": e["date"], "key": e["key"], "name": e["name"], "vno": e["vno"] or e["jobVno"],
               "status": os_ if os_ in P_OK else st, "note": _merge_note(on if os_ in P_OK else "", dl)}
        act = "new" if not o else "other" if os_ not in P_OK else "same" if (new["status"], new["note"]) == (os_, on) else "add"
        if act == "other":   # ติ๊กทับสถานะอื่น (เช่น SL) เป็น W
            new = {**new, "status": st, "note": SEP.join(dl)}
        e.update(dest=SEP.join(dl), action=act, entry=new,
                 old={"status": os_, "note": on, "by": str_(o["by"])} if o else None)
        p_out.append(e)

    # รถ Fleet SR / คน ที่ไม่มีในไฟล์ และยังไม่ได้บันทึก (ต้องกรอกเอง) ต่อวัน
    fleet_keys = [v["key"] for v in vehicles if v["fleet"]]
    left = []
    for d in dates:
        in_v = {k[1] for k in veh if k[0] == d}
        in_p = {k[1] for k in ppl if k[0] == d}
        left.append({"date": d,
                     "vehicles": sum(1 for k in fleet_keys if k not in in_v and (d, k) not in old_v),
                     "people": sum(1 for p in people if p["key"] not in in_p and (d, p["key"]) not in old_p)})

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
            "left": left, "fleetTotal": len(fleet_keys), "peopleTotal": len(people), "summary": summary}


def _num(s):
    s = str_(s)
    return (0, int(s), "") if s.isdigit() else (1, 0, s)
