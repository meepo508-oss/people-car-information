"""ส่งข้อมูลระหว่าง Supabase <-> Google Sheet

- import_all():  ดึงข้อมูลทั้งหมดจากชีตเดิมเข้า Supabase (ใช้ครั้งแรก หรือเมื่อแก้ในชีตโดยตรง)
- flush():       นำงานในคิว (sync_queue) ไปแก้ในชีต ทีละรายการตามลำดับ
"""
import re
import time
import traceback
from datetime import date, timedelta

from psycopg.types.json import Jsonb

from . import config, db
from .service import (AppError, cfg_from_headers, check_layout_sig, is_vehicle_row, master_cfg, norm_header, now_,
                      read_master, row_key, str_)
from .sheets import Sheets, SheetsError, col_letter

EPOCH = date(1899, 12, 30)
ARRAY_FN = re.compile(r"ARRAYFORMULA|QUERY\(|FILTER\(|SORT\(|UNIQUE\(|BYROW\(|MAP\(|SEQUENCE\(|IMPORTRANGE\(|FLATTEN\(",
                      re.I)
DMY = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4})$")
NUM = re.compile(r"^-?\d+(\.\d+)?$")


class SyncConflict(Exception):
    """ข้อมูลในชีตไม่ตรงกับที่คาดไว้ (เช่นมีคนเรียงแถวใหม่ในชีต) - ต้องให้ผู้ดูแลตัดสินใจ"""


def pad(row, n):
    row = list(row or [])
    return (row + [""] * n)[:n]


def date_key(v):
    """ค่าวันที่จากชีต (ข้อความ yyyy-MM-dd หรือเลขวันที่ของชีต) -> 'yyyy-MM-dd'"""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return (EPOCH + timedelta(days=int(v))).isoformat()
    return str_(v)


def serial(y, m, d):
    return (date(y, m, d) - EPOCH).days


# ===================== ดึงข้อมูลจากชีตเข้า Supabase =====================
# ===================== หาหัวตาราง / แถว เอง (มีคนลบ แทรก หรือเรียงแถวในชีตก็ยังทำงานได้) =====================
HEADER_SCAN_ROWS = 15
KNOWN_HEADERS = {
    "people": {"ชื่อ", "ชื่อ-สกุล", "เบอร์รถ", "รหัส", "ทะเบียน", "ประเภทรถ", "TOP", "FPT"},
    "vehicles": {"หัวหน้างาน", "เบอร์รถ", "หัว", "หาง", "ประเภท", "ทะเบียนหัว", "ทะเบียนหาง", "TOP", "FPT"},
    "assign": {"จำนวนพขร.", "ทะเบียนรถ", "ประเภทรถ", "เบอร์รถ", "พขร.", "ชื่อ"},
}


def _scan_header(sh, kind, title, width):
    """แถวหัวตาราง = แถวบนๆ ที่มีชื่อหัวคอลัมน์ตรงมากที่สุด (ไม่ยึดแถว 3) ไม่เจอเลยใช้แถว 3 ตามเดิม -> (แถว, หัวตาราง)"""
    meta = db.one("select headers from master_meta where kind=%s", (kind,))
    want = {str_(h) for h in (meta["headers"] if meta else []) if str_(h)} | KNOWN_HEADERS[kind]
    best, row = 1, config.HEADER_ROW
    rows = sh.get(title, f"A1:{col_letter(width)}{HEADER_SCAN_ROWS}")
    for i, r in enumerate(rows):
        score = sum(1 for x in r if str_(x) in want)
        if score > best:
            best, row = score, i + 1
    return row, pad(rows[row - 1] if row - 1 < len(rows) else [], width)


def locate_header(sh, kind, title, width):
    return _scan_header(sh, kind, title, width)[0]


def live_master(sh, kind):
    """ผังชีตตอนนี้ (ทีมอาจลบ/แทรก/ย้ายคอลัมน์หลังเว็บดึงข้อมูลครั้งก่อน) -> (sheet, title, แถวหัวตาราง, หัวตาราง, cfg)"""
    base = config.MASTER[kind]
    p = sh.sheet_by_gid(base["GID"])
    title = p["title"]
    w = min(max(p["gridProperties"].get("columnCount", base["LAST_COL"]), base["LAST_COL"]), 60)
    hrow, hdr = _scan_header(sh, kind, title, w)
    return p, title, hrow, [str_(h) for h in hdr], cfg_from_headers(kind, hdr, title)


def remap_col(title, old_headers, new_headers, c, name=None):
    """คอลัมน์ที่ c (ตามผังตอนกดบันทึก) อยู่ที่ไหนในชีตตอนนี้ - เทียบจากชื่อหัวคอลัมน์"""
    old = str_(name) if name is not None else (str_(old_headers[c]) if c < len(old_headers) else "")
    if c < len(new_headers) and norm_header(new_headers[c]) == norm_header(old):
        return c
    hits = [i for i, h in enumerate(new_headers) if old and norm_header(h) == norm_header(old)]
    if len(hits) == 1:
        return hits[0]
    raise SyncConflict(f'หาคอลัมน์ "{old or col_letter(c + 1)}" ในชีต "{title}" ' +
                       (f"เจอซ้ำ {len(hits)} คอลัมน์" if hits else "ไม่เจอแล้ว") + " (มีคนลบหรือเปลี่ยนชื่อคอลัมน์)")


def find_row(sh, kind, cfg, title, n, row, key, hrow=None):
    """แถวของ key ในชีต: ลองแถวเดิมก่อน ถ้าไม่ใช่แล้ว (มีคนลบ/แทรก/เรียงแถว) ค้นทั้งชีต เจอแถวเดียว = ใช้แถวนั้น"""
    if row >= 1 and row != hrow:
        cells = sh.grid_row(title, row, n)
        if row_key(kind, cfg, [_fmt(c) for c in cells]) == key:
            return row, cells
    start = (hrow or locate_header(sh, kind, title, n)) + 1
    disp = sh.get(title, f"A{start}:{col_letter(n)}", "FORMATTED_VALUE")
    hits = [start + i for i, d in enumerate(disp) if row_key(kind, cfg, [str_(x) for x in pad(d, n)]) == key]
    if len(hits) != 1:
        raise SyncConflict(f'หา "{key}" ในชีต "{title}" ' + ("ไม่เจอแล้ว" if not hits else f"เจอซ้ำ {len(hits)} แถว") +
                           " (มีการแก้ในชีตโดยตรง)")
    return hits[0], sh.grid_row(title, hits[0], n)


def read_master_from_sheet(sh, kind):
    _, title, hrow, hdr, cfg = live_master(sh, kind)
    n = cfg["LAST_COL"]
    start = hrow + 1
    rng = f"A{start}:{col_letter(n)}"
    disp = sh.get(title, rng, "FORMATTED_VALUE")
    form = sh.get(title, rng, "FORMULA")
    kc = (cfg["COL"]["NAME"] if kind == "people" else cfg["COL"]["VNO"]) - 1
    rows = []
    for i, d in enumerate(disp):
        d = [str_(x) for x in pad(d, n)]
        if not d[kc]:
            continue  # ข้ามแถวว่าง
        if kind == "vehicles" and not is_vehicle_row(cfg, d):
            continue  # แถวสรุปใต้ตารางรถ (เช่น CM, สำรอง) ไม่ใช่รถ
        f = pad(form[i] if i < len(form) else [], n)
        fcols = [c for c in range(n) if isinstance(f[c], str) and f[c].startswith("=")]
        rows.append((start + i, row_key(kind, cfg, d), d, fcols))
    return title, hdr[:n], cfg, rows, hrow


def import_master(sh, kind):
    data = read_master_from_sheet(sh, kind)
    with db.transaction():
        _write_master(kind, *data)
    return len(data[3])


def import_masters(sh, kinds=("people", "vehicles", "assign")):
    """อ่านทุกชีตก่อน (ถ้าชีตไหนหัวตารางผิด จะไม่แตะของเดิมเลยสักชนิด) แล้วค่อยเขียนทับพร้อมกัน"""
    data = {k: read_master_from_sheet(sh, k) for k in kinds}
    with db.transaction():
        for k, d in data.items():
            _write_master(k, *d)
    return {k: len(d[3]) for k, d in data.items()}


def _write_master(kind, title, headers, cfg, rows, hrow):
    db.execute("""insert into master_meta (kind, sheet_name, headers, col, card_from, card_to, last_col, header_row, synced_at)
                  values (%s,%s,%s,%s,%s,%s,%s,%s, now())
                  on conflict (kind) do update set sheet_name=excluded.sheet_name, headers=excluded.headers,
                    col=excluded.col, card_from=excluded.card_from, card_to=excluded.card_to,
                    last_col=excluded.last_col, header_row=excluded.header_row, synced_at=now()""",
               (kind, title, Jsonb(headers), Jsonb(cfg["COL"]), cfg["CARD_FROM"], cfg["CARD_TO"], cfg["LAST_COL"],
                hrow))
    db.execute("delete from master_rows where kind=%s", (kind,))
    with db.conn().cursor() as cur:
        cur.executemany("insert into master_rows (kind, row_no, key, cells, formula_cols) values (%s,%s,%s,%s,%s)",
                        [(kind, r, k, Jsonb(c), Jsonb(f)) for r, k, c, f in rows])


def _no_pending():
    pending = db.one("select count(*) as n from sync_queue where done_at is null")["n"]
    if pending:
        raise AppError(f"ยังมี {pending} รายการที่ยังไม่ได้ส่งไปชีต - กด \"ส่งไปชีตตอนนี้\" ก่อน")


def reload_masters(sh=None):
    """ดึงรายชื่อคน รถ และ พขร.ประจำรถ จากชีตใหม่ ไม่แตะบันทึกรายวัน"""
    _no_pending()
    return import_masters(sh or Sheets())


def reload_master(kind, sh=None):
    """ดึงรายชื่อ (คน/รถ/พขร.ประจำรถ) จากชีตใหม่เฉพาะชนิดเดียว ไม่แตะบันทึกรายวัน"""
    _no_pending()
    return import_master(sh or Sheets(), kind)


def _read_log(sh, name, width):
    if not sh.sheet_by_name(name):
        return None, []
    disp = sh.get(name, f"A1:{col_letter(width)}", "FORMATTED_VALUE")
    raw_a = sh.get(name, "A1:A", "UNFORMATTED_VALUE")
    header = pad(disp[0] if disp else [], width)
    out = []
    for i in range(1, len(disp)):
        row = [str_(x) for x in pad(disp[i], width)]
        a = raw_a[i][0] if i < len(raw_a) and raw_a[i] else row[0]
        row[0] = date_key(a)
        out.append(row)
    return header, out


def import_logs(sh):
    counts = {}
    _, att = _read_log(sh, config.ATTENDANCE_SHEET, 8)
    header, veh = _read_log(sh, config.VEHICLE_LOG_SHEET, 10)
    if header and str_(header[3]) == "สถานะ":   # รูปแบบเก่า 7 คอลัมน์ -> แยกหัว/หาง
        veh = [[v[0], v[1], v[2], v[3], v[4], "", "", "", v[5], v[6]] for v in veh]
    _, ratio = _read_log(sh, config.RATIO_SHEET, 4)
    _, audit = _read_log(sh, config.AUDIT_SHEET, 8)
    with db.transaction():
        cur = db.conn().cursor()
        db.execute("delete from attendance")
        cur.executemany("""insert into attendance (date, key, name, vno, status, note, by, at) values (%s,%s,%s,%s,%s,%s,%s,%s)
                           on conflict (date, key) do update set name=excluded.name, vno=excluded.vno, status=excluded.status,
                           note=excluded.note, by=excluded.by, at=excluded.at""",
                        [r for r in att if r[0] and r[1]])
        db.execute("delete from vehicle_log")
        cur.executemany("""insert into vehicle_log (date, key, head, status, note, tail, tstatus, tnote, by, at)
                           values (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                           on conflict (date, key) do update set head=excluded.head, status=excluded.status,
                           note=excluded.note, tail=excluded.tail, tstatus=excluded.tstatus, tnote=excluded.tnote,
                           by=excluded.by, at=excluded.at""",
                        [r for r in veh if r[0] and r[1]])
        db.execute("delete from ratio_targets")
        rr = []
        for r in ratio:
            if not r[0]:
                continue
            try:
                t = float(r[1].replace(",", "")) if r[1] != "" else None
            except ValueError:
                t = None
            rr.append((r[0], t, r[2], r[3]))
        cur.executemany("insert into ratio_targets (type, target, by, at) values (%s,%s,%s,%s) on conflict do nothing", rr)
        db.execute("delete from audit_log")
        cur.executemany("insert into audit_log (at, by, sheet, row_no, col, header, old, new) values (%s,%s,%s,%s,%s,%s,%s,%s)",
                        [(r[0], r[1], r[2], int(r[3]) if r[3].isdigit() else None, r[4], r[5], r[6], r[7]) for r in audit])
        cur.close()
    counts.update(attendance=len(att), vehicle_log=len(veh), ratio=len(rr), audit=len(audit))
    return counts


def import_all(force=False, sh=None):
    """ดึงทุกอย่างจากชีต (เขียนทับข้อมูลใน Supabase)"""
    pending = db.one("select count(*) as n from sync_queue where done_at is null")["n"]
    if pending and not force:
        raise AppError(f"ยังมี {pending} รายการที่ยังไม่ได้ส่งไปชีต - กด \"ส่งไปชีตตอนนี้\" ก่อน "
                       "(หรือเลือกดึงทับโดยทิ้งรายการค้าง)")
    sh = sh or Sheets()
    counts = import_masters(sh)
    counts.update(import_logs(sh))
    if pending:
        db.execute("update sync_queue set done_at=now(), last_error='ข้ามเพราะดึงข้อมูลจากชีตทับ' where done_at is null")
    return counts


# ===================== ส่งการเปลี่ยนแปลงไปชีต =====================
def _log_conf(kind):
    if kind == "att":
        return config.ATTENDANCE_SHEET, config.ATTENDANCE_HEADERS, "attendance", \
            ["date", "key", "name", "vno", "status", "note", "by", "at"]
    return config.VEHICLE_LOG_SHEET, config.VEHICLE_LOG_HEADERS, "vehicle_log", \
        ["date", "key", "head", "status", "note", "tail", "tstatus", "tnote", "by", "at"]


def apply_log(sh, kind, keys):
    title, headers, table, cols = _log_conf(kind)
    width = len(headers)
    p = sh.ensure_sheet(title, headers)
    if kind == "veh":
        h = sh.get(title, "A1:D1")
        if h and len(h[0]) > 3 and str_(h[0][3]) == "สถานะ":   # รูปแบบเก่า -> แปลงก่อน
            old = sh.get(title, "A2:G", "UNFORMATTED_VALUE")
            nv = [[*pad(v, 7)[:5], "", "", "", *pad(v, 7)[5:7]] for v in old]
            sh.update_values([(sh.a1(title, "A1"), [headers] + nv)])
    col_a = sh.get(title, "A2:A", "UNFORMATTED_VALUE")
    col_b = sh.get(title, "B2:B", "FORMATTED_VALUE")
    index = {}
    for i in range(max(len(col_a), len(col_b))):
        a = col_a[i][0] if i < len(col_a) and col_a[i] else ""
        b = str_(col_b[i][0]) if i < len(col_b) and col_b[i] else ""
        if a != "" or b:
            index[date_key(a) + "|" + b] = i + 2
    updates, appends, deletes, seen, pairs = [], [], [], set(), []
    for d, k in keys:
        if (d, k) not in seen:
            seen.add((d, k))
            pairs.append((d, k))
    # ดึงข้อมูลทีเดียว (งานนำเข้าย้อนหลังอาจมีหลายพันรายการ)
    found = {(r["date"], r["key"]): r for r in db.query(
        f"select * from {table} where date = any(%s) and key = any(%s)",
        (sorted({d for d, _ in pairs}), sorted({k for _, k in pairs})))}
    for d, k in pairs:
        r = found.get((d, k))
        at_row = index.get(d + "|" + k)
        if r:
            vals = [r[c] for c in cols]
            if at_row:
                updates.append((sh.a1(title, f"A{at_row}:{col_letter(width)}{at_row}"), [vals]))
            else:
                appends.append(vals)
        elif at_row:
            deletes.append(at_row)
    sh.update_values(updates)
    if deletes:
        reqs = []
        row_count = p["gridProperties"]["rowCount"]
        if row_count - len(deletes) < 2:   # ชีตต้องเหลืออย่างน้อย 1 แถวที่ไม่ตรึง
            reqs.append({"appendDimension": {"sheetId": p["sheetId"], "dimension": "ROWS", "length": 1}})
        for r in sorted(set(deletes), reverse=True):
            reqs.append({"deleteDimension": {"range": {"sheetId": p["sheetId"], "dimension": "ROWS",
                                                       "startIndex": r - 1, "endIndex": r}}})
        sh.batch_update(reqs)
    for i in range(0, len(appends), 4000):   # แบ่งส่งทีละก้อน ไม่ให้คำขอใหญ่เกิน
        sh.append(title, appends[i:i + 4000])
    if len(appends) > 500:   # นำเข้าย้อนหลังจำนวนมาก -> เรียงชีตตามวันที่ / เบอร์รถ ให้อ่านง่าย
        p = sh.sheet_by_name(title) or p
        sh.batch_update([{"sortRange": {"range": {"sheetId": p["sheetId"], "startRowIndex": 1,
                                                   "startColumnIndex": 0, "endColumnIndex": width},
                                         "sortSpecs": [{"dimensionIndex": 0, "sortOrder": "ASCENDING"},
                                                       {"dimensionIndex": 1, "sortOrder": "ASCENDING"}]}}])


def apply_ratio(sh):
    title, headers = config.RATIO_SHEET, config.RATIO_HEADERS
    sh.ensure_sheet(title, headers)
    rows = db.query("select type, target, by, at from ratio_targets order by ord, type")
    vals = [[r["type"], "" if r["target"] is None else r["target"], r["by"], r["at"]] for r in rows]
    sh.clear(title, "A2:D")
    if vals:
        sh.append(title, vals)


def convert_cell(orig, inp):
    """แปลงค่าที่กรอกให้ตรงชนิดเดิมของเซลล์ (วันที่ / ตัวเลข / ข้อความ) -> (cellData, fields)"""
    if inp == "":
        return {}, "userEnteredValue"
    ev = orig.get("effectiveValue") or {}
    nf = (orig.get("effectiveFormat") or {}).get("numberFormat") or {}
    m = DMY.match(inp)
    is_num = bool(NUM.match(inp))
    sv = {"userEnteredValue": {"stringValue": inp}}

    def as_date():
        try:
            return serial(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None

    if "numberValue" in ev and nf.get("type") in ("DATE", "DATE_TIME"):
        s = as_date() if m else None
        return ({"userEnteredValue": {"numberValue": s}} if s is not None else sv), "userEnteredValue"
    if "numberValue" in ev:
        return ({"userEnteredValue": {"numberValue": float(inp)}} if is_num else sv), "userEnteredValue"
    if not ev:
        if m and as_date() is not None:
            return ({"userEnteredValue": {"numberValue": as_date()},
                     "userEnteredFormat": {"numberFormat": {"type": "DATE", "pattern": "dd/mm/yyyy"}}},
                    "userEnteredValue,userEnteredFormat.numberFormat")
        if is_num and not re.match(r"^0\d", inp):
            return {"userEnteredValue": {"numberValue": float(inp)}}, "userEnteredValue"
    return sv, "userEnteredValue"


def _cell_req(sid, row, col, cell, fields):
    return {"updateCells": {"range": {"sheetId": sid, "startRowIndex": row - 1, "endRowIndex": row,
                                      "startColumnIndex": col, "endColumnIndex": col + 1},
                            "rows": [{"values": [cell]}], "fields": fields}}


def _append_audit(sh, rows):
    if rows:
        sh.ensure_sheet(config.AUDIT_SHEET, config.AUDIT_HEADERS)
        sh.append(config.AUDIT_SHEET, rows)


def _fmt(cell):
    return str_(cell.get("formattedValue", ""))


def apply_master_update(sh, pl):
    kind = pl["kind"]
    _, meta = master_cfg(kind)
    p, title, hrow, hdr, cfg = live_master(sh, kind)
    cols = pl.get("cols") or {}
    changes = {remap_col(title, meta["headers"] if meta else [], hdr, int(k), cols.get(k)): v
               for k, v in pl["changes"].items()}
    sid, n = p["sheetId"], max([cfg["LAST_COL"]] + [c + 1 for c in changes])
    row, cells = find_row(sh, kind, cfg, title, n, int(pl["row"]), pl["key"], hrow)
    disp = [_fmt(c) for c in cells]
    headers = pad(hdr, n)
    reqs, audit = [], []
    for c, inp in changes.items():
        if "formulaValue" in (cells[c].get("userEnteredValue") or {}):
            raise SyncConflict(f'คอลัมน์ "{headers[c]}" แถว {row} เป็นสูตรในชีต แก้ไม่ได้')
        if inp == disp[c]:
            continue
        cell, fields = convert_cell(cells[c], inp)
        reqs.append(_cell_req(sid, row, c, cell, fields))
        audit.append([pl["at"], pl["by"], title, row, col_letter(c + 1), str_(headers[c]), disp[c], inp])
    sh.batch_update(reqs)
    _append_audit(sh, audit)


def _runs(width, pred):
    out, s = [], -1
    for x in range(width + 1):
        ok = x < width and pred(x)
        if ok and s < 0:
            s = x
        if not ok and s >= 0:
            out.append((s, x - s))
            s = -1
    return out


def apply_master_add(sh, pl):
    """เพิ่มแถวใหม่ที่แถวแรกของข้อมูล (ใต้หัวตาราง) แล้วดันข้อมูลเดิมลง (วิธีเดียวกับ addMasterRow เดิม) - ทำใน batchUpdate เดียว
    แถวแรกในชีตไม่ใช่คนเดิม (มีคนเรียง/ลบแถว) ก็ยังเพิ่มได้ เพราะหลังส่งเสร็จจะดึงข้อมูลคน/รถกลับมาใหม่ทั้งชุด"""
    kind = pl["kind"]
    _, meta = master_cfg(kind)
    p, title, hrow, hdr, cfg = live_master(sh, kind)
    cols = pl.get("cols") or {}
    values = {remap_col(title, meta["headers"] if meta else [], hdr, int(k), cols.get(k)): v
              for k, v in pl["values"].items()}
    sid, n = p["sheetId"], max([cfg["LAST_COL"]] + [c + 1 for c in values])
    top = hrow + 1
    width = min(max(p["gridProperties"].get("columnCount", n), n), 80)
    top_cells = sh.grid_row(title, top, width)
    # กันข้อมูลซ้ำ
    uc = (cfg["COL"]["CODE"] if kind == "people" else cfg["COL"]["VNO"]) - 1
    if kind == "assign":
        vc, sc = cfg["COL"]["VNO"] - 1, cfg["COL"]["SEQ"] - 1
        got = sh.get(title, f"{col_letter(vc + 1)}{top}:{col_letter(sc + 1)}")
        if any(len(r) > 1 and str_(r[0]) == values.get(vc) and str_(r[-1]) == values.get(sc) for r in got):
            raise SyncConflict(f'รถ {values.get(vc)} พขร.{values.get(sc)} มีอยู่แล้วในชีต "{title}"')
    elif values.get(uc):
        col = sh.get(title, f"{col_letter(uc + 1)}{top}:{col_letter(uc + 1)}")
        if any(r and str_(r[0]) == values[uc] for r in col):
            raise SyncConflict(f'"{values[uc]}" มีอยู่แล้วในชีต "{title}"')
    hdr_f = sh.get(title, f"A1:{col_letter(width)}{top}", "FORMULA")
    arr = [any(isinstance(r[c], str) and r[c].startswith("=") and ARRAY_FN.search(r[c])
               for r in (pad(x, width) for x in hdr_f)) for c in range(width)]
    top_f = ["formulaValue" in (c.get("userEnteredValue") or {}) for c in top_cells]
    below = sh.grid_row(title, top + 1, width)
    below_empty = all(not c.get("userEnteredValue") for c in below)

    reqs = []
    if not below_empty:
        reqs.append({"insertDimension": {"range": {"sheetId": sid, "dimension": "ROWS",
                                                   "startIndex": top, "endIndex": top + 1},
                                         "inheritFromBefore": True}})
    # 1) ย้ายข้อมูลแถว 4 ลงแถว 5: รูปแบบ (วันที่/สี) -> ค่าเดิม + โน้ต -> สูตร (copyPaste ให้ตำแหน่งอ้างอิงเลื่อนตาม)
    reqs.append({"copyPaste": {
        "source": {"sheetId": sid, "startRowIndex": top - 1, "endRowIndex": top, "startColumnIndex": 0, "endColumnIndex": width},
        "destination": {"sheetId": sid, "startRowIndex": top, "endRowIndex": top + 1, "startColumnIndex": 0, "endColumnIndex": width},
        "pasteType": "PASTE_FORMAT"}})
    for s, ln in _runs(width, lambda i: not arr[i] and not top_f[i]):
        cells = [{k: v for k, v in top_cells[i].items() if k in ("userEnteredValue", "note")} for i in range(s, s + ln)]
        reqs.append({"updateCells": {"range": {"sheetId": sid, "startRowIndex": top, "endRowIndex": top + 1,
                                               "startColumnIndex": s, "endColumnIndex": s + ln},
                                     "rows": [{"values": cells}], "fields": "userEnteredValue,note"}})
        # 2) แถว 4 = แถวใหม่: ล้างค่า (คงสูตร/รูปแบบไว้)
        reqs.append({"updateCells": {"range": {"sheetId": sid, "startRowIndex": top - 1, "endRowIndex": top,
                                               "startColumnIndex": s, "endColumnIndex": s + ln},
                                     "rows": [{"values": [{} for _ in range(ln)]}], "fields": "userEnteredValue,note"}})
    for s, ln in _runs(width, lambda i: not arr[i] and top_f[i]):
        reqs.append({"copyPaste": {
            "source": {"sheetId": sid, "startRowIndex": top - 1, "endRowIndex": top,
                       "startColumnIndex": s, "endColumnIndex": s + ln},
            "destination": {"sheetId": sid, "startRowIndex": top, "endRowIndex": top + 1,
                            "startColumnIndex": s, "endColumnIndex": s + ln},
            "pasteType": "PASTE_FORMULA"}})
    # 3) ค่าที่กรอก - ชนิดข้อมูลยึดตามแถวที่ถูกดันลง
    headers = pad(hdr, n)
    audit = []
    for c in range(n):
        if top_f[c] or arr[c] or c not in values:
            continue
        cell, fields = convert_cell(top_cells[c], values[c])
        reqs.append(_cell_req(sid, top, c, cell, fields))
        audit.append([pl["at"], pl["by"], title, top, col_letter(c + 1), str_(headers[c]), "(เพิ่มแถวใหม่)", values[c]])
    sh.batch_update(reqs)
    _append_audit(sh, audit)


def apply_master_delete(sh, pl):
    """ลบแถวในชีต (ตรวจก่อนว่าแถวนั้นยังเป็นคนเดิม)"""
    kind = pl["kind"]
    p, title, hrow, _, cfg = live_master(sh, kind)
    sid, n = p["sheetId"], cfg["LAST_COL"]
    try:
        row, cells = find_row(sh, kind, cfg, title, n, int(pl["row"]), pl["key"], hrow)
    except SyncConflict as e:
        raise SyncConflict(str(e) + " จึงไม่ลบ") from e
    disp = [_fmt(c) for c in cells]
    req = {"deleteDimension": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": row - 1, "endIndex": row}}}
    if p["gridProperties"].get("rowCount", row + 1) <= row:
        # ชีตต้องเหลืออย่างน้อย 1 แถวที่ไม่ตรึง: เพิ่มแถวว่างท้ายชีตก่อนลบ
        sh.batch_update([{"appendDimension": {"sheetId": sid, "dimension": "ROWS", "length": 1}}, req])
    else:
        sh.batch_update([req])
    _append_audit(sh, [[pl["at"], pl["by"], title, row, "แถว", "(ลบแถว)", " | ".join(x for x in disp if x),
                        "(ลบแล้ว)" + (f" เหตุผล: {pl['removed'][5]}" if pl.get("removed") else "")]])
    if pl.get("removed"):   # ประวัติพนักงานที่ลบออก (เหตุผล / หมายเหตุ / รหัส)
        sh.ensure_sheet(config.REMOVED_SHEET, config.REMOVED_HEADERS)
        sh.append(config.REMOVED_SHEET, [pl["removed"]])


# ===================== ข้อมูลคน / ข้อมูลรถ แบบไม่มีสูตร (Got 2026-12-18) =====================
FORMULA_BACKUP_SHEET = "สำรองสูตรเดิม"
FORMULA_BACKUP_HEADERS = ["เวลา", "ชีต", "เซลล์", "สูตรเดิม", "ค่าที่แสดงตอนนั้น"]


def _typed(v):
    """ค่าที่จะเขียนลงชีต: ตัวเลข = number (เหมือนผลของสูตรเดิม) / ข้อความ / ว่าง"""
    if isinstance(v, bool):
        return {"userEnteredValue": {"boolValue": v}}
    if isinstance(v, (int, float)):
        return {"userEnteredValue": {"numberValue": v}}
    v = str_(v)
    if v == "" or v.startswith("#"):          # #N/A #REF! ... = ว่าง
        return {}
    if NUM.match(v) and not re.match(r"^-?0\d", v):
        return {"userEnteredValue": {"numberValue": float(v)}}
    return {"userEnteredValue": {"stringValue": v}}


def _sheet_snapshot(sh, kind):
    """ผังชีต + ค่าที่แสดง + สูตร ของทั้งชีต (ตั้งแต่แถว 1)"""
    p, title, hrow, hdr, cfg = live_master(sh, kind)
    w = min(max(p["gridProperties"].get("columnCount", cfg["LAST_COL"]), cfg["LAST_COL"]), 60)
    rng = f"A1:{col_letter(w)}"
    disp = sh.get(title, rng, "FORMATTED_VALUE")
    form = sh.get(title, rng, "FORMULA")
    raw = sh.get(title, rng, "UNFORMATTED_VALUE")
    n = max(len(disp), len(form))
    disp = [pad(x, w) for x in (disp + [[]] * n)[:n]]
    form = [pad(x, w) for x in (form + [[]] * n)[:n]]
    raw = [pad(x, w) for x in (raw + [[]] * n)[:n]]
    return {"p": p, "title": title, "hrow": hrow, "cfg": cfg, "w": w, "disp": disp, "form": form, "raw": raw}


def _is_f(x):
    return isinstance(x, str) and x.startswith("=")


def derived_values(sh):
    """คำนวณค่าแทนสูตรเดิม -> {kind: (snapshot, {คอลัมน์: [ค่าแต่ละแถวตั้งแต่ใต้หัวตาราง]})}
    สูตรเดิม (XLOOKUP เจอแถวแรก, ไม่เจอ = #N/A -> ตอนนี้เป็นช่องว่าง):
      ข้อมูลคน  ประเภทรถ = ประเภทของ เบอร์รถ ในข้อมูลรถ · เบอร์รถ / พขร. = ช่องที่ชื่อนี้อยู่ในหน้า พขร.ประจำรถ
                หัวหน้างาน = หัวหน้างานของ เบอร์รถ ในข้อมูลรถ
      ข้อมูลรถ  จำนวนคน = จำนวนพขร. (คอลัมน์ A) ของแถวแรกที่เป็นรถคันนี้ในหน้า พขร.ประจำรถ"""
    _, at, ahr, _, acfg = live_master(sh, "assign")
    an = acfg["LAST_COL"]
    ac = {k: v - 1 for k, v in acfg["COL"].items()}
    by_name, cnt_of = {}, {}
    for r in sh.get(at, f"A{ahr + 1}:{col_letter(an)}", "FORMATTED_VALUE"):
        r = [str_(x) for x in pad(r, an)]
        vno, name = r[ac["VNO"]], r[ac["NAME"]]
        if name and name not in by_name:
            by_name[name] = (vno, r[ac["SEQ"]])
        if vno and vno not in cnt_of and "COUNT" in ac:
            cnt_of[vno] = r[ac["COUNT"]]
    out = {}
    V = _sheet_snapshot(sh, "vehicles")
    vc = {k: v - 1 for k, v in V["cfg"]["COL"].items()}
    by_vno = {}
    for r in V["disp"][V["hrow"]:]:
        vno = str_(r[vc["VNO"]])
        if vno and vno not in by_vno:
            by_vno[vno] = (str_(r[vc["VTYPE"]]) if "VTYPE" in vc else "", str_(r[vc["SUPERVISOR"]]))
    vcols, vfill = {}, set()
    if "COUNT" in vc:
        vcols[vc["COUNT"]] = [cnt_of.get(str_(r[vc["VNO"]]), "") if str_(r[vc["VNO"]]) else ""
                              for r in V["disp"][V["hrow"]:]]
    comp = _comp_lookup(sh) if "COMP" in vc else None
    if comp is not None:
        # ช่อง = VLOOKUP(เบอร์รถ, ข้อมูลอัพงาน!A:Z, 26) ถ้ามีประเภท · แบบ "เติมช่องว่าง": ค่าที่ทีมพิมพ์เองไม่ทับ
        vcols[vc["COMP"]] = [comp.get(str_(r[vc["VNO"]]), "") if str_(r[vc["VNO"]]) and "VTYPE" in vc
                             and str_(r[vc["VTYPE"]]) else "" for r in V["disp"][V["hrow"]:]]
        vfill.add(vc["COMP"])
    if vcols:
        out["vehicles"] = (V, vcols, vfill)
    P = _sheet_snapshot(sh, "people")
    pcol = {k: v - 1 for k, v in P["cfg"]["COL"].items()}
    cols = {pcol[k]: [] for k in ("VTYPE", "VNO", "SEQ", "SUP") if k in pcol}
    for r in P["disp"][P["hrow"]:]:
        name = str_(r[pcol["NAME"]])
        vno, seq = by_name.get(name, ("", "")) if name else ("", "")
        vt, sup = by_vno.get(vno, ("", "")) if vno else ("", "")
        for k, v in (("VTYPE", vt), ("VNO", vno), ("SEQ", seq), ("SUP", sup)):
            if k in pcol:
                cols[pcol[k]].append(v)
    out["people"] = (P, cols, set())
    return out


UPLOAD_INFO_SHEET = "ข้อมูลอัพงาน"


def _comp_lookup(sh):
    """ชีต ข้อมูลอัพงาน: เบอร์ (คอลัมน์ A) -> ช่อง (คอลัมน์ Z) แถวแรกที่เจอ · ไม่มีชีต = None (ไม่ทำ)"""
    if not sh.sheet_by_name(UPLOAD_INFO_SHEET):
        return None
    rows = sh.get(UPLOAD_INFO_SHEET, "A1:AZ", "FORMATTED_VALUE")
    if not rows:
        return None
    hdr = [norm_header(h) for h in rows[0]]
    ki = hdr.index("เบอร์") if "เบอร์" in hdr else 0
    vi = (len(hdr) - 1 - hdr[::-1].index("ช่อง")) if "ช่อง" in hdr else 25
    out = {}
    for r in rows[1:]:
        k = str_(r[ki]) if ki < len(r) else ""
        if k and k not in out:
            v = str_(r[vi]) if vi < len(r) else ""
            out[k] = "" if v.startswith("#") else v
    return out


def _runs_req(sid, row0, col, cells):
    """[(แถวในชีต, cellData)] ที่ติดกัน -> updateCells ทีละช่วง"""
    reqs, i = [], 0
    while i < len(cells):
        j = i
        while j + 1 < len(cells) and cells[j + 1][0] == cells[j][0] + 1:
            j += 1
        reqs.append({"updateCells": {"range": {"sheetId": sid, "startRowIndex": cells[i][0] - 1, "endRowIndex": cells[j][0],
                                               "startColumnIndex": col, "endColumnIndex": col + 1},
                                     "rows": [{"values": [c]} for _, c in cells[i:j + 1]], "fields": "userEnteredValue"}})
        i = j + 1
    return reqs


def refresh_derived(sh, convert=False, by="ระบบ"):
    """เขียนค่าที่คำนวณได้ลงชีต (เฉพาะช่องที่ค่าต่างจากเดิม)
    convert=False: คอลัมน์ที่ยังเป็นสูตรอยู่ = ข้าม (ยังไม่ได้เปลี่ยนเป็นค่า)
    convert=True : สำรองสูตรทั้งหมดของ 2 ชีตไว้ในชีต "สำรองสูตรเดิม" แล้วเปลี่ยนทุกสูตรเป็นค่า (คอลัมน์ที่คำนวณได้ = ค่าที่คำนวณ)
    -> {"written": จำนวนช่อง, "formulas": จำนวนสูตรที่เปลี่ยน, "skipped": [คอลัมน์ที่ข้าม]}"""
    data = derived_values(sh)
    reqs, backup, skipped, written, nform = [], [], [], 0, 0
    stamp = now_()
    for kind, (S, cols, fill) in data.items():
        title, hrow, sid, form, disp, raw = S["title"], S["hrow"], S["p"]["sheetId"], S["form"], S["disp"], S["raw"]
        if convert:
            bad = [f"{col_letter(c + 1)}{r + 1}" for r in range(len(form)) for c in range(S["w"])
                   if _is_f(form[r][c]) and c not in cols and (ARRAY_FN.search(form[r][c]) or form[r][c].startswith("={"))]
            if bad:
                raise AppError(f'ชีต "{title}" มีสูตรแบบหลายช่อง (ARRAYFORMULA) ในคอลัมน์ที่เว็บคำนวณแทนไม่ได้ ที่ '
                               f'{", ".join(bad[:5])} จึงยังไม่เปลี่ยน')
            for r in range(len(form)):
                for c in range(S["w"]):
                    if not _is_f(form[r][c]):
                        continue
                    nform += 1
                    backup.append([stamp, title, f"{col_letter(c + 1)}{r + 1}", form[r][c], str_(disp[r][c])])
                    if r >= hrow and c in cols:
                        continue   # ค่าที่คำนวณ เขียนด้านล่าง
                    # หัวตารางที่เป็นสูตร เช่น ={"ประเภทรถ";ARRAYFORMULA(...)} -> "ประเภทรถ" · สูตรเดี่ยวอื่น -> ค่าที่แสดงอยู่ตอนนี้
                    v = str_(disp[r][c]) if r == hrow - 1 else raw[r][c]
                    reqs += _runs_req(sid, 0, c, [(r + 1, _typed(v))])
        for c, vals in cols.items():
            has_f = any(_is_f(form[r][c]) for r in range(len(form)))
            if has_f and not convert:
                skipped.append(f"{title}!{col_letter(c + 1)}")
                continue
            ch = []
            for i, v in enumerate(vals):
                r = hrow + i
                cur = str_(disp[r][c])
                cur = "" if cur.startswith("#") else cur
                if c in fill:
                    # เติมช่องว่าง: สูตรเดิม -> ค่าที่คำนวณ (ไม่เจอ = ค่าที่แสดงอยู่) · ช่องที่พิมพ์เองไม่ทับ
                    if convert and _is_f(form[r][c]):
                        v, need = (v if str_(v) != "" else cur), True
                    else:
                        need = cur == "" and str_(v) != ""
                elif convert and has_f:
                    # สูตรรายแถว = เขียนทับ · สูตรหลายช่องที่หัวตาราง: เปลี่ยนหัวเป็นข้อความแล้วช่องจะว่างหมด ต้องเขียนค่าที่มี
                    need = _is_f(form[r][c]) or str_(v) != ""
                else:
                    need = cur != str_(v)
                if need:
                    ch.append((r + 1, _typed(v)))
            written += len(ch)
            reqs += _runs_req(sid, 0, c, ch)
    if convert and backup:
        sh.ensure_sheet(FORMULA_BACKUP_SHEET, FORMULA_BACKUP_HEADERS)
        sh.append(FORMULA_BACKUP_SHEET, backup)
    sh.batch_update(reqs)
    return {"written": written, "formulas": nform, "skipped": skipped}


def _try_lock(seconds=120):
    return db.execute("update sync_lock set until = now() + make_interval(secs => %s) where id=1 and until < now()",
                      (seconds,)) == 1


def _unlock():
    db.execute("update sync_lock set until = now() - interval '1 minute' where id=1")


def apply_removed_log(sh, pl):
    """ประวัติพนักงานที่ออก -> ชีต "พนักงานที่ลบออก" (แถวในชีตข้อมูลคนเก็บไว้ ใส่วันออกงาน/สถานะแทน)"""
    sh.ensure_sheet(config.REMOVED_SHEET, config.REMOVED_HEADERS)
    sh.append(config.REMOVED_SHEET, [pl["row"]])


MASTER_OPS = ("master_update", "master_add", "master_delete")


def flush(time_budget=40, sh=None):
    """ส่งงานค้างไปชีตตามลำดับ หยุดเมื่อเจอข้อผิดพลาด (เพื่อไม่ให้ลำดับสลับ)"""
    if not config.sheets_enabled() and sh is None:
        return {"ok": False, "busy": False, "done": 0, "error": "ยังไม่ได้ตั้งค่าการเชื่อมต่อ Google Sheet"}
    if not _try_lock():
        return {"ok": True, "busy": True, "done": 0, "error": ""}
    start, done, err, did_master = time.time(), 0, "", False
    try:
        sh = sh or Sheets()
        while time.time() - start < time_budget:
            items = db.query("select * from sync_queue where done_at is null order by id limit 200")
            if not items:
                break
            first = items[0]
            batch = [first]
            if first["op"] in ("log", "grid"):   # รวมงานบันทึกรายวันที่ติดกัน (ชนิดเดียวกัน) ส่งทีเดียว
                n = len(first["payload"]["keys"])
                for it in items[1:]:
                    n += len(it["payload"].get("keys", []))
                    if it["op"] != first["op"] or it["payload"].get("kind") != first["payload"].get("kind") or n > 6000:
                        break
                    batch.append(it)
            ids = [it["id"] for it in batch]
            try:
                if first["op"] == "log":
                    keys = [tuple(k) for it in batch for k in it["payload"]["keys"]]
                    apply_log(sh, first["payload"]["kind"], keys)
                elif first["op"] == "grid":
                    from .grid import apply_grid
                    apply_grid(sh, [tuple(k) for it in batch for k in it["payload"]["keys"]])
                elif first["op"] == "ratio":
                    apply_ratio(sh)
                elif first["op"] == "master_update":
                    apply_master_update(sh, first["payload"])
                elif first["op"] == "master_add":
                    apply_master_add(sh, first["payload"])
                    sh.meta(refresh=True)
                elif first["op"] == "master_delete":
                    apply_master_delete(sh, first["payload"])
                    sh.meta(refresh=True)
                elif first["op"] == "removed_log":
                    apply_removed_log(sh, first["payload"])
                else:
                    raise SyncConflict("ไม่รู้จักงาน: " + first["op"])
            except (SheetsError, SyncConflict, Exception) as e:  # noqa: BLE001
                err = str(e) or e.__class__.__name__
                if first["op"] == "grid" and (first.get("tries") or 0) >= 2:
                    # ตารางรายวันเป็นงานเสริม ลองแล้ว 3 ครั้งไม่ผ่าน ข้ามไป ไม่ให้บันทึกอื่นค้าง
                    db.execute("update sync_queue set done_at=now(), tries = tries + 1, last_error=%s "
                               "where id = any(%s)", ("ตารางรายวัน: " + err + " (ข้าม)", ids))
                    err = ""
                    continue
                db.execute("update sync_queue set tries = tries + 1, last_error=%s where id = any(%s)", (err, ids))
                break
            db.execute("update sync_queue set done_at=now(), last_error=null where id = any(%s)", (ids,))
            done += len(batch)
            did_master = did_master or first["op"] in MASTER_OPS
        # หลังแก้ข้อมูลคน/รถในชีตแล้ว ดึงกลับมาเพื่อให้ค่าที่เป็นสูตรในชีตอัปเดตด้วย
        if did_master and not err:
            left = db.one("select count(*) as n from sync_queue where done_at is null and op = any(%s)",
                          (list(MASTER_OPS),))["n"]
            if not left:
                try:   # ชีตไม่มีสูตรแล้ว: อัปเดต เบอร์รถ / พขร. / ประเภทรถ / หัวหน้างาน / จำนวนคน ให้ตรงกับหน้า พขร.ประจำรถ
                    refresh_derived(sh)
                except Exception as e:  # noqa: BLE001
                    err = "ส่งไปชีตแล้ว แต่อัปเดตค่า เบอร์รถ/พขร./หัวหน้างาน/จำนวนคน ไม่สำเร็จ: " + str(e)
                try:
                    import_masters(sh)
                except Exception as e:  # noqa: BLE001
                    err = err or "ส่งไปชีตแล้ว แต่ดึงข้อมูลคน/รถกลับไม่สำเร็จ: " + str(e)
    finally:
        _unlock()
    return {"ok": not err, "busy": False, "done": done, "error": err}


def refresh_and_import(sh=None, convert=False):
    """ปุ่ม "อัปเดตค่าในชีต" / cron เที่ยงคืน / เปลี่ยนเป็นค่า (convert): คำนวณค่าแทนสูตรแล้วเขียนลงชีต แล้วดึงรายชื่อกลับ
    (กรณีมีคนแก้หน้า พขร.ประจำรถ หรือ ข้อมูลรถ ในชีตโดยตรง)"""
    if db.one("select count(*) as n from sync_queue where done_at is null and op = any(%s)", (list(MASTER_OPS),))["n"]:
        raise AppError('ยังมีการแก้รายชื่อที่ยังไม่ได้ส่งไปชีต กด "ส่งไปชีตตอนนี้" ก่อน')
    if not _try_lock():
        raise AppError("มีการส่งข้อมูลไปชีตอยู่ ลองใหม่อีกครั้งในอีกสักครู่")
    try:
        sh = sh or Sheets()
        r = refresh_derived(sh, convert=convert)
        import_masters(sh)   # ดึงทุกครั้ง: ชื่อ/รหัส SAP/เบอร์โทร ที่แก้ในชีตโดยตรงต้องเข้ามาด้วย ไม่ใช่แค่ช่องที่คำนวณ
        return r
    finally:
        _unlock()


MASTER_PULL_AGE = 600   # วินาที: รายชื่อในเว็บเก่ากว่านี้ = ดึงจากชีตใหม่ (ตอนหน้าเว็บเรียก /api/sync)


def _masters_fp():
    """ลายนิ้วมือของรายชื่อคน/รถ/พขร.ประจำรถ ในเว็บ (ใช้ดูว่าดึงจากชีตแล้วมีอะไรเปลี่ยนไหม)"""
    return db.one("select md5(coalesce(string_agg(kind || ':' || row_no || ':' || key || ':' || cells::text, '|' "
                  "order by kind, row_no), '')) as h from master_rows")["h"]


def pull_masters_if_stale(max_age=MASTER_PULL_AGE, sh=None):
    """ดึงรายชื่อคน / รถ / พขร.ประจำรถ จากชีตให้เอง เมื่อดึงครั้งล่าสุดนานเกิน max_age วินาที
    (Got 2026-12-23: แก้ชื่อ/รหัส SAP ในชีตโดยตรงแล้วเว็บไม่เปลี่ยน)
    ข้าม (ไม่แตะอะไร) เมื่อ: ยังไม่เคยดึงจากชีต / ยังมีการแก้รายชื่อในเว็บที่ยังไม่ได้ส่งไปชีต / มีงานอื่นกำลังส่งอยู่
    -> {"pulled": bool, "changed": bool}"""
    out = {"pulled": False, "changed": False}
    if not config.sheets_enabled():
        return out
    q = "select count(*) as n, extract(epoch from now() - min(synced_at)) as age from master_meta"
    m = db.one(q)
    if not m["n"] or m["age"] is None or m["age"] < max_age:
        return out
    if db.one("select count(*) as n from sync_queue where done_at is null and op = any(%s)", (list(MASTER_OPS),))["n"]:
        return out   # ดึงทับตอนนี้ = ที่แก้ในเว็บแต่ยังไม่ถึงชีตจะหาย -> รอส่งให้ครบก่อน
    if not _try_lock():
        return out
    try:
        m = db.one(q)   # อีกหน้าอาจเพิ่งดึงไปตอนรอล็อก
        if m["age"] is None or m["age"] < max_age:
            return out
        before = _masters_fp()
        sh = sh or Sheets()
        try:   # เติม ประเภทรถ/เบอร์รถ/พขร./หัวหน้างาน/จำนวนคน ให้ตรงกับหน้า พขร.ประจำรถ ก่อน (เหมือน cron ตี 1)
            refresh_derived(sh)
        except Exception:  # noqa: BLE001
            traceback.print_exc()
        import_masters(sh)
        out.update(pulled=True, changed=_masters_fp() != before)
        return out
    finally:
        _unlock()


# ===================== เรียงแถวในชีตตามที่เรียงในเว็บ (Got 2026-12-25) =====================
SORT_KINDS = ("people", "vehicles")
SORT_KEEP_DAYS = 7      # ปุ่ม "คืนลำดับเดิม" ใช้ได้กี่วันหลังเรียง
SORT_WAIT = 20          # วินาทีที่รอ เมื่อมีงานอื่นกำลังส่งไปชีต


def _pending_master():
    return db.one("select count(*) as n from sync_queue where done_at is null and op = any(%s)", (list(MASTER_OPS),))["n"]


def _filter_req(f):
    """ตัวกรองของชีต -> คำสั่งใส่กลับ (ไม่ใส่ sortSpecs กลับ เพราะ Google จะเรียงแถวตามนั้นอีกรอบ)"""
    specs = [x for x in f.get("filterSpecs") or [] if x.get("filterCriteria")]
    return {"setBasicFilter": {"filter": {"range": f["range"], **({"filterSpecs": specs} if specs else {})}}}


def _sort_sheet(sh, kind, want):
    """เรียงแถวข้อมูลในชีตให้ key เรียงตาม want: ย้ายทั้งแถว (ค่า สี โน้ต ไปด้วยกัน) แถวเหนือ/ใต้ข้อมูลไม่ขยับ
    วิธี: เพิ่มคอลัมน์ชั่วคราวท้ายชีต ใส่ลำดับ > สั่ง Google เรียงทั้งแถว > ลบคอลัมน์ชั่วคราว ในคำสั่งเดียว (ไม่ผ่าน = ชีตไม่เปลี่ยนเลย)
    -> (ลำดับเดิม, ลำดับใหม่, เปลี่ยนไหม) ลำดับ = รายการ key"""
    p, title, hrow, _, cfg = live_master(sh, kind)
    sid, n = p["sheetId"], cfg["LAST_COL"]
    extra = sh.sheet_extra(sid)
    rng = f"A{hrow + 1}:{col_letter(max(extra['cols'], n))}"
    disp, form = sh.get(title, rng, "FORMATTED_VALUE"), sh.get(title, rng, "FORMULA")
    kc = (cfg["COL"]["NAME"] if kind == "people" else cfg["COL"]["VNO"]) - 1
    keys = []
    for d in disp:
        d = [str_(x) for x in pad(d, n)]
        ok = d[kc] and (kind != "vehicles" or is_vehicle_row(cfg, d))
        keys.append(row_key(kind, cfg, d) if ok else None)
    while keys and keys[-1] is None:   # แถวว่าง / แถวสรุปใต้ข้อมูล ไม่ขยับ
        keys.pop()
    old = [k for k in keys if k is not None]
    if any(_is_f(x) and (ARRAY_FN.search(x) or x.startswith("={")) for r in form[:len(keys)] for x in r):
        raise AppError(f'ชีต "{title}" มีสูตรแบบหลายช่อง (ARRAYFORMULA) อยู่ในแถวข้อมูล เรียงแล้วค่าจะเพี้ยน จึงยังไม่เรียง')
    r0, r1 = hrow, hrow + len(keys)   # แถวข้อมูล (เริ่ม 0, ไม่รวมตัวท้าย)
    if any(m.get("startRowIndex", 0) < r1 and m.get("endRowIndex", r1) > r0 for m in extra["merges"]):
        raise AppError(f'ชีต "{title}" มีช่องที่ผสานกัน (merge) อยู่ในแถวข้อมูล Google เรียงให้ไม่ได้ ยกเลิกการผสานช่องก่อน')
    slot = {}
    for i, k in enumerate(want):
        slot.setdefault(k, []).append(i)
    rank = []
    for i, k in enumerate(keys):
        if k is None:
            rank.append((2, i))               # แถวว่างกลางตาราง ไปอยู่ท้ายสุด
        elif slot.get(k):
            rank.append((1, slot[k].pop(0)))
        else:
            rank.append((0, i))               # เพิ่งเพิ่มในชีต หน้าเว็บยังไม่เห็น: ไว้บนสุด (เหมือนเพิ่มคนใหม่)
    order = sorted(range(len(keys)), key=rank.__getitem__)
    new = [keys[i] for i in order if keys[i] is not None]
    if order == list(range(len(keys))):
        return old, new, False
    pos = {i: x + 1 for x, i in enumerate(order)}
    w = sh.sheet_extra(sid)["cols"]           # อ่านซ้ำก่อนเขียน เผื่อมีคนเพิ่งเพิ่มคอลัมน์
    f = extra["filter"]
    if f and not any(x.get("filterCriteria") for x in f.get("filterSpecs") or []):
        f = None                              # มีตัวกรองแต่ไม่ได้ซ่อนแถวไหน ไม่ต้องยุ่ง
    reqs = [{"appendDimension": {"sheetId": sid, "dimension": "COLUMNS", "length": 1}}]
    if f:                                     # แถวที่ถูกกรองซ่อนไว้ต้องถูกเรียงด้วย: เอาตัวกรองออกก่อน แล้วใส่กลับ
        reqs.append({"clearBasicFilter": {"sheetId": sid}})
    reqs += [
        {"updateCells": {"range": {"sheetId": sid, "startRowIndex": r0, "endRowIndex": r1,
                                   "startColumnIndex": w, "endColumnIndex": w + 1},
                         "rows": [{"values": [{"userEnteredValue": {"numberValue": pos[i]}}]} for i in range(len(keys))],
                         "fields": "userEnteredValue"}},
        {"sortRange": {"range": {"sheetId": sid, "startRowIndex": r0, "endRowIndex": r1,
                                 "startColumnIndex": 0, "endColumnIndex": w + 1},
                       "sortSpecs": [{"dimensionIndex": w, "sortOrder": "ASCENDING"}]}},
        {"deleteDimension": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": w, "endIndex": w + 1}}}]
    if f:
        reqs.append(_filter_req(f))
    sh.batch_update(reqs)
    return old, new, True


def sort_prev():
    """ลำดับก่อนเรียงครั้งล่าสุดที่ยังคืนได้ -> {kind: {"at", "by", "label"}}"""
    lim = (date.fromisoformat(now_()[:10]) - timedelta(days=SORT_KEEP_DAYS)).isoformat()
    return {r["k"][5:]: {"at": r["at"][:16], "by": r["by"], "label": (r["info"] or {}).get("label", "")}
            for r in db.query("select k, at, by, info from tms_store where k = any(%s) and at >= %s",
                              (["sort_" + k for k in SORT_KINDS], lim))}


def sort_master(user, kind, keys=None, layout=None, c=None, direction=1, sh=None):
    """เรียงแถวในชีตข้อมูลคน / ข้อมูลรถ ตามลำดับที่เรียงในเว็บ แล้วดึงกลับมา (เลขแถวในเว็บ = ในชีต)
    keys = รายการ key ทั้งตารางตามลำดับที่ต้องการ · None = คืนลำดับก่อนเรียงครั้งล่าสุด"""
    if kind not in SORT_KINDS:
        raise AppError("เรียงในชีตได้เฉพาะ ข้อมูลคน / ข้อมูลรถ")
    if sh is None and not config.sheets_enabled():
        raise AppError("ยังไม่ได้ตั้งค่าการเชื่อมต่อ Google Sheet")
    _, meta = master_cfg(kind)
    if not meta:
        raise AppError("ยังไม่ได้ดึงข้อมูลจากชีต")
    check_layout_sig(meta, layout)
    undo = keys is None
    if undo:
        r = db.one("select data from tms_store where k=%s", ("sort_" + kind,)) if kind in sort_prev() else None
        if not r:
            raise AppError("ไม่มีลำดับเดิมให้คืนแล้ว")
        keys, label = r["data"]["keys"], "คืนลำดับเดิม"
    else:
        if not isinstance(keys, list) or not 0 < len(keys) <= 5000 or not all(isinstance(k, str) for k in keys):
            raise AppError("ข้อมูลลำดับไม่ถูกต้อง กรุณากดโหลดใหม่แล้วลองอีกครั้ง")
        hdr = meta["headers"]
        name = str_(hdr[c]) if isinstance(c, int) and 0 <= c < len(hdr) else ""
        label = f"{name or 'ลำดับในเว็บ'} {'มากไปน้อย' if direction == -1 else 'น้อยไปมาก'}"
    sh = sh or Sheets()
    if _pending_master():   # ที่แก้ในเว็บแต่ยังไม่ถึงชีต ต้องส่งก่อน ไม่งั้นดึงกลับมาแล้วของที่แก้หาย
        flush(time_budget=20, sh=sh)
    t = time.time()
    while not _try_lock():
        if time.time() - t > SORT_WAIT:
            raise AppError("มีการส่งข้อมูลไปชีตอยู่ ลองเรียงอีกครั้งในอีกสักครู่")
        time.sleep(1)
    try:
        if _pending_master():
            raise AppError("ยังมีการแก้รายชื่อที่ยังส่งไปชีตไม่เสร็จ (ดูป้าย Sheet มุมขวาบน) จึงยังไม่เรียง")
        old, new, moved = _sort_sheet(sh, kind, keys)
        if moved:
            at = now_()
            with db.transaction():
                if undo:
                    db.execute("delete from tms_store where k=%s", ("sort_" + kind,))
                else:
                    db.execute("insert into tms_store (k, at, by, info, data) values (%s,%s,%s,%s,%s) on conflict (k) "
                               "do update set at=excluded.at, by=excluded.by, info=excluded.info, data=excluded.data",
                               ("sort_" + kind, at, user, Jsonb({"label": label}), Jsonb({"keys": old})))
                db.execute("insert into audit_log (at, by, sheet, row_no, col, header, old, new) "
                           "values (%s,%s,%s,null,%s,%s,%s,%s)", (at, user, meta["sheet_name"], "แถว", "(เรียงแถว)", "", label))
            try:
                _append_audit(sh, [[at, user, meta["sheet_name"], "", "แถว", "(เรียงแถว)", "", label]])
            except Exception:  # noqa: BLE001
                traceback.print_exc()   # ประวัติลงชีตไม่ได้ ไม่ถือว่าเรียงไม่สำเร็จ
        elif undo:
            db.execute("delete from tms_store where k=%s", ("sort_" + kind,))
        import_masters(sh)
    finally:
        _unlock()
    out = {k: read_master(k) for k in ("people", "vehicles", "assign")}
    got = [r["key"] for r in out[kind]["rows"]]
    return {**out, "changed": moved, "n": len(new), "label": label, "sortPrev": sort_prev(),
            "warn": "" if got == new else "เรียงแล้ว แต่ลำดับในชีตไม่ตรงกับในเว็บทั้งหมด (อาจมีคนแก้ชีตพร้อมกัน) ลองเรียงอีกครั้ง"}


def skip_first():
    """ข้ามงานที่ติดอยู่ลำดับแรก (ใช้เมื่อชีตถูกแก้จนส่งไม่ได้)"""
    r = db.one("select id from sync_queue where done_at is null order by id limit 1")
    if r:
        db.execute("update sync_queue set done_at=now(), last_error=coalesce(last_error,'') || ' (ข้ามโดยผู้ดูแล)' "
                   "where id=%s", (r["id"],))
    return bool(r)
