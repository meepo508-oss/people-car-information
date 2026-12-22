"""สร้างไฟล์ Excel (.xlsx) จากข้อมูลใน Supabase"""
import io
import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import config, db
from .service import AppError, read_master, validate_date

HEAD_FILL = PatternFill("solid", fgColor="E7E7E7")
MARK_FILL = {"bad": PatternFill("solid", fgColor="F8D7DA"), "warn": PatternFill("solid", fgColor="FFF3CD")}
NUM_RE = re.compile(r"^-?(0|[1-9]\d{0,14})(\.\d+)?$")   # ตัวเลขล้วน (ไม่แปลงเลขที่ขึ้นต้นด้วย 0 เช่น เบอร์โทร)


def _sheet(wb, title, headers, rows):
    ws = wb.create_sheet(title[:31])
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = HEAD_FILL
    for r in rows:
        ws.append(list(r))
    ws.freeze_panes = "A2"
    for i, h in enumerate(headers, 1):
        width = max([len(str(h))] + [len(str(r[i - 1])) for r in rows[:300] if i - 1 < len(r)] + [6])
        ws.column_dimensions[get_column_letter(i)].width = min(width + 2, 40)
    return ws


def build_xlsx(frm, to):
    validate_date(frm)
    validate_date(to)
    wb = Workbook()
    wb.remove(wb.active)
    for kind in ("people", "vehicles"):
        m = read_master(kind)
        _sheet(wb, m["sheetName"], ["แถวในชีต"] + m["headers"], [[r["row"]] + r["cells"] for r in m["rows"]])
    att = db.query("select date, key, name, vno, status, note, by, at from attendance "
                   "where date between %s and %s order by date, key", (frm, to))
    _sheet(wb, config.ATTENDANCE_SHEET, config.ATTENDANCE_HEADERS, [list(r.values()) for r in att])
    veh = db.query("select date, key, head, status, note, tail, tstatus, tnote, by, at from vehicle_log "
                   "where date between %s and %s order by date, key", (frm, to))
    for r in veh:
        r["status"], r["tstatus"] = config.vst(r["status"]), config.vst(r["tstatus"])
    _sheet(wb, config.VEHICLE_LOG_SHEET, config.VEHICLE_LOG_HEADERS, [list(r.values()) for r in veh])
    ratio = db.query("select type, target, by, at from ratio_targets order by ord, type")
    _sheet(wb, config.RATIO_SHEET, config.RATIO_HEADERS,
           [[r["type"], "" if r["target"] is None else r["target"], r["by"], r["at"]] for r in ratio])
    audit = db.query("select at, by, sheet, row_no, col, header, old, new from audit_log order by id")
    _sheet(wb, config.AUDIT_SHEET, config.AUDIT_HEADERS, [list(r.values()) for r in audit])
    removed = db.query("select at, by, code, name, vno, reason, note, row_data from people_removed order by id")
    _sheet(wb, config.REMOVED_SHEET, config.REMOVED_HEADERS, [list(r.values()) for r in removed])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _cell(v):
    if v is None:
        return ""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v
    v = str(v)
    if NUM_RE.match(v):
        return float(v) if "." in v else int(v)
    return v


HEX_RE = re.compile(r"^#?([0-9A-Fa-f]{6})$")


def _hex(v):
    m = HEX_RE.match(str(v or ""))
    return m[1].upper() if m else None


def build_table_xlsx(title, heads, rows, marks=None, freeze_cols=0, fills=None, bold=None, center_from=None):
    """ตารางที่เห็นบนหน้าเว็บ (หลังกรอง/เรียงแล้ว) เป็นไฟล์ Excel 1 แผ่น
    marks = [[แถว, คอลัมน์, "bad"|"warn"], ...] นับจาก 0 ไม่รวมแถวหัวตาราง (ระบายสีบัตรหมดอายุ / ใกล้หมด)
    fills = [[แถว, คอลัมน์, "#พื้น", "#ตัวอักษร"], ...] สีช่องแบบบนหน้าเว็บ (เช่น สถานะวันทำงาน)
    bold = [แถว, ...] แถวตัวหนา (เช่น แถวสรุป) · center_from = คอลัมน์แรกที่จัดกึ่งกลาง (ช่องวันที่)"""
    if not isinstance(heads, list) or not heads or len(heads) > 300 or not isinstance(rows, list) or len(rows) > 20000:
        raise AppError("ข้อมูลตารางไม่ถูกต้อง")
    if any(not isinstance(r, list) or len(r) > len(heads) for r in rows):
        raise AppError("ข้อมูลตารางไม่ถูกต้อง")
    wb = Workbook()
    wb.remove(wb.active)
    name = re.sub(r"[\[\]:*?/\\]", " ", str(title or "ข้อมูล")).strip() or "ข้อมูล"
    ws = _sheet(wb, name, [str(h) for h in heads], [[_cell(v) for v in r] for r in rows])
    for m in marks or []:
        try:
            r, c, kind = int(m[0]), int(m[1]), str(m[2])
        except (TypeError, ValueError, IndexError):
            continue
        if 0 <= r < len(rows) and 0 <= c < len(heads) and kind in MARK_FILL:
            ws.cell(row=r + 2, column=c + 1).fill = MARK_FILL[kind]
    if isinstance(fills, list) and len(fills) <= 200000:
        cache = {}
        for f in fills:
            try:
                r, c = int(f[0]), int(f[1])
            except (TypeError, ValueError, IndexError):
                continue
            bg, fg = _hex(f[2] if len(f) > 2 else None), _hex(f[3] if len(f) > 3 else None)
            if not (0 <= r < len(rows) and 0 <= c < len(heads)) or not bg:
                continue
            if (bg, fg) not in cache:
                cache[(bg, fg)] = (PatternFill("solid", fgColor=bg), Font(bold=True, color=fg or "000000"))
            cell = ws.cell(row=r + 2, column=c + 1)
            cell.fill, cell.font = cache[(bg, fg)]
    for r in bold if isinstance(bold, list) else []:
        if isinstance(r, int) and 0 <= r < len(rows):
            for c in ws[r + 2]:
                if not c.font.bold:
                    c.font = Font(bold=True, color=c.font.color)
    if isinstance(center_from, int) and 0 <= center_from < len(heads):
        mid = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col in ws.iter_cols(min_col=center_from + 1, max_col=len(heads)):
            ws.column_dimensions[col[0].column_letter].width = 7
            for c in col:
                c.alignment = mid
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(heads))}{len(rows) + 1}"
    ws.freeze_panes = ws.cell(row=2, column=1 + max(0, min(int(freeze_cols or 0), len(heads) - 1)))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
