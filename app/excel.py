"""สร้างไฟล์ Excel (.xlsx) จากข้อมูลใน Supabase"""
import io

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from . import config, db
from .service import read_master, validate_date

HEAD_FILL = PatternFill("solid", fgColor="E7E7E7")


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
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
