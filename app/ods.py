"""อ่านไฟล์ .ods (LibreOffice / OpenOffice Calc) แล้วแปลงเป็น .xlsx ในหน่วยความจำ
ให้ตัวอ่านไฟล์เดิมทุกตัว (ZOILE / ตารางปั๊ม / ตารางงานโอน) ใช้ได้เลยโดยไม่ต้องแก้

Got 2026-12-22 ส่งตารางงานโอนมาเป็น "Untitled 1.ods" -> รับทั้ง .xlsx และ .ods
ใช้แค่ไลบรารีมาตรฐาน (zipfile + xml) ไม่ต้องติดตั้งเพิ่ม / กันไฟล์ใหญ่ผิดปกติและ XML ที่มี DOCTYPE"""
import io
import re
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, time as dtime

from .service import AppError

ODS_MIME = b"application/vnd.oasis.opendocument.spreadsheet"
MAX_XML = 40 * 1024 * 1024      # content.xml ที่แตกแล้วใหญ่สุด (ไฟล์งานปกติไม่ถึง 1 MB)
MAX_ROWS = 20000
MAX_COLS = 200
T = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
O = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
TX = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"


def is_ods(raw):
    """ไฟล์ .ods = zip ที่ไฟล์แรกชื่อ mimetype และเป็นสเปรดชีต OpenDocument"""
    if not raw[:2] == b"PK":
        return False
    try:
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            return "mimetype" in z.namelist() and z.read("mimetype").strip() == ODS_MIME
    except (zipfile.BadZipFile, KeyError, OSError):
        return False


def _text(cell):
    """ข้อความในเซลล์ (หลายบรรทัด = ขึ้นบรรทัดใหม่, <text:s/> = เว้นวรรค, <text:tab/> = แท็บ)"""
    lines = []
    for p in cell.iter():
        if p.tag in (TX + "p", TX + "h"):
            out = []

            def walk(e):
                if e.text:
                    out.append(e.text)
                for c in e:
                    if c.tag == TX + "s":
                        out.append(" " * int(c.get(TX + "c", "1") or 1))
                    elif c.tag == TX + "tab":
                        out.append("\t")
                    elif c.tag == TX + "line-break":
                        out.append("\n")
                    else:
                        walk(c)
                    if c.tail:
                        out.append(c.tail)
            walk(p)
            lines.append("".join(out))
    return "\n".join(lines)


def _value(cell):
    vt = cell.get(O + "value-type")
    if vt in ("float", "percentage", "currency"):
        try:
            v = float(cell.get(O + "value"))
            return int(v) if v.is_integer() and abs(v) < 1e15 else v
        except (TypeError, ValueError):
            return _text(cell) or None
    if vt == "date":
        s = cell.get(O + "date-value") or ""
        try:
            return datetime.fromisoformat(s[:19]) if "T" in s else datetime.fromisoformat(s[:10])
        except ValueError:
            return _text(cell) or None
    if vt == "time":                       # PT09H30M00S
        m = re.match(r"^PT(\d+)H(\d+)M(\d+)", cell.get(O + "time-value") or "")
        if m and int(m[1]) < 24:
            return dtime(int(m[1]), int(m[2]), min(int(m[3]), 59))
        return _text(cell) or None
    if vt == "boolean":
        return (cell.get(O + "boolean-value") or "").lower() == "true"
    t = _text(cell)
    return t if t != "" else None


def ods_sheets(raw):
    """ไฟล์ .ods -> [(ชื่อแท็บ, แถว)] แถว = list ของค่า (ตัวเลข / datetime / time / ข้อความ / None)"""
    try:
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            info = z.getinfo("content.xml")
            if info.file_size > MAX_XML:
                raise AppError("ไฟล์ .ods ใหญ่ผิดปกติ — บันทึกเป็น .xlsx แล้วอัพใหม่")
            xml = z.read("content.xml")
    except (zipfile.BadZipFile, KeyError, OSError):
        raise AppError("ไฟล์ .ods เสียหรืออ่านไม่ได้ — บันทึกเป็น .xlsx แล้วอัพใหม่")
    if b"<!DOCTYPE" in xml[:4096].upper() or b"<!ENTITY" in xml.upper():
        raise AppError("ไฟล์ .ods มีรูปแบบที่ไม่รองรับ — บันทึกเป็น .xlsx แล้วอัพใหม่")
    try:
        root = ET.fromstring(xml)
    except ET.ParseError:
        raise AppError("ไฟล์ .ods เสียหรืออ่านไม่ได้ — บันทึกเป็น .xlsx แล้วอัพใหม่")
    out = []
    for tbl in root.iter(T + "table"):
        rows, pending = [], 0          # pending = แถวว่างที่ยังไม่ต้องใส่ (ใส่เมื่อมีแถวมีข้อมูลตามมา)
        for r in tbl.iter(T + "table-row"):
            rep = max(1, int(r.get(T + "number-rows-repeated", "1") or 1))
            vals = []
            for c in r:
                if c.tag not in (T + "table-cell", T + "covered-table-cell"):
                    continue
                n = max(1, int(c.get(T + "number-columns-repeated", "1") or 1))
                v = _value(c) if c.tag == T + "table-cell" else None
                vals.extend([v] * min(n, max(0, MAX_COLS - len(vals))))
                if len(vals) >= MAX_COLS:
                    break
            while vals and vals[-1] in (None, ""):
                vals.pop()
            if not vals:
                pending += rep
                continue
            rows.extend([[] for _ in range(min(pending, MAX_ROWS - len(rows)))])
            pending = 0
            rows.extend([list(vals) for _ in range(min(rep, MAX_ROWS - len(rows)))])
            if len(rows) >= MAX_ROWS:
                break
        out.append((tbl.get(T + "name") or f"Sheet{len(out) + 1}", rows))
    if not out:
        raise AppError("ไฟล์ .ods ไม่มีแผ่นงาน")
    return out


def ods_to_xlsx(raw):
    """ไฟล์ .ods -> ไฟล์ .xlsx (bytes) ค่าเหมือนเดิม (ไม่เอาสี / สูตร) ให้ตัวอ่าน .xlsx เดิมใช้ต่อได้"""
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    used = set()
    for name, rows in ods_sheets(raw):
        title = re.sub(r"[\[\]:*?/\\]", "_", name)[:31] or "Sheet"
        base, i = title, 2
        while title.lower() in used:
            title = f"{base[:28]}_{i}"
            i += 1
        used.add(title.lower())
        ws = wb.create_sheet(title)
        for r in rows:
            ws.append([v if not isinstance(v, str) else v[:32000] for v in r] if r else [None])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
