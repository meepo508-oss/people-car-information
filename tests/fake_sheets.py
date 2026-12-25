"""Google Sheet จำลองในหน่วยความจำ สำหรับทดสอบ sync.py โดยไม่ต้องต่ออินเทอร์เน็ต"""
import re
from datetime import date, timedelta

from app.sheets import Sheets

EPOCH = date(1899, 12, 30)


def col_index(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1


def parse_a1(a1):
    m = re.match(r"^'((?:[^']|'')*)'(?:!(.*))?$", a1)
    title = m.group(1).replace("''", "'")
    rng = m.group(2) or ""
    parts = rng.split(":") if rng else ["A1"]

    def cell(p):
        mm = re.match(r"^([A-Z]*)(\d*)$", p)
        return (col_index(mm.group(1)) if mm.group(1) else None, int(mm.group(2)) - 1 if mm.group(2) else None)
    c1, r1 = cell(parts[0])
    c2, r2 = cell(parts[1]) if len(parts) > 1 else (c1, r1)
    return title, (r1 or 0), r2, (c1 or 0), c2


class FakeSheet:
    def __init__(self, sid, title, rows=None):
        self.sid, self.title = sid, title
        self.rows = []      # list of list of cell dicts
        self.cols = 26
        for r in rows or []:
            self.rows.append([self.mk(v) for v in r])
        self.row_count = max(len(self.rows), 2)
        self.merges, self.filter = [], None

    @staticmethod
    def mk(v, raw=False):
        if isinstance(v, dict):
            return v
        if v is None or v == "":
            return {}
        if isinstance(v, str) and v.startswith("=") and not raw:
            return {"userEnteredValue": {"formulaValue": v}}
        if isinstance(v, (int, float)):
            return {"userEnteredValue": {"numberValue": v}}
        return {"userEnteredValue": {"stringValue": v}}

    def cell(self, r, c):
        if r < len(self.rows) and c < len(self.rows[r]):
            return self.rows[r][c]
        return {}

    def set(self, r, c, cell):
        while len(self.rows) <= r:
            self.rows.append([])
        row = self.rows[r]
        while len(row) <= c:
            row.append({})
        row[c] = cell
        self.row_count = max(self.row_count, len(self.rows))

    def last_row(self):
        for i in range(len(self.rows) - 1, -1, -1):
            if any(c.get("userEnteredValue") for c in self.rows[i]):
                return i + 1
        return 0


def render(cell, mode):
    uev = cell.get("userEnteredValue") or {}
    if "formulaValue" in uev:   # "_disp" = ผลของสูตร (จำลอง) ถ้าไม่ระบุ = "(calc)"
        return uev["formulaValue"] if mode == "FORMULA" else cell.get("_disp", "(calc)")
    if not uev and "_disp" in cell:   # ช่องที่ได้ค่ามาจาก ARRAYFORMULA ด้านบน (ไม่มีค่าของตัวเอง)
        return cell["_disp"]
    if "stringValue" in uev:
        return uev["stringValue"]
    if "numberValue" in uev:
        v = uev["numberValue"]
        if mode == "FORMATTED_VALUE":
            nf = (cell.get("userEnteredFormat") or {}).get("numberFormat") or {}
            if nf.get("type") == "DATE":
                d = EPOCH + timedelta(days=int(v))
                return f"{d.day:02d}/{d.month:02d}/{d.year}"
            return str(int(v)) if float(v).is_integer() else str(v)
        return int(v) if float(v).is_integer() else v
    return ""


class FakeSheets(Sheets):
    def __init__(self, sheets):
        self.id = "fake"
        self.s = None
        self._meta = None
        self.book = {s.title: s for s in sheets}
        self.calls = []

    def meta(self, refresh=False):
        return {"sheets": [{"properties": {"sheetId": s.sid, "title": s.title,
                                           "gridProperties": {"rowCount": s.row_count, "columnCount": s.cols}}}
                           for s in self.book.values()]}

    def sheet_extra(self, gid):
        s = self._by_sid(gid)
        return {"cols": s.cols, "merges": s.merges, "filter": s.filter}

    def _by_sid(self, sid):
        return next(s for s in self.book.values() if s.sid == sid)

    def get(self, title, rng, render_mode="FORMATTED_VALUE"):
        self.calls.append(("get", title, rng))
        sh = self.book[title]
        _, r1, r2, c1, c2 = parse_a1(self.a1(title, rng))
        r2 = sh.last_row() - 1 if r2 is None else r2
        c2 = sh.cols - 1 if c2 is None else c2
        out = []
        for r in range(r1, r2 + 1):
            out.append([render(sh.cell(r, c), render_mode) for c in range(c1, c2 + 1)])
        # API ตัดค่าว่างท้ายแถว/แถวว่างท้ายตาราง
        out = [self._rstrip(x) for x in out]
        while out and not out[-1]:
            out.pop()
        return out

    @staticmethod
    def _rstrip(row):
        row = list(row)
        while row and row[-1] == "":
            row.pop()
        return row

    def update_values(self, data, raw=True):
        for a1, vals in data:
            title, r1, _, c1, _ = parse_a1(a1)
            sh = self.book[title]
            for i, row in enumerate(vals):
                for j, v in enumerate(row):
                    sh.set(r1 + i, c1 + j, FakeSheet.mk(v, raw) if not isinstance(v, str) or v else {})

    def append(self, title, rows):
        sh = self.book[title]
        start = sh.last_row()
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                sh.set(start + i, j, FakeSheet.mk(v, True) if v != "" else {})  # RAW like the real API

    def clear(self, title, rng):
        sh = self.book[title]
        _, r1, r2, c1, c2 = parse_a1(self.a1(title, rng))
        r2 = len(sh.rows) - 1 if r2 is None else r2
        c2 = sh.cols - 1 if c2 is None else c2
        for r in range(r1, min(r2, len(sh.rows) - 1) + 1):
            for c in range(c1, c2 + 1):
                if c < len(sh.rows[r]):
                    sh.rows[r][c] = {}

    def batch_get(self, ranges, render="FORMATTED_VALUE"):
        out = []
        for a1 in ranges:
            t, rng = a1.rsplit("!", 1)
            out.append(self.get(t.strip("'").replace("''", "'"), rng, render))
        return out

    def cell_validation(self, title, a1cell):
        return getattr(self, "validation", None)

    def grid_row(self, title, row, last_col):
        sh = self.book[title]
        out = []
        for c in range(last_col):
            cell = dict(sh.cell(row - 1, c))
            if cell.get("userEnteredValue"):
                cell["formattedValue"] = render(cell, "FORMATTED_VALUE")
                uev = cell["userEnteredValue"]
                if "numberValue" in uev:
                    cell["effectiveValue"] = {"numberValue": uev["numberValue"]}
                elif "stringValue" in uev:
                    cell["effectiveValue"] = {"stringValue": uev["stringValue"]}
                else:
                    cell["effectiveValue"] = {"stringValue": "(calc)"}
                if cell.get("userEnteredFormat"):
                    cell["effectiveFormat"] = cell["userEnteredFormat"]
            out.append(cell)
        return out

    def batch_update(self, requests):
        self.calls.append(("batch_update", [list(r.keys())[0] for r in requests]))
        replies = []
        for req in requests:
            (kind, body), = req.items()
            if kind == "addSheet":
                p = body["properties"]
                sid = max([s.sid for s in self.book.values()] + [0]) + 1
                self.book[p["title"]] = FakeSheet(sid, p["title"])
                replies.append({"addSheet": {"properties": {"sheetId": sid, "title": p["title"]}}})
                continue
            if kind == "repeatCell":
                replies.append({})
                continue
            if kind == "updateSheetProperties":
                p = body["properties"]
                sh = self._by_sid(p["sheetId"])
                g = p.get("gridProperties") or {}
                sh.row_count = g.get("rowCount", sh.row_count)
                sh.cols = g.get("columnCount", sh.cols)
                del sh.rows[sh.row_count:]
                replies.append({})
                continue
            if kind in ("clearBasicFilter", "setBasicFilter"):
                rng = body.get("filter", {}).get("range") or body
                self._by_sid(rng["sheetId"]).filter = body.get("filter")
                replies.append({})
                continue
            if (body.get("range") or body).get("dimension") == "COLUMNS":
                sh = self._by_sid((body.get("range") or body)["sheetId"])
                if kind == "appendDimension":
                    sh.cols += body["length"]
                else:
                    assert kind == "deleteDimension", kind
                    a, b = body["range"]["startIndex"], body["range"]["endIndex"]
                    assert b <= sh.cols, "ลบคอลัมน์ที่ไม่มี"
                    for r in sh.rows:
                        del r[a:b]
                    sh.cols -= b - a
                replies.append({})
                continue
            rng = body.get("range") or body.get("destination")
            sh = self._by_sid(rng["sheetId"] if rng else body["sheetId"])
            if kind == "insertDimension":
                at = rng["startIndex"]
                for _ in range(rng["endIndex"] - at):
                    sh.rows.insert(at, [])
                sh.row_count += rng["endIndex"] - at
            elif kind == "deleteDimension":
                if sh.row_count - (rng["endIndex"] - rng["startIndex"]) < 2:
                    raise AssertionError("ลบจนไม่เหลือแถวที่ไม่ตรึง")
                del sh.rows[rng["startIndex"]:rng["endIndex"]]
                sh.row_count -= rng["endIndex"] - rng["startIndex"]
            elif kind == "appendDimension":
                sh.row_count += body["length"]
            elif kind == "sortRange" and "endRowIndex" in rng:   # เรียงเฉพาะช่วงแถว (ทั้งแถว) ตามตัวเลข
                assert not sh.filter, "เรียงทั้งที่ยังมีตัวกรอง (แถวที่ซ่อนอาจไม่ถูกเรียง)"
                assert rng["startColumnIndex"] == 0 and rng["endColumnIndex"] == sh.cols, "ต้องเรียงทั้งแถว"
                (spec,), a, b = body["sortSpecs"], rng["startRowIndex"], rng["endRowIndex"]
                num = lambda row: row[spec["dimensionIndex"]]["userEnteredValue"]["numberValue"]  # noqa: E731
                sh.rows[a:b] = sorted(sh.rows[a:b], key=num)
            elif kind == "sortRange":
                r0 = rng.get("startRowIndex", 0)
                keyf = lambda row: tuple(render(row[x["dimensionIndex"]] if x["dimensionIndex"] < len(row) else {},  # noqa: E731
                                                "FORMATTED_VALUE") for x in body["sortSpecs"])
                body_rows = [r for r in sh.rows[r0:] if any(c.get("userEnteredValue") for c in r)]
                sh.rows[r0:] = sorted(body_rows, key=keyf)
            elif kind == "updateCells":
                fields = body["fields"].split(",")
                for i, row in enumerate(body["rows"]):
                    for j, cell in enumerate(row["values"]):
                        r, c = rng["startRowIndex"] + i, rng["startColumnIndex"] + j
                        cur = dict(sh.cell(r, c))
                        was = (cur.get("userEnteredValue") or {}).get("formulaValue", "")
                        if "ARRAYFORMULA" in was and "formulaValue" not in (cell.get("userEnteredValue") or {}):
                            for rr in range(r + 1, len(sh.rows)):   # ลบ ARRAYFORMULA = ค่าที่กระจายลงมาหายไป
                                if c < len(sh.rows[rr]):
                                    sh.rows[rr][c] = {k: v for k, v in sh.rows[rr][c].items() if k != "_disp"}
                        cur.pop("_disp", None)
                        for f in fields:
                            if f == "userEnteredFormat.numberFormat":
                                if "userEnteredFormat" in cell:
                                    cur["userEnteredFormat"] = cell["userEnteredFormat"]
                            elif f in cell:
                                cur[f] = cell[f]
                            else:
                                cur.pop(f, None)
                        sh.set(r, c, cur)
            elif kind == "copyPaste":
                src, dst = body["source"], body["destination"]
                shift = dst["startRowIndex"] - src["startRowIndex"]
                if body["pasteType"] == "PASTE_FORMAT":
                    for c in range(src["startColumnIndex"], src["endColumnIndex"]):
                        f = sh.cell(src["startRowIndex"], c).get("userEnteredFormat")
                        cur = dict(sh.cell(dst["startRowIndex"], c))
                        if f:
                            cur["userEnteredFormat"] = f
                        else:
                            cur.pop("userEnteredFormat", None)
                        sh.set(dst["startRowIndex"], c, cur)
                    replies.append({})
                    continue
                for c in range(src["startColumnIndex"], src["endColumnIndex"]):
                    cell = sh.cell(src["startRowIndex"], c)
                    f = (cell.get("userEnteredValue") or {}).get("formulaValue")
                    if f:
                        nf = re.sub(r"([A-Z]+)(\d+)", lambda m: m.group(1) + str(int(m.group(2)) + shift), f)
                        sh.set(dst["startRowIndex"], c, {"userEnteredValue": {"formulaValue": nf}})
            else:
                raise AssertionError("ไม่รองรับ " + kind)
            replies.append({})
        return {"replies": replies}
