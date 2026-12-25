"""ตัวช่วยเรียก Google Sheets API ด้วยบัญชีบริการ (Service Account)"""
import json
from urllib.parse import quote

from . import config

API = "https://sheets.googleapis.com/v4/spreadsheets/"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]


class SheetsError(Exception):
    pass


class Sheets:
    def __init__(self, spreadsheet_id=None, session=None):
        self.id = spreadsheet_id or config.SPREADSHEET_ID
        if session is None:
            if not config.sheets_enabled():
                raise SheetsError("ยังไม่ได้ตั้งค่า GOOGLE_SERVICE_ACCOUNT_JSON")
            from google.auth.transport.requests import AuthorizedSession
            from google.oauth2 import service_account
            info = json.loads(config.GOOGLE_SERVICE_ACCOUNT_JSON)
            creds = service_account.Credentials.from_service_account_info(info, scopes=SCOPES)
            session = AuthorizedSession(creds)
        self.s = session
        self._meta = None

    # ---------- low level ----------
    def _req(self, method, path, **kw):
        r = self.s.request(method, API + self.id + path, timeout=60, **kw)
        if r.status_code >= 400:
            try:
                msg = r.json()["error"]["message"]
            except Exception:  # noqa: BLE001
                msg = r.text[:300]
            if r.status_code == 403:
                msg += (" — บัญชีบริการยังไม่มีสิทธิ์แก้ไขชีต: เปิดชีต > แชร์ > ใส่อีเมล "
                        f"{config.service_account_email() or 'ของบัญชีบริการ'} แล้วเลือก \"ผู้แก้ไข\" (Editor)")
            raise SheetsError(f"Google Sheets ตอบกลับผิดพลาด ({r.status_code}): {msg}")
        return r.json() if r.content else {}

    def meta(self, refresh=False):
        if self._meta is None or refresh:
            self._meta = self._req("GET", "", params={"fields": "sheets(properties(sheetId,title,gridProperties))"})
        return self._meta

    def sheet_by_gid(self, gid):
        for s in self.meta()["sheets"]:
            if s["properties"]["sheetId"] == gid:
                return s["properties"]
        raise SheetsError(f"ไม่พบชีต gid={gid}")

    def sheet_by_name(self, name):
        for s in self.meta()["sheets"]:
            if s["properties"]["title"] == name:
                return s["properties"]
        return None

    @staticmethod
    def a1(title, rng=""):
        t = "'" + title.replace("'", "''") + "'"
        return t + ("!" + rng if rng else "")

    def get(self, title, rng, render="FORMATTED_VALUE"):
        r = self._req("GET", "/values/" + quote(self.a1(title, rng), safe=""),
                      params={"valueRenderOption": render, "dateTimeRenderOption": "SERIAL_NUMBER"})
        return r.get("values", [])

    def batch_get(self, ranges, render="FORMATTED_VALUE"):
        r = self._req("GET", "/values:batchGet", params=[("ranges", x) for x in ranges] +
                      [("valueRenderOption", render), ("dateTimeRenderOption", "SERIAL_NUMBER")])
        return [v.get("values", []) for v in r.get("valueRanges", [])]

    def update_values(self, data, raw=True):
        """data: [(a1_range, [[...]]), ...]"""
        if not data:
            return
        self._req("POST", "/values:batchUpdate", json={
            "valueInputOption": "RAW" if raw else "USER_ENTERED",
            "data": [{"range": r, "values": v} for r, v in data]})

    def append(self, title, rows):
        if not rows:
            return
        self._req("POST", "/values/" + quote(self.a1(title, "A1"), safe="") + ":append",
                  params={"valueInputOption": "RAW", "insertDataOption": "INSERT_ROWS"}, json={"values": rows})

    def clear(self, title, rng):
        self._req("POST", "/values/" + quote(self.a1(title, rng), safe="") + ":clear", json={})

    def batch_update(self, requests):
        if not requests:
            return {}
        return self._req("POST", ":batchUpdate", json={"requests": requests})

    def grid_row(self, title, row, last_col):
        """ข้อมูลเซลล์ละเอียดของ 1 แถว (ค่า, สูตร, ชนิด, รูปแบบตัวเลข, โน้ต)"""
        rng = self.a1(title, f"A{row}:{col_letter(last_col)}{row}")
        r = self._req("GET", "", params={
            "ranges": rng, "includeGridData": "true",
            "fields": "sheets.data.rowData.values(userEnteredValue,effectiveValue,formattedValue,"
                      "userEnteredFormat.numberFormat,effectiveFormat.numberFormat,note)"})
        try:
            vals = r["sheets"][0]["data"][0]["rowData"][0].get("values", [])
        except (KeyError, IndexError):
            vals = []
        return (vals + [{}] * last_col)[:last_col]

    def cell_validation(self, title, a1cell):
        """ตัวเลือกในดรอปดาวน์ของเซลล์ (None = ไม่มีดรอปดาวน์แบบรายการ)"""
        r = self._req("GET", "", params={"ranges": self.a1(title, a1cell), "includeGridData": "true",
                                         "fields": "sheets.data.rowData.values.dataValidation"})
        try:
            dv = r["sheets"][0]["data"][0]["rowData"][0]["values"][0]["dataValidation"]
        except (KeyError, IndexError):
            return None
        cond = dv.get("condition", {})
        if cond.get("type") != "ONE_OF_LIST":
            return None
        return [str(x.get("userEnteredValue", "")) for x in cond.get("values", [])]

    def sheet_extra(self, gid):
        """ช่องที่ผสาน + ตัวกรอง + ขนาดของชีต (อ่านสดทุกครั้ง ใช้ก่อนเรียงแถว)"""
        r = self._req("GET", "", params={"fields": "sheets(properties(sheetId,gridProperties),merges,basicFilter)"})
        for s in r.get("sheets", []):
            if s["properties"]["sheetId"] == gid:
                return {"cols": s["properties"]["gridProperties"]["columnCount"], "merges": s.get("merges") or [],
                        "filter": s.get("basicFilter")}
        raise SheetsError(f"ไม่พบชีต gid={gid}")

    def ensure_sheet(self, name, headers):
        """สร้างชีตบันทึก (ถ้ายังไม่มี) พร้อมหัวตาราง"""
        p = self.sheet_by_name(name)
        if p:
            return p
        r = self.batch_update([{"addSheet": {"properties": {
            "title": name, "gridProperties": {"rowCount": 2, "columnCount": len(headers), "frozenRowCount": 1}}}}])
        sid = r["replies"][0]["addSheet"]["properties"]["sheetId"]
        self.batch_update([
            {"repeatCell": {"range": {"sheetId": sid, "startRowIndex": 0, "endRowIndex": 1},
                            "cell": {"userEnteredFormat": {"textFormat": {"bold": True},
                                                           "backgroundColor": {"red": .906, "green": .906, "blue": .906}}},
                            "fields": "userEnteredFormat(textFormat,backgroundColor)"}},
            {"repeatCell": {"range": {"sheetId": sid, "startColumnIndex": 0, "endColumnIndex": 1},
                            "cell": {"userEnteredFormat": {"numberFormat": {"type": "TEXT"}}},
                            "fields": "userEnteredFormat.numberFormat"}},
        ])
        self.update_values([(self.a1(name, "A1"), [headers])])
        self.meta(refresh=True)
        return self.sheet_by_name(name)


def col_letter(n):
    s = ""
    while n > 0:
        m = (n - 1) % 26
        s = chr(65 + m) + s
        n = (n - 1) // 26
    return s
