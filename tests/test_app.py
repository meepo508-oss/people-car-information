"""ทดสอบแอป: ใช้ PostgreSQL จริง (ตั้ง TEST_DATABASE_URL) + Google Sheet จำลอง

รัน:  TEST_DATABASE_URL=postgresql://... pytest -q
"""
import io
import json
import os
from datetime import datetime, timedelta

import pytest

TEST_DB = os.environ.get("TEST_DATABASE_URL")
pytestmark = pytest.mark.skipif(not TEST_DB, reason="ต้องตั้ง TEST_DATABASE_URL")

os.environ.setdefault("DATABASE_URL", TEST_DB or "")
os.environ["APP_USERS"] = "admin:pw1,สาขา1:pw2"
os.environ["SECRET_KEY"] = "test"

from app import config, db, service, sync  # noqa: E402
from tests.fake_sheets import FakeSheet, FakeSheets, render  # noqa: E402

config.DATABASE_URL = TEST_DB or ""
config.APP_USERS = os.environ["APP_USERS"]

CARDS = ["TOP", "C2", "C3", "C4", "C5", "C6", "C7", "C8", "FPT"]


def people_sheet():
    hdr = ["ลำดับ", "ทะเบียน", "ประเภทรถ", "เบอร์รถ", "พขร.", "ชื่อ-สกุล", "รหัส", "เบอร์โทร", "SAP", "บัตรประชาชน",
           *CARDS, "วันเริ่มงาน", "วันออกงาน", "สถานะพนักงาน"]
    rows = [
        ["หัวเรื่อง"],
        ["=ARRAYFORMULA(ROW(A4:A)-3)"],
        hdr,
        ["", "=VLOOKUP(D4,X,2)", "=VLOOKUP(D4,X,3)", "R01", 1, "สมชาย ใจดี", "E001", "081-1111111", 5001, "",
         {"userEnteredValue": {"numberValue": 46000}, "userEnteredFormat": {"numberFormat": {"type": "DATE", "pattern": "dd/mm/yyyy"}}},
         "", "", "", "", "", "", "", "มี", "01/01/2024"],
        ["", "=VLOOKUP(D5,X,2)", "=VLOOKUP(D5,X,3)", "R01", 2, "สมศักดิ์ รักงาน", "E002", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["", "=VLOOKUP(D6,X,2)", "=VLOOKUP(D6,X,3)", "R02", 1, "มานี มีนา", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
    ]
    return FakeSheet(966172745, "ข้อมูลคน", rows)


def vehicle_sheet():
    hdr = ["หัวหน้างาน", "เบอร์รถ", "ทะเบียนหัว", "ทะเบียนหาง", "ประเภทรถ", "F", "G", "H", "กลุ่มรถ", "J", *CARDS]
    rows = [["หัวเรื่อง"], [""], hdr,
            ["หน.เอ", "R01", "70-1111", "70-2222", "10 ล้อ"],
            ["หน.บี", "R02", "70-3333", "-", "6 ล้อ"]]
    return FakeSheet(1959790490, "ข้อมูลรถ", rows)


def assign_sheet():
    hdr = ["=ARRAYFORMULA(x)", "=ARRAYFORMULA(y)", "=ARRAYFORMULA(z)", "เบอร์รถ", "พขร.", "ชื่อ"]
    rows = [["W=ทำงาน"], [""], hdr,
            ["", "", "", "R01", 1, "สมชาย ใจดี"],
            ["", "", "", "R01", 2, "สมศักดิ์ รักงาน"],
            ["", "", "", "R02", 1, "มานี มีนา"],
            ["", "", "", "R02", 2, ""]]
    return FakeSheet(2036449808, "พขร.ประจำรถ", rows)


@pytest.fixture()
def fake():
    with db.conn().cursor() as cur:
        cur.execute("drop schema public cascade; create schema public;")
    db._schema_ready = False
    sh = FakeSheets([people_sheet(), vehicle_sheet(), assign_sheet()])
    sync.import_all(sh=sh)
    return sh


def flush(sh):
    r = sync.flush(sh=sh)
    assert r["ok"], r
    return r


def sheet_rows(sh, title):
    return sh.get(title, "A1:J")


# ---------------------------------------------------------------- import
def test_import_and_bootstrap(fake):
    b = service.get_bootstrap("admin")
    p = b["people"]
    assert not b["needsImport"]
    assert [r["row"] for r in p["rows"]] == [4, 5, 6]
    assert [r["key"] for r in p["rows"]] == ["E001", "E002", "ชื่อ:มานี มีนา"]
    assert p["col"]["NAME"] == 5 and p["cardFrom"] == 10 and p["cardTo"] == 18
    assert p["rows"][0]["formulaCols"] == [1, 2]
    assert p["rows"][0]["cells"][10] == "09/12/2025"   # วันที่แสดงแบบในชีต
    v = b["vehicles"]
    assert [r["key"] for r in v["rows"]] == ["R01", "R02"]


# ---------------------------------------------------------------- daily logs
def test_attendance_roundtrip(fake):
    r = service.save_attendance("admin", "2026-11-28", [
        {"key": "E001", "name": "สมชาย ใจดี", "vno": "R01", "status": "W", "note": ""},
        {"key": "E002", "name": "สมศักดิ์", "vno": "R01", "status": "OFF", "note": "ป่วย"},
    ])
    assert r["saved"] == 2
    assert service.sync_status()["pending"] == 1
    flush(fake)
    rows = fake.get("บันทึกวันทำงาน", "A1:H")
    assert rows[0] == config.ATTENDANCE_HEADERS
    assert [x[:5] for x in rows[1:]] == [["2026-11-28", "E001", "สมชาย ใจดี", "R01", "W"],
                                          ["2026-11-28", "E002", "สมศักดิ์", "R01", "OFF"]]
    # แก้ + ลบ + เพิ่มวันอื่น
    service.save_attendance("admin", "2026-11-28", [{"key": "E001", "status": "SL", "note": "ไข้"},
                                                     {"key": "E002", "status": ""}])
    service.save_attendance_multi("admin", [{"date": "2026-11-29", "key": "E001", "status": "W"}])   # อาทิตย์ -> WH
    assert service.sync_status()["pending"] == 2
    flush(fake)
    rows = fake.get("บันทึกวันทำงาน", "A2:F")
    assert sorted(x[:6] for x in rows) == [["2026-11-28", "E001", "", "", "SL", "ไข้"], ["2026-11-29", "E001", "", "", "WH"]]
    assert service.get_attendance("2026-11-28") == {"E001": {"status": "SL", "note": "ไข้", "by": "admin",
                                                             "at": service.get_attendance("2026-11-28")["E001"]["at"]}}
    # แถบวันที่ทั้งเดือน (ทุกคน)
    am = service.get_att_month("2026-11-01", "2026-11-30")
    assert [r[:5] for r in am] == [["E001", "2026-11-28", "SL", "ไข้", "admin"], ["E001", "2026-11-29", "WH", "", "admin"]]
    assert len(am[0][5]) == 16   # เวลาบันทึก "YYYY-MM-DD HH:MM"
    assert service.get_att_month("2026-12-01", "2026-12-31") == []
    # ลบรายการสุดท้ายจนหมด ก็ยังไม่พัง
    service.save_attendance_multi("admin", [{"date": "2026-11-28", "key": "E001", "status": ""},
                                            {"date": "2026-11-29", "key": "E001", "status": ""}])
    flush(fake)
    assert fake.get("บันทึกวันทำงาน", "A2:F") == []
    assert service.sync_status() == {"enabled": False, "pending": 0, "failed": 0, "error": ""}


def test_sunday_only_off_or_wh(fake):
    # 2026-11-29 = อาทิตย์, 2026-11-30 = จันทร์
    service.save_attendance("admin", "2026-11-29", [{"key": "E001", "status": "W"}, {"key": "E002", "status": "OFF"}])
    assert {k: v["status"] for k, v in service.get_attendance("2026-11-29").items()} == {"E001": "WH", "E002": "OFF"}
    service.save_attendance_multi("admin", [{"date": "2026-11-30", "key": "E001", "status": "W"}])
    assert service.get_attendance("2026-11-30")["E001"]["status"] == "W"
    for st in ("AL", "SL", "อบรม"):
        with pytest.raises(service.AppError):
            service.save_attendance_multi("admin", [{"date": "2026-11-29", "key": "E001", "status": st}])
    assert service.get_attendance("2026-11-29")["E001"]["status"] == "WH"
    service.save_attendance_multi("admin", [{"date": "2026-11-29", "key": "E001", "status": ""}])   # ล้างได้
    assert "E001" not in service.get_attendance("2026-11-29")


def test_public_holidays_only_off_or_wh(fake):
    # Got 2026-12-24: วันหยุดประจำปี (ไฟล์ วันหยุด_2570) ใช้กฎเดียวกับวันอาทิตย์ · 2026-12-31 = พฤหัส วันสิ้นปี
    assert len(config.HOLIDAYS) == 19 and all(datetime.strptime(d, "%Y-%m-%d") for d in config.HOLIDAYS)
    assert service.holiday_name("2026-12-31") == "วันสิ้นปี" and service.holiday_name("2026-12-27") == "วันอาทิตย์"
    assert service.holiday_name("2026-12-30") == ""
    service.save_attendance("admin", "2026-12-31", [{"key": "E001", "status": "W"}, {"key": "E002", "status": "OFF"}])
    assert {k: v["status"] for k, v in service.get_attendance("2026-12-31").items()} == {"E001": "WH", "E002": "OFF"}
    with pytest.raises(service.AppError, match="วันสิ้นปี"):
        service.save_attendance_multi("admin", [{"date": "2026-12-31", "key": "E001", "status": "SL"}])
    service.save_attendance_multi("admin", [{"date": "2026-12-30", "key": "E001", "status": "SL"}])   # วันทำงานปกติ
    assert service.get_attendance("2026-12-30")["E001"]["status"] == "SL"
    service.save_attendance_multi("admin", [{"date": "2026-12-31", "key": "E001", "status": ""}])     # ล้างได้
    assert "E001" not in service.get_attendance("2026-12-31")


def test_new_leave_types(fake):
    r = service.save_attendance("admin", "2026-11-28", [{"key": "E001", "status": "LWP"}, {"key": "E002", "status": "CCL"}])
    assert r["saved"] == 2


def test_invalid_status(fake):
    with pytest.raises(service.AppError):
        service.save_attendance("admin", "2026-11-28", [{"key": "E001", "status": "XX"}])
    with pytest.raises(service.AppError):
        service.save_attendance("admin", "28/11/2026", [])


def test_vehicle_log_and_range_and_dashboard(fake):
    service.save_vehicle_log("admin", "2026-11-28", [
        {"key": "R01", "head": "70-1111", "status": "ปฏิบัติงาน", "tail": "70-2222", "tstatus": "CM", "tnote": "ยางแตก"}])
    flush(fake)
    rows = fake.get("บันทึกสถานะรถ", "A2:H")
    assert rows == [["2026-11-28", "R01", "70-1111", "ปฏิบัติงาน", "", "70-2222", "CM", "ยางแตก"]]
    rng = service.get_log_range("veh", "2026-11-01", "2026-11-30", "R01")
    assert rng[0]["tstatus"] == "CM"
    d = service.get_dashboard("2026-11-01", "2026-11-30")
    assert [r[:7] for r in d["vehicles"]] == [["2026-11-28", "R01", "ปฏิบัติงาน", "", "CM", "ยางแตก", "admin"]]
    assert len(d["vehicles"][0][7]) == 16
    # แถบวันที่ทั้งเดือนใต้รถแต่ละคัน (ชื่อสถานะเดิมแปลงเป็นชื่อใหม่, ค่าว่างเป็น "")
    db.execute("insert into vehicle_log (date, key, status) values ('2026-11-27', 'R02', 'ซ่อม')")
    vm = service.get_veh_month("2026-11-01", "2026-11-30")
    assert [r[:7] for r in vm] == [["R01", "2026-11-28", "ปฏิบัติงาน", "", "CM", "ยางแตก", "admin"],
                                   ["R02", "2026-11-27", "CM", "", "", "", ""]]
    assert len(vm[0][7]) == 16 and vm[1][7] == ""
    assert service.get_veh_month("2026-12-01", "2026-12-31") == []


def test_edit_history(fake):
    d = "2026-11-27"
    row = {"date": d, "key": "R01", "head": "70-1111", "tail": "70-2222", "status": "CM", "note": "รอเปลี่ยนคลัตช์",
           "tstatus": "จอด", "tnote": ""}
    hist = lambda: [(x[2], x[3], x[4], x[5], x[7]) for x in service.get_history("veh", d, d)]   # noqa: E731
    # บันทึกครั้งแรก: ยังไม่มีประวัติ (อยู่ในตารางหลักอยู่แล้ว)
    r = service.save_vehicle_log_multi("admin", [dict(row)])
    assert r["hist"] == {"keys": [[d, "R01"]], "rows": []} and hist() == []
    # บันทึกซ้ำโดยไม่เปลี่ยนอะไร -> ไม่เก็บ
    service.save_vehicle_log_multi("admin", [dict(row)])
    assert hist() == []
    # คนเดิมแก้ (แก้แค่หมายเหตุ) -> ของเดิม + บรรทัดใหม่ (Got 2026-12-12: แก้ทุกครั้งต้องเห็น ไม่รวมบรรทัด)
    service.save_vehicle_log_multi("admin", [{**row, "note": "รอของ"}])
    assert hist() == [("h", "CM", "รอเปลี่ยนคลัตช์", "admin", 1), ("h", "CM", "รอของ", "admin", 1)]
    # คนละคนแก้หัว -> ต่อท้ายบรรทัดใหม่ และหาง (ไม่ได้แก้) จำคนบันทึกเดิมไว้
    r = service.save_vehicle_log_multi("สาขา1", [{**row, "status": "BreakDown", "note": "ลากรถ"}])
    assert hist()[2:] == [("h", "BreakDown", "ลากรถ", "สาขา1", 1), ("t", "จอด", "", "admin", 1)]
    assert r["hist"]["rows"] == service.get_history("veh", d, d)
    # คนที่สองแก้ซ้ำ -> บรรทัดใหม่อีกบรรทัด
    service.save_vehicle_log_multi("สาขา1", [{**row, "status": "BreakDown", "note": "ลากไปอู่ใหญ่"}])
    assert hist()[4] == ("h", "BreakDown", "ลากไปอู่ใหญ่", "สาขา1", 1)
    # คนแรกกลับมาแก้ -> บรรทัดใหม่ต่อท้าย
    service.save_vehicle_log_multi("admin", [{**row, "status": "ปฏิบัติงาน", "note": "รับรถคืน"}])
    assert [x[3] for x in hist() if x[0] == "h"] == ["admin", "admin", "สาขา1", "สาขา1", "admin"]
    assert all(x[4] == 1 for x in hist())
    assert service.get_history("veh", d, d, "R02") == []
    # ลบทั้งแถว -> เก็บว่าใครลบ
    service.save_vehicle_log_multi("สาขา1", [{"date": d, "key": "R01", "status": "", "tstatus": ""}])
    assert hist()[-2:] == [("h", "", "", "สาขา1", 1), ("t", "", "", "สาขา1", 1)]

    # คน: คนแรก W -> คนที่สอง SL -> คนที่สองลบ
    a = "2026-11-26"
    service.save_attendance_multi("admin", [{"date": a, "key": "E001", "status": "W", "note": ""}])
    service.save_attendance_multi("สาขา1", [{"date": a, "key": "E001", "status": "SL", "note": "ไข้"}])
    r = service.save_attendance_multi("สาขา1", [{"date": a, "key": "E001", "status": ""}])
    assert [x[2:6] + [x[7]] for x in r["hist"]["rows"]] == [["", "W", "", "admin", 1], ["", "SL", "ไข้", "สาขา1", 1],
                                                            ["", "", "", "สาขา1", 1]]
    assert service.get_history("att", "2026-11-01", "2026-11-30") == r["hist"]["rows"]
    with pytest.raises(service.AppError):
        service.get_history("xx", a, a)


def test_new_vehicle_statuses_and_old_repair_name(fake):
    for s in ("คลังยืม", "ช่วยคลัง", "PM", "ซ่อมอุบัติเหตุ", "BreakDown", "ซ่อม+เช็ค GPS", "เช็คสภาพรถ"):
        service.save_vehicle_log("admin", "2026-11-27", [{"key": "R01", "status": s}])
        assert service.get_vehicle_log("2026-11-27")["R01"]["status"] == s
    # ข้อมูลเก่าที่บันทึกว่า "ซ่อม" (เช่น ดึงมาจากชีต) -> เว็บแสดงเป็น CM
    db.execute("update vehicle_log set status='ซ่อม', tstatus='ใช้งาน' where key='R01'")
    assert service.get_vehicle_log("2026-11-27")["R01"]["status"] == "CM"
    assert service.get_vehicle_log("2026-11-27")["R01"]["tstatus"] == "ปฏิบัติงาน"
    db.execute("update vehicle_log set tstatus='ซ่อม' where key='R01'")
    assert service.get_log_range("veh", "2026-11-27", "2026-11-27")[0]["tstatus"] == "CM"
    assert service.get_dashboard("2026-11-27", "2026-11-27")["vehicles"][0][2] == "CM"
    # หน้าเว็บเก่าที่ยังส่ง "ซ่อม" มา -> บันทึกเป็น CM
    service.save_vehicle_log("admin", "2026-11-26", [{"key": "R01", "status": "ซ่อม", "tstatus": "ใช้งาน"}])
    r = db.one("select status, tstatus from vehicle_log where date='2026-11-26'")
    assert (r["status"], r["tstatus"]) == ("CM", "ปฏิบัติงาน")
    with pytest.raises(service.AppError):
        service.save_vehicle_log("admin", "2026-11-26", [{"key": "R01", "status": "XX"}])


def test_training_status(fake):
    r = service.save_attendance("admin", "2026-11-28", [{"key": "E001", "status": "อบรม", "note": "อบรมขับขี่ปลอดภัย"}])
    assert r["saved"] == 1
    flush(fake)
    assert fake.get("บันทึกวันทำงาน", "E2:E") == [["อบรม"]]


def test_ratio(fake):
    r = service.save_ratio_targets("admin", {"10 ล้อ": "1.5", "6 ล้อ": ""})
    assert r == {"targets": {"10 ล้อ": 1.5}, "order": ["10 ล้อ", "6 ล้อ"]}
    with pytest.raises(service.AppError):
        service.save_ratio_targets("admin", {"10 ล้อ": "11"})
    flush(fake)
    assert fake.get("เป้า Driver ratio", "A2:B") == [["10 ล้อ", "1.5"], ["6 ล้อ"]]


# ---------------------------------------------------------------- master edit
def test_update_master_row(fake):
    r = service.update_master_row("admin", "people", 5, "E002", {"7": "089-9999999", "11": "31/12/2026"})
    assert r["changed"] == 2 and r["cells"][7] == "089-9999999"
    with pytest.raises(service.AppError):
        service.update_master_row("admin", "people", 5, "E002", {"7": "0899999999"})   # รูปแบบผิด
    with pytest.raises(service.AppError):
        service.update_master_row("admin", "people", 5, "E002", {"1": "x"})            # คอลัมน์สูตร
    with pytest.raises(service.AppError):
        service.update_master_row("admin", "people", 5, "WRONG", {"7": "089-9999999"})  # แถวถูกเปลี่ยน
    flush(fake)
    row5 = fake.grid_row("ข้อมูลคน", 5, 20)
    assert row5[7]["userEnteredValue"] == {"stringValue": "089-9999999"}
    # ช่องว่าง + กรอกวันที่ -> เป็นวันที่จริงในชีต
    assert "numberValue" in row5[11]["userEnteredValue"]
    assert row5[11]["formattedValue"] == "31/12/2026"
    audit = fake.get("ประวัติแก้ไขข้อมูล", "A2:H")
    assert [a[4:] for a in audit] == [["H", "เบอร์โทร", "", "089-9999999"], ["L", "C2", "", "31/12/2026"]]
    # หลังส่งแล้วดึงข้อมูลคนกลับมา (ค่าตรงกับชีต)
    p = service.read_master("people")
    assert p["rows"][1]["cells"][11] == "31/12/2026"


def test_change_code_changes_key(fake):
    r = service.update_master_row("admin", "people", 6, "ชื่อ:มานี มีนา", {"6": "E003"})
    assert r["key"] == "E003"
    flush(fake)
    assert fake.get("ข้อมูลคน", "G6")[0] == ["E003"]


def test_add_master_row(fake):
    r = service.add_master_row("admin", "people", "E001",
                               {"5": "ใหม่ มากมาย", "6": "E010", "7": "082-2222222", "8": "0123"})
    assert r["row"] == 4
    keys = [(x["row"], x["key"]) for x in r["master"]["rows"]]
    assert keys == [(4, "E010"), (5, "E001"), (6, "E002"), (7, "ชื่อ:มานี มีนา")]
    with pytest.raises(service.AppError):   # รหัสซ้ำ
        service.add_master_row("admin", "people", "E010", {"5": "ซ้ำ", "6": "E001"})
    with pytest.raises(service.AppError):   # แถวแรกเปลี่ยนไปแล้ว
        service.add_master_row("admin", "people", "E001", {"5": "x"})
    with pytest.raises(service.AppError):   # คอลัมน์ที่ไม่ให้กรอก
        service.add_master_row("admin", "people", "E010", {"5": "x", "3": "R09"})
    flush(fake)
    g4 = fake.grid_row("ข้อมูลคน", 4, 20)
    g5 = fake.grid_row("ข้อมูลคน", 5, 20)
    assert g4[5]["formattedValue"] == "ใหม่ มากมาย"
    assert g4[8]["userEnteredValue"] == {"numberValue": 123.0}        # ชนิดยึดตามแถวเดิม (SAP เป็นตัวเลข)
    assert g4[7]["userEnteredValue"] == {"stringValue": "082-2222222"}
    assert g4[1]["userEnteredValue"]["formulaValue"] == "=VLOOKUP(D4,X,2)"  # สูตรแถวใหม่คงเดิม
    assert g5[1]["userEnteredValue"]["formulaValue"] == "=VLOOKUP(D5,X,2)"  # สูตรแถวที่ถูกดันลงเลื่อนตาม
    assert g5[5]["formattedValue"] == "สมชาย ใจดี"
    assert g5[10]["formattedValue"] == "09/12/2025"                    # วันที่ยังเป็นวันที่
    assert not g4[10].get("userEnteredValue")                                               # แถวใหม่ไม่มีค่าเดิมค้าง
    assert not g4[0] and not g5[0]                                     # คอลัมน์ ARRAYFORMULA ไม่ถูกเขียนทับ
    assert fake.get("ข้อมูลคน", "F7")[0] == ["มานี มีนา"]
    p = service.read_master("people")
    assert [(x["row"], x["key"]) for x in p["rows"]] == keys


def test_add_vehicle_then_edit_in_order(fake):
    service.add_master_row("admin", "vehicles", "R01", {"0": "หน.ซี", "1": "R03", "4": "10 ล้อ"})
    service.update_master_row("admin", "vehicles", 5, "R01", {"2": "70-9999"})   # R01 ถูกดันไปแถว 5 แล้ว
    flush(fake)
    assert fake.get("ข้อมูลรถ", "A4:C6") == [["หน.ซี", "R03"], ["หน.เอ", "R01", "70-9999"], ["หน.บี", "R02", "70-3333"]]


def test_sheet_sorted_or_rows_moved_still_syncs(fake):
    """มีคนเรียง / ลบ / แทรกแถวในชีตเอง -> เว็บหาแถวจากรหัสคน/เบอร์รถเอง แล้วเขียนถูกแถว"""
    # 1) เรียงแถวในชีตข้อมูลคน (E002 ย้ายจากแถว 5 ไปแถว 6)
    service.update_master_row("admin", "people", 5, "E002", {"7": "089-9999999"})
    pr = fake.book["ข้อมูลคน"].rows
    pr[4], pr[5] = pr[5], pr[4]
    flush(fake)
    assert fake.get("ข้อมูลคน", "G6:H6") == [["E002", "089-9999999"]]
    assert fake.get("ข้อมูลคน", "F5:H5") == [["มานี มีนา"]]                    # แถวที่สลับมาไม่ถูกเขียนทับ
    assert [(x["row"], x["key"]) for x in service.read_master("people")["rows"]] == [
        (4, "E001"), (5, "ชื่อ:มานี มีนา"), (6, "E002")]                         # เลขแถวในเว็บตามชีตแล้ว
    # 2) ลบ 2 แถวบนสุดของชีต พขร.ประจำรถ (หัวตารางขึ้นไปแถว 1) แล้วย้าย พขร. จากเว็บที่ยังคิดว่าเป็นแถวเดิม
    del fake.book["พขร.ประจำรถ"].rows[0:2]
    service.assign_driver("admin", 7, "R02|2", "สมศักดิ์ รักงาน")
    flush(fake)
    assert [r[0] if r else "" for r in fake.get("พขร.ประจำรถ", "F2:F5")] == ["สมชาย ใจดี", "", "มานี มีนา", "สมศักดิ์ รักงาน"]
    a = service.read_master("assign")
    assert a["dataStart"] == 2 and [(x["row"], x["key"]) for x in a["rows"]] == [
        (2, "R01|1"), (3, "R01|2"), (4, "R02|1"), (5, "R02|2")]
    service.assign_driver("admin", 3, "R01|2", "สมศักดิ์ รักงาน")              # ใช้เลขแถวใหม่ได้เลย
    flush(fake)
    assert [r[0] if r else "" for r in fake.get("พขร.ประจำรถ", "F3:F4")] == ["สมศักดิ์ รักงาน", "มานี มีนา"]
    assert fake.get("พขร.ประจำรถ", "F5")[0:1] in ([], [[]])
    # 3) แทรกแถวว่างบนสุดของชีตข้อมูลคน แล้วเพิ่มคน / แก้ / ลบ
    pr.insert(0, [])
    fake.book["ข้อมูลคน"].row_count += 1
    service.add_master_row("admin", "people", "E001", {"5": "ใหม่ มากมาย", "6": "E010"})
    service.update_master_row("admin", "people", 5, "E001", {"7": "081-0000000"})  # เว็บ: E001 ถูกดันไปแถว 5
    service.delete_master_row("admin", "people", 6, "ชื่อ:มานี มีนา",
                              {"reason": "ลาออก", "code": "มานี มีนา", "date": "2026-12-01"})   # ไม่มีรหัส = พิมพ์ชื่อ
    flush(fake)
    assert [x[5:8] for x in fake.get("ข้อมูลคน", "A5:H8")] == [
        ["ใหม่ มากมาย", "E010"], ["สมชาย ใจดี", "E001", "081-0000000"], ["มานี มีนา"], ["สมศักดิ์ รักงาน", "E002", "089-9999999"]]
    assert fake.get("ข้อมูลคน", "U7:V7") == [["01/12/2569", "ลาออก"]]      # คนที่ออก: แถวยังอยู่ ใส่วันออกงาน/สถานะ
    p = service.read_master("people")
    assert p["dataStart"] == 5 and [(x["row"], x["key"]) for x in p["rows"]] == [
        (5, "E010"), (6, "E001"), (7, "ชื่อ:มานี มีนา"), (8, "E002")]


def _del_cols(sheet, *cols):
    for r in sheet.rows:
        for c in sorted(cols, reverse=True):
            if c < len(r):
                del r[c]


def _snap(kind):
    return [(x["key"], x["cells"]) for x in service.read_master(kind)["rows"]]


def test_people_columns_found_by_header_name(fake):
    """ทีมลบคอลัมน์ A, B (ลำดับ, ทะเบียน) ในชีตข้อมูลคน -> เว็บหาคอลัมน์จากชื่อหัวตาราง ข้อมูลไม่เพี้ยน"""
    old_layout = service.read_master("people")["layout"]
    service.update_master_row("admin", "people", 4, "E001", {"7": "081-2222222"}, old_layout)   # เบอร์โทร (H)
    _del_cols(fake.book["ข้อมูลคน"], 0, 1)
    flush(fake)                                                         # ส่งเบอร์โทรไปคอลัมน์ใหม่ (F) ถูกช่อง
    assert fake.get("ข้อมูลคน", "D4:F4") == [["สมชาย ใจดี", "E001", "081-2222222"]]
    p = service.read_master("people")                                   # หลังส่ง ดึงข้อมูลคนกลับด้วยผังใหม่
    assert p["col"]["NAME"] == 3 and p["col"]["CODE"] == 4 and "PLATE" not in p["col"] and p["col"]["VTYPE"] == 0
    assert [(x["key"], x["cells"][3]) for x in p["rows"]] == [("E001", "สมชาย ใจดี"), ("E002", "สมศักดิ์ รักงาน"),
                                                               ("ชื่อ:มานี มีนา", "มานี มีนา")]
    assert p["cardFrom"] == 8 and p["cardTo"] == 16
    with pytest.raises(service.AppError, match="โหลดใหม่"):            # หน้าเว็บที่เปิดค้างไว้ (ผังเก่า) แก้ไม่ได้
        service.update_master_row("admin", "people", 4, "E001", {"7": "081-3333333"}, old_layout)
    service.update_master_row("admin", "people", 4, "E001", {"5": "081-3333333"}, p["layout"])
    service.assign_driver("admin", 7, "R02|2", "สมศักดิ์ รักงาน")      # ย้ายรถ -> เบอร์รถ/พขร. ในข้อมูลคนตาม
    row = next(x for x in service.read_master("people")["rows"] if x["key"] == "E002")
    assert (row["cells"][1], row["cells"][2]) == ("R02", "2")
    flush(fake)
    assert fake.get("ข้อมูลคน", "F4")[0] == ["081-3333333"]


def test_missing_key_column_keeps_old_data(fake):
    """มีคนลบคอลัมน์รหัส -> เว็บไม่ดึงข้อมูลคนมาทับ (กันชื่อ/รหัสเพี้ยน) ข้อมูลเดิมยังอยู่"""
    before = {k: _snap(k) for k in ("people", "vehicles", "assign")}
    sh = fake.book["ข้อมูลคน"]
    saved = [list(r) for r in sh.rows]
    _del_cols(sh, 6)
    with pytest.raises(service.AppError, match='ไม่พบคอลัมน์ "รหัส"'):
        sync.reload_masters(sh=fake)
    service.update_master_row("admin", "vehicles", 4, "R01", {"2": "70-9999"})
    r = sync.flush(sh=fake)
    assert not r["ok"] and "ไม่ดึงข้อมูลมาทับ" in r["error"] and r["done"] == 1
    assert _snap("people") == before["people"] and _snap("assign") == before["assign"]
    with pytest.raises(service.AppError, match="ข้อมูลคน"):
        sync.import_all(sh=fake)
    assert _snap("people") == before["people"]
    sh.rows = saved                                                     # ใส่คอลัมน์คืน -> ดึงได้ตามปกติ
    assert sync.reload_masters(sh=fake) == {"people": 3, "vehicles": 2, "assign": 4}
    assert _snap("people") == before["people"]
    assert service.read_master("vehicles")["rows"][0]["cells"][2] == "70-9999"


def test_conflict_and_skip(fake):
    service.update_master_row("admin", "people", 5, "E002", {"7": "089-9999999"})
    fake.update_values([("'ข้อมูลคน'!G5", [["E999"]])])        # มีคนแก้รหัสในชีตเอง -> หาแถวของ E002 ไม่เจอ
    r = sync.flush(sh=fake)
    assert not r["ok"] and "E002" in r["error"]
    st = service.sync_status()
    assert st["pending"] == 1 and st["failed"] == 1
    # บันทึกรายวันที่ตามมาจะรอ (ไม่ข้ามลำดับ)
    service.save_attendance("admin", "2026-11-28", [{"key": "E001", "status": "W"}])
    assert not sync.flush(sh=fake)["ok"]
    assert sync.skip_first()
    flush(fake)
    assert fake.get("บันทึกวันทำงาน", "A2:E") == [["2026-11-28", "E001", "", "", "W"]]
    # import ทับเมื่อมีงานค้างต้องยืนยัน
    service.save_attendance("admin", "2026-11-30", [{"key": "E001", "status": "W"}])
    with pytest.raises(service.AppError):
        sync.import_all(sh=fake)
    sync.import_all(sh=fake, force=True)
    assert service.sync_status()["pending"] == 0


# ---------------------------------------------------------------- web
@pytest.fixture()
def client(fake):
    from app.main import app
    app.config["TESTING"] = True
    return app.test_client()


def login(c, user="admin", pw="pw1"):
    return c.post("/login", data={"user": user, "password": pw})


def call(c, fn, *args):
    return c.post("/api/call/" + fn, json=list(args))


def test_web_login_and_api(client):
    assert client.get("/").status_code == 302
    assert call(client, "getBootstrap").status_code == 401
    assert login(client, pw="wrong").status_code == 200
    assert login(client).status_code == 302
    html = client.get("/").get_data(as_text=True)
    assert "บันทึกงาน พขร. / รถ" in html and "/api/call/" in html and "google.script.run.with" not in html
    assert "window.APP_HOLIDAYS = {" in html and "2026-12-31" in html
    j = call(client, "getBootstrap", "", "").get_json()
    assert j["ok"] and j["result"]["user"] == "admin" and len(j["result"]["people"]["rows"]) == 3
    j = call(client, "saveAttendance", "2026-11-28", [{"key": "E001", "status": "W", "note": ""}]).get_json()
    assert j["ok"] and j["result"]["saved"] == 1
    j = call(client, "getAttendance", "2026-11-28").get_json()
    assert j["result"]["E001"]["by"] == "admin"
    j = call(client, "saveAttendance", "2026-11-28", [{"key": "E001", "status": "BAD"}]).get_json()
    assert not j["ok"] and "สถานะไม่ถูกต้อง" in j["error"]
    assert call(client, "nope").status_code == 404
    # ไม่ได้ตั้งค่า Google -> ส่งไปชีตไม่ได้ แต่ไม่พัง
    j = client.post("/api/sync").get_json()
    assert j["status"]["pending"] == 1 and not j["ok"]


def test_get_changes(fake):
    """Got 2026-12-14: เตือนเมื่อมีคนอื่นแก้ข้อมูลระหว่างเปิดหน้าค้างไว้ -> getChanges(since) บอกว่าใครแก้อะไร (รวมการลบ)"""
    import time
    assert service.get_changes("")["items"] == [] and service.TS_RE.match(service.get_changes("")["now"])
    with pytest.raises(service.AppError):
        service.get_changes("14/12/2026")
    service.save_vehicle_log_multi("Au", [{"date": "2026-12-10", "key": "R01", "status": "ปฏิบัติงาน", "note": "", "tstatus": "ปฏิบัติงาน"}])
    service.save_attendance_multi("Bam", [{"date": "2026-12-10", "key": "E001", "name": "สมชาย", "status": "W"}])
    t0 = service.get_changes("")["now"]
    assert {(x[0], x[2], x[3]) for x in service.get_changes(t0)["items"]} <= {("veh", "R01", "Au"), ("att", "E001", "Bam")}
    time.sleep(1.05)
    t1 = service.get_changes("")["now"]
    assert service.get_changes(t1)["items"] == []
    service.save_vehicle_log_multi("Au", [{"date": "2026-12-10", "key": "R01", "status": "คลังยืม", "note": "ส่ง กทม", "tstatus": "ปฏิบัติงาน"}])
    service.save_attendance_multi("Aing", [{"date": "2026-12-10", "key": "E001", "name": "สมชาย", "status": ""}])   # ลบ
    service.save_vehicle_log_multi("Bam", [{"date": "2026-12-11", "key": "R02", "status": "CM", "note": "แอร์"}])
    r = service.get_changes(t1)
    assert not r["more"] and r["now"] >= t1
    got = {(x[0], x[1], x[2]): x for x in r["items"]}
    assert got[("veh", "2026-12-10", "R01")][3:6] == ["Au", got[("veh", "2026-12-10", "R01")][4], ["คลังยืม", "ส่ง กทม", "ปฏิบัติงาน", ""]]
    assert got[("att", "2026-12-10", "E001")][3] == "Aing" and got[("att", "2026-12-10", "E001")][5] is None
    assert got[("veh", "2026-12-11", "R02")][5][:2] == ["CM", "แอร์"] and len(got) == 3
    assert [x[4] for x in r["items"]] == sorted(x[4] for x in r["items"])
    assert [x[0] for x in service.get_changes(t1, ("veh",))["items"]] == ["veh", "veh"]
    # ข้อมูลเก่าที่เวลาไม่ใช่รูปแบบมาตรฐาน (จากชีต) ไม่ถูกนับว่าเพิ่งแก้
    db.execute("update vehicle_log set at='27/11/2026 10:00:00' where key='R02'")
    assert ("veh", "2026-12-11", "R02") not in {(x[0], x[1], x[2]) for x in service.get_changes(t1)["items"]}


def test_dash_only_user(client, monkeypatch):
    monkeypatch.setattr(config, "USER_RENAMES", {})
    monkeypatch.setattr(config, "USER_SAME_PASSWORD", {})
    monkeypatch.setattr(config, "DASH_USERS", "Maintenance:m1,admin:other")
    assert config.dash_only_users() == {"Maintenance"} and config.admins() == {"admin"}
    assert login(client, "admin", "other").status_code == 200      # ชื่อซ้ำ ใช้รหัสของ APP_USERS
    login(client)
    call(client, "saveAttendance", "2026-11-28", [{"key": "E001", "name": "สมชาย", "status": "W"}])
    call(client, "saveVehicleLog", "2026-11-28", [{"key": "R01", "status": "PM", "note": ""}])
    client.get("/logout")
    assert login(client, "Maintenance", "m1").status_code == 302
    assert 'class="dashonly"' in client.get("/").get_data(as_text=True)
    # ชื่อมีเว้นวรรคได้ / ลืมใส่รหัสผ่าน = เข้าไม่ได้
    monkeypatch.setattr(config, "DASH_USERS", "Maintenance NK:n1,Maintenance SR: ,admin:other")
    assert config.dash_only_users() == {"Maintenance NK"}
    client.get("/logout")
    assert login(client, "Maintenance SR", "").status_code == 200
    assert login(client, " Maintenance NK ", "n1").status_code == 302
    assert 'class="dashonly"' in client.get("/").get_data(as_text=True)
    client.get("/logout")
    monkeypatch.setattr(config, "DASH_USERS", "Maintenance:m1,admin:other")
    assert login(client, "Maintenance", "m1").status_code == 302
    b = call(client, "getBootstrap", "", "").get_json()["result"]
    assert b["dashOnly"] and b["people"]["rows"] == [] and b["assign"]["rows"] == [] and b["day"]["att"]["saved"] == {}
    assert len(b["vehicles"]["rows"]) == 2
    d = call(client, "getDashboard", "2026-11-01", "2026-11-30").get_json()["result"]
    assert d["attendance"] == [] and [r[1:3] for r in d["vehicles"]] == [["R01", "PM"]]
    # ดูว่ามีคนแก้อะไร: เห็นเฉพาะรถ ไม่เห็นข้อมูลคน
    ch = call(client, "getChanges", "2000-01-01 00:00:00").get_json()
    assert ch["ok"] and ch["result"]["more"]   # ย้อนนานเกิน 2 วัน -> ให้โหลดใหม่ทั้งหน้า
    since = (datetime.now(service.TZ) - timedelta(hours=1)).strftime("%Y-%m-%d %H:%M:%S")
    items = call(client, "getChanges", since).get_json()["result"]["items"]
    assert [x[0] for x in items] == ["veh"] and items[0][2] == "R01" and items[0][5][0] == "PM"
    for fn, args in (("getAttendance", ["2026-11-28"]), ("getAttMonth", ["2026-11-01", "2026-11-30"]),
                     ("getVehMonth", ["2026-11-01", "2026-11-30"]),
                     ("saveAttendanceMulti", [[]]), ("getLogRange", ["att", "2026-11-01", "2026-11-30", ""])):
        r = call(client, fn, *args)
        assert r.status_code == 403 and "แดชบอร์ดรถ" in r.get_json()["error"], fn
    assert client.get("/api/export.xlsx").status_code == 403
    assert client.get("/admin").status_code == 403
    assert call(client, "getSyncStatus").get_json()["ok"]
    j = call(client, "saveVehicleLogMulti", [{"date": "2026-11-29", "key": "R02", "status": "CM", "note": ""}]).get_json()
    assert j["ok"] and service.get_vehicle_log("2026-11-29")["R02"]["by"] == "Maintenance"
    # ประวัติการแก้ไข: ดูได้แค่ของรถ
    j = call(client, "saveVehicleLogMulti", [{"date": "2026-11-28", "key": "R01", "status": "CM", "note": "ส่งอู่"}]).get_json()
    assert [r[2:6] for r in j["result"]["hist"]["rows"]] == [["h", "PM", "", "admin"], ["h", "CM", "ส่งอู่", "Maintenance"]]
    h = call(client, "getHistory", "veh", "2026-11-01", "2026-11-30", "").get_json()
    assert h["ok"] and len(h["result"]) == 2
    r = call(client, "getHistory", "att", "2026-11-01", "2026-11-30", "")
    assert r.status_code == 403


def test_table_excel(client):
    """ปุ่ม Excel ในหน้าข้อมูลคน/รถ: ได้ตารางตามที่ส่งมา (ที่กรองไว้) ตัวเลขเป็นตัวเลข เบอร์ที่ขึ้นต้น 0 คงเป็นข้อความ"""
    body = {"title": "ข้อมูลคน", "heads": ["แถว", "ชื่อ", "เบอร์โทร", "รหัส", "TOP"],
            "rows": [[4, "สมชาย", "081-1234567", "573938", "01/01/2020"], [9, "มานี", "0812345678", "", ""]],
            "marks": [[0, 4, "bad"], [5, 0, "bad"], ["x"]], "freeze": 2}
    assert client.post("/api/table.xlsx", json=body).status_code == 401          # ยังไม่ล็อกอิน
    login(client)
    r = client.post("/api/table.xlsx", json=body)
    assert r.status_code == 200 and r.mimetype.endswith("spreadsheetml.sheet")
    from openpyxl import load_workbook
    ws = load_workbook(io.BytesIO(r.data)).active
    assert ws.title == "ข้อมูลคน" and ws.freeze_panes == "C2" and ws.auto_filter.ref == "A1:E3"
    assert [c.value for c in ws[1]] == body["heads"]
    assert [c.value for c in ws[2]] == [4, "สมชาย", "081-1234567", 573938, "01/01/2020"]
    assert ws["B3"].value == "มานี" and ws["C3"].value == "0812345678"
    assert ws["E2"].fill.fgColor.rgb.endswith("F8D7DA") and ws["E3"].fill.fgColor.rgb in ("00000000", None)
    assert client.post("/api/table.xlsx", json={"heads": [], "rows": []}).status_code == 400
    assert client.post("/api/table.xlsx", json={"heads": ["a"], "rows": [[1, 2]]}).status_code == 400
    # ตารางวันทำงานรายคน (แดชบอร์ดคน): สีสถานะต่อช่อง + แถวสรุปตัวหนา + ช่องวันที่จัดกึ่งกลาง
    body = {"title": "วันทำงานรายคน", "heads": ["ชื่อ", "W", "อ 1/12", "พ 2/12"],
            "rows": [["สมชาย", 1, "W", "SL"], [], ["สรุปรายวัน"], ["ทำงาน", "", 1, 0]],
            "fills": [[0, 2, "#1a7f37", "#FFFFFF"], [0, 3, "#f5b400", "#000000"], [0, 9, "#000000"], [0, 1, "red"], ["x"]],
            "bold": [2, 3, 99, "x"], "center": 2, "freeze": 1}
    r = client.post("/api/table.xlsx", json=body)
    assert r.status_code == 200
    ws = load_workbook(io.BytesIO(r.data)).active
    assert ws["C2"].fill.fgColor.rgb.endswith("1A7F37") and ws["C2"].font.color.rgb.endswith("FFFFFF") and ws["C2"].font.bold
    assert ws["D2"].fill.fgColor.rgb.endswith("F5B400") and ws["B2"].fill.fgColor.rgb in ("00000000", None)
    assert ws["A4"].font.bold and ws["A5"].font.bold and not ws["A2"].font.bold
    assert ws["C2"].alignment.horizontal == "center" and ws["B2"].alignment.horizontal is None and ws.freeze_panes == "B2"


def test_excel(client):
    login(client)
    call(client, "saveAttendance", "2026-11-28", [{"key": "E001", "name": "สมชาย", "status": "W"}])
    r = client.get("/api/export.xlsx?from=2026-11-01&to=2026-11-30")
    assert r.status_code == 200
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(r.data))
    assert wb.sheetnames == ["ข้อมูลคน", "ข้อมูลรถ", "บันทึกวันทำงาน", "บันทึกสถานะรถ", "เป้า Driver ratio",
                             "ประวัติแก้ไขข้อมูล", "พนักงานที่ลบออก"]
    assert wb["บันทึกวันทำงาน"]["E2"].value == "W"
    assert wb["ข้อมูลคน"]["G2"].value == "สมชาย ใจดี"


def test_admin_page(client):
    login(client, "สาขา1", "pw2")
    assert client.get("/admin").status_code == 403
    client.get("/logout")
    login(client)
    html = client.get("/admin").get_data(as_text=True)
    assert "ดึงข้อมูลทั้งหมดจาก Google Sheet" in html
    assert client.post("/admin", data={"act": "skip"}).status_code == 400   # ไม่มี csrf


INFO = {"reason": "ลาออก", "note": "ย้ายบ้าน", "code": "E002", "date": "2026-12-01"}


def test_remove_person_keeps_row(fake):
    # Got 2026-12-18: ลบคน = เก็บแถวไว้ ใส่ วันออกงาน (วันที่มีผล, ปี พ.ศ. แบบในชีต) + สถานะพนักงาน + เอาออกจากช่อง พขร.ประจำรถ
    d = "2026-12-01"
    for bad, msg in (({}, "วันที่มีผล"), ({"reason": "ลาออก", "code": "E002", "date": "1/12/2026"}, "วันที่มีผล"),
                     ({"date": d}, "เหตุผล"), ({"reason": "ย้าย", "code": "E002", "date": d}, "เหตุผล"),
                     ({"reason": "อื่นๆ", "code": "E002", "date": d}, "หมายเหตุ"), ({"reason": "ลาออก", "date": d}, "พิมพ์รหัส"),
                     ({"reason": "ปลดออก", "code": "E001", "date": d}, "ไม่ตรง")):
        with pytest.raises(service.AppError, match=msg):
            service.delete_master_row("admin", "people", 5, "E002", bad)
    r = service.delete_master_row("admin", "people", 5, "E002", INFO)
    assert [(x["row"], x["key"]) for x in r["master"]["rows"]] == [(4, "E001"), (5, "E002"), (6, "ชื่อ:มานี มีนา")]
    c = r["master"]["col"]
    assert r["master"]["rows"][1]["cells"][c["LEAVE"]] == "01/12/2569" and r["master"]["rows"][1]["cells"][c["ESTATUS"]] == "ลาออก"
    assert r["eff"] == d and r["freed"] == ["รถ R01 พขร.2"]
    assert r["removed"][0][3] == "สมศักดิ์ รักงาน" and r["removed"][0][8:] == [d, True]
    assert db.query("select code, name, vno, reason, note, by, eff, kept, slot_done from people_removed") == [
        {"code": "E002", "name": "สมศักดิ์ รักงาน", "vno": "R01", "reason": "ลาออก", "note": "วันที่มีผล 01/12/2569 · ย้ายบ้าน",
         "by": "admin", "eff": d, "kept": True, "slot_done": True}]
    with pytest.raises(service.AppError, match="ออกแล้ว"):   # ลบซ้ำไม่ได้
        service.delete_master_row("admin", "people", 5, "E002", INFO)
    flush(fake)
    rem = fake.get("พนักงานที่ลบออก", "A1:H")
    assert rem[0] == config.REMOVED_HEADERS and rem[1][1:7] == [
        "admin", "E002", "สมศักดิ์ รักงาน", "R01", "ลาออก", "วันที่มีผล 01/12/2569 · ย้ายบ้าน"]
    assert fake.get("ข้อมูลคน", "F4:G6") == [["สมชาย ใจดี", "E001"], ["สมศักดิ์ รักงาน", "E002"], ["มานี มีนา"]]   # แถวยังอยู่
    assert fake.get("ข้อมูลคน", "U5:V5") == [["01/12/2569", "ลาออก"]]
    assert [x[0] if x else "" for x in fake.get("พขร.ประจำรถ", "F4:F5")] + [""] * 0 in (["สมชาย ใจดี", ""], ["สมชาย ใจดี"])
    p = service.read_master("people")
    assert p["rows"][1]["cells"][p["col"]["LEAVE"]] == "01/12/2569"     # ดึงจากชีตกลับมาแล้วยังตรง


def test_remove_person_future_date(fake, monkeypatch):
    # วันที่มีผลในอนาคต: ยังอยู่ช่องรถจนถึงวันนั้น แล้ว cron / เปิดเว็บ เอาออกให้
    monkeypatch.setattr(service, "today_", lambda: "2026-12-10")
    r = service.delete_master_row("admin", "people", 5, "E002", {**INFO, "reason": "อื่นๆ", "note": "ย้ายไปสาขาอื่น", "date": "2026-12-20"})
    assert r["freed"] == [] and service.apply_due_departures() == []
    a = service.read_master("assign")
    assert a["rows"][1]["cells"][a["col"]["NAME"]] == "สมศักดิ์ รักงาน"
    monkeypatch.setattr(service, "today_", lambda: "2026-12-20")
    assert service.apply_due_departures() == ["รถ R01 พขร.2"]
    assert service.apply_due_departures() == []
    a = service.read_master("assign")
    assert a["rows"][1]["cells"][a["col"]["NAME"]] == ""
    flush(fake)
    assert fake.get("ข้อมูลคน", "U5:V5") == [["20/12/2569", "ออก (ย้ายไปสาขาอื่น)"]]


def test_remove_person_needs_leave_columns(fake):
    hdr = fake.book["ข้อมูลคน"].rows[2]
    del hdr[-2:]
    sync.import_all(sh=fake, force=True)
    with pytest.raises(service.AppError, match="วันออกงาน"):
        service.delete_master_row("admin", "people", 5, "E002", INFO)


def test_add_then_remove_in_order(fake):
    service.add_master_row("admin", "people", "E001", {"5": "ใหม่ มากมาย", "6": "E010"})
    service.delete_master_row("admin", "people", 6, "E002", INFO)     # E002 ถูกดันไปแถว 6
    flush(fake)
    assert [r[0] if r else "" for r in fake.get("ข้อมูลคน", "G4:G6")] == ["E010", "E001", "E002"]
    assert fake.get("ข้อมูลคน", "U6:V6") == [["01/12/2569", "ลาออก"]]
    assert fake.get("ข้อมูลคน", "F7")[0] == ["มานี มีนา"]


def test_remove_conflict_when_sheet_changed(fake):
    service.delete_master_row("admin", "people", 5, "E002", INFO)
    fake.update_values([("'ข้อมูลคน'!G5", [["E999"]])])        # มีคนแก้ในชีตโดยตรง
    r = sync.flush(sh=fake)
    assert not r["ok"]
    assert fake.get("ข้อมูลคน", "G5")[0] == ["E999"]
    assert fake.get("ข้อมูลคน", "U5:V5") in ([], [[]])          # ไม่เขียนลงแถวผิดคน


def test_delete_admin_only(client):
    login(client, "สาขา1", "pw2")
    j = call(client, "deleteMasterRow", "people", 5, "E002", INFO).get_json()
    assert not j["ok"] and "ผู้ดูแล" in j["error"]
    client.get("/logout")
    login(client)
    j = call(client, "deleteMasterRow", "people", 5, "E002").get_json()      # หน้าเว็บเก่าที่ไม่ส่งวันที่/เหตุผล
    assert not j["ok"] and "วันที่มีผล" in j["error"]
    j = call(client, "deleteMasterRow", "people", 5, "E002", INFO).get_json()
    assert j["ok"] and len(j["result"]["master"]["rows"]) == 3
    # รถ: ลบได้เหมือนเดิม (ไม่ต้องมีเหตุผล) · คอลัมน์ "กลุ่มรถ" อ่านเป็น GROUP
    assert service.read_master("vehicles")["col"]["GROUP"] == 8


def test_assign_import_and_move(fake):
    a = service.read_master("assign")
    assert [(x["row"], x["key"], x["cells"][5]) for x in a["rows"]] == [
        (4, "R01|1", "สมชาย ใจดี"), (5, "R01|2", "สมศักดิ์ รักงาน"), (6, "R02|1", "มานี มีนา"), (7, "R02|2", "")]
    # ย้าย สมศักดิ์ จาก R01 ช่อง 2 ไป R02 ช่อง 2
    r = service.assign_driver("admin", 7, "R02|2", "สมศักดิ์ รักงาน")
    assert r["moved"] and [x["cells"][5] for x in r["assign"]["rows"]] == ["สมชาย ใจดี", "", "มานี มีนา", "สมศักดิ์ รักงาน"]
    p = {x["cells"][5]: x["cells"] for x in r["people"]["rows"]}
    assert (p["สมศักดิ์ รักงาน"][3], p["สมศักดิ์ รักงาน"][4]) == ("R02", "2")   # เบอร์รถของคนเปลี่ยนทันที
    with pytest.raises(service.AppError):
        service.assign_driver("admin", 5, "R01|2", "ไม่มีคนนี้")
    with pytest.raises(service.AppError):
        service.assign_driver("admin", 5, "R02|9", "")                        # ช่องไม่ตรง
    flush(fake)
    assert [r[0] if r else "" for r in fake.get("พขร.ประจำรถ", "F4:F7")] == ["สมชาย ใจดี", "", "มานี มีนา", "สมศักดิ์ รักงาน"]
    # เอาคนออก
    service.assign_driver("admin", 4, "R01|1", "")
    flush(fake)
    assert fake.get("พขร.ประจำรถ", "F4")[0:1] in ([], [[]])
    assert len(fake.get("ประวัติแก้ไขข้อมูล", "A2:H")) == 3


def test_assign_conflict(fake):
    service.assign_driver("admin", 7, "R02|2", "สมชาย ใจดี")
    fake.update_values([("'พขร.ประจำรถ'!D7", [["R09"]])])
    r = sync.flush(sh=fake)
    assert not r["ok"] and "R02|2" in r["error"]


def test_assign_add_slot(fake):
    with pytest.raises(service.AppError):     # ช่องซ้ำ
        service.add_master_row("admin", "assign", "R01|1", {"3": "R01", "4": "1"})
    with pytest.raises(service.AppError):     # ไม่มีรถนี้
        service.add_master_row("admin", "assign", "R01|1", {"3": "R99", "4": "1"})
    with pytest.raises(service.AppError):     # คนนี้มีรถแล้ว
        service.add_master_row("admin", "assign", "R01|1", {"3": "R01", "4": "3", "5": "มานี มีนา"})
    with pytest.raises(service.AppError):     # ไม่กรอกลำดับ
        service.add_master_row("admin", "assign", "R01|1", {"3": "R01"})
    r = service.add_master_row("admin", "assign", "R01|1", {"3": "R02", "4": "3"})
    assert [x["key"] for x in r["master"]["rows"]][:2] == ["R02|3", "R01|1"]
    flush(fake)
    assert fake.get("พขร.ประจำรถ", "D4:F5") == [["R02", "3"], ["R01", "1", "สมชาย ใจดี"]]
    service.assign_driver("admin", 4, "R02|3", "สมศักดิ์ รักงาน")     # ย้ายเข้าช่องใหม่ (ช่องเดิมแถว 6 ว่าง)
    flush(fake)
    assert fake.get("พขร.ประจำรถ", "F4:F6") == [["สมศักดิ์ รักงาน"], ["สมชาย ใจดี"]]


def test_delete_assign_vehicle(fake):
    with pytest.raises(service.AppError):
        service.delete_assign_vehicle("admin", "R01", ["R01|1"])          # ข้อมูลไม่ตรง (มี 2 ช่อง)
    r = service.delete_assign_vehicle("admin", "R01", ["R01|1", "R01|2"])
    assert r["deleted"] == 2 and [x["key"] for x in r["assign"]["rows"]] == ["R02|1", "R02|2"]
    assert [x["row"] for x in r["assign"]["rows"]] == [4, 5]
    p = {x["cells"][5]: x["cells"] for x in r["people"]["rows"]}
    assert p["สมชาย ใจดี"][3] == "" and p["มานี มีนา"][3] == "R02"
    flush(fake)
    assert fake.get("พขร.ประจำรถ", "D4:F5") == [["R02", "1", "มานี มีนา"], ["R02", "2"]]
    assert fake.get("ข้อมูลรถ", "B4:B5") == [["R01"], ["R02"]]                # ข้อมูลรถไม่ถูกลบ


def test_delete_assign_vehicle_admin_only(client):
    login(client, "สาขา1", "pw2")
    j = call(client, "deleteAssignVehicle", "R01", ["R01|1", "R01|2"]).get_json()
    assert not j["ok"] and "ผู้ดูแล" in j["error"]


# ---------------------------------------------------------------- ประวัติจากตารางรายวันในชีตข้อมูลรถ
def test_grid_map_status():
    from app.grid import map_status
    assert map_status("") is None and map_status(" - ") is None
    assert map_status("กำลังปฏิบัติงาน") == ("ปฏิบัติงาน", "")
    assert map_status("CM ค้าง") == ("CM", "CM ค้าง")
    assert map_status("CM") == ("CM", "")
    assert map_status("PM ชุดใหญ่") == ("PM", "PM ชุดใหญ่")
    assert map_status("รถช่วยคลังSU") == ("ช่วยคลัง", "รถช่วยคลังSU")
    assert map_status("คลังKKยืมใช้")[0] == "คลังยืม"
    assert map_status("สังกัดอื่นใช้งาน")[0] == "คลังยืม"
    assert map_status("ซ่อม GPS")[0] == "ซ่อม+เช็ค GPS"
    assert map_status("จอดระงับGPSชั่วคราว") == ("จอด", "จอดระงับGPSชั่วคราว")
    assert map_status("ตรวจเช็ครถเตรียมส่งต่างคลัง")[0] == "เช็คสภาพรถ"
    assert map_status("ซ่อมอุบัติเหตุ") == ("ซ่อมอุบัติเหตุ", "")
    assert map_status("BreakDown") == ("BreakDown", "")
    assert map_status("วัดน้ำ") == ("PM", "วัดน้ำ")
    for x in ("สำรอง", "รองาน", "จอดไม่มีคนขับ", "ติดราวกันตก"):
        assert map_status(x)[0] == "จอด"


def _put_grid(fake):
    sh = fake.book["ข้อมูลรถ"]
    sh.cols = 30
    c = 21   # คอลัมน์ V = 1 ก.ย. หัว
    cells = {(0, c): "สถานะรถซ่อม ประจำเดือน กันยายน 2026", (1, c): "01 - ก.ย.", (1, c + 2): "02 - ก.ย.",
             (2, c): "หัว", (2, c + 1): "หาง", (2, c + 2): "หัว", (2, c + 3): "หาง",
             (3, c): "กำลังปฏิบัติงาน", (3, c + 1): "CM ค้าง", (3, c + 2): "PM ชุดใหญ่", (3, c + 3): "สำรอง",
             (4, c): "คลังKKยืมใช้", (4, c + 1): "สำรอง", (4, c + 2): "", (4, c + 3): ""}
    for (r, cc), v in cells.items():
        sh.set(r, cc, FakeSheet.mk(v))


def test_grid_import(fake):
    from app import grid
    _put_grid(fake)
    service.save_vehicle_log("admin", "2026-09-02", [{"key": "R01", "status": "ปฏิบัติงาน"}])   # มีในเว็บแล้ว -> ไม่ทับ
    flush(fake)
    pv = grid.import_grid("admin", "2026-09-01", "2026-09-30", sh=fake)
    assert (pv["from"], pv["to"], pv["days"], pv["vehicles"]) == ("2026-09-01", "2026-09-02", 2, 2)
    assert (pv["new"], pv["skipped"], pv["applied"]) == (2, 1, False)
    assert ["CM ค้าง", "CM", 1] in pv["map"]
    assert db.one("select count(*) as n from vehicle_log")["n"] == 1          # ดูตัวอย่างยังไม่บันทึก

    r = grid.import_grid("admin", "2026-09-01", "2026-09-30", apply=True, sh=fake)
    assert r["applied"] and r["new"] == 2
    v = service.get_vehicle_log("2026-09-01")
    assert (v["R01"]["status"], v["R01"]["note"], v["R01"]["tstatus"], v["R01"]["tnote"]) == ("ปฏิบัติงาน", "", "CM", "CM ค้าง")
    assert (v["R02"]["status"], v["R02"]["note"], v["R02"]["tstatus"]) == ("คลังยืม", "คลังKKยืมใช้", "")   # R02 ไม่มีหาง
    assert service.get_vehicle_log("2026-09-02")["R01"]["status"] == "ปฏิบัติงาน"                       # ไม่ถูกทับ
    flush(fake)
    rows = fake.get("บันทึกสถานะรถ", "A2:H")
    assert ["2026-09-01", "R01", "70-1111", "ปฏิบัติงาน", "", "70-2222", "CM", "CM ค้าง"] in rows
    assert len(rows) == 3
    # นำเข้าซ้ำ = ไม่มีรายการใหม่
    assert grid.import_grid("admin", "2026-09-01", "2026-09-30", apply=True, sh=fake)["new"] == 0
    with pytest.raises(service.AppError):
        grid.import_grid("admin", "2026-10-01", "2026-10-31", sh=fake)


def test_apply_log_bulk_sorted(fake):
    from datetime import date, timedelta
    service.save_vehicle_log("admin", "2026-11-28", [{"key": "R01", "status": "ปฏิบัติงาน"}])
    flush(fake)
    keys = []
    with db.conn().cursor() as cur:
        for i in range(260):
            d = (date(2026, 1, 1) + timedelta(days=i)).isoformat()
            for k in ("R01", "R02"):
                cur.execute("insert into vehicle_log (date, key, status, by, at) values (%s,%s,'จอด','x','y')", (d, k))
                keys.append((d, k))
    sync.apply_log(fake, "veh", keys + keys[:50])      # มีซ้ำได้
    rows = fake.get("บันทึกสถานะรถ", "A2:B")
    assert len(rows) == 521
    assert rows[0] == ["2026-01-01", "R01"] and rows[-1] == ["2026-11-28", "R01"]   # เรียงตามวันที่แล้ว


def test_vehicle_summary_rows_are_not_vehicles(fake):
    """แถวสรุปใต้ตารางรถ (คอลัมน์เบอร์รถเป็น CM, สำรอง ...) ต้องไม่ถูกนับเป็นรถ"""
    from psycopg.types.json import Jsonb
    from app import grid
    _put_grid(fake)
    sh = fake.book["ข้อมูลรถ"]
    sh.set(7, 0, FakeSheet.mk("สถานะรถใช้งาน (หน่วย : คัน)"))
    sh.set(8, 0, FakeSheet.mk("     "))
    sh.set(8, 1, FakeSheet.mk("CM"))
    sh.set(8, 21, FakeSheet.mk("3"))
    sh.set(8, 22, FakeSheet.mk("5"))
    # ฐานข้อมูลเดิมที่เคยดึงแถวสรุปมาเป็นรถ
    db.execute("insert into master_rows (kind, row_no, key, cells, formula_cols) values ('vehicles', 9, 'CM', %s, %s)",
               (Jsonb(["", "CM"] + [""] * 17), Jsonb([])))
    pv = grid.import_grid("admin", "2026-09-01", "2026-09-30", sh=fake)
    assert pv["vehicles"] == 2 and all(t not in ("3", "5") for t, _, _ in pv["map"])
    assert sync.reload_master("vehicles", sh=fake) == 2
    assert [r["key"] for r in service.read_master("vehicles")["rows"]] == ["R01", "R02"]
    service.save_vehicle_log("admin", "2026-09-05", [{"key": "R01", "status": "จอด"}])
    with pytest.raises(service.AppError):          # มีรายการค้าง -> ต้องส่งไปชีตก่อน
        sync.reload_master("vehicles", sh=fake)


def test_vehicle_streaks(fake):
    """ติดต่อกันกี่วัน: นับเฉพาะวันที่มีบันทึก วันว่างไม่ตัดช่วง และนับข้ามช่วงที่เลือกได้"""
    save = lambda d, s, t="": service.save_vehicle_log("admin", d, [{"key": "R01", "status": s, "tstatus": t or s}])  # noqa: E731
    save("2026-10-20", "ปฏิบัติงาน")
    save("2026-10-25", "จอด")
    save("2026-10-28", "CM", "ปฏิบัติงาน")
    save("2026-11-01", "PM", "ปฏิบัติงาน")      # CM -> PM ยังเป็นกลุ่มไม่พร้อม
    save("2026-11-05", "ซ่อมอุบัติเหตุ", "จอด")   # 2-4 พ.ย. ไม่มีบันทึก ไม่ตัดช่วง
    service.save_vehicle_log("admin", "2026-11-05", [{"key": "R02", "status": "ช่วยคลัง"}])
    d = service.get_dashboard("2026-11-01", "2026-11-05")
    st = d["streaks"]
    assert st["R01"]["h"] == ["bad", "2026-10-25", "2026-11-05"]   # จอด 25 ต.ค. ก็เป็นไม่พร้อม (Got 2026-12-18)
    assert st["R01"]["t"] == ["bad", "2026-11-05", "2026-11-05"]
    assert st["R02"]["h"] == ["ok", "2026-11-05", "2026-11-05"]
    assert "t" not in st["R02"]
    # ดูถึงวันที่ 30 ต.ค. -> ไม่พร้อม (จอด แล้ว CM) ตั้งแต่ 25 ต.ค.
    assert service.get_dashboard("2026-10-01", "2026-10-30")["streaks"]["R01"]["h"] == ["bad", "2026-10-25", "2026-10-28"]


def test_grid_push_from_web(fake):
    """บันทึกสถานะรถในเว็บ -> เขียนลงตารางรายวันในชีตข้อมูลรถ"""
    from app import grid
    _put_grid(fake)
    sh = fake.book["ข้อมูลรถ"]
    c = 21
    sh.set(1, c + 4, FakeSheet.mk("03 - ก.ย."))
    sh.set(1, c + 6, FakeSheet.mk("04 - ก.ย."))
    fake.validation = ["กำลังปฏิบัติงาน", "สำรอง", "PM ชุดเล็ก", "PM ชุดใหญ่", "CM", "CM ค้าง", "สังกัดอื่นใช้งาน",
                       "คลังKKยืมใช้", "เช็คสภาพรถ", "รถช่วยคลังSU", "ซ่อม GPS"]
    cell = lambda r, cc: render(sh.cell(r, cc), "FORMATTED_VALUE")  # noqa: E731
    # 03 ก.ย.: หัว CM (วันก่อนเป็น "PM ชุดใหญ่" คนละสถานะ -> คำมาตรฐาน CM), หาง จอด (วันก่อน "สำรอง" -> ใช้ต่อ)
    #          R02 คลังยืม (วันก่อนเป็น "คลังKKยืมใช้" ย้อนไป 2 วัน -> ใช้ต่อ), หางของ R02 ไม่มี -> ไม่เขียน
    service.save_vehicle_log("admin", "2026-09-03", [
        {"key": "R01", "status": "CM", "note": "ระบบลม", "tstatus": "จอด"},
        {"key": "R02", "status": "คลังยืม", "tstatus": "จอด"}])
    flush(fake)
    assert (cell(3, c + 4), cell(3, c + 5)) == ("CM", "สำรอง")
    assert (cell(4, c + 4), cell(4, c + 5)) == ("คลังKKยืมใช้", "")
    # 04 ก.ย.: หมายเหตุเป็นคำในดรอปดาวน์ -> ใช้หมายเหตุ / ช่วยคลังไม่มีคำที่ตรง -> ไม่เขียน
    sh.set(4, c + 6, FakeSheet.mk("กำลังปฏิบัติงาน"))
    service.save_vehicle_log("admin", "2026-09-04", [
        {"key": "R01", "status": "CM", "note": "CM ค้าง", "tstatus": "ปฏิบัติงาน"},
        {"key": "R02", "status": "ช่วยคลัง"}])
    flush(fake)
    assert (cell(3, c + 6), cell(3, c + 7)) == ("CM ค้าง", "กำลังปฏิบัติงาน")
    assert cell(4, c + 6) == "กำลังปฏิบัติงาน"           # ไม่มีคำในดรอปดาวน์ -> ไม่ทับ
    # ส่งซ้ำทั้งช่วง: ของเดิมตรงกันแล้ว ไม่เขียนซ้ำ / วันที่ไม่มีคอลัมน์ บอกไว้
    service.save_vehicle_log("admin", "2026-10-01", [{"key": "R01", "status": "จอด"}])
    flush(fake)
    r = grid.push_grid("2026-09-01", "2026-10-01", sh=fake)
    assert r["written"] == 0 and r["nocol"] == ["2026-10-01"] and r["noopt"] == 1
    # รถไม่มีหัวหน้างาน -> ไม่เขียน
    # มีคนแทรกแถวบนสุดของชีตข้อมูลรถ -> ยังหาวันที่และแถวของรถเจอ
    sh.rows.insert(0, [])
    sh.row_count += 1
    service.save_vehicle_log("admin", "2026-09-03", [{"key": "R02", "status": "CM", "tstatus": ""}])
    flush(fake)
    assert cell(5, c + 4) == "CM"
    sh.rows.pop(0)
    sh.row_count -= 1
    db.execute("update master_rows set cells = jsonb_set(cells, '{0}', '\"\"') where kind='vehicles' and key='R01'")
    service.save_vehicle_log("admin", "2026-09-04", [{"key": "R01", "status": "PM", "tstatus": "PM"}])
    flush(fake)
    assert cell(3, c + 6) == "CM ค้าง"


def test_extra_user_env_vars(monkeypatch):
    """ค่าลับใน Vercel แก้ต่อท้ายไม่ได้ -> เพิ่มยูสเป็นตัวแปรใหม่ APP_USERS_2 ได้ ยูสเดิมยังอยู่"""
    monkeypatch.setenv("APP_USERS", "u1:a,u2:b")
    monkeypatch.setenv("APP_USERS_2", ",u3:c,")
    monkeypatch.setenv("APP_USERS_X", "")
    monkeypatch.setenv("DASH_USERS_2", "d1:x")
    assert config._parse_users(config._env_group("APP_USERS")) == {"u1": "a", "u2": "b", "u3": "c"}
    assert config._parse_users(config._env_group("DASH_USERS")).get("d1") == "x"


def test_user_renames(client, monkeypatch):
    # เปลี่ยนชื่อ Maintenance -> Maintenance NK (รหัสเดิม) + Maintenance SR ใช้รหัสเดียวกัน (Got 2026-12-07)
    monkeypatch.setattr(config, "DASH_USERS", "Maintenance:m1,admin:other")
    assert config.dash_only_users() == {"Maintenance NK", "Maintenance SR"}
    assert config.users()["Maintenance NK"] == config.users()["Maintenance SR"] == "m1"
    assert login(client, "Maintenance", "m1").status_code == 200
    assert login(client, "Maintenance SR", "m1").status_code == 302
    assert 'class="dashonly"' in client.get("/").get_data(as_text=True)
    client.get("/logout")
    assert login(client, "  maintenance   nk ", "m1").status_code == 302      # ตัวเล็ก/เว้นวรรคเกิน ได้
    assert 'class="dashonly"' in client.get("/").get_data(as_text=True)
    client.get("/logout")
    assert login(client, "MAINTENANCE NK", "M1").status_code == 200           # รหัสผ่านต้องตรงทุกตัว
    assert config.find_user("maintenance", config.users()) is None
    login(client)
    page = client.get("/admin").get_data(as_text=True)
    assert "Maintenance NK" in page and "Maintenance SR" in page and "ดูแดชบอร์ดรถอย่างเดียว" in page and "m1" not in page
    # ถ้าตั้งชื่อใหม่/รหัสของตัวเองไว้ใน env แล้ว ใช้ของ env และชื่อเดิมยังเข้าไม่ได้
    monkeypatch.setattr(config, "DASH_USERS", "Maintenance:m1,Maintenance NK:n2,Maintenance SR:s3")
    u = config.users()
    assert u["Maintenance NK"] == "n2" and u["Maintenance SR"] == "s3" and "Maintenance" not in u


# ---------------------------------------------------------------- อัพงานการทำงาน รถ/คน (Got 2026-12-08)
JOB_HEAD = ["ประเภทงาน", "รอบงาน", "Reference No.", "วันที่เวลาโหลด (Planned)", "ต้นทาง", "วันที่เวลาจัดส่ง (Planned)",
            "ลำดับปลายทาง", "รหัสปลายทาง", "ปลายทาง", "คลังรับผิดชอบ", "เบอร์รถ", "ทะเบียนหัว", "ทะเบียนหาง",
            "ชื่อพขร. 1", "ชื่อพขร. 2", "รหัสพขร. 1", "รหัสพขร. 2", "เบอร์โทรพขร. 1", "เบอร์โทรพขร. 2", "จำนวนพขร."]


def job_file(name, rows):
    import base64
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(JOB_HEAD)
    for r in rows:
        ws.append(r)
    b = io.BytesIO()
    wb.save(b)
    return {"name": name, "data": base64.b64encode(b.getvalue()).decode()}


def jrow(vno, head, tail, dest, seq=1.0, n1="", n2="", c1=None, c2=None, when="2026-12-08 09:00", ref="REF", typ="โอนคลัง",
         rnd=None):
    from datetime import datetime
    w = datetime.fromisoformat(when) if when else None
    return [typ, rnd, ref, w, "TOP", w, seq, "Z01", dest, "Fleet SR", vno, head, tail, n1, n2, c1, c2, "", "", 2]


def test_job_upload(client):
    from psycopg.types.json import Jsonb
    r = db.one("select cells from master_rows where kind='vehicles' and key='R01'")
    cells = list(r["cells"]) + [""] * 10
    cells[8] = "Fleer SR"   # R01 อยู่กลุ่ม Fleet SR, R02 ไม่ใช่
    db.execute("update master_rows set cells=%s where kind='vehicles' and key='R01'", (Jsonb(cells),))
    login(client)
    service.save_attendance_multi("admin", [{"date": "2026-12-08", "key": "E002", "name": "สมศักดิ์ รักงาน", "status": "SL", "note": "ป่วย"}])
    f1 = job_file("งานโอนคลัง.xlsx", [   # ชื่อไฟล์ไม่มีวันที่ -> ใช้วันที่โหลดในแต่ละแถว
        jrow("R01", "กท70-1111", "70-2222", "คลังขอนแก่น", seq=2.0, n1="สมชาย ใจดี", c1="E001"),
        jrow(None, "กท70-1111", "70-2222", "คลังปักธงชัย", seq=1.0, n1="สมชาย ใจดี", c1="E001",
             n2="นาย สมศักดิ์ รักงาน"),                       # ไม่มีเบอร์รถ -> หาด้วยทะเบียนหัว / คนไม่มีรหัส -> หาด้วยชื่อ
        jrow("R02", "70-3333", "-", "ปั๊มศรีราชา", n1="มานี มีนา", ref="T2", typ="สถานี"),   # R02 ไม่ใช่ Fleet SR -> ไม่บันทึกรถ (คนบันทึก)
        jrow(999.0, "กท70-9999", "70-0000", "คลังลำปาง", n1="คนนอก ระบบ", c1=99999.0, ref="T3"),
        jrow("R01", "", "", "ไม่มีวันที่", when=None),
    ])
    bad = {"name": "ไม่ใช่excel.xlsx", "data": "aGVsbG8="}
    j = call(client, "previewJobFiles", [f1, bad], "").get_json()
    assert j["ok"], j
    res = j["result"]
    assert res["files"][1]["error"] and res["files"][0]["rows"] == 5 and res["dates"] == ["2026-12-08"]
    [v] = res["vehicles"]
    assert v["key"] == "R01" and v["action"] == "new" and v["dest"] == "คลังปักธงชัย / คลังขอนแก่น"
    assert v["entry"] == {"date": "2026-12-08", "key": "R01", "head": "70-1111", "tail": "70-2222", "status": "ปฏิบัติงาน",
                          "note": "คลังปักธงชัย / คลังขอนแก่น", "tstatus": "ปฏิบัติงาน", "tnote": "คลังปักธงชัย / คลังขอนแก่น"}
    assert [m["vno"] for m in res["nonFleet"]] == ["R02"]
    assert {m["vno"] for m in res["missVehicles"]} == {"999", "R01"}            # 999 ไม่มีในข้อมูลรถ / แถวไม่มีวันที่
    assert any("วันที่" in m["why"] for m in res["missVehicles"])
    ppl = {p["key"]: p for p in res["people"]}
    assert ppl["E001"]["action"] == "new" and ppl["E001"]["entry"]["status"] == "W" and ppl["E001"]["by"] == "รหัส"
    assert ppl["E001"]["entry"]["note"] == "คลังปักธงชัย / คลังขอนแก่น" and ppl["E001"]["entry"]["vno"] == "R01"
    assert ppl["E002"]["action"] == "other" and ppl["E002"]["by"] == "ชื่อ" and ppl["E002"]["old"]["status"] == "SL"
    assert ppl["E002"]["entry"]["status"] == "W"                                  # ถ้าติ๊กทับ
    assert ppl["ชื่อ:มานี มีนา"]["entry"]["note"] == "ปั๊มศรีราชา"
    assert [m["code"] for m in res["missPeople"]] == ["99999"]
    assert res["left"] == [{"date": "2026-12-08", "vehicles": 0, "people": 0}]
    # สรุปงาน: โอนคลัง = R01 (2 จุดส่ง ทะเบียน/เบอร์รถ = คันเดียวกัน) + 999 / สถานี = R02 (ไม่ใช่ Fleet SR ก็นับ)
    assert res["summary"] == [{"date": "2026-12-08", "rows": [
        {"type": "โอนคลัง", "vehicles": 2, "trips": 2, "stops": 3},
        {"type": "สถานี", "vehicles": 1, "trips": 1, "stops": 1}],
        "total": {"vehicles": 3, "trips": 3, "stops": 4}}]
    # บันทึก (หน้าเว็บส่งเฉพาะที่ติ๊ก: ใหม่) แล้วอ่านใหม่ = บันทึกแล้ว
    assert call(client, "saveVehicleLogMulti", [v["entry"]]).get_json()["ok"]
    assert call(client, "saveAttendanceMulti", [ppl["E001"]["entry"]]).get_json()["ok"]
    assert service.get_vehicle_log("2026-12-08")["R01"]["note"] == "คลังปักธงชัย / คลังขอนแก่น"
    res = call(client, "previewJobFiles", [f1], "").get_json()["result"]
    assert res["vehicles"][0]["action"] == "same" and {p["key"]: p["action"] for p in res["people"]}["E001"] == "same"
    # ไฟล์ที่ 2 วันเดียวกัน = เพิ่มปลายทางต่อท้าย ไม่ลบของเดิม
    f2 = job_file("2026-12-08_สถานี.xlsx", [jrow("R01", "กท70-1111", "70-2222", "ลำปาง", c1=None, n1="สมชาย ใจดี")])
    res = call(client, "previewJobFiles", [f2], "").get_json()["result"]
    assert res["vehicles"][0]["action"] == "add"
    assert res["vehicles"][0]["entry"]["note"] == "คลังปักธงชัย / คลังขอนแก่น / ลำปาง"
    assert res["people"][0]["action"] == "add" and res["people"][0]["entry"]["note"] == "คลังปักธงชัย / คลังขอนแก่น / ลำปาง"
    # ชื่อไฟล์มีวันที่ -> ไม่ใช้ช่องลงวันที่ (Got 2026-12-14 ยึดวันที่ในไฟล์) แจ้งว่าไม่ได้ใช้
    res = call(client, "previewJobFiles", [f2], "2026-12-09").get_json()["result"]
    assert res["dates"] == ["2026-12-08"] and res["files"][0]["ignored"] == "2026-12-09"
    assert res["files"][0]["dsrc"] == "ชื่อไฟล์"
    f2 = dict(f2, name="สถานี.xlsx")   # ไม่มีวันที่ในชื่อไฟล์ -> ใช้ช่องลงวันที่ได้
    # รถมีสถานะอื่นอยู่ (CM) -> ไม่ทับ เว้นแต่ติ๊ก
    service.save_vehicle_log_multi("admin", [{"date": "2026-12-09", "key": "R01", "status": "CM", "note": "ซ่อมแอร์"}])
    res = call(client, "previewJobFiles", [f2], "2026-12-09").get_json()["result"]
    assert res["files"][0]["dsrc"] == "ช่องลงวันที่" and not res["files"][0]["ignored"]
    assert res["vehicles"][0]["action"] == "other" and res["vehicles"][0]["old"]["status"] == "CM"
    assert res["vehicles"][0]["entry"]["status"] == "ปฏิบัติงาน" and res["vehicles"][0]["entry"]["note"] == "ลำปาง"
    # ลงวันที่เอง เป็นวันอาทิตย์ -> คน = WH
    res = call(client, "previewJobFiles", [f2], "2026-12-13").get_json()["result"]
    assert res["dates"] == ["2026-12-13"] and res["people"][0]["entry"]["status"] == "WH"
    assert call(client, "saveAttendanceMulti", [res["people"][0]["entry"]]).get_json()["ok"]
    # ผิดรูปแบบ
    assert "อย่างน้อย" in call(client, "previewJobFiles", [], "").get_json()["error"]
    assert "วันที่" in call(client, "previewJobFiles", [f2], "13/12/2026").get_json()["error"]


def test_job_replace(client):
    """อัพไฟล์ batch เดิม (วันที่ + ประเภทงาน + รอบ) ซ้ำ = แทนของเดิม ไม่แตะที่กรอกมือ"""
    from psycopg.types.json import Jsonb
    for k in ("R01", "R02"):
        r = db.one("select cells from master_rows where kind='vehicles' and key=%s", (k,))
        cells = list(r["cells"]) + [""] * 10
        cells[8] = "Fleet SR"
        db.execute("update master_rows set cells=%s where kind='vehicles' and key=%s", (Jsonb(cells), k))
    login(client)
    service.save_attendance_multi("admin", [{"date": "2026-12-08", "key": "E002", "name": "สมศักดิ์ รักงาน", "status": "SL", "note": "ป่วย"}])
    vlog = lambda k: service.get_vehicle_log("2026-12-08").get(k)  # noqa: E731
    att = lambda k: service.get_attendance("2026-12-08").get(k)    # noqa: E731
    def run(files, d="", skip=()):
        res = call(client, "previewJobFiles", files, d).get_json()["result"]
        jk = lambda e: f'{e["date"]}|{e["key"]}'  # noqa: E731
        vk = [jk(e) for e in res["vehicles"] if e["action"] in ("new", "add", "drop") and e["key"] not in skip]
        pk = [jk(e) for e in res["people"] if e["action"] in ("new", "add", "drop") and e["key"] not in skip]
        j = call(client, "saveJobUpload", files, d, vk, pk).get_json()
        assert j["ok"], j
        return res, j["result"]

    # A: โอนคลัง รอบ 1
    fa = job_file("โอนคลัง.xlsx", [jrow("R01", "กท70-1111", "70-2222", "คลังB", seq=2.0, c1="E001", ref="A1"),
                                   jrow("R01", "กท70-1111", "70-2222", "คลังA", seq=1.0, c1="E001", ref="A1"),
                                   jrow("R02", "70-3333", "-", "ปั๊มX", n1="มานี มีนา", ref="A2")])
    res, out = run([fa])
    assert {e["key"]: e["action"] for e in res["vehicles"]} == {"R01": "new", "R02": "new"}
    assert vlog("R01")["note"] == "คลังA / คลังB" and vlog("R01")["tnote"] == "คลังA / คลังB"
    assert vlog("R02")["note"] == "ปั๊มX" and att("E001")["note"] == "คลังA / คลังB" and att("ชื่อ:มานี มีนา")["status"] == "W"
    assert out["veh"]["saved"] == 2 and len(out["pEntries"]) == 2
    assert out["by"].endswith(" (อัพไฟล์)") and vlog("R01")["by"] == out["by"] and att("E001")["by"] == out["by"]
    # B: สถานี รอบ 1 (คนละประเภทงาน) = รวมปลายทาง ไม่แทน
    fb = job_file("สถานี.xlsx", [jrow("R01", "กท70-1111", "70-2222", "ปั๊มY", c1="E001", ref="B1", typ="สถานี")])
    res, _ = run([fb])
    assert res["vehicles"][0]["action"] == "add"
    assert vlog("R01")["note"] == "คลังA / คลังB / ปั๊มY" and att("E001")["note"] == "คลังA / คลังB / ปั๊มY"
    # หมายเหตุที่พิมพ์เอง
    service.save_attendance_multi("admin", [{**att("E001"), "date": "2026-12-08", "key": "E001", "note": "คลังA / คลังB / ปั๊มY / เบิกเงิน"}])
    # C: โอนคลัง รอบ 1 ฉบับแก้ = แทนของเดิม (R02 / มานี ไม่มีแล้ว) · ไม่ติ๊กมานี
    fc = job_file("โอนคลัง-แก้.xlsx", [jrow("R01", "กท70-1111", "70-2222", "คลังC", c1="E001", ref="A1")])
    res, out = run([fc], skip=("ชื่อ:มานี มีนา",))
    v = {e["key"]: e for e in res["vehicles"]}
    p = {e["key"]: e for e in res["people"]}
    assert v["R01"]["action"] == "add" and v["R01"]["entry"]["note"] == "คลังC / ปั๊มY"
    assert v["R02"]["action"] == "drop" and v["R02"]["dest"] == "" and v["R02"]["entry"]["status"] == ""
    assert p["E001"]["entry"]["note"] == "คลังC / ปั๊มY / เบิกเงิน"          # ที่พิมพ์เองยังอยู่
    assert p["ชื่อ:มานี มีนา"]["action"] == "drop" and "E002" not in p      # SL ที่กรอกมือไม่เกี่ยว
    assert res["summary"][0]["rows"] == [{"type": "โอนคลัง", "vehicles": 1, "trips": 1, "stops": 1}]
    assert vlog("R01")["note"] == "คลังC / ปั๊มY" and vlog("R02") is None            # R02 ถูกล้าง
    assert att("ชื่อ:มานี มีนา")["note"] == "ปั๊มX" and att("E002")["status"] == "SL"   # ไม่ติ๊ก = คงเดิม
    assert out["veh"]["deleted"] == 1 and [e["status"] for e in out["vEntries"] if e["key"] == "R02"] == [""]
    keys = {(r["kind"], r["key"]) for r in db.query("select kind, key from job_items where jtype='โอนคลัง'")}
    assert keys == {("v", "R01"), ("p", "E001"), ("p", "ชื่อ:มานี มีนา")}
    # อัพซ้ำไฟล์เดิม = ตรงแล้ว / มานี ยังรอลบ
    res = call(client, "previewJobFiles", [fc], "").get_json()["result"]
    assert [e["action"] for e in res["vehicles"]] == ["same"] and not res["vehicles"][0]["track"]
    assert {e["key"]: e["action"] for e in res["people"]} == {"E001": "same", "ชื่อ:มานี มีนา": "drop"}
    # รถเปลี่ยนเป็น CM เองแล้ว อัพ สถานี ฉบับแก้ที่ไม่มี R01 -> ไม่ทับ CM (มีสถานะอื่นอยู่)
    service.save_vehicle_log_multi("admin", [{**vlog("R01"), "date": "2026-12-08", "key": "R01", "status": "CM", "tstatus": "CM"}])
    fb2 = job_file("สถานี-แก้.xlsx", [jrow("R02", "70-3333", "-", "ปั๊มZ", ref="B2", typ="สถานี")])
    res, _ = run([fb2])
    v = {e["key"]: e for e in res["vehicles"]}
    assert v["R01"]["action"] == "other" and v["R02"]["action"] == "new"
    assert vlog("R01")["status"] == "CM" and vlog("R02")["note"] == "ปั๊มZ"
    assert v["R01"]["conflict"] == "other" and v["R01"]["old"]["by"] == "admin" and v["R01"]["old"]["at"]
    # ประวัติ: อัพไฟล์ แล้วคนกดแก้เอง = 2 บรรทัด แยกกันชัด
    hb = [r[5] for r in service.get_history("veh", "2026-12-08", "2026-12-08", "R01") if r[2] == "h"]
    assert hb[-1] == "admin" and any(b.endswith("(อัพไฟล์)") for b in hb)
    assert v["R02"]["conflict"] == "" and all(not e["conflict"] for e in res["people"])
    # โอนคลังฉบับแก้ที่ไม่มี E001 แล้ว แต่ E001 มีหมายเหตุที่พิมพ์เอง -> ยัง W (แจ้งว่าไม่ตรง) / มานี ล้างได้ (ไม่แจ้ง)
    fc2 = job_file("โอนคลัง-แก้2.xlsx", [jrow("R02", "70-3333", "-", "ปั๊มQ", ref="A2")])
    res = call(client, "previewJobFiles", [fc2], "").get_json()["result"]
    p = {e["key"]: e for e in res["people"]}
    assert p["E001"]["action"] == "drop" and p["E001"]["conflict"] == "manual"
    assert p["E001"]["entry"] == {**p["E001"]["entry"], "status": "W", "note": "เบิกเงิน"}
    assert p["ชื่อ:มานี มีนา"]["action"] == "drop" and p["ชื่อ:มานี มีนา"]["conflict"] == ""
    assert "R01" not in {e["key"] for e in res["vehicles"]}                     # CM อยู่แล้ว ไม่มีอะไรต้องเปลี่ยน
    # บันทึกด้วยเวอร์ชันก่อน (ไม่มี job_items) -> ตรงแล้วแต่ยังไม่ได้จำ -> กดบันทึกเพื่อจำ
    service.save_vehicle_log_multi("admin", [{"date": "2026-12-10", "key": "R02", "head": "70-3333", "status": "ปฏิบัติงาน", "note": "ปั๊มX"}])
    fl = job_file("เก่า.xlsx", [jrow("R02", "70-3333", "-", "ปั๊มX", ref="L1", when="2026-12-10 08:00")])
    res = call(client, "previewJobFiles", [fl], "").get_json()["result"]
    assert res["vehicles"][0]["action"] == "same" and res["vehicles"][0]["track"]
    assert call(client, "saveJobUpload", [fl], "", [], []).get_json()["ok"]
    assert not call(client, "previewJobFiles", [fl], "").get_json()["result"]["vehicles"][0]["track"]
    # ผิดรูปแบบ
    assert "รูปแบบ" in call(client, "saveJobUpload", [fl], "", "x", []).get_json()["error"]


def test_job_file_name_date(client):
    """Got 2026-12-11: ลงวันที่ตาม ว/ด/ป ในชื่อไฟล์ (ไม่ใช่วันที่โหลด ซึ่งบางแถวเป็นคืนก่อน)"""
    from app import jobs
    assert jobs._find_date("2026-12-10_งานขนส่งสถานี_รอบ1.xlsx") == "2026-12-10"
    assert jobs._find_date("ตารางจัดส่ง งานรวมปั๊ม 11.12.2026 รอบ1.xlsx") == "2026-12-11"
    assert jobs._find_date("งาน 9-12-2569.xlsx") == "2026-12-09" and jobs._find_date("2026_12_10.xlsx") == "2026-12-10"
    assert jobs._find_date("งานขนส่ง รอบ1 (2).xlsx") == "" and jobs._find_date("12345-2026.xlsx") == ""
    assert jobs._find_date("2026-13-40 x 10/12/2026") == "2026-12-10"   # ตัวแรกไม่ใช่วันที่จริง -> ใช้ตัวถัดไป
    login(client)
    f = job_file("2026-12-10_งานขนส่งสถานี_รอบ1.xlsx", [
        jrow("R01", "กท70-1111", "70-2222", "ปั๊มA", c1="E001", ref="S1", typ="สถานี", when="2026-12-09 22:00"),
        jrow("R01", "กท70-1111", "70-2222", "ปั๊มB", seq=2.0, c1="E001", ref="S1", typ="สถานี", when="2026-12-10 01:00"),
        jrow("R02", "70-3333", "-", "ปั๊มC", n1="มานี มีนา", ref="S2", typ="สถานี", when=None)])
    res = call(client, "previewJobFiles", [f], "").get_json()["result"]
    assert res["dates"] == ["2026-12-10"] and not res["missVehicles"]
    [fi] = res["files"]
    assert fi["dates"] == ["2026-12-10"] and fi["dsrc"] == "ชื่อไฟล์" and fi["loadDiff"] == [["2026-12-09", 1]]
    assert {p["key"]: p["entry"]["note"] for p in res["people"]}["E001"] == "รอบ1: ปั๊มA / ปั๊มB"   # รอบจากชื่อไฟล์
    assert fi["rounds"] == ["1"]
    # วันที่ในชื่อไฟล์ ชนะช่องลงวันที่ (Got 2026-12-14) / ไม่มีวันที่ในชื่อไฟล์ -> ช่องลงวันที่ ชนะวันที่โหลด
    res = call(client, "previewJobFiles", [f], "2026-12-12").get_json()["result"]
    assert res["dates"] == ["2026-12-10"] and res["files"][0]["dsrc"] == "ชื่อไฟล์" and res["files"][0]["ignored"] == "2026-12-12"
    res = call(client, "previewJobFiles", [dict(f, name="งานขนส่งสถานี.xlsx")], "2026-12-12").get_json()["result"]
    assert res["dates"] == ["2026-12-12"] and res["files"][0]["dsrc"] == "ช่องลงวันที่" and not res["files"][0]["ignored"]
    assert res["files"][0]["loadDiff"] == [["2026-12-09", 1], ["2026-12-10", 1]] and res["files"][0]["rounds"] == []
    # ชื่อไฟล์ไม่มีวันที่ -> วันที่โหลดในแต่ละแถว (แบบเดิม)
    g = dict(f, name="งานขนส่งสถานี.xlsx")
    res = call(client, "previewJobFiles", [g], "").get_json()["result"]
    assert res["dates"] == ["2026-12-09", "2026-12-10"] and res["files"][0]["dsrc"] == "วันที่โหลด"
    assert any("วันที่" in m["why"] for m in res["missVehicles"])


def test_job_dates_and_rounds(client):
    """Got 2026-12-14: วันที่ในไฟล์ 6 รูปแบบ (ค.ศ./พ.ศ. คั่น . - /) + ใส่รอบงานในหมายเหตุ (ชื่อไฟล์ก่อน ไม่มีรอบ = ไม่ใส่)"""
    import base64
    from app import jobs
    for txt in ("01.05.2026", "01.05.2569", "01-05-2026", "01-05-2569", "01/05/2026", "01/05/2569", "1.5.2569", "01. 05. 2569"):
        assert jobs._date(txt) == "2026-05-01", txt                            # เซลล์ วันที่โหลด
        assert jobs._date(txt + " 09:30") == "2026-05-01", txt
        assert jobs._find_date(f"ตารางจัดส่ง งานรวมปั๊ม {txt} รอบ2.xlsx") == "2026-05-01", txt   # ชื่อไฟล์
        assert jobs._find_date(f"วันที่{txt} รอบ1") == "2026-05-01", txt                       # หัวกระดาษ
    assert jobs._date(46143.5) == "2026-05-01" and jobs._date(12.0) == "" and jobs._date(True) == ""   # เลขวันที่ Excel
    assert jobs._date("31/02/2569") == "" and jobs._date("01.05-2026") == "" and jobs._find_date("1-5.2026") == ""
    assert jobs._date("2026/05/01") == "2026-05-01" and jobs._find_date("2569_05_01") == "2026-05-01"
    assert [jobs._round(x) for x in (1, 1.0, "01", "รอบ 2", "รอบที่3", "", None, "ดึก")] == ["1", "1", "1", "2", "3", "", "", "ดึก"]
    assert jobs._title_info(["งานปั๊ม รอบที่ 02"])[1] == "2"

    from psycopg.types.json import Jsonb
    r = db.one("select cells from master_rows where kind='vehicles' and key='R01'")
    cells = list(r["cells"]) + [""] * 10
    cells[8] = "Fleet SR"
    db.execute("update master_rows set cells=%s where kind='vehicles' and key='R01'", (Jsonb(cells),))
    login(client)
    # ชื่อไฟล์ รอบ2 ชนะคอลัมน์ รอบงาน=1 / วันที่ในชื่อไฟล์ แบบ พ.ศ.
    f2 = job_file("งานขนส่งสถานี 10-12-2569 รอบ2.xlsx", [
        jrow("R01", "กท70-1111", "70-2222", "ปั๊มC", c1="E001", ref="S3", typ="สถานี", rnd=1, when="2026-12-09 23:00")])
    p = jobs.parse_file(base64.b64decode(f2["data"]), f2["name"])
    assert [(r["date"], r["round"], r["load"]) for r in p] == [("2026-12-10", "2", "2026-12-09")]
    # รอบ 1 (ชื่อไฟล์ไม่มีรอบ ใช้คอลัมน์ "รอบ 1") + ไม่มีรอบเลย
    f1 = job_file("งานขนส่งสถานี 10.12.2026.xlsx", [
        jrow("R01", "กท70-1111", "70-2222", "ปั๊มA", c1="E001", ref="S1", typ="สถานี", rnd="รอบ 1"),
        jrow("R01", "กท70-1111", "70-2222", "ปั๊มC", seq=2.0, c1="E001", ref="S1", typ="สถานี", rnd="รอบ 1")])
    f0 = job_file("B100 10/12/2569.xlsx".replace("/", "."), [jrow("R01", "กท70-1111", "70-2222", "B100 คลัง", c1="E001", ref="B1", typ="B100")])
    # หมายเหตุเดิม (อัพก่อนมีป้ายรอบ) = ปั๊มA ไม่มีป้าย -> ระบบรู้ว่ามาจากไฟล์ ไม่ซ้ำ
    service.save_attendance_multi("admin (อัพไฟล์)", [{"date": "2026-12-10", "key": "E001", "name": "สมชาย ใจดี", "status": "W",
                                                       "note": "ปั๊มA / เบิกเงิน"}])
    db.execute("insert into job_items (date, jtype, jround, kind, key, dests, by, at) values "
               "('2026-12-10','สถานี','1','p','E001',%s,'admin','2026-12-09 21:00:00')", (Jsonb([[1, "ปั๊มA"]]),))
    res = call(client, "previewJobFiles", [f2, f1, f0], "2026-12-25").get_json()["result"]   # ช่องลงวันที่ไม่ถูกใช้ (มีวันที่ในไฟล์)
    assert res["dates"] == ["2026-12-10"] and [f["ignored"] for f in res["files"]] == ["2026-12-25"] * 3
    assert [f["rounds"] for f in res["files"]] == [["2"], ["1"], []]
    [v] = res["vehicles"]
    # ไม่มีรอบก่อน > รอบ1 > รอบ2 / ปั๊มC ซ้ำคนละรอบ = 2 เที่ยว คงไว้ทั้งคู่
    assert v["entry"]["note"] == "B100 คลัง / รอบ1: ปั๊มA / ปั๊มC / รอบ2: ปั๊มC" and v["entry"]["tnote"] == v["entry"]["note"]
    [e] = res["people"]
    assert e["action"] == "add" and e["entry"]["note"] == "B100 คลัง / รอบ1: ปั๊มA / ปั๊มC / รอบ2: ปั๊มC / เบิกเงิน"
    jk = lambda x: f'{x["date"]}|{x["key"]}'  # noqa: E731
    assert call(client, "saveJobUpload", [f2, f1, f0], "", [jk(v)], [jk(e)]).get_json()["ok"]
    assert service.get_attendance("2026-12-10")["E001"]["note"] == "B100 คลัง / รอบ1: ปั๊มA / ปั๊มC / รอบ2: ปั๊มC / เบิกเงิน"
    rounds = {(r["jtype"], r["jround"]) for r in db.query("select jtype, jround from job_items where date='2026-12-10'")}
    assert rounds == {("สถานี", "1"), ("สถานี", "2"), ("B100", "")}
    # อัพรอบ 2 ฉบับแก้ = แทนเฉพาะรอบ 2 (รอบ 1 / B100 / ที่พิมพ์เองอยู่ครบ)
    f2b = job_file("งานขนส่งสถานี 10-12-2569 รอบ2 แก้.xlsx", [
        jrow("R01", "กท70-1111", "70-2222", "ปั๊มD", c1="E001", ref="S4", typ="สถานี", rnd=1)])
    res = call(client, "previewJobFiles", [f2b], "").get_json()["result"]
    assert res["vehicles"][0]["dest"] == "รอบ2: ปั๊มD"
    assert res["vehicles"][0]["entry"]["note"] == "B100 คลัง / รอบ1: ปั๊มA / ปั๊มC / รอบ2: ปั๊มD"
    assert res["people"][0]["entry"]["note"] == "B100 คลัง / รอบ1: ปั๊มA / ปั๊มC / รอบ2: ปั๊มD / เบิกเงิน"


def test_move_upload_date(client, monkeypatch):
    """Got 2026-12-14: งานจากไฟล์ที่อัพคืน 9 ธ.ค. เป็นของวันที่ 10 แต่ลงไว้วันที่ 11 -> ย้ายไปวันที่ 10 (ช่องที่มีคนแก้ภายหลังไม่แตะ)"""
    from psycopg.types.json import Jsonb
    from app import jobs
    for k in ("R01", "R02"):
        r = db.one("select cells from master_rows where kind='vehicles' and key=%s", (k,))
        cells = list(r["cells"]) + [""] * 10
        cells[8] = "Fleet SR"
        db.execute("update master_rows set cells=%s where kind='vehicles' and key=%s", (Jsonb(cells), k))
    login(client)
    # ก่อนอัพ: E002 กรอกมือวันที่ 11 ไว้แล้ว (W + เบิกเงิน) / วันที่ 10: R02 เป็น CM, R01 ปฏิบัติงาน + ปลายทางจากไฟล์อื่น
    service.save_attendance_multi("Au", [{"date": "2026-12-11", "key": "E002", "name": "สมศักดิ์ รักงาน", "status": "W", "note": "เบิกเงิน"}])
    service.save_vehicle_log_multi("Dew", [{"date": "2026-12-10", "key": "R02", "head": "70-3333", "status": "CM", "note": "แอร์"},
                                           {"date": "2026-12-10", "key": "R01", "head": "70-1111", "tail": "70-2222",
                                            "status": "ปฏิบัติงาน", "note": "ปั๊มเดิม", "tstatus": "ปฏิบัติงาน", "tnote": "ปั๊มเดิม"}])
    f = job_file("2026-12-11_สถานี_รอบ1.xlsx", [
        jrow("R01", "กท70-1111", "70-2222", "ปั๊มA", c1="E001", n2="สมศักดิ์ รักงาน", ref="S1", typ="สถานี"),
        jrow("R01", "กท70-1111", "70-2222", "ปั๊มB", seq=2.0, c1="E001", n2="สมศักดิ์ รักงาน", ref="S1", typ="สถานี"),
        jrow("R02", "70-3333", "-", "ปั๊มC", n1="มานี มีนา", ref="S2", typ="สถานี")])
    res = call(client, "previewJobFiles", [f], "").get_json()["result"]
    jk = lambda e: f'{e["date"]}|{e["key"]}'  # noqa: E731
    out = call(client, "saveJobUpload", [f], "", [jk(e) for e in res["vehicles"]], [jk(e) for e in res["people"]]).get_json()["result"]
    at = out["veh"]["at"]
    assert service.get_attendance("2026-12-11")["E002"]["note"] == "เบิกเงิน / รอบ1: ปั๊มA / ปั๊มB"
    # มานี มีคนแก้หลังอัพ -> ไม่ย้าย
    service.save_attendance_multi("Bam", [{"date": "2026-12-11", "key": "ชื่อ:มานี มีนา", "name": "มานี มีนา", "status": "W", "note": "ปั๊มC / ล้างรถ"}])
    bad = call(client, "moveUploadDate", "2026-12-11", "2026-12-10", ["9/12"], ["v"], True).get_json()
    assert not bad["ok"] and "เวลา" in bad["error"]
    r = call(client, "moveUploadDate", "2026-12-11", "2026-12-10", [at[:16]], ["v", "p"], True).get_json()["result"]
    assert not r["saved"] and [e["key"] for e in r["vehicles"]] == ["R01"]
    assert [(e["key"], e["why"]) for e in r["skipped"]] == [("R02", "วันที่ 2026-12-10 หัวเป็น CM อยู่แล้ว")]
    assert {e["key"] for e in r["people"]} == {"E001", "E002"} and r["jobItems"] == 3   # R01 + E001 + E002
    v = r["vehicles"][0]
    assert v["srcAfter"] == {"status": "", "note": "", "tstatus": "", "tnote": ""} and v["moved"] == ["รอบ1: ปั๊มA", "ปั๊มB"] * 2
    assert v["dstAfter"]["note"] == "ปั๊มเดิม / รอบ1: ปั๊มA / ปั๊มB" and v["dstAfter"]["tnote"] == v["dstAfter"]["note"]
    assert service.get_vehicle_log("2026-12-11")["R01"]["note"] == "รอบ1: ปั๊มA / ปั๊มB"   # dry run ไม่บันทึก
    # บันทึกจริง
    r = call(client, "moveUploadDate", "2026-12-11", "2026-12-10", [at[:16]], ["v", "p"], False).get_json()["result"]
    assert r["saved"]
    d10, d11 = service.get_vehicle_log("2026-12-10"), service.get_vehicle_log("2026-12-11")
    assert "R01" not in d11 and d10["R01"]["note"] == "ปั๊มเดิม / รอบ1: ปั๊มA / ปั๊มB" and d10["R01"]["by"] == "admin (ย้ายวันที่งานจากไฟล์)"
    assert d11["R02"]["note"] == "รอบ1: ปั๊มC" and d10["R02"]["status"] == "CM"            # ข้าม (วันที่ 10 เป็น CM)
    a10, a11 = service.get_attendance("2026-12-10"), service.get_attendance("2026-12-11")
    assert "E001" not in a11 and a10["E001"]["status"] == "W" and a10["E001"]["note"] == "รอบ1: ปั๊มA / ปั๊มB"
    assert a11["E002"]["note"] == "เบิกเงิน" and a11["E002"]["status"] == "W" and a10["E002"]["note"] == "รอบ1: ปั๊มA / ปั๊มB"   # คืนค่าก่อนอัพ
    assert a11["ชื่อ:มานี มีนา"]["note"] == "ปั๊มC / ล้างรถ"                                  # มีคนแก้หลังอัพ ไม่แตะ
    ji = {(x["date"], x["kind"], x["key"]) for x in db.query("select date, kind, key from job_items")}
    assert ji == {("2026-12-10", "v", "R01"), ("2026-12-10", "p", "E001"), ("2026-12-10", "p", "E002"),
                  ("2026-12-11", "v", "R02"), ("2026-12-11", "p", "ชื่อ:มานี มีนา")}
    # อัพไฟล์วันที่ 10 ฉบับเดิมซ้ำ = รู้ว่าปลายทางที่ย้ายมาเป็นของไฟล์ (ไม่ซ้ำ / ที่ Dew พิมพ์เองต่อท้าย)
    g = dict(f, name="2026-12-10_สถานี_รอบ1.xlsx")
    res = call(client, "previewJobFiles", [g], "").get_json()["result"]
    assert {e["key"]: e["entry"]["note"] for e in res["vehicles"]}["R01"] == "รอบ1: ปั๊มA / ปั๊มB / ปั๊มเดิม"
    # ทำซ้ำ = ไม่มีอะไรต้องย้ายแล้ว / คนทั่วไปทำไม่ได้
    assert call(client, "moveUploadDate", "2026-12-11", "2026-12-10", [at[:16]], ["v", "p"], False).get_json()["result"]["vehicles"] == []
    monkeypatch.setattr(config, "ADMIN_USERS", "someone")
    assert not call(client, "moveUploadDate", "2026-12-11", "2026-12-10", [at[:16]]).get_json()["ok"]


def pump_file(name, rows, title="รายงานการรับน้ำมันที่ TOP   วันที่09/12/2026 รอบ1"):
    """ตารางจัดส่ง งานรวมปั๊ม: หัวกระดาษ 2 แถว + หัวตาราง 2 แถว (ทะเบียน -> หัว / หาง) + แถวกลุ่ม KK"""
    import base64
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["ตารางจัดส่ง งานปั๊ม"])
    ws.append([title])
    ws.append(["คลัง", "ลำดับ", "จุดรับงาน", "เวลาถึงจุดโหลด", "ปลายทาง", "เบอร์รถ", "ชื่อคนโหลด", "ชื่อ-สกุล 2",
               "พขร.1", "พขร.2", "ทะเบียน", None, "Shipment No.", "รหัสพขร.1", "รหัสพขร.2"])
    ws.append([None] * 10 + ["หัว", "หาง"])
    ws.append(["KK", "KK", "จุดรับงาน", "เวลาถึงจุดโหลด", "KK ติดต่อสอบถามเส้นทาง", None, "", "", 1, 2, "", "", None, "", ""])
    for r in rows:
        ws.append(r)
    b = io.BytesIO()
    wb.save(b)
    return {"name": name, "data": base64.b64encode(b.getvalue()).decode()}


def test_job_pump_format(client):
    """ไฟล์แบบ ตารางจัดส่ง งานรวมปั๊ม: 1 แถว = 1 เที่ยว ปลายทางคั่น + / รหัส SAP / ประเภท-รอบ-วันที่ จากหัวกระดาษ"""
    from datetime import datetime
    from psycopg.types.json import Jsonb
    from app import jobs
    for k in ("R01", "R02"):
        r = db.one("select cells from master_rows where kind='vehicles' and key=%s", (k,))
        cells = list(r["cells"]) + [""] * 10
        cells[8] = "Fleet SR"
        db.execute("update master_rows set cells=%s where kind='vehicles' and key=%s", (Jsonb(cells), k))
    login(client)
    t = lambda h: datetime(2026, 12, 9, h)  # noqa: E731
    rows = [
        [None, 1, "TOP", t(11), "ปั๊มA+ปั๊มB  B20", "R01", "สมชาย ใจดี", "สมศักดิ์ รักงาน", 2, 1, "กท70-1111", "70-2222",
         None, 5001, "#N/A"],                                       # รหัส SAP 5001 = สมชาย / #N/A -> หาด้วยชื่อ
        [None, 2, "TOP", t(1), "ปั๊มC ด่วน", "R01", "สมชาย ใจดี", "", 1, "", "กท70-1111", "70-2222", None, 5001, ""],
        [None, 3, "TOP", t(8), "ปั๊มD", None, "มานี มีนา", 2, 1, "", "70-3333", "-", None, "", ""],   # ไม่มีเบอร์รถ / ชื่อ 2 เป็นเลข
    ]
    f = pump_file("ตารางจัดส่ง งานรวมปั๊ม 09.12.2026 รอบ1.xlsx", rows)
    import base64
    parsed = jobs.parse_file(base64.b64decode(f["data"]), f["name"])
    assert len(parsed) == 4 and {(r["date"], r["type"], r["round"]) for r in parsed} == {("2026-12-09", "สถานี", "1")}
    assert [r["dest"] for r in parsed] == ["ปั๊มA", "ปั๊มB B20", "ปั๊มC ด่วน", "ปั๊มD"]
    assert parsed[3]["drivers"] == [("", "มานี มีนา")]
    res = call(client, "previewJobFiles", [f], "").get_json()["result"]
    assert res["dates"] == ["2026-12-09"]
    assert res["summary"] == [{"date": "2026-12-09", "rows": [{"type": "สถานี", "vehicles": 2, "trips": 3, "stops": 4}],
                               "total": {"vehicles": 2, "trips": 3, "stops": 4}}]
    veh = {e["key"]: e for e in res["vehicles"]}
    assert veh["R01"]["entry"]["note"] == "รอบ1: ปั๊มA / ปั๊มB B20 / ปั๊มC ด่วน" and veh["R02"]["entry"]["note"] == "รอบ1: ปั๊มD"
    ppl = {e["key"]: e for e in res["people"]}
    assert ppl["E001"]["by"] == "รหัส SAP" and ppl["E002"]["by"] == "ชื่อ" and ppl["ชื่อ:มานี มีนา"]["by"] == "ชื่อ"
    assert ppl["E001"]["entry"]["status"] == "W" and not res["missPeople"]
    # ชื่อไฟล์ไม่มีวันที่/รอบ ก็อ่านจากหัวกระดาษได้ / ไม่มีวันที่เลย = ใช้ช่อง ลงวันที่
    assert {(r["date"], r["round"]) for r in jobs.parse_file(base64.b64decode(f["data"]), "x.xlsx")} == {("2026-12-09", "1")}
    g = pump_file("ตารางจัดส่ง งานปั๊ม.xlsx", [[None, 1, "TOP", None, "ปั๊มE", "R01", "สมชาย ใจดี", "", 1, "", "", "", None, "", ""]],
                  title="รายงานการรับน้ำมัน")
    res = call(client, "previewJobFiles", [g], "").get_json()["result"]
    assert not res["vehicles"] and any("วันที่" in m["why"] for m in res["missVehicles"])
    res = call(client, "previewJobFiles", [g], "2026-12-10").get_json()["result"]
    assert res["vehicles"][0]["entry"]["note"] == "ปั๊มE" and res["summary"][0]["rows"][0]["type"] == "สถานี"


def test_stations(client):
    """แท็บ เช็คการพ่วง: ดึงสถานี + พิกัดจากชีต STD. / ตรวจพิกัดผิด / พิกัดซ้ำคนละชื่อ"""
    from app import routecheck
    from app.sheets import SheetsError
    rows = [["Ship to Desc", "PlantCode", "พิกัด"],
            ["คลังแม่กลอง", "0000001101", "13.3706024,100.0005108"],
            ["คลังชุมพร", "0000001102", "10.43716371, 99.2206564"],
            ["คลังหนองแค", "0000001108", "10.43716371,99.2206564"],     # พิกัดเดียวกับชุมพร (น่าจะผิด)
            ["ปั๊มสลับ", "P1", "100.5,13.7"],                          # lat / lng สลับ
            ["ปั๊มไม่มีพิกัด", "P2", ""],
            ["ปั๊มพิมพ์ผิด", "P3", "13.7;abc"],
            ["", "", ""],
            ["คลังลำปาง", "0000001104", "18.29484273,99.4151278"],
            ["คลังลำปาง", "0000001107", "18.29484273,99.4151278"]]     # ชื่อเดียวกัน รหัสต่าง = ไม่นับว่าซ้ำ
    fake = FakeSheets([FakeSheet(0, "Sheet1", rows)])
    login(client)
    r = routecheck.reload_stations("admin", sh=fake)
    assert [x[:2] for x in r["rows"]] == [["0000001101", "คลังแม่กลอง"], ["0000001102", "คลังชุมพร"],
                                          ["0000001108", "คลังหนองแค"], ["0000001104", "คลังลำปาง"],
                                          ["0000001107", "คลังลำปาง"]]
    assert r["rows"][1][2:] == [10.4371637, 99.2206564] and r["by"] == "admin" and r["sheet"] == "Sheet1"
    assert r["ageMin"] == 0 and routecheck._age_min("2000-01-01 00:00:00") > 10 ** 6 and routecheck._age_min("") == 10 ** 6
    assert r["badCount"] == 3 and [b["row"] for b in r["bad"]] == [5, 6, 7]
    assert "สลับ" in r["bad"][0]["why"] and r["bad"][1]["why"] == "ไม่มีพิกัด" and r["bad"][2]["why"] == "พิกัดอ่านไม่ได้"
    assert r["dupeCount"] == 1 and [x[1] for x in r["dupes"][0]] == ["คลังชุมพร", "คลังหนองแค"]
    j = call(client, "getStations").get_json()
    assert j["ok"] and len(j["result"]["rows"]) == 5 and j["result"]["dupeCount"] == 1
    # หัวตารางแบบ lat / lng แยกคอลัมน์ มีหัวกระดาษด้านบน
    r = routecheck.reload_stations("u2", sh=FakeSheets([FakeSheet(0, "S", [["รายชื่อสถานี"], ["ชื่อสถานี", "รหัส", "Lat", "Lng"],
                                                                            ["ปั๊มA", "A1", "14.1", "100.6"]])]))
    assert r["rows"] == [["A1", "ปั๊มA", 14.1, 100.6]] and r["badCount"] == 0
    with pytest.raises(service.AppError, match="หัวตาราง"):
        routecheck.reload_stations("u", sh=FakeSheets([FakeSheet(0, "S", [["a", "b"], ["1", "2"]])]))

    class NoAccess(FakeSheets):
        def get(self, *a, **k):
            raise SheetsError("Google Sheets ตอบกลับผิดพลาด (403): The caller does not have permission")
    with pytest.raises(service.AppError, match="Viewer"):
        routecheck.reload_stations("u", sh=NoAccess([FakeSheet(0, "S", rows)]))
    assert len(call(client, "getStations").get_json()["result"]["rows"]) == 1   # ดึงไม่สำเร็จ = ของเดิมยังอยู่
    # ยังไม่เคยดึง + ยังไม่ได้ตั้งค่าบัญชีบริการ -> แจ้งข้อผิดพลาด
    db.execute("delete from stations")
    j = call(client, "getStations").get_json()
    assert not j["ok"] and j["error"]


def test_job_parse_formats():
    from app import jobs
    assert jobs._date("08/12/2569 09:00") == "2026-12-08" and jobs._date("2026-12-08") == "2026-12-08"
    assert jobs._date("") == "" and jobs._date("31/02/2026") == ""
    assert jobs.plate_norm("กท700-3209") == jobs.plate_norm("700-3209") == "7003209"
    assert jobs.code_norm("63000352.0") == "63000352" and jobs.code_norm("0176151") == "176151"
    assert jobs._merge_note("A / B", ["B", "C"]) == "A / B / C"


# ===================== ชีตไม่มีสูตร (Got 2026-12-18 ข้อ 5) =====================
def _f(formula, disp):
    return {"userEnteredValue": {"formulaValue": formula}, "_disp": disp}


def _sp(disp):          # ช่องที่ได้ค่าจาก ARRAYFORMULA ด้านบน
    return {"_disp": disp}


AF = '={"x";ARRAYFORMULA(XLOOKUP(...))}'


@pytest.fixture()
def fake2():
    """ชีตแบบของจริง: ข้อมูลคน A/C/U = ARRAYFORMULA ที่หัวตาราง, B = สูตรรายแถว · ข้อมูลรถ J = ARRAYFORMULA, F4 = สูตรเดี่ยว"""
    ph = [_f(AF, "ประเภทรถ"), "เบอร์รถ", _f(AF, "พขร."), "ชื่อ", "รหัส", "วันออกงาน", "สถานะพนักงาน", _f(AF, "หัวหน้างาน")]
    prow = [["ข้อมูลคน"], [""], ph,
            [_sp("10 ล้อ"), _f("=XLOOKUP(D4)", "R01"), _sp("1"), "สมชาย ใจดี", "E001", "", "ปฎิบัตงาน", _sp("หน.เอ")],
            [_sp("10 ล้อ"), _f("=XLOOKUP(D5)", "R01"), _sp("2"), "สมศักดิ์ รักงาน", "E002", "", "", _sp("หน.เอ")],
            [_sp("#N/A"), _f("=XLOOKUP(D6)", "#N/A"), _sp("#N/A"), "มานี มีนา", "E003", "", "", _sp("#N/A")]]
    vh = ["หัวหน้างาน", "เบอร์รถ", "หัว", "หาง", "ประเภท", "ช่อง", "กลุ่มรถ", _f(AF, "จำนวนคน")]
    vrow = [["ข้อมูลรถ"], [""], vh,
            ["หน.เอ", "R01", "70-1111", "70-2222", "10 ล้อ", _f("=VLOOKUP(B4,X,26,0)", "4"), "Fleer SR", _sp("2")],
            ["หน.บี", 302, "70-3333", "-", "6 ล้อ", "", "Fleer SR", _sp("1")],
            ["หน.บี", 303, "70-4444", "70-5555", "6 ล้อ", "3", "Fleer SR", _sp("")]]   # ช่อง 3 = ทีมพิมพ์เอง
    # ชีต ข้อมูลอัพงาน: เบอร์ -> ช่อง (สูตรเดิม VLOOKUP คอลัมน์ 26) แถวแรกที่เจอ
    urow = [["เบอร์", "ชื่อพขร.1", "เบอร์รถ", "ช่อง"], ["R01", "", "R01", "4"], ["302", "", "302", "6"],
            ["R01", "", "R01", "9"], ["303", "", "303", "8"]]
    arow = [[_f(AF, "จำนวนพขร."), "", "", "เบอร์รถ", "พขร.", "ชื่อ"],
            [_sp("2"), "", "", "R01", 1, "สมชาย ใจดี"],
            [_sp("2"), "", "", "R01", 2, "สมศักดิ์ รักงาน"],
            [_sp("1"), "", "", 302, 1, "ใครสักคน"],
            [_sp("1"), "", "", 302, 2, ""]]
    with db.conn().cursor() as cur:
        cur.execute("drop schema public cascade; create schema public;")
    db._schema_ready = False
    sh = FakeSheets([FakeSheet(966172745, "ข้อมูลคน", prow), FakeSheet(1959790490, "ข้อมูลรถ", vrow),
                     FakeSheet(2036449808, "พขร.ประจำรถ", arow), FakeSheet(77, "ข้อมูลอัพงาน", urow)])
    sync.import_all(sh=sh)
    return sh


def test_derived_skips_formula_columns_until_converted(fake2):
    r = sync.refresh_derived(fake2)
    assert r["written"] == 0 and r["formulas"] == 0
    assert sorted(r["skipped"]) == ["ข้อมูลคน!A", "ข้อมูลคน!B", "ข้อมูลคน!C", "ข้อมูลคน!H", "ข้อมูลรถ!F", "ข้อมูลรถ!H"]
    assert fake2.get("ข้อมูลคน", "B4", "FORMULA") == [["=XLOOKUP(D4)"]]       # ยังเป็นสูตรเดิม


def test_convert_formulas_to_values(fake2):
    r = sync.refresh_and_import(fake2, convert=True)
    assert r["formulas"] == 8 and r["skipped"] == []
    # ไม่มีสูตรเหลือใน 2 ชีต
    for t in ("ข้อมูลคน", "ข้อมูลรถ"):
        assert not any(str(x).startswith("=") for row in fake2.get(t, "A1:H", "FORMULA") for x in row)
    assert fake2.get("ข้อมูลคน", "A3:H3")[0] == ["ประเภทรถ", "เบอร์รถ", "พขร.", "ชื่อ", "รหัส", "วันออกงาน", "สถานะพนักงาน", "หัวหน้างาน"]
    assert fake2.get("ข้อมูลคน", "A4:H6") == [
        ["10 ล้อ", "R01", "1", "สมชาย ใจดี", "E001", "", "ปฎิบัตงาน", "หน.เอ"],
        ["10 ล้อ", "R01", "2", "สมศักดิ์ รักงาน", "E002", "", "", "หน.เอ"],
        ["", "", "", "มานี มีนา", "E003"]]                                     # ไม่มีรถประจำ: เดิม #N/A -> ว่าง
    assert fake2.book["ข้อมูลคน"].cell(3, 2)["userEnteredValue"] == {"numberValue": 1.0}   # ตัวเลขเป็นตัวเลขเหมือนเดิม
    # ช่อง: สูตรเดิม -> ค่า, ช่องว่างที่มีประเภท -> เติมจาก ข้อมูลอัพงาน, ค่าที่พิมพ์เอง (3) ไม่ทับ
    assert fake2.get("ข้อมูลรถ", "F4:H6") == [["4", "Fleer SR", "2"], ["6", "Fleer SR", "1"], ["3", "Fleer SR"]]   # 303 ไม่มีในหน้า พขร. = ว่าง (เดิม #N/A)
    assert fake2.get("ข้อมูลรถ", "H3")[0] == ["จำนวนคน"]
    bk = fake2.get(sync.FORMULA_BACKUP_SHEET, "A1:E")
    assert bk[0] == sync.FORMULA_BACKUP_HEADERS and len(bk) == 9
    assert ["ข้อมูลคน", "B4", "=XLOOKUP(D4)", "R01"] in [x[1:5] for x in bk]
    assert ["ข้อมูลรถ", "F4", "=VLOOKUP(B4,X,26,0)", "4"] in [x[1:5] for x in bk]
    # เว็บ: คอลัมน์ที่คำนวณให้ แก้เองไม่ได้
    p = service.read_master("people")
    assert p["derivedCols"] == [0, 1, 2, 7] and p["formulaCols"] == []
    with pytest.raises(service.AppError, match="อัตโนมัติ"):
        service.update_master_row("admin", "people", 4, "E001", {"1": "R09"})
    assert service.read_master("vehicles")["derivedCols"] == [7]
    # ย้าย พขร. ในเว็บ -> ส่งชีตแล้วเติมค่าให้เอง
    service.assign_driver("admin", 5, "302|2", "มานี มีนา")
    service.assign_driver("admin", 3, "R01|2", "")
    flush(fake2)
    assert fake2.get("ข้อมูลคน", "A5:H6") == [
        ["", "", "", "สมศักดิ์ รักงาน", "E002"], ["6 ล้อ", "302", "2", "มานี มีนา", "E003", "", "", "หน.บี"]]
    p = {x["key"]: x["cells"] for x in service.read_master("people")["rows"]}
    assert p["E003"][:3] == ["6 ล้อ", "302", "2"] and p["E002"][1] == ""
    # แก้หน้า พขร.ประจำรถ ในชีตโดยตรง -> ปุ่ม "อัปเดตค่าในชีต" / cron
    fake2.update_values([("'พขร.ประจำรถ'!F3", [["สมศักดิ์ รักงาน"]])])
    r = sync.refresh_and_import(fake2)
    assert r["written"] == 4
    assert fake2.get("ข้อมูลคน", "A5:C5") == [["10 ล้อ", "R01", "2"]]
    assert sync.refresh_and_import(fake2)["written"] == 0                        # ไม่มีอะไรเปลี่ยน = ไม่เขียน
    # ช่อง: ล้างค่าในชีต -> เติมให้ใหม่ · ค่าที่พิมพ์เองยังอยู่
    fake2.update_values([("'ข้อมูลรถ'!F5", [[""]])])
    assert sync.refresh_and_import(fake2)["written"] == 1
    assert fake2.get("ข้อมูลรถ", "F4:F6") == [["4"], ["6"], ["3"]]


# ---------------------------------------------------------------- แท็บ TMS (ชีต Planning Upload Template)
def tms_patch(monkeypatch, plan, b100=None, store=None):
    from app import tms
    from app.sheets import Sheets, SheetsError

    class P(Sheets):
        def __new__(cls, sid=None, session=None):
            if sid == config.PLAN_SHEET_ID:
                return plan
            if sid == config.B100_SHEET_ID and b100 is not None:
                return b100
            if sid == config.TMS_STORE_SHEET_ID and store is not None:
                return store
            raise SheetsError("Google Sheets ตอบกลับผิดพลาด (403): The caller does not have permission")
    monkeypatch.setattr(tms, "Sheets", P)


def test_tms_access(client, monkeypatch):
    monkeypatch.delenv("TMS_USERS", raising=False)
    assert config.tms_users() == {"got"}
    from app import tms
    assert tms.allowed("Got") and tms.allowed(" got ") and not tms.allowed("admin") and not tms.allowed("")
    login(client)
    assert b'data-tab="tms"' not in client.get("/").data
    j = call(client, "tmsState").get_json()
    assert not j["ok"] and "เฉพาะยูส" in j["error"]
    assert client.post("/api/tms.xlsx", json={"kind": "station", "date": "2026-12-22", "rows": []}).status_code == 403
    monkeypatch.setenv("TMS_USERS", "Got, ADMIN")
    assert b'data-tab="tms"' in client.get("/").data and b'id="tab-tms"' in client.get("/").data
    assert call(client, "tmsState").get_json()["ok"]


def test_tms_build(client, monkeypatch):
    import base64
    from app import jobs, tms
    from tests import tms_fixture as F
    monkeypatch.setenv("TMS_USERS", "admin")
    plan, b100 = F.plan_book(), F.b100_book()
    tms_patch(monkeypatch, plan, b100)
    login(client)
    st = call(client, "tmsReloadRef").get_json()["result"]
    assert st["ref"]["dest"] == 11 and st["ref"]["rules"] == 8 and st["z30"] is None
    # อัพไฟล์ ZOILE: รู้เองว่าไฟล์ไหนคือ 12 / 30 · อัพซ้ำ = แทนของเดิม (ไม่เบิ้ล)
    b64 = lambda raw: base64.b64encode(raw).decode()  # noqa: E731
    files = [{"name": "z12.xlsx", "data": b64(F.xlsx(F.Z12_HEAD, F.z12_rows()))},
             {"name": "z30.xlsx", "data": b64(F.xlsx(F.Z30_HEAD, F.z30_rows()))}]
    for _ in range(2):
        st = call(client, "tmsUpload", files).get_json()["result"]
    assert st["z12"]["n"] == 5 and st["z12"]["ships"] == 5 and st["z30"]["n"] == 10 and st["z30"]["refs"] == 5
    assert st["z30"]["dates"] == ["2026-12-22", "2026-12-22"] and st["z30"]["files"] == ["z30.xlsx"] and st["pump"] is None
    bad = call(client, "tmsUpload", [{"name": "x.xlsx", "data": b64(F.xlsx(["a"], [["b"]]))}]).get_json()
    assert not bad["ok"] and "ZOILE" in bad["error"]
    nop = call(client, "tmsBuild", "station").get_json()
    assert not nop["ok"] and "ตารางจัดส่งงานปั๊ม" in nop["error"]
    # ไฟล์ตารางปั๊ม: วันที่ + รอบ จากหัวกระดาษ / รถที่ยังไม่มีปลายทางไม่สร้างงาน
    st = call(client, "tmsUpload", [{"name": "ตารางปั๊ม.xlsx", "data": b64(F.pump_xlsx())}]).get_json()["result"]
    p = st["pump"]
    assert (p["date"], p["round"], p["trips"], p["drops"], p["vehicles"], p["nodest"], p["sheet"]) == (
        F.D, "1", 3, 6, 3, ["205", "163"], "PTC")
    # Got 2026-12-22: เลือกตารางปั๊มได้หลายไฟล์ -> วัน+รอบเดียวกัน = รวมเป็นชุดเดียว (เที่ยวไม่ชนกันแม้ลำดับซ้ำ) / คนละวันหรือรอบ = ไม่รับ
    two = call(client, "tmsUpload", [{"name": "a.xlsx", "data": b64(F.pump_xlsx())}, {"name": "b.xlsx", "data": b64(F.pump_xlsx())}]).get_json()
    assert two["ok"], two
    p2 = two["result"]["pump"]
    assert (p2["trips"], p2["drops"], p2["files"], p2["name"]) == (6, 12, ["a.xlsx", "b.xlsx"], "a.xlsx + b.xlsx")
    R2 = call(client, "tmsBuild", "station").get_json()["result"]["rows"]
    assert len(R2) == 12 and len({x["okey"] for x in R2}) == 12 and len({x["trip"] for x in R2}) == 6
    assert R2[6]["pump"] == "SR 1 (ไฟล์ 2)" and R2[0]["pump"] == "SR 1"
    # Got 2026-12-23 "ของงานปั๊มให้มีแบบนี้ด้วย": คนละวัน / คนละรอบ = เก็บไว้ทุกไฟล์ แล้วเลือกวันที่ + รอบตอนสร้าง
    mix = call(client, "tmsUpload", [{"name": "r1.xlsx", "data": b64(F.pump_xlsx())},
                                     {"name": "r2.xlsx", "data": b64(F.pump_xlsx(rnd="2"))},
                                     {"name": "d23.xlsx", "data": b64(F.pump_xlsx(title_date="23/12/2026"))}]).get_json()
    assert mix["ok"], mix
    pm = mix["result"]["pump"]
    assert [(x["date"], x["round"], x["trips"], x["files"]) for x in pm["sets"]] == [
        (F.D, "1", 3, ["r1.xlsx"]), (F.D, "2", 3, ["r2.xlsx"]), ("2026-12-23", "1", 3, ["d23.xlsx"])]
    assert (pm["date"], pm["round"], pm["trips"]) == (F.D, "1", 9)
    m0 = call(client, "tmsBuild", "station").get_json()["result"]                              # ไม่เลือก = ชุดแรก
    assert (m0["date"], m0["round"], len({x["trip"] for x in m0["rows"]})) == (F.D, "1", 3)
    assert any("ไม่รวมตารางปั๊มของ" in n and "รอบ 2 (3 เที่ยว)" in n for n in m0["notes"])
    m2 = call(client, "tmsBuild", "station", F.D, "2", "", {}).get_json()["result"]
    assert (m2["round"], len({x["trip"] for x in m2["rows"]})) == ("2", 3)
    assert all(x["pump"].endswith("(ไฟล์ 2)") for x in m2["rows"])
    assert all(x["round"] == "2" for x in m2["rows"])
    m3 = call(client, "tmsBuild", "station", "2026-12-23", "1", "", {}).get_json()["result"]
    assert m3["date"] == "2026-12-23" and all(x["pump"].endswith("(ไฟล์ 3)") for x in m3["rows"]) and len(m3["rows"]) == 6
    no = call(client, "tmsBuild", "station", "2026-12-24", "1", "", {}).get_json()
    assert not no["ok"] and "ไม่มีตารางปั๊มของวันที่" in no["error"] and "รอบ 2 (3 เที่ยว)" in no["error"]
    call(client, "tmsUpload", [{"name": "ตารางปั๊ม.xlsx", "data": b64(F.pump_xlsx())}])

    r = call(client, "tmsBuild", "transfer", F.D, "1", "08:00").get_json()
    assert r["ok"], r
    # โอนคลัง: S100+S101 = R100 จุดเดียว (ยอดรวม) / R200 2 จุด (ขอนแก่น +2:45)
    tr = r["result"]["rows"]
    assert "tms" not in r["result"] and r["result"]["src"]["z12"] == 5
    assert [(x["ref"], x["code"], x["seq"], x["tripNo"]) for x in tr] == [("R100", "Z16", 1, 1), ("R200", "Z16", 1, 2), ("R200", "Z06", 2, 2)]
    a = tr[0]
    assert a["origin"] == "SPRC-RY" and a["dest"] == "คลังปักธงชัย" and a["depot"] == "Fleet SR" and a["vno"] == "639"
    assert (a["n1"], a["c1"], a["n2"], a["c2"], a["nd"]) == ("ทดสอบ หนึ่ง", "T001", "ทดสอบ สอง", "T002", 2)
    assert a["q"] == [25000, 0, 0, 0, 12000, 0] and a["total"] == 37000 and (a["head"], a["tail"]) == ("กท700-0001", "70-0002")
    assert a["load"] == "2026-12-22 08:00" and a["deliver"] == "2026-12-22 17:00" and not a["iss"]   # STD R = 0.375 วัน
    assert tr[1]["n1"] == "ทดสอบ หก" and tr[1]["nd"] == 1 and tr[1]["deliver"] == "2026-12-22 18:00"  # ไม่มี R ใช้ Q 10 ชม.
    assert tr[2]["deliver"] == "2026-12-22 20:45" and tr[2]["q"][5] == 8000 and tr[2]["dest"] == "คลังขอนแก่น"
    # ปั๊ม: แยก + เป็นจุดส่ง / ชื่อซ้ำ 2 คลัง เลือกตามคลังในตาราง / Reference จากรหัส+ทะเบียน
    RS = call(client, "tmsBuild", "station", "", "", "01:00").get_json()["result"]   # ไม่เลือก = วันที่/รอบ ตามไฟล์ · เวลาตามไฟล์เสมอ
    assert (RS["date"], RS["round"], RS["time"]) == (F.D, "1", "") and any("205, 163" in n for n in RS["notes"])
    st_ = RS["rows"]
    assert [(x["pump"], x["seq"], x["code"], x["ref"]) for x in st_] == [
        ("SR 1", 1, "SE76", "R300"), ("SR 1", 2, "SF11", "R300"), ("SR 2", 1, "SE77", "R301"),
        ("LP 1", 1, "SE87", "R400"), ("LP 1", 2, "SE88", "R400"), ("LP 1", 3, "", "")]
    s0 = st_[0]
    assert s0["origin"] == "TOP" and s0["load"] == "2026-12-22 15:00" and s0["deliver"] == "2026-12-22 18:30"
    assert s0["q"][0] == 16000 and s0["total"] == 16000 and st_[1]["q"][4] == 8000 and st_[1]["deliver"] == "2026-12-22 21:15"
    assert (s0["c1"], s0["c2"], s0["nd"]) == ("T003", "T004", 2) and not s0["iss"]
    assert st_[2]["iss"]["ref"][0] == "warn" and st_[2]["iss"]["deliver"][0] == "bad"   # ทะเบียนคนละแบบ / ไม่มีเวลา
    assert st_[5]["iss"]["code"][0] == "bad" and st_[5]["pname"] == "ไม่มีปั๊มนี้" and st_[3]["deliver"] == "2026-12-24 03:10"
    assert RS["sum"]["bad"] == 2
    # Got 2026-12-23: ตารางปั๊มกับ SAP สลับรถกัน -> รหัสปลายทาง + ทะเบียนไม่ตรง แต่รหัสอยู่ใน Reference เดียว = จับคู่ด้วยรหัส (เหลือง)
    call(client, "tmsUpload", [{"name": "สลับรถ.xlsx", "data": b64(F.pump_xlsx(v1=688, v2=651))}])
    SW = call(client, "tmsBuild", "station", "", "", "", {}).get_json()["result"]["rows"]
    sw = {(x["vno"], x["code"]): x for x in SW}
    a, c = sw[("688", "SE76")], sw[("651", "SE77")]
    assert (a["ref"], a["total"], a["origin"]) == ("R300", 16000, "TOP") and a["iss"]["ref"][0] == "warn"
    assert "สลับรถ" in a["iss"]["ref"][1] and "รถ 651" in a["iss"]["ref"][1] and sw[("688", "SF11")]["ref"] == "R300"
    assert c["ref"] == "R301" and c["iss"]["ref"][0] == "warn"
    call(client, "tmsUpload", [{"name": "ตารางปั๊ม.xlsx", "data": b64(F.pump_xlsx())}])
    # B100: ตามวันที่โหลด เรียงวันส่ง/เวลาส่ง · ต้นทาง List!G30 · เวลาส่ง = โหลด + STD (ปัดเป็นนาที)
    RB = call(client, "tmsBuild", "b100", F.D, "1", "8:00").get_json()["result"]
    b = RB["rows"]
    assert [x["ref"] for x in b] == ["D46378V130T1", "D46378V639T1"] and RB["src"]["b100"] == "ชีต Data_All"
    assert b[1]["origin"] == "PPPGreen" and b[1]["code"] == "Z05" and b[1]["depot"] == "Fleet SR" and b[1]["total"] == 40000
    assert b[1]["deliver"] == "2026-12-23 03:00" and b[0]["deliver"] == "2026-12-22 14:00" and b[0]["iss"]["n1"][0] == "warn"
    # TMS: R301 ไม่มีเวลาส่ง = ข้ามทั้งเที่ยว (ไม่ส่งครึ่งเที่ยว) / B100 ระยอง ไม่มีกฎ Seq3/4 = ข้ามแล้วแจ้ง
    w = RS["tms"]["rows"] + RB["tms"]["rows"]
    r300 = [x for x in w if x["trip"] == "R300"]
    assert [(x["seq"], x["name"], x["arr"][11:], x["dep"][11:], x["dip"], x["stay"]) for x in r300] == [
        (1, "ลานจอด ไทยออยล์", "15:00", "16:00", "", 60), (2, "โรงจ่าย ไทยออยล์", "16:02", "17:02", 2, 60),
        (3, "ศรีราชา4", "18:30", "19:30", 88, 60), (4, "บ้านบึง2", "21:15", "22:15", 105, 60), (5, "จุดจบงาน", "22:17", "22:22", 2, 5)]
    assert r300[0]["lic"] == "No.651(62-0004)" and not [x for x in w if x["trip"] == "R301"]
    bt = [x for x in w if x["trip"] == "D46378V639T1"]
    assert [(x["name"], x["stay"]) for x in bt] == [("ลานจอด พีพีพี กรีน", 60), ("โรงจ่าย B100", 60), ("ลานจอดไออาร์พีซี ชุมพร", 60),
                                                    ("จุดดันน้ำมัน B100 ไออาร์พีซี ชุมพร", 30), ("จุดจบงาน", 5)]
    sk = {s[0]: s[2] for s in RS["tms"]["skipped"] + RB["tms"]["skipped"]}
    assert sorted(sk) == ["D46378V130T1", "R301"] and "Seq 3/4" in sk["D46378V130T1"] and "ยังไม่มีเวลาส่ง" in sk["R301"]
    # แก้รหัสปั๊มที่หาไม่เจอ -> สร้างใหม่ได้รหัสนั้น
    R2 = call(client, "tmsBuild", "station", "", "", "", {"LP|1|3": "se89"}).get_json()["result"]
    assert R2["rows"][5]["code"] == "SE89" and R2["rows"][5]["dest"] == "สันทราย3"

    # ไฟล์ Excel แบบเดิม -> แท็บอัพงานอ่านได้ (วันที่/รอบจากชื่อไฟล์)
    x = client.post("/api/tms.xlsx", json={"kind": "transfer", "date": F.D, "round": "1", "rows": tr})
    assert x.status_code == 200 and "filename*=UTF-8''2026-12-22_" in x.headers["Content-Disposition"]
    name = "2026-12-22_งานขนส่งโอนคลัง_รอบ1.xlsx"
    from urllib.parse import unquote
    assert unquote(x.headers["X-File-Name"]) == name
    got = jobs.parse_file(x.data, name)
    assert [(g["type"], g["round"], g["ref"], g["vno"], g["dest"], g["date"]) for g in got] == [
        ("โอนคลัง", "1", "R100", "639", "คลังปักธงชัย", F.D), ("โอนคลัง", "1", "R200", "130", "คลังปักธงชัย", F.D),
        ("โอนคลัง", "1", "R200", "130", "คลังขอนแก่น", F.D)]
    assert got[0]["drivers"] == [("T001", "ทดสอบ หนึ่ง"), ("T002", "ทดสอบ สอง")]
    from openpyxl import load_workbook
    ws = load_workbook(io.BytesIO(x.data)).active
    assert ws.title == "Template  โอนคลัง" and [c.value for c in ws[1]] == tms.HEADERS
    assert ws["D2"].value == datetime(2026, 12, 22, 8, 0) and ws["U2"].value == 25000 and ws["AA2"].value == 37000
    d = client.post("/api/tms-depot.xlsx", json={"rows": r300})
    ws = load_workbook(io.BytesIO(d.data)).active
    assert [c.value for c in ws[1]] == tms.DEPOT_HEADERS and [c.value for c in ws[2]] == [
        "R300", "No.651(62-0004)", None, "1", None, "ลานจอด ไทยออยล์", "22/12/2026", "15:00:00", "22/12/2026", "16:00:00"]
    assert ws["G2"].number_format == "@"
    assert client.post("/api/tms.xlsx", json={"kind": "x", "date": F.D, "rows": []}).status_code == 400


def test_tms_sheet_fallbacks(client, monkeypatch):
    """ZOILE จากแท็บในชีต / Data_All ยังไม่แชร์ = ใช้แท็บ B100 ในชีต Planning / ชีต Planning ยังไม่แชร์ = บอกวิธีแชร์"""
    from app import tms
    from tests import tms_fixture as F
    monkeypatch.setenv("TMS_USERS", "admin")
    tms_patch(monkeypatch, F.plan_book())          # ไม่มีชีต Data_All
    st = tms.pull_zoile("admin")
    assert st["z12"]["n"] == 5 and st["z30"]["n"] == 10 and st["z30"]["src"] == "ชีต Planning"
    R = tms.build("admin", "b100", F.D, "2")
    assert R["src"]["b100"] == "แท็บ B100 (ชีต Planning)" and len(R["rows"]) == 2 and R["round"] == "2"
    assert any("Data_All" in n for n in R["notes"]) and len(tms.build("admin", "transfer", F.D, "2")["rows"]) == 3
    R = tms.build("admin", "transfer", "2026-12-25", "1")
    assert any("ZOILE30 ไม่มีงานวันที่โหลด 25/12/2569" in n for n in R["notes"])
    assert not tms.build("admin", "b100", "2026-12-25", "1")["rows"]
    with pytest.raises(service.AppError, match="เฉพาะยูส"):
        tms.build("someone", "b100", F.D, "1")
    with pytest.raises(service.AppError, match="ประเภทงาน"):
        tms.build("admin", "x", F.D, "1")

    class NoAccess(type(F.plan_book())):
        def batch_get(self, *a, **k):
            from app.sheets import SheetsError
            raise SheetsError("Google Sheets ตอบกลับผิดพลาด (403): no")
    with pytest.raises(service.AppError, match="Viewer"):
        tms.reload_ref("admin", sh=NoAccess([]))


def test_tms_archive_uploads(client, monkeypatch):
    """Got 2026-12-22: ทุกครั้งที่อัพไฟล์ เก็บข้อมูลทั้งไฟล์ลงชีตเก็บข้อมูล (แท็บละชนิด แทนของเดิม) + ประวัติอัพไฟล์
    / ชีตยังไม่แชร์ = อัพในเว็บยังใช้ได้ แจ้งวิธีแชร์ / ไม่มีปุ่มดึง ZOILE จากชีตแล้ว"""
    import base64
    from app import tms
    from tests import tms_fixture as F
    monkeypatch.setenv("TMS_USERS", "admin")
    old = [["เก่า"] * 26 for _ in range(40)]                      # ข้อมูลเก่าในแท็บ ZOILE30 ต้องหายหมด
    store = FakeSheets([FakeSheet(154053079, "ZOILE30", old)])
    tms_patch(monkeypatch, F.plan_book(), F.b100_book(), store)
    b64 = lambda raw: base64.b64encode(raw).decode()  # noqa: E731
    z30 = F.z30_rows()
    files = [{"name": "z12.xlsx", "data": b64(F.xlsx(F.Z12_HEAD, F.z12_rows()))},
             {"name": "z30.xlsx", "data": b64(F.xlsx(F.Z30_HEAD, z30))},
             {"name": "ตารางปั๊ม 22-12.xlsx", "data": b64(F.pump_xlsx())}]
    st = tms.upload_files("admin", files)
    assert st["archive"]["ok"] and st["archive"]["tabs"] == ["ZOILE12", "ZOILE30", "ตารางปั๊ม"], st["archive"]
    assert st["storeUrl"].endswith(config.TMS_STORE_SHEET_ID + "/edit") and st["pump"]["trips"] == 3
    zt = store.get("ZOILE30", "A1:AZ")
    assert zt[0] == F.Z30_HEAD and len(zt) == 1 + len(z30) and not any("เก่า" in r for r in zt)
    assert store.book["ZOILE30"].sid == 154053079 and store.book["ZOILE30"].row_count == len(zt) + 1
    assert store.get("ZOILE12", "A1:AZ")[0] == F.Z12_HEAD
    pt = store.get("ตารางปั๊ม", "A1:Z")
    assert pt[0] == ["ตารางจัดส่ง งานปั๊ม"] and pt[2][:4] == ["คลัง", "ลำดับ", "จุดรับงาน", "เวลาถึงจุดโหลด"]
    assert pt[5][3:5] == ["22/12/2026 15:00", "22/12/2026 18:30:00"] and pt[5][7] == "651"
    log = store.get("ประวัติอัพไฟล์", "A1:H")
    assert log[0] == tms.ARCHIVE_LOG_HEAD and [r[2] for r in log[1:]] == ["ZOILE12", "ZOILE30", "ตารางจัดส่งงานปั๊ม"]
    assert log[2][3:6] == ["z30.xlsx", str(len(z30)), "2026-12-22"] and log[3][3:7] == ["ตารางปั๊ม 22-12.xlsx", "3", F.D, "1"]
    # อัพ ZOILE30 อย่างเดียวซ้ำ 2 ไฟล์ = ต่อกัน ไม่มีหัวตารางซ้ำ / แท็บอื่นไม่ถูกแตะ / ประวัติต่อท้าย
    st = tms.upload_files("admin", [files[1], files[1]])
    zt2 = store.get("ZOILE30", "A1:AZ")
    assert st["archive"]["tabs"] == ["ZOILE30"] and zt2[0] == F.Z30_HEAD and len(zt2) == 1 + 2 * len(z30)
    assert len(store.get("ประวัติอัพไฟล์", "A1:H")) == 6 and store.get("ตารางปั๊ม", "A1:A1") == [["ตารางจัดส่ง งานปั๊ม"]]
    # ยังไม่แชร์ชีต = อัพได้ปกติ แต่แจ้งให้แชร์เป็น Editor
    tms_patch(monkeypatch, F.plan_book(), F.b100_book())
    st = tms.upload_files("admin", [files[1]])
    assert st["z30"]["n"] == len(z30) and not st["archive"]["ok"] and "Editor" in st["archive"]["msg"]
    monkeypatch.setattr(config, "TMS_STORE_SHEET_ID", "")
    assert tms.upload_files("admin", [files[1]])["archive"] is None
    login(client)
    assert b'id="tmsPull"' not in client.get("/").data and not call(client, "tmsPullZoile").get_json()["ok"]
    # หัวตารางในหน้าเว็บ = หัวตารางไฟล์ Excel (27 คอลัมน์) ทั้งที่ส่งใน tmsState และค่าสำรองใน _app.html
    import json as _json
    import re as _re
    assert call(client, "tmsState").get_json()["result"]["heads"] == tms.HEADERS
    js = open(os.path.join(os.path.dirname(__file__), "..", "templates", "_app.html"), encoding="utf-8").read()
    m = _re.search(r"const TMS_HEAD = (\[.*?\]);", js, _re.S)
    assert _json.loads(m[1].replace("'", '"')) == tms.HEADERS


def test_tms_helpers():
    from app import tms
    assert tms.split_names("นายสมชาย ใจดี/นางสาว มานี มีนา") == ("สมชาย ใจดี", "มานี มีนา")
    assert tms.split_names("น.ส.ก ข") == ("ก ข", "") and tms.split_names("") == ("", "")
    assert tms.vno_from_name("PTGLG-T0640(FLEET)กท700-3210/กท63-2923") == "640" and tms.vno_from_name("ab(") == ""
    assert tms.parse_when("23/12/2569 3:10", "2026-12-21") == datetime(2026, 12, 23, 3, 10)
    assert tms.parse_when("3:10", "2026-12-21", after=datetime(2026, 12, 21, 17)) == datetime(2026, 12, 22, 3, 10)
    assert tms.parse_when(46377.75, "x") == datetime(2026, 12, 21, 18, 0) and tms.parse_when("", "x") is None
    assert tms._hm("8:00") == "08:00" and tms._hm("25:00") == "" and tms.car_key(" No. 639 ") == "NO639"
    assert tms._plus(datetime(2026, 12, 22, 8), 0.7916666666666666) == datetime(2026, 12, 23, 3, 0)


def test_tms_station_names_spaces_dots():
    """Got 2026-12-22: ชื่อปั๊มมีเว้นวรรค / จุด / คั่นปลายทางด้วยเว้นวรรคแทน + ("สันป่าตอง 3 สันป่าตอง 5")"""
    from app import tms
    names = {"สันป่าตอง3": "SA03", "สันป่าตอง5": "SA05", "ลำพูน2": "SE87", "บจก.โชคดีออยล์": "C001", "ศรีราชา 4": "SE76"}
    ref = {"byname": {}, "byname2": {}}
    for n, c in names.items():
        ref["byname"].setdefault(tms._k(n), []).append([c, "LP"])
        ref["byname2"].setdefault(tms._k(n).replace(" ", ""), []).append([c, "LP"])
    code = lambda n: tms.station_code(ref, n, "LP")[0]  # noqa: E731
    assert code("สันป่าตอง 3") == "SA03" and code("สันป่าตอง.5") == "SA05" and code(" ลำพูน 2 ด่วน") == "SE87"
    assert code("บจก โชคดีออยล์") == "C001" and code("ศรีราชา4") == "SE76" and code("ศรีราชา . 4") == "SE76"
    sp = lambda *d: tms.split_dests(ref, list(d), "LP")  # noqa: E731
    assert sp("สันป่าตอง 3 สันป่าตอง 5") == ["สันป่าตอง 3", "สันป่าตอง 5"]
    assert sp("สันป่าตอง3.สันป่าตอง5", "ลำพูน2") == ["สันป่าตอง3", "สันป่าตอง5", "ลำพูน2"]
    assert sp("สันป่าตอง 3 ลำพูน 2 ศรีราชา 4") == ["สันป่าตอง 3", "ลำพูน 2", "ศรีราชา 4"]
    assert sp("บจก.โชคดีออยล์") == ["บจก.โชคดีออยล์"] and sp("ศรีราชา 4") == ["ศรีราชา 4"]
    assert sp("สันป่าตอง 3 ไม่มีปั๊มนี้") == ["สันป่าตอง 3 ไม่มีปั๊มนี้"] and sp("ไม่มีปั๊มนี้") == ["ไม่มีปั๊มนี้"]
    # Got 2026-12-22: คำต่อท้าย "ด่วนมาก" / "รอบ1" / "รอบที่ 2" = ตัดออกเงียบๆ · คำอื่นที่ไม่รู้จักท้ายชื่อ = ตัดแล้วเตือน
    for n in ("ลำพูน 2 ด่วนมาก", "ลำพูน2 รอบ1", "ลำพูน2(ด่วน)", "ด่วนมาก ลำพูน2", "ลำพูน2 รอบที่ 2 ด่วนมาก!!", "ลำพูน2 เช้า"):
        assert tms.station_code(ref, n, "LP") == ("SE87", ""), n
    c, how = tms.station_code(ref, "ศรีราชา4 ลงก่อน", "LP")
    assert c == "SE76" and "ลงก่อน" in how
    assert tms.station_code(ref, "สันป่าตอง 9 ด่วน", "LP") == ("", "")       # ไม่ตัดเลข 9 ทิ้งไปหาปั๊มอื่น
    assert sp("สันป่าตอง 3 สันป่าตอง 5 ด่วนมาก") == ["สันป่าตอง 3", "สันป่าตอง 5"]
    assert sp("สันป่าตอง3 รอบ1 สันป่าตอง5 รอบ2") == ["สันป่าตอง3", "สันป่าตอง5"] and sp("ลำพูน2 ด่วนมาก") == ["ลำพูน2 ด่วนมาก"]


def test_tms_station_guess_by_vehicle():
    """ชื่อปั๊มที่ไม่อยู่ใน List (เช่น "น้ำมันเข้าฟลีตศรีราชา") -> เดารหัสจาก ZOILE30 ของรถคันนั้นที่ยังไม่มีแถวไหนใช้
    + รหัสที่มีเลขศูนย์นำหน้า (0000001122) จับคู่ ZOILE30 ได้ทั้งแบบ 1122 และ 0000001122"""
    from app import tms
    from tests import tms_fixture as F
    lst = F.list_rows() + [F.lrow(N="0000001122", O="ขนส่งศรีราชา", P="Fleet SR"),
                           F.lrow(N="0000001101", O="คลังแม่กลอง", P="Fleet SR")]
    ref = tms.parse_ref(lst, [], [], [], [])
    kind, z30 = tms.parse_zoile_rows([F.Z30_HEAD] + F.z30_rows())
    assert kind == "z30"
    extra = [""] * len(F.Z30_HEAD)
    extra[1], extra[4], extra[5], extra[13], extra[17] = "S401", "กท70-0007", "PTGLG-W0640(LP)/FVM/กท70-0007", "Z08200", "22.12.2026"
    extra[30], extra[32], extra[33], extra[39], extra[41], extra[42] = "R401", "D10", "1122", "10", "PT MAX DIESEL", 41000
    _, z30x = tms.parse_zoile_rows([F.Z30_HEAD] + F.z30_rows() + [extra])
    pump, _ = tms.parse_pump([["คลัง"], ["Fleet SR", 1, "22/12/2026 10:00", "22/12/2026 14:00", "น้ำมันเข้าฟลีตศรีราชา", 640, "ทดสอบ หก"],
                           ["LP", 1, "22/12/2026 17:00", "24/12/2026 3:10", "ลำพูน2+สันทราย4", 640, "ทดสอบ หก"]])
    rows = tms.build_station(ref, pump, z30x, F.D, "1", "08:00")
    r = rows[0]
    assert (r["code"], r["dest"], r["depot"], r["ref"], r["total"]) == ("0000001122", "ขนส่งศรีราชา", "Fleet SR", "R401", 41000)
    assert r["iss"]["code"][0] == "warn" and "เดารหัส" in r["iss"]["code"][1]
    assert [x["code"] for x in rows[1:]] == ["SE87", "SE88"] and all(x["ref"] == "R400" for x in rows[1:])
    # ไม่มีรหัสเหลือ (รถคันนี้ใช้ครบแล้ว) = ไม่เดา ให้พิมพ์เอง
    rows = tms.build_station(ref, pump, z30, F.D, "1", "08:00")
    assert rows[0]["code"] == "" and rows[0]["iss"]["code"][0] == "bad"
    # พิมพ์ 1122 เองก็จับคู่ได้เหมือนกัน
    rows = tms.build_station(ref, pump, z30x, F.D, "1", "08:00", {"Fleet SR|1|1": "1122"})
    assert (rows[0]["ref"], rows[0]["total"]) == ("R401", 41000)


def test_tms_transfer_schedule(client, monkeypatch):
    """Got 2026-12-22: งานโอนใช้ ถึงจุดโหลด / ถึงปลายทาง / เบอร์รถ ตามตารางงานโอน (ไฟล์ Excel) จับคู่ คลังปลายทาง + เบอร์รถ
    ไม่ตรง / ไม่เจอ = เหลือง / รถในตารางที่ไม่มีใน ZOILE = แจ้งด้านบน"""
    import base64
    from app import tms
    from tests import tms_fixture as F
    monkeypatch.setenv("TMS_USERS", "admin")
    store = FakeSheets([])
    tms_patch(monkeypatch, F.plan_book(), None, store)
    login(client)
    b64 = lambda raw: base64.b64encode(raw).decode()  # noqa: E731
    info, items, _ = tms.parse_tsched_xlsx(F.tsched_xlsx(), "ตารางงานโอน.xlsx")
    assert info["date"] == F.D and info["n"] == 3 and info["secs"] == ["TOP (ศรีราชา)", "PP_TOP (สระบุรี)"]
    assert [(x["vno"], x["code"], x["dname"], x["round"], x["tload"], x["tdest"]) for x in items] == [
        ("639", "PC", "ปักธงชัย", "", "2026-12-22 09:00", "2026-12-22 17:00"),
        ("155", "PL", "พิษณุโลก", "", "2026-12-22 06:00", "2026-12-23 00:00"),
        ("130", "KK", "ขอนแก่น", "2", "2026-12-22 10:00", "2026-12-22 23:30")]
    assert tms.parse_tsched_xlsx(F.pump_xlsx(), "x.xlsx")[0] is None          # ตารางปั๊มไม่ใช่ตารางงานโอน
    files = [{"name": "z12.xlsx", "data": b64(F.xlsx(F.Z12_HEAD, F.z12_rows()))},
             {"name": "z30.xlsx", "data": b64(F.xlsx(F.Z30_HEAD, F.z30_rows()))},
             {"name": "ตารางงานโอน 22-12.xlsx", "data": b64(F.tsched_xlsx())}]
    st = call(client, "tmsUpload", files).get_json()["result"]
    assert st["tsched"]["n"] == 3 and st["tsched"]["date"] == F.D and st["pump"] is None
    assert "ตารางงานโอน" in st["archive"]["tabs"] and store.get("ตารางงานโอน", "A1:Z")[0][0].startswith("ถ้ารู้สึกง่วง")
    assert any(r[2] == "ตารางงานโอน" and str(r[4]) == "3" for r in store.get("ประวัติอัพไฟล์", "A1:H"))
    r = call(client, "tmsBuild", "transfer", F.D, "1", "08:00").get_json()["result"]
    tr = r["rows"]
    # R100 รถ 639 ไปปักธงชัย = ตรงตาราง: โหลด 09:00 ถึง 17:00
    assert (tr[0]["vno"], tr[0]["load"], tr[0]["deliver"], tr[0]["sched"]) == ("639", "2026-12-22 09:00", "2026-12-22 17:00", "TOP (ศรีราชา) ลำดับ 1")
    # Got 2026-12-23: เวลาที่ตั้ง 8:00 ชม. แต่ STD (ขับ 2 คน SPRC-RY -> ปักธงชัย, Q = 9 ชม.) = 18:00 -> เตือน + ให้เลือก
    assert set(tr[0]["iss"]) == {"deliver"} and "ไม่ตรง STD 18:00" in tr[0]["iss"]["deliver"][1]
    sd = r["std"]
    assert sd["pending"] == 1 and sd["ok"] == 0 and sd["tol"] == 10 and not sd["cols"] and not sd["diff"]
    it = sd["items"][0]
    assert (it["trip"], it["set"], it["std"], it["setH"], it["stdH"], it["diff"], it["choice"]) == (
        "T:R100", "2026-12-22 17:00", "2026-12-22 18:00", "8:00", "9:00", -60, "")
    # Got 2026-12-23: จำนวนคนขับในตารางงานโอน = ช่องชื่อ มี "+" = 2 คน / ลงท้าย 1 = 1 คน
    for names, nd in (("บัญญัติ + จักรพันธ์", 2), ("บัญญัติ +", 2), ("ทวี+", 2), ("ชัยรัตน์ + 193 วิรัตน์", 2),
                      ("ประจักร์ 1", 1), ("153 โชคชัย 1", 1), ("177 ประพันธ์ 1", 1), ("สมภาร", None)):
        assert tms.sched_nd({"names": names, "nd": ""}) == nd, names
    assert tms.sched_nd({"names": "สมภาร", "nd": "ขับ 2 คน"}) == 2 and tr[0]["snd"] == 2
    assert "ขับ 2 คน (ตามตาราง)" in it["what"]
    rs = call(client, "tmsBuild", "transfer", F.D, "1", "", {"_std": {"T:R100": "std"}}).get_json()["result"]
    assert rs["rows"][0]["deliver"] == "2026-12-22 18:00" and not rs["rows"][0]["iss"] and rs["std"]["pending"] == 0
    assert rs["rows"][0]["dsrc"] == "STD (เลือกแล้ว)" and rs["std"]["items"][0]["choice"] == "std"
    rk = call(client, "tmsBuild", "transfer", F.D, "1", "", {"_std": {"T:R100": "set"}}).get_json()["result"]
    assert rk["rows"][0]["deliver"] == "2026-12-22 17:00" and not rk["rows"][0]["iss"] and rk["std"]["pending"] == 0
    # R200 รถ 130 (รอบ 2 ในตาราง): ZOILE ไปปักธงชัย แต่ตารางเขียน KK ขอนแก่น -> ใช้เวลาตามตาราง + เหลือง / จุดที่ 2 = +2:45
    r2r = call(client, "tmsBuild", "transfer", F.D, "2").get_json()["result"]
    t2 = r2r["rows"]
    assert r2r["round"] == "2" and [x["vno"] for x in t2] == ["130", "130"] and all(x["round"] == "2" for x in t2)
    assert (t2[0]["load"], t2[0]["deliver"], t2[1]["load"], t2[1]["deliver"]) == (
        "2026-12-22 10:00", "2026-12-22 23:30", "2026-12-22 10:00", "2026-12-23 02:15")
    # STD ขับ 1 คน ("หก 1" ในตาราง) SPRC-RY -> ปักธงชัย = 10 ชม. -> 20:00 / เลือก STD = จุดที่ 2 เลื่อนตาม (+2:45)
    assert r2r["std"]["items"][0]["std"] == "2026-12-22 20:00" and t2[0]["snd"] == 1 and "n2" not in t2[0]["iss"]
    t2s = call(client, "tmsBuild", "transfer", F.D, "2", "", {"_std": {"T:R200": "std"}}).get_json()["result"]["rows"]
    assert (t2s[0]["deliver"], t2s[1]["deliver"]) == ("2026-12-22 20:00", "2026-12-22 22:45")
    assert t2[0]["iss"]["load"][0] == "warn" and "ไม่ตรงกับ ZOILE" in t2[0]["iss"]["load"][1]
    assert r2r["other"] == {"1": 1} and not any(x["vno"] == "155" for x in r2r["zcmp"])
    # Got 2026-12-23 "ถ้าใน Zoil30 กับ ตาราง ... ไม่ตรงกันให้แจ้งเตือน": R200 ไปปักธงชัยใน ZOILE แต่ตารางเป็นขอนแก่น = ปลายทางไม่ตรง
    assert [(x["cat"], x["vno"]) for x in r2r["zcmp"]] == [("dest", "130")]
    # มีในตาราง ไม่มีใน ZOILE -> กล่องสรุป ZOILE30 กับตาราง (ไม่ใช่หมายเหตุด้านบนแล้ว)
    assert [(x["cat"], x["vno"]) for x in r["zcmp"]] == [("missing", "155")] and "พิษณุโลก" in r["zcmp"][0]["msg"]
    assert (r["round"], r["time"]) == ("1", "") and [x["vno"] for x in tr] == ["639"]   # รอบ 1: รถ 130 เป็นรอบ 2 ในตาราง
    assert r["other"] == {"2": 1} and not r["merged"]
    # Got 2026-12-22: เลือกได้ว่าจะรวมเที่ยวรอบอื่นไว้ในรอบที่สร้างไหม (merge) -> ทุกเที่ยวเป็นรอบ 1 เวลาตามตารางเหมือนเดิม
    rm = call(client, "tmsBuild", "transfer", F.D, "1", "", {}, True).get_json()["result"]
    assert rm["merged"] and [x["vno"] for x in rm["rows"]] == ["639", "130", "130"] and {x["round"] for x in rm["rows"]} == {"1"}
    assert rm["rows"][1]["load"] == "2026-12-22 10:00"
    # วันอื่นที่ไม่มีในตาราง = ใช้เวลาที่ตั้ง + แจ้ง
    r2 = call(client, "tmsBuild", "transfer", "2026-12-23", "1", "08:00").get_json()["result"]
    assert any("ไม่มีงานวันที่โหลด" in n and "ตารางงานโอน" in n for n in r2["notes"])


def test_tms_ods_upload(client, monkeypatch):
    """Got 2026-12-22 "ได้ทั้ง .ods และ .xlsx ด้วย": ไฟล์ .ods แปลงเป็น .xlsx แล้วอ่านแบบเดิม ผลเหมือนไฟล์ .xlsx"""
    import base64
    from app import ods, tms
    from tests import tms_fixture as F
    monkeypatch.setenv("TMS_USERS", "admin")
    tms_patch(monkeypatch, F.plan_book(), None, FakeSheets([]))
    login(client)
    raw = F.tsched_ods()
    assert ods.is_ods(raw) and not ods.is_ods(F.tsched_xlsx()) and not ods.is_ods(b"hello")
    name, rows = ods.ods_sheets(raw)[0]
    assert name == "Sheet1" and len(rows) == 10 and rows[0][0].startswith("โหลด TOP") and rows[2][4] == "PC  ปักธงชัย น้ำมันด่วน"
    info, items, _ = tms.parse_tsched_xlsx(ods.ods_to_xlsx(raw), "Untitled 1.ods")
    assert [(x["vno"], x["code"], x["dname"], x["round"], x["tload"], x["tdest"], x["nd"]) for x in items] == [
        ("639", "PC", "ปักธงชัย", "", "2026-12-22 09:00", "2026-12-22 17:00", "2"),
        ("155", "PL", "พิษณุโลก", "", "2026-12-22 06:00", "2026-12-23 00:00", "1"),
        ("130", "KK", "ขอนแก่น", "2", "2026-12-22 10:00", "2026-12-22 23:30", "1")]
    b64 = lambda r: base64.b64encode(r).decode()  # noqa: E731
    st = call(client, "tmsUpload", [{"name": "Untitled 1.ods", "data": b64(raw)}]).get_json()["result"]
    assert st["tsched"]["n"] == 3 and st["tsched"]["files"] == ["Untitled 1.ods"]
    bad = call(client, "tmsUpload", [{"name": "x.ods", "data": b64(F.tsched_ods(doctype=True))}]).get_json()
    assert not bad["ok"] and "ไม่รองรับ" in bad["error"]


def test_tms_round_time_inputs(client, monkeypatch):
    """Got 2026-12-22 22:44 "B100 เอาเหมือนเดิม งานโอน มีให้กดเลือกรอบด้วย":
    B100 = วันที่ + รอบ + เวลาโหลดที่เลือก (แบบเดิม) / งานโอน = วันที่ + รอบ (เวลาตามตาราง ไม่มีตาราง = 08:00) ไม่รับเวลาจากหน้าเว็บ"""
    from tests import tms_fixture as F
    monkeypatch.setenv("TMS_USERS", "admin")
    tms_patch(monkeypatch, F.plan_book(), F.b100_book(), FakeSheets([]))
    login(client)
    b = call(client, "tmsBuild", "b100", F.D, "2", "17:30").get_json()["result"]
    assert b["round"] == "2" and b["time"] == "17:30" and b["rows"][0]["load"] == "2026-12-22 17:30"
    import base64
    b64 = lambda raw: base64.b64encode(raw).decode()  # noqa: E731
    call(client, "tmsUpload", [{"name": "z12.xlsx", "data": b64(F.xlsx(F.Z12_HEAD, F.z12_rows()))},
                               {"name": "z30.xlsx", "data": b64(F.xlsx(F.Z30_HEAD, F.z30_rows()))}])
    t = call(client, "tmsBuild", "transfer", F.D, "2", "17:30").get_json()["result"]   # ไม่มีตาราง = ทุกเที่ยว รอบที่เลือก 08:00
    assert t["round"] == "2" and t["time"] == "" and len(t["rows"]) == 3 and t["rows"][0]["load"] == "2026-12-22 08:00"
    assert any("ยังไม่ได้อัพตารางงานโอน" in n for n in t["notes"])


def test_pull_masters_when_sheet_edited_directly(fake, monkeypatch):
    """Got 2026-12-23: แก้ชื่อ/รหัส SAP ในชีตข้อมูลคนโดยตรง -> หน้าเว็บเรียก /api/sync แล้วดึงเข้ามาให้เอง (ไม่เกินทุก 10 นาที)"""
    monkeypatch.setattr(config, "sheets_enabled", lambda: True)
    ps = fake.book["ข้อมูลคน"]
    ps.set(3, 5, ps.mk("สมชาย ใจดีมาก")); ps.set(3, 8, ps.mk(1000000321))
    who = lambda: next(x for x in service.read_master("people")["rows"] if x["key"] == "E001")["cells"]
    assert sync.pull_masters_if_stale(sh=fake) == {"pulled": False, "changed": False}     # เพิ่งดึงไป = ยังไม่ดึง
    assert who()[5] == "สมชาย ใจดี"
    old = "update master_meta set synced_at = now() - interval '11 minutes'"
    db.execute(old)
    service.update_master_row("admin", "vehicles", 4, "R01", {"2": "70-1234"})            # มีการแก้ในเว็บที่ยังไม่ถึงชีต
    assert sync.pull_masters_if_stale(sh=fake)["pulled"] is False                         # ไม่ดึงทับ
    assert service.read_master("vehicles")["rows"][0]["cells"][2] == "70-1234"
    flush(fake)                                                                           # ส่งแล้ว (flush ดึงรายชื่อกลับเองด้วย)
    assert who()[5] == "สมชาย ใจดีมาก" and who()[8] == "1000000321"
    ps.set(3, 7, ps.mk("089-0000000"))
    assert sync.pull_masters_if_stale(sh=fake)["pulled"] is False                         # flush เพิ่งดึงไป
    db.execute(old)
    assert sync.pull_masters_if_stale(sh=fake) == {"pulled": True, "changed": True}
    assert who()[7] == "089-0000000"
    db.execute(old)
    assert sync.pull_masters_if_stale(sh=fake) == {"pulled": True, "changed": False}      # ไม่มีอะไรเปลี่ยน
    assert service.read_master("vehicles")["rows"][0]["cells"][2] == "70-1234"


def test_tms_std_columns_and_pump_check(client, monkeypatch):
    """Got 2026-12-23: เวลาที่ตั้งไม่ตรง STD = เตือน + เลือกได้ว่าใช้เวลาไหน (งานปั๊มดู STD.Time:สถานี AT:AV)
    / "ถ้า มีคอลัมอะไรเปลี่ยนไปให้แจ้งเตือนด้วย": หาคอลัมน์ STD จากชื่อหัว ย้าย = อ่านที่ใหม่ + เตือน / หัวเปลี่ยน = เตือนจนกดรับทราบ"""
    import base64
    from app import db, tms
    from tests import tms_fixture as F
    from tests.fake_sheets import FakeSheet
    monkeypatch.setenv("TMS_USERS", "admin")
    book = F.plan_book()
    tms_patch(monkeypatch, book, None, FakeSheets([]))
    login(client)
    db.execute("delete from tms_store")
    b64 = lambda raw: base64.b64encode(raw).decode()  # noqa: E731
    call(client, "tmsUpload", [{"name": "z12.xlsx", "data": b64(F.xlsx(F.Z12_HEAD, F.z12_rows()))},
                               {"name": "z30.xlsx", "data": b64(F.xlsx(F.Z30_HEAD, F.z30_rows()))},
                               {"name": "ตารางปั๊ม.xlsx", "data": b64(F.pump_xlsx())}])
    r = call(client, "tmsBuild", "station", F.D, "1", "", {}).get_json()["result"]
    # SE76 (TOP) STD 3:30 = ตรงกับตาราง (15:00 -> 18:30) / SE87 ไม่มีใน STD = เช็คไม่ได้ (เหลือง)
    assert r["std"]["ok"] == 1 and not r["std"]["items"] and len(r["std"]["nostd"]) == 1 and "SE87" in r["std"]["nostd"][0]
    assert "เช็คเวลากับ STD ไม่ได้" in r["rows"][3]["iss"]["deliver"][1]
    assert r["zcmp"] == []                                                      # ZOILE30 ตรงกับตารางปั๊มทุกอย่าง
    # Got 2026-12-23 "ถ้าใน Zoil30 กับ ตาราง ทั้งปั๊มทั้งโอน ไม่ตรงกันให้แจ้งเตือน": พขร. / ปลายทางเกิน / Reference ที่ตารางไม่มี
    orig = [list(x) for x in F.Z30]
    z = [list(x) for x in F.Z30]
    z[7][3] = "นายคนอื่น ขับแทน"                                                  # R301 (รถ 688) คนขับไม่ตรงตาราง
    z.append(["S300", "กท62-0003", "PTGLG-W0651(SR)/FVM/กท62-0003", "นายทดสอบ สาม/นายทดสอบ สี่", "Z08100", "R300", "D11", "ZSE89", "PT MAX DIESEL", 500])
    z.append(["S500", "กท62-0003", "PTGLG-W0651(SR)/FVM/กท62-0003", "นายทดสอบ สาม", "Z08100", "R500", "D12", "ZSE90", "PT MAX DIESEL", 700])
    z.append(["S600", "กท99-0099", "PTGLG-W0999(SR)/FVM/กท99-0099", "นายใคร", "Z08100", "R600", "D13", "ZSE90", "PT MAX DIESEL", 900])
    monkeypatch.setattr(F, "Z30", z)
    call(client, "tmsUpload", [{"name": "z30.xlsx", "data": b64(F.xlsx(F.Z30_HEAD, F.z30_rows()))}])
    r = call(client, "tmsBuild", "station", F.D, "1", "", {}).get_json()["result"]
    zc = {(x["cat"], x["vno"]): x["msg"] for x in r["zcmp"]}
    assert set(zc) == {("dest", "651"), ("driver", "688"), ("extra", "651")}, zc     # รถ 999 ไม่อยู่ในตาราง = ไม่เทียบ (ZOILE30 มีงานทั้งบริษัท)
    assert "SE89 สันทราย3" in zc[("dest", "651")] and "R300" in zc[("dest", "651")]
    assert "คนอื่น ขับแทน" in zc[("driver", "688")] and r["rows"][2]["iss"]["n1"][0] == "warn"
    assert "R500" in zc[("extra", "651")] and "รอบนี้" in zc[("extra", "651")]
    assert "สะกดต่างกัน" not in zc[("driver", "688")]
    monkeypatch.setattr(F, "Z30", orig)
    call(client, "tmsUpload", [{"name": "z30.xlsx", "data": b64(F.xlsx(F.Z30_HEAD, F.z30_rows()))}])
    # แก้ STD ของ SE76 เป็น 6 ชม. -> ไม่ตรง ต้องเลือก / เลือก STD = จุดแรก 21:00 จุดที่ 2 +2:45
    st = book.book["STD.Time:สถานี"]
    st.set(1, 45, FakeSheet.mk(0.25))
    tms.reload_ref("admin")
    r = call(client, "tmsBuild", "station", F.D, "1", "", {}).get_json()["result"]
    it = r["std"]["items"][0]
    assert (it["trip"], it["set"], it["std"], it["diff"], it["stdH"]) == ("S:SR|1", "2026-12-22 18:30", "2026-12-22 21:00", -150, "6:00")
    assert r["rows"][0]["iss"]["deliver"][0] == "warn" and r["std"]["pending"] == 1
    r = call(client, "tmsBuild", "station", F.D, "1", "", {"_std": {"S:SR|1": "std"}}).get_json()["result"]
    assert (r["rows"][0]["deliver"], r["rows"][1]["deliver"]) == ("2026-12-22 21:00", "2026-12-22 23:45")
    assert r["std"]["pending"] == 0 and "deliver" not in r["rows"][0]["iss"]
    assert ("ศรีราชา4", "2026-12-22 21:00") in [(w["name"], w["arr"]) for w in r["tms"]["rows"]]   # แผน TMS ใช้เวลาที่เลือก
    # แทรกคอลัมน์ F ในแท็บ STD.Time:โอนคลัง -> Q ย้ายไป R: ยังอ่านเวลาถูก + เตือนย้าย + เตือนหัวเปลี่ยนจนกดรับทราบ
    tr = book.book["STD.Time:โอนคลัง"]
    for i, row in enumerate(tr.rows):
        row.insert(5, FakeSheet.mk("หมายเหตุ" if i == 0 else "x"))
    tms.reload_ref("admin")
    t = call(client, "tmsBuild", "transfer", F.D, "1", "").get_json()["result"]
    assert t["rows"][0]["deliver"] == "2026-12-22 17:00"                       # Q 9 ชม. (ย้ายไป R) อ่านถูก
    assert any("ย้ายจาก Q ไป R" in m for m in t["std"]["cols"])
    assert any("เพิ่มคอลัมน์ F \"หมายเหตุ\"" in m for m in t["std"]["diff"])
    ack = call(client, "tmsStdAck").get_json()
    assert ack["ok"], ack
    t = call(client, "tmsBuild", "transfer", F.D, "1", "").get_json()["result"]
    assert not t["std"]["cols"] and not t["std"]["diff"] and t["rows"][0]["deliver"] == "2026-12-22 17:00"
    # เปลี่ยนชื่อหัว R -> ไม่พบหัว = อ่านที่เดิม + เตือน
    tr.set(0, 17, FakeSheet.mk("ชม."))
    tms.reload_ref("admin")
    t = call(client, "tmsBuild", "transfer", F.D, "1", "").get_json()["result"]
    assert any("ไม่พบหัวคอลัมน์ \"เวลาเดินทางถึงปลายทาง(ชม.)\"" in m and "ตอนนี้ R คือ \"ชม.\"" in m for m in t["std"]["cols"])
    assert any("หัว R เปลี่ยนจาก" in m for m in t["std"]["diff"])


# ===================== เมนูจัดรถ (Got 2026-12-24) =====================
DSP_KM = [  # [ref, เบอร์รถ, วัน, เวลา, Distance, กิโลวิ่ง, ปลายทาง, ต้นทาง]  (ข้อมูลสมมติ)
    ["R1", "901", "2026-12-20", "01:00", "150", "", "PTC-STA-ใกล้หนึ่ง1", "1219"],
    ["R2", "901", "2026-12-22", "01:00", "150", "300", "PTC-STA-ใกล้หนึ่ง1", "1219"],
    ["R2", "901", "2026-12-22", "01:00", "120", "", "PTC-STA-ใกล้สอง2(กม.5)", "1219"],
    ["R3", "0902", "2026-12-22", "01:00", "500", "", "PTC-STA-ไกลหนึ่ง", "TOP SR"],
    ["R4", "903", "2026-12-23", "09:00", "300", "", "PTC-STA-กลางหนึ่ง3", "1219"],
    ["R5", "904", "2026-12-23", "09:00", "90", "", "PTC-STA-คลังอื่น", "1233"],
    ["", "904", "2026-12-23", "09:00", "90", "", "x", "1219"],
    ["R6", "904", "ไม่มีวันที่", "09:00", "90", "", "x", "1219"],
]


def dsp_pump_xlsx(vehicles=((901, 1, 1, "ก หนึ่ง", ""), (902, 1, 2, "ข หนึ่ง", "ข สอง"), (903, 17, 2, "ค หนึ่ง", "ค สอง"), (904, 1, 1, "ง หนึ่ง", "")),
                  dests=(("ใกล้หนึ่ง+ใกล้สอง2 ด่วน", 1), ("ไกลหนึ่ง", 17), ("กลางหนึ่ง3", 1))):
    """ตารางปั๊มย่อ: เที่ยวแถว 6-8 / รถแถว 10-13 / ชื่อ = สูตร (มีค่าที่คิดไว้แล้วเหมือนไฟล์จริง)"""
    import re
    import zipfile
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "PTC"
    ws["A1"], ws["A2"] = "ตารางจัดส่ง งานปั๊ม", "รายงานการรับน้ำมันที่ TOP_SR วันที่ 25/12/2026 รอบ1"
    ws.append(["คลัง", "ลำดับ", "จุดรับงาน", "เวลาถึงจุดโหลด", "เวลาถึงปั๊ม", "ปลายทาง", "ตรวจ", "เบอร์รถ", "ชื่อคนโหลด", "ชื่อ-สกุล 2", "พขร.1", "พขร.2"])
    ws["A5"], ws["B5"], ws["F5"] = "KK", "KK", "KK ติดต่อ"
    cache = {}
    for r in range(6, 14):
        ws.cell(r, 9, f'=IF(K{r}="","",VLOOKUP(H{r},ข้อมูล!A:C,K{r}+1,0))')
        ws.cell(r, 10, f'=IF(L{r}="","",VLOOKUP(H{r},ข้อมูล!A:C,L{r}+1,0))')
        ws.cell(r, 11, 1), ws.cell(r, 12, 2)
    for i, (d, h) in enumerate(dests):
        for c, v in ((2, i + 1), (3, "ไทยออยล์ ศรีราชา"), (4, datetime(2026, 12, 25, h)), (5, datetime(2026, 12, 25, h) + timedelta(hours=(7, 15, 9.75)[i % 3])), (6, d)):
            ws.cell(6 + i, c, v)
    for i, (v, h, nd, n1, n2) in enumerate(vehicles):
        r = 10 + i
        ws.cell(r, 4, datetime(2026, 12, 25, h)), ws.cell(r, 8, v)
        if nd == 1:
            ws.cell(r, 12).value = None
        cache[f"I{r}"], cache[f"J{r}"] = n1, n2
    w2 = wb.create_sheet("ข้อมูล")
    for v in vehicles:
        w2.append([v[0], v[3], v[4]])
    b = io.BytesIO()
    wb.save(b)
    src, out = zipfile.ZipFile(b), io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n in src.namelist():
            x = src.read(n)
            if n == "xl/worksheets/sheet1.xml":
                x = re.sub(r'<c r="([IJ]\d+)"([^>]*)>(<f>.*?</f>)<v\s*/?>(?:</v>)?</c>',
                           lambda m: f'<c r="{m[1]}"{m[2]} t="str">{m[3]}<v>{cache.get(m[1], "")}</v></c>', x.decode()).encode()
            z.writestr(n, x)
    return out.getvalue()


class DspSheet:
    rows = [["GPSDateTime", "LocalLocation", "เบอร์รถ", "KMจากปัจจุบันถึงฟลีต", "เวลาเดินทางถึงฟลีต", "ถึงจุดรับน้ำมัน"],
            ["24/12/2026, 20:00:00", "ฟลีต", "0901", "0", "00:00", ""], ["24/12/2026, 20:00:00", "ฟลีต", "902", "0", "00:00", ""],
            ["24/12/2026, 20:00:00", "ไกล", "903", "100", "02:30", ""], ["24/12/2026, 20:00:00", "ไกล", "904", "800", "20:00", ""]]

    def get(self, *_a):
        return self.rows


def dsp_setup(raw=None):
    import base64
    from app import dispatch as D
    D.upload_km("Got", "KM.xlsx", DSP_KM)
    D.upload_pump("Got", "ตารางจัดส่ง งานรวมปั๊ม 25.12.2026 รอบ1.xlsx", base64.b64encode(raw or dsp_pump_xlsx()).decode())
    return D


def test_dispatch_rules(fake):
    from app import dispatch as D
    assert [D.band(x) for x in (None, 0, 1, 200, 201, 400, 401)] == ["", "", "near", "near", "mid", "mid", "far"]
    # ไกล 401-600 / ไกลมาก 601+ (Got 2026-12-26 "เงื่อนไขยังเหมือนเดิม" = กฎเดียวกับไกล แต่ซ้ำ = สายเดิมจริงๆ)
    assert [D.kind(x) for x in (None, 200, 400, 401, 600, 601)] == ["", "near", "mid", "far", "far", "xfar"] and D.band(601) == "far"
    tags = lambda km, *last: [x[2] for x in D.pair(dsp_t(km), dsp_v(nd=2, last=last), True)[1] if x[2]]  # noqa: E731
    cost = lambda km, *last: D.pair(dsp_t(km), dsp_v(nd=2, last=last), True)[0]  # noqa: E731
    assert tags(500, 500) == ["ไกลซ้ำ 2 รอบ"] and tags(650, 650) == ["ไกลมากซ้ำ 2 รอบ"] and tags(650, 650, 700) == ["ไกลมากซ้ำ 3 รอบ"]
    assert not tags(650, 500) and not tags(500, 650) and tags(650, 700, 500) == ["วิ่งยาว 3 รอบติด"] and tags(500, 650, 500) == ["ไกลซ้ำ 2 รอบ"]
    # สลับกับใกล้/กลางดีสุด > สลับไกล-ไกลมาก > ซ้ำสายเดิม
    assert cost(650, 300) < cost(650, 500) < cost(650, 650) and cost(500, 100) < cost(500, 650) < cost(500, 500) and cost(650, 700, 500) < cost(650, 650, 700)
    # ไกลมากกระจายให้ทุกคัน: คันที่ได้น้อยไปก่อน แต่ไม่ยอมให้ซ้ำสายเดิมเพราะเรื่องนี้
    v = lambda n, last, share: dsp_v(n, 2, [last], share=(share, 0))  # noqa: E731
    one = lambda *vs: D.arrange([{**dsp_t(650), "row": 1, "vno": "", "org": "TOP SR"}], list(vs), True)[1]  # noqa: E731
    assert one(v("1", 300, 3), v("2", 300, 0), v("3", 300, 1)) == "2" and one(v("1", 300, 5), v("2", 650, 0)) == "1"
    w = D.pair(dsp_t(650), dsp_v(vtype=D.SR_TYPE), True)[1]
    assert ["bad", "ขับ 1 คน แต่เป็นสายไกลมาก (ให้เปลี่ยนรถ หรือเพิ่มคนขับ)", "ขับ 1 ไปไกล"] in w and "ปั๊มศรีราชาไปไกล" in [x[2] for x in w]
    assert D.name_key("PTC-STA-บางซ้าย2(ถ.บางบัวทอง-ส") == "บางซ้าย2" and D.name_key("บจก.โชคดีออยล์จำกัด") == D.name_key("บริษัท โชคดี ออยล์ จำกัด")
    assert D.split_dest("วังน้อย+วังน้อย5(กม. 72) รอแก้ไขออเดอร์ 08.00 น.") == ["วังน้อย", "วังน้อย5(กม. 72)"]
    assert D.split_dest("บางปะกง3+บางปะกง  ด่วน 7ช่อง") == ["บางปะกง3", "บางปะกง"]
    assert D.assign_min([[4, 1, 3], [2, 0, 5]]) == [1, 0]
    data, bad = D.parse_km(DSP_KM)
    assert bad == 2 and len(data["trips"]) == 5
    t = {x[5]: x for x in data["trips"]}
    assert t["R2"][:5] == ["901", "2026-12-22", "01:00", 150, "ใกล้หนึ่ง1"] and t["R3"][0] == "902"      # 1 Ref = 1 เที่ยว กม. จุดไกลสุด
    book = D.KmBook(data["stations"], [("พิกัดเอา", 13.2, 101.0)])
    assert book.find("TOP SR", "ใกล้หนึ่ง") == (150, "") and book.find("TOP SR", "ใกล้สอง2(กม.5)") == (120, "")
    assert book.find("TOP SR", "กลางหนึ่ง9") == (300, "ใช้ค่าเฉลี่ยของปั๊มชื่อเดียวกัน") and book.find("TOP SR", "พิกัดเอา")[1]
    assert book.find("TOP SR", "คลังอื่น") == (None, "")             # ต้นทาง Fleet SR ปนกันหลายคลัง ไม่ใช้
    dsp_setup()
    now = datetime(2026, 12, 24, 20, 0)
    with pytest.raises(service.AppError):
        D.build("admin")
    R = D.build("Got", sh=DspSheet(), now=now)
    rows = {r["row"]: r for r in R["rows"]}
    assert [rows[x]["band"] for x in (6, 7, 8)] == ["near", "far", "mid"]
    # ไกล -> รถขับ 2 ที่เพิ่งไปสายกลาง (903 ไม่ใช่ 902 ที่เพิ่งไปไกล) / 901 ไปใกล้มา 2 รอบติด -> กลาง / 904 กลับไม่ทัน
    assert {x: r["vno"] for x, r in rows.items()} == {6: "902", 7: "903", 8: "901"}
    assert any("ขับ 1 คน ไปสายกลาง 300 กม." in x[1] for x in rows[8]["w"]) and all(x[0] == "info" for x in rows[7]["w"])
    assert R["sum"]["left"] == 1 and R["sum"]["bad"] == 0
    X = D.build("Got", kms={"7": 700}, sh=DspSheet(), now=now)
    x = {r["row"]: r for r in X["rows"]}
    assert x[7]["kind"] == "xfar" and x[7]["vno"] == rows[7]["vno"] and X["sum"]["band"] == {"near": 1, "mid": 1, "far": 0, "xfar": 1}
    q = next(a for a in R["audit"] if a["t"] == "งานไกล/ไกลมาก กระจายให้รถขับ 2 คน")
    assert (q["n"], q["of"], q["hit"], q["miss"]) == (1, 1, [], "") and q["say"].startswith("30 วันล่าสุดก่อนรอบนี้ ได้ไปน้อยสุด 0 เที่ยว (รถ 903) มากสุด 1 เที่ยว (รถ 902)")
    assert X["sum"]["share"] == {"days": 30, "all": 2, "none": ["902", "903"]} and any("รถขับ 2 คนที่ได้น้อยสุด 0 เที่ยว" in q[1] for q in x[7]["w"])
    assert R["sum"]["band"] == {"near": 1, "mid": 1, "far": 1, "xfar": 0} and all(h["kind"] == D.kind(h["km"]) for v in R["vehicles"] for h in v["hist"])
    # เลือกเอง: ขับ 1 ไปไกล = แดง / พิมพ์กม. เอง / กลับไม่ทัน = แดง
    R = D.build("Got", kms={"8": 90}, assign={"7": "901", "8": "904"}, sh=DspSheet(), now=now)
    rows = {r["row"]: r for r in R["rows"]}
    assert ["bad", "ขับ 1 คน แต่เป็นสายไกล (ให้เปลี่ยนรถ หรือเพิ่มคนขับ)", "ขับ 1 ไปไกล"] in rows[7]["w"]
    assert all(len(x) == 3 and (x[2] or x[0] == "info") for q in rows.values() for x in q["w"])
    assert rows[8]["band"] == "near" and any(x[0] == "bad" and "ไม่ทันเวลาโหลด" in x[1] for x in rows[8]["w"]) and rows[6]["vno"] == ""
    # มีแต่รถขับ 1 = ใส่รถให้ครบก่อน แล้วเตือน (Got 2026-12-26) / รถไม่พอ = เว้นว่าง
    dsp_setup(dsp_pump_xlsx(vehicles=((901, 17, 1, "ก หนึ่ง", ""), (904, 17, 1, "ง หนึ่ง", ""))))
    R = D.build("Got", sh=DspSheet(), now=now)
    rows = {r["row"]: r for r in R["rows"]}
    assert rows[6]["km"] == 150 and rows[7]["vno"] == "" and "รถในไฟล์ไม่พอ" in rows[7]["w"][0][1] and rows[6]["vno"] and rows[8]["vno"]
    dsp_setup(dsp_pump_xlsx(vehicles=((901, 17, 1, "ก หนึ่ง", ""), (904, 17, 1, "ง หนึ่ง", ""), (905, 17, 1, "จ หนึ่ง", ""), (906, 17, 1, "ฉ หนึ่ง", ""))))
    R = D.build("Got", sh=DspSheet(), now=now)
    rows = {r["row"]: r for r in R["rows"]}
    assert R["sum"]["empty"] == 0 and R["sum"]["left"] == 1 and R["sum"]["chk"]["solo"] == 1
    assert ["bad", "ขับ 1 คน แต่เป็นสายไกล (ให้เปลี่ยนรถ หรือเพิ่มคนขับ)", "ขับ 1 ไปไกล"] in rows[7]["w"]
    left = next(v for v in R["vehicles"] if not v["used"])
    assert any(x[1].endswith(f"{left['n1']} (รถ {left['vno']})") and "คนขับที่ 2" in x[1] for x in rows[7]["w"])
    # เอารถออกเอง ทั้งที่ยังมีรถเหลือ = ไม่บอกว่ารถไม่พอ
    B = D.build("Got", assign={"6": "901"}, sh=DspSheet(), now=now)
    assert [r["w"][0][1] for r in B["rows"] if not r["vno"]] == ["ยังไม่มีรถ"] * 2
    # จำเป็นต้องให้ขับ 1 ไปไกล: คันขับ 2 ได้เที่ยวที่ไกลกว่า คันขับ 1 ได้เที่ยวไกลที่ กม. น้อยสุด
    ts = [{**dsp_t(k), "row": i, "vno": "", "org": "TOP SR"} for i, k in enumerate((668, 422, 621))]
    vs = [dsp_v("1", 1, [150]), dsp_v("2", 2, [500]), dsp_v("3", 2, [500]), dsp_v("4", 1, [150])]
    got = D.arrange(ts, vs, True)
    assert got[1] in ("1", "4") and {got[0], got[2]} == {"2", "3"}
    # ปั๊มศรีราชาไปไกลเป็นคันสุดท้าย: ยอมไปกลาง ให้รถขับ 1 คันอื่นไปไกล แม้คันอื่นเข้ากับสายกลางมากกว่า / ไม่มีคันอื่น = ไปพร้อมป้ายเตือน
    ts = [{**dsp_t(k), "row": i, "vno": "", "org": "TOP SR"} for i, k in enumerate((410, 300, 390))]
    vs = [dsp_v("1", 1, [150], vtype=D.SR_TYPE), dsp_v("2", 1, [500]), dsp_v("3", 1, [150], vtype=D.SR_TYPE)]
    assert D.arrange(ts, vs, True)[0] == "2"
    assert D.arrange(ts[:1], vs[:1], True) == {0: "1"} and "ปั๊มศรีราชาไปไกล" in [x[2] for x in D.pair(ts[0], vs[0], True)[1]]


def dsp_v(vno="1", nd=1, last=(), **kw):
    from app import dispatch as D
    return {"vno": vno, "nd": nd, "n1": "ก", "n2": "ข" if nd == 2 else "", "k1": 1, "k2": 2, "slots": 8, "rank": 0, "vtype": "ปั๊ม", "tload": "2026-12-25 01:00",
            "hist": [{"km": k, "band": D.band(k), "d": "2026-12-23", "t": "10:00", "to": "x"} for k in last],
            "pos": {"km": 0, "old": False}, "back": datetime(2026, 12, 24, 20), **kw}


def test_dispatch_single_driver_rest():
    """Got 2026-12-26: ขับ 1 คน ขับ 4 พัก 30 นาที ขับ 4 พัก 30 นาที ขับ 2 พัก 10 ชม. วนไป / 2 คนขับต่อเนื่อง"""
    from app import dispatch as D
    for h, used, total, pos in ((3, 0, 3, 3), (4, 0, 4, 4), (5, 0, 5.5, 5), (8, 0, 8.5, 8), (10, 0, 11, 10), (12, 0, 23, 2), (20, 0, 32, 10),
                                (2, 3, 2.5, 5), (3, 8, 13, 1), (1, 10, 11, 1), (0, 5, 0, 5)):
        assert D.drive(h, used) == (total, pos), (h, used)
    now, x = datetime(2026, 12, 24, 12), {"d": "2026-12-24", "t": "02:00", "km": 200}
    p = {"km": 120, "old": False, "back": datetime(2026, 12, 24, 15), "since": ""}
    assert D.duty(p, x, now)[:2] == (datetime(2026, 12, 24, 15, 30), 10)                     # ไป-กลับ 10 ชม. เหลือ 3 ชม. = ขับมา 7 พักอีก 30 นาที
    assert D.duty(p, {**x, "d": "2026-12-20"}, now)[:2] == (datetime(2026, 12, 24, 15), 3) and D.duty(p, None, now)[1] == 3
    assert D.duty({**p, "km": 0, "back": now, "since": "24/12/2026, 11:00:00"}, x, now) == (now, 10, datetime(2026, 12, 24, 11), 0)
    assert D.duty(None, x, now) == (None, 10, datetime(2026, 12, 24, 13), 0)
    trip = {**x, "to": "x"}
    assert D.outbound({**p, "line": 90}, [{**trip, "t": "09:00"}], now) == datetime(2026, 12, 24, 19)
    assert D.outbound({**p, "line": 90}, [{**trip, "t": "09:00"}], now, True) == datetime(2026, 12, 24, 20)
    # พักไม่พอ: เที่ยวก่อนขับมา 7.5 ชม. ได้พักแค่ 4 ชม. -> ต้องพักอีก 6 ชม. ระหว่างทาง
    t = {**dsp_t(180), "tpump": "2026-12-25 09:00"}
    tag = lambda **k: [q[2] for q in D.pair(t, dsp_v(last=[300], **k), True)[1] if q[2]]  # noqa: E731
    free = lambda h: datetime(2026, 12, 25, 1) - timedelta(hours=h)  # noqa: E731
    assert tag(duty=(7.5, free(4))) == ["พักไม่พอ"] and not tag(duty=(7.5, free(10))) and not tag(duty=(0, free(4))) and not tag(nd=2, duty=(7.5, free(4)))


REST_HEAD = ["เบอร์รถ", "ตอนนี้", "ตั้งแต่", "สถานที่", "ขับในรอบนี้", "ขับต่อเนื่อง", "พักยาวล่าสุด เริ่ม", "พักยาวล่าสุด ถึง", "พักยาวที่", "GPS ล่าสุด", "ข้อมูลระบบ (ห้ามแก้)"]


class RestSheet:
    """แท็บบันทึกจอดรถ + ประวัติการจอด (log)"""
    def __init__(self, *rows, log=None):
        self.rows, self.log, self.asked = [REST_HEAD, *rows], log, []

    def sheet_by_name(self, _name):
        return self.log and {"gridProperties": {"rowCount": len(self.log) + 1}}

    def get(self, tab, rng):
        self.asked.append((tab, rng))
        return self.rows if tab == "บันทึกจอดรถ" else self.log


def test_dispatch_rest_only_what_is_missing(fake):
    """Got 2026-12-28 เลือก "พักแค่ที่ขาด": พักแล้ว 8 ชม. ขยับรถ ไม่ต้องเริ่มพัก 10 ชม. ใหม่ พักอีก 2 ชม. ก็ไปต่อได้"""
    from app import dispatch as D
    assert D.drive_on(5, 12, 8) == (7.5, 5, 0) and D.drive_on(3, 12, 10) == (3, 3, 0)
    # ขับต่อกี่ ชม. พักสะสมลดลงเท่านั้น: ขับ 1 ชม. เหลือ 7 จึงขาดอีก 3
    assert D.drive_on(1, 9, 8) == (1, 10, 7) and D.drive_on(3, 9, 8) == (6, 2, 0) and D.drive_on(8, 2, 6) == (9, 10, 0)
    # สะสมเฉพาะจอดตั้งแต่ 4 ชม. / จอดจนครบที่ขาด / จอดที่ฟลีต
    assert (D.bank(0, 3.9), D.bank(0, 4), D.bank(8, 1), D.bank(8, 2), D.bank(0, 1, True)) == (0, 4, 8, 10, 1)
    now, ms = datetime(2026, 12, 24, 20), lambda h, m=0, d=24: int((datetime(2026, 12, d, h, m) - datetime(1970, 1, 1, 7)).total_seconds() * 1000)
    row = lambda st, since, used, sys="{}": ["901", st, since, "จุดจอด", used, "0:10", "23/12/2026 10:00", "23/12/2026 20:00", "ที่พัก", "24/12/2026 19:58", sys]  # noqa: E731
    log = lambda *x: D.parse_stops([[v, f"{a}", f"{b}", "", loc] for v, a, b, loc in x])  # noqa: E731
    real = lambda r, *x, at=now.replace(hour=16): D.parse_rest([REST_HEAD, r], at, log(*x))["901"]  # noqa: E731
    A = ("901", "24/12/2026 08:00", "24/12/2026 16:00", "ข้างทาง/ ตำบล")
    # จอด 8 ชม. / จอด 2 ชม. ระหว่างทาง และจอดก่อนพักยาว ไม่นับ / จอดโหลดในโรงจ่าย ไม่นับ / รถคันอื่น ไม่นับ
    assert real(row("วิ่ง", "24/12/2026 16:00", "13:30"), A)["bank"] == 8
    assert real(row("วิ่ง", "24/12/2026 16:00", "13:30"), ("901", "23/12/2026 10:00", "23/12/2026 20:00", ""), ("901", "24/12/2026 01:00", "24/12/2026 03:00", ""),
                ("901", "24/12/2026 03:30", "24/12/2026 07:45", "โรงจ่าย ไทยออยล์/ ก"), ("902", "24/12/2026 03:30", "24/12/2026 09:45", ""), A)["bank"] == 8
    # ขับต่ออีก 3 ชม. แล้ว = เหลือให้หัก 5 / พักเมื่อคืนแล้วขับทั้งวัน = ไม่เหลือ ต้องพักเต็ม 10 ชม.
    assert [real(row("วิ่ง", "24/12/2026 16:00", "13:30"), A, at=now.replace(hour=h))["bank"] for h in (19, 20)] == [5, 4]
    assert real(row("วิ่ง", "24/12/2026 16:00", "13:30"), ("901", "23/12/2026 21:00", "24/12/2026 03:00", ""), ("901", "24/12/2026 11:00", "24/12/2026 12:00", ""))["bank"] == 0
    # เพิ่งออกรถ ยังไม่ลงประวัติ: ดูจากช่องข้อมูลระบบ และไม่นับซ้ำเมื่อลงประวัติแล้ว / ข้อมูลระบบเสีย = ไม่พัง
    sys = json.dumps({"p": {"s": ms(8), "e": ms(16), "loc": "ข้างทาง/ ตำบล"}})
    assert real(row("วิ่ง", "24/12/2026 16:00", "13:30", sys))["bank"] == real(row("วิ่ง", "24/12/2026 16:00", "13:30", sys), A)["bank"] == 8
    assert {real(row("วิ่ง", "24/12/2026 16:00", "13:30", s))["bank"] for s in ("", "x", "[]", '{"p":null}', '{"p":{"s":1}}', '{"p":{"s":"a","e":2}}')} == {0}
    # พัก 8 + 2 ชม. = ครบ เริ่มรอบใหม่: ขับในรอบ = หลังพักครบเท่านั้น / จอดอยู่ตอนนี้ไม่นับซ้ำ
    x = real(row("วิ่ง", "24/12/2026 19:00", "14:30"), A, ("901", "24/12/2026 16:30", "24/12/2026 19:00", ""), at=now)
    assert (x["bank"], x["used"], x["split"]) == (0, 1, True)
    x = real(row("จอด", "24/12/2026 17:00", "14:30"), A, at=now)
    assert (x["bank"], x["used"]) == (7, 14.5) and "split" not in x
    # ถึงฟลีต: 200 กม. = ขับ 5 ชม. + พักย่อย 30 นาที + พักที่ขาด 2 ชม. (เดิม 10 ชม.)
    back = datetime(2026, 12, 25, 1)
    p = lambda km=200, **r: {"km": km, "old": False, "back": back if km else now, "since": "", "real": {"stop": False, "since": "2026-12-24 16:00", "used": 13.5, "cont": 0, "bank": 8, "long": {"from": "x"}, **r}}  # noqa: E731
    assert D.duty(p(), None, now) == (back + timedelta(hours=2.5), 5, back + timedelta(hours=2.5), 0)
    assert D.duty(p(stop=True, since="2026-12-24 19:00"), None, now)[0] == back + timedelta(hours=1.5)      # กำลังจอดพักส่วนที่ขาดมา 1 ชม.
    assert D.duty(p(used=2), None, now) == (back + timedelta(hours=.5), 7, back + timedelta(hours=.5), 3)      # ขับกลับอีก 5 ชม. เหลือให้หัก 3
    assert D.duty(p(0), None, now) == (now, 13.5, now, 8)
    assert "พักสะสม 8:00 ชม. ยังขาดอีก 2:00 ชม." in D.over({"nd": 1, "pos": p()})[0][1]
    # ก่อนโหลด: จอดที่ฟลีต 8 ชม. แล้วโหลด = พักเพิ่ม 2 ชม. ระหว่างทาง / แวะฟลีตแล้วไปโหลดต่อ 1 ชม. = ไม่ใช่การพัก
    t = {**dsp_t(80), "tpump": "2026-12-25 07:30", "org": "TOP SR"}
    r = lambda free, had=0: D.reach(t, dsp_v(duty=(12, free, had)))  # noqa: E731
    at = datetime(2026, 12, 25, 1)
    assert (r(at - timedelta(hours=8))["need"], r(at - timedelta(hours=1))["need"], r(at - timedelta(hours=2), 8)["need"], r(at - timedelta(hours=1.6), 8)["need"]) == (4, 12, 2, pytest.approx(2.4))
    w = D.pair(t, dsp_v(duty=(12, at - timedelta(hours=8))), True)[1]
    assert not [x for x in w if x[2] == "พักไม่พอ"] and any("พักสะสม 8:00 ชม. จึงพักเพิ่มแค่ที่ขาด 2:00 ชม." in x[1] for x in w)
    # ทั้งหน้า: อ่านท้ายแท็บประวัติ / อ่านประวัติไม่ได้ = นับใหม่เต็มและบอก
    dsp_setup()
    go = lambda s: D.build("Got", sh=DspSheet(), now=now, road=lambda q: [None] * len(q), rest=s)  # noqa: E731
    s = RestSheet(row("วิ่ง", "24/12/2026 16:00", "13:30"), log=[["901", *A[1:3], "8:00", A[3]]])
    R = go(s)
    assert ("ประวัติการจอด", "A2:E2") in s.asked and next(v for v in R["vehicles"] if v["vno"] == "901")["pos"]["real"]["bank"] == 4      # ขับต่อมา 4 ชม. (16:00-20:00)

    class Bad(RestSheet):
        def sheet_by_name(self, _name):
            raise D.SheetsError("x")
    R = go(Bad(row("วิ่ง", "24/12/2026 16:00", "13:30")))
    assert any("อ่านแท็บประวัติการจอดไม่ได้" in n for n in R["notes"]) and next(v for v in R["vehicles"] if v["vno"] == "901")["pos"]["real"]["bank"] == 0


def test_dispatch_rest_anywhere_from_gps(fake):
    """พัก 10 ชม. จอดที่ไหนก็นับ (Got 2026-12-26) จากแท็บบันทึกจอดรถ / ยังไม่เคยเห็นพักยาว = ใช้แบบประมาณ"""
    from app import dispatch as D
    now = datetime(2026, 12, 24, 20)
    row = lambda v, st, since, used, cont, a="", b="", at="24/12/2026 19:58": [v, st, since, "จุดจอด", used, cont, a, b, "ที่พัก" if a else "", at, "{}"]  # noqa: E731
    real = D.parse_rest([REST_HEAD, row("0901", "จอด", "24/12/2026 09:00", "0:00", "0:00", "24/12/2026 09:00", "ยังจอดอยู่"), row("902", "วิ่ง", "24/12/2026 15:00", "4:40", "4:40"),
                         row("903", "วิ่ง", "24/12/2026 15:00", "x", "0:00"), row("904", "วิ่ง", "24/12/2026 15:00", "1:00", "1:00", at="24/12/2026 18:00"), row("", "", "", "", ""), []], now)
    assert set(real) == {"901", "902"} and real["901"]["long"] == {"from": "2026-12-24 09:00", "to": "", "loc": "ที่พัก"} and real["902"]["long"] is None
    assert D.parse_rest([], now) == {} and D.parse_rest([["เบอร์รถ"], ["1"]], now) == {}

    back, x = datetime(2026, 12, 25, 1), {"d": "2026-12-24", "t": "02:00", "km": 300}
    p = lambda km=200, **r: {"km": km, "old": False, "back": back if km else now, "since": "", "real": {"stop": False, "since": "2026-12-24 15:00", "used": 0, "cont": 0, "long": {"from": "2026-12-24 04:00"}, **r}}  # noqa: E731
    h = lambda n: back + timedelta(hours=n)  # noqa: E731
    assert D.duty(p(), x, now)[:2] == (h(.5), 5)                                   # เพิ่งพักครบมา ขับกลับ 5 ชม. พักย่อย 1 ครั้ง
    assert D.duty(p(used=7), x, now)[:2] == (h(10.5), 2)                           # ขับมา 7 เหลือ 5: พัก 30 นาที + 10 ชม.
    assert D.duty(p(used=10, stop=True, since="2026-12-24 14:00"), x, now)[:2] == (h(4.5), 5)     # ครบรอบ จอดข้างทางมา 6 ชม. เหลือพัก 4 ชม. + พักย่อย
    assert D.duty(p(0, used=6, stop=True, since="2026-12-24 12:00"), x, now) == (now, 6, datetime(2026, 12, 24, 12), 0)
    assert D.duty(p(0, used=6), x, now) == (now, 6, now, 0)
    est = {**p(), "real": None}
    assert D.duty(p(long=None), x, now) == D.duty(est, x, now)                       # เพิ่งเริ่มจด = ประมาณเหมือนเดิม

    tags = lambda nd=1, **r: [w[2] for w in D.over({"nd": nd, "pos": p(**r)})]  # noqa: E731
    assert tags(cont=4.5) == tags(used=10.5) == ["พักไม่พอ (GPS)"] and not tags(cont=4.2, used=10.2) and not tags(2, cont=9, used=20) and not tags(stop=True, used=11)
    assert D.over({"nd": 1, "pos": None}) == []

    # ทั้งหน้า: รถที่ฟลีตใช้เวลาจอดจริง / ไม่มีแท็บ = ไม่พัง
    dsp_setup()
    go = lambda rest=None: {v["vno"]: v["pos"] for v in D.build("Got", sh=DspSheet(), now=now, road=lambda q: [None] * len(q), rest=rest)["vehicles"]}  # noqa: E731
    pos = go(RestSheet(row("901", "จอด", "24/12/2026 09:00", "0:00", "0:00", "24/12/2026 09:00", "ยังจอดอยู่")))
    assert pos["901"]["since"] == "24/12/2026, 09:00" and pos["901"]["real"]["stop"] and "real" not in pos["902"]
    # จอดอยู่ก่อนเริ่มจด / เพิ่งเริ่มจด = ไม่รู้ว่าจอดตั้งแต่เมื่อไร ไม่ทับเวลาในชีตพิกัด
    for st in ("จอด", "เพิ่งเริ่มจด"):
        q = go(RestSheet(row("901", st, "24/12/2026 19:00", "0:00", "0:00")))["901"]
        assert q["since"] != "24/12/2026, 19:00" and not q["real"]["seen"]
    assert go(RestSheet(row("901", "จอด", "24/12/2026 19:00", "2:00", "0:00")))["901"]["since"] == "24/12/2026, 19:00"

    class NoTab:
        def get(self, *_a):
            raise D.SheetsError("ไม่มีแท็บ")
    assert "real" not in go(NoTab())["901"]


def test_dispatch_fleet_parking_not_restarted(fake):
    """ชีตพิกัดนับเวลาจอดต่อจากก่อนออกเที่ยวล่าสุด -> เริ่มจอดจริงไม่ก่อนเวลาที่วิ่งเที่ยวนั้นจบ"""
    D = dsp_setup()

    class Sh(DspSheet):
        rows = [[*DspSheet.rows[0], "เวลาจอดเริ่มต้น"], *([*r, "20/12/2026, 08:00:00"] for r in DspSheet.rows[1:])]
    now = datetime(2026, 12, 24, 20)
    pos = {v["vno"]: v for v in D.build("Got", sh=Sh(), now=now, road=lambda q: [None] * len(q))["vehicles"]}
    v = pos["901"]
    last = [h for h in v["hist"] if h["t"] and h["t"] != "00:00"][-1]
    t = datetime.strptime(f"{last['d']} {last['t']}", "%Y-%m-%d %H:%M")
    s = D._dmy(v["pos"]["since"])
    assert t < s <= now and s >= t + timedelta(hours=2 * last["km"] / D.SPEED) or s == now


def test_dispatch_person_history_parked_and_early(fake):
    """กม. นับตามคน / จอดนาน = จัดตามปกติ / ซ้ำสายจำเป็น: ถึงเร็วได้โหลดเร็ว (Got 2026-12-26)"""
    from app import dispatch as D
    assert D.crew_names("นายก หนึ่ง/นางสาว ข  สอง") == ["ก หนึ่ง", "ข สอง"] and D.pkey("นาย ก หนึ่ง") == D.pkey("ก  หนึ่ง") == "กหนึ่ง" and D.crew_names("") == []
    dsp_setup()
    # 901 เพิ่งไปใกล้ แต่ ก หนึ่ง ไปขับ 950 สายกลางมาหลังจากนั้น = เที่ยวล่าสุดของเขาคือกลาง
    rows = [[*r, i] for i, r in enumerate(DSP_KM)] + [["R9", "950", "2026-12-23", "10:00", "300", "", "PTC-STA-กลางหนึ่ง3", "1219", 8]]
    st = D.upload_km("Got", "KM.xlsx", rows, ["", "", "", "", "", "", "", "", "นายก หนึ่ง/นายอื่น คน"])
    assert st["km"]["trips"] == 6
    R = D.build("Got", assign={"6": "901"}, sh=DspSheet(), now=datetime(2026, 12, 24, 19), road=lambda p: [None] * len(p))
    v = {x["vno"]: x for x in R["vehicles"]}
    assert v["901"]["hist"][-1]["v"] == "950" and v["901"]["hist"][-1]["band"] == "mid" and "v" not in v["901"]["hist"][0]
    assert v["901"]["crew"] == [{"n": "ก หนึ่ง", "km": 600, "trips": 1, "v": ["950"]}]
    assert not any("ใกล้ซ้ำ" in x[2] for x in R["rows"][0]["w"])
    d = "2026-12-25"
    assert D.parked(["2026-12-24", "2026-12-20", "2026-12-17", "2026-12-12"], d, "2026-12-01") == 4 and D.parked(["2026-12-24"], d, "2026-12-01") == 13
    assert D.parked(["2026-12-24"], d, "2026-12-22") == 2 and D.parked(["2026-12-10"], d, "2026-12-01") == 14
    # ใกล้ซ้ำทั้งคู่: คันที่ถึง 15:00 ได้โหลด 23:00 / คันที่ถึง 22:00 ได้โหลด 06:00 แม้ตั้งเวลาไว้สลับกัน
    t = [dsp_t(150, "2026-12-24 23:00"), dsp_t(150, "2026-12-25 06:00")]
    a = dsp_v("1", 2, [150], tload="2026-12-25 06:00", back=datetime(2026, 12, 24, 13), pos={"km": 5, "old": False})
    b = dsp_v("2", 2, [150], tload="2026-12-24 23:00", back=datetime(2026, 12, 24, 20), pos={"km": 5, "old": False})
    assert D.assign_min([[D.pair(x, y, True)[0] for y in (a, b)] for x in t]) == [0, 1]


def test_dispatch_checks_warn_only(fake):
    """รถไม่พร้อม บัตร TOP ทำงานติดกัน = เตือนอย่างเดียว / พขร. ลาและไม่มีรถอื่นให้เลือก = ยังใส่รถให้ แล้วเตือนแดง"""
    from app import dispatch as D
    dsp_setup()
    now = datetime(2026, 12, 24, 19)
    R0 = D.build("Got", sh=DspSheet(), now=now, road=lambda p: [None] * len(p))
    cfg = service.master_cfg("people")[0]
    for i, (n, top) in enumerate((("นายก หนึ่ง", "24/12/2026"), ("ข หนึ่ง", "10/01/2570"), ("ข สอง", ""), ("ค หนึ่ง", "31/12/2027"), ("ค สอง", "มี"))):
        c = [""] * cfg["LAST_COL"]
        c[cfg["COL"]["NAME"] - 1], c[cfg["COL"]["CODE"] - 1], c[cfg["CARD_FROM"] - 1] = n, f"P{i}", top
        db.execute("insert into master_rows (kind, row_no, key, cells) values ('people', %s, %s, %s)", (900 + i, f"P{i}", json.dumps(c)))
    c = [""] * service.master_cfg("vehicles")[0]["LAST_COL"]
    c[service.master_cfg("vehicles")[0]["COL"]["VNO"] - 1], c[service.master_cfg("vehicles")[0]["CARD_FROM"] - 1] = "0902", "01/01/2026"
    db.execute("insert into master_rows (kind, row_no, key, cells) values ('vehicles', 900, '0902', %s)", (json.dumps(c),))
    db.execute("insert into attendance (date, key, status) values ('2026-12-25', 'P0', 'SL')")
    for i in range(1, 31):
        db.execute("insert into attendance (date, key, status) values (%s, 'P3', %s)", ((datetime(2026, 12, 25) - timedelta(days=i)).strftime("%Y-%m-%d"), "WH" if i == 5 else "W"))
    db.execute("insert into vehicle_log (date, key, status, tstatus) values ('2026-12-24', '903', 'ปฏิบัติงาน', 'ซ่อม'), ('2026-12-10', '901', 'CM', '')")
    R = D.build("Got", sh=DspSheet(), now=now, road=lambda p: [None] * len(p))
    assert [r["vno"] for r in R["rows"]] == [r["vno"] for r in R0["rows"]] == ["902", "903", "901"]
    g = {r["vno"]: [(x[0], x[2]) for x in r["w"] if x[0] != "info"] for r in R["rows"]}
    assert ("warn", "พักไม่พอ") in g["901"]                        # 300 กม. = โหลด 2:12 + ขับ 7:30 + พัก 0:30 แต่ไฟล์ให้ 9:45 ชม.
    assert ("bad", "พขร. SL") in g["901"] and ("bad", "บัตร TOP หมด") in g["901"] and not any("รถไม่พร้อม" in x[1] for x in g["901"])       # บันทึกเก่าเกิน 3 วัน
    assert ("warn", "บัตร TOP เหลือ 16 วัน") in g["902"] and ("bad", "บัตร TOP หมด") in g["902"]
    assert ("warn", "ทำงาน 30 วันติด") in g["903"] and ("warn", "รถไม่พร้อม (CM)") in g["903"]
    assert R["sum"]["chk"] == {"solo": 0, "leave": 1, "car": 1, "top": 2, "soon": 1, "run": 1, "new": 0, "rest": 1, "order": 0, "tp": 0, "pump": 0, "tight": 0, "wait": 0, "gps": 0}


def test_dispatch_new_driver_under_four_months(fake):
    """Got 2026-12-28 "ถ้าคนเข้างาน ยังไม่ถึง 4 เดือน ให้แจ้งเตือนด้วย" = เตือนอย่างเดียว นับถึงวันโหลด"""
    from app import dispatch as D
    t = lambda a, b: D.tenure(datetime(*a), datetime(*b))  # noqa: E731
    assert t((2026, 9, 1), (2026, 12, 29)) == (3, 28, datetime(2027, 1, 1)) and t((2026, 8, 29), (2026, 12, 29))[:2] == (4, 0) and t((2026, 8, 30), (2026, 12, 29))[:2] == (3, 29)
    assert t((2026, 10, 31), (2027, 2, 28)) == (4, 0, datetime(2027, 2, 28)) and t((2027, 1, 5), (2026, 12, 29))[:2] == (0, 0) and t((2026, 12, 29), (2026, 12, 29))[:2] == (0, 0)
    dsp_setup()
    now, run = datetime(2026, 12, 24, 19), lambda: D.build("Got", sh=DspSheet(), now=datetime(2026, 12, 24, 19), road=lambda p: [None] * len(p))  # noqa: E731
    R0 = run()
    cfg = service.master_cfg("people")[0]
    # โหลด 25/12: ก หนึ่ง ครบพอดีวันนั้น / ข หนึ่ง ขาด 1 วัน (พ.ศ.) / ข สอง ว่าง + พนักงานใหม่ / ค หนึ่ง ว่าง / ค สอง อ่านวันที่ไม่ได้
    for i, (n, at, st) in enumerate((("นายก หนึ่ง", "25/08/2026", "ปฎิบัตงาน"), ("ข หนึ่ง", "26/08/2569", "ปฎิบัตงาน"), ("ข สอง", "", "พนักงานใหม่"), ("ค หนึ่ง", "", "ปฎิบัตงาน"), ("ค สอง", "31/02/2026", ""))):
        c = [""] * cfg["LAST_COL"]
        for k, x in (("NAME", n), ("CODE", f"P{i}"), ("START", at), ("ESTATUS", st)):
            c[cfg["COL"][k] - 1] = x
        db.execute("insert into master_rows (kind, row_no, key, cells) values ('people', %s, %s, %s)", (900 + i, f"P{i}", json.dumps(c)))
    R = run()
    assert [r["vno"] for r in R["rows"]] == [r["vno"] for r in R0["rows"]] and now                        # ไม่มีผลกับการเลือกรถ
    g = {r["vno"]: [x for x in r["w"] if "เข้างาน" in x[1]] for r in R["rows"]}
    assert g["901"] == []
    assert [x[0] for x in g["902"]] == ["warn", "warn"] and [x[2] for x in g["902"]] == ["เข้างานไม่ถึง 4 เดือน", ""]          # 2 คน = ป้ายเดียว ข้อความครบ
    assert "เข้างานวันที่ 26/8/2026 นับถึงวันโหลดได้ 3 เดือน 29 วัน ยังไม่ถึง 4 เดือน (ครบวันที่ 26/12/2026)" in g["902"][0][1] and "พนักงานใหม่ แต่ยังไม่ได้ลงวันเข้างาน" in g["902"][1][1]
    assert [(x[0], x[2]) for x in g["903"]] == [("info", "")] * 2 and "ค หนึ่ง ไม่มีวันเข้างาน" in g["903"][0][1]
    a = next(a for a in R["audit"] if a["t"] == "พขร. เข้างานครบ 4 เดือน")
    assert (a["n"], a["of"], a["hit"]) == (2, 5, [r["row"] for r in R["rows"] if r["vno"] == "902"]) and all(n in a["miss"] for n in ("ข สอง", "ค หนึ่ง", "ค สอง")) and R["sum"]["chk"]["new"] == 1


def test_dispatch_rested_driver_loads_first():
    """ขับ 1 คน: คนที่พักครบ 10 ชม. ได้งานโหลดเร็ว คนที่เพิ่งกลับมาได้งานโหลดสาย แม้ต้องไปสายกลางซ้ำ / คันที่ถึงเฉียดเวลา ให้คันที่จอดพร้อมไปก่อน"""
    from app import dispatch as D
    t = lambda row, km, load, tp: {**dsp_t(km, f"2026-12-{load}"), "row": row, "vno": "", "org": "TOP SR", "tpump": f"2026-12-{tp}", "open": "2026-12-29 01:00"}  # noqa: E731
    v = lambda n, last, rest, **kw: dsp_v(n, 1, last, tload="", back=datetime(2026, 12, 28, 21), duty=(9.8, rest), **kw)  # noqa: E731
    early, late = t(1, 95, "29 01:00", "29 07:00"), t(2, 207, "29 09:00", "29 17:00")
    tired, fresh = v("A", [199], datetime(2026, 12, 28, 22), vtype=D.SR_TYPE), v("B", [381], datetime(2026, 12, 28, 14))
    near2 = t(3, 47, "29 09:00", "29 13:00")
    assert D.arrange([early, near2], [tired, fresh], True) == {1: "B", 3: "A"}
    assert any(w[2] == "พักไม่พอ" for w in D.pair(early, tired, True)[1]) and not any(w[2] == "พักไม่พอ" for w in D.pair(near2, tired, True)[1] + D.pair(early, fresh, True)[1])
    # B ไปกลางซ้ำ (381 → 207) ดีกว่าให้คนที่พักไม่ครบออกเที่ยวแรก
    c = v("C", [321], datetime(2026, 12, 28, 14))
    assert D.arrange([early, late, near2], [tired, fresh, c], True)[3] == "A"
    # ขับ 2 คน: A กลับถึงหลังเวลาโหลด 11 นาที, B จอดพร้อมอยู่ = B ไปก่อน แม้ B เพิ่งไปกลางมา
    a = dsp_v("A", 2, [230, 548], tload="", back=datetime(2026, 12, 29, 0, 11), pos={"km": 82, "old": False})
    b = dsp_v("B", 2, [381, 278], tload="", back=datetime(2026, 12, 28, 21))
    assert D.arrange([t(1, 276, "29 01:00", "29 12:00"), t(2, 602, "29 09:00", "30 08:00")], [a, b], True) == {1: "B", 2: "A"}


def dsp_t(km, at="2026-12-25 01:00"):
    from app import dispatch as D
    return {"km": km, "band": D.band(km), "slots": 0, "tload": at}


def test_dispatch_pair_costs():
    """คำตอบของ Got 2026-12-24 22:11"""
    from app.dispatch import SR_TYPE, pair
    c = lambda t, v: pair(t, v, True)[0]  # noqa: E731
    msg = lambda t, v: " ".join(x[1] for x in pair(t, v, True)[1] if x[0] != "info")  # noqa: E731
    sr = lambda *last: dsp_v(last=last, vtype=SR_TYPE)  # noqa: E731
    # ปั๊มศรีราชาไปใกล้ต่อได้ ไม่เตือน แต่ชอบสลับระยะ (30 -> 180 ดีกว่า 170 -> 180)
    assert not msg(dsp_t(180), sr(30)) and "ซ้ำ" in msg(dsp_t(180), dsp_v(last=[30]))
    assert c(dsp_t(180), sr(30)) < c(dsp_t(180), sr(170)) < c(dsp_t(180), dsp_v(last=[30]))
    # ขับ 1 ที่เพิ่งไปใกล้: กลางที่กม. น้อย ดีกว่าใกล้ซ้ำ / กม. มากแพ้ / ปั๊มศรีราชาไปกลางเป็นคันสุดท้าย
    v = dsp_v(last=[100])
    assert c(dsp_t(210), v) < c(dsp_t(150), v) < c(dsp_t(390), v) and c(dsp_t(210), v) < c(dsp_t(210), sr(100))
    # ขับ 1 สลับ ใกล้ - กลาง: เพิ่งไปกลางมา = ใกล้ดีกว่า / ปั๊มศรีราชาที่กม. น้อยไป = ไปกลางเหมือนคันอื่น
    assert c(dsp_t(150), dsp_v(last=[300])) < c(dsp_t(210), dsp_v(last=[300]))
    lo = dsp_v(last=[100], vtype=SR_TYPE, low="กม. น้อย")
    assert c(dsp_t(210), lo) < c(dsp_t(150), lo) and any("ขยับไปสายกลาง" in x[1] for x in pair(dsp_t(210), lo, True)[1])
    # เวลาตั้งใกล้เคียงกว่า / อยู่ใกล้ฟลีตกว่า มาก่อน
    at = lambda h, km=0: dsp_v(nd=2, tload=f"2026-12-25 {h}:00", pos={"km": km, "old": False})  # noqa: E731
    assert c(dsp_t(300), at("01")) < c(dsp_t(300), at("09")) < c(dsp_t(300), at("09", 200)) < c(dsp_t(300), at("17"))
    # คนโหลด + เวลา
    assert "คนโหลดว่าง" in msg(dsp_t(100), dsp_v(n1="", n2="ข")) and "เหมือนกัน" in msg(dsp_t(100), dsp_v(k1=2))
    late = dsp_v(back=datetime(2026, 12, 25, 2, 30), pos={"km": 180, "old": False})
    assert "ไม่ทันเวลาโหลด" in msg(dsp_t(100), late) and "ช้าไป 2:30" in msg(dsp_t(100), late)              # กลับ 2:30 + 1 ชม. (Got 2026-12-26 ลดจาก 2)
    assert "เฉียดเวลา" in msg(dsp_t(100), {**late, "back": datetime(2026, 12, 24, 23, 45)}) and not msg(dsp_t(100), {**late, "back": datetime(2026, 12, 24, 23)})
    assert "ช้ากว่าเวลาโหลด 0:15" in msg(dsp_t(100), {**late, "back": datetime(2026, 12, 25, 0, 15)}) and "ไม่ทัน" in msg(dsp_t(100), {**late, "back": datetime(2026, 12, 25, 0, 16)})


def test_dispatch_archive(fake, monkeypatch):
    """Got 2026-12-24: ตารางปั๊ม + KM ฝากไว้ในชีต TMS อัพใหม่ = ลบของเก่า / แท็บของ TMS ไม่ถูกแตะ"""
    import base64
    from app import dispatch as D
    from app import tms
    from tests import tms_fixture as F
    old = [["เก่า"] * 12 for _ in range(60)]
    store = FakeSheets([FakeSheet(1, "ตารางปั๊ม", [["ของ TMS"]]), FakeSheet(2, D.TAB_KM, old)])
    st = D.upload_km("Got", "KM.xlsx", DSP_KM, sh=store)
    t = store.get(D.TAB_KM, "A1:Z")
    assert st["archive"]["ok"] and t[0] == D.KM_HEAD and len(t) == 1 + len(DSP_KM) and not any("เก่า" in r for r in t)
    assert t[4][:5] == ["R3", "902", "22/12/2026", "01:00", "500"] and t[8][2] == "ไม่มีวันที่"
    b = base64.b64encode(dsp_pump_xlsx()).decode()
    for n in ("ปั๊ม 25.12.2026 รอบ1.xlsx", "ปั๊ม 26.12.2026 รอบ2.xlsx"):
        st = D.upload_pump("Got", n, b, sh=store)
    p = store.get(D.TAB_PUMP, "A1:Z")
    assert st["archive"]["tabs"] == [D.TAB_PUMP] and p[0] == ["ตารางจัดส่ง งานปั๊ม"] and len(p) == 13
    assert p[5][5] == "ใกล้หนึ่ง+ใกล้สอง2 ด่วน" and p[9][7:9] == ["901", "ก หนึ่ง"]
    assert store.get("ตารางปั๊ม", "A1:Z") == [["ของ TMS"]]
    log = store.get(tms.ARCHIVE_LOG, "A1:H")
    assert [r[2] for r in log[1:]] == ["ไฟล์ KM (จัดรถ)", "ตารางปั๊ม (จัดรถ)", "ตารางปั๊ม (จัดรถ)"] and log[3][5:] == ["2026-12-26", "2", D.TAB_PUMP]
    tms_patch(monkeypatch, F.plan_book())                       # เขียนชีตไม่ได้ = ยังใช้จัดรถได้ แค่เตือน
    st = D.upload_km("Got", "KM.xlsx", DSP_KM)
    assert st["km"]["trips"] == 5 and not st["archive"]["ok"] and "Editor" in st["archive"]["msg"]


def test_dispatch_low_sr_only_if_running():
    """ปั๊มศรีราชา กม. น้อยเพราะจอดหายไปนาน ไม่นับว่าน้อย"""
    from app import dispatch as D
    run = [f"2026-12-{i:02d}" for i in range(10, 25)]
    assert D.continuous(run, "2026-12-25") and not D.continuous(run[-5:], "2026-12-25")
    assert not D.continuous(run[:3] + run[8:], "2026-12-25") and not D.continuous([], "2026-12-25")
    h = lambda days, km: [{"d": x, "km": km} for x in days]  # noqa: E731
    hist = {"1": h(run, 100), "2": h(run, 110), "3": h(run, 60), "4": h(run[-4:], 50), "5": h(run, 105), "6": h(run, 10)}
    low = D.low_sr(hist, {**dict.fromkeys("12345", D.SR_TYPE), "6": "ปั๊ม"}, "2026-12-25")
    assert list(low) == ["3"] and "1,800" in low["3"]


def test_dispatch_move_reasons(fake):
    D = dsp_setup()
    R = D.build("Got", assign={"6": "904", "7": "902", "8": "903"}, sh=DspSheet(), now=datetime(2026, 12, 24, 19))
    m = {x["vno"]: x for x in R["moves"]}
    assert set(m) == {"902", "903"} and (m["903"]["from"][-5:], m["903"]["to"][-5:], m["903"]["early"]) == ("17:00", "01:00", True)
    assert "งาน 17:00 ให้คันที่เหมาะกว่าไปแล้ว" in m["903"]["why"] and "ทันโหลด" in m["903"]["why"]
    assert "01:00 ตั้งรถไว้ 3 คัน แต่มีงาน 2 เที่ยว" in m["902"]["why"] and not m["902"]["early"]
    w = {r["row"]: r["w"] for r in R["rows"]}
    assert any(x[0] == "warn" and "รถตั้งไว้ 17:00 มารับงานโหลด 01:00 เพราะ" in x[1] for x in w[8]) and all("รถตั้งไว้" not in x[1] for x in w[6])

    class Gone:                                                 # เปลี่ยนรถเอง = ใช้พิกัดชุดเดิม ไม่อ่านชีตซ้ำ
        def get(self, *_a):
            raise AssertionError("อ่านชีตซ้ำ")
    D._now_real, D._now = D._now, lambda: datetime.strptime(D.now_()[:16], "%Y-%m-%d %H:%M")
    try:
        R2 = D.build("Got", assign={"6": "904", "7": "902", "8": "903"}, sh=Gone())
    finally:
        D._now = D._now_real
    assert [v["pos"] for v in R2["vehicles"]] == [v["pos"] for v in R["vehicles"]]


def test_dispatch_truck_road(monkeypatch):
    """ระยะถนนสายหลักแบบรถบรรทุก: ใกล้ = ตารางครั้งเดียว / ไกล = ทีละเส้นทาง / บริการล่ม = OSRM"""
    from app import dispatch as D
    monkeypatch.setattr(D, "_road", {})
    urls = []

    def get(u, down=False):
        urls.append(u)
        if "osrm" in u:
            return {"distances": [[500000], [0]]}
        if down:
            raise OSError("429")
        return {"sources_to_targets": [[{"distance": 88.5}]]} if "sources_to_targets" in u else {"trip": {"summary": {"length": 742.3}}}
    pts = [(18.29384, 99.4148), (13.70493, 100.82304), (18.29391, 99.41481)]
    assert D.road_km(pts, get, wait=0) == [742.3, 88.5, 742.3] and len(urls) == 2 and "low_class_penalty" in urls[0]
    assert D.road_km(pts, get, wait=0)[0] == 742.3 and len(urls) == 2                     # จำไว้แล้ว
    monkeypatch.setattr(D, "_road", {})
    assert D.road_km(pts[:1], lambda u: get(u, True), wait=0) == [500.0] and not D._road


def test_dispatch_road_and_outbound():
    from app import dispatch as D
    now = datetime(2026, 12, 24, 22, 0)
    pos = D.parse_positions([["เบอร์รถ", "Latitude", "Longitude", "KMจากปัจจุบันถึงฟลีต", "เวลาเดินทางถึงฟลีต", "GPSDateTime"],
                             ["001", "14.0", "101.0", "100", "02:30", "24/12/2026, 21:50:00"], ["2", "13.1", "101.0", "1", "00:01", "24/12/2026, 21:50:00"],
                             ["3", "15.0", "101.0", "200", "05:00", "24/12/2026, 21:50:00"]], now)
    notes, asked = [], []
    D.add_road(pos, ["1", "2", "3", "9"], now, notes, road=lambda p: asked.append(p) or [140, None])
    assert asked == [[(14.0, 101.0), (15.0, 101.0)]] and "ระยะตรง" in notes[0]          # อยู่ฟลีตแล้วไม่ถามแผนที่
    assert (pos["1"]["km"], pos["1"]["back"]) == (140, datetime(2026, 12, 25, 1, 30))     # 140 กม. ÷ 40 = 3:30
    assert pos["2"]["km"] == 1 and pos["3"]["km"] == 260
    trip = {"d": "2026-12-24", "t": "18:00", "km": 400, "to": "x"}
    assert D.outbound(pos["1"], [trip], now) == datetime(2026, 12, 25, 14, 0)             # ออก 18:00 ไป 400 กม. = ยังไปไม่ถึง
    assert D.outbound(pos["1"], [{**trip, "t": "06:00"}], now) is None and D.outbound(pos["2"], [trip], now) is None
    assert D.outbound(pos["1"], [{**trip, "t": "00:00"}], now) is None and D.outbound(pos["1"], [], now) is None


DSP_POS_HEAD = ["GPSDateTime", "LocalLocation", "เบอร์รถ", "KMจากปัจจุบันถึงฟลีต", "เวลาเดินทางถึงฟลีต", "Latitude", "Longitude", "ถึงจุดรับน้ำมัน", "เวลาเข้าโรงจ่าย", "เข้าโรงจ่ายแล้ว"]


def test_dispatch_arrive_at_load_point():
    """Got 2026-12-26: ช่อง "รถถึงจุดโหลดจริง" หลังเวลาถึงจุดโหลด"""
    from app import dispatch as D
    now, g = datetime(2026, 12, 25, 3, 0), "25/12/2026, 02:50:00"
    top, fleet, far = ("13.110", "100.913"), ("13.117", "101.015"), ("14.0", "101.0")
    pos = D.parse_positions([DSP_POS_HEAD,
                             [g, "ลานจอด ไทยออยล์/ ทุ่งสุขลา", "1", "11", "00:20", *top, "25/12/2026, 01:40", "", "คลังไทยออยล์/ x"],
                             [g, "ฟลีต", "2", "0", "00:00", *fleet, "", "", ""],
                             [g, "ทางหลวง", "3", "100", "02:30", *far, "", "", ""],
                             ["24/12/2026, 10:00:00", "ทางหลวง", "4", "100", "02:30", *far, "", "", ""],
                             [g, "ทางหลวง", "5", "100", "02:30", *far, "24/12/2026, 23:00", "24/12/2026, 23:30", "คลังไทยออยล์"],
                             [g, "ทางหลวง", "6", "100", "02:30", *far, "24/12/2026, 23:00", "24/12/2026, 23:30", "คลังน้ำมันหนองแค"],
                             [g, "ฟลีต", "7", "0", "00:00", *fleet, "24/12/2026, 23:00", "ไม่ใช่เวลา", ""]], now)
    asked = []
    D.add_road(pos, list(pos), now, [], road=lambda p: [120] * len(p))
    D.add_load(pos, [*pos, "9"], ["TOP SR"], now, road=lambda p, o: asked.append((o, len(p))) or [20, 0, *[140] * (len(p) - 2)])
    assert asked == [("TOP SR", 6)] and pos["1"]["here"] == ["TOP SR"] and pos["2"]["leg"] == {"TOP SR": 30}
    old = datetime(2026, 12, 20)

    def a(v, at="2026-12-25 01:00", trip=1, live=True, since=old, stop="", **kw):
        x = D.arrive({"row": 1, "tload": at, "org": "TOP SR"}, {"trip": trip, "pos": {**pos[v], "since": stop, **kw} if v in pos else None}, now, live, since)
        return x["s"], x["t"][-5:], x["d"], x["lv"]
    assert a("1") == ("at", "01:40", 40, "bad") and a("1", "2026-12-25 09:00") == ("at", "01:40", -440, "ok")
    assert a("1", trip=None, since=now) == ("at", "", None, "ok")                            # รถที่เพิ่งจัดให้: เวลาเข้าคลังเป็นของเที่ยวก่อน
    assert a("1", "2026-12-25 17:00") == ("at", "", None, "ok")                              # เข้าก่อนเวลาโหลดเกิน 10 ชม. = เที่ยวก่อน
    assert a("5") == ("at", "23:00", -120, "ok") and a("5", live=False)[0] == "at"
    assert a("6")[0] == "none" and a("6", "2026-12-25 09:00")[0] == "go"                      # เข้าคลังอื่น ไม่นับ
    assert a("7", "2026-12-25 09:00") == ("home", "03:30", -330, "ok")                       # แวะลานจอดแล้วกลับมาก่อนเวลาโหลด
    assert a("2", "2026-12-25 09:00") == ("home", "03:30", -330, "ok") and a("2", "2026-12-25 03:40") == ("home", "03:30", -10, "warn")
    assert a("2") == ("home", "03:30", 150, "bad")
    assert a("3", "2026-12-25 05:00") == ("go", "07:00", 120, "bad") and a("3")[0] == "none"   # กลับฟลีต 120 กม. ÷ 40 = 06:00 + 1 ชม.
    assert a("3", "2026-12-25 09:20", out="x", back="2026-12-25 08:00") == ("go", "09:00", -20, "warn")
    assert a("2", "2026-12-25 09:00", stop="25/12/2026, 02:50:00")[1] == "03:50" and a("2", "2026-12-25 09:00", stop="24/12/2026, 9:00:00")[1] == "03:30"   # เพิ่งจอด = + 1 ชม.
    assert a("3", "2026-12-25 09:00", km=15, eta={"TOP SR": "2026-12-25 03:10"}, back="2026-12-25 03:22")[1] == "03:10"      # ใกล้จุดโหลดแล้ว
    assert a("4", "2026-12-25 09:00")[0] == a("9")[0] == a("2", "")[0] == a("2", live=False)[0] == "none"
    # แผนที่: รถบรรทุกก่อน ที่เหลือถนนรถยนต์ / ล่มทั้งคู่ = None ไม่ล้ม
    D._load_km.clear()
    urls = []

    def get(u, *_a):
        urls.append(u)
        return {"sources_to_targets": [[{"distance": 19.0}]]} if "sources_to_targets" in u else {"distances": [[500000.0]]}
    pts = [(13.117, 101.015), (18.0, 99.0)]
    assert D.load_km(pts, "TOP SR", get, 0) == [19.0, 500.0] and len(urls) == 2 and "destinations=1&" in urls[1]
    D._load_km.clear()

    def down(*_a):
        raise OSError("x")
    assert D.load_km(pts, "TOP SR", down, 0) == [None, None]


def test_dispatch_table_details(fake):
    """ข้อมูลในตาราง: สถานะรถถึงจุดโหลด / รถที่ไปแทนได้ / ดึงพิกัดใหม่ และไฟล์ Excel ไม่มีข้อมูลนี้"""
    from app import dispatch as D
    dsp_setup()
    now = datetime(2026, 12, 24, 20, 0)
    no = lambda p: [None] * len(p)  # noqa: E731
    R = D.build("Got", sh=DspSheet(), now=now, road=no)
    rows = {r["row"]: r for r in R["rows"]}
    assert [rows[x]["arr"]["s"] for x in (6, 7, 8)] == ["home", "go", "home"] and R["sum"]["arr"] == {"at": 0, "go": 1, "home": 2, "late": 0}
    assert rows[6]["pick"] == "ไทยออยล์ ศรีราชา" and [p["name"] for p in rows[6]["parts"]] == ["ใกล้หนึ่ง", "ใกล้สอง2"] and R["posAt"]
    T = {r["row"]: r["vno"] for r in R["rows"]}
    for r in R["rows"]:                                               # ทุกคันที่เสนอ เลือกแล้วต้องไม่มีเที่ยวไหนแดง
        for x in r["alts"]:
            n = {**T, r["row"]: x["vno"], **({x["row"]: r["vno"]} if x["row"] else {})}
            q = D.build("Got", assign={str(k): v for k, v in n.items()}, sh=DspSheet(), now=now, road=no)
            assert q["sum"]["bad"] == 0, (r["row"], x)
    assert any(r["alts"] for r in R["rows"]) and all("904" != x["vno"] for r in R["rows"] for x in r["alts"])

    class Moved(DspSheet):
        rows = [DspSheet.rows[0], *[["24/12/2026, 20:00:00", "ลานจอด ไทยออยล์/ ต.ทุ่งสุขลา", v, "11", "00:20", ""] for v in ("901", "902", "903")]]
    keep = {str(k): v for k, v in T.items()}
    s = lambda **o: {r["arr"]["s"] for r in D.build("Got", assign=keep, opts=o, sh=Moved(), now=now, road=no)["rows"]}  # noqa: E731
    assert "at" not in s() and s(fresh=True) == {"at"}


def test_dispatch_positions_unavailable(fake):
    from app.sheets import SheetsError
    D = dsp_setup()

    class No:
        def get(self, *_a):
            raise SheetsError("Google Sheets ตอบกลับผิดพลาด (403): no")
    R = D.build("Got", sh=No())
    assert R["pos"] is False and "แชร์ชีต" in R["notes"][0] and R["sum"]["done"] == 3


def test_dispatch_xlsx_keeps_formulas(fake, client, monkeypatch):
    import re
    import zipfile
    from openpyxl import load_workbook
    monkeypatch.setenv("TMS_USERS", "admin")
    raw = dsp_pump_xlsx()
    login(client)
    assert b'data-tab="dsp"' in client.get("/").data
    monkeypatch.setenv("TMS_USERS", "Got")
    assert b'data-tab="dsp"' not in client.get("/").data and not call(client, "dspState").get_json()["ok"]
    assert client.post("/api/dispatch.xlsx", json={"assign": {"6": "901"}}).status_code == 403
    monkeypatch.setenv("TMS_USERS", "admin,Got")
    dsp_setup(raw)
    r = client.post("/api/dispatch.xlsx", json={"assign": {"6": "901", "7": "902"}})
    assert r.status_code == 200 and "X-File-Name" in r.headers
    a, b = load_workbook(io.BytesIO(raw))["PTC"], load_workbook(io.BytesIO(r.data))["PTC"]
    v = load_workbook(io.BytesIO(r.data), data_only=True)["PTC"]
    changed = {c.coordinate for row in a.iter_rows() for c in row if c.value != b[c.coordinate].value}
    assert changed == {"H6", "L6", "H10", "D10", "L10", "H7", "H11", "D11"}           # สูตรไม่เปลี่ยนสักช่อง
    assert (b["H6"].value, b["L6"].value, v["I6"].value, v["J6"].value) == (901, None, "ก หนึ่ง", None)
    assert (v["I7"].value, v["J7"].value, b["H10"].value, b["K10"].value, b["L10"].value, v["I10"].value) == ("ข หนึ่ง", "ข สอง", None, 1, 2, None)
    assert b["H12"].value == 903
    assert all(b[f"{c}{r}"].value == a[f"{c}{r}"].value for r in (6, 7, 8) for c in "ABCDEF")      # เวลาโหลด/ปลายทางของเที่ยวไม่เปลี่ยน
    x, y = zipfile.ZipFile(io.BytesIO(raw)), zipfile.ZipFile(io.BytesIO(r.data))
    assert x.namelist() == y.namelist() and re.search(rb'<calcPr[^>]*fullCalcOnLoad="1"', y.read("xl/workbook.xml"))
    assert client.post("/api/dispatch.xlsx", json={"assign": {"6": "901", "7": "901"}}).status_code == 400
    assert client.post("/api/dispatch.xlsx", json={"assign": {"6": "901"}, "at": "เก่า"}).status_code == 400
    assert client.post("/api/dispatch.xlsx", json={"assign": {}}).status_code == 400


def dsp_arranged(assign, **kw):
    """ตารางปั๊มที่ใส่รถมาแล้ว (แบบไฟล์ 26 ธ.ค. ของ Got)"""
    from app import dispatch as D
    raw = dsp_pump_xlsx(**kw)
    return D.fill_xlsx(raw, D.parse_pump_open(raw, "x 25.12.2026 รอบ1.xlsx"), {str(k): str(v) for k, v in assign.items()})


def test_dispatch_fixes_arranged_file(fake):
    """ไฟล์ที่ใส่รถมาแล้ว: แก้เฉพาะเที่ยวที่ผิดกฎ บอก เดิม -> ใหม่ (Got 2026-12-25)"""
    D = dsp_setup(dsp_arranged({6: 902, 7: 901, 8: 903}))        # 901 ขับ 1 คน ไปสายไกล = ผิด
    now = datetime(2026, 12, 24, 19)
    R = D.build("Got", sh=DspSheet(), now=now)
    rows = {r["row"]: r for r in R["rows"]}
    assert R["file"] == 3 and R["sum"]["bad"] == 0 and rows[7]["old"] == "901" and rows[7]["vno"] in ("902", "903")
    C = {c["row"]: c for c in R["changes"]}
    assert len(C) == 2 and C[7]["old"] == {"vno": "901", "n": ["ก หนึ่ง"]} and C[7]["new"]["vno"] == rows[7]["vno"]
    other = next(r for r in C if r != 7)
    assert C[other]["new"]["vno"] == "901" and C[7]["g"] == C[other]["g"] and C[7]["oldTo"] == C[other]["job"]
    assert C[7]["why"][0] == "รถ 901 ขับ 1 คน ไปสายไกลไม่ได้" and "สลับเพื่อแก้ รถ 901" in C[other]["why"][0]
    assert "(ช้าลง 16:00 ชม.)" in C[7]["why"][1] and "(เร็วขึ้น 16:00 ชม.)" in C[other]["why"][1]
    # ใช้ของเดิม = กลับเป็นไฟล์เดิม แล้วขึ้นแดงให้เห็น / แถวที่ไม่ส่งมา = รถเดิม
    for a in ({}, {"6": "902", "7": "901", "8": "903"}):
        B = D.build("Got", assign=a, sh=DspSheet(), now=now)
        assert not B["changes"] and B["sum"]["bad"] == 1 and [r["vno"] for r in B["rows"]] == ["902", "901", "903"]
    # แก้เอง: เอารถจากข้างล่างมาแทน / เอารถออก
    B = D.build("Got", assign={"6": "904", "7": "902", "8": ""}, sh=DspSheet(), now=now)
    C = {c["row"]: c for c in B["changes"]}
    assert (C[6]["new"]["vno"], C[7]["new"]["vno"], C[8]["new"]["vno"], C[8]["oldTo"]) == ("904", "902", "", "") and C[8]["why"] == ["แก้เอง"]
    assert C[6]["g"] == C[7]["g"] != C[8]["g"]
    # ไม่ผิดกฎ = ไม่แตะ
    D = dsp_setup(dsp_arranged({6: 901, 7: 903, 8: 902}))
    R = D.build("Got", kms={"6": 190}, sh=DspSheet(), now=now)
    keep = [c for c in R["changes"] if not any("ซ้ำ" in c2["why"][0] for c2 in R["changes"] if c2["g"] == c["g"])]
    assert not keep


def test_dispatch_arranged_gone_twin_and_base(fake):
    D = dsp_setup(dsp_arranged({6: 902, 7: 901, 8: 903}))
    late = datetime(2026, 12, 25, 18)                                    # เลยเวลาโหลดทุกเที่ยวแล้ว
    R = D.build("Got", sh=DspSheet(), now=late)
    assert R["gone"] == 3 and not R["changes"] and all("ไม่ทันโหลด" != x[2] for r in R["rows"] for x in r["w"])
    R = D.build("Got", opts={"past": True}, sh=DspSheet(), now=late)
    assert R["past"] and {c["row"] for c in R["changes"]} >= {7}
    # เวลาขับจาก GPS = ของตอนนี้ จึงไม่เอามาเตือนตอนตรวจย้อนหลัง / วันถัดไป = ตรวจย้อนหลังเอง
    real, D.over = D.over, lambda v: [["warn", "x", "พักไม่พอ (GPS)"]]
    try:
        tag = lambda R: any(x[2] == "พักไม่พอ (GPS)" for r in R["rows"] for x in r["w"])  # noqa: E731
        assert tag(D.build("Got", sh=DspSheet(), now=datetime(2026, 12, 24, 20))) and not tag(D.build("Got", opts={"past": True}, sh=DspSheet(), now=late))
        R = D.build("Got", sh=DspSheet(), now=datetime(2026, 12, 27, 9))
        assert R["past"] and not tag(R) and any("เช็คแบบไม่ใช้พิกัดรถตอนนี้" in n for n in R["notes"])
    finally:
        D.over = real
    # รถเดียวกัน 2 เที่ยวในไฟล์ = ไม่แก้ แต่เตือน และโหลดไฟล์ได้
    from openpyxl import load_workbook
    raw = dsp_arranged({6: 902, 7: 901, 8: 903})
    wb = load_workbook(io.BytesIO(raw))
    wb["PTC"]["H8"] = 902
    b = io.BytesIO()
    wb.save(b)
    D = dsp_setup(b.getvalue())
    R = D.build("Got", sh=DspSheet(), now=datetime(2026, 12, 24, 20))
    rows = {r["row"]: r for r in R["rows"]}
    assert rows[6]["fixed"] and rows[8]["fixed"] and rows[6]["w"][0][2] == "รถซ้ำในไฟล์" and any("2 เที่ยวในไฟล์" in x for x in R["notes"])
    assert D.export("Got", {"7": "904"})[0]
    with pytest.raises(service.AppError, match="2 เที่ยว"):
        D.export("Got", {"7": "902"})
    # ไฟล์ที่ยังไม่มีรถ: จัดใหม่ไม่นับเป็นการแก้ / แก้เองหลังระบบจัด = เดิมคือที่ระบบจัดให้
    D = dsp_setup()
    now = datetime(2026, 12, 24, 20)
    assert D.build("Got", sh=DspSheet(), now=now)["changes"] == []
    R = D.build("Got", assign={"6": "903", "7": "902", "8": "901"}, opts={"base": {"6": "902", "7": "903", "8": "901"}}, sh=DspSheet(), now=now)
    assert [(c["row"], c["old"]["vno"], c["new"]["vno"], c["why"][0]) for c in R["changes"]] == [(6, "902", "903", "แก้เอง"), (7, "903", "902", "แก้เอง")]


def test_dispatch_arranged_sap_ref_is_own_trip(fake):
    """ใบงาน SAP ของเที่ยวเดิม (ชื่อปั๊มมี 1 ต่อท้าย) ไม่ใช่ "มีเที่ยววันนี้แล้ว" / คนละปลายทาง = เตือน"""
    D = dsp_setup(dsp_arranged({6: 902, 7: 901, 8: 903}))
    D.upload_km("Got", "b.xlsx", [["N1", "901", "2026-12-25", "17:00", "500", "", "PTC-STA-ไกลหนึ่ง1", "1219"],
                                  ["N2", "903", "2026-12-25", "01:00", "80", "", "PTC-STA-ที่อื่น", "1219"]])
    R = D.build("Got", assign={"6": "901", "7": "902"}, sh=DspSheet(), now=datetime(2026, 12, 24, 20))
    w = {r["row"]: r["w"] for r in R["rows"]}
    assert any("ของเที่ยวเดิม ต้องแก้ใน SAP" in x[1] for x in w[6]) and all(x[2] != "มีเที่ยววันนี้แล้ว" for x in w[6])
    assert any(x[2] == "มีเที่ยววันนี้แล้ว" for x in w[8]) and [c["sap"] for c in R["changes"]] == [["901"], ["901"]]


def test_dispatch_xlsx_swaps_trip_rows(fake):
    from openpyxl import load_workbook
    raw = dsp_arranged({6: 902, 7: 901, 8: 903})
    D = dsp_setup(raw)
    val = lambda b: load_workbook(io.BytesIO(b), data_only=True)["PTC"]  # noqa: E731
    frm = lambda b: {c.coordinate: c.value for r in load_workbook(io.BytesIO(b))["PTC"].iter_rows() for c in r if str(c.value).startswith("=")}  # noqa: E731
    a = val(raw)
    get = lambda w, r: tuple(w[f"{c}{r}"].value for c in "HKLIJ")  # noqa: E731
    out = D.export("Got", {"6": "901", "7": "902", "8": "903"})[0]
    v = val(out)
    assert get(v, 6) == get(a, 7) and get(v, 7) == get(a, 6) and get(v, 8) == get(a, 8) and frm(raw) == frm(out)
    assert all(v[f"{c}{r}"].value == a[f"{c}{r}"].value for r in range(6, 14) for c in "ABCDEF")
    # รถข้างล่างขึ้นมาแทน = คันเดิมลงไปอยู่แถวนั้น (ไม่หายจากไฟล์)
    v = val(D.export("Got", {"7": "904"})[0])
    row = next(r for r in range(9, 14) if a[f"H{r}"].value == 904)
    assert get(v, 7) == get(a, row) and get(v, row) == get(a, 7) and get(v, 6) == get(a, 6)
    # ส่งรถเดิมมาครบ = ไฟล์เหมือนเดิม
    same = val(D.export("Got", {"6": "902", "7": "901", "8": "903"})[0])
    assert [[c.value for c in r] for r in same.iter_rows()] == [[c.value for c in r] for r in a.iter_rows()]


def test_dispatch_km_keeps_other_days(fake):
    """ไฟล์ KM ที่มีแค่วันเดียว ไม่ลบเที่ยวของวันก่อนหน้า / วันที่ซ้ำใช้ไฟล์ใหม่ / เกิน 62 วันตัดทิ้ง"""
    from app import dispatch as D
    day = lambda ref, v, d, km: [ref, v, d, "01:00", str(km), "", "PTC-STA-ใกล้หนึ่ง1", "1219"]  # noqa: E731
    D.upload_km("Got", "a.xlsx", [day("A1", "1", "2026-10-01", 100), day("A2", "1", "2026-12-24", 100), day("A3", "1", "2026-12-25", 300)])
    r = D.upload_km("Got", "b.xlsx", [day("B1", "1", "2026-12-25", 150), day("B2", "2", "2026-12-26", 500)])["km"]
    data = D._load("dsp_km")[0]
    assert [t[5] for t in data["trips"]] == ["A2", "B1", "B2"] and (r["from"], r["to"], r["trips"]) == ("2026-12-24", "2026-12-26", 3)
    assert r["file"] == {"from": "2026-12-25", "to": "2026-12-26", "trips": 2} and data["stations"][0][2] == 100


# ===================== เรียงในแอป = เรียงในชีต (Got 2026-12-25) =====================
def _col(fake, title, letter, a, b):
    return [(r + [""])[0] for r in fake.get(title, f"{letter}{a}:{letter}{b}")]


def test_sort_sheet_people_whole_rows_undo_and_stale_page(fake):
    sh = fake.book["ข้อมูลคน"]
    lay = service.read_master("people")["layout"]
    before = {r[6]["userEnteredValue"]["stringValue"] if r[6] else "มานี": [dict(c) for c in r] for r in sh.rows[3:6]}
    cols = sh.cols
    sh.filter = {"range": {"sheetId": sh.sid, "startRowIndex": 2, "endRowIndex": 6}, "sortSpecs": [{"dimensionIndex": 1}],
                 "filterSpecs": [{"columnIndex": 0, "filterCriteria": {}},
                                 {"columnIndex": 3, "filterCriteria": {"hiddenValues": ["R01"]}}]}
    keys = [r["key"] for r in service.read_master("people")["rows"]]
    want = [keys[2], keys[1], keys[0]]
    r = sync.sort_master("Got", "people", want, lay, 5, -1, sh=fake)
    assert r["changed"] and not r["warn"] and r["n"] == 3
    assert [x["key"] for x in r["people"]["rows"]] == want and [x["row"] for x in r["people"]["rows"]] == [4, 5, 6]
    assert _col(fake, "ข้อมูลคน", "F", 1, 6) == ["", "", "ชื่อ-สกุล", "มานี มีนา", "สมศักดิ์ รักงาน", "สมชาย ใจดี"]
    # ทั้งแถวไปด้วยกัน (ค่า + รูปแบบวันที่) · คอลัมน์ชั่วคราวถูกลบ · ตัวกรองกลับมาเหมือนเดิมแต่ไม่สั่งเรียงซ้ำ
    assert sh.rows[5][:20] == before["E001"][:20] and sh.rows[4][:20] == before["E002"][:20]
    assert sh.cols == cols and all(len(x) <= cols for x in sh.rows)
    assert sh.filter == {"range": {"sheetId": sh.sid, "startRowIndex": 2, "endRowIndex": 6},
                         "filterSpecs": [{"columnIndex": 3, "filterCriteria": {"hiddenValues": ["R01"]}}]}
    a = db.one("select * from audit_log order by id desc limit 1")
    assert a["by"] == "Got" and a["header"] == "(เรียงแถว)" and a["new"] == "ชื่อ-สกุล มากไปน้อย" and a["row_no"] is None
    assert r["sortPrev"]["people"]["by"] == "Got" and service.get_bootstrap("x")["sortPrev"] == r["sortPrev"]

    # หน้าเว็บที่เปิดค้างไว้ก่อนเรียง (ยังคิดว่า E001 อยู่แถว 4): แก้ถูกคน
    res = service.update_master_row("admin", "people", 4, "E001", {"7": "081-7777777"}, lay)
    assert res["row"] == 6
    flush(fake)
    assert fake.get("ข้อมูลคน", "F6:H6")[0] == ["สมชาย ใจดี", "E001", "081-7777777"]
    assert fake.get("ข้อมูลคน", "F4:H4")[0] == ["มานี มีนา"]

    # คืนลำดับเดิม: ข้อมูลที่แก้หลังเรียงยังอยู่
    r = sync.sort_master("Got", "people", None, lay, sh=fake)
    assert [x["key"] for x in r["people"]["rows"]] == keys and r["sortPrev"] == {}
    assert _col(fake, "ข้อมูลคน", "H", 4, 4) == ["081-7777777"]
    with pytest.raises(service.AppError, match="ไม่มีลำดับเดิม"):
        sync.sort_master("Got", "people", None, lay, sh=fake)

    # เรียงเหมือนเดิมอยู่แล้ว = ไม่เขียนชีต
    fake.calls.clear()
    assert sync.sort_master("Got", "people", keys, lay, sh=fake)["changed"] is False
    assert not [c for c in fake.calls if c[0] == "batch_update"]


def test_sort_sheet_vehicles_summary_rows_stay_and_pending_edit_goes_first(fake):
    sh = fake.book["ข้อมูลรถ"]
    sh.rows.insert(4, [])                                                    # แถวว่างกลางตาราง
    sh.rows += [[FakeSheet.mk(v) for v in ("หน.เอ", "R10", "70-9999")], [], [{}, FakeSheet.mk("สำรอง")]]
    sh.row_count = len(sh.rows)
    sh.merges = [{"startRowIndex": 0, "endRowIndex": 2}, {"startRowIndex": 8, "endRowIndex": 9}]   # หัวตาราง / แถวสรุป
    sync.import_masters(fake)
    lay = service.read_master("vehicles")["layout"]
    r2 = next(r for r in service.read_master("vehicles")["rows"] if r["key"] == "R02")
    service.update_master_row("admin", "vehicles", r2["row"], "R02", {"2": "70-3334"}, lay)   # ยังไม่ได้ส่งไปชีต
    # หน้าเว็บยังไม่รู้จัก R10 (เพิ่งเพิ่มในชีต) -> อยู่บนสุด ไม่หาย
    r = sync.sort_master("Got", "vehicles", ["R02", "R01"], lay, 1, 1, sh=fake)
    assert [(x["row"], x["key"]) for x in r["vehicles"]["rows"]] == [(4, "R10"), (5, "R02"), (6, "R01")]
    assert [x["cells"][2] for x in r["vehicles"]["rows"]] == ["70-9999", "70-3334", "70-1111"]
    assert fake.get("ข้อมูลรถ", "B7:B9") == [[], [], ["สำรอง"]]
    assert db.one("select count(*) as n from sync_queue where done_at is null")["n"] == 0


def test_sort_sheet_refuses_when_unsafe(fake):
    p = service.read_master("people")
    keys = [r["key"] for r in p["rows"]]
    sh = fake.book["ข้อมูลคน"]
    snap = [[dict(c) for c in r] for r in sh.rows]
    sh.merges = [{"startRowIndex": 4, "endRowIndex": 6}]
    with pytest.raises(service.AppError, match="ผสาน"):
        sync.sort_master("Got", "people", keys[::-1], p["layout"], sh=fake)
    sh.merges = []
    sh.rows[4][1] = FakeSheet.mk("=ARRAYFORMULA(D5:D)")
    with pytest.raises(service.AppError, match="ARRAYFORMULA"):
        sync.sort_master("Got", "people", keys[::-1], p["layout"], sh=fake)
    sh.rows[4][1] = snap[4][1]
    for bad in ([], "x", [1]):
        with pytest.raises(service.AppError, match="ลำดับไม่ถูกต้อง"):
            sync.sort_master("Got", "people", bad, p["layout"], sh=fake)
    with pytest.raises(service.AppError, match="เรียงในชีตได้เฉพาะ"):
        sync.sort_master("Got", "assign", ["x"], sh=fake)
    with pytest.raises(service.AppError, match="โหลดใหม่"):
        sync.sort_master("Got", "people", keys, "old-layout", sh=fake)
    assert sh.rows == snap
    assert sync._try_lock()   # ไม่ผ่านก็ต้องปล่อยล็อก
    sync._unlock()


def test_sort_api_dash_only_blocked(client, monkeypatch):
    c = client
    monkeypatch.setattr(config, "DASH_USERS", "ช่าง:pw9")
    with c.session_transaction() as s:
        s["user"] = "ช่าง"
    assert c.post("/api/call/sortMaster", json=["people", ["x"]]).status_code == 403
    assert c.post("/api/call/getBootstrap", json=[]).get_json()["result"]["sortPrev"] == {}


def test_dispatch_now_and_gate_columns():
    """Got 2026-12-26: 2 ช่องหลัง "รถถึงจุดโหลดจริง" = สถานะรถปัจจุบัน / สถานะเข้าโรงจ่าย"""
    from app import dispatch as D
    assert D.place("โรงจ่าย ไทยออยล์/ ตำบลทุ่งสุขลา อำเภอศรีราชา จังหวัดชลบุรี") == "โรงจ่าย ไทยออยล์"
    assert D.place("304 ตำบลเมืองปัก อำเภอปักธงชัย จังหวัดนครราชสีมา") == "อ.ปักธงชัย จ.นครราชสีมา"
    assert D.place("กาญจนาภิเษก แขวงทุ่งครุ เขตทุ่งครุ กรุงเทพมหานคร") == "เขตทุ่งครุ กทม." and D.place("") == ""
    head = ["LicenseNO", "GPSDateTime", "Latitude", "Longitude", "LocalLocation", "เบอร์รถ", "KMจากปัจจุบันถึงฟลีต", "เวลาเดินทางถึงฟลีต", "เข้าโรงจ่ายแล้ว", "จอด ชม.:นาที", "เวลาจอดเริ่มต้น", "ถึงจุดรับน้ำมัน", "เวลาเข้าโรงจ่าย"]
    now = datetime(2026, 12, 26, 18)
    top, road, home = "โรงจ่าย ไทยออยล์/ ศรีราชา", "ตำบลแม่วะ อำเภอเถิน จังหวัดลำปาง", "ขนส่งฟรีตศรีราชา/ ชลบุรี"
    row = lambda v, loc, km="11", plant="", since="", dep="", ent="", gps="26/12/2026, 17:58:00": ["x", gps, "13.1", "100.9", loc, v, km, "00:16", plant, "", since, dep, ent]  # noqa: E731
    pos = D.parse_positions([head, row("1", top, plant=top, dep="26/12/2026, 16:20:00", ent="26/12/2026, 17:10:00"),
                             row("2", road, "300", plant=top, dep="26/12/2026, 13:00:00", ent="26/12/2026, 14:30:00"),
                             row("3", "ลานจอด ไทยออยล์/ ศรีราชา", dep="26/12/2026, 16:40:00"), row("4", home, "0", since="26/12/2026, 9:04:45"),
                             row("5", road, "300", plant="โรงจ่าย คลังน้ำมันหนองแค/ สระบุรี", ent="26/12/2026, 9:47:00"),
                             row("6", road, "300", gps="24/12/2026, 6:09:00"), row("7", road, "300", plant=top, ent="25/12/2026, 22:00:00"), row("8", top)], now)
    for v, p in pos.items():
        p.update(km=p["line"], here=["TOP SR"] if v in "138" else [])
    pos["2"]["real"] = {"run": True, "stop": False, "since": "2026-12-26 17:55", "seen": True}
    pos["5"]["real"] = {"run": False, "stop": True, "since": "2026-12-26 16:00", "seen": True}
    pos["7"]["real"] = {"run": False, "stop": True, "since": "2026-12-26 14:26", "seen": False}
    st = {v: (x["s"], x["at"], x["t"][-5:]) for v, p in pos.items() for x in [D.status(p, "TOP SR")]}
    lp = "อ.เถิน จ.ลำปาง"
    assert st == {"1": ("plant", "โรงจ่าย ไทยออยล์", ""), "2": ("run", lp, ""), "3": ("load", "ลานจอด ไทยออยล์", ""), "4": ("home", "ขนส่งฟรีตศรีราชา", "09:04"),
                  "5": ("stop", lp, "16:00"), "6": ("old", lp, ""), "7": ("stop", lp, ""), "8": ("plant", "โรงจ่าย ไทยออยล์", "")}
    assert D.status(None, "TOP SR")["s"] == "none" and D.status({**pos["4"], "real": {"run": True}}, "TOP SR")["s"] == "run"

    def g(v, tl="2026-12-26 17:00", at=now, trip=1, since=now):
        x = D.gate({"row": 1, "tload": tl, "org": "TOP SR"}, {"trip": trip, "pos": pos.get(v)}, at, since)
        return x["s"], x["t"][-5:], x["x"], x["lv"]
    assert g("1") == ("in", "17:10", "ไทยออยล์", "ok") and g("2") == ("done", "14:30", "ออกจากโรงจ่ายแล้ว", "ok")
    assert g("1", trip=None) == ("in", "", "อาจเป็นเที่ยวก่อน", "") and g("8")[0] == "in"            # รถที่เพิ่งจัดให้ เวลาเข้าก่อนหน้าเป็นของเที่ยวก่อน
    assert g("3") == ("wait", "16:40", "เลยเวลาโหลด 1:00 ชม.", "warn") and g("3", "2026-12-26 19:00") == ("wait", "16:40", "", "")
    assert g("3", "2026-12-27 01:00", trip=None) == ("wait", "", "อาจเป็นเที่ยวก่อน", "")
    assert g("4") == ("no", "", "เลยเวลาโหลด 1:00 ชม.", "warn") and g("4", "2026-12-27 01:00") == ("no", "", "", "")
    assert g("5", "2026-12-26 19:00") == ("no", "", "ล่าสุดเข้า คลังน้ำมันหนองแค 09:47 (26/12)", "") and g("7", "2026-12-26 19:00") == ("no", "", "ล่าสุดเข้า 22:00 (25/12)", "")
    assert g("6")[0] == g("9")[0] == g("4", "")[0] == "none"
    # หลัง 21:00 ชีตล้างเวลา = ไม่ทราบ ไม่ใช่ "ยังไม่เข้า" / งานที่โหลดหลังจากนั้นยังดูได้
    late = datetime(2026, 12, 26, 21, 30)
    assert g("4", at=late)[:3] == ("none", "", "ชีตล้างเวลา 21:00 น.") and g("4", "2026-12-27 01:00", at=late)[0] == "no"


TRIP_HEAD = ["แผนงาน", "รอบ", "กำหนดถึงจุดโหลด", "กำหนดส่งงาน", "Ref.", "Plant Code", "ชื่อที่ถูกพิมพ์ทับ", "ปั๊มของคลัง", "จุดโหลด", "เบอร์รถ", "เวลาถึงลานจอด", "เวลาเข้าโรงจ่าย", "เวลาออกโรงจ่าย",
             "เวลาเข้าสถานี", "เวลาออกสถานี", "ชื่อ-สกุล 1", "ชื่อ-สกุล 2"]


def trip_row(day, rnd, load, ref, st, v, yard="", enter="", out="", sin="", sout="", n1="ก หนึ่ง", n2="", depot="SR", plan=""):
    return [day, rnd, load, plan, ref, "S1", st, depot, "TOP", v, yard, enter, out, sin, sout, n1, n2]


class TripSheet:
    def __init__(self, rows, title="12-Dec-2026"):
        self.rows, self.title, self.asked = [TRIP_HEAD, *rows], title, []

    def meta(self):
        return {"sheets": [{"properties": {"title": self.title}}]}

    def get(self, _t, rng):
        self.asked.append(rng)
        a = int(rng[1:].split(":")[0])
        return [r[:1] for r in self.rows] if rng.startswith("A1:A") else self.rows[:1] if rng == "A1:Z1" else self.rows[a - 1:]


def test_trips_sheet_read():
    """Got 2026-12-27: ชีตรายงานสถานะรถส่งสถานี = ดูว่างานวันก่อนจบหรือยัง"""
    from app import trips as J
    assert J.when("26/12/2026 17:00") == datetime(2026, 12, 26, 17) and J.when("12/27/26 3:05") == datetime(2026, 12, 27, 3, 5)
    assert J.when(" 11/12/2026 06:35:55") == datetime(2026, 12, 11, 6, 35) and J.when("19/20/2026 09:50") is None and J.when("") is None
    assert J.tabs(["11-Nov-2026", "12-Dec-2026", "01-Jan-2026"], "2026-11-29", "2026-12-02") == ["11-Nov-2026", "12-Dec-2026"]
    assert J.tabs(["01-Jan-2026", "12-Dec-2026"], "2026-12-30", "2027-01-02") == ["12-Dec-2026"]
    old = trip_row("01/12/2026", "1", "01/12/2026 01:00", "R0", "เก่า", "9")
    rows = [old, trip_row("24/12/2026", "1", "24/12/2026 01:00", "2612S1", "ก", "097", "23/12/2026 23:56", "24/12/2026 2:08:", "24/12/2026 02:46", "24/12/2026 09:00", ""),
            trip_row("24/12/2026", "1", "24/12/2026 01:00", "2612S1", "ข", "097"), trip_row("24/12/2026", "1", "24/12/2026 01:00", "A2612S1", "ก", "097", sout="24/12/2026 10:00"),
            trip_row("", "", "", "", "", ""), trip_row("28/12/2026", "1", "28/12/2026 01:00", "R9", "ค", "8")]
    sh = TripSheet(rows)
    got = J.read("2026-12-25", "2026-12-24", None, sh)
    assert len(got) == 1 and got[0]["v"] == "97" and got[0]["st"] == [["ก", "2026-12-24 09:00", "2026-12-24 10:00", ""], ["ข", "", "", ""]] and got[0]["enter"] == "2026-12-24 02:08"
    assert sh.asked[-1].startswith("A3:")                    # ไม่อ่านแถวเก่าทั้งเดือน
    n = []
    assert J.read("2027-01-02", "", n, sh) == [] and "ยังไม่มีแท็บของเดือน 01/2027" in n[0]
    sh.rows = [[x if x != "เบอร์รถ" else "รถ" for x in TRIP_HEAD], *rows]
    n = []
    assert J.read("2026-12-25", "", n, sh) is None and "เบอร์รถ" in n[0]


def test_trips_unfinished():
    from app import trips as J
    now, km = datetime(2026, 12, 27, 0, 0), lambda _o, n: {"ใกล้": 100, "กลาง": 200, "ไกล": 400, "ไกลสุด": 440}.get(n)

    def trip(rnd="1", st=(("กลาง", "", ""),), load="2026-12-26 17:00", day="2026-12-26", **k):
        return {"v": "1", "day": day, "rnd": rnd, "ref": "R" + rnd + day, "load": load, "depot": "SR", "org": "TOP", "yard": "", "enter": "", "out": "", "who": ["ก"], "st": [[*s, "", ""][:4] for s in st], **k}

    def p(k, loc="ถนน อำเภอเมือง จังหวัดสระบุรี", **o):
        return {"km": k, "line": k, "loc": loc, "old": False, "at": None, "here": [], "since": "", **o}

    def go(trips, pos, nd=2):
        r = J.unfinished(trips, pos, now, km, lambda _n: None, nd)
        return [(x["stage"], x["left"], x["back"][5:]) for x in r]
    full = {"yard": "2026-12-26 16:00", "enter": "2026-12-26 17:00", "out": "2026-12-26 18:00"}
    # ออกโรงจ่ายแล้ว รถห่างฟลีต 100 กม. ไปปั๊ม 200 กม.: อีก 2:30 ถึง + ลง 1 ชม. + กลับ 5 ชม.
    assert go([trip(**full)], p(100)) == [("ออกโรงจ่าย 18:00 ยังไม่ถึงปั๊ม", ["กลาง"], "12-27 08:30")]
    # ขับ 1 คน ปั๊ม 400 กม. ต้องพักตามรอบ = กลับช้ากว่าขับ 2 คน
    far = trip(st=(("ไกล", "", ""),), **full)
    assert go([far], p(100), 1)[0][2] > go([far], p(100), 2)[0][2] == "12-27 18:30"
    # มีเวลาออกปั๊มสุดท้าย = จบ / ส่งบางปั๊มแล้วและรถกลับมาฟลีต คลัง หรือใกล้กว่าปั๊มที่เหลือมาก = จบ แม้ชีตยังไม่ลงเวลา
    half = trip(st=(("ไกล", "2026-12-26 12:00", "2026-12-26 13:00"), ("ไกลสุด", "", "")), **full)
    assert go([trip(st=(("กลาง", "2026-12-26 20:00", "2026-12-26 21:00"),), **full)], p(100)) == []
    assert go([half], p(0, "ขนส่งฟรีตศรีราชา/ ชลบุรี")) == go([half], p(170, "ลานจอด คลังน้ำมันหนองแค/ สระบุรี")) == go([half], p(150)) == []
    assert go([half], p(420)) == [("ส่งแล้ว 1 จาก 2 ปั๊ม", ["ไกลสุด"], "12-27 12:30")]
    assert go([half], p(300, "ไกลสุด/ ตำบล")) == [("อยู่ที่ ไกลสุด", ["ไกลสุด"], "12-27 12:00")]          # พิกัดอยู่ที่ปั๊มนั้น
    # โหลดแล้วจอดรอที่ฟลีต = ยังไม่จบ / กลับมาจอดหลังออกโรงจ่ายนานพอไป-กลับ = จบ
    home = "ขนส่งฟรีตศรีราชา/ ชลบุรี"
    assert go([trip(**full)], p(0, home, since="26/12/2026, 19:00"))[0][1] == ["กลาง"]
    assert go([trip(**{**full, "out": "2026-12-26 01:00"})], p(0, home, since="26/12/2026, 19:00")) == []
    wait = trip(st=(("กลาง", "", "", "2026-12-27 09:00"),), **full)
    assert go([wait], p(0, home, since="26/12/2026, 19:00")) == [("โหลดแล้ว จอดรอที่ฟลีต", ["กลาง"], "12-27 15:00")]      # ออกให้ถึงตามกำหนดส่ง
    # ยังไม่เข้า / รอเข้า / อยู่ข้างใน
    assert go([trip(yard="2026-12-26 23:30")], p(12))[0][0] == "รอเข้าโรงจ่าย ถึงลานจอด 23:30" and go([trip(yard="2026-12-26 22:00", enter="2026-12-26 23:30")], p(12))[0][0] == "อยู่ในโรงจ่าย เข้า 23:30"
    assert go([trip()], p(0, home)) == [("ยังไม่ถึงจุดโหลด", ["กลาง"], "12-27 13:12")]
    assert go([trip()], p(120))[0][0] == "ออกไปส่งแล้ว (ชีตยังไม่มีเวลา)"
    assert go([trip(load="2026-12-25 01:00")], p(0, home)) == []                          # เก่าเกิน 36 ชม. ไม่มีเวลาเลย = ชีตไม่ได้ลง
    # 2 เที่ยวต่อกัน: เที่ยวหลังนับต่อจากเที่ยวแรกกลับ / เที่ยวหลังเริ่มแล้ว = เที่ยวแรกจบแล้ว
    two = go([trip("1", **full), trip("2", load="2026-12-27 01:00")], p(100))
    assert [x[2] for x in two] == ["12-27 08:30", "12-27 22:42"]
    assert go([trip("1", **full), trip("2", load="2026-12-26 20:00", yard="2026-12-26 23:50")], p(12)) == go([trip("2", load="2026-12-26 20:00", yard="2026-12-26 23:50")], p(12))
    assert go([trip(**full)], None)[0][2] == "12-27 11:00"                                # ไม่มีพิกัด: คิดจากเริ่มออกตอนนี้
    assert "งาน 26/12 รอบ 1 กลาง" in J.text(J.unfinished([trip(**full)], p(100), now, km, lambda _n: None, 2)[0])


def test_dispatch_uses_unfinished_trips(fake):
    """รถที่งานรอบก่อนยังไม่จบ ไม่ได้งานที่โหลดก่อนกลับถึง + เที่ยวในชีตรายงานนับเป็นเที่ยวล่าสุด"""
    D = dsp_setup(dsp_pump_xlsx(dests=(("ใกล้หนึ่ง+ใกล้สอง2 ด่วน", 1), ("ไกลหนึ่ง", 17))))
    now, no = datetime(2026, 12, 24, 20), lambda q: [None] * len(q)
    go = lambda rows, **k: D.build("Got", sh=DspSheet(), now=now, road=no, trk=TripSheet(rows), **k)  # noqa: E731
    base = D.build("Got", sh=DspSheet(), now=now, road=no)
    assert base["sum"]["wait"] is None and {r["row"]: r["vno"] for r in base["rows"]}[7] == "903"
    # 903 ได้เที่ยวไกล 17:00 / ถ้างาน 24/12 รอบ 2 (ปั๊ม 500 กม.) ยังไม่ไป = กลับไม่ทัน งานนี้จึงเปลี่ยนไปให้คันอื่น
    old = trip_row("24/12/2026", "2", "24/12/2026 21:00", "2612S9", "ไกลหนึ่ง", "903", n1="ค หนึ่ง", n2="ค สอง")
    R = go([old])
    assert {r["row"]: r["vno"] for r in R["rows"]}[7] == "902"
    v = {x["vno"]: x for x in R["vehicles"]}["903"]
    assert v["pos"]["jobs"][0]["trip"] == "24/12 รอบ 2" and v["pos"]["back"] > "2026-12-25 20:00" and v["hist"][-1]["ref"] == "2612S9"
    # เลือกคันนั้นเอง = เตือนแดง บอกว่ายังไม่จบงานไหน และเปลี่ยนรถครั้งต่อไปใช้ข้อมูลที่อ่านไว้ (ไม่ต้องอ่านชีตใหม่)
    for k in ({"opts": {"fresh": True}}, {}):
        B = D.build("Got", assign={"7": "903"}, sh=DspSheet(), now=now, road=no, trk=TripSheet([old] if k else []), **k)
        r = next(r for r in B["rows"] if r["row"] == 7)
        tags = [x[2] for x in r["w"]]
        assert B["sum"]["wait"] == 1 and "ยังไม่จบงาน 24/12 รอบ 2" in tags and "ไม่ทันโหลด" in tags
        assert r["arr"]["s"] == "go" and "ยังไม่จบงาน" in r["arr"]["x"] and r["gate"]["s"] == "no"
    # จบแล้ว = จัดเหมือนเดิม แต่เที่ยวนั้นเป็นประวัติ (ไกลซ้ำ)
    R = go([trip_row("24/12/2026", "1", "24/12/2026 01:00", "2612S8", "ไกลหนึ่ง", "902", "24/12/2026 00:10", "24/12/2026 01:00", "24/12/2026 02:00", "24/12/2026 08:00", "24/12/2026 09:00", "ข หนึ่ง", "ข สอง")])
    v = {x["vno"]: x for x in R["vehicles"]}["902"]
    assert R["sum"]["wait"] == 0 and not v["pos"].get("jobs") and [h["ref"] for h in v["hist"]][-1] == "2612S8"
    # งานอื่นในวันเดียวกันที่ไม่มีในตารางปั๊ม = เตือน / งานรอบที่กำลังจัด = ไม่ใช่งานเก่า
    R = go([trip_row("25/12/2026", "1", "25/12/2026 03:00", "2612S7", "ปั๊มลูกค้า", "902", depot="ลูกค้า"), trip_row("25/12/2026", "1", "25/12/2026 17:00", "2612S6", "ไกลหนึ่ง", "902")])
    r = next(r for r in R["rows"] if r["vno"] == "902")
    assert R["sum"]["wait"] == 0 and any(x[2] == "มีงานอื่นวันนี้" for x in r["w"])
    # อ่านชีตไม่ได้ = จัดต่อได้ มีคำเตือน

    class No(TripSheet):
        def meta(self):
            from app.sheets import SheetsError
            raise SheetsError("Google Sheets ตอบกลับผิดพลาด (403): no")
    R = D.build("Got", sh=DspSheet(), now=now, road=no, trk=No([]))
    assert R["sum"]["wait"] is None and any("รายงานสถานะรถ" in n and "แชร์" in n for n in R["notes"]) and [r["vno"] for r in R["rows"]] == [r["vno"] for r in base["rows"]]


def test_dispatch_gate_from_trip_sheet_after_wipe(fake):
    """หลัง 21:00 ชีตพิกัดล้างเวลา: ใช้เวลาเข้าโรงจ่ายจากชีตรายงานของเที่ยวเดียวกัน"""
    D = dsp_setup()
    now = datetime(2026, 12, 25, 22)

    class Late(DspSheet):
        rows = [DspSheet.rows[0], *[["25/12/2026, 21:50:00", "ถนน อำเภอเมือง จังหวัดระยอง", v, "90", "02:15", ""] for v in ("901", "902", "903", "904")]]
    go = lambda rows: next(r for r in D.build("Got", assign={"7": "902"}, opts={"fresh": True}, sh=Late(), now=now, road=lambda q: [None] * len(q), trk=TripSheet(rows))["rows"] if r["row"] == 7)  # noqa: E731
    assert go([])["gate"]["s"] == "none"
    r = go([trip_row("25/12/2026", "1", "25/12/2026 17:00", "2612S6", "ไกลหนึ่ง", "902", "25/12/2026 16:40", "25/12/2026 18:05", "25/12/2026 19:00")])
    assert (r["gate"]["s"], r["gate"]["t"][-5:], r["arr"]["t"][-5:]) == ("done", "18:05", "16:40")
    assert all(x[2] != "ไม่ทันโหลด" for x in r["w"])


def test_dispatch_swap_never_makes_late(fake):
    """แก้ ขับ 1 ไปไกล โดยไม่เอารถที่กลับไม่ทันไปใส่งานเช้า: สลับ 2 คันไม่ได้ = หมุน 3 คัน / ไม่มีทาง = คงเดิมแล้วเตือน"""
    from app import dispatch as D
    t = lambda row, km, h, v: {**dsp_t(km), "row": row, "vno": v, "org": "TOP SR", "tload": f"2026-12-27 {h:02d}:00"}  # noqa: E731
    v = lambda n, nd, h: {**dsp_v(n, nd, [300 if nd == 2 else 100]), "back": datetime(2026, 12, 27, h), "trip": 1, "tload": "", "today": ""}  # noqa: E731
    todo = [t(1, 450, 17, "1"), t(2, 100, 1, "2"), t(3, 150, 9, "3")]
    one, two, three = v("1", 1, 7), v("2", 2, 0), v("3", 1, 0)
    assert D.late_h(todo[1], one) == 7 and D.late_h(todo[2], one) == 0 and D.late_h(todo[0], two) == 0
    assert D.arrange(todo, [one, two, three], True) == {1: "2", 2: "3", 3: "1"}
    assert D.arrange(todo[:2], [one, two], True) == {1: "1", 2: "2"}                    # สลับแล้วงาน 01:00 ไปไม่ทัน = ไม่สลับ
    assert D.arrange(todo[:2], [v("1", 1, 0), two], True) == {1: "2", 2: "1"}            # กลับทัน = สลับได้ตามเดิม
    # ไฟล์ใส่รถมาบางเที่ยว: ขับ 1 ไปไกลในไฟล์ ได้รถขับ 2 ที่เพิ่งจัดให้เที่ยวว่าง
    free = {**two, "trip": 0}
    first = {}
    assert D.arrange([t(1, 450, 17, "1"), t(2, 150, 9, "")], [one, free], True, first) == {1: "2", 2: "1"} and first == {1: "1", 2: "2"}
    # เที่ยวว่างได้รถที่กลับไม่ทัน: สลับกับเที่ยวในไฟล์ที่โหลดเย็น / เรื่องเล็ก (สายซ้ำ) ของเที่ยวว่าง ไม่ไปรบกวนรถในไฟล์
    late = {**v("9", 1, 14), "trip": 0}
    assert D.arrange([t(1, 250, 17, "3"), t(2, 250, 9, "")], [three, late], True) == {1: "9", 2: "3"}
    assert D.arrange([t(1, 250, 17, "3"), t(2, 100, 17, "")], [three, late], True) == {1: "3", 2: "9"}


def test_dispatch_mixed_file_changes_and_undo(fake):
    """27 ธ.ค. 2026 ของจริง: ไฟล์ใส่รถเฉพาะรอบเย็น -> แสดงเฉพาะเที่ยวในไฟล์ที่เปลี่ยน คืนของเดิมแล้วไม่มีรถซ้ำ"""
    from app import dispatch as D
    by = {n: {**dsp_v(n, nd, [300 if nd == 2 else 100]), "today": "", "back": datetime(2026, 12, 24, 20)} for n, nd in (("1", 1), ("2", 2), ("3", 2))}
    t = lambda row, km, h, v, old="": {**dsp_t(km), "row": row, "vno": v, "old": v or old, "org": "TOP SR", "tload": f"2026-12-25 {h:02d}:00", "depot": "PC", "seq": str(row), "raw": "x", "fixed": False}  # noqa: E731
    trips, first = [t(1, 450, 17, "1"), t(2, 150, 9, "")], {}
    got = D.arrange(trips, [by["1"], by["2"]], True, first)
    C = D.changes(trips, got, by, True, first)
    assert [(c["row"], c["old"]["vno"], c["new"]["vno"], c["back"]) for c in C] == [(1, "1", "2", {"1": "1", "2": "2"})] and "ขับ 1 คน ไปสายไกลไม่ได้" in C[0]["why"][0]
    # เปลี่ยนรถเองต่อ: รายการเดิมยังอยู่ เที่ยวว่างที่ไม่ได้แก้ไม่โผล่มาในรายการ / แก้เที่ยวว่างเอง = "แก้เอง"
    man = [t(1, 450, 17, "1"), t(2, 150, 9, "", "1")]
    assert [c["row"] for c in D.changes(man, got, by, True, first)] == [1]
    assert [(c["row"], c["why"][0]) for c in D.changes(man, {1: "2", 2: "3"}, by, True, first) if c["row"] == 2] == [(2, "แก้เอง")]
    back = {int(k): x for k, x in C[0]["back"].items()}
    assert len(set(back.values())) == 2 and D.changes([man[0], t(2, 150, 9, "", "2")], back, by, True, first) == []


def test_dispatch_late_yesterday_gets_late_today(fake):
    """Got 2026-12-27: รถที่โหลด 17:00 เมื่อวาน ต้องได้งานช้าที่สุดของวันนี้ ดูรอบ เวลาตั้งโหลด และเวลาเข้าจริงของงานก่อนหน้า"""
    from app import dispatch as D
    x = lambda day, rnd, load, enter="", out="": {"day": day, "rnd": rnd, "load": load, "enter": enter, "out": out}  # noqa: E731
    a, b = x("2026-12-26", "1", "2026-12-26 01:00", "2026-12-26 05:00"), x("2026-12-26", "2", "2026-12-26 17:00", "2026-12-26 18:10")
    p = D.loaded("2026-12-27", [a, b], [])
    assert (p["set"], p["act"], p["rnd"], p["late"]) == ("2026-12-26 17:00", "2026-12-26 18:10", "2", True) and not D.loaded("2026-12-27", [a], [])["late"]
    assert D.loaded("2026-12-28", [a, b], []) is None and D.loaded("2026-12-27", [], []) is None
    assert D.loaded("2026-12-27", [b, x("2026-12-27", "1", "2026-12-27 01:00")], []) is None                     # มีเที่ยววันนี้แล้ว
    k = D.loaded("2026-12-27", [], [{"d": "2026-12-26", "t": "18:00"}])
    assert (k["set"], k["act"], k["late"]) == ("", "2026-12-26 18:00", False)                                    # มีแต่ไฟล์ KM = ดูประกอบ ไม่เตือน
    t = lambda row, h, v="": {**dsp_t(150, f"2026-12-27 {h:02d}:00"), "row": row, "vno": v, "org": "TOP SR", "last": "2026-12-27 17:00"}  # noqa: E731
    v = lambda n, prev, back=20, **kw: {**dsp_v(n, 1, [300]), "today": "", "tload": "", "back": datetime(2026, 12, 26, back), "prev": prev, **kw}  # noqa: E731
    late, early, none = v("L", p), v("E", D.loaded("2026-12-27", [a], [])), v("N", None)
    todo = [t(1, 1), t(2, 9), t(3, 12), t(4, 17)]
    assert D.arrange(todo, [late, none, v("M", None), early], True)[4] == "L"
    # รถตั้งไว้เวลาอื่น หรือไฟล์ใส่มาเป็นงานเช้า = ย้ายไปงานช้าสุด
    assert D.arrange([t(1, 1, "L"), t(4, 17, "N")], [{**late, "trip": 1}, {**none, "trip": 4}], True) == {1: "N", 4: "L"}
    assert D.arrange([t(1, 1), t(4, 17, "N")], [late, {**none, "trip": 4}], True) == {1: "N", 4: "L"}
    # งาน 17:00 มีเที่ยวเดียว: รถที่กลับไม่ทันงานอื่นได้ก่อน คันที่โหลดเย็นเมื่อวานได้งานช้ารองลงมา + เตือน
    slow = {**v("S", None), "back": datetime(2026, 12, 27, 14)}
    assert D.arrange(todo, [late, slow, none, v("M", None)], True) | {1: 0, 2: 0} == {1: 0, 2: 0, 3: "L", 4: "S"}
    tags = lambda q, c: [w[2] for w in D.pair(q, c, True)[1] if w[2]]  # noqa: E731
    assert tags(todo[2], late) == ["เมื่อวานโหลด 17:00 ได้งานเร็ว"] and not tags(todo[3], late) and not tags(todo[0], early)
    assert any("รอบ 2 ตั้งโหลด 17:00 เข้าจริง 18:10" in w[1] for w in D.pair(todo[2], late, True)[1])
    # ไม่มีงานช้าถึง 17:00 เลย = งานช้าสุดของรอบนั้นถือว่าถูกแล้ว
    assert not tags({**todo[2], "last": "2026-12-27 12:00"}, late)
    # ตั้ง 09:00 เมื่อวาน แต่วันนี้ 01:00 = เตือนเบากว่า / ตั้ง 01:00 แต่เข้าจริง 10:30 = ให้งานช้าก่อนถ้าเลือกได้ ไม่เตือน
    nine, slowin = v("9", D.loaded("2026-12-27", [x("2026-12-26", "1", "2026-12-26 09:00")], [])), v("I", D.loaded("2026-12-27", [x("2026-12-26", "1", "2026-12-26 01:00", "2026-12-26 10:30")], []))
    assert tags(todo[0], nine) == ["เมื่อวานโหลด 09:00"] and not tags(todo[1], nine) and D.order(todo[0], nine)[0] < D.order(todo[0], late)[0]
    assert not tags(todo[0], slowin) and D.arrange([t(1, 1), t(3, 12)], [slowin, early], True) == {1: "E", 3: "I"}


def test_dispatch_review_and_audit(fake):
    """Got 2026-12-28 "ช้าหน่อยไม่เป็นไร ให้เช็คอย่างละเอียด": สลับต่อจนไม่มีคู่ที่ดีขึ้น / บอกว่าลองรถกี่คัน / เรื่องไหนไม่มีข้อมูลให้ตรวจ"""
    from app import dispatch as D
    t = lambda row, km, h=9, v="": {**dsp_t(km, f"2026-12-27 {h:02d}:00"), "row": row, "vno": v, "org": "TOP SR", "depot": "SR", "seq": str(row)}  # noqa: E731
    v = lambda n, nd, km, **kw: {**dsp_v(n, nd, [km]), "today": "", "tload": "", "back": datetime(2026, 12, 26, 20), **kw}  # noqa: E731
    # ขับ 1 ไปไกล กับขับ 2 ไปใกล้ = สลับกัน แล้วหยุดเมื่อไม่มีคู่ที่ดีขึ้น
    todo, one, two = [t(1, 450), t(2, 150)], v("1", 1, 300), v("2", 2, 300)
    got = {1: "1", 2: "2"}
    r = D.Review(todo, [one, two], got, True)
    assert "มีคันที่ดีกว่า 1 คัน เช่น รถ 2 (สลับกับ SR ลำดับ 2)" in r.tried(todo[0])          # ตอนเลือกรถเอง: บอกคันที่ดีกว่า
    assert r.settle() == 1 and got == {1: "2", 2: "1"} and r.settle() == 0 and r.tried(todo[0]) == ""
    # รถว่างที่ดีกว่า ได้งานแทน
    got = {1: "1"}
    assert D.Review(todo[:1], [one, two], got, True).settle() == 1 and got == {1: "2"}
    # คู่ที่ทำให้อีกเที่ยวช้า ไม่สลับ และบอกเหตุผล / ไม่มีรถอื่นเลย = ไม่มีข้อความ
    late = {**two, "back": datetime(2026, 12, 27, 14)}
    got = {1: "1", 2: "2"}
    r = D.Review([t(1, 450), t(2, 150, 17)], [one, late], got, True)
    assert r.settle() == 0 and got == {1: "1", 2: "2"} and "ไม่มีคันที่ดีกว่า: กลับไม่ทันโหลด 1 คัน" in r.tried(r.todo[0])
    assert D.Review(todo[:1], [one], {1: "1"}, True).tried(todo[0]) == "" and D.Review(todo, [one], {}, True).tried(todo[0]) == ""


def test_dispatch_leave_days():
    """Got 2026-12-28 "ต้องไม่เกินวันที่ 30 หรือเกินได้ 1-3 ชม." = งานต้องจบก่อนวันลา เกินได้ไม่เกิน 3 ชม."""
    from app import dispatch as D
    off = lambda **k: [(n, {"2026-12-26": "AL"}) for n in k.get("who", ("ก",))]  # noqa: E731
    t = lambda km, h, row=1, day=25, tp="": {**dsp_t(km, f"2026-12-{day} {h:02d}:00"), "row": row, "vno": "", "org": "TOP SR", "tpump": tp}  # noqa: E731
    v = lambda n="1", nd=2, **kw: dsp_v(n, nd, [100] if nd == 2 else [], back=datetime(2026, 12, 24, 20), **kw)  # noqa: E731
    say = lambda t, v: [(x[0], x[2]) for x in D.pair(t, v, True)[1] if "ลงสถานะ" in x[1]]  # noqa: E731
    # ขับ 2 คน 300 กม. โหลด 2:12 + ไป-กลับ 15 ชม.: โหลด 06:00 = กลับ 23:12 / 09:00 = 02:12 ยอมได้ / 10:00 = 03:12 เกิน
    assert [say(t(300, h), v(off=off())) for h in (6, 9, 10)] == [[], [("info", "")], [("bad", "พขร. AL")]]
    assert D.finish(t(300, 9, tp="2026-12-25 20:00"), v()) == datetime(2026, 12, 26, 3, 30)               # ปั๊มนัดช้ากว่าที่ขับถึง
    assert D.finish(t(200, 9), v(nd=1)) == datetime(2026, 12, 25, 22, 12) and D.finish({**t(200, 9, tp="2026-12-25 08:00"), "tight": True}, v()) == datetime(2026, 12, 25, 21, 12)
    assert D.finish({**t(200, 9), "first": 100}, v()) == datetime(2026, 12, 25, 21, 12)                      # ปั๊มแรก 100 กม. แล้วไปไกลสุด 200 กม.
    # ลาตั้งแต่วันโหลด: เหลือ 1 คน = ใช้กฎขับ 1 คน / ไม่เหลือใคร = แดง / ลาวันก่อนหรือหลังเที่ยว ไม่เกี่ยว
    assert say(t(100, 9, day=26), v(off=off())) == [("warn", "พขร. AL เหลือขับ 1 คน")] and say(t(100, 9, day=26), v(off=off(who=("ก", "ข")))) == [("bad", "พขร. AL")] * 2
    assert "ขับ 1 ไปไกล" in [x[2] for x in D.pair(t(500, 9, day=26), v(off=off()), True)[1]] and say(t(100, 9, day=26), v(nd=1, off=off())) == [("bad", "พขร. AL")]
    assert say(t(100, 1, day=27), v(off=off())) == [] and say(t(100, 1), v(off=off())) == []
    # แบบไฟล์จริง: รถที่คนลาพรุ่งนี้ ได้งานใกล้ คันอื่นไปไกลแทน / ไม่มีคันอื่น = ยังได้งาน
    todo = [t(489, 9), t(150, 9, 2)]
    a, b = v("1", off=off()), v("2")
    for pool in ([a, b], [b, a]):
        got = D.arrange(todo, pool, True)
        assert got == {1: "2", 2: "1"}
    assert D.arrange(todo[:1], [a], True) == {1: "1"}
    # ไฟล์ใส่รถมาแล้ว: สลับให้ และบอกเหตุผล / สลับแล้วไม่ดีขึ้น = ไม่แตะ
    file = [{**todo[0], "vno": "1"}, {**todo[1], "vno": "2"}]
    pool = [{**a, "trip": 1}, {**b, "trip": 2}]
    assert D.arrange(file, pool, True) == {1: "2", 2: "1"} and any("กินเข้าไปในวันลา" in x for _, x in D.problems(file[0], a, True))
    assert D.arrange(file, [pool[0], {**pool[1], "off": off()}], True) == {1: "1", 2: "2"}


def test_dispatch_tight_same_driver_and_no_gps():
    """Got 2026-12-28 "ต้องไปเช็คด้วยว่ารอบก่อนหน้าคนเดียวกันรึป่าว ... ถ้าขับ 2 คนไม่ติด" / รถไม่มี GPS = บอกเบอร์รถ"""
    from app import dispatch as D
    t = {**dsp_t(150), "row": 1, "vno": "", "org": "TOP SR"}
    v = lambda nd, same, m: dsp_v("1", nd, [], back=datetime(2026, 12, 24, 23, 59 - m), pos={"km": 90, "old": False}, before={"job": "24/12 ก", "same": same, "n": 1})  # noqa: E731
    tag = lambda *a: "เฉียดเวลา" in [x[2] for x in D.pair(t, v(*a), True)[1]]  # noqa: E731
    # เหลือ 45 นาที: คนเดียวกันหรือไม่รู้ = เตือน / คนละคน หรือขับ 2 คน = ไม่เตือน
    assert [tag(1, True, 44), tag(1, None, 44), tag(1, False, 44), tag(2, True, 44)] == [True, True, False, False]
    assert tag(2, True, 10) and tag(1, False, 10) and not tag(1, True, 59)           # ไม่ถึง 30 นาที = ตัวรถเองอาจมาไม่ทัน / ครบ 1 ชม. = พอ
    h = [{"d": "2026-12-23", "t": "10:00", "ref": "R1", "who": {"ก"}, "to": "ปั๊มเก่า"}, {"d": "2026-12-24", "t": "03:00", "ref": "R2", "who": set(), "to": "ปั๊มใหม่"}]
    s = [{"load": "2026-12-24 01:00", "ref": "R2", "who": ["นายข"], "st": [["ปั๊มใหม่", "", ""]]}]
    assert D.last_crew({"ข"}, h, s) == {"job": "24/12 ปั๊มใหม่", "same": True, "n": 1} and D.last_crew({"ก"}, h, s)["same"] is False      # KM ไม่มีชื่อ ใช้ชื่อจากชีตรายงาน
    assert D.last_crew({"ก"}, h, [])["same"] is None and D.last_crew({"ก"}, [], []) is None
    assert D.over({"nd": 1, "pos": {"real": {"stop": False, "used": 12, "cont": 1}}, "before": {"same": False}}) == []
    # ไม่มีพิกัด: เลือกหลังรถที่พร้อมแม้ต้องซ้ำสาย แต่ก่อนรถที่รู้ว่าช้า
    blind = dsp_v("1", 2, [300], back=None, pos=None)
    pick = lambda *vs: D.arrange([t], list(vs), True)[1]  # noqa: E731
    assert pick(blind, dsp_v("2", 2, [150])) == "2" and pick(blind, dsp_v("2", 2, [300], back=datetime(2026, 12, 25, 3), pos={"km": 200, "old": False})) == "1"


def test_dispatch_pump_time_with_load_time():
    """Got 2026-12-28 "คุณต้องดูควบคู่เวลาถึงปั๊มด้วย" = โหลด 2:12 ชม. + ขับถึงปั๊มแรก เทียบเวลาถึงปั๊มในไฟล์ ทั้งขับ 1 และ 2 คน"""
    from app import dispatch as D
    t = lambda tp, **kw: {**dsp_t(300), "row": 1, "vno": "", "org": "TOP SR", "first": 200, "tpump": f"2026-12-25 {tp}", **kw}  # noqa: E731
    late = lambda n, h: dsp_v(n, 2, [100], back=datetime(2026, 12, 25, 0) + timedelta(hours=h), pos={"km": 200, "old": False})  # noqa: E731
    tag = lambda t, v: [(x[0], x[2]) for x in D.pair(t, v, True)[1] if x[2] in ("ถึงปั๊มช้า", "ไม่ทันโหลด", "พักไม่พอ")]  # noqa: E731
    # 01:00 + 2:12 + 5:00 = 08:12
    assert D.reach(t("09:00"), dsp_v(nd=2))["at"] == datetime(2026, 12, 25, 8, 12)
    assert tag(t("08:00"), dsp_v(nd=2)) == [] and tag(t("07:30"), dsp_v(nd=2)) == [("warn", "ถึงปั๊มช้า")]
    assert tag(t("08:15"), dsp_v(nd=1)) == [("warn", "พักไม่พอ")] and tag(t("08:45"), dsp_v(nd=1)) == []                # ขับ 1 คน พักเพิ่ม 30 นาที
    # รถมาโหลดช้า 2 ชม. แต่ยังส่งทัน = แดงเรื่องโหลดอย่างเดียว และบอกว่าส่งทัน / ส่งไม่ทันด้วย = แดงทั้งสองเรื่อง คะแนนแย่กว่า
    x = D.pair(t("10:30"), late("1", 2), True)
    assert tag(t("10:30"), late("1", 2)) == [("bad", "ไม่ทันโหลด")] and any("ช้าไป 2:00" in q[1] and "ทัน เผื่อ 0:18" in q[1] for q in x[1])
    assert tag(t("09:00"), late("1", 2)) == [("bad", "ไม่ทันโหลด"), ("bad", "ถึงปั๊มช้า")] and D.pair(t("09:00"), late("1", 2), True)[0] > x[0]
    # สองงานโหลดพร้อมกัน รถช้า 1 คัน: ให้ไปงานที่ยังส่งทัน
    for a, b in (("08:15", "14:00"), ("14:00", "08:15")):
        got = D.arrange([t(a), t(b, row=2)], [late("1", 2), dsp_v("2", 2, [100])], True)
        assert got[1 if a == "14:00" else 2] == "1"


def test_dispatch_ready_truck_replaces_hopeless_one():
    """Got 2026-12-28 เลือก "คันที่พร้อม": งานไกลที่รถขับ 2 คนช้าจนส่งปั๊มไม่ทัน = คันที่พร้อมไปแทน"""
    from app import dispatch as D
    t = lambda row, km, load, tp: {**dsp_t(km, f"2026-12-{load}"), "row": row, "vno": "", "org": "TOP SR", "tpump": f"2026-12-{tp}", "depot": "ก", "seq": row}  # noqa: E731
    far, near = t(1, 489, "25 09:00", "26 08:00"), t(2, 100, "25 17:00", "26 10:00")
    late = lambda h, **kw: dsp_v("A", 2, [100], back=datetime(2026, 12, 25, 8) + timedelta(hours=h), pos={"km": 300, "old": False}, tload="", **kw)  # noqa: E731
    sr = lambda n="B", nd=1, **kw: dsp_v(n, nd, [100], vtype=D.SR_TYPE, tload="", **kw)  # noqa: E731

    def go(ts, vs):
        got = D.arrange(ts, vs, True)
        r = D.Review(ts, vs, got, True)
        r.settle()
        return got, r.rescue()
    # A ช้า 20 ชม. ถึงปั๊ม 19:25 (26/12) / B ขับ 1 คน พร้อม ถึง 10:25 -> B ไปไกล A ไปงานใกล้ที่ยังส่งทัน
    got, why = go([far, near], [late(20), sr()])
    assert got == {1: "B", 2: "A"} and why[1][0] == "B" and "ใช้แทนรถ A" in why[1][1] and "ถึงปั๊ม 19:25 น. (26/12)" in why[1][1]
    assert go([far], [late(20), sr()])[0] == {1: "B"}                                  # B ยังว่าง
    # ช้าแต่ยังส่งทัน / ช้ากว่าคันที่พร้อมไม่ถึง 1 ชม. / A ไปอีกงานก็ส่งไม่ทัน / B ลา / ไม่มีพิกัด B = คงเดิม
    assert go([far, near], [late(5), sr()]) == ({1: "A", 2: "B"}, {}) and go([far, near], [late(11.5), sr()])[1] == {}
    assert go([far, t(2, 100, "25 09:00", "25 14:00")], [late(20), sr()])[0] == {1: "A", 2: "B"}
    assert go([far, near], [late(20), sr(off=[("ก", {"2026-12-25": "AL"})])])[0][1] == "A" and go([far, near], [late(20), sr(back=None, pos=None)])[0][1] == "A"
    # มีรถขับ 2 คนที่พร้อม = ใช้คันนั้นตั้งแต่แรก ไม่ต้องให้ปั๊มศรีราชาไป
    assert go([far, near], [late(20), sr(), dsp_v("C", 2, [100], tload="")])[0][1] == "C"


def test_dispatch_ready_two_drivers_do_not_wait():
    """Got 2026-12-28 "รถที่อยู่ใกล้จุดโหลดขับ 2 ทำไมได้งานไปส่ง 30 ไม่จอดรอ ตายเลยหรอ": พร้อมตั้งแต่กลางคืน = งานโหลดเร็ว คันที่กลับเช้าไปงานสายแทน"""
    from app import dispatch as D
    t = lambda row, km, load, **kw: {**dsp_t(km, f"2026-12-{load}"), "row": row, "vno": "", "org": "TOP SR", "open": "2026-12-29 01:00", **kw}  # noqa: E731
    v = lambda n, last, d, h, nd=2, **kw: dsp_v(n, nd, last, tload="", back=datetime(2026, 12, d, h), **kw)  # noqa: E731
    early, far = t(1, 286, "29 05:00"), t(2, 402, "29 12:00")
    # A พร้อม 22:00 เพิ่งไปกลาง / B พร้อม 04:00 เพิ่งไปไกลมาก: เดิม A ได้งานไกล 12:00 (รอ 14 ชม.)
    a, b = v("A", [304, 282], 28, 21), v("B", [205, 628], 29, 3)
    assert D.arrange([early, far], [a, b], True) == D.arrange([far, early], [b, a], True) == {1: "A", 2: "B"}
    # แต่ไม่ให้ซ้ำสายเดิมเพื่อเลี่ยงการรอ: B เพิ่งไปไกล = ไม่ไปไกลอีก
    assert D.arrange([early, t(2, 402, "29 08:00")], [a, v("B", [205, 435], 29, 3)], True) == {1: "B", 2: "A"}
    # นับเฉพาะขับ 2 คนที่รู้ว่าพร้อมเมื่อไร / ไม่นับก่อนงานแรกของไฟล์เกิน 4 ชม. และก่อนเวลาที่ทีมตั้งไว้ / โหลดช้าเมื่อวาน = ต้องได้งานช้าอยู่แล้ว
    assert D.waiting(far, a) == 14 and D.waiting(far, b) == 8 and D.waiting(early, v("C", [100], 29, 9)) == 0
    assert D.waiting(far, v("C", [100], 28, 8)) == 15 and D.waiting(far, {**a, "tload": "2026-12-29 09:00"}) == 3
    late = {"set": "2026-12-28 17:00", "act": "", "rnd": "2", "day": "2026-12-28", "late": True}
    assert not D.waiting(far, {**a, "nd": 1}) and not D.waiting(far, {**a, "back": None}) and not D.waiting(far, {**a, "prev": late}) and not D.waiting({**far, "tload": ""}, a)
    # ป้าย: เกิน 13 ชม. เตือน ไม่ถึง = ดูในรายละเอียด
    tags = lambda t, x: [(w[0], w[2], w[1]) for w in D.pair(t, x, True)[1] if "จอดรอ" in w[1]]  # noqa: E731
    assert tags(far, a) == [("warn", "จอดรอ 14 ชม.", "ขับ 2 คน พร้อมที่จุดโหลดตั้งแต่ 22:00 น. (28/12) ต้องจอดรอถึงเวลาโหลด 14:00 ชม.")]
    assert [x[:2] for x in tags(far, b)] == [("info", "")] and not tags(t(3, 286, "29 01:00"), a)


def test_dispatch_even_parking_looks_at_long_turns():
    """Got 2026-12-28 "ถ้ารถปั๊มขับ 2 จอดต่างกัน 2-4 ชม. ให้ดูงานไกล หรือ ไกลมากด้วย": จอดใกล้เคียงกัน = คันที่ได้ไกล/ไกลมากน้อยกว่าไปงานยาว"""
    from app import dispatch as D
    t = lambda row, km, load, **kw: {**dsp_t(km, f"2026-12-{load}"), "row": row, "vno": "", "org": "TOP SR", "open": "2026-12-29 01:00", **kw}  # noqa: E731
    v = lambda n, long, d, h, last=(300,), nd=2, **kw: dsp_v(n, nd, last, tload="", back=datetime(2026, 12, d, h), long=(long, 2), share=(0, 0), **kw)  # noqa: E731
    far, near = t(1, 459, "29 09:00"), t(2, 151, "29 09:00")

    def go(ts, vs, got=None):
        r = D.Review(ts, vs, got or {1: "A", 2: "B"}, True)
        why = r.fair()
        assert not r.turns() and len(set(r.got.values())) == len(r.got) and not set(r.free) & set(r.got.values())       # จบแล้วไม่มีคันที่ควรเปลี่ยนเหลือ
        return r.got, why
    a, b = v("A", 9, 28, 23), v("B", 6, 29, 2)                              # จอดต่างกัน 3 ชม.
    got, why = go([far, near], [a, b])
    assert got == {1: "B", 2: "A"} and list(why) == [1] and why[1][0] == "B"
    assert "จอดต่างกันแค่ 3:00 ชม." in why[1][1] and "คันนี้ไป 6 เที่ยว เที่ยวก่อน 300 กม. · รถ A ไป 9 เที่ยว" in why[1][1]
    assert go([t(1, 650, "29 09:00"), near], [a, b])[0][1] == "B"            # ไกลมากก็ดูด้วย
    assert all(go([far, near], [{**v("A", 8, 28, 23), "rank": x}, {**v("B", 6, 29, 2), "rank": 1 - x}])[0] == {1: "B", 2: "A"} for x in (0, 1))      # ต่างกัน 2 เที่ยวพอดีก็เปลี่ยน ไม่ว่าใครวิ่ง กม. มากกว่า
    same = {1: "A", 2: "B"}
    # จอดต่างกันเกิน 4 ชม. / ได้ไปต่างกันแค่ 1 เที่ยว / คันใหม่ซ้ำสาย / มาไม่ทัน / ต้องจอดรอเกิน 13 ชม. / ไฟล์ใส่รถมาแล้ว / ขับ 1 คน / ไม่มีพิกัด = ไม่เปลี่ยน
    for ts, vs in (([far, near], [a, v("B", 6, 29, 4)]), ([far, near], [a, v("B", 8, 29, 2)]), ([far, near], [a, v("B", 6, 29, 2, (459,))]),
                   ([t(1, 459, "29 02:00"), near], [a, b]), ([t(1, 459, "29 13:00"), t(2, 151, "29 04:00")], [v("A", 9, 29, 1), v("B", 6, 28, 22)]),
                   ([{**far, "vno": "A"}, near], [a, b]), ([far, near], [a, v("B", 6, 29, 2, nd=1)]), ([far, near], [a, {**b, "back": None}])):
        assert go(ts, vs) == (same, {}), (ts, vs)
    assert go([{**far, "tload": "2026-12-29 15:00"}, {**near, "tload": "2026-12-29 15:00"}], [v("A", 9, 29, 0), v("B", 6, 28, 22)]) == (same, {})       # เดิมรอ 14 ชม. อยู่แล้ว ไม่ให้คันใหม่รอนานกว่านั้น
    # เปลี่ยนต่อกันหลายทอด ก็ยังห่างจากคันแรกไม่เกิน 4 ชม.
    r = D.Review([far, near], [a, b, v("C", 3, 29, 5)], {1: "A", 2: "B"}, True)
    r.fair()
    assert r.got[1] == "B" and not r.turns()
    # รถว่างที่จอดใกล้เคียงกันและได้ไปน้อยกว่า มาแทนได้ / รอบแรกไม่ใช้แต้มนี้: ไม่ให้ไปแลกกับเรื่องหนักของรถคันอื่น
    assert go([far], [a, b], {1: "A"})[0] == {1: "B"}
    assert D.pair(far, a, True)[0] == D.pair(far, {**a, "long": (2, 2)}, True)[0] < D.pair(far, a, True, True)[0]
    # แต้มคิวเบากว่าสายซ้ำเสมอ
    assert D.queue(t(1, 650, "29 09:00"), {"long": (40, 0), "share": (20, 0)}) == D.TURN_MAX < D.C_REPEAT and not D.queue(near, a)


def test_dispatch_audit_counts_waiting():
    from app import dispatch as D
    chk = type("C", (), {"who": {}, "car": {}, "log": {}, "att": {}, "start": {}, "lo": "2026-12-29"})()
    ts = [{**dsp_t(402, "2026-12-29 12:00"), "row": i, "org": "TOP SR", "tpump": ""} for i in (1, 2, 3)]
    by = {"1": dsp_v("1", 2, [282], tload="", back=datetime(2026, 12, 28, 21)), "2": dsp_v("2", 2, [282], tload="", back=None, pos=None), "3": dsp_v("3", 1, [100], tload="")}
    rows = [{"row": t["row"], "vno": str(t["row"]), "gone": False, "km": 402, "how": "", "parts": [], "w": D.pair(t, by[str(t["row"])], True)[1]} for t in ts]
    f = lambda past: next((a for a in D.audit(rows, ts, by, chk, {}, [], {}, past) if a["t"] == "รถขับ 2 คน ไม่จอดรอนาน"), None)  # noqa: E731
    x = f(False)
    assert (x["n"], x["of"], x["hit"], x["miss"], x["say"]) == (1, 2, [1], "ไม่มีพิกัด 1 คัน", "รอนานสุด 14:00 ชม. (รถ 1)") and f(True) is None


def test_dispatch_third_long_run_is_not_a_way_out():
    """ไกล → ไกลมาก แล้วต้องไปยาวอีก: ไกลมากซ้ำ ต้องไม่ถูกเลือกแทน ไกล (วิ่งยาว 3 รอบติดเหมือนกัน แต่ซ้ำสายด้วย)"""
    from app import dispatch as D
    cost = lambda km, last: D.pair({**dsp_t(km), "org": "TOP SR"}, dsp_v("A", 2, last, tload="", back=datetime(2026, 12, 24, 23)), True)[0]  # noqa: E731
    assert cost(668, [411, 652]) > cost(491, [411, 652]) > cost(491, [100, 652])


def test_dispatch_late_yesterday_sr_takes_later_mid():
    """รถปั๊มศรีราชาที่โหลดช้าเมื่อวาน: ได้งานโหลดช้ากว่า แม้เป็นสายกลาง ไม่ใช่งานใกล้ที่โหลดเร็ว"""
    from app import dispatch as D
    last = "2026-12-29 17:00"
    t = [{**dsp_t(349, "2026-12-29 12:00"), "row": 1, "vno": "", "org": "TOP SR", "last": last}, {**dsp_t(184, "2026-12-29 09:00"), "row": 2, "vno": "", "org": "TOP SR", "last": last}]
    prev = {"set": "2026-12-28 13:00", "act": "", "rnd": "2", "day": "2026-12-28", "late": True}
    v = [dsp_v(n, 1, [76], vtype=D.SR_TYPE, tload="", back=datetime(2026, 12, 29, 4), prev=p) for n, p in (("1", prev), ("2", None))]
    assert D.arrange(t, v, True) == D.arrange(t, v[::-1], True) == {1: "1", 2: "2"}


def test_dispatch_file_times_and_load_point_tag(fake, monkeypatch):
    """เวลาถึงปั๊มก่อนเวลาโหลด / ขับไม่ทันแน่ = ผิดที่ไฟล์ ไม่ใช่เรื่องพัก  ป้ายรถอยู่จุดโหลด = ดูว่าตอนนี้อยู่จริง ไม่ใช่เคยเข้าคลัง"""
    D = dsp_setup()
    p, at = D._pump()
    p["trips"][0]["tpump"], p["trips"][2]["tpump"] = "2026-12-25 00:00", "2026-12-25 03:00"
    monkeypatch.setattr(D, "_pump", lambda: (p, at))
    sh = DspSheet()
    sh.rows = [DspSheet.rows[0]] + [[*r[:5], "24/12/2026, 05:00:00"] for r in DspSheet.rows[1:]]                # ทุกคันเข้าคลังมาแล้วเมื่อเช้า
    sh.rows[4] = ["24/12/2026, 10:00:00", *sh.rows[4][1:]]                      # GPS ของ 904 หยุดส่งไป 10 ชม.
    R = D.build("Got", sh=sh, now=datetime(2026, 12, 24, 20), road=lambda p: [None] * len(p))
    g = {r["row"]: [(x[0], x[2]) for x in r["w"] if x[2]] for r in R["rows"]}
    assert ("bad", "เวลาถึงปั๊มผิด") in g[6] and ("warn", "เวลาถึงปั๊มผิด") in g[8] and ("warn", "พักไม่พอ") not in g[8] and not [x for x in g[7] if x[1] == "เวลาถึงปั๊มผิด"]
    assert not [1 for x in g.values() for y in x if y[1] == "รถอยู่จุดโหลด"]
    assert any("รถไม่มีพิกัด GPS ตอนนี้ 1 คัน: 904 (GPS ล่าสุด 10:00 น. 24/12)" in n for n in R["notes"])
    A = {a["t"]: a for a in R["audit"]}
    assert A["ถึงปั๊มทันเวลาในไฟล์"]["hit"] == [6, 8] and R["sum"]["chk"]["tp"] == 2 and "รถขับ 1 คน รอบก่อนเป็นคนเดียวกันไหม" in A


def test_dispatch_audit_says_what_is_missing(fake):
    from app import dispatch as D
    chk = type("C", (), {"who": {}, "car": {}, "log": {}, "att": {}, "start": {}, "lo": "2026-12-27"})()
    row = lambda n, vno, *tags, **kw: {"row": n, "vno": vno, "gone": False, "km": 150, "how": "", "parts": [{"name": "ก", "km": 150}], "w": [["warn", "", x] for x in tags], **kw}  # noqa: E731
    car = lambda n, **kw: {"vno": n, "nd": 1, "n1": "คน " + n, "n2": "", "hist": [1], "pos": {"old": False}, "prev": None, **kw}  # noqa: E731
    rows = [row(1, "1", "ไม่ทันโหลด"), row(2, "2", "พักไม่พอ"), row(3, ""), row(4, "4", "ไม่ทันโหลด", gone=True)]
    by = {"1": car("1"), "2": car("2", pos=None, hist=[]), "4": car("4")}
    trips = [{"row": i, "org": "TOP SR"} for i in (1, 2, 3, 4)]
    A = {a["t"]: a for a in D.audit(rows, trips, by, chk, {}, [], {"1": [1]}, False)}
    x = A["กลับมาทันเวลาโหลด (พิกัด GPS)"]
    assert (x["n"], x["of"], x["hit"]) == (1, 2, [1]) and "รถ 2" in x["miss"]                      # เที่ยวที่เลยเวลาโหลดแล้วไม่นับ
    assert A["ได้รถครบ และไม่มีรถซ้ำ 2 เที่ยว"]["hit"] == [3] and A["เวลาพักของรถขับ 1 คน"]["hit"] == [2]
    assert (A["พขร. ลาหรือหยุด"]["n"], A["พขร. ลาหรือหยุด"]["of"]) == (0, 2) and "คน 1, คน 2" in A["พขร. ลาหรือหยุด"]["miss"]
    assert A["บัตร TOP ของคนและรถ"]["n"] == 0 and "รถ 1" in A["บัตร TOP ของคนและรถ"]["miss"]
    # ชีตอ่านไม่ได้ / โหมดย้อนหลัง = บอกว่าตรวจไม่ได้ ไม่ใช่บอกว่าผ่าน
    B = {a["t"]: a for a in D.audit(rows, trips, by, chk, None, None, {}, True)}
    assert B["งานวันก่อนจบหรือยัง และเวลาโหลดเมื่อวาน"]["n"] == 0 and B["กลับมาทันเวลาโหลด"]["n"] == 0 and B["กลับมาทันเวลาโหลด"]["miss"]
    # ทุกเรื่องมีข้อมูล = ไม่มีช่องขาด
    chk.who = {D.pkey("คน 1"): ("k1", "31/12/2027")}; chk.car = {"1": "31/12/2027"}; chk.log = {"1": 1}
    A = {a["t"]: a for a in D.audit(rows[:1], trips, by, chk, {}, [], {"1": [1]}, False)}
    assert A["พขร. ลาหรือหยุด"]["n"] == 0 and "ยังไม่ได้ลงวันทำงานวันที่ 27/12: คน 1" in A["พขร. ลาหรือหยุด"]["miss"]      # ช่องว่าง = ยังไม่รู้ ไม่ใช่ไม่ลา
    chk.att = {"k1": {"2026-12-27": "W"}}
    x = next(a for a in D.audit(rows[:1], trips, by, chk, {}, [], {"1": [1]}, False) if a["t"] == "พขร. เข้างานครบ 4 เดือน")
    assert (x["n"], x["of"], x["miss"]) == (0, 1, "ยังไม่ได้ลงวันเข้างาน: คน 1")
    chk.start = {D.pkey("คน 1"): (datetime(2020, 1, 1), "")}
    miss = [a["t"] for a in D.audit(rows[:1], trips, by, chk, {}, [], {"1": [1]}, False) if a["miss"]]
    assert miss == ["เวลาพักของรถขับ 1 คน", "รถขับ 1 คน รอบก่อนเป็นคนเดียวกันไหม", "ถึงปั๊มทันเวลาในไฟล์"]
