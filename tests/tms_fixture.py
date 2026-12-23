"""ข้อมูลจำลองของชีต Planning Upload Template + ชีต B100 (Data_All) + ไฟล์ ZOILE สำหรับทดสอบแท็บ TMS
(ชื่อคน / ทะเบียน / เลขเอกสารเป็นค่าสมมุติทั้งหมด)"""
import io
from datetime import datetime

from tests.fake_sheets import FakeSheet, FakeSheets

D = "2026-12-22"          # วันที่โหลดที่ทดสอบ (เลขวันที่ชีต 46378)
SERIAL = 46378


def col(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1


def lrow(**kw):
    r = [""] * 43
    for k, v in kw.items():
        r[col(k)] = v
    return r


def list_rows():
    rows = [lrow(A="ประเภทงาน", C="เลข Vendor", D="ตั๋ว", E="พื้นที่", F="รหัสต้นทาง", G="ต้นทาง", H="Ship to", I="รหัสต้นทาง",
                 J="คลังปลายทาง", K="คลังรับผิดชอบ", N="รหัสปลายทาง", O="ปลายทาง", P="คลังรับผิดชอบ", R="เบอร์รถ",
                 X="ชื่อพขร.", Y="รหัสพนักงาน", Z="เบอร์โทร", AA="รหัส SAP", AC="เบอร์", AD="ทะเบียนหัว", AE="ทะเบียนหาง",
                 AG="คลัง", AH="Lookup", AK="เบอร์รถ", AL="LicenseNo", AN="Sequence", AO="ต้นทาง", AP="สถานที่",
                 AQ="เวลาที่อยู่ในสถานี")]
    data = [
        dict(C="11000008", D="SPRC", E="RY", F="Z14", G="SPRC-RY", H="1116", I="Z16", J="คลังปักธงชัย", K="Fleet SR",
             N="Z16", O="คลังปักธงชัย", P="Fleet SR", X="ทดสอบ หนึ่ง", Y="T001", Z="080-0000001", AA="9001",
             AC="639", AD="กท700-0001", AE="70-0002", AG="คลังปักธงชัย", AH="ปักธงชัย", AK="639", AL="No.639(70-0002)",
             AN="1", AO="TOP", AP="ลานจอด ไทยออยล์", AQ="60"),
        dict(E="", F="Z08", G="TOP", H="1106", I="Z06", J="คลังขอนแก่น", K="Fleet SR", N="Z06", O="คลังขอนแก่น", P="Fleet SR",
             X="ทดสอบ สอง", Y="T002", Z="080-0000002", AC="651", AD="กท62-0003", AE="62-0004", AG="คลังขอนแก่น", AH="ขอนแก่น",
             AK="651", AL="No.651(62-0004)", AN="2", AO="TOP", AP="โรงจ่าย ไทยออยล์", AQ="60"),
        dict(J="ไออาร์พีซี ชุมพร", K="Fleet SR", N="SE76", O="ศรีราชา4", P="SR", X="ทดสอบ สาม", Y="T003", Z="080-0000003",
             AC="688", AD="กท62-0005", AE="62-0006", AK="640", AL="No.640(70-0008)", AN="1", AO="SPRC-RY", AP="ลานจอด SPRC", AQ="45"),
        dict(N="SE90", O="ศรีราชา4", P="LP", X="ทดสอบ สี่", Y="T004", AC="640", AD="กท70-0007", AE="70-0008",
             AN="2", AO="SPRC-RY", AP="โรงจ่าย SPRC", AQ="60"),
        dict(N="SE77", O="ศรีราชา5", P="SR", X="ทดสอบ ห้า", Y="T005", AC="130", AD="กท62-0009", AE="62-0010",
             AN="1", AO="PPPGreen", AP="ลานจอด พีพีพี กรีน", AQ="60"),
        dict(N="SF11", O="บ้านบึง2", P="SR", X="ทดสอบ หก", Y="T006", AN="2", AO="PPPGreen", AP="โรงจ่าย B100", AQ="60"),
        dict(N="SE87", O="ลำพูน2", P="LP", AN="3", AO="ไออาร์พีซี ชุมพร", AP="ลานจอดไออาร์พีซี ชุมพร", AQ="60"),
        dict(N="SE88", O="สันทราย4", P="LP", AN="4", AO="ไออาร์พีซี ชุมพร", AP="จุดดันน้ำมัน B100 ไออาร์พีซี ชุมพร", AQ="30"),
        dict(N="SE89", O="สันทราย3", P="LP"),
        dict(N="Z05", O="ไออาร์พีซี ชุมพร", P="Fleet SR"),
        dict(N="Z11", O="ไออาร์พีซี ระยอง", P="Fleet SR"),
    ]
    rows += [lrow(**x) for x in data]
    while len(rows) < 31:
        rows.append(lrow())
    rows[29][col("G")] = "PPPGreen"                         # List!G30
    return rows


def pump_rows():
    return [["คลัง", "ลำดับ", "เวลาถึงไทยออยล์", "เวลาถึงปั๊ม", "ปลายทาง", "เบอร์รถ", "ชื่อคนโหลด", "ชื่อ-สกุล 2", "Check"],
            ["SR", "SR", "เวลาถึงจุดโหลด", "เวลาถึงปั๊ม", "SR ติดต่อสอบถาม"],
            ["SR", 1, "22/12/2026 15:00", "22/12/2026 18:30", "ศรีราชา4+บ้านบึง2", 651, "ทดสอบ สาม", "ทดสอบ สี่", "Check"],
            ["SR", 2, "22/12/2026 15:00", "", "ศรีราชา5", 688, "ทดสอบ ห้า", "", "Check"],
            ["LP", "LP", "เวลาถึงจุดโหลด", "เวลาถึงปั๊ม"],
            ["LP", 1, "22/12/2026 17:00", "24/12/2026 3:10", "ลำพูน2+สันทราย4++ไม่มีปั๊มนี้", 640, "ทดสอบ หก", "", "Check"]]


Z12_HEAD = ["Select", "PO No.", "Line", "Inbound Deliver", "Shipment No.", "Sale Order (Vendor)", "Vehicle", "Vehicle Name",
            "Description", "Ship-To", "Ship-To Name", "Delivery Qty", "Vendor Name", "EDI", "PT", "PT2", "Status", "Route",
            "Company", "Distance", "UoM", "Vendor"]
Z12 = [["S100", "PTGLG-T0639(FLEET)กท700-0001/70-0002", "11000008"],
       ["S101", "PTGLG-T0639(FLEET)กท700-0001/70-0002", "11000008"],
       ["S100", "PTGLG-T0639(FLEET)กท700-0001/70-0002", "11000008"],      # ซ้ำ (UNIQUE)
       ["S201", "PTGLG-T0130(FLEET)กท62-0009/62-0010", "11000008"],
       ["S200", "PTGLG-T0130(FLEET)กท62-0009/62-0010", "11000008"],
       ["S900", "PTGLG-T0999(FLEET)x", "11000008"]]                     # ไม่มีใน ZOILE30 = ไม่ใช่งาน


def z12_rows():
    out = []
    for ship, vname, vendor in Z12:
        r = [""] * len(Z12_HEAD)
        r[4], r[7], r[21] = ship, vname, vendor
        out.append(r)
    return out


Z30_HEAD = ["Select", "Shipment No.", "Sts", "Sts Text", "Vehicle", "Vehicle Description", "Trip", "+", "Carrier",
            "Carrier Name", "Driver", "Driver name", "+", "Route", "Distance", "Distance UOM", "Scheduling end",
            "Planned load start (Date)", "Planned load start (Time)", "x1", "x2", "x3", "x4", "x5", "x6", "x7", "x8", "x9",
            "x10", "x11", "Reference", "Shipment Item", "Delivery", "Ship to", "Ship to Name", "Ship to Address",
            "Street 5", "Receiving plant", "Del Date", "Delivery Item", "Material", "Material Desc", "Delivery Qty"]
Z30 = [  # ship, veh, vdesc, driver, route, ref, delivery, shipto, mat, qty
    ["S100", "กท700-0001", "PTGLG-W0639(FL)/FVM/กท700-0001", "นายทดสอบ หนึ่ง/นายทดสอบ สอง", "Z14001", "R100", "D1", "0000001116", "PT MAX DIESEL", 20000],
    ["S100", "กท700-0001", "", "นายทดสอบ หนึ่ง/นายทดสอบ สอง", "Z14001", "R100", "D1", "0000001116", "PT MAX GASOHOL 95", "12,000"],
    ["S101", "กท700-0001", "", "นายทดสอบ หนึ่ง/นายทดสอบ สอง", "Z14001", "R100", "D2", "0000001116", "PT MAX DIESEL", 5000],
    ["S200", "กท62-0009", "", "นางสาวทดสอบ หก", "Z14002", "R200", "D3", "0000001116", "PT MAX GASOHOL 91", 10000],
    ["S201", "กท62-0009", "", "นางสาวทดสอบ หก", "Z14002", "R200", "D4", "0000001106", "PT MAX ULG", 8000],
    ["S300", "กท62-0003", "PTGLG-W0651(SR)/FVM/กท62-0003", "นายทดสอบ สาม/นายทดสอบ สี่", "Z08100", "R300", "D5", "ZSE76", "PT MAX DIESEL", 16000],
    ["S300", "กท62-0003", "PTGLG-W0651(SR)/FVM/กท62-0003", "นายทดสอบ สาม/นายทดสอบ สี่", "Z08100", "R300", "D6", "ZSF11", "PT MAX GASOHOL 95", 8000],
    ["S301", "62-0005กท", "PTGLG-W0688(SR)/FVM/62-0005กท", "นายทดสอบ ห้า", "Z08101", "R301", "D7", "ZSE77", "PT MAX DIESEL", 20000],
    ["S400", "กท70-0007", "PTGLG-W0640(LP)/FVM/กท70-0007", "นายทดสอบ หก", "Z08200", "R400", "D8", "ZSE87", "PT MAX DIESEL", 9000],
    ["S400", "กท70-0007", "PTGLG-W0640(LP)/FVM/กท70-0007", "นายทดสอบ หก", "Z08200", "R400", "D9", "ZSE88", "PT MAX ULG", 3000],
]


def z30_rows():
    out = []
    for ship, veh, vdesc, drv, route, ref, deliv, shipto, mat, qty in Z30:
        r = [""] * len(Z30_HEAD)
        r[1], r[4], r[5], r[11], r[13], r[17] = ship, veh, vdesc, drv, route, "22.12.2026"
        r[30], r[32], r[33], r[39], r[41], r[42] = ref, deliv, shipto, "10", mat, qty
        out.append(r)
    return out


def xlsx(head, rows):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(head)
    for r in rows:
        ws.append([x if x != "" else None for x in r])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def data_all_rows():
    tail = lambda qty: [""] * 7 + [qty]  # noqa: E731
    return [
        [SERIAL, 0.3333333333321207, SERIAL + 1, 0.3333333333321207, "D46378V639T1", "PPP", "ไออาร์พีซี ชุมพร", 639,
         "ทดสอบ หนึ่ง", "ทดสอบ สอง", "080-1", "080-2", "กท700-0001", "70-0002", "639E", *tail(40000)],
        [SERIAL, 0.3333333333321207, SERIAL, 0.5, "D46378V130T1", "PPP", "ไออาร์พีซี ระยอง", 130,
         "ทดสอบ ไม่มีชื่อ", "", "", "", "กท62-0009", "62-0010", "130E", *tail(30000)],
        [SERIAL - 1, 0.33, SERIAL, 0.33, "D46377V639T1", "PPP", "ไออาร์พีซี ชุมพร", 639, "ทดสอบ หนึ่ง", "", "", "", "", "", "", *tail(1)],
        [SERIAL, 0.33, SERIAL, 0.33, "", "PPP", "ไออาร์พีซี ชุมพร", 651, "ทดสอบ สาม", "", "", "", "", "", "", *tail(1)],
    ]


def plan_book(with_zoile=True):
    """ชีต Planning จำลอง (เฉพาะแท็บที่แท็บ TMS อ่าน)"""
    std_tr = [["เงื่อนไขจับ STD.ขับ1-2", "จำนวนคนที่เดินทาง", "ต้นทาง", "ปลายทาง"] + [""] * 12 +
              ["เวลาเดินทางถึงปลายทาง(ชม.)", "เวลาเดินทางถึงปลายทาง(ชม.:นาที)"],
              ["2SPRC-RYปักธงชัย", 2, "SPRC-RY", "ปักธงชัย"] + [""] * 12 + [9, 0.375],
              ["1SPRC-RYปักธงชัย", 1, "SPRC-RY", "ปักธงชัย"] + [""] * 12 + [10, ""]]
    st = [[""] * 48 for _ in range(4)]
    st[0][1], st[1][1], st[2][1], st[3][1] = "PlantCode", "SE76", "SF11", "0000001101"
    st[0][45:48] = ["TOP", "NK", "LLK"]
    st[1][45], st[2][45], st[3][46] = 3.5 / 24, 0.3, 0.375      # SE76 TOP 3:30 = ตรงกับตารางปั๊ม (โหลด 15:00 ถึง 18:30)
    stb = [["ต้นทาง", "ปลายทาง"] + [""] * 20 + ["รวมเวลาโหลด+เดินทาง"],
           ["PPP", "ไออาร์พีซี ชุมพร", 587, 1.5, 2.5, 13, 2, 19] + [""] * 14 + [0.7916666666666666],
           ["PPP", "ไออาร์พีซี ระยอง", 200, 1.5, 2.5, 3, 0, 6]]
    sheets = [FakeSheet(1, "List", list_rows()), FakeSheet(2, "STD.Time:โอนคลัง", std_tr),
              FakeSheet(3, "STD.Time:สถานี", st), FakeSheet(4, "STD.Time:B100", stb),
              FakeSheet(5, "ตารางงานปั๊ม", pump_rows()),
              FakeSheet(8, "B100", [["Reference No.", "รหัสปลายทาง", "วันที่โหลด"]] + [["", ""] + r for r in data_all_rows()])]
    if with_zoile:
        sheets += [FakeSheet(6, "ZOILE12", [list(range(1, 23)), Z12_HEAD] + z12_rows()),
                   FakeSheet(7, "ZOILE30", [list(range(1, 46)), ["ต้นทาง", "รหัสปลายทาง"] + Z30_HEAD] +
                             [["", ""] + r for r in z30_rows()])]
    for s in sheets:
        s.cols = 60
    return FakeSheets(sheets)


def b100_book():
    s = FakeSheet(1, "Data_All", [[""], ["วันที่โหลด", "เวลาโหลดก่อน", "วันที่จัดส่ง", "เวลาส่งก่อน", "REF."]] + data_all_rows())
    s.cols = 30
    return FakeSheets([s])


def pump_xlsx(title_date="22/12/2026", rnd="1", v1=651, v2=688):
    """ไฟล์ "ตารางจัดส่ง งานปั๊ม" แบบที่ทีมส่งมา: หัวกระดาษ 2 แถว / หัวตาราง 2 แถว (ทะเบียน -> หัว / หาง)
    / แถวหัวข้อคลัง / คลังเป็นเซลล์รวม (ว่างในแถวงาน) / เวลาเป็นข้อความและวันที่จริงปนกัน / รถ SR ที่ยังไม่มีปลายทาง"""
    from openpyxl import Workbook
    wb = Workbook()
    wb.active.title = "ข้อมูลพขร."
    ws = wb.create_sheet("PTC")
    ws.append(["ตารางจัดส่ง งานปั๊ม"])
    ws.append([f"รายงานการรับน้ำมันที่ TOP_SR วันที่ {title_date} รอบ{rnd}" if rnd else f"รายงานการรับน้ำมันที่ TOP_SR วันที่ {title_date}"])
    ws.append(["คลัง", "ลำดับ", "จุดรับงาน", "เวลาถึงจุดโหลด", "เวลาถึงปั๊ม", "ปลายทาง", None, "เบอร์รถ", "ชื่อคนโหลด", "ชื่อ-สกุล 2",
               "เบอร์โทร 1", "เบอร์โทร 2", "ทะเบียน", None, "ประเภทช่อง", 1, 2, "Shipment No", "รหัสพขร.1", "รหัสพขร.2"])
    ws.append([None] * 12 + ["หัว", "หาง"])
    ws.append(["SR", "SR", "จุดรับงาน", "เวลาถึงจุดโหลด", "เวลาถึงปั๊ม", "SR ติดต่อสอบถามเส้นทาง"])
    ws.append([None, 1, "ไทยออยล์ ศรีราชา", "22/12/2026 15:00", datetime(2026, 12, 22, 18, 30), "ศรีราชา4+บ้านบึง2", None, v1,
               "ทดสอบ สาม", "ทดสอบ สี่", "080-3", "", "กท62-0003" if v1 == 651 else None, "62-0004" if v1 == 651 else None, "651G", 7000, 6000, None, "9003", "9004"])
    ws.append([None, 2, "ไทยออยล์ ศรีราชา", "22/12/2026 15:00", None, "ศรีราชา5", None, v2, "ทดสอบ ห้า"])
    ws.append(["LP", "LP", "จุดรับงาน", "เวลาถึงจุดโหลด", "เวลาถึงปั๊ม", "LP ติดต่อสอบถามเส้นทาง"])
    ws.append([None, 1, "ไทยออยล์ ศรีราชา", "22/12/2026 17:00", "24/12/2026 3:10", "ลำพูน2+สันทราย4++ไม่มีปั๊มนี้", None, 640, "ทดสอบ หก"])
    ws.append(["SR", "SR", "จุดรับงาน", "เวลาถึงจุดโหลด", "เวลาถึงปั๊ม", "SR ติดต่อสอบถามเส้นทาง"])
    ws.append([None, 1, "ไทยออยล์ ศรีราชา", "22/12/2026 1:00", None, None, None, 205, "ทดสอบ เจ็ด"])
    ws.append([None, 2, "ไทยออยล์ ศรีราชา", "22/12/2026 1:00", None, None, None, 163, "ทดสอบ แปด"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def tsched_xlsx():
    """ตารางงานโอนแบบที่ทีมส่ง (หน้าตาเหมือนรูป): หัวกระดาษเตือน / หัวข้อ "โหลด ... (งานโอน) dd/mm/yyyy" ต่อด้วยหัวตาราง ทุกหัวข้อ
    / เวลาเป็นข้อความและวันที่จริงปนกัน / เบอร์รถเป็นตัวเลข / ปลายทาง "ตัวย่อ ชื่อคลัง น้ำมันด่วน (รอบ N)" """
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "งานโอน"
    head = ["ลำดับ", "ถึงจุดโหลด", "ถึงปลายทาง", "เบอร์รถ", "ปลายทาง", "ชื่อพนักงานขับรถ"]
    ws.append(["ถ้ารู้สึกง่วง หรือ ไม่ปลอดภัย ให้ STOP WORK!!!"])
    ws.append(["โหลด TOP (ศรีราชา)_(งานโอน)  22/12/2026"])
    ws.append(head)
    ws.append([1, "22/12/2026  9:00", datetime(2026, 12, 22, 17, 0), 639, "PC  ปักธงชัย  น้ำมันด่วน", "ทดสอบ + ทดสอบ"])
    ws.append([2, "22/12/2026  6:00", "23/12/2026 00:00", 155, "PL  พิษณุโลก  น้ำมันด่วน", "บุญ 1"])
    ws.append(["โหลด PP_TOP (สระบุรี)_(งานโอน) 22/12/2026"])
    ws.append(["No", "ถึงจุดโหลด", "ถึงปลายทาง", "เบอร์", "ปลายทาง", "ชื่อพนักงานขับรถ"])
    ws.append([1, "22/12/2026 10:00", "22/12/2026 23:30", 130, "KK  ขอนแก่น  น้ำมันด่วน  รอบ 2", "หก 1"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def tsched_ods(doctype=False):
    """ตารางงานโอนแบบไฟล์ .ods (LibreOffice) — ข้อมูลเดียวกับ tsched_xlsx: เซลล์วันที่จริง / ข้อความ / เว้นวรรคแบบ <text:s/>
    / คอลัมน์ว่างซ้ำ (number-columns-repeated) / แถวว่างซ้ำ / เซลล์รวม (covered) / คอลัมน์ "คนขับ" (ขับ 2 คน)"""
    import zipfile

    def c(v=None, kind="string"):
        if v is None:
            return '<table:table-cell table:number-columns-repeated="3"/>'
        if kind == "float":
            return f'<table:table-cell office:value-type="float" office:value="{v}"><text:p>{v}</text:p></table:table-cell>'
        if kind == "date":
            return f'<table:table-cell office:value-type="date" office:date-value="{v}"><text:p>{v}</text:p></table:table-cell>'
        return f'<table:table-cell office:value-type="string"><text:p>{v}</text:p></table:table-cell>'

    def row(*cells, rep=1):
        a = f' table:number-rows-repeated="{rep}"' if rep > 1 else ""
        return f"<table:table-row{a}>{''.join(cells)}</table:table-row>"
    head = row(*[c(x) for x in ("ลำดับ", "ถึงจุดโหลด", "ถึงปลายทาง", "เบอร์รถ", "ปลายทาง", "คนขับ", "ชื่อพนักงานขับรถ")])
    rows = [
        row('<table:table-cell table:number-columns-spanned="7" office:value-type="string"><text:p>โหลด TOP (ศรีราชา)_(งานโอน) 22/12/2026 </text:p></table:table-cell>',
            '<table:covered-table-cell table:number-columns-repeated="6"/>'),
        head,
        row(c(1, "float"), c("22/12/2026 9:00"), c("2026-12-22T17:00:00", "date"), c(639, "float"),
            '<table:table-cell office:value-type="string"><text:p>PC<text:s text:c="2"/>ปักธงชัย<text:s/>น้ำมันด่วน</text:p></table:table-cell>',
            c("ขับ 2 คน"), c("ทดสอบ + ทดสอบ"), c()),
        row(c(2, "float"), c("22/12/2026 6:00"), c("23/12/2026 00:00"), c(155, "float"), c("PL  พิษณุโลก  น้ำมันด่วน"), c("ขับ 1 คน"), c("บุญ 1")),
        row(rep=3),
        row(c("โหลด PP_TOP (สระบุรี)_(งานโอน) 22/12/2026")),
        head,
        row(c(1, "float"), c("2026-12-22T10:00:00", "date"), c("22/12/2026 23:30"), c(130, "float"),
            c("KK  ขอนแก่น  น้ำมันด่วน  รอบ 2"), c("ขับ 1 คน"), c("หก 1")),
        row(rep=1048000),
    ]
    dt = '<!DOCTYPE x [<!ENTITY a "aaaa">]>' if doctype else ""
    xml = ('<?xml version="1.0" encoding="UTF-8"?>' + dt +
           '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
           'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">'
           '<office:body><office:spreadsheet><table:table table:name="Sheet1">' + "".join(rows) +
           "</table:table></office:spreadsheet></office:body></office:document-content>")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet", compress_type=zipfile.ZIP_STORED)
        z.writestr("content.xml", xml)
    return buf.getvalue()
