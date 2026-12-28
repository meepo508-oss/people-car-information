"""ตั้งค่าทั้งหมดของแอป (ค่าเดียวกับ CONFIG ใน Code.js เดิม)

ค่าลับ (รหัสผ่าน, ที่อยู่ฐานข้อมูล, กุญแจ Google) อ่านจาก Environment Variables
ไม่เขียนลงในโค้ด - ดูรายการใน .env.example
"""
import os

# ---------- Google Sheet (ชีตเดิม) ----------
SPREADSHEET_ID = os.environ.get("SPREADSHEET_ID", "15Jm8Z8MJXNbYW6hSZxIS9UXE6lwywNXbXgaJbucDks0")
# ชีต STD. (รายชื่อสถานี + พิกัด) สำหรับแท็บ เช็คการพ่วง — บัญชีบริการต้องมีสิทธิ์อ่าน
STATION_SHEET_ID = os.environ.get("STATION_SHEET_ID", "17eElzJqwew3E71-xkXg_s8z57HvL1KtuFPkoeCfueNY")
STATION_GID = int(os.environ.get("STATION_GID", "0"))
# แท็บ TMS (Got 2026-12-21): ชีต "Planning Upload Template" (List / STD.Time / ตารางงานปั๊ม / ZOILE) และชีต B100 (Data_All)
# บัญชีบริการต้องมีสิทธิ์อ่านทั้ง 2 ชีต
PLAN_SHEET_ID = os.environ.get("PLAN_SHEET_ID", "1FA6xb5sOYi743U_aYpv-9PUxTnetbSqhIznTDSHBd7g")
B100_SHEET_ID = os.environ.get("B100_SHEET_ID", "1qg81SOVDeBbiZLWpyafwCCKSi8Dn-ucQOrv4e8xyqMg")
# ชีต "สถานะรถ real-time" (พิกัดรถ + เวลาเดินทางกลับฟลีต) ใช้ในเมนูจัดรถ อ่านอย่างเดียว
POS_SHEET_ID = os.environ.get("POS_SHEET_ID", "1Xk7HvKTop7qr7Gnr-7sYYjoZiqfh3dnz351E2C895P0")
POS_TAB = "DATA"
# เวลาจอด/ขับจริงจาก GPS เฉพาะ Fleet SR (Got 2026-12-26) อยู่ในไฟล์เดียวกับพิกัด apps-script/rest_log.gs เขียนทุก 5 นาที แอปอ่านอย่างเดียว
REST_TAB = "บันทึกจอดรถ"
REST_LOG_TAB = "ประวัติการจอด"        # ทุกครั้งที่จอดตั้งแต่ 25 นาที (แถวใหม่ต่อท้าย)
# ชีต "รายงานสถานะรถส่งสถานี" (Got 2026-12-27) เมนูจัดรถอ่านว่างานวันก่อนจบหรือยัง อ่านอย่างเดียว
TRIP_SHEET_ID = os.environ.get("TRIP_SHEET_ID", "1X-IggiICbb1u0IZALje6ezHjSfgBGSnAZKQtxuG3vf4")
# ชีตเก็บข้อมูลไฟล์ที่อัพในแท็บ TMS (Got 2026-12-22 "ทุกครั้งที่อัพไฟล์ต่างๆ ให้เอาข้อมูลมาฝากในชีตนี้") ว่าง = ไม่เก็บ
TMS_STORE_SHEET_ID = os.environ.get("TMS_STORE_SHEET_ID", "1SBAWOJbCmCJqTZSOE7BrB83dW202Dl0PdCNBPGx4bAo")
HEADER_ROW = 3        # แถวหัวตาราง
DATA_START_ROW = 4    # แถวแรกของข้อมูล

# ชีตหลัก (คน / รถ)  เลขคอลัมน์นับจาก 1 เหมือนในชีต
MASTER = {
    "people": {   # ชีต "ข้อมูลคน" ใช้คอลัมน์ A - T
        "GID": 966172745,
        "LAST_COL": 20,
        "COL": {"PLATE": 2, "VTYPE": 3, "VNO": 4, "SEQ": 5, "NAME": 6, "CODE": 7,
                "PHONE": 8, "SAP": 9, "IDCARD": 10, "START": 20},
        "CARD_FROM": 11, "CARD_TO": 19,   # K - S (TOP ... FPT)
    },
    "vehicles": {  # ชีต "ข้อมูลรถ" ใช้คอลัมน์ A - S
        "GID": 1959790490,
        "LAST_COL": 19,
        "COL": {"SUPERVISOR": 1, "VNO": 2, "HEAD": 3, "TAIL": 4, "VTYPE": 5},
        "CARD_FROM": 11, "CARD_TO": 19,
    },
    "assign": {   # ชีต "พขร.ประจำรถ" ใช้คอลัมน์ A - F (ชื่อใน F เป็นตัวกำหนดเบอร์รถ/ลำดับ พขร. ในชีตข้อมูลคน)
        "GID": 2036449808,
        "LAST_COL": 6,
        "COL": {"COUNT": 1, "PLATE": 2, "VTYPE": 3, "VNO": 4, "SEQ": 5, "NAME": 6},
        "CARD_FROM": 7, "CARD_TO": 6,     # ไม่มีคอลัมน์บัตร
    },
}

# ชีตที่เว็บแอปสร้างเอง
ATTENDANCE_SHEET = "บันทึกวันทำงาน"
ATTENDANCE_HEADERS = ["วันที่", "รหัสคน", "ชื่อ", "เบอร์รถ", "สถานะ", "หมายเหตุ", "ผู้บันทึก", "เวลาบันทึก"]
VEHICLE_LOG_SHEET = "บันทึกสถานะรถ"
VEHICLE_LOG_HEADERS = ["วันที่", "เบอร์รถ", "ทะเบียนหัว", "สถานะหัว", "หมายเหตุหัว", "ทะเบียนหาง",
                       "สถานะหาง", "หมายเหตุหาง", "ผู้บันทึก", "เวลาบันทึก"]
RATIO_SHEET = "เป้า Driver ratio"
RATIO_HEADERS = ["ประเภทรถ", "Driver ratio เป้า", "แก้ไขโดย", "เวลาแก้ไข"]
AUDIT_SHEET = "ประวัติแก้ไขข้อมูล"
AUDIT_HEADERS = ["เวลา", "ผู้แก้ไข", "ชีต", "แถว", "คอลัมน์", "หัวคอลัมน์", "ค่าเดิม", "ค่าใหม่"]
# ลบพนักงานออก: ต้องบอกเหตุผล + หมายเหตุ + พิมพ์รหัสพนักงานยืนยัน แล้วเก็บประวัติไว้ในชีตนี้
REMOVED_SHEET = "พนักงานที่ลบออก"
REMOVED_HEADERS = ["เวลา", "ผู้ลบ", "รหัสพนักงาน", "ชื่อ", "เบอร์รถ", "เหตุผล", "หมายเหตุ", "ข้อมูลเดิม (ทั้งแถว)"]
REMOVE_REASONS = ["ลาออก", "ปลดออก", "อื่นๆ"]

ATTENDANCE_STATUSES = ["W", "OFF", "SL", "PL", "AL", "WH", "LWP", "CCL", "อบรม"]
VEHICLE_STATUSES = ["ปฏิบัติงาน", "จอด", "CM", "คลังยืม", "ช่วยคลัง", "PM", "ซ่อมอุบัติเหตุ", "BreakDown",
                    "ซ่อม+เช็ค GPS", "เช็คสภาพรถ"]
# ชื่อสถานะเดิมที่เปลี่ยนแล้ว: ข้อมูลเก่าในชีต/ฐานข้อมูลยังเป็นคำเดิม แต่เว็บแสดงและบันทึกเป็นชื่อใหม่
VEHICLE_STATUS_ALIASES = {"ซ่อม": "CM", "ใช้งาน": "ปฏิบัติงาน"}
# กลุ่มสถานะรถ (ตามที่ผู้ใช้กำหนด) - Got 2026-12-18: จอด / เช็คสภาพรถ นับเป็นไม่พร้อมใช้งานด้วย
VEHICLE_READY = ["ปฏิบัติงาน", "ช่วยคลัง", "คลังยืม"]
VEHICLE_NOT_READY = ["CM", "PM", "ซ่อมอุบัติเหตุ", "BreakDown", "ซ่อม+เช็ค GPS", "เช็คสภาพรถ", "จอด"]


def vst(s):
    """แปลงสถานะรถชื่อเดิมเป็นชื่อใหม่ (ซ่อม -> CM, ใช้งาน -> ปฏิบัติงาน)"""
    return VEHICLE_STATUS_ALIASES.get(s, s)

TZ = "Asia/Bangkok"

# ---------- ค่าลับ / ระบบ ----------
DATABASE_URL = os.environ.get("DATABASE_URL", "")
SECRET_KEY = os.environ.get("SECRET_KEY", "")
def _env_group(name):
    """ค่าของ NAME รวมกับ NAME_2, NAME_3, ... (ค่าลับใน Vercel เปิดดูไม่ได้ เพิ่มยูสใหม่เป็นตัวแปรใหม่ได้เลย ไม่ต้องแก้ตัวเดิม)"""
    parts = [os.environ.get(name, "")] + [v for k, v in sorted(os.environ.items()) if k.startswith(name + "_")]
    return ",".join(p.strip().strip(",") for p in parts if p and p.strip().strip(","))


# ผู้ใช้: "ชื่อ:รหัสผ่าน,ชื่อ2:รหัสผ่าน2" (เพิ่มได้อีกใน APP_USERS_2, APP_USERS_3, ...)
APP_USERS = _env_group("APP_USERS")
# ผู้ใช้ที่เห็นแค่หน้าแดชบอร์ดรถ: "ชื่อ:รหัสผ่าน,ชื่อ2:รหัสผ่าน2" (เพิ่มได้อีกใน DASH_USERS_2, ...)
DASH_USERS = _env_group("DASH_USERS")
# ผู้ดูแล (เข้าหน้า /admin ได้): "ชื่อ,ชื่อ2"  ถ้าไม่ตั้ง = ผู้ใช้คนแรกใน APP_USERS (เพิ่มได้อีกใน ADMIN_USERS_2, ...)
ADMIN_USERS = _env_group("ADMIN_USERS")
# กุญแจบัญชีบริการ Google (ข้อความ JSON ทั้งไฟล์)  ถ้าไม่ตั้ง = ไม่ส่งข้อมูลไปชีต
GOOGLE_SERVICE_ACCOUNT_JSON = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "")


# เปลี่ยนชื่อยูสโดยไม่ต้องพิมพ์รหัสผ่านใหม่ใน Vercel (ค่าลับเปิดดูไม่ได้): ชื่อเดิม -> ชื่อใหม่ ใช้รหัสผ่านเดิม
# ชื่อเดิมจะเข้าไม่ได้อีก · ถ้าใน env ตั้งชื่อใหม่ไว้เองแล้ว ใช้ของ env
USER_RENAMES = {"Maintenance": "Maintenance NK"}          # Got 2026-12-07
# ยูสใหม่ที่ใช้รหัสผ่านเดียวกับยูสที่มีอยู่ · ถ้าตั้งรหัสของตัวเองไว้ใน env (เช่น DASH_USERS_2) จะใช้รหัสนั้นแทน
USER_SAME_PASSWORD = {"Maintenance SR": "Maintenance NK"}  # Got 2026-12-07


def _parse_users(text):
    raw = {}
    for part in (text or "").split(","):
        if ":" in part:
            name, pw = part.split(":", 1)
            if name.strip() and pw.strip():   # ไม่มีรหัสผ่าน = ไม่ให้เข้า (กันพิมพ์ลืมแล้วเข้าได้โดยไม่ใส่รหัส)
                raw[name.strip()] = pw.strip()
    out = {}
    for name, pw in raw.items():
        new = USER_RENAMES.get(name, name)
        if new != name and new in raw:
            continue
        out.setdefault(new, pw)
    for name, src in USER_SAME_PASSWORD.items():
        if src in out and name not in out:
            out[name] = out[src]
    return out


def users():
    """ผู้ใช้ทั้งหมดที่ล็อกอินได้ (ถ้าชื่อซ้ำ ใช้ของ APP_USERS)"""
    return {**_parse_users(DASH_USERS), **_parse_users(APP_USERS)}



def find_user(typed, table):
    """ชื่อที่พิมพ์ตอนล็อกอิน -> ชื่อจริงใน table (ไม่สนตัวเล็ก/ใหญ่ และเว้นวรรคเกิน) หรือ None"""
    want = " ".join(str(typed or "").split())
    if want in table:
        return want
    hits = [u for u in table if " ".join(u.split()).casefold() == want.casefold()]
    return hits[0] if len(hits) == 1 else None


def user_list():
    """รายชื่อผู้ใช้สำหรับหน้าผู้ดูแล (ไม่มีรหัสผ่าน)"""
    adm, dash = admins(), dash_only_users()
    return [{"name": n, "role": "ผู้ดูแล" if n in adm else "ดูแดชบอร์ดรถอย่างเดียว" if n in dash else "ผู้ใช้ทั่วไป"}
            for n in users()]


def dash_only_users():
    """ผู้ใช้ที่เห็นแค่หน้าแดชบอร์ดรถ"""
    return set(_parse_users(DASH_USERS)) - set(_parse_users(APP_USERS))


def tms_users():
    """ยูสที่เห็นแท็บ TMS (ตั้งใน TMS_USERS "ชื่อ,ชื่อ2" ได้ / ไม่ตั้ง = Got) เทียบแบบไม่สนตัวเล็ก/ใหญ่"""
    names = [x for x in (_env_group("TMS_USERS") or "Got").split(",") if x.strip()]
    return {" ".join(x.split()).casefold() for x in names}


def admins():
    names = [x.strip() for x in ADMIN_USERS.split(",") if x.strip()]
    if names:
        return set(names)
    u = list(_parse_users(APP_USERS).keys())
    return {u[0]} if u else set()


def sheets_enabled():
    return bool(GOOGLE_SERVICE_ACCOUNT_JSON.strip())


def service_account_email():
    """อีเมลของบัญชีบริการ (ไม่ใช่ค่าลับ) - ต้องแชร์ชีตให้อีเมลนี้เป็น "ผู้แก้ไข" """
    try:
        import json
        return json.loads(GOOGLE_SERVICE_ACCOUNT_JSON).get("client_email", "")
    except Exception:  # noqa: BLE001
        return ""


# Got 2026-12-24 "วันหยุดตามนี้ ให้ใส่ได้ OFF หรือ WH เท่านั้น" (ไฟล์ วันหยุด_2570.xlsx แท็บ "วันหยุด")
# วันหยุดประจำปีเหล่านี้ + ทุกวันอาทิตย์ = ใส่สถานะ พขร. ได้แค่ OFF / WH (W -> WH) · ปีถัดไปเพิ่มรายการที่นี่
HOLIDAYS = {
    "2026-12-31": "วันสิ้นปี",
    "2027-01-01": "วันขึ้นปีใหม่",
    "2027-02-22": "ชดเชยวันมาฆบูชา",
    "2027-04-06": "วันจักรี",
    "2027-04-13": "วันสงกรานต์",
    "2027-04-14": "วันสงกรานต์",
    "2027-04-15": "วันสงกรานต์",
    "2027-05-01": "วันแรงงานแห่งชาติ",
    "2027-05-04": "วันฉัตรมงคล",
    "2027-05-20": "วันวิสาขบูชา",
    "2027-06-03": "วันเฉลิมพระชนมพรรษา (พระราชินี)",
    "2027-07-19": "วันชดเชยอาสาฬหบูชา",
    "2027-07-28": "วันเฉลิมพระชนมพรรษา (พระเจ้าอยู่หัว)",
    "2027-08-12": "วันแม่แห่งชาติ",
    "2027-10-13": "วันนวมินทรมหาราช",
    "2027-10-23": "ชดเชยวันปิยมหาราช",
    "2027-12-06": "ชดเชยวันพ่อแห่งชาติ",
    "2027-12-10": "วันรัฐธรรมนูญ",
    "2027-12-31": "วันสิ้นปี",
}
